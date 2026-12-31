const brokerUrls = [
  window.location.origin,
].filter((url, index, list) => url && list.indexOf(url) === index);

// Per-install token injected same-origin by the bridge into the served page. Echoed
// on every /api/* call so the bridge can require it (defeats other-origin callers).
const bridgeToken = document.querySelector('meta[name="hermes-bridge-token"]')?.content || "";
function bridgeHeaders(extra = {}) {
  return bridgeToken ? { ...extra, "x-hermes-token": bridgeToken } : extra;
}

// Office product names/build numbers do not reliably identify API support.
// Keep the baseline at 1.1; gate explicit newer operations before any writes.
function supportsExcelApi(version) {
  try {
    return Office.context.requirements.isSetSupported("ExcelApi", version) === true;
  } catch {
    return false;
  }
}

const ACTION_API_REQUIREMENTS = Object.freeze({
  merge_cells: "1.2", unmerge_cells: "1.2", sort_range: "1.2",
  set_column_width: "1.2", set_row_height: "1.2", autofit: "1.2",
  conditional_format: "1.6", freeze_panes: "1.7", unfreeze_panes: "1.7",
});

function assertCompatibleActions(actions) {
  if (!supportsExcelApi("1.1")) throw new Error("This host does not support ExcelApi 1.1. No changes were applied.");
  const unavailable = [];
  for (const action of actions) {
    if (!action) continue;
    let version = ACTION_API_REQUIREMENTS[action.type];
    if (action.type === "format_cells" &&
        (action.auto_fit === true || action.column_width != null || action.row_height != null)) version = "1.2";
    if (version && !supportsExcelApi(version)) unavailable.push(`${action.type} (ExcelApi ${version})`);
  }
  if (unavailable.length) {
    throw new Error(`This Excel host cannot apply ${[...new Set(unavailable)].join(", ")}. No changes were applied. Ask Hermes to omit these operations or update Excel.`);
  }
}

// Absolute dimensions from the top-left cell. Both APIs are available in 1.1;
// getResizedRange requires 1.2 and can accidentally expand a multi-cell input.
function sizedRange(range, rows, columns) {
  if (!Number.isInteger(rows) || rows < 1 || !Number.isInteger(columns) || columns < 1) {
    throw new Error("Range dimensions must be positive integers.");
  }
  const first = range.getCell(0, 0);
  return first.getBoundingRect(first.getCell(rows - 1, columns - 1));
}

async function fetchJsonWithDeadline(url, options, milliseconds) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), milliseconds);
  try {
    const response = await fetch(url, { ...options, signal: controller.signal });
    return response.ok ? await response.json() : null;
  } finally {
    clearTimeout(timer);
  }
}

const state = {
  files: [],
  selection: null,
  workbook: null,
  sending: false,
  workStartedAt: 0,
  workTimer: null,
  workStages: [],
  lastSentFiles: [],
  bridgeOk: true,
  bridgeTimer: null,
  history: [],
  undoStack: [],
  workbookId: "",
  conversationId: "",
  workbookKey: "",
  controller: null,
  // Live-activity relay: the in-flight request id and the freshest streamed
  // draft line from Hermes, shown in place of the canned progress stages.
  activeRequestId: null,
  activityTimer: null,
  liveActivity: null,
};

function randomId(prefix) {
  const bytes = new Uint8Array(16);
  crypto.getRandomValues(bytes);
  return `${prefix}-${Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("")}`;
}

function stableMatrix(value) {
  return JSON.stringify(value || []);
}

const els = {
  status: document.getElementById("status"),
  dropzone: document.getElementById("dropzone"),
  dropLabel: document.getElementById("dropLabel"),
  fileInput: document.getElementById("fileInput"),
  fileList: document.getElementById("fileList"),
  messages: document.getElementById("messages"),
  prompt: document.getElementById("prompt"),
  chatForm: document.getElementById("chatForm"),
  workIndicator: document.getElementById("workIndicator"),
  workStage: document.getElementById("workStage"),
  workElapsed: document.getElementById("workElapsed"),
  sendButton: document.getElementById("sendButton"),
  undoButton: document.getElementById("undoButton"),
  clearButton: document.getElementById("clearButton"),
  cancelButton: document.getElementById("cancelButton"),
};

function setStatus(text) {
  els.status.textContent = text;
}

const renderedMessages = [];

function addMessage(role, text, persist = true) {
  const node = document.createElement("div");
  node.className = `message ${role}`;
  node.textContent = text;
  els.messages.appendChild(node);
  els.messages.scrollTop = els.messages.scrollHeight;
  if (persist) renderedMessages.push({ role, text });
}

function historyStorageKey() {
  // Unsaved workbooks have no stable document URL. Never share a default key
  // across them or replay another workbook's persisted conversation to Hermes.
  return state.workbookKey && state.workbookKey !== "default" ? `hermes-chat:${state.workbookKey}` : null;
}

function loadChatHistory() {
  const key = historyStorageKey();
  if (!key) return;
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return;
    const data = JSON.parse(raw);
    if (data && Array.isArray(data.history)) state.history = data.history.slice(-40);
    if (data && Array.isArray(data.messages)) {
      const restored = data.messages.slice(-80);
      for (const message of restored) addMessage(message.role, message.text, false);
      renderedMessages.push(...restored);
    }
  } catch {
    // Office's webview may deny storage; the chat just starts empty.
  }
}

function saveChatHistory() {
  const key = historyStorageKey();
  if (!key) return;
  try {
    localStorage.setItem(
      key,
      JSON.stringify({ history: state.history.slice(-40), messages: renderedMessages.slice(-80) }),
    );
  } catch {}
}

function clearChat() {
  state.history = [];
  state.undoStack = [];
  renderedMessages.length = 0;
  try {
    const key = historyStorageKey();
    if (key) localStorage.removeItem(key);
  } catch {}
  els.messages.replaceChildren();
  addMessage("hermes", "Chat cleared. Workbook changes were not reverted; use Undo for that.", false);
  setStatus("Ready");
}

function formatElapsed(ms) {
  const totalSeconds = Math.max(0, Math.floor(ms / 1000));
  const minutes = Math.floor(totalSeconds / 60);
  const seconds = String(totalSeconds % 60).padStart(2, "0");
  return `${minutes}:${seconds}`;
}

function stageForElapsed(seconds) {
  let current = state.workStages[0] || "Working...";
  for (const stage of state.workStages) {
    if (seconds >= stage.after) current = stage.text;
  }
  return typeof current === "string" ? current : current.text;
}

function setWorkStage(text) {
  if (!els.workIndicator.hidden) {
    els.workStage.textContent = text;
    els.workElapsed.textContent = `Elapsed ${formatElapsed(Date.now() - state.workStartedAt)}`;
  }
  setStatus(text);
}

function startWorkIndicator(filesToSend) {
  const hasLargeFile = filesToSend.some((file) => file.size > 1024 * 1024);
  const hasFiles = filesToSend.length > 0;
  state.workStartedAt = Date.now();
  state.workStages = hasFiles
    ? [
        { after: 0, text: `Preparing ${filesToSend.length} file(s)...` },
        { after: 3, text: "Uploading files to the local bridge..." },
        { after: 8, text: hasLargeFile ? "Docling is parsing the document. Large PDFs can take a few minutes..." : "Reading attached file text..." },
        { after: 45, text: "Still parsing. This is normal for large bank statements..." },
        { after: 120, text: "Still working. Docling is extracting tables and statement text..." },
        { after: 210, text: "Long parse still running. Keep this pane open..." },
      ]
    : [
        { after: 0, text: "Reading workbook context..." },
        { after: 3, text: "Asking Hermes..." },
        { after: 20, text: "Waiting on the local model..." },
        { after: 60, text: "Still waiting on the local model..." },
      ];
  els.workIndicator.hidden = false;
  els.sendButton.disabled = true;
  if (els.cancelButton) els.cancelButton.hidden = false;
  setWorkStage(stageForElapsed(0));
  clearInterval(state.workTimer);
  state.workTimer = setInterval(() => {
    // Fresh streamed activity from Hermes beats the canned stage text; fall
    // back to the elapsed-based stages when the stream goes quiet.
    const live = state.liveActivity;
    if (live && Date.now() - live.at < 8000) {
      setWorkStage(live.text);
      return;
    }
    const elapsedSeconds = Math.floor((Date.now() - state.workStartedAt) / 1000);
    setWorkStage(stageForElapsed(elapsedSeconds));
  }, 1000);
  clearInterval(state.activityTimer);
  state.activityTimer = setInterval(pollActivity, 1500);
}

function stopWorkIndicator(finalStatus = "Ready") {
  clearInterval(state.workTimer);
  state.workTimer = null;
  clearInterval(state.activityTimer);
  state.activityTimer = null;
  state.activeRequestId = null;
  state.liveActivity = null;
  state.workStartedAt = 0;
  state.workStages = [];
  els.workIndicator.hidden = true;
  if (els.cancelButton) els.cancelButton.hidden = true;
  els.sendButton.disabled = false;
  setStatus(finalStatus);
}

let activityPollBusy = false;
async function pollActivity() {
  if (activityPollBusy || !state.activeRequestId) return;
  activityPollBusy = true;
  const requestId = state.activeRequestId;
  try {
    for (const brokerUrl of brokerUrls) {
      try {
        const data = await fetchJsonWithDeadline(
          `${brokerUrl}/api/activity?request_id=${encodeURIComponent(requestId)}`,
          { headers: bridgeHeaders() }, 3000,
        );
        // Ignore replies that raced past this request's completion.
        if (!data?.ok || !data.text || state.activeRequestId !== requestId) return;
        const line = String(data.text).split("\n").map((part) => part.trim()).filter(Boolean).pop() || "";
        if (line) {
          state.liveActivity = { text: line.length > 120 ? `${line.slice(0, 120)}…` : line, at: Date.now() };
        }
        return;
      } catch {}
    }
  } finally {
    activityPollBusy = false;
  }
}

async function checkBridgeHealth(showStatus = false) {
  for (const brokerUrl of brokerUrls) {
    try {
      const response = await fetch(`${brokerUrl}/api/health`, { cache: "no-store", headers: bridgeHeaders() });
      if (!response.ok) throw new Error(`HTTP ${response.status}`);
      const health = await response.json();
      if (health?.service !== "hermes-excel-bridge") throw new Error("wrong service on bridge port");
      state.bridgeOk = true;
      if (showStatus && !state.sending) {
        setStatus(health.ok ? "Ready" : "Ready, but a local service is degraded");
      }
      return health;
    } catch {}
  }
  state.bridgeOk = false;
  if (!state.sending) setStatus("Hermes bridge offline. Restart the Hermes bridge.");
  return null;
}

function startBridgeMonitor() {
  clearInterval(state.bridgeTimer);
  checkBridgeHealth(true);
  state.bridgeTimer = setInterval(() => checkBridgeHealth(false), 15000);
}

function updateFileList() {
  els.fileList.replaceChildren();
  for (const file of state.files) {
    const li = document.createElement("li");
    const sizeKb = Math.max(1, Math.round(file.size / 1024));
    // textContent, not innerHTML — a crafted filename must never become live DOM,
    // especially in the same realm that runs model-authored Office.js.
    const nameSpan = document.createElement("span");
    nameSpan.textContent = file.name;
    const sizeSpan = document.createElement("span");
    sizeSpan.textContent = `${sizeKb} KB`;
    li.append(nameSpan, sizeSpan);
    els.fileList.appendChild(li);
  }
  els.dropLabel.textContent = state.files.length
    ? `${state.files.length} file(s) attached. Drop more here.`
    : "Drop files here, into the message box, or click to attach";
}

function clearFiles() {
  state.files = [];
  els.fileInput.value = "";
  updateFileList();
}

function describeFiles(files) {
  if (!files.length) return "";
  return files.map((file) => `${file.name} (${Math.max(1, Math.round(file.size / 1024))} KB)`).join(", ");
}

function wantsPriorFiles(prompt) {
  return /\b(this|that|the|previous|last|attached|same)\s+(pdf|file|files|statement|bank statement|document|doc|attachment|upload|scan)\b/i.test(
    prompt,
  );
}

async function addFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;
  state.files.push(...files);
  updateFileList();
  setStatus(`${state.files.length} file(s) attached`);
}

async function fileToPayload(file) {
  // Native encoding avoids a per-byte JavaScript string for large PDFs.
  const dataUrl = await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error('Could not read attachment. Please attach it again.'));
    reader.onabort = () => reject(new Error('Attachment reading was canceled.'));
    reader.readAsDataURL(file);
  });
  return {
    name: file.name,
    type: file.type || "application/octet-stream",
    size: file.size,
    base64: dataUrl.slice(dataUrl.indexOf(',') + 1),
  };
}

function validateAttachmentSizes(files) {
  const mib = 1024 * 1024;
  if (files.length > 12) throw new Error('Attach at most 12 files per message.');
  if (files.some((file) => file.size > 100 * mib)) {
    throw new Error('An attachment exceeds the 100 MB per-file limit. Split or compress the PDF, then remove the oversized attachment and attach the smaller files.');
  }
  if (files.reduce((sum, file) => sum + file.size, 0) > 150 * mib) {
    throw new Error('Attachments exceed the 150 MB total per-message limit. Remove duplicate attachments or send smaller batches.');
  }
}

async function readWorkbookContext() {
  return Excel.run(async (context) => {
    const workbook = context.workbook;
    const sheets = workbook.worksheets;
    const active = sheets.getActiveWorksheet();
    const selected = workbook.getSelectedRange();
    sheets.load("items/name");
    active.load(["name", "id"]);
    selected.load(["address", "rowCount", "columnCount"]);
    await context.sync();

    const selectionTruncated = selected.rowCount > 100 || selected.columnCount > 16;
    const selectionSample = selectionTruncated
      ? sizedRange(selected, Math.min(selected.rowCount, 100), Math.min(selected.columnCount, 16))
      : selected;
    selectionSample.load(["values", "formulas"]);

    const usedRanges = sheets.items.map((sheet) => {
      const nullable = supportsExcelApi("1.4");
      const usedRange = nullable ? sheet.getUsedRangeOrNullObject() : sheet.getUsedRange();
      usedRange.load(["address", "rowCount", "columnCount"]);
      return { sheet, usedRange, nullable };
    });
    await context.sync();

    state.workbook = {
      activeSheet: active.name,
      activeSheetId: active.id,
      excelApi: ["1.1", "1.2", "1.4", "1.6", "1.7"].filter(supportsExcelApi),
      sheets: usedRanges.map(({ sheet, usedRange, nullable }) =>
        nullable && usedRange.isNullObject
          ? { name: sheet.name, usedRange: "", rowCount: 0, columnCount: 0 }
          : {
              name: sheet.name,
              usedRange: usedRange.address,
              rowCount: usedRange.rowCount,
              columnCount: usedRange.columnCount,
            },
      ),
    };
    state.selection = {
      address: selected.address,
      values: selectionSample.values,
      formulas: selectionSample.formulas,
      truncated: selectionTruncated,
      rowCount: selected.rowCount,
      columnCount: selected.columnCount,
    };

    setStatus("Ready");
    return { workbook: state.workbook, selection: state.selection };
  });
}

async function executeReadRange(rangeRef) {
  try {
    return await Excel.run(async (context) => {
      const range = rangeFromRef(context, rangeRef);
      range.load(["address", "rowCount", "columnCount"]);
      await context.sync();

      const truncated = range.rowCount > 300 || range.columnCount > 30;
      const target = truncated
        ? sizedRange(range, Math.min(range.rowCount, 300), Math.min(range.columnCount, 30))
        : range;
      target.load(["values", "formulas"]);
      await context.sync();

      const result = { range: range.address, values: target.values, formulas: target.formulas };
      if (truncated) result.truncated = true;
      return result;
    });
  } catch (error) {
    return { range: rangeRef, error: error.message };
  }
}

async function postChat(payload, options = {}) {
  const body = JSON.stringify(payload);
  if (new Blob([body]).size > 210 * 1024 * 1024) {
    throw new Error('This message exceeds the bridge request limit. Send fewer attachments or select a smaller worksheet range.');
  }
  const errors = [];
  for (const brokerUrl of brokerUrls) {
    let response;
    try {
      response = await fetch(`${brokerUrl}/api/chat`, {
        method: "POST",
        headers: bridgeHeaders({ "content-type": "application/json" }),
        body,
        signal: options.signal,
      });
    } catch (error) {
      if (error.name === "AbortError") throw error;
      errors.push(`${brokerUrl}: ${error.message}`);
      continue;
    }
    if (!response.ok) {
      const detail = await response.json().catch(() => ({}));
      throw new Error(detail.error || `Hermes bridge rejected the request (HTTP ${response.status}).`);
    }
    return response.json();
  }
  throw new Error(`Could not reach the local Hermes bridge. Tried ${errors.join(" | ")}`);
}

async function askHermes(prompt, filesToSend) {
  validateAttachmentSizes(filesToSend);
  const controller = new AbortController();
  state.controller = controller;
  const checkCanceled = () => {
    if (controller.signal.aborted) throw new Error("Canceled.");
  };
  const context = await readWorkbookContext();
  checkCanceled();
  const files = [];
  for (const file of filesToSend) {
    files.push(await fileToPayload(file));
    checkCanceled();
  }

  let toolResults = [];
  let parsedFiles = null;
  let response = null;

  // The model may ask to read ranges before answering; loop up to 5 read rounds.
  for (let loopCount = 0; loopCount < 6; loopCount += 1) {
    checkCanceled();
    const requestId = randomId("excel-request");
    state.activeRequestId = requestId;
    state.liveActivity = null;
    try {
      response = await postChat(
        {
          request_id: requestId,
          workbook_id: state.workbookId,
          conversation_id: state.conversationId,
          prompt,
          history: state.history.slice(-12),
          ...context,
          files: loopCount === 0 ? files : [],
          parsed_files: loopCount > 0 && parsedFiles ? parsedFiles : undefined,
          tool_results: toolResults.length ? toolResults : undefined,
          loop_count: loopCount,
        },
        { signal: controller.signal },
      );
    } catch (error) {
      if (error.name === "AbortError") throw new Error("Canceled.");
      throw error;
    }

    // A completed response may race Cancel even when fetch has already settled.
    checkCanceled();
    if (response.parsed_files) parsedFiles = response.parsed_files;
    const readActions = (response.actions || []).filter((action) => action && action.type === "read_range");
    if (!readActions.length || loopCount >= 5) {
      response.actions = (response.actions || []).filter((action) => action && action.type !== "read_range");
      response.executionGuard = { workbookId: state.workbookId, sheetId: context.workbook.activeSheetId,
        selection: JSON.parse(JSON.stringify(context.selection)) };
      return response;
    }

    setWorkStage(`Hermes is reading ${readActions.map((action) => action.range).join(", ")}...`);
    const reads = await Promise.all(readActions.map((action) => executeReadRange(action.range)));
    checkCanceled();
    toolResults = [...toolResults, ...reads];
  }
  return response;
}

async function verifyWrittenRange(address) {
  try {
    return await Excel.run(async (context) => {
      const range = rangeFromRef(context, address);
      range.load(["rowCount", "columnCount"]);
      await context.sync();
      const truncated = range.rowCount > 300 || range.columnCount > 30;
      const target = truncated
        ? sizedRange(range, Math.min(range.rowCount, 300), Math.min(range.columnCount, 30))
        : range;
      target.load("values");
      await context.sync();
      return { values: target.values, truncated };
    });
  } catch {
    return null;
  }
}

// Mirror of the broker's scanWrittenCells (kept in sync; tested in server.test.mjs).
function scanWrittenCells(values) {
  if (!Array.isArray(values)) return { errors: [], zeroFormulaColumns: [], ok: true };
  // Mirrors the broker's scanWrittenCells: require the error punctuation so labels
  // like "#NUMBER of units" are not mistaken for Excel error cells.
  const errorRegex = /^#(REF!|DIV\/0!|VALUE!|NUM!|NULL!|NAME\?|N\/A)(?![A-Za-z0-9])/i;
  const errors = [];
  const nonEmpty = {};
  const zeros = {};
  for (let r = 0; r < values.length; r += 1) {
    const row = values[r];
    if (!Array.isArray(row)) continue;
    for (let c = 0; c < row.length; c += 1) {
      const cell = row[c];
      const str = cell === null || cell === undefined ? "" : String(cell);
      if (str && errorRegex.test(str)) errors.push({ r, c, value: str });
      if (r === 0 || str === "") continue;
      nonEmpty[c] = (nonEmpty[c] || 0) + 1;
      if (cell === 0 || str === "0") zeros[c] = (zeros[c] || 0) + 1;
    }
  }
  const zeroFormulaColumns = [];
  for (const key of Object.keys(nonEmpty)) {
    const c = Number(key);
    if (nonEmpty[c] >= 2 && nonEmpty[c] === (zeros[c] || 0)) zeroFormulaColumns.push(c);
  }
  zeroFormulaColumns.sort((a, b) => a - b);
  return { errors, zeroFormulaColumns, ok: errors.length === 0 && zeroFormulaColumns.length === 0 };
}

function verificationWarning(address, scan) {
  const parts = [];
  if (scan.errors.length) parts.push(`${scan.errors.length} error cell(s)`);
  if (scan.zeroFormulaColumns.length) parts.push(`${scan.zeroFormulaColumns.length} all-zero column(s)`);
  return `Warning: ${address} shows ${parts.join(" and ")} — the formulas may not have landed correctly.`;
}

function cancelWork() {
  if (state.controller) {
    state.controller.abort();
    state.controller = null;
  }
  setStatus("Canceling...");
}

// `fill` completes short rows. A write into an existing sheet passes null, which Excel
// takes as "leave this cell alone"; an empty string would erase whatever is there.
function normalizeMatrix(values, fill = "") {
  if (!Array.isArray(values)) return [];
  const rows = values
    .filter((row) => Array.isArray(row))
    .map((row) =>
      row.map((cell) => {
        if (cell === null || ["string", "number", "boolean"].includes(typeof cell)) return cell;
        return String(cell);
      }),
    );
  const width = Math.max(0, ...rows.map((row) => row.length));
  return rows.map((row) => row.concat(Array(Math.max(0, width - row.length)).fill(fill)));
}

function parseStartCell(startCell) {
  const ref = String(startCell || state.selection?.address || "A1").trim();
  const bang = ref.lastIndexOf("!");
  // A sheet name with special chars is quoted and inner apostrophes are doubled,
  // e.g. 'Bob''s Data'!A1. Strip the outer quotes, then un-double '' → ' so
  // worksheets.getItem receives the real name ("Bob's Data") and doesn't throw.
  const sheetName =
    bang >= 0
      ? ref.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'")
      : state.workbook?.activeSheet;
  const address = bang >= 0 ? ref.slice(bang + 1) : ref;
  return { sheetName, address: address || "A1" };
}

function rangeFromRef(context, ref) {
  const { sheetName, address } = parseStartCell(ref);
  const sheet = sheetName
    ? context.workbook.worksheets.getItem(sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
  return sheet.getRange(address);
}

// Whole-column (A:A) / whole-row (1:1) ranges would format ~1M cells — reject so a
// stray model range can't freeze Excel or apply a conditional format to the grid.
function isUnboundedRange(ref) {
  const { address } = parseStartCell(ref);
  return /^[A-Za-z]{1,3}:[A-Za-z]{1,3}$/.test(address) || /^\d+:\d+$/.test(address);
}

function safeSheetName(name, fallback = "Hermes Output") {
  return String(name || fallback)
    .replace(/[\[\]:*?/\\]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 31) || fallback;
}

function excelNumberFormat(style, action) {
  const format = String(action.number_format || "").trim();
  if (format && !["number", "integer", "currency", "percent", "ratio", "text"].includes(format)) return format;
  const named = format || style;
  const symbol = action.currency_symbol || "$";
  const dp = Number.isFinite(Number(action.number_format_dp)) ? Number(action.number_format_dp) : 2;
  const decimals = dp > 0 ? `.${"0".repeat(dp)}` : "";
  if (named === "currency") return `${symbol}#,##0${decimals};[Red](${symbol}#,##0${decimals})`;
  if (named === "number") return `#,##0${decimals};[Red](#,##0${decimals})`;
  if (named === "integer") return "#,##0;[Red](#,##0)";
  if (named === "percent") return `0${decimals}%`;
  if (named === "ratio") return "0.0x";
  if (named === "text") return "@";
  return null;
}

function borderWeight(weight) {
  const normalized = String(weight || "thin").toLowerCase();
  if (normalized === "medium") return Excel.BorderWeight.medium;
  if (normalized === "thick") return Excel.BorderWeight.thick;
  return Excel.BorderWeight.thin;
}

function setBorder(format, edge, weight, color = "#9CA3AF") {
  const border = format.borders.getItem(edge);
  if (weight === "none") {
    border.style = Excel.BorderLineStyle.none;
    return;
  }
  border.style = Excel.BorderLineStyle.continuous;
  border.weight = borderWeight(weight);
  border.color = color;
}

function fillNumberFormat(range, format, rows, columns) {
  range.numberFormat = Array.from({ length: rows }, () => Array.from({ length: columns }, () => format));
}

function styleRange(range, rows, columns, action = {}) {
  const styles = Array.isArray(action.style) ? action.style : action.style ? [action.style] : [];
  const hasStyle = (name) => styles.includes(name);

  range.format.font.name = action.font_name || "Arial";
  range.format.font.size = action.font_size || 10;

  if (hasStyle("header")) {
    range.format.font.bold = true;
    range.format.font.color = "#FFFFFF";
    range.format.fill.color = "#1F4E78";
    range.format.horizontalAlignment = Excel.HorizontalAlignment.center;
    range.format.verticalAlignment = Excel.VerticalAlignment.center;
    range.format.wrapText = true;
  }
  if (hasStyle("total-row")) {
    range.format.font.bold = true;
    setBorder(range.format, Excel.BorderIndex.edgeTop, "thin", "#374151");
  }
  if (hasStyle("subtotal")) {
    range.format.font.bold = true;
    setBorder(range.format, Excel.BorderIndex.edgeTop, "thin", "#9CA3AF");
  }
  if (hasStyle("input")) {
    range.format.fill.color = "#FFF2CC";
    range.format.font.color = "#0000FF";
  }
  if (hasStyle("blank-section")) {
    range.format.fill.color = "#F3F4F6";
  }

  const numberStyle = styles.find((name) => ["number", "integer", "currency", "percent", "ratio", "text"].includes(name));
  const numberFormat = excelNumberFormat(numberStyle, action);
  if (numberFormat) fillNumberFormat(range, numberFormat, rows, columns);

  if (typeof action.bold === "boolean") range.format.font.bold = action.bold;
  if (typeof action.italic === "boolean") range.format.font.italic = action.italic;
  if (typeof action.underline === "boolean") range.format.font.underline = action.underline ? "Single" : "None";
  if (action.font_color) range.format.font.color = String(action.font_color);
  if (action.fill_color) range.format.fill.color = String(action.fill_color);
  if (action.horizontal_alignment) range.format.horizontalAlignment = action.horizontal_alignment;
  if (action.vertical_alignment) range.format.verticalAlignment = action.vertical_alignment;
  if (typeof action.wrap_text === "boolean") range.format.wrapText = action.wrap_text;
  if (Number.isFinite(Number(action.column_width))) range.format.columnWidth = Number(action.column_width) * 7.2;
  if (Number.isFinite(Number(action.row_height))) range.format.rowHeight = Number(action.row_height);

  const borderColor = action.border_color || "#9CA3AF";
  if (action.borders) {
    for (const edge of [
      Excel.BorderIndex.edgeTop,
      Excel.BorderIndex.edgeBottom,
      Excel.BorderIndex.edgeLeft,
      Excel.BorderIndex.edgeRight,
      Excel.BorderIndex.insideHorizontal,
      Excel.BorderIndex.insideVertical,
    ]) {
      setBorder(range.format, edge, action.borders, borderColor);
    }
  }
  if (action.border_top) setBorder(range.format, Excel.BorderIndex.edgeTop, action.border_top, borderColor);
  if (action.border_bottom) setBorder(range.format, Excel.BorderIndex.edgeBottom, action.border_bottom, borderColor);
  if (action.border_left) setBorder(range.format, Excel.BorderIndex.edgeLeft, action.border_left, borderColor);
  if (action.border_right) setBorder(range.format, Excel.BorderIndex.edgeRight, action.border_right, borderColor);

  if (action.auto_fit !== false && supportsExcelApi("1.2")) {
    range.format.autofitColumns();
    range.format.autofitRows();
  }
}

function applyProfessionalTableFormat(sheet, target, values) {
  const rowCount = values.length;
  const columnCount = Math.max(...values.map((row) => row.length));
  styleRange(target, rowCount, columnCount, { borders: "thin", auto_fit: true });

  const header = sizedRange(target, 1, columnCount);
  styleRange(header, 1, columnCount, { style: "header", auto_fit: true });

  values.forEach((row, index) => {
    const labelText = row.map((cell) => String(cell ?? "").toLowerCase()).join(" ");
    if (index > 0 && /\b(total|net income|gross profit|ebitda|ending balance)\b/.test(labelText)) {
      const totalRow = sizedRange(target.getCell(index, 0), 1, columnCount);
      styleRange(totalRow, 1, columnCount, { style: "total-row", auto_fit: true });
    }
  });

  if (rowCount > 1 && columnCount > 1) {
    const body = sizedRange(target.getCell(1, 1), rowCount - 1, columnCount - 1);
    fillNumberFormat(body, '#,##0.00;[Red](#,##0.00);"-"', rowCount - 1, columnCount - 1);
  }

  if (supportsExcelApi("1.7")) sheet.freezePanes.freezeRows(1);
}

// A change Hermes can't programmatically reverse (formatting, conditional format,
// or model-authored Office.js). Sits on the stack so a later Undo announces it
// instead of silently reverting an unrelated earlier write.
function pushNonUndoable(type) {
  state.undoStack.push({ kind: "non_undoable", type });
  if (state.undoStack.length > 10) state.undoStack.shift();
}

async function undoLast() {
  if (state.sending || state.undoing) return;
  if (!state.undoStack.length) {
    addMessage("hermes", "Nothing to undo.", false);
    return;
  }
  state.undoing = true;
  const record = state.undoStack.pop();
  try {
    if (record.kind === "non_undoable") {
      // Don't cascade into an earlier write — that would revert something the user
      // didn't ask to undo. Tell them to use Excel's own Undo instead.
      addMessage(
        "hermes",
        `The last change (${record.type.replace(/_/g, " ")}) can't be undone by Hermes — use Excel's Undo (Ctrl+Z) for it.`,
      );
    } else if (record.kind === "write_cells") {
      if (!record.after || !record.worksheetId) {
        state.undoStack.push(record);
        addMessage("hermes", "Undo refused: this older change has no worksheet identity or after-image. No cells were restored.");
        return;
      }
      const restored = await Excel.run(async (context) => {
        const range = rangeFromRef(context, record.address);
        range.load(["formulas", "numberFormat"]);
        range.worksheet.load("id");
        await context.sync();
        if (range.worksheet.id !== record.worksheetId ||
            stableMatrix(range.formulas) !== stableMatrix(record.after.formulas) ||
            stableMatrix(range.numberFormat) !== stableMatrix(record.after.numberFormat)) return false;
        range.formulas = record.formulas;
        range.numberFormat = record.after.numberFormat;
        await context.sync();
        return true;
      });
      if (!restored) {
        state.undoStack.push(record);
        addMessage("hermes", "Undo refused: the target was edited or replaced after Hermes wrote it. No cells were restored.");
        return;
      }
      addMessage("hermes", `Undid the last write: restored ${record.address}. Existing formatting was preserved.`);
    } else if (record.kind === "format_cells") {
      const restored = await Excel.run(async context => {
        const range = rangeFromRef(context, record.after.address);
        const current = await formattingSnapshot(context, range);
        if (JSON.stringify(current) !== JSON.stringify(record.after)) return false;
        restoreFormatting(range, record.before);
        await context.sync();
        return true;
      });
      if (!restored) {
        state.undoStack.push(record);
        addMessage("hermes", "Undo refused: the formatted cells or their layout were changed after Hermes. No formatting was restored.");
        return;
      }
      addMessage("hermes", `Restored formatting on ${record.before.address}.`);
    } else if (record.kind === "layout") {
      const restored = await Excel.run(async context => {
        const range = rangeFromRef(context, record.address);
        range.worksheet.load("id");
        const cells = record.after.map((_, i) => range.getCell(record.field === "rowHeight" ? i : 0, record.field === "columnWidth" ? i : 0));
        cells.forEach(cell => cell.format.load(record.field));
        await context.sync();
        if (range.worksheet.id !== record.worksheetId || cells.some((cell, i) => cell.format[record.field] !== record.after[i])) return false;
        cells.forEach((cell, i) => { cell.format[record.field] = record.before[i]; });
        await context.sync();
        return true;
      });
      if (!restored) { state.undoStack.push(record); addMessage("hermes", "Undo refused: row or column sizing changed after Hermes."); return; }
      addMessage("hermes", `Restored sizing on ${record.address}.`);
    } else if (record.kind === "create_sheet") {
      // Legacy in-memory records are never auto-deleted: formulas alone cannot
      // prove that tables, charts, comments, formatting, or sheet settings are unchanged.
      addMessage("hermes", `Hermes will not auto-delete the created sheet "${record.name}". Delete it manually if you no longer want it.`);
      return;
    }
    saveChatHistory();
  } catch (error) {
    if (["write_cells", "format_cells", "layout"].includes(record.kind) && state.undoStack[state.undoStack.length - 1] !== record) {
      state.undoStack.push(record);
    }
    addMessage("hermes", `Undo failed: ${error.message}`);
  } finally {
    state.undoing = false;
  }
}

const isFormula = (cell) => typeof cell === "string" && cell.startsWith("=");
const isUntouched = (cell) => cell === null || cell === undefined;

function columnLetters(index) {
  let letters = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

function listCells(cells) {
  const names = cells.slice(0, 5).map(({ row, column }) => `${columnLetters(column)}${row + 1}`).join(", ");
  return cells.length > 5 ? `${names} and ${cells.length - 5} more` : names;
}

// Excel rewrites a formula's spelling (case, spaces), never the cells it names.
function formulaRefs(formula) {
  return (String(formula).toUpperCase().match(/\$?[A-Z]{1,3}\$?\d{1,7}(?![\w(])/g) || []).join(" ");
}

// What a write would replace. `sent` and `before` cover the same cells.
function findReplaced(sent, before, top, left) {
  const replaced = [];
  sent.forEach((row, r) => row.forEach((cell, c) => {
    const old = before[r]?.[c] ?? "";
    if (isUntouched(cell) || old === "" || old === cell) return;
    replaced.push({ row: top + r, column: left + c, wasFormula: isFormula(old), staysFormula: isFormula(cell) });
  }));
  return replaced;
}

// Why a write must not happen, or "" when it may. Nothing filled is replaced when the
// model said so, and a formula is never turned into a plain value unless it was asked for.
function overwriteRefusal(allowOverwrite, replaced, address) {
  if (allowOverwrite === true) return "";
  const blocked = allowOverwrite === false ? replaced : replaced.filter((cell) => cell.wasFormula && !cell.staysFormula);
  if (!blocked.length) return "";
  const formulas = blocked.filter((cell) => cell.wasFormula);
  const what = formulas.length ? `${listCells(formulas)} already ${formulas.length === 1 ? "holds a formula" : "hold formulas"}`
    : `${listCells(blocked)} already ${blocked.length === 1 ? "holds something" : "hold something"}`;
  return `Nothing was written to ${address}: ${what}. Say that it should be replaced if that is what you want.`;
}

// The block around a write that is compared before and after it.
const NEARBY_CELLS = 10;
const LAST_ROW = 1048575;
const LAST_COLUMN = 16383;

function nearbyBlock(top, left, rows, columns) {
  const firstRow = Math.max(0, top - NEARBY_CELLS), firstColumn = Math.max(0, left - NEARBY_CELLS);
  return { firstRow, firstColumn,
    lastRow: Math.min(LAST_ROW, top + rows - 1 + NEARBY_CELLS),
    lastColumn: Math.min(LAST_COLUMN, left + columns - 1 + NEARBY_CELLS) };
}

function blockRange(sheet, block) {
  return sheet.getCell(block.firstRow, block.firstColumn).getBoundingRect(sheet.getCell(block.lastRow, block.lastColumn));
}

// Compares what was sent with what the sheet holds now: every written cell, and every cell
// nearby that was not part of the write.
function compareWrite({ sent, top, left, landed, landedValues, block, before, after }) {
  const wrong = [], asText = [], formulasChanged = [], valuesChanged = [];
  let formulasNearby = 0;
  sent.forEach((row, r) => row.forEach((cell, c) => {
    if (isUntouched(cell)) return;
    const now = landed[r]?.[c] ?? "", at = { row: top + r, column: left + c };
    if (isFormula(cell)) {
      if (!isFormula(now) || formulaRefs(now) !== formulaRefs(cell)) wrong.push(at);
      else if (landedValues[r]?.[c] === now) asText.push(at); // A cell formatted as text shows the formula itself.
    } else if (typeof cell === "string") {
      // Excel turns text such as "5" or a date into a number, so only a loss counts here.
      if ((cell === "") !== (now === "") || isFormula(now)) wrong.push(at);
    } else if (now !== cell && String(now).toLowerCase() !== String(cell).toLowerCase()) wrong.push(at);
  }));
  before.forEach((row, r) => row.forEach((old, c) => {
    const at = { row: block.firstRow + r, column: block.firstColumn + c };
    const inside = sent[at.row - top];
    if (inside && at.column >= left && !isUntouched(inside[at.column - left])) return;
    const now = after[r]?.[c] ?? "";
    if (isFormula(old)) formulasNearby += 1;
    if (old === now) return;
    (isFormula(old) || isFormula(now) ? formulasChanged : valuesChanged).push(at);
  }));
  return { wrong, asText, formulasChanged, valuesChanged, formulasNearby };
}

function describeCheck({ wrong, asText, formulasChanged, valuesChanged, formulasNearby }) {
  const lines = [];
  if (wrong.length) lines.push(`Warning: ${listCells(wrong)} did not end up as sent. Check them, or use Undo.`);
  if (asText.length) lines.push(`Warning: ${listCells(asText)} is formatted as text, so Excel shows the formula instead of its result.`);
  if (formulasChanged.length) lines.push(`Warning: formulas next to this edit changed: ${listCells(formulasChanged)}. Check them, or use Undo.`);
  if (valuesChanged.length) lines.push(`Note: values next to this edit changed too: ${listCells(valuesChanged)}. A formula that fills several cells can do that.`);
  if (!lines.length) {
    lines.push(formulasNearby
      ? `Checked: the cells are as sent, and the ${formulasNearby === 1 ? "formula" : `${formulasNearby} formulas`} nearby did not change.`
      : "Checked: the cells are as sent, and nothing nearby changed.");
  }
  return lines;
}

async function writeCellsAction(action) {
  const values = normalizeMatrix(action.values || action.table, null);
  if (!values.length) return null;

  return Excel.run(async (context) => {
    const start = rangeFromRef(context, action.start_cell || action.startCell);
    const columns = Math.max(...values.map((row) => row.length));
    const target = sizedRange(start, values.length, columns);
    target.load(["address", "formulas", "numberFormat", "rowIndex", "columnIndex"]);
    target.worksheet.load("id");
    await context.sync();
    const top = target.rowIndex, left = target.columnIndex;
    const record = { kind: "write_cells", address: target.address, worksheetId: target.worksheet.id,
      formulas: target.formulas.map((row) => [...row]), numberFormat: target.numberFormat.map((row) => [...row]) };

    const replaced = findReplaced(values, record.formulas, top, left);
    const refusal = overwriteRefusal(action.allow_overwrite, replaced, target.address);
    if (refusal) throw Object.assign(new Error(refusal), { refused: true });

    const block = nearbyBlock(top, left, values.length, columns);
    const nearby = blockRange(target.worksheet, block);
    nearby.load("formulas");
    await context.sync();
    const before = nearby.formulas.map((row) => [...row]);

    // In-place writes change content only. Keep fonts, fills, borders and layout
    // intact; explicit formatting actions remain separate non-undoable steps.
    target.values = values;
    target.numberFormat = record.numberFormat;
    let checks;
    try {
      await context.sync();
      target.load(["formulas", "values", "numberFormat"]);
      nearby.load("formulas");
      await context.sync();
      record.after = { formulas: target.formulas.map((row) => [...row]), numberFormat: target.numberFormat.map((row) => [...row]) };
      // Undo puts back only the cells this write touched.
      record.formulas = record.formulas.map((row, r) => row.map((cell, c) => (isUntouched(values[r][c]) ? null : cell)));
      state.undoStack.push(record);
      if (state.undoStack.length > 10) state.undoStack.shift();
      checks = describeCheck(compareWrite({ sent: values, top, left, landed: record.after.formulas,
        landedValues: target.values, block, before, after: nearby.formulas }));
    } catch (error) {
      pushNonUndoable("write whose completion could not be verified");
      throw error;
    }
    const lostFormulas = replaced.filter((cell) => cell.wasFormula);
    const lines = [`Wrote ${values.length} row(s) to ${target.address}. Existing formatting was preserved.`];
    if (lostFormulas.length) lines.push(`Replaced ${lostFormulas.length === 1 ? "the formula" : "formulas"} in ${listCells(lostFormulas)}. Undo brings ${lostFormulas.length === 1 ? "it" : "them"} back.`);
    return { status: [...lines, ...checks].join(" "), address: target.address };
  });
}

async function createSheetAction(action) {
  const values = normalizeMatrix(action.values || action.table);
  if (!values.length) return null;

  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();

    const baseName = safeSheetName(action.name || action.sheet_name || action.sheetName);
    const existing = new Set(sheets.items.map((sheet) => sheet.name.toLowerCase()));
    let name = baseName;
    for (let index = 2; existing.has(name.toLowerCase()); index += 1) {
      name = safeSheetName(`${baseName.slice(0, 27)} ${index}`);
    }

    const sheet = sheets.add(name);
    const target = sizedRange(sheet.getRange("A1"), values.length, Math.max(...values.map((row) => row.length)));
    target.values = values;
    applyProfessionalTableFormat(sheet, target, values);
    sheet.activate();
    target.load("address");
    await context.sync();
    // formulas preserves both literal values and formula text, giving Undo a
    // stable fingerprint so it never deletes a sheet the user edited later.
    target.load("formulas");
    await context.sync();
    pushNonUndoable(`created sheet ${name}; delete it manually if unwanted`);
    return { status: `Created ${name} and wrote ${values.length} row(s) to ${target.address}.`, address: target.address };
  });
}

// Bounded snapshots of the properties our formatter can change. Structural
// deletion/merge/sort still retain barriers: they need a richer Office restore API.
async function formattingSnapshot(context, range) {
  range.load(["address", "rowCount", "columnCount"]);
  range.worksheet.load("id");
  await context.sync();
  if (range.rowCount * range.columnCount > 1000) throw new Error("Undo-safe formatting is limited to 1,000 cells per action; use smaller ranges.");
  range.load(["formulas", "numberFormat"]);
  const cells = [];
  const layoutKeys = ["horizontalAlignment", "verticalAlignment", "wrapText"];
  if (supportsExcelApi("1.2")) layoutKeys.push("rowHeight", "columnWidth");
  const edges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
  for (let r = 0; r < range.rowCount; r++) for (let c = 0; c < range.columnCount; c++) {
    const cell = range.getCell(r, c), format = cell.format;
    format.load(layoutKeys);
    format.font.load(["name", "size", "bold", "italic", "underline", "color"]);
    format.fill.load("color");
    const borders = edges.map(edge => { const border = format.borders.getItem(edge); border.load(["style", "weight", "color"]); return border; });
    cells.push({ r, c, format, borders });
  }
  await context.sync();
  return { address: range.address, worksheetId: range.worksheet.id,
    formulas: JSON.parse(JSON.stringify(range.formulas)), numberFormat: JSON.parse(JSON.stringify(range.numberFormat)),
    cells: cells.map(({ r, c, format, borders }) => ({ r, c,
      font: Object.fromEntries(["name", "size", "bold", "italic", "underline", "color"].map(key => [key, format.font[key]])),
      fill: format.fill.color,
      layout: Object.fromEntries(layoutKeys.map(key => [key, format[key]])),
      borders: borders.map(border => ({ style: border.style, weight: border.weight, color: border.color })) })) };
}

function restoreFormatting(range, snapshot) {
  range.numberFormat = snapshot.numberFormat;
  for (const item of snapshot.cells) {
    const format = range.getCell(item.r, item.c).format;
    Object.assign(format.font, item.font);
    if (item.fill) format.fill.color = item.fill; else format.fill.clear();
    Object.assign(format, item.layout);
    ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"].forEach((edge, i) => Object.assign(format.borders.getItem(edge), item.borders[i]));
  }
}

async function formatCellsAction(action) {
  if (isUnboundedRange(action.range)) {
    throw new Error(`"${action.range}" is an unbounded whole-column/row range; use a bounded range like Sheet1!A2:D100.`);
  }
  return Excel.run(async (context) => {
    const range = rangeFromRef(context, action.range);
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    const before = await formattingSnapshot(context, range);
    try {
      styleRange(range, range.rowCount, range.columnCount, action);
      await context.sync();
      const after = await formattingSnapshot(context, range);
      state.undoStack.push({ kind: "format_cells", before, after });
      if (state.undoStack.length > 10) state.undoStack.shift();
    } catch (error) {
      pushNonUndoable("formatting whose completion could not be verified");
      throw error;
    }
    return `Formatted ${range.address}.`;
  });
}

function conditionalOperator(name) {
  const map = {
    lessThan: Excel.ConditionalCellValueOperator.lessThan,
    lessThanOrEqual: Excel.ConditionalCellValueOperator.lessThanOrEqual,
    greaterThan: Excel.ConditionalCellValueOperator.greaterThan,
    greaterThanOrEqual: Excel.ConditionalCellValueOperator.greaterThanOrEqual,
    equalTo: Excel.ConditionalCellValueOperator.equalTo,
    notEqualTo: Excel.ConditionalCellValueOperator.notEqualTo,
    between: Excel.ConditionalCellValueOperator.between,
    notBetween: Excel.ConditionalCellValueOperator.notBetween,
  };
  return map[name] || Excel.ConditionalCellValueOperator.lessThan;
}

// A cell-value rule formula is an Excel expression; a bare number string works.
function conditionalFormula(value) {
  if (value === null || value === undefined || value === "") return "0";
  return String(value);
}

async function conditionalFormatAction(action) {
  if (isUnboundedRange(action.range)) {
    throw new Error(`"${action.range}" is an unbounded whole-column/row range; use a bounded range like Sheet1!G2:G100.`);
  }
  return Excel.run(async (context) => {
    const range = rangeFromRef(context, action.range);
    const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.cellValue);
    if (action.fill_color) cf.cellValue.format.fill.color = String(action.fill_color);
    if (action.font_color) cf.cellValue.format.font.color = String(action.font_color);
    const operator = conditionalOperator(action.operator);
    const rule = { operator, formula1: conditionalFormula(action.value) };
    if (
      operator === Excel.ConditionalCellValueOperator.between ||
      operator === Excel.ConditionalCellValueOperator.notBetween
    ) {
      rule.formula2 = conditionalFormula(action.value2 ?? action.value);
    }
    cf.cellValue.rule = rule;
    await context.sync();
    return `Applied conditional formatting to ${action.range}.`;
  });
}

// ── Structured structural operations ────────────────────────────────────────
// These replace the old execute_office_js / new Function path: each is a fixed,
// audited Office.js call, so the pane never evals model-authored code (the CSP
// has no 'unsafe-eval'). The broker validates/normalizes every field first.

function worksheetFor(context, name) {
  return name ? context.workbook.worksheets.getItem(name) : context.workbook.worksheets.getActiveWorksheet();
}

async function mergeCellsAction(action) {
  if (isUnboundedRange(action.range)) {
    throw new Error(`"${action.range}" is unbounded; merge a specific range like A1:D1.`);
  }
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).merge(action.across === true);
    await context.sync();
    return `Merged ${action.range}.`;
  });
}

async function unmergeCellsAction(action) {
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).unmerge();
    await context.sync();
    return `Unmerged ${action.range}.`;
  });
}

async function insertCellsAction(action, axis) {
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).insert(
      axis === "rows" ? Excel.InsertShiftDirection.down : Excel.InsertShiftDirection.right,
    );
    await context.sync();
    return `Inserted ${axis} at ${action.range}.`;
  });
}

async function deleteCellsAction(action, axis) {
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).delete(
      axis === "rows" ? Excel.DeleteShiftDirection.up : Excel.DeleteShiftDirection.left,
    );
    await context.sync();
    return `Deleted ${axis} at ${action.range}.`;
  });
}

async function setSizeAction(action) {
  return Excel.run(async (context) => {
    const range = rangeFromRef(context, action.range);
    const field = action.type === "set_column_width" ? "columnWidth" : "rowHeight";
    range.load(["address", "rowCount", "columnCount"]); range.worksheet.load("id");
    await context.sync();
    const count = field === "columnWidth" ? range.columnCount : range.rowCount;
    if (count > 1000) throw new Error("Undo-safe sizing is limited to 1,000 rows or columns per action.");
    const cells = Array.from({ length: count }, (_, i) => range.getCell(field === "rowHeight" ? i : 0, field === "columnWidth" ? i : 0));
    cells.forEach(cell => cell.format.load(field)); await context.sync();
    const before = cells.map(cell => cell.format[field]);
    try {
      range.format[field] = action.size;
      await context.sync(); cells.forEach(cell => cell.format.load(field)); await context.sync();
      state.undoStack.push({ kind: "layout", address: range.address, worksheetId: range.worksheet.id, field, before, after: cells.map(cell => cell.format[field]) });
      if (state.undoStack.length > 10) state.undoStack.shift();
    } catch (error) { pushNonUndoable("sizing whose completion could not be verified"); throw error; }
    return `Set ${action.type === "set_column_width" ? "column width" : "row height"} on ${action.range}.`;
  });
}

async function freezePanesAction(action) {
  return Excel.run(async (context) => {
    const sheet = worksheetFor(context, action.sheet);
    if (action.rows) sheet.freezePanes.freezeRows(action.rows);
    if (action.columns) sheet.freezePanes.freezeColumns(action.columns);
    await context.sync();
    const parts = [action.rows ? `${action.rows} row(s)` : "", action.columns ? `${action.columns} column(s)` : ""].filter(Boolean);
    return `Froze ${parts.join(" and ")}.`;
  });
}

async function unfreezePanesAction(action) {
  return Excel.run(async (context) => {
    worksheetFor(context, action.sheet).freezePanes.unfreeze();
    await context.sync();
    return "Unfroze panes.";
  });
}

async function autofitAction(action) {
  return Excel.run(async (context) => {
    const range = rangeFromRef(context, action.range);
    if (action.columns) range.format.autofitColumns();
    if (action.rows) range.format.autofitRows();
    await context.sync();
    return `Autofit ${action.range}.`;
  });
}

async function renameSheetAction(action) {
  return Excel.run(async (context) => {
    worksheetFor(context, action.from).name = action.to;
    await context.sync();
    return `Renamed sheet to "${action.to}".`;
  });
}

async function deleteSheetAction(action) {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const sheet = sheets.items.find((item) => item.name.toLowerCase() === action.name.toLowerCase());
    if (!sheet) return `Sheet "${action.name}" was not found.`;
    sheet.delete();
    await context.sync();
    return `Deleted sheet "${action.name}".`;
  });
}

async function sortRangeAction(action) {
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).sort.apply(
      [{ key: action.column, ascending: action.ascending }],
      false,
      action.has_header,
    );
    await context.sync();
    return `Sorted ${action.range}.`;
  });
}

async function clearRangeAction(action) {
  const map = { contents: Excel.ClearApplyTo.contents, formats: Excel.ClearApplyTo.formats, all: Excel.ClearApplyTo.all };
  return Excel.run(async (context) => {
    rangeFromRef(context, action.range).clear(map[action.target] || Excel.ClearApplyTo.contents);
    await context.sync();
    return `Cleared ${action.target} of ${action.range}.`;
  });
}

// Dispatch table: action type → handler. Every entry is a fixed Office.js call.
const STRUCTURAL_ACTIONS = {
  merge_cells: (action) => mergeCellsAction(action),
  unmerge_cells: (action) => unmergeCellsAction(action),
  insert_rows: (action) => insertCellsAction(action, "rows"),
  insert_columns: (action) => insertCellsAction(action, "columns"),
  delete_rows: (action) => deleteCellsAction(action, "rows"),
  delete_columns: (action) => deleteCellsAction(action, "columns"),
  set_column_width: (action) => setSizeAction(action),
  set_row_height: (action) => setSizeAction(action),
  freeze_panes: (action) => freezePanesAction(action),
  unfreeze_panes: (action) => unfreezePanesAction(action),
  autofit: (action) => autofitAction(action),
  rename_sheet: (action) => renameSheetAction(action),
  delete_sheet: (action) => deleteSheetAction(action),
  sort_range: (action) => sortRangeAction(action),
  clear_range: (action) => clearRangeAction(action),
};

function actionsFromLegacyWrite(write) {
  if (!write || write.mode === "none") return [];
  const values = write.table || write.values;
  if (write.mode === "new_sheet") {
    return [{ type: "create_sheet", name: write.name || "Hermes Output", values }];
  }
  if (write.mode === "selection") {
    return [{ type: "write_cells", start_cell: state.selection?.address || "A1", values }];
  }
  return [];
}

async function runWorkbookActions(result) {
  const actions = Array.isArray(result.actions) ? result.actions : actionsFromLegacyWrite(result.write);
  assertCompatibleActions(actions);
  const statusLines = [];
  let nonUndoableApplied = false;
  for (const action of actions) {
    if (!action || typeof action !== "object") continue;
    if (action.type === "conditional_format" || (STRUCTURAL_ACTIONS[action.type] && !["set_column_width", "set_row_height"].includes(action.type))) {
      nonUndoableApplied = true; // Preserve the Undo barrier even after a partial failure.
    }
    // One bad action must not abort the rest or mask the statuses of writes that
    // already succeeded.
    try {
      if (action.type === "write_cells" || action.type === "create_sheet") {
        const res = action.type === "write_cells" ? await writeCellsAction(action) : await createSheetAction(action);
        if (!res) continue;
        statusLines.push(res.status);
        // Re-read what we just wrote and warn if formulas didn't land (error cells / all-zero columns).
        const verified = await verifyWrittenRange(res.address);
        if (verified && verified.values) {
          const scan = scanWrittenCells(verified.values);
          if (!scan.ok) statusLines.push(verificationWarning(res.address, scan));
          else if (verified.truncated)
            statusLines.push(`Spot-checked the first 300×30 cells of ${res.address}; cells beyond that weren't re-verified.`);
        }
      }
      if (action.type === "format_cells") {
        statusLines.push(await formatCellsAction(action));
      }
      if (action.type === "conditional_format") {
        statusLines.push(await conditionalFormatAction(action));
      }
      if (STRUCTURAL_ACTIONS[action.type]) {
        statusLines.push(await STRUCTURAL_ACTIONS[action.type](action));
      }
      if (action.type === "unsupported") {
        statusLines.push(
          `Hermes proposed a custom script ("${action.explanation}"), which the add-in no longer runs. Ask for it as a specific operation (merge, sort, insert/delete rows or columns, freeze, clear, rename/delete sheet, etc.).`,
        );
      }
      if (action.type === "export") statusLines.push(await exportAction(action));
    } catch (error) {
      if (error.refused) {
        // What follows usually builds on this write (formatting it, totals below it).
        const left = actions.length - actions.indexOf(action) - 1;
        statusLines.push(left ? `${error.message} The ${left === 1 ? "step" : `${left} steps`} after it did not run either.` : error.message);
        break;
      }
      if (["create_sheet", "format_cells", "set_column_width", "set_row_height"].includes(action.type)) nonUndoableApplied = true;
      statusLines.push(`One step failed (${action.type}): ${error.message} — other changes were still applied.`);
    }
  }
  // One barrier per apply guards any earlier write from a surprise Undo (see undoLast).
  if (nonUndoableApplied) pushNonUndoable("formatting / scripted change");
  return statusLines.filter(Boolean);
}

async function exportAction(action) {
  try {
    for (const brokerUrl of brokerUrls) {
      try {
        const response = await fetch(`${brokerUrl}/api/export`, {
          method: "POST",
          headers: bridgeHeaders({ "content-type": "application/json" }),
          body: JSON.stringify({ name: action.name, values: action.values || action.table }),
        });
        if (!response.ok) continue;
        const data = await response.json();
        return `Exported a CSV to ${data.path || "the add-in exports folder"}.`;
      } catch {}
    }
  } catch {}
  return "Could not write the CSV export.";
}

function fileStatusLines(result) {
  const files = Array.isArray(result.files) ? result.files : [];
  return files
    .filter((file) => file?.name)
    .map((file) => {
      if (file.extraction_status === "parsed") {
        const coverage = file.coverage;
        return coverage ? `${file.name}: ${coverage.supplied_chars.toLocaleString()} of ${coverage.extracted_chars.toLocaleString()} extracted characters supplied to Hermes${coverage.partial ? " (partial coverage)" : ""}.`
          : `${file.name}: read with ${file.extraction_method || "parser"}.`;
      }
      if (file.extraction_status === "failed") {
        return `${file.name}: not readable (${file.extraction_error || "parser failed"}).`;
      }
      return `${file.name}: attached.`;
    });
}

function wireDropzone() {
  const hasFiles = (event) => Array.from(event.dataTransfer?.types || []).includes("Files");
  const preventFileOpen = (event) => {
    if (!hasFiles(event)) return;
    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = "copy";
  };
  const claimFileDrop = (event) => {
    preventFileOpen(event);
    if (hasFiles(event)) event.stopPropagation();
  };
  const setDragging = (isDragging) => {
    els.dropzone.classList.toggle("dragover", isDragging);
    els.chatForm.classList.toggle("dragover", isDragging);
  };
  const addDropTarget = (target) => {
    for (const eventName of ["dragenter", "dragover"]) {
      target.addEventListener(eventName, (event) => {
        claimFileDrop(event);
        if (hasFiles(event)) setDragging(true);
      });
    }
    for (const eventName of ["dragleave", "dragend"]) {
      target.addEventListener(eventName, (event) => {
        if (hasFiles(event)) setDragging(false);
      });
    }
    target.addEventListener("drop", (event) => {
      claimFileDrop(event);
      setDragging(false);
      addFiles(event.dataTransfer?.files);
    });
  };

  // Office's webview may otherwise navigate/open the dropped file.
  for (const eventName of ["dragenter", "dragover", "drop"]) {
    window.addEventListener(eventName, preventFileOpen, true);
    document.addEventListener(eventName, preventFileOpen, true);
  }

  addDropTarget(document.body);
  addDropTarget(els.chatForm);
  addDropTarget(els.prompt);
  addDropTarget(els.messages);
  addDropTarget(els.dropzone);
  addDropTarget(els.fileInput);
  els.fileInput.addEventListener("change", (event) => addFiles(event.target.files));
}

async function assertExecutionContext(guard) {
  if (!guard) return; // Legacy/test callers do not represent a delayed request.
  if (guard.workbookId !== state.workbookId) throw new Error("Workbook changed while Hermes was working. Send the request again.");
  await Excel.run(async context => {
    const active = context.workbook.worksheets.getActiveWorksheet();
    active.load("id");
    const target = rangeFromRef(context, guard.selection.address);
    const sample = sizedRange(target, Math.min(guard.selection.rowCount, 100), Math.min(guard.selection.columnCount, 16));
    sample.load("formulas");
    await context.sync();
    if (active.id !== guard.sheetId || stableMatrix(sample.formulas) !== stableMatrix(guard.selection.formulas)) {
      throw new Error("The selected sheet or cells changed while Hermes was working. No actions were applied; send the request again.");
    }
  });
}

async function applyResultAndRecord(result, filesToSend, fileLines) {
  await assertExecutionContext(result.executionGuard);
  const statusLines = await runWorkbookActions(result);
  recordAppliedResult(result, filesToSend, fileLines, statusLines);
}

function recordAppliedResult(result, filesToSend, fileLines, statusLines) {
  if (statusLines.length) addMessage("hermes", statusLines.join("\n"));
  state.history.push({
    role: "assistant",
    content: [result.message || "Done.", ...fileLines, ...statusLines].filter(Boolean).join("\n"),
  });
  if (state.history.length > 40) state.history = state.history.slice(-40);
  saveChatHistory();
  if (filesToSend.length) state.lastSentFiles = filesToSend;
  if (filesToSend.length) clearFiles();
}

function wireActions() {
  els.prompt.addEventListener("keydown", (event) => {
    // Don't submit mid-IME-composition (CJK/accented input commits with Enter).
    if (event.isComposing || event.keyCode === 229) return;
    if (event.key === "Enter" && !event.shiftKey) {
      event.preventDefault();
      els.chatForm.requestSubmit();
    }
  });

  els.undoButton.addEventListener("click", undoLast);
  els.clearButton.addEventListener("click", clearChat);
  if (els.cancelButton) els.cancelButton.addEventListener("click", cancelWork);
  els.chatForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (state.sending || state.undoing) return;
    const prompt = els.prompt.value.trim();
    if (!prompt) return;
    const health = await checkBridgeHealth(false);
    if (!health) {
      addMessage("hermes", "I cannot reach the local Hermes bridge right now. Restart the Hermes bridge window, then reopen this pane.");
      return;
    }
    const filesToSend = state.files.length ? [...state.files] : wantsPriorFiles(prompt) ? [...state.lastSentFiles] : [];
    const fileDescription = describeFiles(filesToSend);
    const reusedFiles = !state.files.length && filesToSend.length;
    const userText = fileDescription
      ? `${prompt}\n\n${reusedFiles ? "Using previous attachment" : "Attached"}: ${fileDescription}`
      : prompt;
    addMessage("user", userText);
    state.history.push({ role: "user", content: userText });
    els.prompt.value = "";
    state.sending = true;
    startWorkIndicator(filesToSend);
    try {
      const result = await askHermes(prompt, filesToSend);
      addMessage("hermes", result.message || "Done.");
      const fileLines = fileStatusLines(result);
      if (fileLines.length) addMessage("hermes", fileLines.join("\n"));

      // The validated action response is applied directly; there is no approval stage.
      setWorkStage("Applying workbook output...");
      await applyResultAndRecord(result, filesToSend, fileLines);
      stopWorkIndicator("Ready");
    } catch (error) {
      stopWorkIndicator(error.message === "Canceled." ? "Canceled" : "Error");
      addMessage("hermes", error.message === "Canceled." ? "Canceled." : `Error: ${error.message}`);
      state.history.push({ role: "assistant", content: error.message === "Canceled." ? "Canceled." : `Error: ${error.message}` });
      saveChatHistory();
    } finally {
      state.sending = false;
      state.controller = null;
      els.sendButton.disabled = false;
    }
  });
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) {
    setStatus("Open this add-in inside Excel.");
    return;
  }
  if (!supportsExcelApi("1.1")) {
    setStatus("This Excel version lacks ExcelApi 1.1. Update Excel to use Hermes.");
    els.sendButton.disabled = true;
    return;
  }
  const startupHelp = document.getElementById("startupHelp");
  if (startupHelp) startupHelp.hidden = true;
  try {
    state.workbookKey = Office.context?.document?.url || "default";
  } catch {
    state.workbookKey = "default";
  }
  try {
    const identityKey = `hermes-excel-identity:${state.workbookKey}`;
    if (!state.workbookKey || state.workbookKey === "default") {
      state.workbookId = randomId("workbook");
    } else {
      state.workbookId = localStorage.getItem(identityKey) || randomId("workbook");
      localStorage.setItem(identityKey, state.workbookId);
    }
  } catch {
    state.workbookId = randomId("workbook");
  }
  state.conversationId = randomId("conversation");
  loadChatHistory();
  wireDropzone();
  wireActions();
  startBridgeMonitor();
  setStatus("Ready");
});
