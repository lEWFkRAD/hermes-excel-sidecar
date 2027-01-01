<!-- project-home:start -->
![Hermes for Excel concept banner](site/hero.png)

**[Hermes for Excel project homepage](https://lewfkrad.github.io/hermes-excel-sidecar/)** · [Documentation](https://github.com/lEWFkRAD/hermes-excel-sidecar#run)

Read across sheets, work with formulas, and undo changes with Hermes inside Excel.

<!-- project-home:end -->

# Hermes for Excel

[![CI](https://github.com/lEWFkRAD/hermes-excel-sidecar/actions/workflows/ci.yml/badge.svg)](https://github.com/lEWFkRAD/hermes-excel-sidecar/actions/workflows/ci.yml)
[![Release](https://github.com/lEWFkRAD/hermes-excel-sidecar/actions/workflows/release.yml/badge.svg)](https://github.com/lEWFkRAD/hermes-excel-sidecar/actions/workflows/release.yml)

This is an independently packaged Hermes plugin. It runs on an unmodified
Hermes and patches nothing in it. The original integration lineage remains at
[NousResearch/hermes-agent#44356](https://github.com/NousResearch/hermes-agent/pull/44356).
Read [CONTRIBUTING.md](CONTRIBUTING.md), [AGENTS.md](AGENTS.md), and
[SECURITY.md](SECURITY.md) before contributing or deploying. Release history and
the maintainer procedure live in [CHANGELOG.md](CHANGELOG.md) and
[RELEASING.md](RELEASING.md).

This standalone repository is the release source of truth. The historical
`apps/excel` copy inside a Hermes monorepo is not a packaging input and must
not be used to overwrite this plugin.

A local Excel sidecar for Hermes: an Office.js task pane plus a small
zero-dependency Node bridge that connects a live workbook to an `excel`
platform this plugin adds to your Hermes gateway. Chat with Hermes in a side
panel while it reads sheet data, writes tables and formulas, formats ranges, and
parses attached documents. For workbook turns the model is offered one tool,
`excel_response`, whose only effect is to hand structured actions back to the pane.

```
Excel task pane (Office.js)  →  bridge :8788 (node, no deps)  →  excel platform in the Hermes gateway :8794
```

See [PROTOCOL.md](./PROTOCOL.md) for the full bridge protocol, the actions
schema, the read loop, and the formula contract.

## Features

- **Model-first chat** with per-workbook conversation memory (last 12 turns,
  persists across pane reopens) and a Clear button.
- **Workbook actions**: write cells, create formatted sheets, apply styles,
  perform typed structural operations — all via a structured JSON contract, applied by the
  pane, never by agent tools.
- **Cross-sheet reads**: Hermes sees every sheet's used range and can request
  cell values (`read_range`, up to 5 rounds) for tie-outs and reconciliations.
- **Formulas mean the cells they name**: the model writes formulas with the real
  cell names of the sheet, and they go in exactly as written. Nothing is shifted.
- **Neighbours are left alone**: a write touches only the cells it was given. A
  short row or a `null` leaves the cell as it was; only an empty string clears one.
- **Existing formulas are protected**: a write that would put a plain value over a
  formula without permission is refused before anything changes, and the pane
  names the cells. When the model marks a write as "do not overwrite", replacing
  anything at all is refused.
- **Checked after writing**: the pane reads the cells back and compares them with
  what was sent, compares the formulas within ten cells around the write with
  what was there before, and warns about error cells and all-zero formula
  columns. This checks that the edit landed where it was meant to. It cannot
  tell whether the formula you asked for is the right one for your purpose.
- **Direct workbook output**: validated actions run automatically after you send
  a request, including requests with document attachments. There is no Apply/Discard
  step; older saved review preferences are ignored.
- **Undo** retains the last 10 records and reverses supported cell writes while
  preserving formatting and checking for later edits. Structural/formatting changes
  have explicit non-undoable barriers. **Cancel** stops an in-flight request.
- **Attachments**: drag/drop PDF/Office/CSV/text/images; TXT/CSV parse
  locally, the rest through a [Docling](https://github.com/docling-project/docling)
  service when available.
- **Honest failures**: if the model is unreachable, the bridge explains what
  failed — it never writes invented numbers into a workbook.
- **JSON resilience**: stray/missing-bracket repair plus one corrective retry
  for near-valid model output.

## Requirements

Attachments support up to **100 MiB per file**, **150 MiB combined per message**,
and 12 files. The chat request ceiling is 210 MiB to accommodate base64 encoding
and workbook context; export requests retain their smaller limit. Large PDFs
still require a working attachment parser, and extraction/context limits remain
in effect. Upload acceptance does not mean every page is included in model context.

- Excel with ExcelApi 1.1+ and a modern webview, with add-in sideloading allowed.
  Optional operations are gated at 1.2, 1.6 and 1.7 before any changes apply.
  See [Excel compatibility](EXCEL-COMPATIBILITY.md) for Windows 2016/2019/2021/2024,
  Microsoft 365, Mac and web targets, browser limitations, and testing gaps.
  Automated installation is Windows-only; Mac remains a manual qualification target.
- Node.js 20+ on PATH (matching `package.json` and the supported CI matrix).
- A running Hermes gateway (`hermes gateway run`) with this plugin enabled. The
  plugin adds the `excel` platform, which listens on `127.0.0.1:8794` and accepts
  only requests that carry the token the installer generated.
- **Tool containment**: on workbook turns the plugin narrows the request to
  `excel_response`, and the bridge never executes a model tool call. The plugin
  reads no Hermes credentials.

- Optional: [Docling](https://github.com/docling-project/docling) for
  PDF/DOCX/XLSX/image parsing. Set `HERMES_EXCEL_DOCLING_MODE` to match how it runs
  relative to the bridge: `wsl` (default on Windows — Docling in WSL), `native`
  (shares this host's filesystem), or `docker` (mounted). Default is `native` off
  Windows.

## Before you install

What this plugin does on your computer and with your data:

- **Workbook data goes to your model.** The selected cells, the sheet names and
  used ranges, any cells the model asks to read, and the text of files you attach
  are sent to the model your Hermes is set to use. If that is a cloud provider,
  they leave your computer.
- **Two local listeners.** The bridge (`127.0.0.1:8788`, or the next free port)
  and the `excel` platform in your gateway (`127.0.0.1:8794`). Both accept only
  local connections and need a token that the installer generates.
- **The pane loads Office.js from Microsoft** (`appsforoffice.microsoft.com`), as
  Excel add-ins must. The plugin has no telemetry.
- **Enabling the plugin changes nothing outside Hermes.** The steps below happen
  only when you run `hermes excel-sidecar install`:
  - installs Node.js with `winget` if it is missing;
  - runs two pinned Microsoft tools through `npx`: `office-addin-dev-certs@2.0.10`
    and `office-addin-dev-settings@3.1.2`;
  - creates a certificate authority for `localhost` and **adds it to the trusted
    root certificates of your Windows user**. Office only opens the pane over
    trusted HTTPS;
  - registers the add-in with Office, and a Scheduled Task
    (`Hermes_Excel_Bridge`) that keeps the bridge running from logon;
  - restarts your Hermes gateway.
- **`hermes excel-sidecar rollback` undoes this except for the certificate
  authority**, which other Office add-ins may share. To remove that too, run
  `npx office-addin-dev-certs@2.0.10 uninstall`.
- **Files it keeps**: attached files for up to 7 days, CSV exports until you
  delete them, and the last 12 turns of a workbook's chat in the pane's own storage.
- **Optional document parsing** runs `wsl.exe` or `ssh`, only as far as you set
  that up with the Docling settings below.

It has been tested with simulated sheets and a real Hermes gateway. It has not
been certified in every version of Excel; try it on a copy of a workbook first.

## Run

Install the plugin directly from GitHub:

```powershell
hermes plugins install lEWFkRAD/hermes-excel-sidecar --enable
hermes excel-sidecar check
hermes excel-sidecar install
hermes excel-sidecar status
```

### Hermes profiles on Windows

The lifecycle commands use the profile selected by Hermes at invocation time.
For example, a named profile installs into its own home and must use the same
profile for later status or rollback operations:

```powershell
hermes -p finance excel-sidecar install
hermes -p finance excel-sidecar status
hermes -p finance excel-sidecar rollback
```

The payload, configuration, tokens, uploads, exports, and logs are
profile-scoped. Office sideload registration, the `Hermes_Excel_Bridge`
Scheduled Task, and the localhost bridge remain Windows-user singletons, so
exactly one profile may own them at a time. A strict receipt under
`%LOCALAPPDATA%\hermes\shared\excel-sidecar` records that owner. Commands from
another profile fail before reading credentials or changing singleton state;
the running bridge also attests its profile and receipt fingerprint over its
authenticated HTTPS health endpoint.

An existing pre-receipt installation is never claimed implicitly. After
verifying that every legacy artifact belongs to the selected profile, adopt it
once with `hermes -p <profile> excel-sidecar install --adopt-legacy`. Automatic
takeover between profiles is intentionally unsupported; roll back the current
owner first.

To remove the per-user Excel installation without uninstalling the plugin:

```powershell
hermes excel-sidecar rollback
```

For development, use a disposable Hermes profile that owns the Windows-user
singleton, then reinstall from the working tree as you iterate:

```powershell
hermes -p excel-dev excel-sidecar install
hermes -p excel-dev excel-sidecar status
```

A bare `node broker\server.mjs` launch can still serve static assets for UI
work, but chat and export APIs intentionally fail closed unless the process was
launched with an installed profile's receipt identity and token files.

Then sideload in Excel: **Home → Add-ins → More Add-ins → Upload My Add-in →
`manifest.xml`**, and open the pane from the **Hermes** ribbon group.

Runtime configuration uses launcher-managed identity/secrets plus these
environment tunables (defaults shown):

```text
PORT=8788
HERMES_EXCEL_DATA_DIR=                     # uploads/exports/logs root, OUTSIDE the web root (default: per-user app-data)
HERMES_EXCEL_BRIDGE_TOKEN=                 # launcher-only: loaded from owning profile data/.bridge-token
HERMES_EXCEL_INGEST_TOKEN=                 # launcher-only: loaded from owning profile data/.ingest-token
HERMES_EXCEL_ALLOWED_ORIGINS=              # extra comma-separated CORS origins (loopback origins always allowed)
HERMES_EXCEL_LLM_BASE_URL=http://127.0.0.1:8642/v1  # used only by the manual gateway check
HERMES_EXCEL_LLM_MODEL=hermes-agent                 # used only by the manual gateway check
HERMES_EXCEL_LLM_API_KEY=                           # used only by the manual gateway check; never read from a file
HERMES_EXCEL_LLM_TIMEOUT_MS=180000         # per model call
HERMES_EXCEL_LLM_REQUEST_BUDGET_MS=420000  # end-to-end deadline per /api/chat (Docling + all retries)
HERMES_EXCEL_LLM_MAX_TOKENS=8000
HERMES_EXCEL_MAX_PROMPT_CHARS=180000       # assembled-prompt cap (trims oldest history first)
HERMES_EXCEL_LOCK_TOOLS=                   # 1 => also send tool_choice:none to the gateway
HERMES_EXCEL_DOCLING_URL=http://127.0.0.1:8200
HERMES_EXCEL_DOCLING_MODE=                 # wsl | native | docker (default: wsl on Windows, else native)
HERMES_EXCEL_WSL_DISTRO=Ubuntu-24.04       # used only when DOCLING_MODE=wsl
HERMES_EXCEL_DOCLING_OUTPUT_DIR=           # required for path-return results; canonical paths must remain under it
HERMES_EXCEL_MAX_EXTRACTED_CHARS_PER_FILE=32000
HERMES_EXCEL_MAX_EXTRACTED_CHARS_TOTAL=96000
HERMES_EXCEL_MAX_UPLOAD_BYTES=26214400     # 25 MB per attachment
HERMES_EXCEL_MAX_UPLOAD_FILES=12
HERMES_EXCEL_UPLOADS_TTL_MS=604800000
HERMES_EXCEL_DISABLE_CSP=                  # 1 => omit the pane Content-Security-Policy (troubleshooting only)
```

The bridge binds 127.0.0.1 only, serves **only** the pane's own files (never the
broker source, uploads, exports, or manifest), restricts CORS to an origin
allowlist, rejects foreign `Host` headers, and — when a token is set — requires it
on every `/api/*` call.

### Fleet install (Windows)

For an unattended per-box install — Node bootstrap, an autostarting bridge
supervisor, Office sideload registration, and a post-install health check — see
[install/README.md](./install/README.md):

```powershell
powershell -ExecutionPolicy Bypass -File install\apply.ps1
```

The installer selects the first available port starting at `8788`, rewrites the
sideloaded manifest to match, and fails if an explicitly requested port belongs
to another service. Autostart uses one tracked Scheduled Task supervisor.

### Canonical source and deployment

This plugin directory is the authoritative source. The per-user
`%LOCALAPPDATA%\hermes\excel-addin` directory is a generated runtime copy; keep
its `data` directory and machine-specific launchers out of source control.

Run the full local gate and deploy tracked files with:

```powershell
npm run verify
npm run deploy
```

The deploy script runs the gate again, copies only Git-tracked files, preserves
runtime data and tokens, and verifies every copied hash. Service restarts are
explicit opt-ins: `install\deploy.ps1 -RestartBridge -RestartGateway`.

## Tests

Dependency-free, no install step:

```powershell
npm test                               # bridge, task pane and right-cells tests on simulated sheets
node broker\smoke.mjs                  # live regression + security cases against a running bridge
```

The root `package.json` supplies validation commands only; the bridge retains
zero runtime npm dependencies. Run the same required checks as CI with
`npm run validate`.

## Thanks

To [Rylin](https://github.com/rylinjames), who asked how the plugin makes sure an
edit changes the right cells and leaves nearby formulas alone. That question led
to the cell checks in 0.2.0. His test workbook then uncovered edits that could land
in the wrong row or on the wrong sheet, or follow a note in a cell instead of the
user. All three are fixed.

## Notes

- Attachment temp files and explicit CSV exports land under `HERMES_EXCEL_DATA_DIR`
  (`uploads/`, pruned after 7 days; `exports/`) — a per-user directory **outside**
  the HTTP-served root, so neither is ever reachable over HTTP. `/api/export` is the
  bridge's only file-writing path and runs only on an explicit export action.
- The default output style is tuned for accounting/finance tables (header
  rows, total rows, currency formats, formulas over hardcoded totals); see the
  system prompt in `broker/server.mjs` to adjust.

## Workbook preservation and bounded selection reads

In-place `write_cells` operations preserve existing cell formatting and layout, even when `auto_format` is requested. New-sheet output remains automatically styled; explicit formatting actions are still available separately. Hermes Undo checks the worksheet identity, formulas, and number formats against the applied result and refuses to overwrite subsequent edits. It does not clear existing formatting.

Selection context keeps the original address and dimensions but reads at most 100 rows by 16 columns, with a `truncated` flag for larger selections. Rollback verifies task removal, stops the exact bridge supervisor and child process paths, and refuses further cleanup if those processes survive.

`npm run verify` includes task-pane behavior regressions and simulated PowerShell process-cleanup tests. Python protocol tests require the Hermes gateway runtime; run with that runtime's Python and the Hermes repository on `PYTHONPATH` to avoid a skipped suite. Task-pane tests use mocked Office.js objects and do not certify live Excel behavior.

## September 30 hardening

Typed attachment requests receive fair previews for every file and can request up
to four additional 8,000-character excerpts using `read_attachment` (file_id,
offset/length, optional literal query). Content stays request-local and untrusted.
Coverage counts extracted characters supplied to the model, not pages read or
proof that OCR captured the entire source. Retrieval rounds never apply mutations.

Delayed direct results check workbook identity, active worksheet ID and the
original selection sample before applying. This is a stale-selection guard, not
a coauthor transaction lock; edits outside that sample still require care.
Formatting Undo snapshots up to 1,000 cells; sizing Undo up to 1,000 rows/columns.
Both refuse restoration after detected later changes. Delete, merge, sort,
conditional formatting and sheet removal retain non-undoable barriers. Undo
restores exposed format values; it does not promise restoration of theme linkage.
Physical Office version/locale tests and browser certificate trust remain required.
