# Hermes for Excel — Bridge Protocol

Contributor-facing description of the HTTP surface and the model contract, for
upstream integration with hermes-agent. Everything is local-loopback; the
bridge binds 127.0.0.1 only.

## Components

```
Excel task pane (Office.js)  →  bridge :8788 (node, zero deps)  →  excel platform in the Hermes gateway :8794
                                        ↘  Docling :8200 (document parsing, optional)
```

The bridge is stateless: every request carries the full conversation context.

## HTTP surface

### GET /api/health

Returns `{ok, service, port, profile_name, owner_fingerprint, llmBaseUrl, llmModel, doclingBaseUrl, time, hermes:{ok,status}, docling:{ok,status}}`.
`profile_name` is the canonical Hermes profile selected by the installer and
`owner_fingerprint` is a non-secret SHA-256 binding to the strict shared owner
receipt. Install and status certification require both values to match. `ok` is
true only when both upstreams answer.

The local typed Excel adapter independently loads the selected profile's strict
owner receipt and ingest-token file. Its authenticated health response attests
the same `profile_name`, `owner_fingerprint`, and bridge port. The bridge rejects
an adapter whose identity or port differs from its own runtime ownership. Chat
and export are owner-gated before deterministic or file-writing paths, and a
long-running adapter turn revalidates ownership before returning a proposal for
the task pane to apply.

### POST /api/chat

Request body:

```jsonc
{
  "prompt": "user text",
  "history": [{"role": "user|assistant", "content": "..."}],   // last 12 turns
  "workbook": {"activeSheet": "...", "sheets": [{"name": "...", "usedRange": "A1:F120", "rowCount": 120, "columnCount": 6}]},
  "selection": {"address": "Sheet1!H23", "values": [[...]], "formulas": [[...]], "rowCount": 1, "columnCount": 1},
  "files": [{"name": "x.pdf", "type": "application/pdf", "size": 1234, "base64": "..."}],
  "tool_results": [{"range": "Bank Rec!A1:B6", "values": [[...]], "formulas": [[...]], "truncated": true, "error": "..."}],  // loop rounds only
  "parsed_files": [ /* echo of a previous response's parsed_files */ ],   // loop rounds only
  "loop_count": 0
}
```

Response body:

```jsonc
{
  "message": "short user-facing reply",
  "actions": [ /* normalized actions, see below */ ],
  "files": [ /* per-file extraction summaries */ ],
  "parsed_files": [ /* present only when actions contain read_range; echo back next round */ ],
  "source": "llm" | "file-parser" | "fallback"
}
```

The bridge always answers HTTP 200 with a structured body; failures surface in
`source` and `message`, never as fabricated data.

### POST /api/export

`{"name": "report", "values": [["matrix"]]}` → writes RFC-4180 CSV under the
add-in's `exports/` folder, returns `{ok, path}`. This is the bridge's only
file-writing path and runs only on an explicit export action.

## Actions

| type | fields | executed by |
|---|---|---|
| `write_cells` | `start_cell`, `values` (`null` = leave the cell alone, `""` = clear it), `allow_overwrite`, `auto_format` | pane |
| `create_sheet` | `name`, `values` | pane |
| `format_cells` | `range`, `style[]`, fonts/borders/number formats | pane |
| `conditional_format` | `range`, `operator`, `value`, `value2?`, `fill_color`, `font_color` | pane |
| structural ops | `merge_cells`/`unmerge_cells` (`range`), `insert_rows`/`delete_rows`/`insert_columns`/`delete_columns` (`sheet?`,`at`,`count`), `set_column_width`/`set_row_height` (`range`,`width`/`height`), `freeze_panes` (`rows`,`columns`)/`unfreeze_panes`, `autofit` (`range`), `rename_sheet` (`from?`,`to`), `delete_sheet` (`name`), `sort_range` (`range`,`column`,`ascending`,`has_header`), `clear_range` (`range`,`target`) | pane |
| `read_range` | `range`, `reason` | pane (loop) |
| `read_attachment` | `file_id`, `offset?`, `length?`, `query?` | bridge (bounded request-local retrieval) |
| `export` | `name`, `values` | pane → POST /api/export |

`conditional_format` applies a native Office.js cell-value rule so the model
never has to hand-author code (the largest single source of unparseable JSON
from a local model). `operator` is one of `lessThan`, `lessThanOrEqual`,
`greaterThan`, `greaterThanOrEqual`, `equalTo`, `notEqualTo`, `between`,
`notBetween` (common synonyms like `below`/`>=` are normalized bridge-side);
`value2` is used only for `between`/`notBetween`. Colors default to a light-red
fill (`#FFC7CE`) with dark-red font (`#9C0006`). For percentage columns the
underlying cell value is a decimal, so "below 25%" is `value: 0.25`.

The legacy `write: {mode, name, values}` response shape is still accepted and
converted to actions.

### The read loop

If a response contains `read_range` actions, the pane executes the reads
(capped 300×30 per range, `truncated: true` when clipped), re-POSTs the same
prompt/history plus accumulated `tool_results`, `parsed_files`, and
`loop_count + 1`. Maximum 5 rounds; at the budget the bridge instructs the
model to answer with available data and strips further `read_range` actions.

### Formula contract

The model writes formulas with the **real cell names** of the sheet they go
into: a formula placed in H24 that multiplies I24 by J24 is `=I24*J24`. The
bridge and the pane pass it through unchanged. `write_cells` must name its
`start_cell`.

The two halves agree on this in every request. The bridge sends
`formula_refs: "sheet"`, the adapter then gives the model the real-cell
instruction and answers with `formula_refs: "sheet"`.

An adapter that does not answer with that field is an older one, whose model was
told to count from the table's own top-left cell. Only then does the bridge shift
relative references to `start_cell` (`broker/formula-rebase.mjs`): `$`-anchored
halves, sheet-qualified references and string literals stay as they are. An older
bridge does not send the field, and the adapter then gives the old instruction.
So a half-finished update still puts formulas in the right cells.

### Write contract

- `null`, or a row shorter than the others, leaves the existing cell alone. `""` clears it.
- `allow_overwrite: false` refuses the whole write if it would replace any content.
- Without `allow_overwrite`, putting a plain value over an existing formula is
  refused. Replacing a formula with another formula, or a value with anything, is allowed.
- A refused write changes nothing, and the later actions of the same answer do
  not run.
- After a write the pane re-reads the cells and compares them with what was
  sent, and compares the formulas within ten cells around the write with those
  from before. Differences are reported, not repaired.
- Undo restores only the cells the write touched.

## Model contract (system prompt, enforced bridge-side)

- JSON only; bracket-repair plus one corrective retry handle near-valid output.
- **Complete the whole task in one reply.** There is no follow-up turn except
  the read_range loop. The model must not defer work ("this will take a couple
  of actions") — that leaves multi-step builds half-finished, since the pane
  applies what it gets and stops.
- **No prose in cells.** Cell values are short labels, numbers, or formulas
  (~40 chars). Paragraph-length "QA Notes" rows both produce terrible sheets and
  destabilize the local model into stopping mid-JSON; long text goes in `message`.
- **No arbitrary code.** There is no `execute_office_js` action; the pane never
  evals model-authored code (the served CSP has no `'unsafe-eval'`). Every
  structural change has a dedicated structured action (merge, insert/delete
  rows/columns, freeze, autofit, sort, clear, rename/delete sheet, widths). A
  request that none of the actions can express is declined in `message`, not
  coded around. (Legacy `execute_office_js` replies are surfaced as an
  `unsupported` note, never run.)
- Workbook changes happen ONLY through actions. The agent must not use its own
  tools or filesystem. The plugin's `llm_request` middleware narrows workbook
  turns to `excel_response`. Where Hermes keeps plugin tools behind its
  `tool_call` bridge, the middleware narrows that bridge to `excel_response`.
- The first valid `excel_response` of a request stands. Repeats are ignored.
- Never invent, estimate, or placeholder financial numbers; missing data is
  reported, not filled in.
- Attached file text arrives pre-extracted; the model must not claim it cannot
  read the file.

## Verification

- `npm test` — bridge, task pane and `test/right-cells.test.mjs`: simulated sheets that
  check which cells a write changed and that the neighbours did not.
- `node broker/smoke.mjs` — live cases against a running bridge: health, A1 table,
  H23 placement, multi-turn, the medium multi-action build, and export.
- `node broker/debug-llm.mjs <body.json>` — dump the raw model reply for a
  saved request body.

## Direct workbook application

The task pane applies validated action responses automatically. It has no user
approval stage. The internal `proposal` response field and `typed-proposals`
capability retain their existing names for adapter compatibility; neither requires
a user review step. Capture success is not workbook execution success. The pane
reports action outcomes after application and retains guarded Undo for cell writes.


### Attachment coverage

Each attachment gets a request-local ID and a fair share of the initial text
budget. `read_attachment` supplies at most 8,000 additional characters per read
and four retrieval rounds per bridge request. No filesystem path is accepted.
Mutations returned alongside attachment reads are discarded until the model
returns its final response. File summaries disclose supplied/extracted character
counts and partial coverage; those counts do not certify model comprehension.
