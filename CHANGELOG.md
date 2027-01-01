# Changelog

All notable changes are documented here. This project follows Semantic
Versioning and uses GitHub Releases for distributable plugin archives.

## [Unreleased]

## [0.2.0] - 2026-12-31

### Right cells

- Formulas now go in with the cell names the model wrote. Before, the bridge
  shifted them, so a formula that already named the right cells ended up
  pointing at others. Bridge and adapter agree on this per request, so an
  updated half still works with an older one.
- A write no longer erases neighbours. Short rows and `null` leave a cell alone;
  only an empty string clears it.
- `allow_overwrite: false` is now obeyed, and putting a plain value over an
  existing formula needs explicit permission. A refused write changes nothing and
  names the cells.
- After a write the pane compares the cells with what was sent and the formulas
  around it with what was there before, and reports both.
- Undo restores only the cells a write touched.
- A request that names an item is written to that item's row, even when a cell in
  another row is selected. Before, "change the widget status" could change the
  selected row instead. Thanks to
  [Rylin](https://github.com/rylinjames), whose test workbook brought this to light.
- In a workbook with several sheets, every cell, range and sheet change has to name
  its sheet. An answer that leaves it out is sent back to the model and never
  reaches the workbook. Before, it landed on whichever sheet was open.
- Text in the cells, such as a note that says what to change, no longer redirects an edit.
- Existing cells are not formatted unless the user asked for it.
- A miscopied request id in the model's answer no longer fails the request.
- The model is told that it sees addresses, not contents, and has to read the
  cells it is going to use in a formula.
- Writes of up to 300 rows by 30 columns are no longer cut to 200 rows.

### Works on an unmodified Hermes

- The plugin loads again: a repeated key in `plugin.yaml` made Hermes refuse it.
- Workbook chat no longer needs a patched Hermes. When Hermes keeps
  `excel_response` behind its `tool_call` bridge, the plugin uses that bridge.
  The companion patch and its folder are gone.
- Tool choice is sent in the form Anthropic's API expects when that is the provider.
- A repeated `excel_response` no longer fails the whole request.

### Removed

- The bridge no longer reads an API key from Hermes' `config.yaml`.

### September 30 hardening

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

### Changed

- Hermes 1.0 parity: declare `provides_middleware: [llm_request]`,
  `requires_hermes`, and bounded `python_dependencies` in `plugin.yaml`; remove
  the private `hermes_cli.profiles` import from `adapter.py`; adapt
  `register_tool` to Hermes 1.0's `default_platforms` signature; resolve
  packaged `hermes.exe` via `hermes_cli.chat_launch.hermes_command()` and
  `%LOCALAPPDATA%\hermes\bin`; and align the Office.js task pane CSS with
  Hermes 1.0 Portal light/dark tokens.
- Apply validated document and chat results directly to the workbook, without
  Apply/Discard controls or persisted review preferences. Keep structured actions,
  host capability checks, formatting preservation, verification and guarded Undo.

### Fixed

- Declare and check the ExcelApi 1.1 baseline, use compatible bounded-range and
  worksheet lookup APIs, and preflight optional operations before any mutations.
  New-sheet presentation skips unavailable automatic autofit/freeze features.
- Preserve Undo barriers after uncertain formatting, structural, sheet-creation
  or reviewed-write failures. Older webviews no longer need AbortSignal.timeout
  for activity polling; failed initialization retains visible startup guidance.
- Document version/platform qualification gaps and add simulated API-tier tests.
- Unsaved workbooks no longer share a persisted default chat history key.

- Large attachments now support 100 MiB per file and 150 MiB per message with a
  210 MiB chat envelope. Native file encoding avoids per-byte string assembly;
  bounded uploads return actionable HTTP 413 errors instead of connection drops.

- Undo now refuses targets edited or replaced since application and preserves
  existing formatting for in-place writes. Failed Undo records remain available.
- Selection previews read at most 100 rows by 16 columns, including whole-sheet
  selections, while retaining the original selection dimensions.
- Typed Excel chat preserves request correlation across validation retries,
  uses provider-appropriate tool choice, and gives precise action-schema errors.
- Model instructions retain the selected destination;
  smoke scenarios use isolated request and conversation identities.
- Rollback matches exact script paths, retains profile ownership safeguards,
  and verifies the payload path and stopped supervisor before deletion.
- Rollback process enumeration works with Windows PowerShell 5.1 generic lists.

### Added

- Strict, non-secret profile ownership receipts and call-time profile path
  resolution as the foundation for safe multi-profile Excel ownership.
- Profile-bound install, check, status, deploy, sideload, task, and rollback
  entry points, including explicit one-time legacy adoption.
- Authenticated bridge health attestation for canonical profile name and owner
  receipt fingerprint, plus profile-bound adapter health and request routing.

### Security

- Archive validation now rejects tracked profile receipts, tokens, workbooks,
  logs, TLS material, and generated runtime data.
- A per-user exclusive transaction lock serializes the fixed Office/task/port
  singleton; unreceipted legacy artifacts and corrupt, interrupted, or
  different-profile ownership state fail closed before credentials or singleton
  state are touched.
- Secrets are read only from the owning profile's ACL-restricted files; legacy
  Windows User-scope token values are retired after ownership is established.
- Rollback retains the shared receipt until the owned process tree, port, Office
  registration, shortcuts, and payload are quiescent and removed.
- Unicode-safe launchers preserve non-ASCII profile and install paths.

### Added in the first standalone package

- Independently installable Hermes plugin entry point and CLI lifecycle.
- Authenticated, loopback-only Office.js bridge with structured workbook actions.
- Review-before-apply, post-write verification, bounded reads, and rollback support.
- Per-user Windows installation, sideload registration, and one supervised bridge.
- Package, protocol, broker, formula-rebasing, and installer validation.

### Security

- Token authentication plus `Host`, `Origin`, size, and request-budget checks.
- Model-authored JavaScript and agent tool calls remain non-executable.
- Uploads, exports, and logs stay outside the HTTP-served root.
