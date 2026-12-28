---
description: "Optional model-facing Word, Excel, and PowerPoint text reader through WPS Office RPC (pywpsrpc)."
kind: "package-reference"
---

# @deepseek-ai/dsh-tool-office-wps

English | [中文](README.zh.md)

## Summary

`dsh-tool-office-wps` registers the `office_read` tool, which extracts text from Word, Excel, and PowerPoint documents through WPS Office RPC (`pywpsrpc`). The plugin is optional and is not mounted by shipped bundles. Extraction requires Linux WPS Office, a Python interpreter that can import `pywpsrpc`, and a mounted `ctx.subprocess` provider on the Host; the helper relaunches under `xvfb-run` for a private virtual display unless `useXvfb` is false. Inputs stay read-only and results are bounded by configured input, worksheet, and output limits.

## Table of Contents

- [Use this package](#use-this-package)
- [Understand the implementation](#understand-the-implementation)
- [Further Exploration](#further-exploration)
- [Model Experience](#model-experience)
- [Known Limitations and Deferred Work](#known-limitations-and-deferred-work)
- [Dev Note](#dev-note)

-----

<a id="use-this-package"></a>
## Use this package

Install `pywpsrpc` in a Python 3.10+ environment where WPS Office for Linux is installed and can start. `pywpsrpc` provides bindings for the Linux WPS Office RPC interface only. Install `xvfb-run` (package `xvfb`) to use the default private virtual display, or set `useXvfb: false` to use the current `DISPLAY` instead. Mount a subprocess provider such as `@deepseek-ai/dsh-subprocess-local` beside the plugin; the tool requires `ctx.tools`, `ctx.fs`, and `ctx.workingDirectory`, and reads `ctx.subprocess` at each call, so a missing subprocess provider fails calls as unavailable instead of preventing the plugin from loading.

The plugin is not part of shipped bundles. Add a row to a profile overlay or `--patch` file:

```yaml
- insert:
    - id: office-wps-reader
      name: '@deepseek-ai/dsh-tool-office-wps'
      config:
        pythonPath: /usr/bin/python3
```

| Field | Default | Meaning |
|---|---|---|
| `pythonPath` | `python3` | Python executable name or absolute path that can import `pywpsrpc` |
| `timeoutMs` | `120000` | Deadline for one extraction, including Python startup and WPS Office automation |
| `maxInputBytes` | `52428800` | Maximum source document size read through the filesystem service |
| `maxOutputBytes` | `102400` | Maximum UTF-8 bytes in the complete rendered tool result |
| `maxSheetRows` | `1000` | Maximum worksheet rows extracted from each worksheet |
| `maxSheetColumns` | `100` | Maximum worksheet columns extracted from each worksheet |
| `useXvfb` | `true` | Relaunch the helper under `xvfb-run` for a private virtual display; false uses the current `DISPLAY` |

`office_read` accepts `.doc`, `.docx`, `.wps`, `.xls`, `.xlsx`, `.et`, `.ppt`, `.pptx`, and `.dps` paths. The path resolves against the Session working directory through `ctx.fs`, uses the filesystem backend's read authority, and requires a regular file. The tool reads the source bytes into the helper process over stdin, so the input file is never modified and the helper needs no access to the original path. Word documents return main-body paragraphs, top-level tables as tab-separated rows, and section headers and footers in document order; table-contained paragraphs are not repeated, field instructions and Word control characters are cleaned, and inline image anchors become `[image]`. Excel workbooks return each worksheet's used range as tab-separated rows; PowerPoint presentations return text-frame text per slide.

Failures are structured `OfficeWpsError` values with stable codes: `OFFICE_WPS_UNAVAILABLE` when the subprocess service, Python executable, `pywpsrpc`, or WPS Office RPC is missing; `OFFICE_WPS_INPUT_TOO_LARGE` above `maxInputBytes`; `OFFICE_WPS_OUTPUT_TOO_LARGE` when `maxOutputBytes` cannot hold the result header and truncation notice; `OFFICE_WPS_INVALID_DOCUMENT` when WPS Office cannot open the document; `OFFICE_WPS_INVALID_OUTPUT` when the helper returns no readable result; `OFFICE_WPS_TIMEOUT` past `timeoutMs`; and `OFFICE_WPS_FAILED` for other helper failures. Unsuitable extensions throw `ToolArgsError` (`INVALID_ARGS`), calls outside an Agent step throw `ToolContextUnavailableError` (`TOOL_CONTEXT_UNAVAILABLE`), and missing or non-regular inputs keep their `FsError` codes. Helper and output failures are prefixed with `cannot read "<path>": `.

Content above the output budget or worksheet bounds is truncated and the result records `truncated: true` with a final notice; there is no continuation parameter.

-----

<a id="understand-the-implementation"></a>
## Understand the implementation

<details>
<summary>Implementation internals — click to expand</summary>

The tool reads the file through `ctx.fs.readBytes` with `maxInputBytes` before starting any process. It passes the bytes to the bundled `src/pywpsrpc_reader.py` helper on stdin with argv only, never a shell command or a model-supplied path. Unless `useXvfb` is false or the helper already runs under its virtual-display marker, the helper first stages stdin in a private temporary file and re-executes itself under `xvfb-run` with that file path, so stdin stays available and WPS uses a private display. The child initializes `pywpsrpc`'s Qt application, opens the temporary copy read-only through the WPS Writer, Spreadsheets, or Presentation RPC component, and calls pywpsrpc accessors while unwrapping each `(hr, value)` result and checking HRESULT failures. Word extraction reads main-body paragraphs, top-level table cell grids, and section headers and footers, removes table-contained paragraphs from the body by range position, and cleans Word field instructions and control characters; Excel and PowerPoint extraction apply the worksheet and output budgets. The helper emits one `DSH_WPS_RESULT:` JSON line on stdout, closes the document, quits the WPS component, and removes the temporary directory. The tool runs the helper through `ctx.subprocess` under the configured deadline and caller cancellation, parses the result line, and trims content until the complete rendered result fits `maxOutputBytes`.

The helper protocol reports success as `{ "ok": true, "content": string, "truncated": boolean }` and expected failures as `{ "ok": false, "error": { "code": "dependency-missing" | "wps-unavailable" | "invalid-document" | "failed", "message": string } }`. The tool validates this envelope, maps it to `OfficeWpsError` codes, and keeps malformed or missing output as `OFFICE_WPS_INVALID_OUTPUT`. WPS stdout noise before the marker is ignored. The plugin is exclusive within a tool-call group because WPS Office automation is not treated as concurrent.

### Source map

| File | Role |
|---|---|
| [`src/index.ts`](src/index.ts) | Plugin entry, configuration schema, input resolution, and `office_read` registration |
| [`src/formats.ts`](src/formats.ts) | Extension-to-family recognition and the accepted extension list |
| [`src/runner.ts`](src/runner.ts) | Python executable lookup, helper spawn, stdin transfer, result envelope parsing, timeout, and cancellation |
| [`src/render.ts`](src/render.ts) | Canonical value rendering, UTF-8 truncation, and complete-result output fitting |
| [`src/error.ts`](src/error.ts) | `OfficeWpsError` and its stable failure codes |
| [`src/pywpsrpc_reader.py`](src/pywpsrpc_reader.py) | stdin-to-temporary-file helper with WPS Office RPC extraction for the three document families |

</details>

-----

<a id="further-exploration"></a>
## Further Exploration

- [Tool authoring reference](../../../docs/cookbook/adding-a-tool.md) — execution, output, presentation, and policy contracts for model-facing tools.
- [Office tools](../tool-document/README.md) — the LibreOffice-based render, convert, and recalculate tool family.
- [Subprocess service](../../subprocess/subprocess/README.md) — the process provider and lifetime contract this plugin consumes.
- [Document group map](../README.md) — sibling packages and the subsystem pages.

<a id="model-experience"></a>
## Model Experience

### office_read

#### What the model sees

The `office_read` declaration is documented in the [tool catalog](../../../docs/tool-catalog.md#deepseek-aidsh-tool-office-wps). A successful result opens with `Read <format> document: <path>`, where `<format>` is `Word`, `Excel`, or `PowerPoint`, followed by extracted text: Word paragraphs and tab-separated table rows in document order with `--- Headers ---` and `--- Footers ---` blocks carrying `[Section <n> / default|first page|even pages]` labels, Excel worksheets headed by `=== Sheet: <name> ===` with tab-separated rows (and a `(showing RxC of RxC)` suffix when bounded), or PowerPoint slides headed by `=== Slide <n> ===`. An empty document shows `(No text content.)`, and a bounded extraction ends with `[Content truncated at a configured extraction limit.]`. Failures read `cannot read "<path>": <reason>`, or `invalid arguments: <violations>` for a schema-inexpressible argument rule.

#### Token effect

One fixed `office_read` tool schema is available while the plugin is loaded. Each result adds its header, extracted text, and optional notices, bounded by `maxOutputBytes` UTF-8 bytes for the complete rendered result; spreadsheet extraction is additionally bounded by `maxSheetRows` and `maxSheetColumns`.

#### KV Cache effect

The tool declaration is fixed at plugin load, so mounting or reloading the plugin changes the request prefix, and calls during ordinary operation append results to conversation history. A tool result never rewrites the system prompt or earlier history.

## Known Limitations and Deferred Work

<a id="known-limitations-and-deferred-work"></a>

- **Linux WPS Office desktop required** — `pywpsrpc` binds the Linux WPS Office RPC interface and the WPS components need an installed WPS Office and a usable desktop session; Windows, macOS, and headless hosts report `OFFICE_WPS_UNAVAILABLE`. The default `useXvfb: true` requires `xvfb-run` (`xvfb`); set `useXvfb: false` to use an existing `DISPLAY`. The plugin checks availability per call and installs nothing.
- **Host-side automation outside the shell sandbox** — the Python/WPS helper runs through `ctx.subprocess` on the Host and WPS parses the temporary document copy with the Host user's permissions; the shell sandbox and approval policy do not confine it. The subprocess provider and helper file must share a host with `pywpsrpc`.
- **Text extraction only** — Word extraction returns main-body paragraphs, top-level tables, and section headers and footers, and omits footnotes, comments, text boxes, shapes, and nested table structure; merged table cells leave subordinate cells empty. Excel extraction returns used-range cell values up to the row and column caps and omits formatting, charts, and formulas as text; PowerPoint extraction returns slide shape text frames and omits tables, grouped child shapes, and notes.
- **No extraction continuation or selection** — an oversized result is truncated at the configured limit without an offset, sheet, page, or range selection, so the model cannot request the remaining part of a document through this tool.
- **WPS automation is not queued** — the tool marks calls exclusive within a sibling tool group, but separate Sessions or Agents can start WPS automation concurrently and contend with a running WPS Office instance or each other.
- **Password-protected documents are unsupported** — encrypted or corrupt documents fail as `OFFICE_WPS_INVALID_DOCUMENT` or wait until `timeoutMs`.

<a id="dev-note"></a>
### Dev Note

<details>
<summary>Working context for maintainers — click to expand</summary>

None.

</details>
