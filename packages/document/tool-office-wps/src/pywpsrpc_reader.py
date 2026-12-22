#!/usr/bin/env python3
"""Read Office document text through WPS Office RPC (pywpsrpc).

The helper reads the document bytes from stdin into a private temporary file
with the supplied extension, opens it read-only through the matching WPS
component, and prints one ``DSH_WPS_RESULT:`` JSON line on stdout. The input
document is never modified. Linux WPS Office and pywpsrpc are required; by
default the helper relaunches itself under ``xvfb-run`` so WPS uses a private
virtual display.
"""

from __future__ import annotations

import argparse
import datetime
import json
import math
import os
import re
import shutil
import sys
import tempfile

RESULT_MARKER = "DSH_WPS_RESULT:"
UNDER_XVFB_ENV = "DSH_WPS_UNDER_XVFB"
MISSING = object()


class ReadFailure(Exception):
    """Expected extraction failure reported through the JSON result line."""

    def __init__(self, code, message):
        super().__init__(message)
        self.code = code
        self.message = message


class Budget:
    """Collect text pieces up to a UTF-8 byte budget, cutting at a character boundary."""

    def __init__(self, max_bytes):
        self.max_bytes = max_bytes
        self.parts = []
        self.used = 0
        self.exhausted = False
        self.truncated = False

    def append(self, text, separator=""):
        """Append one piece after an optional separator when content already exists."""
        if self.exhausted or text == "":
            return
        if self.parts and separator:
            self._write(separator)
        self._write(text)

    def _write(self, chunk):
        if self.exhausted or chunk == "":
            return
        encoded = chunk.encode("utf-8")
        remaining = self.max_bytes - self.used
        if len(encoded) <= remaining:
            self.parts.append(chunk)
            self.used += len(encoded)
            return
        if remaining > 0:
            piece = encoded[:remaining].decode("utf-8", errors="ignore")
            if piece:
                self.parts.append(piece)
                self.used += len(piece.encode("utf-8"))
        self.truncated = True
        self.exhausted = True

    def text(self):
        """Return the collected text."""
        return "".join(self.parts)


def emit(payload):
    """Write one result envelope line to stdout."""
    sys.stdout.write(RESULT_MARKER + json.dumps(payload, ensure_ascii=True, separators=(",", ":")) + "\n")
    sys.stdout.flush()


def fail(code, message):
    """Write one failure envelope."""
    emit({"ok": False, "error": {"code": code, "message": message}})


def format_hr(hr):
    """Format one WPS HRESULT for a diagnostic."""
    return "0x{:08x}".format(int(hr) & 0xFFFFFFFF)


def _unwrap(result, what, failure_code="failed"):
    """Unwrap a pywpsrpc ``(hr, value)`` tuple or HRESULT int and reject failures."""
    if isinstance(result, tuple) and result and isinstance(result[0], int) and not isinstance(result[0], bool):
        hr = result[0]
        if hr != 0:
            raise ReadFailure(failure_code, "{} failed (HRESULT={})".format(what, format_hr(hr)))
        if len(result) == 2:
            return result[1]
        return result[1:]
    if isinstance(result, int) and not isinstance(result, bool):
        if result != 0:
            raise ReadFailure(failure_code, "{} failed (HRESULT={})".format(what, format_hr(result)))
        return None
    return result


def _call(obj, method, *args, failure_code="failed", **kwargs):
    """Call one pywpsrpc method and unwrap its HRESULT result."""
    fn = getattr(obj, method, None)
    if not callable(fn):
        raise ReadFailure(failure_code, "WPS API does not support {}".format(method))
    try:
        result = fn(*args, **kwargs)
    except ReadFailure:
        raise
    except Exception as exc:
        raise ReadFailure(failure_code, "{} failed: {}: {}".format(method, type(exc).__name__, exc))
    return _unwrap(result, method, failure_code)


def _safe_call(obj, method, *args, **kwargs):
    """Call a cleanup or optional pywpsrpc method, returning None on failure."""
    try:
        return _call(obj, method, *args, **kwargs)
    except Exception:
        return None


def _member(obj, name, default=MISSING):
    """Read a pywpsrpc property through its ``get_<Name>`` method or property accessor."""
    error = None
    getter = getattr(obj, "get_" + name, None)
    if callable(getter):
        try:
            value = _unwrap(getter(), "get_" + name)
            return default if value is None and default is not MISSING else value
        except Exception as exc:
            error = exc
    try:
        value = getattr(obj, name)
        return default if value is None and default is not MISSING else value
    except Exception:
        if default is not MISSING:
            return default
        if isinstance(error, ReadFailure):
            raise error
        if error is not None:
            raise ReadFailure("failed", "get_{} failed: {}: {}".format(name, type(error).__name__, error))
        raise ReadFailure("failed", "WPS API property {} is unavailable".format(name))


def _normalize_bool(value):
    """Interpret MsoTriState values and ordinary booleans as a boolean."""
    return bool(value)


def relaunch_under_xvfb(argv=None):
    """Re-exec this helper under xvfb-run when no marker is present."""
    if os.environ.get(UNDER_XVFB_ENV) == "1":
        return
    script_args = sys.argv[1:] if argv is None else list(argv)
    env = os.environ.copy()
    env[UNDER_XVFB_ENV] = "1"
    cmd = [
        "xvfb-run",
        "-a",
        "-s",
        "-screen 0 1280x800x24 -nolisten tcp",
        sys.executable,
        os.path.abspath(__file__),
    ] + script_args
    try:
        os.execvpe(cmd[0], cmd, env)
    except FileNotFoundError:
        raise ReadFailure(
            "wps-unavailable",
            "xvfb-run was not found; install xvfb or set useXvfb to false when a display is available",
        )
    except OSError as exc:
        raise ReadFailure("wps-unavailable", "could not start under xvfb-run: {}".format(exc))


def read_word(source, budget):
    """Extract Word paragraphs, tables, headers, and footers through WPS Writer."""
    from pywpsrpc.rpcwpsapi import createWpsRpcInstance, wpsapi

    rpc = _unwrap(createWpsRpcInstance(), "createWpsRpcInstance", "wps-unavailable")
    app = None
    doc = None
    try:
        app = _unwrap(rpc.getWpsApplication(), "getWpsApplication", "wps-unavailable")
        try:
            app.Visible = False
        except Exception:
            pass
        docs = _member(app, "Documents")
        doc = _call(docs, "Open", source, ReadOnly=True, failure_code="invalid-document")
        tables = _read_word_tables(doc)
        paragraphs = _read_word_paragraphs(doc)
        headers, footers = _read_word_headers_footers(doc)
        _render_word({"paragraphs": paragraphs, "tables": tables, "headers": headers, "footers": footers}, budget)
    finally:
        if doc is not None:
            try:
                doc.Close(wpsapi.wdDoNotSaveChanges)
            except Exception:
                pass
        if app is not None:
            _safe_call(app, "Quit")


_FIELD_INSTR_RE = re.compile(r"\x13[^\x14\x15]*\x14")
_WORD_TRANSLATE = str.maketrans(
    {
        "\r": "\n",
        "\x0b": "\n",
        "\x0c": "\n",
        "\x07": "",
        "\x13": "",
        "\x14": "",
        "\x15": "",
        "\x02": "",
        "\x00": "",
        "\x1e": "-",
        "\x1f": "",
    }
)


def clean_word_text(raw):
    """Normalize Word control characters, field instructions, and image anchors."""
    if not raw:
        return ""
    text = _FIELD_INSTR_RE.sub("", str(raw))
    text = text.replace("\x01", "[image]")
    text = text.translate(_WORD_TRANSLATE)
    lines = [line.rstrip() for line in text.split("\n")]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines)


def _read_word_paragraphs(doc):
    """Read non-empty main-story paragraphs with their document start offsets."""
    paragraphs = _member(doc, "Paragraphs")
    count = int(_member(paragraphs, "Count"))
    result = []
    for index in range(1, count + 1):
        para = paragraphs[index]
        rng = _member(para, "Range")
        start = int(_member(rng, "Start"))
        text = clean_word_text(_member(rng, "Text"))
        if not text.strip():
            continue
        result.append({"start": start, "text": text})
    return result


def _read_word_tables(doc):
    """Read top-level Word tables as row-major cell text grids."""
    tables = _member(doc, "Tables")
    count = int(_member(tables, "Count"))
    result = []
    for index in range(1, count + 1):
        table = tables[index]
        rng = _member(table, "Range")
        start = int(_member(rng, "Start"))
        end = int(_member(rng, "End"))
        cells = _member(rng, "Cells")
        cell_count = int(_member(cells, "Count"))
        entries = {}
        max_row = 0
        max_col = 0
        for cell_index in range(1, cell_count + 1):
            cell = cells[cell_index]
            row = int(_member(cell, "RowIndex"))
            col = int(_member(cell, "ColumnIndex"))
            cell_text = clean_word_text(_member(_member(cell, "Range"), "Text"))
            entries[(row, col)] = cell_text
            max_row = max(max_row, row)
            max_col = max(max_col, col)
        grid = [
            [entries.get((row, col), "") for col in range(1, max_col + 1)]
            for row in range(1, max_row + 1)
        ]
        result.append({"index": index, "start": start, "end": end, "rows": grid})
    return result


_HF_KINDS = (
    ("Headers", "headers"),
    ("Footers", "footers"),
)
_HF_TYPE_NAMES = {1: "primary", 2: "first_page", 3: "even_pages"}
_HF_TYPE_LABELS = {"primary": "default", "first_page": "first page", "even_pages": "even pages"}


def _read_word_headers_footers(doc):
    """Read section headers and footers, skipping linked repeated entries."""
    sections = _member(doc, "Sections")
    count = int(_member(sections, "Count"))
    buckets = {"headers": [], "footers": []}
    for section_index in range(1, count + 1):
        section = sections[section_index]
        for member_name, bucket_name in _HF_KINDS:
            collection = _member(section, member_name, None)
            if collection is None:
                continue
            for kind_index in (1, 2, 3):
                try:
                    item = collection[kind_index]
                    if not _normalize_bool(_member(item, "Exists", False)):
                        continue
                    if section_index > 1 and _normalize_bool(_member(item, "LinkToPrevious", False)):
                        continue
                    text = clean_word_text(_member(_member(item, "Range"), "Text"))
                except Exception:
                    continue
                if not text.strip():
                    continue
                kind = _HF_TYPE_NAMES.get(kind_index, str(kind_index))
                buckets[bucket_name].append({"section": section_index, "type": kind, "text": text})
    return buckets["headers"], buckets["footers"]


def _table_cell_text(value):
    """Collapse a table cell to one TSV-safe field."""
    return str(value).replace("\t", " ").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")


def _render_word(data, budget):
    """Render paragraphs, tables, and headers/footers in document order into the budget."""
    tables = data["tables"]
    table_ranges = [(table["start"], table["end"]) for table in tables]
    items = [(paragraph["start"], 0, paragraph) for paragraph in data["paragraphs"]]
    items += [(table["start"], 1, table) for table in tables]
    items.sort(key=lambda item: (item[0], item[1]))
    blocks = []
    for _, kind, item in items:
        if kind == 0:
            if any(start <= item["start"] < end for start, end in table_ranges):
                continue
            blocks.append(item["text"])
            continue
        rows = ["\t".join(_table_cell_text(cell) for cell in row) for row in item["rows"]]
        blocks.append("\n".join(rows))
    for title, entries in (("Headers", data["headers"]), ("Footers", data["footers"])):
        if not entries:
            continue
        lines = ["--- {} ---".format(title)]
        for entry in entries:
            label = _HF_TYPE_LABELS.get(entry["type"], entry["type"])
            lines.append("[Section {} / {}]\n{}".format(entry["section"], label, entry["text"]))
        blocks.append("\n".join(lines))
    first = True
    for block in blocks:
        if budget.exhausted:
            break
        if block == "":
            continue
        budget.append(block, "" if first else "\n\n")
        first = False


def column_letters(index):
    """Convert a one-based column index to its spreadsheet letters."""
    letters = ""
    n = int(index)
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def cell_text(value):
    """Render one spreadsheet cell value as a single TSV-safe text field."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime.datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return str(value)
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        return format(value, ".15g")
    text = str(value)
    return text.replace("\t", " ").replace("\r\n", "\n").replace("\r", "\n").replace("\n", " ")


def normalize_values(value, rows, cols):
    """Normalize a WPS Range.Value result to a bounded row-major matrix of strings."""
    if value is None:
        return []
    if not isinstance(value, (list, tuple)):
        return [[cell_text(value)]]
    if len(value) == 0:
        return []
    if any(isinstance(item, (list, tuple)) for item in value):
        matrix = [list(item) if isinstance(item, (list, tuple)) else [item] for item in value]
    else:
        flat = list(value)
        if cols > 1 and len(flat) == rows * cols:
            matrix = [flat[index * cols:(index + 1) * cols] for index in range(rows)]
        else:
            matrix = [flat]
    result = []
    for row in matrix[:rows]:
        result.append([cell_text(cell) for cell in list(row)[:cols]])
    return result


def read_spreadsheet(source, budget, max_rows, max_cols):
    """Extract worksheet names and tab-separated used ranges."""
    from pywpsrpc.rpcetapi import createEtRpcInstance

    rpc = _unwrap(createEtRpcInstance(), "createEtRpcInstance", "wps-unavailable")
    app = None
    workbook = None
    try:
        app = _unwrap(rpc.getEtApplication(), "getEtApplication", "wps-unavailable")
        try:
            app.Visible = False
        except Exception:
            pass
        workbooks = _member(app, "Workbooks")
        workbook = _call(workbooks, "Open", source, ReadOnly=True, failure_code="invalid-document")
        worksheets = _member(workbook, "Worksheets")
        count = int(_member(worksheets, "Count"))
        first_sheet = True
        for index in range(1, count + 1):
            if budget.exhausted:
                break
            sheet = worksheets[index]
            name = str(_member(sheet, "Name", ""))
            used = _member(sheet, "UsedRange")
            start_row = int(_member(used, "Row"))
            start_col = int(_member(used, "Column"))
            total_rows = int(_member(_member(used, "Rows"), "Count"))
            total_cols = int(_member(_member(used, "Columns"), "Count"))
            rows = min(total_rows, max_rows)
            cols = min(total_cols, max_cols)
            if rows < total_rows or cols < total_cols:
                budget.truncated = True
            header = "=== Sheet: {} ===".format(name)
            if rows < total_rows or cols < total_cols:
                header += " (showing {}x{} of {}x{})".format(rows, cols, total_rows, total_cols)
            lines = [header]
            if rows > 0 and cols > 0:
                end_row = start_row + rows - 1
                end_col = start_col + cols - 1
                address = "{}{}:{}{}".format(
                    column_letters(start_col), start_row, column_letters(end_col), end_row)
                cell_range = _call(sheet, "Range", address)
                values = _member(cell_range, "Value")
                matrix = normalize_values(values, rows, cols)
                for row in matrix:
                    if budget.exhausted:
                        break
                    lines.append("\t".join(row))
            budget.append("\n".join(lines), "" if first_sheet else "\n\n")
            first_sheet = False
    finally:
        if workbook is not None:
            _safe_call(workbook, "Close")
        if app is not None:
            _safe_call(app, "Quit")


def normalize_presentation_text(raw):
    """Normalize one text-frame value."""
    if raw is None:
        return ""
    text = str(raw)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.rstrip("\n")


def read_presentation(source, budget):
    """Extract text from shapes with text frames on each slide."""
    from pywpsrpc.rpcwppapi import createWppRpcInstance, wppapi

    rpc = _unwrap(createWppRpcInstance(), "createWppRpcInstance", "wps-unavailable")
    app = None
    presentation = None
    try:
        app = _unwrap(rpc.getWppApplication(), "getWppApplication", "wps-unavailable")
        presentations = _member(app, "Presentations")
        presentation = _call(
            presentations,
            "Open",
            source,
            ReadOnly=True,
            WithWindow=wppapi.MsoTriState.msoFalse,
            failure_code="invalid-document",
        )
        slides = _member(presentation, "Slides")
        count = int(_member(slides, "Count"))
        first_slide = True
        for index in range(1, count + 1):
            if budget.exhausted:
                break
            slide = slides[index]
            shapes = _member(slide, "Shapes")
            shape_count = int(_member(shapes, "Count"))
            texts = []
            for shape_index in range(1, shape_count + 1):
                shape = shapes[shape_index]
                if not _normalize_bool(_member(shape, "HasTextFrame", False)):
                    continue
                frame = _member(shape, "TextFrame", None)
                if frame is None:
                    continue
                if not _normalize_bool(_member(frame, "HasText", True)):
                    continue
                text_range = _member(frame, "TextRange", None)
                if text_range is None:
                    continue
                text = normalize_presentation_text(_member(text_range, "Text", ""))
                if text != "":
                    texts.append(text)
            body = "\n".join(texts) if texts else "(no text)"
            budget.append("=== Slide {} ===\n{}".format(index, body), "" if first_slide else "\n\n")
            first_slide = False
    finally:
        if presentation is not None:
            _safe_call(presentation, "Close")
        if app is not None:
            _safe_call(app, "Quit")


def positive_int(value):
    """Parse one positive integer argument."""
    parsed = int(value)
    if parsed < 1:
        raise argparse.ArgumentTypeError("must be a positive integer")
    return parsed


def _stage_stdin(args):
    """Read stdin into a private temporary source file with the supplied extension."""
    data = sys.stdin.buffer.read()
    if len(data) == 0:
        raise ReadFailure("invalid-document", "the document is empty")
    work_dir = tempfile.mkdtemp(prefix="dsh-wps-office-")
    try:
        extension = args.extension if args.extension.startswith(".") else "." + args.extension
        source = os.path.join(work_dir, "document" + extension)
        with open(source, "wb") as handle:
            handle.write(data)
    except Exception:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise
    return source, work_dir


def run(args, source):
    """Validate the helper dependencies, extract the document, and emit the result envelope."""
    try:
        from pywpsrpc.common import QtApp
        from pywpsrpc.rpcetapi import createEtRpcInstance  # noqa: F401
        from pywpsrpc.rpcwppapi import createWppRpcInstance, wppapi  # noqa: F401
        from pywpsrpc.rpcwpsapi import createWpsRpcInstance, wpsapi  # noqa: F401
    except Exception as exc:
        raise ReadFailure("dependency-missing", "{}: {}".format(type(exc).__name__, exc))

    try:
        qt_app = QtApp([sys.argv[0]])
    except Exception as exc:
        raise ReadFailure("wps-unavailable", "WPS Office desktop session could not initialize: {}: {}".format(type(exc).__name__, exc))
    if qt_app is None:
        raise ReadFailure("wps-unavailable", "WPS Office desktop session could not initialize")
    budget = Budget(args.max_bytes)
    if args.family == "word":
        read_word(source, budget)
    elif args.family == "spreadsheet":
        read_spreadsheet(source, budget, args.max_rows, args.max_columns)
    else:
        read_presentation(source, budget)
    emit({"ok": True, "content": budget.text(), "truncated": budget.truncated})


def main(argv=None):
    """Parse arguments and write one result or failure envelope."""
    parser = argparse.ArgumentParser(description="Read Office document text through WPS Office RPC.")
    parser.add_argument("--family", choices=("word", "spreadsheet", "presentation"), required=True)
    parser.add_argument("--extension", required=True)
    parser.add_argument("--max-bytes", type=positive_int, required=True)
    parser.add_argument("--max-rows", type=positive_int, required=True)
    parser.add_argument("--max-columns", type=positive_int, required=True)
    parser.add_argument(
        "--no-xvfb",
        action="store_true",
        help="Run on the current DISPLAY instead of relaunching under xvfb-run",
    )
    parser.add_argument("--source-path", help=argparse.SUPPRESS)
    parser.add_argument("--work-dir", help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    work_dir = args.work_dir
    try:
        if not args.no_xvfb and os.environ.get(UNDER_XVFB_ENV) != "1":
            source, work_dir = _stage_stdin(args)
            script_args = (sys.argv[1:] if argv is None else list(argv)) + [
                "--source-path", source,
                "--work-dir", work_dir,
            ]
            relaunch_under_xvfb(script_args)
        if args.source_path:
            source = args.source_path
        else:
            source, work_dir = _stage_stdin(args)
        run(args, source)
        return 0
    except ReadFailure as failure:
        fail(failure.code, failure.message)
        return 1
    except Exception as exc:
        fail("failed", "{}: {}".format(type(exc).__name__, exc))
        return 1
    finally:
        if work_dir and os.path.isdir(work_dir):
            shutil.rmtree(work_dir, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
