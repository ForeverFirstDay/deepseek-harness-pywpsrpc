#!/usr/bin/env python3
"""Read Office document text through WPS Office RPC (pywpsrpc).

The helper reads the document bytes from stdin into a private temporary file
with the supplied extension, opens it read-only through the matching WPS
component, and prints one ``DSH_WPS_RESULT:`` JSON line on stdout. The input
document is never modified. Linux WPS Office and pywpsrpc are required.
"""

import argparse
import datetime
import json
import math
import os
import shutil
import sys
import tempfile

RESULT_MARKER = "DSH_WPS_RESULT:"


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


def normalize_word_text(raw):
    """Normalize one WPS Writer paragraph's text and cell markers."""
    if raw is None:
        return ""
    text = str(raw)
    text = text.replace("\r\x07", "\t").replace("\x07", "")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.rstrip("\t\n")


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


def read_word(path, budget):
    """Extract paragraph text from a Writer-compatible document."""
    from pywpsrpc.common import S_OK
    from pywpsrpc.rpcwpsapi import createWpsRpcInstance, wpsapi

    hr, rpc = createWpsRpcInstance()
    if hr != S_OK:
        raise ReadFailure("wps-unavailable", "WPS Writer RPC instance could not start ({})".format(format_hr(hr)))
    app = None
    doc = None
    try:
        hr, app = rpc.getWpsApplication()
        if hr != S_OK:
            raise ReadFailure("wps-unavailable", "WPS Writer application could not start ({})".format(format_hr(hr)))
        try:
            app.Visible = False
        except Exception as _ignored:
            pass
        hr, doc = app.Documents.Open(path, ReadOnly=True)
        if hr != S_OK:
            raise ReadFailure("invalid-document", "WPS Writer could not open the document ({})".format(format_hr(hr)))
        paragraphs = doc.Paragraphs
        count = int(paragraphs.Count)
        first = True
        for index in range(1, count + 1):
            if budget.exhausted:
                break
            text = normalize_word_text(paragraphs[index].Range.Text)
            if text == "":
                continue
            budget.append(text, "" if first else "\n")
            first = False
    finally:
        if doc is not None:
            try:
                doc.Close(wpsapi.wdDoNotSaveChanges)
            except Exception as _ignored:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception as _ignored:
                pass


def read_spreadsheet(path, budget, max_rows, max_cols):
    """Extract worksheet names and tab-separated used ranges."""
    from pywpsrpc.common import S_OK
    from pywpsrpc.rpcetapi import createEtRpcInstance

    hr, rpc = createEtRpcInstance()
    if hr != S_OK:
        raise ReadFailure("wps-unavailable", "WPS Spreadsheets RPC instance could not start ({})".format(format_hr(hr)))
    app = None
    workbook = None
    try:
        hr, app = rpc.getEtApplication()
        if hr != S_OK:
            raise ReadFailure("wps-unavailable", "WPS Spreadsheets application could not start ({})".format(format_hr(hr)))
        try:
            app.Visible = False
        except Exception as _ignored:
            pass
        hr, workbook = app.Workbooks.Open(path, ReadOnly=True)
        if hr != S_OK:
            raise ReadFailure("invalid-document", "WPS Spreadsheets could not open the workbook ({})".format(format_hr(hr)))
        worksheets = workbook.Worksheets
        count = int(worksheets.Count)
        first_sheet = True
        for index in range(1, count + 1):
            if budget.exhausted:
                break
            sheet = worksheets[index]
            name = str(sheet.Name)
            used = sheet.UsedRange
            start_row = int(used.Row)
            start_col = int(used.Column)
            total_rows = int(used.Rows.Count)
            total_cols = int(used.Columns.Count)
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
                values = normalize_values(sheet.Range(address).Value, rows, cols)
                for row in values:
                    if budget.exhausted:
                        break
                    lines.append("\t".join(row))
            budget.append("\n".join(lines), "" if first_sheet else "\n\n")
            first_sheet = False
    finally:
        if workbook is not None:
            try:
                workbook.Close()
            except Exception as _ignored:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception as _ignored:
                pass


def normalize_presentation_text(raw):
    """Normalize one text-frame value."""
    if raw is None:
        return ""
    text = str(raw)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text.rstrip("\n")


def read_presentation(path, budget):
    """Extract text from shapes with text frames on each slide."""
    from pywpsrpc.common import S_OK
    from pywpsrpc.rpcwppapi import createWppRpcInstance, wppapi

    hr, rpc = createWppRpcInstance()
    if hr != S_OK:
        raise ReadFailure("wps-unavailable", "WPS Presentation RPC instance could not start ({})".format(format_hr(hr)))
    app = None
    presentation = None
    try:
        hr, app = rpc.getWppApplication()
        if hr != S_OK:
            raise ReadFailure("wps-unavailable", "WPS Presentation application could not start ({})".format(format_hr(hr)))
        hr, presentation = app.Presentations.Open(
            path, ReadOnly=True, WithWindow=wppapi.MsoTriState.msoFalse)
        if hr != S_OK:
            raise ReadFailure("invalid-document", "WPS Presentation could not open the presentation ({})".format(format_hr(hr)))
        slides = presentation.Slides
        count = int(slides.Count)
        first_slide = True
        for index in range(1, count + 1):
            if budget.exhausted:
                break
            slide = slides[index]
            shapes = slide.Shapes
            shape_count = int(shapes.Count)
            texts = []
            for shape_index in range(1, shape_count + 1):
                shape = shapes[shape_index]
                try:
                    has_text_frame = bool(shape.HasTextFrame)
                except Exception as _ignored:
                    has_text_frame = False
                if not has_text_frame:
                    continue
                frame = shape.TextFrame
                try:
                    has_text = bool(frame.HasText)
                except Exception as _ignored:
                    has_text = True
                if not has_text:
                    continue
                text = normalize_presentation_text(frame.TextRange.Text)
                if text != "":
                    texts.append(text)
            body = "\n".join(texts) if texts else "(no text)"
            budget.append("=== Slide {} ===\n{}".format(index, body), "" if first_slide else "\n\n")
            first_slide = False
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception as _ignored:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception as _ignored:
                pass


def positive_int(value):
    """Parse one positive integer argument."""
    parsed = int(value)
    if parsed < 1:
        raise argparse.ArgumentTypeError("must be a positive integer")
    return parsed


def run(args):
    """Validate the helper dependencies, extract the document, and emit the result envelope."""
    try:
        from pywpsrpc.common import QtApp
        from pywpsrpc.rpcetapi import createEtRpcInstance  # noqa: F401
        from pywpsrpc.rpcwppapi import createWppRpcInstance  # noqa: F401
        from pywpsrpc.rpcwpsapi import createWpsRpcInstance  # noqa: F401
    except Exception as exc:
        raise ReadFailure("dependency-missing", "{}: {}".format(type(exc).__name__, exc))

    data = sys.stdin.buffer.read()
    if len(data) == 0:
        raise ReadFailure("invalid-document", "the document is empty")
    temp_dir = tempfile.mkdtemp(prefix="dsh-wps-office-")
    try:
        extension = args.extension if args.extension.startswith(".") else "." + args.extension
        source = os.path.join(temp_dir, "document" + extension)
        with open(source, "wb") as handle:
            handle.write(data)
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
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def main(argv=None):
    """Parse arguments and write one result or failure envelope."""
    parser = argparse.ArgumentParser(description="Read Office document text through WPS Office RPC.")
    parser.add_argument("--family", choices=("word", "spreadsheet", "presentation"), required=True)
    parser.add_argument("--extension", required=True)
    parser.add_argument("--max-bytes", type=positive_int, required=True)
    parser.add_argument("--max-rows", type=positive_int, required=True)
    parser.add_argument("--max-columns", type=positive_int, required=True)
    args = parser.parse_args(argv)
    try:
        run(args)
        return 0
    except ReadFailure as failure:
        fail(failure.code, failure.message)
        return 1
    except Exception as exc:
        fail("failed", "{}: {}".format(type(exc).__name__, exc))
        return 1


if __name__ == "__main__":
    sys.exit(main())
