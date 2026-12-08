"""Read-only exploration of Excel .xlsx/.xlsm workbooks (Python 3.10+).

Paths are absolute or relative to the process working directory. Ranges must be
one finite A1 rectangle (e.g. A1, A1:C3, or $A$1:$C$3), without a sheet prefix.
Values are underlying Python values, not Excel's formatted display strings.
Formula values come from saved caches; no formulas or VBA are executed.
Opened workbooks are reused for the process lifetime, separately for formula and
cached-value reads. Files are assumed unchanged while cached; no change detection
or parsed-sheet cache is provided. Restart the process to open updated files.
"""

import atexit
import csv
import io
import json
import re
import sqlite3
from contextlib import closing, contextmanager
from datetime import date, datetime, time, timedelta
from pathlib import Path
from threading import Lock
from typing import Annotated
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula
from pydantic import BaseModel, Field

CELL_READ_MAX_ROWS = 10
CELL_READ_MAX_COLUMNS = 10
XL_RANGE_MAX_CELLS = 20000

_CellReadRange = Annotated[str, Field(description=(
    f"A cell or finite A1 rectangle without a sheet prefix, at most {CELL_READ_MAX_ROWS} rows "
    f"and {CELL_READ_MAX_COLUMNS} columns (e.g. A1:J10 or $B$2:$K$11). Larger ranges raise "
    "ValueError; split them into smaller requests."
))]

__all__ = [
    "get_value_area", "get_cell_values_csv", "get_cell_formulas", "get_named_regions",
    "get_sheet_names",
    "run_excel_sql", "get_drawing_objects_overview",
    "get_drawing_object_description", "get_drawing_object_image_data",
    "close_cached_workbooks",
]

_workbooks: dict[tuple[Path, bool], Workbook] = {}
# Protect opening, use, and closing so concurrent calls cannot duplicate loads
# or close a workbook while another call is reading it.
_workbook_lock = Lock()
_WORKBOOK_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def close_cached_workbooks() -> None:
    """Close all cached workbooks. Used at shutdown and by library callers.

    This is a lifecycle helper, not an MCP tool. Subsequent reads reopen files.
    """
    with _workbook_lock:
        while _workbooks:
            _, workbook = _workbooks.popitem()
            workbook.close()


atexit.register(close_cached_workbooks)

_A1_RANGE = re.compile(
    r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?"
)


def _bounds(excel_range: str) -> dict[str, int]:
    if not isinstance(excel_range, str) or not _A1_RANGE.fullmatch(excel_range):
        raise ValueError("excel_range must be a cell or finite A1 range, e.g. A1:C3")
    min_col, min_row, max_col, max_row = range_boundaries(excel_range.upper())
    if not (1 <= min_col <= max_col <= 16384 and 1 <= min_row <= max_row <= 1048576):
        raise ValueError("excel_range is reversed or exceeds Excel worksheet limits")
    return dict(min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)


def _cell_read_bounds(excel_range: str) -> dict[str, int]:
    bounds = _bounds(excel_range)
    if (bounds["max_row"] - bounds["min_row"] + 1 > CELL_READ_MAX_ROWS
            or bounds["max_col"] - bounds["min_col"] + 1 > CELL_READ_MAX_COLUMNS):
        raise ValueError(f"excel_range must contain at most {CELL_READ_MAX_ROWS} rows and {CELL_READ_MAX_COLUMNS} columns")
    return bounds


@contextmanager
def _workbook(file_name: str, *, data_only: bool):
    path = _workbook_path(file_name)
    with _workbook_lock:
        key = (path, data_only)
        workbook = _workbooks.get(key)
        if workbook is None:
            # Cache only successful loads. Workbooks remain strictly read-only.
            workbook = load_workbook(
                path, read_only=True, data_only=data_only, keep_links=False,
            )
            _workbooks[key] = workbook
        yield workbook


def _workbook_path(file_name: str) -> Path:
    path = Path(file_name).expanduser().resolve()
    if path.suffix.lower() not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        raise ValueError("Supported workbook formats: .xlsx, .xlsm, .xltx, .xltm")
    return path


@contextmanager
def _worksheet(file_name: str, sheet_name: str, *, data_only: bool):
    with _workbook(file_name, data_only=data_only) as workbook:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Worksheet {sheet_name!r} not found. Available sheets: "
                + ", ".join(workbook.sheetnames)
            )
        sheet = workbook[sheet_name]
        if not hasattr(sheet, "iter_rows"):
            raise ValueError(f"{sheet_name!r} is not a cell worksheet")
        # Some producers write incorrect used-range metadata. Each call supplies
        # explicit bounds, so ignore that metadata when streaming the cells.
        sheet.reset_dimensions()
        yield sheet


def get_sheet_names(file_name: str) -> str:
    """Return workbook sheet names, in workbook order, as a JSON array.

    Supports .xlsx/.xlsm and their template variants. Includes hidden sheets.
    Sheet names are returned exactly as stored in the workbook.
    """
    with _workbook(file_name, data_only=False) as workbook:
        return json.dumps(workbook.sheetnames, ensure_ascii=False, indent=2)


def get_named_regions(file_name: str) -> str:
    """Return all workbook-defined names as a JSON array.

    Supports .xlsx/.xlsm and their template variants. Each object has `name`,
    `scope` ("workbook" or the worksheet name), and `refers_to`, exactly as
    stored in the workbook. Names may refer to a cell/range, table reference,
    constant, or formula. Hidden and built-in names (such as print areas and
    print titles) are included and marked with `hidden`.
    """
    regions = []
    path = _workbook_path(file_name)
    with ZipFile(path) as archive:
        workbook_xml = ElementTree.fromstring(archive.read("xl/workbook.xml"))
    namespace = {"main": _WORKBOOK_NS}
    sheets = [
        sheet.get("name")
        for sheet in workbook_xml.findall("main:sheets/main:sheet", namespace)
    ]
    for definition in workbook_xml.findall(
        "main:definedNames/main:definedName", namespace,
    ):
        local_sheet_id = definition.get("localSheetId")
        scope = "workbook"
        if local_sheet_id is not None:
            sheet_index = int(local_sheet_id)
            if not 0 <= sheet_index < len(sheets):
                raise ValueError(
                    f"Defined name {definition.get('name')!r} has invalid "
                    f"localSheetId {local_sheet_id}"
                )
            scope = sheets[sheet_index]
        regions.append({
            "name": definition.get("name"),
            "scope": scope,
            "refers_to": definition.text or "",
            "hidden": definition.get("hidden", "0").lower() in {"1", "true"},
        })
    return json.dumps(regions, ensure_ascii=False, indent=2)


def get_value_area(file_name: str, sheet_name: str, excel_range: str) -> str:
    """Return the smallest rectangle containing non-null cells inside excel_range.

    Supports .xlsx/.xlsm and their template variants. Use a finite A1 range.
    Zero, False, whitespace, errors, and formula cells count as occupied, even
    when a formula has no cached result. Formatting alone does not count.
    Merged cells contribute only their stored anchor value. Return "" if empty,
    "B2" for one occupied cell, or a range such as "B2:B3" otherwise.
    """
    bounds = _bounds(excel_range)
    left, top, right, bottom = 16385, 1048577, 0, 0
    with _worksheet(file_name, sheet_name, data_only=False) as sheet:
        for row in sheet.iter_rows(**bounds):
            for cell in row:
                if cell.value is not None:
                    left = min(left, cell.column)
                    right = max(right, cell.column)
                    top = min(top, cell.row)
                    bottom = max(bottom, cell.row)
    if not right:
        return ""
    first = f"{get_column_letter(left)}{top}"
    last = f"{get_column_letter(right)}{bottom}"
    return first if first == last else f"{first}:{last}"


def get_cell_values_csv(file_name: str, sheet_name: str, excel_range: _CellReadRange) -> str:
    """Return CSV for a bounded A1 rectangle.

    excel_range must be a cell or finite A1 rectangle without a sheet prefix,
    e.g. A1:J10. Limits are specified in the parameter description; split larger
    ranges into smaller requests.

    Supports .xlsx/.xlsm and their template variants. No header or addresses are
    added. Empty cells become empty fields. Standard CSV quoting preserves commas,
    quotes, and line breaks. Records end in CRLF, including the final record.
    Dates/times use Python string representations; Excel display formatting is
    not applied. Formula cells return the last saved cached result, which may be
    stale or blank if absent. This tool does not recalculate formulas.
    """
    bounds = _cell_read_bounds(excel_range)
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    written_rows = 0
    with _worksheet(file_name, sheet_name, data_only=True) as sheet:
        for row in sheet.iter_rows(**bounds, values_only=True):
            writer.writerow(row)
            written_rows += 1
    # The streaming reader can omit trailing rows beyond the XML's last row.
    # CSV must retain the exact requested rectangle, even on an empty sheet.
    empty_row = [None] * (bounds["max_col"] - bounds["min_col"] + 1)
    row_count = bounds["max_row"] - bounds["min_row"] + 1
    for _ in range(row_count - written_rows):
        writer.writerow(empty_row)
    return output.getvalue()


def get_cell_formulas(file_name: str, sheet_name: str, excel_range: _CellReadRange) -> str:
    """Return a JSON object mapping cell addresses to formula strings, including '='.

    excel_range must be a cell or finite A1 rectangle without a sheet prefix,
    e.g. A1:J10. Limits are specified in the parameter description; split larger
    ranges into smaller requests.

    Supports .xlsx/.xlsm and their template variants.
    Constants are omitted, including literal text that begins with '='. Return
    '{}' when no formulas exist. Shared formulas are expanded by openpyxl.
    Array formulas appear at their anchor cell only. Excel what-if data-table
    definitions have no formula string and raise ValueError rather than silently
    disappearing. Formula expressions are returned without evaluation.
    """
    bounds = _cell_read_bounds(excel_range)
    formulas = {}
    with _worksheet(file_name, sheet_name, data_only=False) as sheet:
        for row in sheet.iter_rows(**bounds):
            for cell in row:
                if cell.data_type != "f":
                    continue
                formula = cell.value
                if isinstance(formula, ArrayFormula):
                    formula = formula.text
                if not isinstance(formula, str):
                    raise ValueError(
                        f"Formula at {cell.coordinate} has no textual expression "
                        "(e.g. an Excel what-if data table)"
                    )
                formulas[cell.coordinate] = formula
    return json.dumps(formulas, ensure_ascii=False, indent=2)


class ExcelSQLTable(BaseModel):
    """A worksheet rectangle to load into a named SQLite table."""

    workbook_path: str = Field(description="Path to the Excel workbook.")
    sheet_name: str = Field(description="Exact worksheet name.")
    excel_range: str = Field(description="Finite A1 rectangle; its first row contains column names.")


def _sqlite_value(value):
    if isinstance(value, (datetime, date, time)):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if isinstance(value, bool):
        return int(value)
    return value


def _sql_authorizer(action, arg1, arg2, database, source):
    # Scripts may transform the in-memory database but must not access files or
    # change connection settings. Extension loading is also unavailable.
    if action in (sqlite3.SQLITE_ATTACH, sqlite3.SQLITE_DETACH, sqlite3.SQLITE_PRAGMA):
        return sqlite3.SQLITE_DENY
    if action == sqlite3.SQLITE_FUNCTION and (arg2 or "").lower() == "load_extension":
        return sqlite3.SQLITE_DENY
    return sqlite3.SQLITE_OK


def _quote_identifier(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def run_excel_sql(
    tables: dict[str, ExcelSQLTable] | None = None, sql_script: str = "", result_query: str = "",
) -> dict:
    """Check calculations by querying Excel ranges in an in-memory SQLite database.

    Map each SQLite table name to an object with workbook_path, sheet_name and
    excel_range, for example {"Sales": {"workbook_path": "/tmp/book.xlsx",
    "sheet_name": "Data", "excel_range": "A1:C20"}}. Each range's first row
    must contain nonempty, unique text column names. Blank data rows are dropped.
    tables may be omitted. xl_range(path, sheet, range) returns JSON rows keyed
    by column letter and _row (limited by XL_RANGE_MAX_CELLS; trailing blank rows omitted).
    xl_cell(path, sheet, address) returns a single cached value. Assumptions may
    be created with SQL statements in sql_script. Values use saved formula caches; formulas are not recalculated.
    Dates and times become ISO strings, durations become strings, and booleans
    become 0 or 1. Columns have no SQLite type affinity.

    sql_script may contain SQL transformations of the in-memory tables (or be
    empty). result_query must be one read-only, result-producing statement and
    may return at most 100 rows. Returns {"columns": [...], "rows": [[...]]}.
    Database attachment, pragmas, and extension loading are disallowed.
    """
    with closing(sqlite3.connect(":memory:")) as conn:
        conn.set_authorizer(_sql_authorizer)
        def xl_range(path, sheet_name, excel_range):
            bounds = _bounds(excel_range)
            if (bounds["max_row"] - bounds["min_row"] + 1) * (bounds["max_col"] - bounds["min_col"] + 1) > XL_RANGE_MAX_CELLS:
                raise ValueError(f"xl_range is limited to {XL_RANGE_MAX_CELLS} cells")
            result = []
            with _worksheet(path, sheet_name, data_only=True) as sheet:
                for row_num, row in enumerate(sheet.iter_rows(**bounds, values_only=True), bounds["min_row"]):
                    result.append({"_row": row_num, **{get_column_letter(col): _sqlite_value(value) for col, value in enumerate(row, bounds["min_col"])}})
            while result and all(value is None for key, value in result[-1].items() if key != "_row"):
                result.pop()
            return json.dumps(result, ensure_ascii=False)

        def xl_cell(path, sheet_name, address):
            bounds = _bounds(address)
            if bounds["min_col"] != bounds["max_col"] or bounds["min_row"] != bounds["max_row"]:
                raise ValueError("xl_cell requires a single cell")
            with _worksheet(path, sheet_name, data_only=True) as sheet:
                row = next(sheet.iter_rows(**bounds, values_only=True), None)
                return _sqlite_value(row[0]) if row else None

        conn.create_function("xl_range", 3, xl_range)
        conn.create_function("xl_cell", 3, xl_cell)
        for table_name, table in (tables or {}).items():
            if not isinstance(table_name, str) or not table_name or '\x00' in table_name:
                raise ValueError("Table names must be nonempty strings without NUL characters")
            # Accept ordinary dictionaries for direct Python callers as well as MCP.
            table = ExcelSQLTable.model_validate(table)
            bounds = _bounds(table.excel_range)
            with _worksheet(table.workbook_path, table.sheet_name, data_only=True) as sheet:
                rows = sheet.iter_rows(**bounds, values_only=True)
                headers = next(rows, None)
                if not headers or not all(isinstance(h, str) and h.strip() and '\x00' not in h for h in headers):
                    raise ValueError(f"Invalid column headers in table {table_name!r}")
                if len({h.lower() for h in headers}) != len(headers):
                    raise ValueError(f"Duplicate column headers in table {table_name!r}")
                columns = ", ".join(_quote_identifier(h) for h in headers)
                conn.execute(f"CREATE TABLE {_quote_identifier(table_name)} ({columns})")
                placeholders = ", ".join("?" for _ in headers)
                conn.executemany(
                    f"INSERT INTO {_quote_identifier(table_name)} VALUES ({placeholders})",
                    (tuple(_sqlite_value(value) for value in row) for row in rows if any(value is not None for value in row)),
                )
        conn.executescript(sql_script)
        # Set query_only before authorizing the final statement. The authorizer
        # itself prevents the supplied SQL from changing this setting.
        conn.set_authorizer(None)
        conn.execute("PRAGMA query_only = ON")
        conn.set_authorizer(_sql_authorizer)
        cursor = conn.execute(result_query)
        if cursor.description is None:
            raise ValueError("result_query must return rows")
        rows = cursor.fetchmany(101)
        if len(rows) > 100:
            raise ValueError("Result exceeds 100 rows")
        if any(isinstance(value, bytes) for row in rows for value in row):
            raise ValueError("Result contains a BLOB; convert it to text in SQL")
        return {"columns": [column[0] for column in cursor.description],
                "rows": [list(row) for row in rows]}

# Drawing parts are read directly from the ZIP, without extracting untrusted paths.
_DRAW = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
_EMU = 9525


def _local(tag):
    return tag.rsplit('}', 1)[-1]


def _relationships(archive, part):
    import posixpath
    folder, name = posixpath.split(part)
    relpath = posixpath.join(folder, '_rels', name + '.rels')
    if relpath not in archive.namelist():
        return {}
    root = ElementTree.fromstring(archive.read(relpath))
    return {r.get('Id'): posixpath.normpath(posixpath.join(folder, r.get('Target').lstrip('/'))) if not r.get('Target', '').startswith('/') else r.get('Target').lstrip('/')
            for r in root if r.get('TargetMode') != 'External'}


def _drawing_records(file_name, sheet_name):
    import math
    path = _workbook_path(file_name)
    with ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read('xl/workbook.xml'))
        sheets = workbook.findall(f'{{{_WORKBOOK_NS}}}sheets/{{{_WORKBOOK_NS}}}sheet')
        sheet = next ( (s for s in sheets if s.get('name') == sheet_name), None)
        if sheet is None:
            raise ValueError(f'Worksheet {sheet_name!r} not found')
        sheetpart = _relationships(archive, 'xl/workbook.xml').get(sheet.get(f'{{{_REL}}}id'))
        if not sheetpart:
            raise ValueError('Worksheet relationship not found')
        xml = ElementTree.fromstring(archive.read(sheetpart))
        sheetrels = _relationships(archive, sheetpart)
        fmt = xml.find(f'{{{_WORKBOOK_NS}}}sheetFormatPr')
        default_width = float(fmt.get('defaultColWidth', '8.43')) if fmt is not None else 8.43
        default_height = float(fmt.get('defaultRowHeight', '15')) if fmt is not None else 15
        cols = []
        for col in xml.findall(f'{{{_WORKBOOK_NS}}}cols/{{{_WORKBOOK_NS}}}col'):
            cols.append((int(col.get('min')), int(col.get('max')), 0 if col.get('hidden') in ('1', 'true') else float(col.get('width', default_width))))
        heights = {int(r.get('r')): 0 if r.get('hidden') in ('1', 'true') else float(r.get('ht', default_height)) * 4 / 3
                   for r in xml.findall(f'{{{_WORKBOOK_NS}}}sheetData/{{{_WORKBOOK_NS}}}row') if r.get('r') and (r.get('ht') or r.get('hidden') in ('1', 'true'))}
        def col_width(n):
            width = next((w for lo, hi, w in reversed(cols) if lo <= n <= hi), default_width)
            return math.floor((256 * width + math.floor(128 / 7)) / 256 * 7) if width else 0
        def row_height(n):
            return heights.get(n, default_height * 4 / 3)
        def absolute(col, row, x=0, y=0):
            return sum(col_width(n) for n in range(1, col + 1)) + x, sum(row_height(n) for n in range(1, row + 1)) + y
        def locate(x, y):
            x, y = max(0, x), max(0, y)
            col = row = 1
            while col < 16384 and (w := col_width(col)) <= x:
                x -= w
                col += 1
            while row < 1048576 and (h := row_height(row)) <= y:
                y -= h
                row += 1
            return {'cell': f'{get_column_letter(col)}{row}', 'offset_px': {'x': round(x, 2), 'y': round(y, 2)}}
        def marker(node):
            if node is None:
                return None
            return absolute(int(node.findtext(f'{{{_DRAW}}}col', '0')), int(node.findtext(f'{{{_DRAW}}}row', '0')), int(node.findtext(f'{{{_DRAW}}}colOff', '0')) / _EMU, int(node.findtext(f'{{{_DRAW}}}rowOff', '0')) / _EMU)
        records = []
        def walk(obj, part, rels, rect, source, parent=None, group_transform=None):
            tag = _local(obj.tag)
            types = {'pic': ('pic', 'image'), 'sp': ('sp', 'shape'), 'cxnSp': ('cxn', 'connector'), 'grpSp': ('grp', 'group'), 'graphicFrame': ('frame', 'graphic_frame'), 'contentPart': ('ink', 'ink')}
            if tag not in types:
                return
            prefix, typ = types[tag]
            nv = next((e for e in obj.iter() if _local(e.tag) == 'cNvPr'), None)
            if nv is None or nv.get('id') is None:
                return
            if tag == 'sp' and any(e.get('txBox') in ('1', 'true') for e in obj.iter() if _local(e.tag) == 'cNvSpPr'):
                prefix, typ = 'tb', 'textbox'
            if tag == 'graphicFrame':
                uri = next((e.get('uri', '') for e in obj.iter() if _local(e.tag) == 'graphicData'), '')
                if 'chart' in uri: prefix, typ = 'chart', 'chart'
                elif 'diagram' in uri: prefix, typ = 'smartart', 'smartart'
                elif 'table' in uri: prefix, typ = 'table', 'table'
            ident = prefix + nv.get('id')
            if group_transform:
                xfrm = next((e for e in obj.iter() if _local(e.tag) == 'xfrm'), None)
                if xfrm is not None:
                    off, ext = xfrm.find(f'{{{_A}}}off'), xfrm.find(f'{{{_A}}}ext')
                    if off is not None and ext is not None:
                        gx, gy, sx, sy, cx, cy = group_transform
                        x = gx + (int(off.get('x', 0)) - cx) * sx
                        y = gy + (int(off.get('y', 0)) - cy) * sy
                        rect = (x, y, x + int(ext.get('cx', 0)) * sx, y + int(ext.get('cy', 0)) * sy)
                        source = 'computed'
            x1, y1, x2, y2 = rect
            start, end = locate(x1, y1), locate(x2, y2)
            texts = [e.text for e in obj.iter() if _local(e.tag) == 't' and e.text]
            text = ' '.join(texts)
            clean = ElementTree.fromstring(ElementTree.tostring(obj))
            for e in clean.iter():
                for child in list(e):
                    if _local(child.tag) == 'extLst': e.remove(child)
            xml_text = ElementTree.tostring(clean, encoding='unicode')
            rec = {'id': ident, 'type': typ, 'name': nv.get('name', ''), 'alt_text': nv.get('descr', ''), 'text': text,
                   'cell_range': start['cell'] if start['cell'] == end['cell'] else start['cell'] + ':' + end['cell'],
                   'from': start, 'to': end, 'size_px': {'width': round(x2-x1, 2), 'height': round(y2-y1, 2)},
                   'position_source': source, 'parent': parent, 'children': [], 'xml': xml_text[:30000] + ('…' if len(xml_text) > 30000 else '')}
            for e in obj.iter():
                local = _local(e.tag)
                if local in ('stCxn', 'endCxn'): rec['start_object' if local == 'stCxn' else 'end_object'] = e.get('id')
                if local in ('headEnd', 'tailEnd'): rec['head_end' if local == 'headEnd' else 'tail_end'] = dict(e.attrib)
            blip = next((e for e in obj.iter() if _local(e.tag) == 'blip'), None)
            if blip is not None: rec['_image'] = rels.get(blip.get(f'{{{_REL}}}embed'))
            chart = next((e for e in obj.iter() if e.tag == f'{{{_C}}}chart'), None)
            if chart is not None:
                chartpart = rels.get(chart.get(f'{{{_REL}}}id'))
                if chartpart and chartpart in archive.namelist():
                    chartxml = ElementTree.fromstring(archive.read(chartpart))
                    rec['chart_titles'] = [' '.join(t.text for t in title.iter() if _local(t.tag) == 't' and t.text) for title in chartxml.iter() if _local(title.tag) == 'title']
                    rec['series_references'] = [e.text for e in chartxml.iter() if e.tag == f'{{{_C}}}f' and e.text]
            records.append(rec)
            if tag == 'grpSp':
                xf = obj.find(f'{{{_DRAW}}}grpSpPr/{{{_A}}}xfrm')
                transform = None
                if xf is not None:
                    co, ce = xf.find(f'{{{_A}}}chOff'), xf.find(f'{{{_A}}}chExt')
                    if co is not None and ce is not None and int(ce.get('cx', 0)) and int(ce.get('cy', 0)):
                        transform = (x1, y1, (x2-x1)/int(ce.get('cx')), (y2-y1)/int(ce.get('cy')), int(co.get('x', 0)), int(co.get('y', 0)))
                for child in obj:
                    before = len(records)
                    walk(child, part, rels, rect, 'computed', ident, transform)
                    if len(records) > before: rec['children'].append(records[before]['id'])
        for drawing in xml.findall(f'{{{_WORKBOOK_NS}}}drawing'):
            part = sheetrels.get(drawing.get(f'{{{_REL}}}id'))
            if not part or part not in archive.namelist(): continue
            root = ElementTree.fromstring(archive.read(part)); rels = _relationships(archive, part)
            for anchor in root:
                kind = _local(anchor.tag)
                start = marker(anchor.find(f'{{{_DRAW}}}from'))
                end = marker(anchor.find(f'{{{_DRAW}}}to'))
                if kind == 'absoluteAnchor':
                    pos = anchor.find(f'{{{_DRAW}}}pos')
                    start = (int(pos.get('x', 0))/_EMU, int(pos.get('y', 0))/_EMU) if pos is not None else (0, 0)
                if start is None: continue
                if end is None:
                    ext = anchor.find(f'{{{_DRAW}}}ext')
                    end = (start[0]+int(ext.get('cx', 0))/_EMU, start[1]+int(ext.get('cy', 0))/_EMU) if ext is not None else start
                for obj in anchor: walk(obj, part, rels, (*start, *end), 'stored anchor' if kind == 'twoCellAnchor' else 'computed')
        # VML anchors use column/row indices with offsets in 1/1024 and 1/256
        # of the corresponding cell dimensions.
        for legacy in xml.findall(f'{{{_WORKBOOK_NS}}}legacyDrawing'):
            part = sheetrels.get(legacy.get(f'{{{_REL}}}id'))
            if not part or part not in archive.namelist(): continue
            vroot = ElementTree.fromstring(archive.read(part))
            for shape in vroot.iter():
                if _local(shape.tag) != 'shape': continue
                client = next((e for e in shape if _local(e.tag) == 'ClientData'), None)
                if client is None: continue
                objtype = client.get('ObjectType', 'object').lower()
                anchor = next((e.text for e in client if _local(e.tag) == 'Anchor'), None)
                if not anchor: continue
                try:
                    c1, dx1, r1, dy1, c2, dx2, r2, dy2 = map(int, anchor.split(','))
                except ValueError:
                    continue
                x1, y1 = absolute(c1, r1, col_width(c1+1)*dx1/1024, row_height(r1+1)*dy1/256)
                x2, y2 = absolute(c2, r2, col_width(c2+1)*dx2/1024, row_height(r2+1)*dy2/256)
                start, end = locate(x1, y1), locate(x2, y2)
                rawid = shape.get('id', '')
                match = re.search(r'(\d+)$', rawid)
                if not match: continue
                ident = 'vml' + match.group(1)
                fulltext = ' '.join(t.strip() for t in shape.itertext() if t.strip())
                records.append({'id': ident, 'type': 'vml_' + objtype, 'name': rawid, 'alt_text': shape.get('alt', ''),
                    'text': fulltext, 'cell_range': start['cell'] if start['cell'] == end['cell'] else start['cell'] + ':' + end['cell'],
                    'from': start, 'to': end, 'size_px': {'width': round(x2-x1, 2), 'height': round(y2-y1, 2)},
                    'position_source': 'stored anchor', 'parent': None, 'children': [],
                    'xml': ElementTree.tostring(shape, encoding='unicode')[:30000]})
        # Resolve connector references within the sheet to stable IDs.
        ids = {re.search(r'\d+$', r['id']).group(): r['id'] for r in records}
        for rec in records:
            for key in ('start_object', 'end_object'):
                if key in rec: rec[key] = ids.get(rec[key], rec[key])
        records.sort(key=lambda r: (r['from']['cell'] and int(re.search(r'\d+', r['from']['cell']).group()), r['from']['offset_px']['y'], r['from']['cell'] and range_boundaries(r['from']['cell'])[0], r['from']['offset_px']['x']))
        images = {r['id']: archive.read(r['_image']) for r in records if r.get('_image') in archive.namelist()}
        for r in records: r.pop('_image', None)
        return records, images


def get_drawing_objects_overview(file_name: str, sheet_name: str) -> dict:
    """List drawing objects in worksheet reading order, with stable drawing IDs."""
    records, _ = _drawing_records(file_name, sheet_name)
    keys = ('id', 'type', 'name', 'cell_range', 'parent', 'start_object', 'end_object')
    objects = [{**{k: r[k] for k in keys if k in r}, 'text_preview': r['text'][:200]} for r in records]
    return {'object_count': len(objects), 'objects': objects}


def get_drawing_object_description(file_name: str, sheet_name: str, object_ids: list[str]) -> list[dict]:
    """Describe drawing objects by ID, including geometry, text and source XML."""
    records, _ = _drawing_records(file_name, sheet_name)
    by_id = {r['id']: r for r in records}
    missing = [i for i in object_ids if i not in by_id]
    if missing: raise ValueError(f'Drawing objects not found: {missing}')
    return [by_id[i] for i in object_ids]


def get_drawing_object_image_data(file_name: str, sheet_name: str, object_id: str) -> bytes:
    """Return the image object as PNG bytes. Other drawing types are unsupported."""
    from PIL import Image
    records, images = _drawing_records(file_name, sheet_name)
    record = next((r for r in records if r['id'] == object_id), None)
    if record is None: raise ValueError(f'Drawing object {object_id!r} not found')
    if record['type'] != 'image': raise ValueError('Only image objects are supported')
    if object_id not in images: raise ValueError('Image data is missing or external')
    output = io.BytesIO()
    try:
        with Image.open(io.BytesIO(images[object_id])) as image:
            image.save(output, format='PNG')
        return output.getvalue()
    except (OSError, ValueError) as exc:
        # Pillow cannot decode some vector formats; ImageMagick may provide a
        # platform-specific EMF/WMF delegate. Never invoke a shell.
        import shutil
        import subprocess
        executable = shutil.which('magick') or shutil.which('convert')
        if not executable:
            raise ValueError('This image format requires an ImageMagick decoder') from exc
        result = subprocess.run([executable, '-', 'png:-'], input=images[object_id],
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
        if result.returncode or not result.stdout.startswith(b'\x89PNG\r\n\x1a\n'):
            raise ValueError('Image format could not be converted to PNG') from exc
        return result.stdout
