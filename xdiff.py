#!/usr/bin/env python3
"""xdiff - Offline, zero-dependency Excel (.xlsx/.xlsm) formula & value diff tool.

Parses OOXML (ECMA-376) directly using Python's standard library:
- Ignores formatting, styles, column widths, and harmless resave noise
- Decouples xl/sharedStrings.xml to prevent string-pool index shift false positives
- Aligns rows across insertions/deletions via row fingerprints
- Highlights hidden risks like formulas overwritten with hardcoded constants
"""

from __future__ import annotations

import argparse
import datetime
import difflib
import html as html_lib
import json
import math
import os
import posixpath
import re
import sys
import tempfile
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from functools import lru_cache
from pathlib import Path
from typing import Any, Union
from urllib.parse import unquote
from xml.parsers import expat

__version__ = "0.1.0"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

TAG_SI = f"{{{NS_MAIN}}}si"
TAG_T = f"{{{NS_MAIN}}}t"
TAG_R = f"{{{NS_MAIN}}}r"
TAG_ROW = f"{{{NS_MAIN}}}row"
TAG_C = f"{{{NS_MAIN}}}c"
TAG_F = f"{{{NS_MAIN}}}f"
TAG_V = f"{{{NS_MAIN}}}v"
TAG_IS = f"{{{NS_MAIN}}}is"
TAG_SHEET = f"{{{NS_MAIN}}}sheet"
TAG_NUMFMTS = f"{{{NS_MAIN}}}numFmts"
TAG_NUMFMT = f"{{{NS_MAIN}}}numFmt"
TAG_CELLXFS = f"{{{NS_MAIN}}}cellXfs"
TAG_XF = f"{{{NS_MAIN}}}xf"
TAG_REL = f"{{{NS_PKG_REL}}}Relationship"

ATTR_R_ID = f"{{{NS_REL}}}id"

# Standard Excel built-in date/time numFmtId codes
BUILTIN_DATE_FMT_IDS = {
    14, 15, 16, 17, 22,
    27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    50, 51, 52, 53, 54, 55, 56, 57, 58,
}
FORMULA_PART_RE = re.compile(
    r'(?P<literal>"(?:[^"]|"")*")'
    r"|'(?:[^']|'')*'"
    r"|\[(?:'(?:[\[\]'#@]|(?![\[\]'#@]))|[^'\[\]]|"
    r"\[(?:'(?:[\[\]'#@]|(?![\[\]'#@]))|[^'\[\]])*\])*\]"
    r"|(?P<qualifier>(?<![\w.\\])[\w.\\]+(?::[\w.\\]+)?!|!)"
    r"|(?<![\w.\\$])(?P<reference>"
    r"(?P<column>\$?[A-Za-z]{1,3})(?P<row>\$?[1-9][0-9]{0,6})"
    r"|\$?[1-9][0-9]{0,6}:\$?[1-9][0-9]{0,6}"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
    r")(?![\w.\\$!]|[ \t\r\n]*[(\[])"
    r"|(?P<space>\s+)",
)
REFERENCE_PART_RE = re.compile(r"(\$?[A-Z]+)(\$?[0-9]+)?|(\$?[0-9]+)")
DATE_CODE_STRIP_RE = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.')
ELAPSED_TIME_RE = re.compile(r"\[(?:h+|m+|s+)\]", re.IGNORECASE)
EXCEL_EPOCH = datetime.datetime(1899, 12, 31)
EXCEL_1904_EPOCH = datetime.datetime(1904, 1, 1)
MAX_EXCEL_ROW = 1048576
MAX_EXCEL_COL = 16384

# Lightweight Cell tuple: (display_value: str, formula: str, cell_type: str)
# cell_type: 'n' (number), 'd' (date), 's' (string), 'b' (bool), 'e' (error), '' (empty)
Cell = tuple[str, str, str]
EMPTY_CELL: Cell = ("", "", "")
ParsedRow = tuple[int, dict[int, Cell]]
RowKey = Union[int, tuple[tuple[int, Cell], ...]]
Row = tuple[int, dict[int, Cell], RowKey]


class WorkbookError(ValueError):
    """An incomplete, malformed or unsupported workbook."""


def col_to_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def index_to_col(idx: int) -> str:
    chars = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def _is_calendar_format(code: str) -> bool:
    # Elapsed formats (e.g. [h]:mm:ss) are durations, stored as numbers.
    if ELAPSED_TIME_RE.search(code):
        return False
    cleaned = DATE_CODE_STRIP_RE.sub("", code).lower()
    # Time-only styles don't imply a calendar date. Keep the complete number.
    return bool(re.search(r"[yd]", cleaned) or ("m" in cleaned and not re.search(r"[hs]", cleaned)))


def _format_excel_date(serial_str: str, date1904: bool) -> str:
    try:
        serial = float(serial_str)
        if not math.isfinite(serial) or serial < 0:
            return serial_str
        # Excel reserves serial 60 for the fictitious 1900-02-29.
        if not date1904 and 60 <= serial < 61:
            dt = EXCEL_EPOCH + datetime.timedelta(days=serial - 60)
            return "1900-02-29" + _date_text(dt)[10:]
        epoch = EXCEL_1904_EPOCH if date1904 else EXCEL_EPOCH
        days = serial - 1 if not date1904 and serial >= 61 else serial
        return _date_text(epoch + datetime.timedelta(days=days))
    except (ValueError, OverflowError):
        return serial_str


def _date_text(dt: datetime.datetime) -> str:
    if dt.time() == datetime.time() and dt.tzinfo is None:
        return dt.date().isoformat()
    if dt.microsecond and dt.tzinfo is None:
        return dt.isoformat(sep=" ").rstrip("0").rstrip(".")
    return dt.isoformat(sep=" ")


def _translate_component(col: str, row: str, row_delta: int, col_delta: int, relative: bool) -> str | None:
    letters = col.lstrip("$")
    if len(letters) == 3 and letters > "XFD":
        return None
    if row:
        number = int(row.lstrip("$"))
        if number > MAX_EXCEL_ROW:
            return None
        if not row.startswith("$"):
            number += row_delta
            if relative:
                # NUL cannot occur in OOXML text, so this marker cannot alias a table reference.
                row = f"\0{number}\0"
            elif 1 <= number <= MAX_EXCEL_ROW:
                row = str(number)
            else:
                return "#REF!"
    if col_delta and col and not col.startswith("$"):
        number = col_to_index(col) + col_delta
        if not 1 <= number <= MAX_EXCEL_COL:
            return "#REF!"
        col = index_to_col(number)
    return col + row


def _translate_ref(match: re.Match[str], row_delta: int, col_delta: int, relative: bool) -> str:
    token = match.group()
    col = match.group("column")
    if col:
        row = match.group("row")
        return _translate_component(col.upper(), row, row_delta, col_delta, relative) or token
    parts = []
    for component in token.upper().split(":"):
        col, row, row_only = REFERENCE_PART_RE.fullmatch(component).groups()
        part = _translate_component(col or "", row or row_only or "", row_delta, col_delta, relative)
        if part is None:
            return token
        parts.append(part)
    return ":".join(parts)


def _formula_text(
    formula: str, row_delta: int = 0, col_delta: int = 0,
    *, relative: bool = False, normalize: bool = True,
) -> str:
    if normalize:
        formula = formula.strip().removeprefix("=").strip()
        if '"' not in formula:
            formula = formula.upper()
            preserve_literals = False
        else:
            preserve_literals = True
    else:
        preserve_literals = False

    def rewrite(match: re.Match[str]) -> str:
        if match.lastgroup == "reference" and (relative or row_delta or col_delta):
            return _translate_ref(match, row_delta, col_delta, relative)
        if normalize and match.lastgroup == "space":
            # A space between operands can be Excel's intersection operator.
            start, end = match.span()
            prev, following = formula[start - 1:start], formula[end:end + 1]
            left_operand = prev and (prev.isalnum() or prev in "_])#")
            right_operand = following and (following.isalnum() or following in "_$'[")
            if following == "(" and prev in "])":
                right_operand = True
            return " " if left_operand and right_operand else ""
        return match.group()

    if not preserve_literals:
        return FORMULA_PART_RE.sub(rewrite, formula)

    chunks = []
    end = 0
    for match in FORMULA_PART_RE.finditer(formula):
        chunks.append(formula[end:match.start()].upper())
        token = rewrite(match)
        chunks.append(token if match.lastgroup == "literal" else token.upper())
        end = match.end()
    chunks.append(formula[end:].upper())
    return "".join(chunks)


def _normalize_formula(formula: str) -> str:
    return _formula_text(formula)


def _canonicalize_formula_for_row(formula: str, row_num: int) -> str:
    """Convert relative row references to offsets for shift-invariant row matching."""
    return _formula_text(formula, -row_num, relative=True)


def _format_formula(formula: str) -> str:
    if not formula:
        return ""
    f = formula.strip()
    return f if f.startswith("=") else f"={f}"


def _numbers_equal(a: str, b: str, tolerance: float) -> bool:
    if a == b:
        return True
    try:
        fa = float(a)
        fb = float(b)
    except ValueError:
        return False
    if math.isnan(fa) and math.isnan(fb):
        return True
    return math.isclose(fa, fb, rel_tol=tolerance, abs_tol=tolerance)


def _xml_root(zf: zipfile.ZipFile, part: str, tag: str, data: bytes | None = None) -> ET.Element:
    try:
        root = ET.fromstring(zf.read(part) if data is None else data)
    except KeyError:
        raise WorkbookError(f"missing XML part: {part}") from None
    except ET.ParseError as exc:
        raise WorkbookError(f"invalid XML in {part}: {exc}") from exc
    if root.tag != tag:
        raise WorkbookError(f"unexpected XML root in {part}: {root.tag}")
    return root


def load_workbook_meta(
    zf: zipfile.ZipFile,
    strings_cache: dict[bytes, list[str]] | None = None,
) -> tuple[list[str], set[int], list[tuple[str, str, str]], bool]:
    """Load sharedStrings, date style indices, and ordered (sheet_name, zip_path) pairs."""
    names = set(zf.namelist())
    workbook_part = "xl/workbook.xml"
    rels_part = "xl/_rels/workbook.xml.rels"
    wb_root = _xml_root(zf, workbook_part, f"{{{NS_MAIN}}}workbook")
    rel_root = _xml_root(zf, rels_part, f"{{{NS_PKG_REL}}}Relationships")
    props = wb_root.find(f"{{{NS_MAIN}}}workbookPr")
    date1904 = props is not None and props.get("date1904") in ("1", "true")

    rel_map = {}
    rel_ids = set()
    optional_parts = {"sharedStrings": "xl/sharedStrings.xml", "styles": "xl/styles.xml"}
    for rel in rel_root.findall(TAG_REL):
        rel_id, target = rel.get("Id"), rel.get("Target")
        if not rel_id or rel_id in rel_ids:
            raise WorkbookError(f"missing or duplicate relationship ID in {rels_part}: {rel_id!r}")
        rel_ids.add(rel_id)
        if not target or rel.get("TargetMode") == "External":
            continue
        kind = rel.get("Type", "").rsplit("/", 1)[-1]
        target = unquote(target)
        if target.startswith("/"):
            target = posixpath.normpath(target.lstrip("/"))
        else:
            target = posixpath.normpath(posixpath.join("xl", target))
        rel_map[rel_id] = kind, target
        if kind in optional_parts:
            if target not in names:
                raise WorkbookError(f"missing XML part: {target}")
            optional_parts[kind] = target

    # 1. Shared Strings Table
    sst: list[str] = []
    strings_part = optional_parts["sharedStrings"]
    if strings_part in names:
        strings_data = zf.read(strings_part)
        if strings_cache is not None and strings_data in strings_cache:
            sst = strings_cache[strings_data]
        else:
            root = _xml_root(zf, strings_part, f"{{{NS_MAIN}}}sst", strings_data)
            for si in root.findall(TAG_SI):
                t_elem = si.find(TAG_T)
                if t_elem is not None:
                    sst.append(t_elem.text or "")
                else:
                    parts = []
                    for r_elem in si.findall(TAG_R):
                        rt = r_elem.find(TAG_T)
                        if rt is not None and rt.text:
                            parts.append(rt.text)
                    sst.append("".join(parts))
            if strings_cache is not None:
                strings_cache[strings_data] = sst

    # 2. Styles (date format style indices)
    date_style_indices: set[int] = set()
    styles_part = optional_parts["styles"]
    if styles_part in names:
        root = _xml_root(zf, styles_part, f"{{{NS_MAIN}}}styleSheet")
        date_fmts = BUILTIN_DATE_FMT_IDS.copy()
        num_fmts = root.find(TAG_NUMFMTS)
        if num_fmts is not None:
            for nf in num_fmts.findall(TAG_NUMFMT):
                fmt_id = int(nf.attrib.get("numFmtId", "-1"))
                fmt_code = nf.attrib.get("formatCode", "")
                if _is_calendar_format(fmt_code):
                    date_fmts.add(fmt_id)
        cell_xfs = root.find(TAG_CELLXFS)
        if cell_xfs is not None:
            for idx, xf in enumerate(cell_xfs.findall(TAG_XF)):
                fmt_id = int(xf.attrib.get("numFmtId", "0"))
                if fmt_id in date_fmts:
                    date_style_indices.add(idx)

    # 3. Workbook sheets & relationship target resolution
    sheets: list[tuple[str, str, str]] = []
    sheet_list = wb_root.find(f"{{{NS_MAIN}}}sheets")
    if sheet_list is None or not sheet_list.findall(TAG_SHEET):
        raise WorkbookError(f"no sheet declarations in {workbook_part}")
    seen = set()
    for sheet in sheet_list.findall(TAG_SHEET):
        sname, rel_id = sheet.get("name"), sheet.get(ATTR_R_ID)
        if not sname or sname.upper() in seen:
            raise WorkbookError(f"missing or duplicate sheet name in {workbook_part}: {sname}")
        seen.add(sname.upper())
        if rel_id not in rel_map:
            raise WorkbookError(f"missing sheet relationship {rel_id!r} in {rels_part}")
        kind, target = rel_map[rel_id]
        if target not in names:
            raise WorkbookError(f"missing XML part: {target}")
        if kind not in ("worksheet", "chartsheet", "dialogsheet"):
            raise WorkbookError(f"unsupported sheet relationship for {sname!r}: {kind}")
        sheets.append((sname, target, kind))

    return sst, date_style_indices, sheets, date1904


_COL_CACHE: dict[str, int] = {}
_DIGITS = "0123456789"


TAG_SHEET_DATA = f"{{{NS_MAIN}}}sheetData"


def _sheet_data(zf: zipfile.ZipFile, path: str, data: bytes, kind: str) -> ET.Element:
    root = _xml_root(zf, path, f"{{{NS_MAIN}}}{kind}", data)
    if kind != "worksheet":
        return ET.Element(TAG_SHEET_DATA)
    sheet_data = root.find(TAG_SHEET_DATA)
    if sheet_data is None:
        raise WorkbookError(f"missing sheetData in {path}")
    return sheet_data


def _validate_identical_sheet(path: str, data: bytes, kind: str, has_strings: bool) -> None:
    """Check required XML without allocating a tree for unchanged data."""
    parser = expat.ParserCreate(namespace_separator=" ")
    depth = 0
    seen_data = False

    def start(name: str, attrs: dict[str, str]) -> None:
        nonlocal depth, seen_data
        if depth == 0 and name != f"{NS_MAIN} {kind}":
            raise WorkbookError(f"unexpected XML root in {path}: {name}")
        if kind != "worksheet" or (depth == 1 and name == f"{NS_MAIN} sheetData"):
            seen_data = True
            if has_strings or kind != "worksheet":
                parser.StartElementHandler = parser.EndElementHandler = None
        if not has_strings and name == f"{NS_MAIN} c" and attrs.get("t") == "s":
            raise WorkbookError(f"missing shared strings for referenced cell in {path}: {attrs.get('r')}")
        depth += 1

    def end(_name: str) -> None:
        nonlocal depth
        depth -= 1

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    try:
        parser.Parse(data, True)
    except expat.ExpatError as exc:
        raise WorkbookError(f"invalid XML in {path}: {exc}") from exc
    finally:
        parser.StartElementHandler = parser.EndElementHandler = None
    if not seen_data:
        raise WorkbookError(f"missing sheetData in {path}")


def extract_sheet_rows(
    sheet_data: ET.Element,
    sheet_path: str,
    sst: list[str],
    date_style_indices: set[int],
    date1904: bool,
    reuse: dict[int, ParsedRow] | None = None,
) -> list[ParsedRow]:
    """Read typed cells and expand shared formulas."""
    rows: list[ParsedRow] = []
    shared_formulas: dict[int, tuple[int, int, str]] = {}
    pending: list[tuple[int, int, int, dict[int, Cell]]] = []
    last_row = 0
    for row_elem in sheet_data.iter(TAG_ROW):
        r_attr = row_elem.get("r")
        row_num = int(r_attr) if r_attr else last_row + 1
        if not last_row < row_num <= MAX_EXCEL_ROW:
            raise WorkbookError(f"invalid row order or index in {sheet_path}: {row_num}")
        last_row = row_num
        if reuse and row_num in reuse:
            rows.append(reuse[row_num])
            continue
        cells: dict[int, Cell] = {}
        fallback_col = 1
        for c_elem in row_elem:
            if c_elem.tag != TAG_C:
                continue
            attrib = c_elem.attrib
            ref = attrib.get("r")
            if ref:
                col_str = ref.rstrip(_DIGITS)
                col_idx = _COL_CACHE.get(col_str)
                if col_idx is None:
                    col_idx = col_to_index(col_str)
                    _COL_CACHE[col_str] = col_idx
            else:
                col_idx = fallback_col
            fallback_col = col_idx + 1

            c_type = attrib.get("t", "")
            formula = ""
            shared_index = None
            f_elem = c_elem.find(TAG_F)
            if f_elem is not None:
                f_text = (f_elem.text or "").strip()
                f_type = f_elem.get("t")
                if f_type == "shared":
                    shared_index = f_elem.get("si")
                    if shared_index is None or not shared_index.isascii() or not shared_index.isdecimal():
                        raise WorkbookError(f"invalid shared formula index in {sheet_path}: {ref}")
                    shared_index = int(shared_index)
                    if f_text:
                        if shared_index in shared_formulas:
                            raise WorkbookError(f"duplicate shared formula master {shared_index} in {sheet_path}")
                        shared_formulas[shared_index] = row_num, col_idx, f_text
                        formula = f_text
                    else:
                        pending.append((shared_index, row_num, col_idx, cells))
                elif f_text:
                    formula = f_text
                elif f_type == "dataTable":
                    # Data table formulas store their inputs in attributes instead of text.
                    attrs = " ".join(f"{k}={v}" for k, v in sorted(f_elem.attrib.items()))
                    formula = f"[DATA TABLE {attrs}]"
                else:
                    raise WorkbookError(f"missing formula text in {sheet_path}: {ref}")

            if c_type == "inlineStr":
                inline = c_elem.find(TAG_IS)
                raw_v = "".join(t.text or "" for t in inline.iter(TAG_T)) if inline is not None else ""
            else:
                raw_v = c_elem.findtext(TAG_V, "")

            if c_type == "s":
                try:
                    index = int(raw_v)
                    if index < 0:
                        raise IndexError
                    val, resolved_type = sst[index], "s"
                except (ValueError, IndexError):
                    raise WorkbookError(f"invalid shared string index in {sheet_path}: {ref}") from None
            elif c_type in ("inlineStr", "str"):
                val, resolved_type = raw_v, "s"
            elif c_type == "b":
                val, resolved_type = ("TRUE" if raw_v in ("1", "true") else "FALSE"), "b"
            elif c_type == "e":
                val, resolved_type = raw_v, "e"
            elif c_type == "d" and raw_v:
                val, resolved_type = _date_text(datetime.datetime.fromisoformat(raw_v)), "d"
            elif raw_v:
                is_date = date_style_indices and int(attrib.get("s", "0")) in date_style_indices
                val = _format_excel_date(raw_v, date1904) if is_date else raw_v
                resolved_type = "d" if is_date else "n"
            else:
                val, resolved_type = "", ""

            if val or formula or shared_index is not None or resolved_type == "s":
                cells[col_idx] = (val, formula, resolved_type)
        if cells:
            rows.append((row_num, cells))

    for si, row_num, col_idx, cells in pending:
        if si not in shared_formulas:
            raise WorkbookError(f"missing shared formula master {si} in {sheet_path}")
        base_row, base_col, formula = shared_formulas[si]
        val, _, kind = cells[col_idx]
        cells[col_idx] = (val, _formula_text(
            formula, row_num - base_row, col_idx - base_col, normalize=False,
        ), kind)

    return rows


def _shared_formula_present(data: ET.Element) -> bool:
    return any(f.get("t") == "shared" for f in data.iter(TAG_F))


def _unchanged_rows(data_a: ET.Element, data_b: ET.Element, rows: list[ParsedRow]) -> dict[int, ParsedRow]:
    # An identical follower can change when its shared formula master changes.
    if _shared_formula_present(data_a) or _shared_formula_present(data_b):
        return {}
    old_rows = {row[0]: row for row in rows}
    reuse: dict[int, ParsedRow] = {}
    for a, b in zip(data_a.iter(TAG_ROW), data_b.iter(TAG_ROW)):
        r = a.get("r")
        if not r or r != b.get("r"):
            continue
        key = int(r)
        if key in old_rows and all(
            x.tag == y.tag and x.attrib == y.attrib and x.text == y.text and len(x) == len(y)
            for x, y in zip(a.iter(), b.iter())
        ):
            # Equal child counts in preorder imply equal tree shapes.
            reuse[key] = old_rows[key]
    return reuse


def _row_alignment_keys(
    rows_a: list[ParsedRow], rows_b: list[ParsedRow], identical: dict[int, ParsedRow],
) -> tuple[list[Row], list[Row]]:
    anchored = set()
    if identical:
        def first_value(cells: dict[int, Cell]) -> tuple[int, str, str]:
            col = min(cells)
            value, _, kind = cells[col]
            return col, value, kind

        count_a = Counter(first_value(cells) for _, cells in rows_a)
        count_b = Counter(first_value(cells) for _, cells in rows_b)
        for row, cells in identical.values():
            anchor = first_value(cells)
            if count_a[anchor] == count_b[anchor] == 1:
                # No other row can have the same full key if this typed value is unique.
                anchored.add(row)

    canonicalize = lru_cache(maxsize=8192)(_canonicalize_formula_for_row)

    def with_keys(rows: list[ParsedRow]) -> list[Row]:
        return [
            (row, cells, row if row in anchored else tuple(
                (col, (cell[0], canonicalize(cell[1], row), cell[2]) if cell[1] else cell)
                for col, cell in sorted(cells.items())
            ))
            for row, cells in rows
        ]

    return with_keys(rows_a), with_keys(rows_b)


def _values_equal(a: Cell, b: Cell, tolerance: float) -> bool:
    return a[2] == b[2] and (a[0] == b[0] or (
        a[2] == "n" and _numbers_equal(a[0], b[0], tolerance)
    ))


def _row_similarity(cells_a: dict[int, Cell], cells_b: dict[int, Cell], tolerance: float) -> float:
    keys = set(cells_a.keys()) | set(cells_b.keys())
    if not keys:
        return 1.0
    matches = 0
    for k in keys:
        ca = cells_a.get(k, EMPTY_CELL)
        cb = cells_b.get(k, EMPTY_CELL)
        if _values_equal(ca, cb, tolerance):
            matches += 1
    return matches / len(keys)


def _pair_replace_block(
    old_slice: list[Row],
    new_slice: list[Row],
    tolerance: float,
) -> list[tuple[str, Row | None, Row | None]]:
    """Pair modified rows inside a replace opcode using column-value similarity."""
    if len(old_slice) == len(new_slice):
        return [("modified", o, n) for o, n in zip(old_slice, new_slice)]

    # Greedy similarity matching for asymmetric replace blocks (e.g. modify + insert)
    ops: list[tuple[str, Row | None, Row | None]] = []
    used_new: set[int] = set()
    used_old: set[int] = set()

    # Cap exhaustive pairing for very large replace blocks to keep O(N) speed
    if len(old_slice) * len(new_slice) <= 4000:
        scored: list[tuple[float, int, int]] = []
        for oi, o_row in enumerate(old_slice):
            for ni, n_row in enumerate(new_slice):
                sim = _row_similarity(o_row[1], n_row[1], tolerance)
                if sim >= 0.4:
                    scored.append((sim, oi, ni))
        scored.sort(key=lambda x: (-x[0], abs(x[1] - x[2])))
        pairs: list[tuple[int, int]] = []
        for _, oi, ni in scored:
            if oi not in used_old and ni not in used_new:
                used_old.add(oi)
                used_new.add(ni)
                pairs.append((oi, ni))
        pairs.sort()
        for oi, ni in pairs:
            ops.append(("modified", old_slice[oi], new_slice[ni]))

    for oi, o_row in enumerate(old_slice):
        if oi not in used_old:
            ops.append(("removed", o_row, None))
    for ni, n_row in enumerate(new_slice):
        if ni not in used_new:
            ops.append(("added", None, n_row))
    return ops


def diff_cell(
    sheet: str,
    old_row_num: int,
    new_row_num: int,
    col_idx: int,
    old_c: Cell,
    new_c: Cell,
    tolerance: float,
    aligned_rows: dict[int, int | None],
) -> dict[str, Any] | None:
    """Compare two aligned cells and classify semantic diff severity."""
    ov, of, ot = old_c
    nv, nf, nt = new_c

    col_letter = index_to_col(col_idx)
    coord = f"{col_letter}{new_row_num}"
    old_coord = f"{col_letter}{old_row_num}"

    val_same = _values_equal(old_c, new_c, tolerance)

    if of and new_c == EMPTY_CELL:
        return {
            "sheet": sheet, "coord": coord, "old_coord": old_coord,
            "kind": "FORMULA_CHANGED", "severity": "HIGH",
            "old_formula": _format_formula(of), "new_formula": "",
            "old_value": ov, "new_value": "", "value_unchanged": False,
            "formulas_removed": 1, "message": f"Formula removed: {_format_formula(of)}",
        }

    # Case 1: Formula overwritten with hardcoded constant (CRITICAL)
    if of and not nf:
        return {
            "sheet": sheet,
            "coord": coord,
            "old_coord": old_coord,
            "kind": "FORMULA_HARDCODED",
            "severity": "CRITICAL",
            "old_formula": _format_formula(of),
            "new_formula": "",
            "old_value": ov,
            "new_value": nv,
            "value_unchanged": val_same,
            "message": (
                f"Formula overwritten with hardcoded constant (value unchanged: {nv})"
                if val_same
                else f"Formula overwritten with hardcoded constant ({ov} -> {nv})"
            ),
        }

    # Case 2: Constant replaced with formula
    if not of and nf:
        return {
            "sheet": sheet,
            "coord": coord,
            "old_coord": old_coord,
            "kind": "FORMULA_ADDED",
            "severity": "INFO",
            "old_formula": "",
            "new_formula": _format_formula(nf),
            "old_value": ov,
            "new_value": nv,
            "value_unchanged": val_same,
            "message": f"Constant replaced with formula {_format_formula(nf)}",
        }

    # Case 3: Both have formulas
    if of and nf:
        norm_of = _normalize_formula(of)
        norm_nf = _normalize_formula(nf)
        if norm_of != norm_nf:
            # Ignore pure row-offset shift when rows were inserted/deleted above
            if old_row_num != new_row_num and _is_pure_row_shift(
                of, norm_nf, new_row_num - old_row_num, sheet, aligned_rows,
            ):
                if val_same:
                    return None
            else:
                return {
                    "sheet": sheet,
                    "coord": coord,
                    "old_coord": old_coord,
                    "kind": "FORMULA_CHANGED",
                    "severity": "HIGH",
                    "old_formula": _format_formula(of),
                    "new_formula": _format_formula(nf),
                    "old_value": ov,
                    "new_value": nv,
                    "value_unchanged": val_same,
                    "message": f"Formula changed: {_format_formula(of)} -> {_format_formula(nf)}",
                }
        if not val_same:
            return {
                "sheet": sheet,
                "coord": coord,
                "old_coord": old_coord,
                "kind": "VALUE_CHANGED",
                "severity": "MEDIUM",
                "old_formula": _format_formula(of),
                "new_formula": _format_formula(nf),
                "old_value": ov,
                "new_value": nv,
                "value_unchanged": False,
                "message": f"Evaluated value changed: {ov} -> {nv}",
            }
        return None

    # Case 4: Both are constants
    if not val_same:
        return {
            "sheet": sheet,
            "coord": coord,
            "old_coord": old_coord,
            "kind": "VALUE_CHANGED",
            "severity": "MEDIUM",
            "old_formula": "",
            "new_formula": "",
            "old_value": ov,
            "new_value": nv,
            "value_unchanged": False,
            **({"old_type": ot, "new_type": nt} if ot != nt else {}),
            "message": (
                f"Value type changed: {ot or 'empty'} -> {nt or 'empty'} ({ov!r} -> {nv!r})"
                if ot != nt else f"Value changed: {ov!r} -> {nv!r}"
            ),
        }
    return None



def _is_pure_row_shift(
    old_f: str, new_normalized: str, delta: int, sheet: str,
    aligned_rows: dict[int, int | None],
) -> bool:
    """Verify that a relative shift agrees with the rows known to have moved."""
    if _formula_text(old_f, delta) != new_normalized:
        return False
    previous = None
    for match in FORMULA_PART_RE.finditer(old_f):
        if match.lastgroup == "qualifier":
            qualifier = match.group()[:-1]
            if not qualifier and previous is not None and not old_f[previous.end():match.start()].strip():
                token = previous.group()
                if token.startswith("'"):
                    qualifier = token[1:-1].replace("''", "'")
            external = old_f[:match.start()].rstrip().endswith("]")
            # Infer shifts only from references to the sheet being aligned.
            if external or qualifier.upper() != sheet.upper():
                return False
        if match.lastgroup != "space":
            previous = match
        if match.lastgroup != "reference":
            continue
        for component in match.group().upper().split(":"):
            _, row, row_only = REFERENCE_PART_RE.fullmatch(component).groups()
            row = row or row_only
            if row and not row.startswith("$"):
                previous = int(row)
                shifted = previous + delta
                if not 1 <= shifted <= MAX_EXCEL_ROW or aligned_rows.get(previous, shifted) != shifted:
                    return False
    return True



def _format_row_preview(cells: dict[int, Cell], max_cols: int = 6) -> str:
    items = []
    for col_idx in sorted(cells.keys())[:max_cols]:
        val, formula, _ = cells[col_idx]
        col = index_to_col(col_idx)
        text = f"{_format_formula(formula)} ({val})" if formula else val
        items.append(f"{col}:{text}")
    suffix = " ..." if len(cells) > max_cols else ""
    return " | ".join(items) + suffix


def _row_removed(sheet: str, row: Row) -> dict[str, Any]:
    row_num, cells, _ = row
    preview = _format_row_preview(cells)
    count = sum(bool(formula) for _, formula, _ in cells.values())
    return {
        "sheet": sheet, "coord": f"Row {row_num}", "old_coord": f"Row {row_num}",
        "kind": "ROW_REMOVED", "severity": "HIGH" if count else "INFO",
        "old_formula": "", "new_formula": "", "old_value": preview, "new_value": "",
        "value_unchanged": False, "formulas_removed": count,
        "message": f"Row {row_num} removed: {preview}",
    }


def diff_workbooks(path_a: Path, path_b: Path, tolerance: float = 1e-9) -> dict[str, Any]:
    """Compare two .xlsx/.xlsm workbooks and return a structured diff report."""
    if not math.isfinite(tolerance) or tolerance < 0:
        raise WorkbookError("tolerance must be finite and nonnegative")
    with zipfile.ZipFile(path_a, "r") as zfa, zipfile.ZipFile(path_b, "r") as zfb:
        strings_cache: dict[bytes, list[str]] = {}
        sst_a, date_a, sheets_a, epoch_a = load_workbook_meta(zfa, strings_cache)
        sst_b, date_b, sheets_b, epoch_b = load_workbook_meta(zfb, strings_cache)
        same_context = sst_a == sst_b and date_a == date_b and epoch_a == epoch_b

        map_a = {name: (path, kind) for name, path, kind in sheets_a}
        map_b = {name: (path, kind) for name, path, kind in sheets_b}
        order_sheets = dict.fromkeys((*map_a, *map_b))

        events: list[dict[str, Any]] = []
        sheet_summaries: list[dict[str, Any]] = []

        for sname in order_sheets:
            in_a = sname in map_a
            in_b = sname in map_b
            if in_a and not in_b:
                path, kind = map_a[sname]
                data = _sheet_data(zfa, path, zfa.read(path), kind)
                # Count formula cells even when alignment has no corresponding row.
                removed = sum(1 for _ in data.iter(TAG_F))
                ev = {
                    "sheet": sname,
                    "coord": "-",
                    "old_coord": "-",
                    "kind": "SHEET_REMOVED",
                    "severity": "HIGH",
                    "old_formula": "",
                    "new_formula": "",
                    "old_value": sname,
                    "new_value": "",
                    "value_unchanged": False,
                    "formulas_removed": removed,
                    "message": f"Worksheet '{sname}' was removed",
                }
                events.append(ev)
                sheet_summaries.append({"sheet": sname, "status": "removed", "diff_count": 1})
                continue

            if in_b and not in_a:
                path, kind = map_b[sname]
                _sheet_data(zfb, path, zfb.read(path), kind)
                ev = {
                    "sheet": sname,
                    "coord": "-",
                    "old_coord": "-",
                    "kind": "SHEET_ADDED",
                    "severity": "INFO",
                    "old_formula": "",
                    "new_formula": "",
                    "old_value": "",
                    "new_value": sname,
                    "value_unchanged": False,
                    "message": f"Worksheet '{sname}' was added",
                }
                events.append(ev)
                sheet_summaries.append({"sheet": sname, "status": "added", "diff_count": 1})
                continue

            part_a, kind_a = map_a[sname]
            part_b, kind_b = map_b[sname]
            raw_a, raw_b = zfa.read(part_a), zfb.read(part_b)
            if same_context and kind_a == kind_b and raw_a == raw_b:
                _validate_identical_sheet(part_a, raw_a, kind_a, bool(sst_a))
                sheet_summaries.append({"sheet": sname, "status": "unchanged", "diff_count": 0})
                continue

            data_a = _sheet_data(zfa, part_a, raw_a, kind_a)
            data_b = _sheet_data(zfb, part_b, raw_b, kind_b) if raw_a != raw_b or kind_a != kind_b else data_a
            cells_a = extract_sheet_rows(data_a, part_a, sst_a, date_a, epoch_a)
            reuse = _unchanged_rows(data_a, data_b, cells_a) if same_context else {}
            cells_b = extract_sheet_rows(data_b, part_b, sst_b, date_b, epoch_b, reuse)
            rows_a, rows_b = _row_alignment_keys(cells_a, cells_b, reuse)

            fp_a = [r[2] for r in rows_a]
            fp_b = [r[2] for r in rows_b]

            if fp_a == fp_b and all(a[0] == b[0] for a, b in zip(rows_a, rows_b)):
                sheet_summaries.append({"sheet": sname, "status": "unchanged", "diff_count": 0})
                continue

            matcher = difflib.SequenceMatcher(None, fp_a, fp_b, autojunk=False)
            operations: list[tuple[str, Row | None, Row | None]] = []
            for tag, i1, i2, j1, j2 in matcher.get_opcodes():
                old, new = rows_a[i1:i2], rows_b[j1:j2]
                if tag == "equal":
                    operations.extend(("equal", a, b) for a, b in zip(old, new))
                elif tag == "delete":
                    operations.extend(("removed", row, None) for row in old)
                elif tag == "insert":
                    operations.extend(("added", None, row) for row in new)
                else:
                    operations.extend(_pair_replace_block(old, new, tolerance))

            aligned_rows = {a[0]: b[0] if b else None for _, a, b in operations if a}
            sheet_events: list[dict[str, Any]] = []
            for op, old_row, new_row in operations:
                if old_row is None:
                    row_num, cells, _ = new_row
                    preview = _format_row_preview(cells)
                    sheet_events.append({
                        "sheet": sname, "coord": f"Row {row_num}", "old_coord": "-",
                        "kind": "ROW_ADDED", "severity": "INFO", "old_formula": "",
                        "new_formula": "", "old_value": "", "new_value": preview,
                        "value_unchanged": False, "message": f"Row {row_num} added: {preview}",
                    })
                elif new_row is None:
                    sheet_events.append(_row_removed(sname, old_row))
                else:
                    old_num, old_cells, _ = old_row
                    new_num, new_cells, _ = new_row
                    if op == "equal":
                        if old_num == new_num:
                            continue
                        # Relative row keys can align a moved formula with a changed target.
                        columns = sorted(col for col, cell in old_cells.items() if cell[1])
                    else:
                        columns = sorted(old_cells.keys() | new_cells.keys())
                    for col in columns:
                        event = diff_cell(
                            sname, old_num, new_num, col,
                            old_cells.get(col, EMPTY_CELL), new_cells.get(col, EMPTY_CELL),
                            tolerance, aligned_rows,
                        )
                        if event is not None:
                            sheet_events.append(event)

            events.extend(sheet_events)
            sheet_summaries.append({
                "sheet": sname,
                "status": "modified" if sheet_events else "unchanged",
                "diff_count": len(sheet_events),
            })

    # Sort events so CRITICAL formula hardcoding always appears first
    sev_order = {"CRITICAL": 0, "HIGH": 1, "MEDIUM": 2, "INFO": 3}
    events.sort(key=lambda e: (sev_order.get(e["severity"], 9), e["sheet"]))

    counts = {
        "total": len(events),
        "formula_hardcoded": sum(1 for e in events if e["kind"] == "FORMULA_HARDCODED"),
        "formula_changed": sum(1 for e in events if e["kind"] == "FORMULA_CHANGED"),
        "formula_added": sum(1 for e in events if e["kind"] == "FORMULA_ADDED"),
        "formula_removed": sum(e.get("formulas_removed", 0) for e in events),
        "value_changed": sum(1 for e in events if e["kind"] == "VALUE_CHANGED"),
        "rows_changed": sum(1 for e in events if e["kind"] in ("ROW_ADDED", "ROW_REMOVED")),
        "sheets_changed": sum(1 for e in events if e["kind"] in ("SHEET_ADDED", "SHEET_REMOVED")),
    }

    return {
        "version": __version__,
        "file_a": str(path_a),
        "file_b": str(path_b),
        "tolerance": tolerance,
        "summary": counts,
        "sheets": sheet_summaries,
        "events": events,
    }


def render_cli(report: dict[str, Any], use_color: bool = True) -> str:
    """Format diff report for readable terminal output."""
    def c(code: str, text: str) -> str:
        return f"\033[{code}m{text}\033[0m" if use_color else text

    s = report["summary"]
    lines = [
        c("1", f"xdiff v{report['version']}  |  {Path(report['file_a']).name}  ->  {Path(report['file_b']).name}"),
        f"Total diffs: {s['total']}  "
        f"(Critical Formula Hardcoded: {c('1;31', str(s['formula_hardcoded']))}, "
        f"Formula Changed: {c('1;33', str(s['formula_changed']))}, "
        f"Value Changed: {s['value_changed']}, "
        f"Rows +/-: {s['rows_changed']})",
        "",
    ]

    if s["total"] == 0:
        lines.append(c("32", "No semantic differences detected (style/formatting/resave noise ignored)."))
        return "\n".join(lines)

    kind_color = {
        "FORMULA_HARDCODED": "1;31",
        "FORMULA_CHANGED": "1;33",
        "SHEET_REMOVED": "1;31",
        "VALUE_CHANGED": "36",
        "FORMULA_ADDED": "34",
        "ROW_ADDED": "32",
        "ROW_REMOVED": "35",
        "SHEET_ADDED": "32",
    }

    for ev in report["events"]:
        badge = c(kind_color.get(ev["kind"], "0"), f"[{ev['kind']}]")
        coord_str = f"{ev['sheet']}!{ev['coord']}"
        if ev["old_coord"] != ev["coord"] and ev["old_coord"] != "-":
            coord_str += f" (was {ev['old_coord']})"
        lines.append(f"{badge} {c('1', coord_str)}")
        if ev["kind"] == "FORMULA_HARDCODED":
            lines.append(f"    Old: {ev['old_formula']}  (value={ev['old_value']})")
            lines.append(f"    New: {ev['new_value']}  [HARDCODED CONSTANT]")
        elif ev["kind"] == "FORMULA_CHANGED":
            lines.append(f"    Old: {ev['old_formula']}  (value={ev['old_value']})")
            lines.append(f"    New: {ev['new_formula']}  (value={ev['new_value']})" if ev["new_formula"] else "    Formula removed")
        elif ev["kind"] == "VALUE_CHANGED":
            lines.append(f"    Old: {ev['old_value']}")
            lines.append(f"    New: {ev['new_value']}")
            if "old_type" in ev:
                lines.append(f"    {ev['message']}")
        else:
            lines.append(f"    {ev['message']}")
            if ev.get("formulas_removed"):
                lines.append(f"    Formulas removed: {ev['formulas_removed']}")
    return "\n".join(lines)


def render_html(report: dict[str, Any]) -> str:
    """Generate a self-contained, offline interactive HTML audit report."""
    esc = html_lib.escape
    s = report["summary"]
    file_a = esc(Path(report["file_a"]).name)
    file_b = esc(Path(report["file_b"]).name)
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    rows_html = []
    for ev in report["events"]:
        kind = ev["kind"]
        sev = ev["severity"].lower()
        coord = esc(ev["coord"])
        if ev["old_coord"] != ev["coord"] and ev["old_coord"] != "-":
            coord += f' <span class="muted">(was {esc(ev["old_coord"])})</span>'

        if kind == "FORMULA_HARDCODED":
            old_col = f'<code>{esc(ev["old_formula"])}</code><div class="subval">Value: {esc(ev["old_value"])}</div>'
            note = '<span class="tag-warn">Value unchanged!</span>' if ev["value_unchanged"] else ""
            new_col = f'<strong>{esc(ev["new_value"])}</strong> {note}<div class="subval">Hardcoded constant</div>'
        elif kind == "FORMULA_CHANGED":
            old_col = f'<code>{esc(ev["old_formula"])}</code><div class="subval">Value: {esc(ev["old_value"])}</div>'
            new_col = (
                f'<code>{esc(ev["new_formula"])}</code><div class="subval">Value: {esc(ev["new_value"])}</div>'
                if ev["new_formula"] else '<div class="subval">Formula removed</div>'
            )
        elif kind == "FORMULA_ADDED":
            old_col = f'{esc(ev["old_value"])}'
            new_col = f'<code>{esc(ev["new_formula"])}</code><div class="subval">Value: {esc(ev["new_value"])}</div>'
        else:
            old_col = esc(ev["old_value"]) if ev["old_value"] else '<span class="muted">—</span>'
            new_col = esc(ev["new_value"]) if ev["new_value"] else '<span class="muted">—</span>'
            if ev.get("formulas_removed"):
                old_col += f'<div class="subval">Formulas removed: {ev["formulas_removed"]}</div>'
            if "old_type" in ev:
                labels = {"n": "Number", "s": "Text", "b": "Boolean", "d": "Date", "e": "Error", "": "Empty"}
                old_col += f'<div class="subval">{labels[ev["old_type"]]}</div>'
                new_col += f'<div class="subval">{labels[ev["new_type"]]}</div>'

        rows_html.append(
            f'<tr class="diff-row sev-{sev}" data-kind="{esc(kind)}" data-sheet="{esc(ev["sheet"])}">'
            f'<td><span class="badge badge-{esc(kind)}">{esc(kind.replace("_", " "))}</span></td>'
            f'<td class="mono">{esc(ev["sheet"])}</td>'
            f'<td class="mono">{coord}</td>'
            f'<td class="old-cell">{old_col}</td>'
            f'<td class="new-cell">{new_col}</td>'
            f"</tr>"
        )

    sheet_options = "".join(
        f'<option value="{esc(sh["sheet"])}">{esc(sh["sheet"])} ({sh["diff_count"]})</option>'
        for sh in report["sheets"]
    )

    table_body = "\n".join(rows_html) if rows_html else (
        '<tr><td colspan="5" class="empty-state">'
        "No semantic differences found. Formatting, styles, and resave noise were ignored."
        "</td></tr>"
    )

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>xdiff Audit Report — {file_a} vs {file_b}</title>
<style>
  :root {{
    --bg: #f8fafc; --surface: #ffffff; --ink: #0f172a; --muted: #64748b;
    --border: #e2e8f0; --crit: #b91c1c; --crit-bg: #fef2f2;
    --high: #b45309; --high-bg: #fffbeb; --med: #0369a1; --med-bg: #f0f9ff;
    --info: #475569; --info-bg: #f1f5f9; --add: #15803d; --add-bg: #f0fdf4;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg); color: var(--ink); line-height: 1.5; padding: 32px 24px;
  }}
  .wrap {{ max-width: 1120px; margin: 0 auto; }}
  header {{ display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 16px; margin-bottom: 24px; }}
  h1 {{ margin: 0; font-size: 24px; letter-spacing: -0.02em; }}
  .subtitle {{ color: var(--muted); font-size: 14px; margin-top: 4px; }}
  .file-pill {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; background: var(--surface); border: 1px solid var(--border); padding: 3px 8px; border-radius: 6px; font-size: 13px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin-bottom: 20px; }}
  .kpi {{ background: var(--surface); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; }}
  .kpi.crit {{ border-color: #fecaca; background: var(--crit-bg); }}
  .kpi-label {{ font-size: 12px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); font-weight: 600; }}
  .kpi.crit .kpi-label {{ color: var(--crit); }}
  .kpi-val {{ font-size: 28px; font-weight: 700; margin-top: 4px; }}
  .kpi.crit .kpi-val {{ color: var(--crit); }}
  .controls {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 16px; }}
  .filter-btn {{
    border: 1px solid var(--border); background: var(--surface); color: var(--ink);
    padding: 6px 12px; border-radius: 999px; font-size: 13px; font-weight: 500; cursor: pointer;
  }}
  .filter-btn.active {{ background: var(--ink); color: #fff; border-color: var(--ink); }}
  select {{
    margin-left: auto; border: 1px solid var(--border); background: var(--surface);
    padding: 6px 10px; border-radius: 8px; font-size: 13px; color: var(--ink);
  }}
  .card {{ background: var(--surface); border: 1px solid var(--border); border-radius: 12px; overflow: hidden; box-shadow: 0 1px 2px rgba(15,23,42,0.04); }}
  table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
  th {{ text-align: left; background: #f8fafc; border-bottom: 1px solid var(--border); padding: 11px 14px; font-size: 12px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }}
  td {{ padding: 12px 14px; border-bottom: 1px solid var(--border); vertical-align: top; }}
  tr:last-child td {{ border-bottom: none; }}
  tr.sev-critical {{ background: #fff7f7; }}
  .mono {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 13px; white-space: nowrap; }}
  code {{ font-family: ui-monospace, SFMono-Regular, Menlo, monospace; background: #f1f5f9; padding: 2px 6px; border-radius: 4px; font-size: 13px; }}
  .subval {{ font-size: 12px; color: var(--muted); margin-top: 4px; }}
  .muted {{ color: var(--muted); }}
  .badge {{ display: inline-block; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: 700; letter-spacing: 0.03em; white-space: nowrap; }}
  .badge-FORMULA_HARDCODED {{ background: var(--crit-bg); color: var(--crit); border: 1px solid #fecaca; }}
  .badge-FORMULA_CHANGED {{ background: var(--high-bg); color: var(--high); border: 1px solid #fde68a; }}
  .badge-VALUE_CHANGED {{ background: var(--med-bg); color: var(--med); border: 1px solid #bae6fd; }}
  .badge-FORMULA_ADDED, .badge-ROW_ADDED, .badge-SHEET_ADDED {{ background: var(--add-bg); color: var(--add); border: 1px solid #bbf7d0; }}
  .badge-ROW_REMOVED, .badge-SHEET_REMOVED {{ background: var(--info-bg); color: var(--info); border: 1px solid #cbd5e1; }}
  .tag-warn {{ display: inline-block; background: var(--crit); color: #fff; font-size: 11px; font-weight: 600; padding: 1px 6px; border-radius: 4px; margin-left: 6px; }}
  .empty-state {{ text-align: center; padding: 40px; color: var(--add); font-weight: 600; }}
  footer {{ margin-top: 18px; font-size: 12px; color: var(--muted); text-align: right; }}
  @media print {{
    body {{ background: #fff; padding: 0; }}
    .controls {{ display: none; }}
    .card {{ box-shadow: none; }}
  }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>xdiff Spreadsheet Audit Report</h1>
      <div class="subtitle">
        <span class="file-pill">{file_a}</span> &rarr; <span class="file-pill">{file_b}</span>
      </div>
    </div>
    <div class="subtitle">100% Offline &middot; Generated {esc(now_str)}</div>
  </header>

  <section class="kpis">
    <div class="kpi {'crit' if s['formula_hardcoded'] > 0 else ''}">
      <div class="kpi-label">Formula Hardcoded</div>
      <div class="kpi-val">{s['formula_hardcoded']}</div>
    </div>
    <div class="kpi">
      <div class="kpi-label">Formula Changed</div>
      <div class="kpi-val">{s['formula_changed']}</div>
    </div>
    <div class="kpi">
      <div class="kpi-label">Value Changed</div>
      <div class="kpi-val">{s['value_changed']}</div>
    </div>
    <div class="kpi">
      <div class="kpi-label">Rows Added / Removed</div>
      <div class="kpi-val">{s['rows_changed']}</div>
    </div>
  </section>

  <div class="controls">
    <button class="filter-btn active" data-filter="ALL">All ({s['total']})</button>
    <button class="filter-btn" data-filter="FORMULA_HARDCODED">Formula Hardcoded ({s['formula_hardcoded']})</button>
    <button class="filter-btn" data-filter="FORMULA_CHANGED">Formula Changed ({s['formula_changed']})</button>
    <button class="filter-btn" data-filter="VALUE_CHANGED">Value Changed ({s['value_changed']})</button>
    <button class="filter-btn" data-filter="ROWS">Rows +/- ({s['rows_changed']})</button>
    <select id="sheetFilter" aria-label="Filter by worksheet">
      <option value="ALL">All Worksheets</option>
      {sheet_options}
    </select>
  </div>

  <div class="card">
    <table>
      <thead>
        <tr>
          <th style="width:170px">Type</th>
          <th style="width:140px">Worksheet</th>
          <th style="width:130px">Cell / Row</th>
          <th>Before ({file_a})</th>
          <th>After ({file_b})</th>
        </tr>
      </thead>
      <tbody id="diffBody">
        {table_body}
      </tbody>
    </table>
  </div>

  <footer>xdiff v{esc(report['version'])} &middot; Zero-dependency OOXML semantic diff</footer>
</div>
<script>
  const buttons = document.querySelectorAll('.filter-btn');
  const sheetSelect = document.getElementById('sheetFilter');
  const rows = document.querySelectorAll('.diff-row');
  let activeKind = 'ALL';

  function applyFilters() {{
    const activeSheet = sheetSelect.value;
    rows.forEach(row => {{
      const k = row.dataset.kind;
      const sh = row.dataset.sheet;
      const kindOk = activeKind === 'ALL' || k === activeKind || (activeKind === 'ROWS' && (k === 'ROW_ADDED' || k === 'ROW_REMOVED'));
      const sheetOk = activeSheet === 'ALL' || sh === activeSheet;
      row.style.display = (kindOk && sheetOk) ? '' : 'none';
    }});
  }}

  buttons.forEach(btn => {{
    btn.addEventListener('click', () => {{
      buttons.forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      activeKind = btn.dataset.filter;
      applyFilters();
    }});
  }});
  sheetSelect.addEventListener('change', applyFilters);
</script>
</body>
</html>"""


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="xdiff",
        description="Offline, zero-dependency Excel (.xlsx/.xlsm) formula & value semantic diff.",
    )
    parser.add_argument("file_a", type=Path, help="Original .xlsx/.xlsm workbook")
    parser.add_argument("file_b", type=Path, help="Modified .xlsx/.xlsm workbook")
    parser.add_argument("--html", type=Path, default=None, help="Write self-contained HTML audit report to path")
    parser.add_argument("--open", action="store_true", help="Open generated HTML report in browser")
    parser.add_argument("--json", dest="json_path", type=Path, default=None, help="Write JSON report to path")
    parser.add_argument("--tolerance", type=float, default=1e-9, help="Floating-point equality tolerance (default: 1e-9)")
    parser.add_argument("--fail-on-diff", action="store_true", help="Exit with code 1 if any semantic diff is found")
    parser.add_argument("--fail-on-formula-change", action="store_true", help="Exit with code 1 if any existing formula was hardcoded, changed or removed")
    parser.add_argument("--no-color", action="store_true", help="Disable ANSI colors in CLI output")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")

    args = parser.parse_args(argv)

    for p in (args.file_a, args.file_b):
        if not p.exists():
            print(f"Error: file not found: {p}", file=sys.stderr)
            return 2

    try:
        report = diff_workbooks(args.file_a, args.file_b, tolerance=args.tolerance)
    except zipfile.BadZipFile as exc:
        print(f"Error: invalid or encrypted .xlsx file ({exc})", file=sys.stderr)
        return 2
    except (ValueError, OSError, RuntimeError) as exc:
        print(f"Error: unable to read workbook ({exc})", file=sys.stderr)
        return 2

    if args.json_path:
        args.json_path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")

    html_out = args.html
    if args.open and html_out is None:
        fd, tmp_name = tempfile.mkstemp(prefix="xdiff_report_", suffix=".html")
        os.close(fd)
        html_out = Path(tmp_name)

    if html_out is not None:
        html_out.write_text(render_html(report), encoding="utf-8")
        if args.open:
            webbrowser.open(html_out.resolve().as_uri())

    use_color = not args.no_color and sys.stdout.isatty()
    print(render_cli(report, use_color=use_color))

    s = report["summary"]
    if args.fail_on_formula_change and (s["formula_hardcoded"] or s["formula_changed"] or s["formula_removed"]):
        return 1
    if args.fail_on_diff and s["total"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
