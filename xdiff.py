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
import re
import sys
import tempfile
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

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
    14, 15, 16, 17, 18, 19, 20, 21, 22,
    27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58,
}

CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
REF_SHIFT_RE = re.compile(r"(\$?[A-Z]+)(\$?)(\d+)")
DATE_CODE_STRIP_RE = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.')
DATE_TOKEN_RE = re.compile(r"[ymdhs]", re.IGNORECASE)
EXCEL_EPOCH = datetime.datetime(1899, 12, 30)

# Lightweight Cell tuple: (display_value: str, formula: str, cell_type: str)
# cell_type: 'n' (number), 'd' (date), 's' (string), 'b' (bool), 'e' (error), '' (empty)
Cell = tuple[str, str, str]
EMPTY_CELL: Cell = ("", "", "")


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


def _is_date_format_code(code: str) -> bool:
    cleaned = DATE_CODE_STRIP_RE.sub("", code)
    return bool(DATE_TOKEN_RE.search(cleaned))


def _format_excel_date(serial_str: str) -> str:
    try:
        serial = float(serial_str)
        if serial < 0 or serial > 2958465:  # Valid Excel date range up to year 9999
            return serial_str
        dt = EXCEL_EPOCH + datetime.timedelta(days=serial)
        if abs(serial - round(serial)) < 1e-6:
            return dt.strftime("%Y-%m-%d")
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    except (ValueError, OverflowError):
        return serial_str


def _normalize_formula(formula: str) -> str:
    f = formula.strip()
    if f.startswith("="):
        f = f[1:].strip()
    if " " in f or "\t" in f or "\n" in f:
        f = re.sub(r"\s+", "", f)
    return f.upper()


def _canonicalize_formula_for_row(formula: str, row_num: int) -> str:
    """Convert non-absolute row refs to R1C1-style relative offsets for shift-invariant row hashing."""
    norm = _normalize_formula(formula)
    if not norm:
        return ""
    def _rel(m: re.Match[str]) -> str:
        col, abs_row, row_s = m.group(1), m.group(2), m.group(3)
        if abs_row == "$":
            return m.group(0)
        delta = int(row_s) - row_num
        return f"{col}[{delta:+d}]"
    return REF_SHIFT_RE.sub(_rel, norm)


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


def _normalize_num_for_hash(val: str, tolerance: float) -> str:
    try:
        f = float(val)
        if tolerance > 0:
            precision = max(0, min(9, int(-math.log10(tolerance)) - 1))
            return f"{round(f, precision):.{precision}f}"
        return f"{f:.9g}"
    except ValueError:
        return val


def load_workbook_meta(zf: zipfile.ZipFile) -> tuple[list[str], set[int], list[tuple[str, str]]]:
    """Load sharedStrings, date style indices, and ordered (sheet_name, zip_path) pairs."""
    names = set(zf.namelist())

    # 1. Shared Strings Table
    sst: list[str] = []
    if "xl/sharedStrings.xml" in names:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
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

    # 2. Styles (date format style indices)
    date_style_indices: set[int] = set()
    if "xl/styles.xml" in names:
        root = ET.fromstring(zf.read("xl/styles.xml"))
        custom_date_fmts: set[int] = set()
        num_fmts = root.find(TAG_NUMFMTS)
        if num_fmts is not None:
            for nf in num_fmts.findall(TAG_NUMFMT):
                fmt_id = int(nf.attrib.get("numFmtId", "-1"))
                fmt_code = nf.attrib.get("formatCode", "")
                if _is_date_format_code(fmt_code):
                    custom_date_fmts.add(fmt_id)
        cell_xfs = root.find(TAG_CELLXFS)
        if cell_xfs is not None:
            for idx, xf in enumerate(cell_xfs.findall(TAG_XF)):
                fmt_id = int(xf.attrib.get("numFmtId", "0"))
                if fmt_id in BUILTIN_DATE_FMT_IDS or fmt_id in custom_date_fmts:
                    date_style_indices.add(idx)

    # 3. Workbook sheets & relationship target resolution
    rel_map: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in names:
        rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rel_root.findall(TAG_REL):
            r_id = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if r_id and target:
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif not target.startswith("xl/"):
                    target = f"xl/{target.lstrip('./')}"
                rel_map[r_id] = target

    sheets: list[tuple[str, str]] = []
    if "xl/workbook.xml" in names:
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        for sheet in wb_root.iter(TAG_SHEET):
            sname = sheet.attrib.get("name", "Sheet")
            r_id = sheet.attrib.get(ATTR_R_ID, "")
            target = rel_map.get(r_id, "")
            if target and target in names:
                sheets.append((sname, target))

    return sst, date_style_indices, sheets


_COL_CACHE: dict[str, int] = {}
_DIGITS = "0123456789"


def _col_idx_from_ref(ref: str) -> int:
    col_str = ref.rstrip(_DIGITS)
    idx = _COL_CACHE.get(col_str)
    if idx is None:
        idx = col_to_index(col_str)
        _COL_CACHE[col_str] = idx
    return idx


def extract_sheet_rows(
    zf: zipfile.ZipFile,
    sheet_path: str,
    sst: list[str],
    date_style_indices: set[int],
    tolerance: float,
) -> list[tuple[int, dict[int, Cell], int]]:
    """Return list of (orig_row_num, {col_idx: Cell}, row_fingerprint)."""
    root = ET.fromstring(zf.read(sheet_path))
    rows: list[tuple[int, dict[int, Cell], int]] = []
    shared_formulas: dict[str, str] = {}
    has_dates = bool(date_style_indices)
    sst_len = len(sst)
    precision = max(0, min(9, int(-math.log10(tolerance)) - 1)) if tolerance > 0 else 9
    col_cache_get = _COL_CACHE.get
    tag_f = TAG_F
    tag_v = TAG_V
    tag_is = TAG_IS
    tag_t = TAG_T

    for row_elem in root.iter(TAG_ROW):
        r_attr = row_elem.attrib.get("r")
        row_num = int(r_attr) if r_attr else (len(rows) + 1)
        cells: dict[int, Cell] = {}
        fp_parts: list[tuple[int, str, str]] = []
        fallback_col = 1

        for c_elem in row_elem:
            if c_elem.tag != TAG_C:
                continue
            attrib = c_elem.attrib
            ref = attrib.get("r")
            if ref:
                col_str = ref.rstrip(_DIGITS)
                col_idx = col_cache_get(col_str)
                if col_idx is None:
                    col_idx = col_to_index(col_str)
                    _COL_CACHE[col_str] = col_idx
            else:
                col_idx = fallback_col
            fallback_col = col_idx + 1

            c_type = attrib.get("t", "")
            formula = ""
            raw_v = ""

            for child in c_elem:
                ctag = child.tag
                if ctag == tag_v:
                    raw_v = child.text or ""
                elif ctag == tag_f:
                    f_text = (child.text or "").strip()
                    f_attrib = child.attrib
                    if f_attrib.get("t") == "shared":
                        si = f_attrib.get("si", "")
                        if si:
                            if f_text:
                                shared_formulas[si] = f_text
                                formula = f_text
                            else:
                                master = shared_formulas.get(si, "")
                                formula = f"[SHARED:{si}] {master}".strip()
                    elif f_text:
                        formula = f_text
                elif ctag == tag_is and c_type == "inlineStr":
                    raw_v = "".join(t.text or "" for t in child.iter(tag_t))

            if c_type == "s":
                resolved_type = "s"
                if raw_v:
                    s_idx = int(raw_v)
                    val = sst[s_idx] if 0 <= s_idx < sst_len else raw_v
                else:
                    val = ""
                norm_v = val
            elif c_type == "inlineStr" or c_type == "str":
                resolved_type = "s"
                val = raw_v
                norm_v = val
            elif c_type == "b":
                resolved_type = "b"
                val = "TRUE" if raw_v == "1" else "FALSE"
                norm_v = val
            elif c_type == "e":
                resolved_type = "e"
                val = raw_v
                norm_v = val
            else:
                if raw_v and has_dates:
                    s_attr = attrib.get("s")
                    if s_attr is not None and int(s_attr) in date_style_indices:
                        resolved_type = "d"
                        val = _format_excel_date(raw_v)
                        norm_v = val
                    else:
                        resolved_type = "n"
                        val = raw_v
                        if "." in raw_v or "e" in raw_v or "E" in raw_v:
                            try:
                                norm_v = f"{round(float(raw_v), precision):.{precision}f}"
                            except ValueError:
                                norm_v = raw_v
                        else:
                            norm_v = raw_v
                elif raw_v:
                    resolved_type = "n"
                    val = raw_v
                    if "." in raw_v or "e" in raw_v or "E" in raw_v:
                        try:
                            norm_v = f"{round(float(raw_v), precision):.{precision}f}"
                        except ValueError:
                            norm_v = raw_v
                    else:
                        norm_v = raw_v
                else:
                    resolved_type = ""
                    val = ""
                    norm_v = ""

            if val != "" or formula != "":
                cells[col_idx] = (val, formula, resolved_type)
                fp_parts.append((col_idx, norm_v, _canonicalize_formula_for_row(formula, row_num) if formula else ""))

        if cells:
            rows.append((row_num, cells, hash(tuple(fp_parts))))

    return rows


def _row_similarity(cells_a: dict[int, Cell], cells_b: dict[int, Cell], tolerance: float) -> float:
    keys = set(cells_a.keys()) | set(cells_b.keys())
    if not keys:
        return 1.0
    matches = 0
    for k in keys:
        ca = cells_a.get(k, EMPTY_CELL)
        cb = cells_b.get(k, EMPTY_CELL)
        if ca[0] == cb[0] or (ca[2] == "n" and cb[2] == "n" and _numbers_equal(ca[0], cb[0], tolerance)):
            matches += 1
    return matches / len(keys)


def _pair_replace_block(
    old_slice: list[tuple[int, dict[int, Cell], int]],
    new_slice: list[tuple[int, dict[int, Cell], int]],
    tolerance: float,
) -> list[tuple[str, tuple[int, dict[int, Cell], int] | None, tuple[int, dict[int, Cell], int] | None]]:
    """Pair modified rows inside a replace opcode using column-value similarity."""
    if len(old_slice) == len(new_slice):
        return [("modified", o, n) for o, n in zip(old_slice, new_slice)]

    # Greedy similarity matching for asymmetric replace blocks (e.g. modify + insert)
    ops: list[tuple[str, tuple[int, dict[int, Cell], int] | None, tuple[int, dict[int, Cell], int] | None]] = []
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
) -> dict[str, Any] | None:
    """Compare two aligned cells and classify semantic diff severity."""
    ov, of, ot = old_c
    nv, nf, nt = new_c

    col_letter = index_to_col(col_idx)
    coord = f"{col_letter}{new_row_num}"
    old_coord = f"{col_letter}{old_row_num}"

    val_same = (ov == nv) or (ot == "n" and nt == "n" and _numbers_equal(ov, nv, tolerance))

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
        # Handle shared formula shifts gracefully if both are shared references
        norm_of = _normalize_formula(of)
        norm_nf = _normalize_formula(nf)
        if norm_of != norm_nf:
            # Ignore pure row-offset shift when rows were inserted/deleted above
            if old_row_num != new_row_num and _is_pure_row_shift(of, nf, new_row_num - old_row_num):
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
            "message": f"Value changed: {ov!r} -> {nv!r}",
        }
    return None



def _is_pure_row_shift(old_f: str, new_f: str, delta: int) -> bool:
    """Check if new_f is identical to old_f shifted by `delta` rows for non-absolute row refs."""
    if delta == 0:
        return False

    def shift_match(m: re.Match[str]) -> str:
        col, abs_row, row_s = m.group(1), m.group(2), m.group(3)
        if abs_row == "$":
            return m.group(0)
        new_r = int(row_s) + delta
        return f"{col}{new_r}"

    shifted = REF_SHIFT_RE.sub(shift_match, old_f)
    return _normalize_formula(shifted) == _normalize_formula(new_f)


def _format_row_preview(cells: dict[int, Cell], max_cols: int = 6) -> str:
    items = []
    for col_idx in sorted(cells.keys())[:max_cols]:
        val, formula, _ = cells[col_idx]
        col = index_to_col(col_idx)
        text = f"{_format_formula(formula)} ({val})" if formula else val
        items.append(f"{col}:{text}")
    suffix = " ..." if len(cells) > max_cols else ""
    return " | ".join(items) + suffix


def diff_workbooks(path_a: Path, path_b: Path, tolerance: float = 1e-9) -> dict[str, Any]:
    """Compare two .xlsx/.xlsm workbooks and return a structured diff report."""
    with zipfile.ZipFile(path_a, "r") as zfa, zipfile.ZipFile(path_b, "r") as zfb:
        sst_a, date_a, sheets_a = load_workbook_meta(zfa)
        sst_b, date_b, sheets_b = load_workbook_meta(zfb)

        map_a = dict(sheets_a)
        map_b = dict(sheets_b)
        order_sheets = list(dict.fromkeys([s for s, _ in sheets_a] + [s for s, _ in sheets_b]))

        events: list[dict[str, Any]] = []
        sheet_summaries: list[dict[str, Any]] = []

        for sname in order_sheets:
            in_a = sname in map_a
            in_b = sname in map_b
            if in_a and not in_b:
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
                    "message": f"Worksheet '{sname}' was removed",
                }
                events.append(ev)
                sheet_summaries.append({"sheet": sname, "status": "removed", "diff_count": 1})
                continue

            if in_b and not in_a:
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

            if sst_a == sst_b and date_a == date_b and zfa.read(map_a[sname]) == zfb.read(map_b[sname]):
                sheet_summaries.append({"sheet": sname, "status": "unchanged", "diff_count": 0})
                continue

            rows_a = extract_sheet_rows(zfa, map_a[sname], sst_a, date_a, tolerance)
            rows_b = extract_sheet_rows(zfb, map_b[sname], sst_b, date_b, tolerance)

            fp_a = [r[2] for r in rows_a]
            fp_b = [r[2] for r in rows_b]

            # Fast path: identical sheet fingerprints
            if fp_a == fp_b:
                sheet_summaries.append({"sheet": sname, "status": "unchanged", "diff_count": 0})
                continue

            matcher = difflib.SequenceMatcher(None, fp_a, fp_b, autojunk=False)
            sheet_events: list[dict[str, Any]] = []

            for tag, i1, i2, j1, j2 in matcher.get_opcodes():
                if tag == "equal":
                    continue
                elif tag == "delete":
                    for o_row in rows_a[i1:i2]:
                        sheet_events.append({
                            "sheet": sname,
                            "coord": f"Row {o_row[0]}",
                            "old_coord": f"Row {o_row[0]}",
                            "kind": "ROW_REMOVED",
                            "severity": "INFO",
                            "old_formula": "",
                            "new_formula": "",
                            "old_value": _format_row_preview(o_row[1]),
                            "new_value": "",
                            "value_unchanged": False,
                            "message": f"Row {o_row[0]} removed: {_format_row_preview(o_row[1])}",
                        })
                elif tag == "insert":
                    for n_row in rows_b[j1:j2]:
                        sheet_events.append({
                            "sheet": sname,
                            "coord": f"Row {n_row[0]}",
                            "old_coord": "-",
                            "kind": "ROW_ADDED",
                            "severity": "INFO",
                            "old_formula": "",
                            "new_formula": "",
                            "old_value": "",
                            "new_value": _format_row_preview(n_row[1]),
                            "value_unchanged": False,
                            "message": f"Row {n_row[0]} added: {_format_row_preview(n_row[1])}",
                        })
                elif tag == "replace":
                    paired = _pair_replace_block(rows_a[i1:i2], rows_b[j1:j2], tolerance)
                    for op, o_row, n_row in paired:
                        if op == "removed" and o_row is not None:
                            sheet_events.append({
                                "sheet": sname,
                                "coord": f"Row {o_row[0]}",
                                "old_coord": f"Row {o_row[0]}",
                                "kind": "ROW_REMOVED",
                                "severity": "INFO",
                                "old_formula": "",
                                "new_formula": "",
                                "old_value": _format_row_preview(o_row[1]),
                                "new_value": "",
                                "value_unchanged": False,
                                "message": f"Row {o_row[0]} removed: {_format_row_preview(o_row[1])}",
                            })
                        elif op == "added" and n_row is not None:
                            sheet_events.append({
                                "sheet": sname,
                                "coord": f"Row {n_row[0]}",
                                "old_coord": "-",
                                "kind": "ROW_ADDED",
                                "severity": "INFO",
                                "old_formula": "",
                                "new_formula": "",
                                "old_value": "",
                                "new_value": _format_row_preview(n_row[1]),
                                "value_unchanged": False,
                                "message": f"Row {n_row[0]} added: {_format_row_preview(n_row[1])}",
                            })
                        elif op == "modified" and o_row is not None and n_row is not None:
                            all_cols = sorted(set(o_row[1].keys()) | set(n_row[1].keys()))
                            for col_idx in all_cols:
                                ev = diff_cell(
                                    sname,
                                    o_row[0],
                                    n_row[0],
                                    col_idx,
                                    o_row[1].get(col_idx, EMPTY_CELL),
                                    n_row[1].get(col_idx, EMPTY_CELL),
                                    tolerance,
                                )
                                if ev is not None:
                                    sheet_events.append(ev)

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
            lines.append(f"    New: {ev['new_formula']}  (value={ev['new_value']})")
        elif ev["kind"] == "VALUE_CHANGED":
            lines.append(f"    Old: {ev['old_value']}")
            lines.append(f"    New: {ev['new_value']}")
        else:
            lines.append(f"    {ev['message']}")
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
            new_col = f'<code>{esc(ev["new_formula"])}</code><div class="subval">Value: {esc(ev["new_value"])}</div>'
        elif kind == "FORMULA_ADDED":
            old_col = f'{esc(ev["old_value"])}'
            new_col = f'<code>{esc(ev["new_formula"])}</code><div class="subval">Value: {esc(ev["new_value"])}</div>'
        else:
            old_col = esc(ev["old_value"]) if ev["old_value"] else '<span class="muted">—</span>'
            new_col = esc(ev["new_value"]) if ev["new_value"] else '<span class="muted">—</span>'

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
    parser.add_argument("--fail-on-formula-change", action="store_true", help="Exit with code 1 if any formula was hardcoded or changed")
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
    if args.fail_on_formula_change and (s["formula_hardcoded"] > 0 or s["formula_changed"] > 0):
        return 1
    if args.fail_on_diff and s["total"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
