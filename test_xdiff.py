#!/usr/bin/env python3
"""Comprehensive zero-dependency unit test suite for xdiff."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
import xml.sax.saxutils as saxutils
import zipfile
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import xdiff  # noqa: E402


def build_xlsx(
    path: Path,
    sheets: dict[str, list[tuple[int, dict[int, dict[str, Any]]]]],
    extra_shared_strings_prefix: list[str] | None = None,
    style_shift: int = 0,
    use_rich_text: bool = False,
) -> None:
    """Minimal OOXML .xlsx writer using only stdlib zipfile."""
    sst: list[str] = list(extra_shared_strings_prefix or [])
    sst_index: dict[str, int] = {s: i for i, s in enumerate(sst)}

    def intern_str(s: str) -> int:
        if s not in sst_index:
            sst_index[s] = len(sst)
            sst.append(s)
        return sst_index[s]

    sheet_names = list(sheets.keys())
    sheet_xmls: list[str] = []

    for sname in sheet_names:
        row_xmls = []
        for row_num, cols in sheets[sname]:
            cell_xmls = []
            for col_idx in sorted(cols.keys()):
                spec = cols[col_idx]
                ref = f"{xdiff.index_to_col(col_idx)}{row_num}"
                ctype = spec.get("t", "")
                val = spec.get("v", "")
                formula = spec.get("f", "")
                f_attrs = spec.get("f_attrs", "")
                style_id = spec.get("s", 0) + style_shift

                attrs = [f'r="{ref}"']
                if style_id:
                    attrs.append(f's="{style_id}"')

                inner = []
                if formula or f_attrs:
                    fa = f" {f_attrs}" if f_attrs else ""
                    inner.append(f"<f{fa}>{saxutils.escape(str(formula))}</f>")

                if ctype == "s":
                    idx = intern_str(str(val))
                    attrs.append('t="s"')
                    inner.append(f"<v>{idx}</v>")
                elif ctype == "inlineStr":
                    attrs.append('t="inlineStr"')
                    inner.append(f"<is><t>{saxutils.escape(str(val))}</t></is>")
                elif ctype == "b":
                    attrs.append('t="b"')
                    inner.append(f"<v>{'1' if val else '0'}</v>")
                elif ctype == "e":
                    attrs.append('t="e"')
                    inner.append(f"<v>{saxutils.escape(str(val))}</v>")
                elif val != "":
                    inner.append(f"<v>{saxutils.escape(str(val))}</v>")

                cell_xmls.append(f'<c {" ".join(attrs)}>{"".join(inner)}</c>')
            row_xmls.append(f'<row r="{row_num}">{"".join(cell_xmls)}</row>')

        sheet_xmls.append(
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xmls)}</sheetData>'
            "</worksheet>"
        )

    # sharedStrings.xml
    si_items = []
    for s in sst:
        if use_rich_text and len(s) > 2:
            mid = len(s) // 2
            si_items.append(
                f"<si><r><t>{saxutils.escape(s[:mid])}</t></r>"
                f"<r><t>{saxutils.escape(s[mid:])}</t></r></si>"
            )
        else:
            si_items.append(f"<si><t>{saxutils.escape(s)}</t></si>")
    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'{"".join(si_items)}</sst>'
    )

    # styles.xml: xf 0 = General, xf 1 = built-in date (14), xf 2 = custom date (164), xf 3 = General (for style_shift tests)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
        '<cellXfs count="5">'
        '<xf numFmtId="0"/>'
        '<xf numFmtId="14"/>'
        '<xf numFmtId="164"/>'
        '<xf numFmtId="0"/>'
        '<xf numFmtId="14"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    wb_sheets = "".join(
        f'<sheet name="{saxutils.escape(name)}" sheetId="{i+1}" r:id="rId{i+1}"/>'
        for i, name in enumerate(sheet_names)
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{wb_sheets}</sheets></workbook>"
    )
    rels = "".join(
        f'<Relationship Id="rId{i+1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i+1}.xml"/>'
        for i in range(len(sheet_names))
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{rels}</Relationships>"
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/sharedStrings.xml", sst_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        for i, sxml in enumerate(sheet_xmls):
            zf.writestr(f"xl/worksheets/sheet{i+1}.xml", sxml)


class TestXDiff(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_formula_hardcoded_same_value_detected(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        build_xlsx(a, {"Budget": [
            (1, {1: {"t": "s", "v": "Item"}, 2: {"t": "s", "v": "Amount"}}),
            (2, {1: {"t": "s", "v": "Cloud"}, 2: {"v": 100}}),
            (3, {1: {"t": "s", "v": "Ads"}, 2: {"v": 200}}),
            (4, {1: {"t": "s", "v": "Total"}, 2: {"f": "SUM(B2:B3)", "v": 300}}),
        ]})
        build_xlsx(b, {"Budget": [
            (1, {1: {"t": "s", "v": "Item"}, 2: {"t": "s", "v": "Amount"}}),
            (2, {1: {"t": "s", "v": "Cloud"}, 2: {"v": 100}}),
            (3, {1: {"t": "s", "v": "Ads"}, 2: {"v": 200}}),
            (4, {1: {"t": "s", "v": "Total"}, 2: {"v": 300}}),  # Formula replaced by constant 300!
        ]})
        rep = xdiff.diff_workbooks(a, b)
        self.assertEqual(rep["summary"]["total"], 1)
        self.assertEqual(rep["summary"]["formula_hardcoded"], 1)
        ev = rep["events"][0]
        self.assertEqual(ev["kind"], "FORMULA_HARDCODED")
        self.assertEqual(ev["coord"], "B4")
        self.assertTrue(ev["value_unchanged"])

    def test_style_and_shared_strings_shift_zero_false_positives(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        rows = [
            (i, {1: {"t": "s", "v": f"Item_{i}"}, 2: {"v": i * 10.5}})
            for i in range(1, 51)
        ]
        build_xlsx(a, {"Data": rows})
        # Shift all sharedStrings indices by +3, change styles, and use rich-text <r><t>
        build_xlsx(
            b,
            {"Data": rows},
            extra_shared_strings_prefix=["NoiseA", "NoiseB", "NoiseC"],
            style_shift=3,
            use_rich_text=True,
        )
        rep = xdiff.diff_workbooks(a, b)
        self.assertEqual(rep["summary"]["total"], 0)

    def test_row_insertion_no_cascading_false_positives(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        rows_a = [
            (i, {1: {"t": "s", "v": f"SKU-{i:03d}"}, 2: {"v": i * 100}, 3: {"f": f"B{i}*1.05", "v": round(i * 105, 2)}})
            for i in range(1, 101)
        ]
        # Insert 2 rows at row 30; shift rows 30..100 down to 32..102 (with shifted formulas)
        rows_b = list(rows_a[:29])
        rows_b.append((30, {1: {"t": "s", "v": "SKU-NEW-1"}, 2: {"v": 999}, 3: {"f": "B30*1.05", "v": 1048.95}}))
        rows_b.append((31, {1: {"t": "s", "v": "SKU-NEW-2"}, 2: {"v": 888}, 3: {"f": "B31*1.05", "v": 932.4}}))
        for orig_i in range(30, 101):
            new_i = orig_i + 2
            rows_b.append((new_i, {
                1: {"t": "s", "v": f"SKU-{orig_i:03d}"},
                2: {"v": orig_i * 100},
                3: {"f": f"B{new_i}*1.05", "v": round(orig_i * 105, 2)},
            }))

        build_xlsx(a, {"Inventory": rows_a})
        build_xlsx(b, {"Inventory": rows_b})
        rep = xdiff.diff_workbooks(a, b)
        # Only the 2 inserted rows should be reported (no 71 false-positive shifted rows!)
        self.assertEqual(rep["summary"]["rows_changed"], 2)
        self.assertEqual(rep["summary"]["value_changed"], 0)
        self.assertEqual(rep["summary"]["formula_changed"], 0)

    def test_floating_point_tolerance(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        build_xlsx(a, {"Calc": [(1, {1: {"v": 0.1 + 0.2}})]})  # 0.30000000000000004
        build_xlsx(b, {"Calc": [(1, {1: {"v": 0.3}})]})
        rep = xdiff.diff_workbooks(a, b)
        self.assertEqual(rep["summary"]["total"], 0)

    def test_dates_inline_str_booleans_and_shared_formulas(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        build_xlsx(a, {"Mixed": [
            (1, {1: {"v": 46023, "s": 1}, 2: {"t": "inlineStr", "v": "OK"}, 3: {"t": "b", "v": True}}),
            (2, {1: {"v": 10}, 2: {"f": "A2*2", "f_attrs": 't="shared" si="0"', "v": 20}}),
            (3, {1: {"v": 20}, 2: {"f": "", "f_attrs": 't="shared" si="0"', "v": 40}}),
        ]})
        build_xlsx(b, {"Mixed": [
            (1, {1: {"v": 46024, "s": 2}, 2: {"t": "inlineStr", "v": "OK"}, 3: {"t": "b", "v": False}}),
            (2, {1: {"v": 10}, 2: {"f": "A2*2", "f_attrs": 't="shared" si="0"', "v": 20}}),
            (3, {1: {"v": 20}, 2: {"v": 40}}),  # Shared formula slave overwritten with constant!
        ]})
        rep = xdiff.diff_workbooks(a, b)
        kinds = {ev["coord"]: ev["kind"] for ev in rep["events"]}
        self.assertEqual(kinds["A1"], "VALUE_CHANGED")
        self.assertEqual(kinds["C1"], "VALUE_CHANGED")
        self.assertEqual(kinds["B3"], "FORMULA_HARDCODED")
        date_ev = next(e for e in rep["events"] if e["coord"] == "A1")
        self.assertEqual(date_ev["old_value"], "2026-01-01")
        self.assertEqual(date_ev["new_value"], "2026-01-02")

    def test_multisheet_and_cli_exit_codes_and_outputs(self) -> None:
        a = self.root / "a.xlsx"
        b = self.root / "b.xlsx"
        build_xlsx(a, {
            "Summary": [(1, {1: {"f": "SUM(B1:B5)", "v": 50}})],
            "OldSheet": [(1, {1: {"v": 1}})],
        })
        build_xlsx(b, {
            "Summary": [(1, {1: {"v": 50}})],
            "NewSheet": [(1, {1: {"v": 2}})],
        })
        html_out = self.root / "report.html"
        json_out = self.root / "report.json"

        code = xdiff.main([
            str(a), str(b),
            "--html", str(html_out),
            "--json", str(json_out),
            "--fail-on-formula-change",
            "--no-color",
        ])
        self.assertEqual(code, 1)
        self.assertTrue(html_out.exists())
        self.assertIn("FORMULA HARDCODED", html_out.read_text(encoding="utf-8"))
        data = json.loads(json_out.read_text(encoding="utf-8"))
        self.assertEqual(data["summary"]["formula_hardcoded"], 1)
        self.assertEqual(data["summary"]["sheets_changed"], 2)


if __name__ == "__main__":
    unittest.main()
