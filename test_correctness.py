"""Regression and seeded workbook tests with fixture-defined expected events."""

from __future__ import annotations

import contextlib
import io
import math
import random
import tempfile
import unittest
import zipfile
from collections import Counter
from pathlib import Path

import xdiff
from test_xdiff import build_xlsx


def replace_part(path, part, replacement):
    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    original = parts.pop(part)
    if replacement is not None:
        parts[part] = replacement(original)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as output:
        for name, data in parts.items():
            output.writestr(name, data)


def formula(text, value=42, **kwargs):
    return {"f": text, "v": value, **kwargs}


def text_cell(value):
    return {"t": "s", "v": value}


def rows(*cells):
    return [(i, {1: cell}) for i, cell in enumerate(cells, 1)]


def expected(kind, coord, old_coord=None, sheet="Data"):
    return sheet, kind, old_coord or coord, coord


def event_counts(report):
    return Counter(
        (e["sheet"], e["kind"], e["old_coord"], e["coord"])
        for e in report["events"]
    )


def cli(a, b, *args):
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = xdiff.main([str(a), str(b), "--no-color", *args])
    return code, out.getvalue(), err.getvalue()


def oracle_cases():
    # Each case specifies both the exact semantic events and the formula gate.
    changed = [expected("FORMULA_CHANGED", "A1")]
    value = [expected("VALUE_CHANGED", "A1")]
    yield "literal space", rows(formula('"A B"')), rows(formula('"AB"')), changed, True
    yield "literal case", rows(formula('EXACT(A2,"US")')), rows(formula('EXACT(A2,"us")')), changed, True
    yield "escaped quote", rows(formula('"A"" a"')), rows(formula('"A"" A"')), changed, True
    yield "intersection", rows(formula("A2 B2")), rows(formula("A2B2")), changed, True
    yield "trivia", rows(formula("sum( a2 , 3 )")), rows(formula("SUM(A2,3)")), [], False
    yield "rounded small values", rows({"v": "0.000000001"}), rows({"v": "0.000000003"}), value, False
    yield "exact mode", rows({"v": "1.234567891"}), rows({"v": "1.234567899"}), value, False
    yield "within tolerance", rows({"v": "0.0000000099"}), rows({"v": "0.0000000101"}), [], False
    yield "number vs text", rows({"v": 42}), rows(text_cell("42")), value, False
    yield "bool vs text", rows({"t": "b", "v": True}), rows(text_cell("TRUE")), value, False
    yield "error vs text", rows({"t": "e", "v": "#N/A"}), rows(text_cell("#N/A")), value, False
    yield "formula deleted", [(1, {1: formula("6*7"), 2: text_cell("kept")})], [
        (1, {2: text_cell("kept")})
    ], changed, True
    yield "entire formula row deleted", rows(text_cell("head"), formula("6*7"), text_cell("last")), [
        (1, {1: text_cell("head")}), (2, {1: text_cell("last")})
    ], [expected("ROW_REMOVED", "Row 2")], True
    yield "ordinary row deleted", rows(text_cell("head"), {"v": 42}), rows(text_cell("head")), [
        expected("ROW_REMOVED", "Row 2")
    ], False
    yield "new formula allowed", rows({"v": 42}), rows(formula("6*7")), [
        expected("FORMULA_ADDED", "A1")
    ], False
    yield "mixed insert and hardcode", [
        (1, {1: text_cell("ID"), 2: formula("6*7")})
    ], [
        (1, {1: text_cell("inserted"), 2: {"v": 99}}), (2, {1: text_cell("ID"), 2: {"v": 42}})
    ], [expected("ROW_ADDED", "Row 1", "-"), expected("FORMULA_HARDCODED", "B2", "B1")], True
    yield "mixed insert and low similarity change", [
        (1, {1: formula("6*7")})
    ], [
        (1, {1: text_cell("inserted")}), (2, {1: formula("5*9", 45)})
    ], [
        expected("ROW_REMOVED", "Row 1"), expected("ROW_ADDED", "Row 1", "-"),
        expected("ROW_ADDED", "Row 2", "-")
    ], True

    for name, before, after in [
        ("function", "LOG10(B1)", "LOG11(B2)"),
        ("double quoted reference", '"A1"&B1', '"A2"&B2'),
        ("quoted sheet", "'Tab A1'!B1", "'Tab A2'!B2"),
        ("unquoted sheet", "A1!B1", "A2!B2"),
        ("3D sheet qualifier", "S1:S3!B1", "S2:S4!B2"),
        ("structured reference", "Table1[[#Headers],[A1]]&B1", "Table2[[#Headers],[A2]]&B2"),
        ("defined name", "_DAY1+B1", "_DAY2+B2"),
        ("out of grid name", "ZZZ1+B1", "ZZZ2+B2"),
        ("external workbook", "[Book1.xlsx]Sheet1!B1", "[Book2.xlsx]Sheet2!B2"),
        ("canonical marker", "A1", "A[+0]"),
    ]:
        yield "shift hides " + name, [(1, {1: text_cell("tail"), 2: formula(before)})], [
            (1, {1: text_cell("inserted")}), (2, {1: text_cell("tail"), 2: formula(after)})
        ], [expected("ROW_ADDED", "Row 1", "-"), expected("FORMULA_CHANGED", "B2", "B1")], True

    rng = random.Random(267147)
    # Binary fractions give independently exact distance and threshold checks.
    for i in range(128):
        left = rng.randint(-1000, 1000) / 1024
        ticks = rng.choice([-7, -2, -1, 0, 1, 2, 7])
        right = left + ticks / 1024
        yield f"random tolerance {i}", rows({"v": left}), rows({"v": right}), (
            value if abs(ticks) > 1 else []
        ), False

    for i in range(64):
        first = rng.randint(1, 200)
        offset = rng.randint(1, 4)
        target = rng.randint(1, 3)
        edit = i % 4
        before, after = [], []
        want = [expected("ROW_ADDED", f"Row {first + j}", "-") for j in range(offset)]
        for j in range(offset):
            after.append((first + j, {1: text_cell(f"NEW-{j}"), 2: {"v": 777}}))
        for j in range(4):
            old_r = first + j
            new_r = old_r + offset
            n = rng.randint(1, 9)
            base = f'IF(B{old_r}>0,LOG10(100)+LEN("A1 B2"),$B$1000)'
            moved = f'IF(B{new_r}>0,LOG10(100)+LEN("A1 B2"),$B$1000)'
            before.append((old_r, {1: text_cell(f"ID-{i}-{j}"), 2: {"v": n}, 3: formula(base, 7)}))
            new_cell = formula(moved, 7)
            if j == target and edit == 1:
                new_cell = formula(moved.replace("A1 B2", "A1 b2"), 7)
                want.append(expected("FORMULA_CHANGED", f"C{new_r}", f"C{old_r}"))
            elif j == target and edit == 2:
                new_cell = {"v": 7}
                want.append(expected("FORMULA_HARDCODED", f"C{new_r}", f"C{old_r}"))
            elif j == target and edit == 3:
                new_cell = formula(moved.replace(f"B{new_r}>", f"B{new_r + 1}>"), 7)
                want.append(expected("FORMULA_CHANGED", f"C{new_r}", f"C{old_r}"))
            after.append((new_r, {1: text_cell(f"ID-{i}-{j}"), 2: {"v": n}, 3: new_cell}))
        yield f"random insert {i}", before, after, want, edit != 0


def case_tolerance(name):
    if name == "exact mode":
        return 0
    if name.startswith("random tolerance "):
        return 1 / 1024
    return 1e-9


def score_oracle(root):
    misses = extras = expected_events = event_slots = detected = tamper = false_alarms = clean = 0
    clean_pairs = false_diff_pairs = 0
    mismatches = []
    a, b = root / "before.xlsx", root / "after.xlsx"
    for name, before, after, want, gate in oracle_cases():
        build_xlsx(a, {"Data": before})
        build_xlsx(b, {"Data": after})
        tolerance = case_tolerance(name)
        actual = event_counts(xdiff.diff_workbooks(a, b, tolerance))
        truth = Counter(want)
        # All occupied old/new coordinates plus applicable structural row events
        # define the finite universe in which false reports can occur.
        old = {(r, col) for r, cols in before for col in cols}
        new = {(r, col) for r, cols in after for col in cols}
        event_slots += len(old | new) + len({r for r, _ in old | new})
        misses += sum((truth - actual).values())
        extras += sum((actual - truth).values())
        expected_events += len(want)
        clean_pairs += int(not truth)
        false_diff_pairs += int(not truth and bool(actual))
        blocked = cli(a, b, "--fail-on-formula-change", "--tolerance", str(tolerance))[0] == 1
        tamper += int(gate)
        detected += int(gate and blocked)
        clean += int(not gate)
        false_alarms += int(not gate and blocked)
        if actual != truth or blocked != gate:
            mismatches.append((name, dict(truth - actual), dict(actual - truth), gate, blocked))
    return {
        "cases": tamper + clean,
        "missed_events": misses, "expected_events": expected_events,
        "unexpected_events": extras,
        "non_event_slots": event_slots - expected_events,
        "tamper_detected": detected, "tamper_cases": tamper,
        "gate_false_alarms": false_alarms, "no_tamper_cases": clean,
        "false_diff_pairs": false_diff_pairs, "no_diff_pairs": clean_pairs,
    }, mismatches


class TestCorrectness(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.a, self.b = self.root / "a.xlsx", self.root / "b.xlsx"

    def test_oracle(self):
        metrics, mismatches = score_oracle(self.root)
        self.assertEqual(mismatches, [], metrics)

    def test_shared_formula_expands_in_two_dimensions_and_ignores_group_ids(self):
        master = 'SUM(A1,$A2,B$1,$B$1,1:2,A:B,LOG10(100),LEN("A1"),\'A1 sheet\'!A1)'
        follower = 'SUM(B2,$A3,C$1,$B$1,2:3,B:C,LOG10(100),LEN("A1"),\'A1 sheet\'!B2)'
        build_xlsx(self.a, {"Data": [
            (1, {3: formula(master, f_attrs='t="shared" si="7" ref="C1:D2"')}),
            (2, {4: formula("", f_attrs='t="shared" si="7"')}),
        ]})
        build_xlsx(self.b, {"Data": [(1, {3: formula(master)}), (2, {4: formula(follower)})]})
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), {})
        replace_part(self.a, "xl/worksheets/sheet1.xml", lambda xml: xml.replace(b'si="7"', b'si="123"'))
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), {})
        build_xlsx(self.b, {"Data": [(1, {3: formula(master)}), (2, {4: formula(follower.replace("B2,", "A2,", 1))})]})
        report = xdiff.diff_workbooks(self.a, self.b)
        self.assertEqual(event_counts(report), Counter([expected("FORMULA_CHANGED", "D2")]))
        self.assertEqual(report["events"][0]["old_formula"], "=" + follower)

    def test_shared_master_can_follow_follower_and_translate_out_of_bounds(self):
        build_xlsx(self.a, {"Data": [
            (1, {1: formula("", f_attrs='t="shared" si="1"')}),
            (2, {2: formula("A1", f_attrs='t="shared" si="1" ref="A1:B2"')}),
        ]})
        build_xlsx(self.b, {"Data": [(1, {1: formula("#REF!")}), (2, {2: formula("A1")})]})
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), {})

    def test_missing_shared_formula_master_is_an_input_error(self):
        build_xlsx(self.a, {"Data": rows(formula("", f_attrs='t="shared" si="4"'))})
        build_xlsx(self.b, {"Data": rows({"v": 42})})
        code, out, err = cli(self.a, self.b, "--fail-on-formula-change")
        self.assertEqual(code, 2)
        self.assertEqual(out, "")
        self.assertIn("shared formula", err.lower())

    def test_shared_follower_changes_when_only_its_master_is_edited(self):
        for path, master in [(self.a, "B1*2"), (self.b, "B1+2")]:
            build_xlsx(path, {"Data": rows(
                formula(master, f_attrs='t="shared" si="0" ref="A1:A2"'),
                formula("", f_attrs='t="shared" si="0"'),
            )})
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), Counter([
            expected("FORMULA_CHANGED", "A1"), expected("FORMULA_CHANGED", "A2"),
        ]))

    def test_date_systems_and_time_of_day(self):
        before = [(1, {1: {"v": 40729, "s": 1}, 2: {"v": 40729.5, "s": 1}, 3: {"v": 42}})]
        after = [(1, {1: {"v": 39267, "s": 2}, 2: {"v": 39267.5, "s": 1}, 3: {"v": 42}})]
        build_xlsx(self.a, {"Data": before})
        build_xlsx(self.b, {"Data": after})
        set_epoch = lambda xml: xml.replace(b"<sheets>", b'<workbookPr date1904="true"/><sheets>')
        replace_part(self.b, "xl/workbook.xml", set_epoch)
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), {})
        # Identical raw worksheet XML under differing systems is still a date change.
        build_xlsx(self.b, {"Data": before})
        replace_part(self.b, "xl/workbook.xml", set_epoch)
        report = xdiff.diff_workbooks(self.a, self.b)
        self.assertEqual(event_counts(report), Counter([expected("VALUE_CHANGED", "A1"), expected("VALUE_CHANGED", "B1")]))
        self.assertEqual((report["events"][0]["old_value"], report["events"][0]["new_value"]), ("2011-07-05", "2015-07-06"))

    def test_1900_leap_day_and_subsecond_distinction(self):
        build_xlsx(self.a, {"Data": rows(*({"v": n, "s": 1} for n in (1, 59, 60, 60.5, 61, 61.000001)))})
        build_xlsx(self.b, {"Data": rows(*({"v": 100, "s": 1} for _ in range(5)), {"v": 61.000002, "s": 1})})
        report = xdiff.diff_workbooks(self.a, self.b)
        self.assertEqual([e["old_value"] for e in report["events"]], [
            "1900-01-01", "1900-02-28", "1900-02-29", "1900-02-29 12:00:00",
            "1900-03-01", "1900-03-01 00:00:00.0864",
        ])

    def test_missing_or_malformed_required_parts(self):
        for part, replacement in [
            ("xl/workbook.xml", None),
            ("xl/_rels/workbook.xml.rels", None),
            ("xl/worksheets/sheet1.xml", None),
            ("xl/workbook.xml", lambda _: b"<unrelated/>"),
            ("xl/worksheets/sheet1.xml", lambda _: b"<worksheet"),
            ("xl/worksheets/sheet1.xml", lambda xml: xml.replace(b"<sheetData>", b"<other>").replace(b"</sheetData>", b"</other>")),
        ]:
            with self.subTest(part=part, replacement=replacement):
                for path in self.a, self.b:
                    build_xlsx(path, {"Data": rows({"v": 1})})
                    replace_part(path, part, replacement)
                code, out, err = cli(self.a, self.b, "--fail-on-diff", "--fail-on-formula-change")
                self.assertEqual(code, 2, (out, err))
                self.assertEqual(out, "")
                self.assertIn(part, err)

    def test_optional_parts_absent_without_references(self):
        for path in self.a, self.b:
            build_xlsx(path, {"Data": rows({"v": 1})})
            replace_part(path, "xl/sharedStrings.xml", None)
            replace_part(path, "xl/styles.xml", None)
        self.assertEqual(cli(self.a, self.b, "--fail-on-diff")[0], 0)

    def test_missing_shared_strings_fail_even_for_identical_sheets(self):
        for path in self.a, self.b:
            build_xlsx(path, {"Data": rows(text_cell("required"))})
            replace_part(path, "xl/sharedStrings.xml", None)
        code, out, err = cli(self.a, self.b, "--fail-on-diff")
        self.assertEqual(code, 2)
        self.assertEqual(out, "")
        self.assertIn("shared strings", err)

    def test_removed_formula_sheet_fails_but_value_sheet_does_not(self):
        base = {"Data": rows({"v": 1})}
        build_xlsx(self.b, base)
        for cell, code in [(formula("6*7"), 1), ({"v": 42}, 0)]:
            with self.subTest(cell=cell):
                build_xlsx(self.a, {**base, "Dropped": rows(cell)})
                self.assertEqual(cli(self.a, self.b, "--fail-on-formula-change")[0], code)

    def test_chartsheet_is_listed_as_a_structural_change(self):
        build_xlsx(self.a, {"Data": rows({"v": 1}), "Chart": []})
        build_xlsx(self.b, {"Data": rows({"v": 1})})
        replace_part(self.a, "xl/_rels/workbook.xml.rels", lambda xml: xml.replace(
            b'/worksheet" Target="worksheets/sheet2.xml"',
            b'/chartsheet" Target="worksheets/sheet2.xml"',
        ))
        replace_part(self.a, "xl/worksheets/sheet2.xml", lambda _: (
            b'<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
        ))
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), Counter([
            expected("SHEET_REMOVED", "-", sheet="Chart")
        ]))
        self.assertEqual(cli(self.a, self.b, "--fail-on-formula-change")[0], 0)

    def test_shift_must_not_retarget_a_stationary_reference(self):
        for qualifier in ("", "Lookup!"):
            with self.subTest(qualifier=qualifier):
                before = {1: text_cell("fixed"), 2: {"v": 42}}
                lookup = {"Lookup": [(1, {2: {"v": 42}}), (2, {2: {"v": 42}})]}
                build_xlsx(self.a, {"Data": [(1, before), (2, {1: formula(qualifier + "B1")})], **lookup})
                build_xlsx(self.b, {"Data": [
                    (1, before), (2, {1: text_cell("inserted")}), (3, {1: formula(qualifier + "B2")})
                ], **lookup})
                self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), Counter([
                    expected("ROW_ADDED", "Row 2", "-"),
                    expected("FORMULA_CHANGED", "A3", "A2"),
                ]))
                self.assertEqual(cli(self.a, self.b, "--fail-on-formula-change")[0], 1)

    def test_shift_out_of_bounds_does_not_exempt_a_new_ref_error(self):
        build_xlsx(self.a, {"Data": [(1, {1: text_cell("ID"), 2: formula("A1048576")})]})
        build_xlsx(self.b, {"Data": [
            (1, {1: text_cell("NEW")}), (2, {1: text_cell("ID"), 2: formula("#REF!")})
        ]})
        self.assertEqual(cli(self.a, self.b, "--fail-on-formula-change")[0], 1)

    def test_shift_accepts_an_explicit_reference_to_the_moving_sheet(self):
        for qualifier in ("Data!", "'Data'!"):
            with self.subTest(qualifier=qualifier):
                build_xlsx(self.a, {"Data": [(1, {1: text_cell("ID"), 2: formula(qualifier + "A1")})]})
                build_xlsx(self.b, {"Data": [
                    (1, {1: text_cell("inserted")}),
                    (2, {1: text_cell("ID"), 2: formula(qualifier + "A2")}),
                ]})
                self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), Counter([
                    expected("ROW_ADDED", "Row 1", "-")
                ]))
                self.assertEqual(cli(self.a, self.b, "--fail-on-formula-change")[0], 0)

    def test_time_only_format_does_not_hide_different_serials(self):
        for path, serial in [(self.a, 0.5), (self.b, 1.5)]:
            build_xlsx(path, {"Data": rows({"v": serial, "s": 1})})
            replace_part(path, "xl/styles.xml", lambda xml: xml.replace(b'numFmtId="14"', b'numFmtId="21"'))
        self.assertEqual(event_counts(xdiff.diff_workbooks(self.a, self.b)), Counter([
            expected("VALUE_CHANGED", "A1")
        ]))

    def test_invalid_tolerances_are_usage_errors(self):
        build_xlsx(self.a, {"Data": rows({"v": 1})})
        for value in [-1, math.nan, math.inf]:
            with self.subTest(value=value):
                self.assertEqual(cli(self.a, self.a, "--tolerance", str(value))[0], 2)

    def test_readme_root_paths_and_test_discovery(self):
        root = Path(__file__).resolve().parent
        readme = (root / "README.md").read_text(encoding="utf-8")
        self.assertIn("xdiff.py Q4_Budget_v3.xlsx Q4_Budget_v4.xlsx", readme)
        self.assertIn("-m unittest discover -v", readme)
        self.assertTrue(all((root / f"Q4_Budget_v{i}.xlsx").is_file() for i in (3, 4)))


if __name__ == "__main__":
    unittest.main()
