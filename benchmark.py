#!/usr/bin/env python3
"""Objective Stage-4 Evaluator for xdiff vs. cheap baselines.

Compares xdiff against:
- Baseline A (CSV diff): compares evaluated values only (blind to formula hardcoding)
- Baseline B (15-line XML Regex): extracts <c r="..."><v>...</v></c> directly from sheet1.xml

Stop-loss gates:
1. Formula-Tamper Recall == 100% (Baseline A == 0%)
2. Style / Resave / sharedStrings-shift False Positive Rate == 0%, Row-Insert shift FPR < 5%
3. 50,000-cell (5 sheets x 10,000 cells) p95 latency < 300 ms
"""

from __future__ import annotations

import difflib
import re
import statistics
import sys
import tempfile
import time
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import xdiff  # noqa: E402
from test_xdiff import build_xlsx  # noqa: E402

REGEX_CELL_RE = re.compile(r'<c\s+r="([A-Z]+\d+)"[^>]*>(.*?)</c>')


def baseline_a_csv_diff_count(path_a: Path, path_b: Path) -> int:
    """Cheap Baseline A: compare evaluated display values only (like converting to CSV)."""
    def dump_vals(p: Path) -> list[str]:
        lines = []
        with zipfile.ZipFile(p, "r") as zf:
            sst, d_idx, sheets, date1904 = xdiff.load_workbook_meta(zf)
            for sname, spath, kind in sheets:
                data = xdiff._sheet_data(zf, spath, zf.read(spath), kind)
                rows = xdiff.extract_sheet_rows(data, spath, sst, d_idx, date1904)
                for rnum, cells, _ in rows:
                    vals = ",".join(f"{k}:{cells[k][0]}" for k in sorted(cells))
                    lines.append(f"{sname}!{rnum}:{vals}")
        return lines

    diff = list(difflib.unified_diff(dump_vals(path_a), dump_vals(path_b), n=0))
    return sum(1 for ln in diff if ln.startswith("+") and not ln.startswith("+++"))


def baseline_b_regex_xml_diff_count(path_a: Path, path_b: Path) -> int:
    """Cheap Baseline B: 15-line zipfile + regex cell comparison on sheet XML."""
    def extract_raw(p: Path) -> dict[str, str]:
        out: dict[str, str] = {}
        with zipfile.ZipFile(p, "r") as zf:
            for name in zf.namelist():
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    xml_str = zf.read(name).decode("utf-8", errors="ignore")
                    for m in REGEX_CELL_RE.finditer(xml_str):
                        out[f"{name}!{m.group(1)}"] = m.group(2)
        return out

    ra = extract_raw(path_a)
    rb = extract_raw(path_b)
    all_keys = set(ra) | set(rb)
    return sum(1 for k in all_keys if ra.get(k) != rb.get(k))


def run_evaluator() -> int:
    with tempfile.TemporaryDirectory() as tmpdir:
        root = Path(tmpdir)

        # --- 1. Formula-Tamper Recall (10 synthetic cases where formula -> hardcoded SAME value) ---
        tamper_hits_xdiff = 0
        tamper_hits_csv = 0
        for i in range(10):
            pa, pb = root / f"t_{i}_a.xlsx", root / f"t_{i}_b.xlsx"
            base_rows = [
                (1, {1: {"t": "s", "v": "Metric"}, 2: {"t": "s", "v": "Value"}}),
                (2, {1: {"t": "s", "v": "Q1"}, 2: {"v": 100 + i}}),
                (3, {1: {"t": "s", "v": "Q2"}, 2: {"v": 200 + i}}),
                (4, {1: {"t": "s", "v": "Total"}, 2: {"f": "SUM(B2:B3)", "v": 300 + 2 * i}}),
            ]
            mod_rows = list(base_rows[:3]) + [
                (4, {1: {"t": "s", "v": "Total"}, 2: {"v": 300 + 2 * i}}),  # Hardcoded!
            ]
            build_xlsx(pa, {"Report": base_rows})
            build_xlsx(pb, {"Report": mod_rows})
            rep = xdiff.diff_workbooks(pa, pb)
            if rep["summary"]["formula_hardcoded"] == 1:
                tamper_hits_xdiff += 1
            if baseline_a_csv_diff_count(pa, pb) > 0:
                tamper_hits_csv += 1

        recall_xdiff = tamper_hits_xdiff / 10 * 100
        recall_csv = tamper_hits_csv / 10 * 100

        # --- 2A. Style + sharedStrings Shift False Positive Rate (10 cases, 200 cells each) ---
        fp_xdiff_style = 0
        fp_regex_style = 0
        total_cells_style = 0
        for i in range(10):
            pa, pb = root / f"s_{i}_a.xlsx", root / f"s_{i}_b.xlsx"
            rows = [(r, {1: {"t": "s", "v": f"Label_{i}_{r}"}, 2: {"v": r * 1.25}}) for r in range(1, 101)]
            build_xlsx(pa, {"Sheet1": rows})
            build_xlsx(pb, {"Sheet1": rows}, extra_shared_strings_prefix=[f"Header_{i}"], style_shift=3)
            total_cells_style += 200
            fp_xdiff_style += xdiff.diff_workbooks(pa, pb)["summary"]["total"]
            fp_regex_style += baseline_b_regex_xml_diff_count(pa, pb)

        fpr_xdiff_style = fp_xdiff_style / total_cells_style * 100
        fpr_regex_style = fp_regex_style / total_cells_style * 100

        # --- 2B. Middle Row Insertion False Positive Rate (10 cases, 100 rows -> insert 2 rows at row 20) ---
        fp_xdiff_insert = 0
        fp_regex_insert = 0
        total_untouched_rows = 0
        for i in range(10):
            pa, pb = root / f"ins_{i}_a.xlsx", root / f"ins_{i}_b.xlsx"
            rows_a = [(r, {1: {"t": "s", "v": f"ID-{r:04d}"}, 2: {"v": r * 10 + i}}) for r in range(1, 101)]
            rows_b = list(rows_a[:19])
            rows_b.append((20, {1: {"t": "s", "v": "NEW-A"}, 2: {"v": 9999}}))
            rows_b.append((21, {1: {"t": "s", "v": "NEW-B"}, 2: {"v": 8888}}))
            for r in range(20, 101):
                rows_b.append((r + 2, {1: {"t": "s", "v": f"ID-{r:04d}"}, 2: {"v": r * 10 + i}}))
            build_xlsx(pa, {"Sheet1": rows_a})
            build_xlsx(pb, {"Sheet1": rows_b})
            total_untouched_rows += 100
            rep = xdiff.diff_workbooks(pa, pb)
            # Any diff beyond the 2 inserted rows is a false positive
            fp_xdiff_insert += max(0, rep["summary"]["total"] - 2)
            fp_regex_insert += max(0, (baseline_b_regex_xml_diff_count(pa, pb) // 2) - 2)

        fpr_xdiff_insert = fp_xdiff_insert / total_untouched_rows * 100
        fpr_regex_insert = fp_regex_insert / total_untouched_rows * 100

        # --- 3. 50,000-Cell (5 sheets x 2,000 rows x 5 cols) p95 Latency ---
        large_a = root / "large_a.xlsx"
        large_b = root / "large_b.xlsx"
        sheets_a = {}
        sheets_b = {}
        for s_idx in range(1, 6):
            s_rows_a = [
                (r, {
                    1: {"t": "s", "v": f"S{s_idx}-R{r}"},
                    2: {"v": r * 1.5},
                    3: {"v": r * 2.5},
                    4: {"v": r * 3.5},
                    5: {"f": f"B{r}+C{r}+D{r}", "v": r * 7.5},
                })
                for r in range(1, 2001)
            ]
            s_rows_b = list(s_rows_a)
            if s_idx == 3:
                # Hardcode 1 formula and tweak 1 value in a 50,000-cell workbook
                s_rows_b[500] = (501, {
                    1: {"t": "s", "v": "S3-R501"},
                    2: {"v": 501 * 1.5},
                    3: {"v": 501 * 2.5},
                    4: {"v": 501 * 3.5},
                    5: {"v": 501 * 7.5},  # Hardcoded!
                })
                s_rows_b[999] = (1000, {
                    1: {"t": "s", "v": "S3-R1000"},
                    2: {"v": 99999.0},
                    3: {"v": 1000 * 2.5},
                    4: {"v": 1000 * 3.5},
                    5: {"f": "B1000+C1000+D1000", "v": 99999.0 + 6000.0},
                })
            sheets_a[f"Sheet{s_idx}"] = s_rows_a
            sheets_b[f"Sheet{s_idx}"] = s_rows_b

        build_xlsx(large_a, sheets_a)
        build_xlsx(large_b, sheets_b)

        latencies_ms: list[float] = []
        expected_events = {
            ("Sheet3", "FORMULA_HARDCODED", "E501"),
            ("Sheet3", "VALUE_CHANGED", "B1000"),
            ("Sheet3", "VALUE_CHANGED", "E1000"),
        }
        gate_workbook = True
        for _ in range(10):
            t0 = time.perf_counter()
            large_rep = xdiff.diff_workbooks(large_a, large_b)
            latencies_ms.append((time.perf_counter() - t0) * 1000)
            events = large_rep["events"]
            actual = {(e["sheet"], e["kind"], e["coord"]) for e in events}
            gate_workbook &= actual == expected_events and len(events) == len(expected_events)

        latencies_ms.sort()
        p95_ms = latencies_ms[int(0.95 * (len(latencies_ms) - 1))]
        median_ms = statistics.median(latencies_ms)

        print("=== xdiff Stage-4 Objective Evaluator Results ===")
        print(f"1. Formula-Tamper Recall (10 cases):   xdiff={recall_xdiff:.1f}%  | Baseline A (CSV)={recall_csv:.1f}%")
        print(f"2a. Style/String-Shift FPR (10 cases): xdiff={fpr_xdiff_style:.1f}%  | Baseline B (Regex)={fpr_regex_style:.1f}%")
        print(f"2b. Row-Insert Shift FPR (10 cases):   xdiff={fpr_xdiff_insert:.1f}%  | Baseline B (Regex)={fpr_regex_insert:.1f}%")
        print(f"3. 50,000-cell Latency (10 runs):      median={median_ms:.1f} ms | p95={p95_ms:.1f} ms (diffs={large_rep['summary']['total']})")

        gate_1 = recall_xdiff == 100.0
        gate_2 = fpr_xdiff_style == 0.0 and fpr_xdiff_insert < 5.0
        gate_3 = p95_ms < 300.0

        print("\n=== Stop-Loss Gates ===")
        print(f"Gate 1 (Recall == 100%):                {'PASS' if gate_1 else 'FAIL'}")
        print(f"Gate 2 (Style FPR == 0% & Ins < 5%):    {'PASS' if gate_2 else 'FAIL'}")
        print(f"Gate 3 (50k-cell p95 < 300 ms):         {'PASS' if gate_3 else 'FAIL'}")
        print(f"50k-cell expected events:              {'PASS' if gate_workbook else 'FAIL'}")

        return 0 if (gate_1 and gate_2 and gate_3 and gate_workbook) else 1


if __name__ == "__main__":
    raise SystemExit(run_evaluator())
