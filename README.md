# xdiff

Offline, zero-dependency Excel (`.xlsx` / `.xlsm`) formula & value semantic diff tool.

`xdiff` parses OOXML (ECMA-376) directly using only Python's standard library (`zipfile`, `xml.etree.ElementTree`, `difflib`) — no Excel installation, no `openpyxl`, no JVM/.NET runtime, and zero network access.

## Key Capabilities

- **Silent Formula-Hardcoding Detection**: Flags cells where a formula (e.g., `=SUM(B2:B13)`) was overwritten with a hardcoded constant — even when the displayed value is identical.
- **Zero Style / Resave / `sharedStrings` Noise**: Decouples `xl/sharedStrings.xml` and ignores fonts, colors, column widths, and harmless resaves.
- **Shift-Invariant Row Alignment**: Canonicalizes relative row references (R1C1-style offsets) inside row fingerprints so inserting or deleting rows in the middle of a sheet does not trigger cascading false positives below.
- **Self-Contained Offline HTML Audit Report**: One command generates a standalone, filterable, print-to-PDF HTML report.
- **CI / Git Gate Ready**: Supports `--fail-on-diff`, `--fail-on-formula-change`, `--tolerance`, and `--json`.

## Quick Start

Requires Python 3.9+ (zero third-party packages).

```bash
# Terminal diff
python3 xdiff.py examples/Q4_Budget_v3.xlsx examples/Q4_Budget_v4.xlsx

# Generate standalone offline HTML audit report
python3 xdiff.py old.xlsx new.xlsx --html report.html

# CI / Git gate: fail if any formula was hardcoded or modified
python3 xdiff.py old.xlsx new.xlsx --fail-on-formula-change --json diff.json
```

## Verification & Benchmark

```bash
# Run unit tests
python3 -m unittest discover -s tests -v

# Run objective benchmark vs. CSV diff & 15-line XML regex baselines
python3 benchmark.py
```

Latest benchmark results (50,000-cell 5-sheet workbook + 30 synthetic edge-case pairs):
- **Formula-Tamper Recall**: `100.0%` (vs. CSV diff baseline: `0.0%`)
- **Style / `sharedStrings`-Shift False Positive Rate**: `0.0%` (vs. XML Regex baseline: `50.0%`)
- **Middle Row-Insertion False Positive Rate**: `0.0%` (vs. XML Regex baseline: `40.0%`)
- **50,000-cell Latency**: `115.5 ms` median / `122.8 ms` p95

## License

MIT
