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
python3 xdiff.py Q4_Budget_v3.xlsx Q4_Budget_v4.xlsx

# Generate standalone offline HTML audit report
python3 xdiff.py old.xlsx new.xlsx --html report.html

# CI / Git gate: fail if an existing formula was hardcoded, modified, or removed
python3 xdiff.py old.xlsx new.xlsx --fail-on-formula-change --json diff.json
```

Formula deletion also includes formulas lost with a removed row or worksheet. Invalid
or incomplete workbooks return exit code 2.

## Verification & Benchmark

```bash
# Run unit tests and seeded correctness cases from the repository root
python3 -m unittest discover -v

# Run objective benchmark vs. CSV diff & 15-line XML regex baselines
python3 benchmark.py
```

The benchmark measures formula hardcoding recall, false positives from style and row
changes, and latency on a 50,000-cell workbook. Timing depends on the host.

## License

MIT
