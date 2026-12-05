# equity-analyst plugin

Skills: start-coverage · ingest · propose-valuation · agree · value · status. One engine: `scripts/eqa.py` (Python 3 + openpyxl; desktop Excel on macOS for calculation).

Scope: US-listed, non-financial companies reporting in USD, from a downloaded LSEG workbook (Cover, Annual, Market, Comps). No live data. Output per company: `coverage/<TICKER>/` (see its COVERAGE.md).

Core rule: the agreed view and agreed assumptions change only with the exact sentence `I agree to proposal P-00N`.

Self test: `python3 scripts/eqa.py selftest --inputs <folder holding TICK/TICK_lseg.xlsx>`
