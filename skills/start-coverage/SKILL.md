---
name: start-coverage
description: Start equity coverage of a US-listed, non-financial, USD-reporting company from its downloaded LSEG workbook. Use when the analyst says "start coverage of <ticker>" or "cover <company>". Refuses banks, insurers, REITs, non-US and non-USD companies.
---

# Start coverage

Pre-read: nothing. Run from the analyst's working folder (the folder that holds `coverage/`).

1. Find the LSEG workbook (`<TICKER>_lseg.xlsx`) the analyst names or that sits in `inputs/<TICKER>/`. Never refresh LSEG or call a data service.
2. Run: `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" start <TICKER> --lseg <path>`
3. If it prints REFUSED, tell the analyst the reasons and stop. No folder is created. Do not offer a workaround (a wrong model is worse than stopping).
4. If it prints "MISSING SOURCE CELL", name the cell(s) to the analyst and stop.
5. If it succeeds, report: company, eligibility, sources hashed, "no agreed view yet", and that `coverage/<TICKER>/COVERAGE.md` lets any new conversation continue. Suggest ingest as next step.

Never write a view, an opinion, or a valuation here. The profile is facts from LSEG cells only.
