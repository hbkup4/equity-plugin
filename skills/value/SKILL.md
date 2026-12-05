---
name: value
description: Value a covered company from agreed assumptions - hand check first, then DCF.xlsx and Multiples.xlsx built from the LSEG cells, calculated in desktop Excel, compared and summarized; also updates the valuation after a new agreement. Never blends DCF and multiples and gives no recommendation.
---

# Value (and update the valuation)

Pre-read: `STATUS.md`. Needs agreed assumptions (`valuation/assumptions.agreed.json`). If none, say so and offer propose-valuation. Do not value from pending proposals.

1. Run: `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" value <TICKER>` (first valuation) or `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" value <TICKER> --update` (later; refuses unless a newer agreement exists).
2. The script, in order: checks integrity hashes; stops on any missing source cell; writes `valuation/handcheck.md` (value per share worked by arithmetic from source cells and agreed assumptions) **before** Excel; builds the two workbooks; calculates both in desktop Excel; compares to the hand check (tolerance $0.005); scans for Excel errors; checks every source cell used against the original file; writes `results.json`, `comparison.md`, STATUS.md.
3. If Excel disagrees with the hand check: STOP. Report both figures. Do not edit the model, the assumptions, or the hand check to make them agree.
4. If Excel shows a Grant Access / Grant File Access prompt (the script times out and says so): stop, name the workbook path, do not click or bypass it.
5. Report from `comparison.md`: DCF value per share, EV/EBITDA and P/E results side by side with the market price, the sensitivity grid, and flags. Do not blend, do not pull a low DCF toward the price, do not recommend.

Update flow: new information → ingest → propose-valuation → the analyst agrees → `value --update`. An update with no new agreement refuses and changes nothing.
