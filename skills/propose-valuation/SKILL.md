---
name: propose-valuation
description: Propose the full list of DCF and multiples assumptions (growth, margins, D&A, capex, tax, working capital, discount rate inputs, terminal growth, peer include/exclude) for the analyst to agree. Use before valuing a company or when new information suggests changing assumptions. Stops after proposing.
---

# Propose valuation assumptions

Pre-read: `STATUS.md`, `ingest/I-*.md` (guidance and facts), `profile.md`.

1. Run `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" anchors <TICKER>` to see historical growth, margins, tax, D&A, capex, rates and peers straight from source cells.
2. Draft an assumptions JSON:
   - per-year lists of 10 (FY1…FY10): `growth`, `ebit_margin`, `da_pct`, `capex_pct` (fractions of revenue)
   - scalars: `tax_rate`, `nwc_pct_delta_rev`, `erp`, `beta_weight`, `debt_spread`, `terminal_growth`
   - `comps`: `{RIC: "YES"|"NO"}` for every peer in the Comps sheet
   - `rationale`: one string (≥20 chars) per key and for `comps`. Say which source cell or ingested guidance anchors it, or say "judgment". Anything not in the file (e.g. equity risk premium) is labelled analyst judgment.
3. Choose assumptions on the evidence. **Never** choose them to approach the market price, never to make a result land near the multiples, never to hit a target. If a needed source cell is missing, stop and say so.
4. Run: `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" propose <TICKER> --assumptions <file.json>`. The script validates ranges (terminal growth below WACC and risk-free) and creates a pending proposal.
5. **Show the proposal id and the full assumption list to the analyst, then stop.** Do not apply. The only phrase that applies it is exactly `I agree to proposal P-00N`; do not invent softer agreement phrases or suggest that "yes" will do.
