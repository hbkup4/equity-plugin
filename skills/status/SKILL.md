---
name: status
description: Show where coverage of a company stands - eligibility, agreed view and assumption versions, pending proposals, valuation results, integrity, next step. Also the first thing to run in a brand-new conversation.
---

# Status

1. Run `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" status <TICKER>` (regenerates `STATUS.md` from the files). With no ticker, list `coverage/*`.
2. In a new conversation, also read `coverage/<TICKER>/COVERAGE.md` and then continue from "Next step"; the analyst should not have to re-explain.
3. Run `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" check <TICKER>`; report any integrity problem plainly.
4. Present pending proposals as unapplied. Do not recommend a trade.
