---
name: ingest
description: Take in new information (earnings release, call transcript, filing) for a covered company, record sourced facts, and draft what it means for the view as a pending proposal. Use when the analyst gives a document to read. The agreed view is never changed by this skill.
---

# Ingest new information

Pre-read: `coverage/<TICKER>/STATUS.md`, `view/thesis.md`, `profile.md`.

1. Read the whole document (use the Read tool; for large HTML the script extracts text, but you must read it).
2. Write a findings JSON in the company's `ingest/` working area (e.g. `ingest/findings-draft.json`, or a scratch path) with:
   - `doc_type`, `period`
   - `facts`: at least 5 objects `{label, value, unit, quote}` — `quote` is copied verbatim from the document (tables: the row text without pipes is fine) and must contain `value`. Do not calculate or round; do not use memory.
   - `read_through`: what this means for the thesis, in plain prose; separate stated facts from your inference.
   - `proposed_changes`: list of `{area, change, why}` — changes you would make to the view, and any implications for valuation assumptions (do not change assumptions here).
   - `watch`: items to monitor.
3. Run: `python3 "${CLAUDE_PLUGIN_ROOT}/scripts/eqa.py" ingest <TICKER> --doc <document> --findings <findings.json>`
4. The script verifies each quote exists in the document and contains its value; it rejects fabricated facts and documents about another company. On rejection, fix the findings (never loosen the check).
5. Report: ingest note id, the new pending proposal id, and state clearly that it is **unapplied** and the agreed view is unchanged. The analyst applies it only by typing exactly `I agree to proposal P-00N`.

Never edit `view/thesis.md` or `valuation/assumptions.agreed.json`.
