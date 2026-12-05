# Where this plugin falls short (and what to fix next)

Ordered by how much each gap could move a number. No company is named.

1. **Equity bridge is thin.** Value per share = (EV − [Market EV − market cap]) ÷ LSEG shares_outstanding. There is no diluted share count (treasury method), no separate lease liability, and no tax-receivable-agreement liability. *Fix next:* add required cells (diluted shares, leases, noncontrolling interest, and any tax-receivable agreement) from a second input sheet, and refuse to value if they are absent.
2. **Net working capital is not modelled.** The file gives only total current assets and liabilities, which mix in current debt and leases, so the proposal sets net-working-capital investment to 0% rather than inventing a ratio. *Fix next:* ask for receivables, inventory, and payables.
3. **Basis mismatch risk in the multiples.** Subject EBITDA and EPS are backed out of the Market sheet's own multiples (EV ÷ EV/EBITDA, price ÷ P/E) to match the peers' basis, but the sheet does not say whether that basis is last-twelve-months or fiscal-year, GAAP or adjusted.
4. **Stale balance-sheet inputs.** WACC weights use FY0 total debt from Annual. A later financing or asset sale can leave that debt figure older than the net debt on the Market sheet. Two debt vintages then sit in one model.
5. **Unit ambiguity in LSEG fields.** lseg_wacc is in percent while risk_free_rate is read as a decimal. The model shows the LSEG WACC cell for reference only. Nothing in the file states the unit.
6. **The hand check is a second implementation, not paper arithmetic.** It recomputes the DCF and multiples in Python from the same source cells and assumptions, written before Excel runs. It catches formula, wiring, and date errors in the workbook but would not catch a conceptual error shared by both. *Fix next:* a second independent checker written from the spec alone.
7. **Simplifications in the DCF.** End-of-period discounting, a single tax rate on EBIT, no stock-based-compensation adjustment, Gordon terminal value only (no exit-multiple cross-check except the implied multiple shown).
8. **Ingest relies on the reader.** The script checks that quotes exist and contain the stated number. It cannot check that the reader used the right line. Transcripts and filings need their own test files.
9. **View changes are free text.** The agreed view is an appended markdown history, not structured fields, so a view change cannot be diffed automatically. An ingested fact is not linked to a specific assumption change.
10. **Scope screen is coarse.** It uses GICS sector, country, currency, and exchange text. SIC industry is unused, so a financial company mislabelled with a non-financial GICS sector would pass.
11. **Excel automation is fragile.** It drives desktop Excel via AppleScript on macOS. A banner or a file-access prompt can stall calculation. The script reports a timeout and names the workbook. Windows is unsupported.
12. **Selftest covers refusals, not valuation correctness.** Plumbing is exercised on the supplied workbook. There are no regression tests with known-answer valuations.
13. **Update flow is only partly exercised.** Refusal of an update with no new agreement is tested. A successful update after a second agreement is exercised in the selftest sandbox.
