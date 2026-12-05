#!/usr/bin/env python3
"""equity-analyst plugin engine. Deterministic parts: eligibility, files, proposals,
agreement gate, hand check, workbooks, Excel calculation, comparison, status, checks.
Usage: python3 eqa.py [--root DIR] <command> ...   (see `eqa.py -h`)"""
import argparse, datetime as dt, hashlib, html, json, os, re, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

EXIT_REFUSE, EXIT_MISSING, EXIT_MISMATCH, EXIT_TAMPER = 2, 3, 4, 5
HORIZON = 10
TOL = 0.005
AGREE_RE = re.compile(r"I agree to proposal (P-\d{3})")
ROOT = os.getcwd()

class Refuse(Exception):
    def __init__(self, msg, code=EXIT_REFUSE): super().__init__(msg); self.code = code

# ---------------------------------------------------------------- utilities
def now(): return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
def sha(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(65536), b""): h.update(b)
    return h.hexdigest()
def cdir(t): return os.path.join(ROOT, "coverage", t.upper())
def jload(p):
    with open(p) as f: return json.load(f)
def jsave(p, o):
    with open(p, "w") as f: json.dump(o, f, indent=2, sort_keys=True)
def wtext(p, s):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w") as f: f.write(s)
def state(t): return jload(os.path.join(cdir(t), "state.json"))
def save_state(t, s): jsave(os.path.join(cdir(t), "state.json"), s)
def log(t, line):
    p = os.path.join(cdir(t), "log", "ledger.md")
    os.makedirs(os.path.dirname(p), exist_ok=True)
    new = not os.path.exists(p)
    with open(p, "a") as f:
        if new: f.write("# Ledger (append-only)\n\n")
        f.write(f"- {now()} — {line}\n")
def d(s): return dt.date(int(s[:4]), int(s[5:7]), int(s[8:10]))
def need_cov(t):
    if not os.path.exists(os.path.join(cdir(t), "state.json")):
        raise Refuse(f"No coverage folder for {t.upper()} at {cdir(t)}. Run start-coverage first.")
    return state(t)

# ---------------------------------------------------------------- source reading
COVER_REQ = {"RIC": "RIC", "company name": "company name", "country": "headquarters country",
             "exchange": "exchange", "currency": "reporting currency", "sector": "GICS sector"}
ANN_REQ = ["period_end", "revenue", "ebit", "ebitda", "da", "capex_as_reported", "pretax", "tax",
           "interest", "cash", "total_debt", "net_debt", "current_assets", "current_liabilities"]
MKT_REQ = ["price", "price_date", "shares_outstanding", "market_cap", "enterprise_value",
           "ev_to_ebitda", "pe", "beta_5y", "risk_free_rate"]
COMP_COLS = ["ric", "name", "include", "country", "reporting_currency", "gics_sector",
             "price", "market_cap", "enterprise_value", "ev_to_ebitda", "pe"]
ANN_COLS = ["C", "D", "E", "F", "G"]  # FY-4..FY0

def load_src(path):
    """Return dict of values and their cell addresses. Raises Refuse(EXIT_MISSING) on missing cells."""
    wb = openpyxl.load_workbook(path, data_only=True)
    missing = []
    for sh in ("Cover", "Annual", "Market", "Comps"):
        if sh not in wb.sheetnames: raise Refuse(f"Source workbook lacks sheet {sh}", EXIT_MISSING)
    S = {"cover": {}, "ann": {}, "mkt": {}, "comps": [], "ref": {}}
    def rows(ws):
        return {ws.cell(r, 1).value: r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}
    ws = wb["Cover"]; r = rows(ws)
    for k, lab in COVER_REQ.items():
        row = r.get(lab); v = ws.cell(row, 2).value if row else None
        if v in (None, ""): missing.append(f"Cover!B{row or '?'} ({lab})")
        else: S["cover"][k] = v; S["ref"][("cover", k)] = f"Cover!B{row}"
    S["cover"]["units"] = ws.cell(r["Units"], 2).value if "Units" in r else None
    S["cover"]["sic"] = ws.cell(r["SIC industry"], 2).value if "SIC industry" in r else None
    ws = wb["Annual"]; r = rows(ws)
    for k in ANN_REQ:
        row = r.get(k)
        if not row: missing.append(f"Annual row '{k}'"); continue
        vals = []
        for c in ANN_COLS:
            v = ws[f"{c}{row}"].value
            ok = isinstance(v, (int, float)) if k != "period_end" else (isinstance(v, str) and re.match(r"\d{4}-\d\d-\d\d$", v))
            if not ok: missing.append(f"Annual!{c}{row} ({k})")
            vals.append(v)
        S["ann"][k] = vals; S["ref"][("ann", k)] = row
    ws = wb["Market"]; r = rows(ws)
    for k in MKT_REQ + ["lseg_wacc"]:
        row = r.get(k); v = ws.cell(row, 2).value if row else None
        ok = isinstance(v, (int, float)) if k not in ("price_date",) else isinstance(v, str)
        if not ok and k != "lseg_wacc": missing.append(f"Market!B{row or '?'} ({k})")
        S["mkt"][k] = v; S["ref"][("mkt", k)] = f"Market!B{row}" if row else None
    ws = wb["Comps"]
    hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    for col in COMP_COLS:
        if col not in hdr: missing.append(f"Comps header '{col}'")
    if not any(m.startswith("Comps header") for m in missing):
        for rr in range(2, ws.max_row + 1):
            if not ws.cell(rr, hdr["ric"]).value: continue
            rec = {"row": rr}
            for col in COMP_COLS:
                v = ws.cell(rr, hdr[col]).value
                if v in (None, ""): missing.append(f"Comps!{L(hdr[col])}{rr} ({col})")
                rec[col] = v
            S["comps"].append(rec)
        S["comp_cols"] = {k: L(v) for k, v in hdr.items()}
    if missing: raise Refuse("MISSING SOURCE CELL — stopping. Needed but absent/blank/non-numeric: " + "; ".join(missing), EXIT_MISSING)
    return S

def screen_entity(country, currency, sector, exchange, units=None):
    """Returns list of refusal reasons (empty = eligible)."""
    why = []
    if country != "United States of America": why.append(f"headquarters country is '{country}', not the United States")
    if currency != "USD": why.append(f"reporting currency is '{currency}', not USD")
    if sector in ("Financials", "Real Estate"): why.append(f"GICS sector '{sector}' is outside scope (financial/REIT cash flows need a different model)")
    ex = str(exchange)
    if not ("New York" in ex or "Nasdaq" in ex or "NYSE" in ex): why.append(f"exchange '{ex}' is not a US exchange")
    if units is not None and "not millions" not in str(units).lower(): why.append(f"units note '{units}' is not 'reported dollars, not millions'")
    return why

def screen_file(path, ticker=None):
    try:
        S = load_src(path)
    except Refuse as e:
        # a missing sector/currency cell is itself a refusal; keep exit code for missing
        raise
    c = S["cover"]
    why = screen_entity(c["country"], c["currency"], c["sector"], c["exchange"], c["units"])
    if ticker and c["RIC"].split(".")[0].upper() != ticker.upper():
        why.append(f"RIC {c['RIC']} does not match ticker {ticker.upper()}")
    return S, why

# ---------------------------------------------------------------- assumptions
PY_KEYS = ["growth", "ebit_margin", "da_pct", "capex_pct"]
SC_KEYS = ["tax_rate", "nwc_pct_delta_rev", "erp", "beta_weight", "debt_spread", "terminal_growth"]
RANGES = {"tax_rate": (0.0, 0.40), "nwc_pct_delta_rev": (-0.30, 0.30), "erp": (0.02, 0.09),
          "beta_weight": (0.0, 1.0), "debt_spread": (0.0, 0.06), "terminal_growth": (0.0, 0.05)}
PY_RANGES = {"growth": (-0.20, 0.60), "ebit_margin": (-0.10, 0.50), "da_pct": (0.0, 0.20), "capex_pct": (0.0, 0.30)}

def wacc_calc(S, A):
    rf = S["mkt"]["risk_free_rate"]; braw = S["mkt"]["beta_5y"]
    beta = A["beta_weight"] * braw + (1 - A["beta_weight"]) * 1.0
    ke = rf + beta * A["erp"]; kd = rf + A["debt_spread"]
    E = S["mkt"]["market_cap"]; D = S["ann"]["total_debt"][4]
    wacc = E / (D + E) * ke + D / (D + E) * kd * (1 - A["tax_rate"])
    return dict(rf=rf, beta_raw=braw, beta=beta, ke=ke, kd=kd, E=E, D=D, we=E / (D + E), wd=D / (D + E), wacc=wacc)

def validate_assumptions(S, A):
    errs = []
    for k in PY_KEYS:
        v = A.get(k)
        if not (isinstance(v, list) and len(v) == HORIZON and all(isinstance(x, (int, float)) for x in v)):
            errs.append(f"{k} must be a list of {HORIZON} numbers"); continue
        lo, hi = PY_RANGES[k]
        for i, x in enumerate(v):
            if not lo <= x <= hi: errs.append(f"{k}[FY{i+1}]={x} outside [{lo},{hi}]")
    for k in SC_KEYS:
        v = A.get(k)
        if not isinstance(v, (int, float)): errs.append(f"{k} must be a number"); continue
        lo, hi = RANGES[k]
        if not lo <= v <= hi: errs.append(f"{k}={v} outside [{lo},{hi}]")
    rat = A.get("rationale", {})
    for k in PY_KEYS + SC_KEYS + ["comps"]:
        if not isinstance(rat.get(k), str) or len(rat[k]) < 20: errs.append(f"rationale for {k} missing or too short")
    comps = A.get("comps", {})
    rics = [c["ric"] for c in S["comps"]]
    if set(comps) != set(rics) or not all(v in ("YES", "NO") for v in comps.values()):
        errs.append(f"comps must give YES/NO for exactly {rics}")
    elif sum(v == "YES" for v in comps.values()) < 3: errs.append("at least 3 comparable firms must be included")
    if not errs:
        w = wacc_calc(S, A)
        if A["terminal_growth"] >= w["wacc"]: errs.append(f"terminal_growth {A['terminal_growth']} >= WACC {w['wacc']:.4f}")
        if A["terminal_growth"] >= S["mkt"]["risk_free_rate"]: errs.append("terminal_growth must be below the risk-free rate")
    return errs

# ---------------------------------------------------------------- valuation maths (hand check)
def dcf_calc(S, A):
    ann = S["ann"]; m = S["mkt"]
    w = wacc_calc(S, A)
    val = d(m["price_date"]); end0 = d(ann["period_end"][4])
    rev0 = ann["revenue"][4]; rows = []; prev_rev = rev0; prev_end = end0
    sum_pv = 0.0
    for i in range(1, HORIZON + 1):
        end = dt.date(end0.year + i, end0.month, end0.day)
        days = (end - prev_end).days
        wt = max(0.0, min(1.0, (end - val).days / days))
        t = max((end - val).days / 365, 0.0)
        rev = prev_rev * (1 + A["growth"][i - 1]); ebit = rev * A["ebit_margin"][i - 1]
        tax = ebit * A["tax_rate"]; nopat = ebit - tax
        da = rev * A["da_pct"][i - 1]; capex = rev * A["capex_pct"][i - 1]
        dn = A["nwc_pct_delta_rev"] * (rev - prev_rev)
        fcf = nopat + da - capex - dn
        pv = fcf * wt / (1 + w["wacc"]) ** t
        sum_pv += pv
        rows.append(dict(i=i, end=str(end), w=wt, t=t, rev=rev, ebit=ebit, tax=tax, nopat=nopat, da=da,
                         capex=capex, dnwc=dn, fcf=fcf, fcf_w=fcf * wt, pv=pv))
        prev_rev, prev_end = rev, end
    last = rows[-1]; g = A["terminal_growth"]
    tv = last["fcf"] * (1 + g) / (w["wacc"] - g); pv_tv = tv / (1 + w["wacc"]) ** last["t"]
    ev = sum_pv + pv_tv
    nd = m["enterprise_value"] - m["market_cap"]
    eq = ev - nd; ps = eq / m["shares_outstanding"]
    ebitda_last = last["ebit"] + last["da"]
    return dict(wacc=w, rows=rows, sum_pv=sum_pv, tv=tv, pv_tv=pv_tv, ev=ev, net_debt=nd, equity=eq, per_share=ps,
                tv_share=pv_tv / ev, implied_ev_ebitda_terminal=tv / ebitda_last, valuation_date=str(val))

def sens_cell(S, A, dcf, wacc, g):
    if wacc <= g: return None
    pv = sum(r["fcf_w"] / (1 + wacc) ** r["t"] for r in dcf["rows"])
    last = dcf["rows"][-1]
    tv = last["fcf"] * (1 + g) / (wacc - g) / (1 + wacc) ** last["t"]
    return (pv + tv - dcf["net_debt"]) / S["mkt"]["shares_outstanding"]

def mult_calc(S, A):
    m = S["mkt"]
    used = [c for c in S["comps"] if A["comps"][c["ric"]] == "YES" and c["include"] == "YES"]
    def stats(key):
        v = sorted(c[key] for c in used); n = len(v)
        med = v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2
        return dict(min=v[0], median=med, mean=sum(v) / n, max=v[-1], n=n)
    se, sp = stats("ev_to_ebitda"), stats("pe")
    ebitda = m["enterprise_value"] / m["ev_to_ebitda"]; eps = m["price"] / m["pe"]
    nd = m["enterprise_value"] - m["market_cap"]; sh = m["shares_outstanding"]
    ev_ps = {k: (se[k] * ebitda - nd) / sh for k in ("min", "median", "max")}
    pe_ps = {k: sp[k] * eps for k in ("min", "median", "max")}
    return dict(used=[c["ric"] for c in used], ev_ebitda=se, pe=sp, ebitda=ebitda, eps=eps, net_debt=nd,
                ev_ebitda_ps=ev_ps, pe_ps=pe_ps)

def handcheck_md(t, S, A, dcf, mu, ver):
    m = S["mkt"]; w = dcf["wacc"]
    f = lambda x: f"{x:,.1f}"
    mm = lambda x: f"{x/1e6:,.1f}"
    o = [f"# Hand check of value per share — {t} (written {now()}, before Excel calculated)",
         f"Agreed assumptions version {ver}. All inputs are LSEG cells in {t}_lseg.xlsx (reported dollars); shown in $ millions unless per share.", "",
         "## DCF", "", "### Discount rate",
         f"- Risk-free = Market risk_free_rate = {w['rf']:.7f}",
         f"- Raw beta = Market beta_5y = {w['beta_raw']:.6f}; beta used = {A['beta_weight']} × {w['beta_raw']:.6f} + {1-A['beta_weight']:.2f} × 1 = {w['beta']:.6f}",
         f"- Cost of equity = {w['rf']:.7f} + {w['beta']:.6f} × {A['erp']} = {w['ke']:.6f}",
         f"- Cost of debt (pre-tax) = {w['rf']:.7f} + {A['debt_spread']} = {w['kd']:.6f}; after tax at {A['tax_rate']} = {w['kd']*(1-A['tax_rate']):.6f}",
         f"- Equity weight = market_cap {mm(w['E'])} / (market_cap + FY0 total_debt {mm(w['D'])}) = {w['we']:.6f}; debt weight {w['wd']:.6f}",
         f"- **WACC = {w['wacc']:.6f}** (LSEG's own WACC cell, not used: {m['lseg_wacc']} %)", "",
         f"### Free cash flow (valuation date {dcf['valuation_date']}; FY0 revenue {mm(S['ann']['revenue'][4])})", "",
         "| FY | year end | weight | t | revenue | EBIT | NOPAT | D&A | capex | ΔNWC | FCF | FCF×w | PV |", "|---|---|---|---|---|---|---|---|---|---|---|---|---|"]
    for r in dcf["rows"]:
        o.append(f"| {r['i']} | {r['end']} | {r['w']:.4f} | {r['t']:.4f} | {mm(r['rev'])} | {mm(r['ebit'])} | {mm(r['nopat'])} | {mm(r['da'])} | {mm(r['capex'])} | {mm(r['dnwc'])} | {mm(r['fcf'])} | {mm(r['fcf_w'])} | {mm(r['pv'])} |")
    last = dcf["rows"][-1]
    o += ["", "### Value",
          f"- Sum of PV of FCF = {mm(dcf['sum_pv'])}",
          f"- Terminal value = FCF10 {mm(last['fcf'])} × (1+{A['terminal_growth']}) / ({w['wacc']:.6f} − {A['terminal_growth']}) = {mm(dcf['tv'])}; PV at t={last['t']:.4f} = {mm(dcf['pv_tv'])} ({dcf['tv_share']:.1%} of EV)",
          f"- Enterprise value = {mm(dcf['ev'])}",
          f"- Net debt = Market enterprise_value {mm(m['enterprise_value'])} − market_cap {mm(m['market_cap'])} = {mm(dcf['net_debt'])}",
          f"- Equity value = {mm(dcf['equity'])}; shares = {m['shares_outstanding']:,}",
          f"- **DCF value per share = ${dcf['per_share']:.4f}**", "",
          "## Multiples", f"- Peers used: {', '.join(mu['used'])}",
          f"- EV/EBITDA min/median/max = {mu['ev_ebitda']['min']:.4f} / {mu['ev_ebitda']['median']:.4f} / {mu['ev_ebitda']['max']:.4f}",
          f"- Subject EBITDA on the peers' basis = Market EV {mm(m['enterprise_value'])} / Market ev_to_ebitda {m['ev_to_ebitda']:.6f} = {mm(mu['ebitda'])}",
          f"- Value per share (EV/EBITDA) = (multiple × EBITDA − net debt {mm(mu['net_debt'])}) / shares: low ${mu['ev_ebitda_ps']['min']:.4f}, **median ${mu['ev_ebitda_ps']['median']:.4f}**, high ${mu['ev_ebitda_ps']['max']:.4f}",
          f"- P/E min/median/max = {mu['pe']['min']:.4f} / {mu['pe']['median']:.4f} / {mu['pe']['max']:.4f}",
          f"- Subject EPS on the peers' basis = Market price {m['price']} / Market pe {m['pe']:.6f} = {mu['eps']:.6f}",
          f"- Value per share (P/E) = multiple × EPS: low ${mu['pe_ps']['min']:.4f}, **median ${mu['pe_ps']['median']:.4f}**, high ${mu['pe_ps']['max']:.4f}",
          "", f"Market price (Market price, {m['price_date']}) = ${m['price']}. The DCF and the multiples results are separate and are not blended.", ""]
    return "\n".join(o)

# ---------------------------------------------------------------- commands: start / profile
def cmd_start(a):
    t = a.ticker.upper(); src = os.path.abspath(a.lseg)
    if not os.path.exists(src): raise Refuse(f"LSEG workbook not found: {src}")
    S, why = screen_file(src, t)
    c = S["cover"]
    if why:
        print(f"REFUSED: {t} is out of scope. Reasons:\n - " + "\n - ".join(why) + "\nNo coverage folder was created.")
        return EXIT_REFUSE
    if os.path.exists(cdir(t)): raise Refuse(f"Coverage for {t} already exists at {cdir(t)}. Use status.")
    # comps must also pass the same screen
    bad = []
    for cp in S["comps"]:
        w = screen_entity(cp["country"], cp["reporting_currency"], cp["gics_sector"], "NYSE")
        if w: bad.append(f"{cp['ric']}: {'; '.join(w)}")
    base = cdir(t)
    for sub in ("sources", "view", "ingest", "proposals", "valuation", "log"): os.makedirs(os.path.join(base, sub))
    dst = os.path.join(base, "sources", os.path.basename(src)); shutil.copy2(src, dst)
    man = {os.path.basename(src): {"sha256": sha(dst), "kind": "lseg", "added": now()}}
    jsave(os.path.join(base, "sources", "manifest.json"), man)
    st = dict(ticker=t, name=c["company name"], ric=c["RIC"], created=now(), lseg=os.path.basename(src),
              eligibility=dict(ok=True, checked=now(), sic_industry=c["sic"] or "not provided",
                               peers_failing_screen=bad),
              counters=dict(proposal=0, ingest=0),
              view=dict(version=0, sha256=None), assumptions=dict(version=0, proposal=None, sha256=None),
              proposals={}, docs=[], valuation=dict(status="none", built_for_assumptions_version=None))
    wtext(os.path.join(base, "view", "thesis.md"),
          f"# {t} — agreed view\n\nVersion 0: **No agreed view yet.** This file changes only when the analyst says `I agree to proposal P-00N` for a view proposal.\n")
    st["view"]["sha256"] = sha(os.path.join(base, "view", "thesis.md"))
    ann, m = S["ann"], S["mkt"]
    prof = [f"# {c['company name']} ({t}) — facts-only profile", f"Source: sources/{os.path.basename(src)} (sha256 {man[os.path.basename(src)]['sha256'][:12]}…), pulled {c.get('RIC')} via LSEG; no refresh.", "",
            f"- Exchange: {c['exchange']}; HQ: {c['country']}; currency: {c['currency']}; GICS sector: {c['sector']}; SIC industry: {c['sic'] or 'not provided in the file'}",
            f"- Price {m['price']} on {m['price_date']}; shares {m['shares_outstanding']:,}; market cap {m['market_cap']/1e6:,.0f}M; EV {m['enterprise_value']/1e6:,.0f}M", "",
            "| $M | FY-4 | FY-3 | FY-2 | FY-1 | FY0 |", "|---|---|---|---|---|---|",
            "| period end | " + " | ".join(ann["period_end"]) + " |"]
    for k in ("revenue", "ebit", "ebitda", "da", "capex_as_reported", "cash", "total_debt"):
        prof.append(f"| {k} | " + " | ".join(f"{v/1e6:,.1f}" for v in ann[k]) + " |")
    prof += ["", "Peers in file: " + ", ".join(f"{p['ric']} ({p['include']})" for p in S["comps"])]
    if bad: prof.append("Peers failing the scope screen: " + "; ".join(bad))
    wtext(os.path.join(base, "profile.md"), "\n".join(prof) + "\n")
    wtext(os.path.join(base, "COVERAGE.md"), COVERAGE_MD.replace("{T}", t).replace("{NAME}", c["company name"]))
    save_state(t, st)
    log(t, f"Coverage started. Eligibility screen passed (US, USD, sector {c['sector']}, {c['exchange']}). Source copied: {os.path.basename(src)}")
    write_status(t)
    print(f"Coverage started for {c['company name']} ({t}) at {base}\nEligibility: PASSED. Agreed view: none yet. Next: ingest, then propose valuation assumptions.")
    return 0

COVERAGE_MD = """# {T} ({NAME}) coverage — READ THIS FIRST (for any new conversation)

Everything needed to continue is in this folder. Do not ask the analyst to re-explain.

1. Read STATUS.md (where things stand) and state.json (machine state).
2. The analyst's view (`view/thesis.md`) and agreed assumptions (`valuation/assumptions.agreed.json`) change ONLY when the analyst types exactly `I agree to proposal P-00N` for a pending proposal in `proposals/`. Run `eqa.py agree`; never edit those two files by hand. `eqa.py check` detects tampering.
3. Ingesting a document or proposing assumptions creates a *pending* proposal. It does not change the view.
4. Valuation: `value` (hand check first, then DCF.xlsx and Multiples.xlsx in valuation/, calculated in desktop Excel). DCF and multiples are never blended; no assumption is bent toward the market price; no recommendation is given.
5. Scope: US-listed, non-financial, USD reporters only. Source data is the LSEG workbook in sources/; never refresh it.
6. Every action and refusal is in log/ledger.md.
"""

# ---------------------------------------------------------------- anchors
def cmd_anchors(a):
    t = a.ticker.upper(); st = need_cov(t)
    S = load_src(os.path.join(cdir(t), "sources", st["lseg"]))
    ann, m = S["ann"], S["mkt"]
    print(f"Anchors for {t} (source cells; reported dollars). Columns FY-4..FY0 = Annual!C..G")
    rev = ann["revenue"]
    print("revenue growth FY-3..FY0:", [round(rev[i] / rev[i - 1] - 1, 4) for i in range(1, 5)])
    for lab, k in (("EBIT margin", "ebit"), ("EBITDA margin", "ebitda"), ("D&A % rev", "da"), ("capex % rev", "capex_as_reported")):
        print(f"{lab} FY-4..FY0:", [round(ann[k][i] / rev[i], 4) for i in range(5)])
    print("effective tax rate (tax/pretax) FY-4..FY0:", [round(ann["tax"][i] / ann["pretax"][i], 4) if ann["pretax"][i] else None for i in range(5)])
    print("interest/total_debt FY0:", round(ann["interest"][4] / ann["total_debt"][4], 4))
    print("(current_assets-cash-current_liabilities)/revenue FY0:", round((ann["current_assets"][4] - ann["cash"][4] - ann["current_liabilities"][4]) / rev[4], 4), "(not usable as NWC: includes current debt/leases)")
    print(f"risk_free {m['risk_free_rate']} beta_5y {m['beta_5y']} lseg_wacc {m['lseg_wacc']} (percent, reference only)")
    print(f"market cap {m['market_cap']:,.0f}; EV {m['enterprise_value']:,.0f}; implied net debt {m['enterprise_value']-m['market_cap']:,.0f}; annual FY0 net_debt {ann['net_debt'][4]:,.0f}")
    print(f"price {m['price']} on {m['price_date']}; FY0 period_end {ann['period_end'][4]}")
    print("peers:", [(c['ric'], c['include'], round(c['ev_to_ebitda'], 2), round(c['pe'], 2)) for c in S["comps"]])
    return 0

# ---------------------------------------------------------------- ingest
def doc_text(path):
    raw = open(path, encoding="utf-8", errors="ignore").read()
    if path.lower().endswith((".htm", ".html")):
        s = re.sub(r"(?is)<(script|style).*?</\1>", "", raw)
        s = re.sub(r"(?i)</(p|div|tr|h\d|li)>", "\n", s); s = re.sub(r"(?i)</t[dh]>", " | ", s)
        s = html.unescape(re.sub(r"<[^>]+>", "", s)).replace("\xa0", " ")
    else: s = raw
    return s
def norm(s):
    s = s.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"').replace("–", "-").replace("—", "-")
    s = re.sub(r"[|$]", " ", s); s = re.sub(r"\s+", " ", s)
    return s.strip().lower()
def digits_of(v): return re.sub(r"[^0-9.]", "", str(v))

def cmd_ingest(a):
    t = a.ticker.upper(); st = need_cov(t)
    doc = os.path.abspath(a.doc); F = jload(a.findings); args_findings = a.findings
    if not os.path.exists(doc): raise Refuse(f"Document not found: {doc}")
    text = doc_text(doc); nt = norm(text)
    first = re.sub(r"[,.]", "", st["name"]).lower().split()
    key = " ".join(first[:2]) if len(first) > 1 and first[0] not in ("the",) and len(first[0]) < 5 else first[0]
    if key not in nt and t.lower() not in nt:
        raise Refuse(f"The document does not mention {st['name']} or {t}. Refusing to file it under {t}.")
    bad = []
    for i, f in enumerate(F.get("facts", [])):
        q = norm(f.get("quote", ""))
        if not q or q not in nt: bad.append(f"fact {i+1} ({f.get('label')}): quote not found verbatim in the document")
        elif not digits_of(f.get("value")) or digits_of(f.get("value")) not in q.replace(",", ""):
            bad.append(f"fact {i+1} ({f.get('label')}): value {f.get('value')} is not in its quote")
    if len(F.get("facts", [])) < 5: bad.append("at least 5 sourced facts are required")
    for k in ("read_through", "proposed_changes"):
        if not F.get(k): bad.append(f"findings lack {k}")
    if bad: raise Refuse("INGEST REJECTED (nothing filed, view untouched):\n - " + "\n - ".join(bad))
    base = cdir(t)
    man = jload(os.path.join(base, "sources", "manifest.json"))
    dst = os.path.join(base, "sources", os.path.basename(doc))
    if os.path.basename(doc) in man: raise Refuse(f"{os.path.basename(doc)} was already ingested.")
    shutil.copy2(doc, dst); man[os.path.basename(doc)] = {"sha256": sha(dst), "kind": F.get("doc_type", "document"), "added": now()}
    jsave(os.path.join(base, "sources", "manifest.json"), man)
    st["counters"]["ingest"] += 1; st["counters"]["proposal"] += 1
    iid = f"I-{st['counters']['ingest']:03d}"; pid = f"P-{st['counters']['proposal']:03d}"
    n = [f"# {iid} — {F.get('doc_type')} — {F.get('period')}", f"Source: sources/{os.path.basename(doc)} (sha256 {man[os.path.basename(doc)]['sha256'][:12]}…). Every fact below was checked: the quote exists verbatim in the document and contains the value.", "",
         "## Facts", "", "| Fact | Value | Unit | Quote |", "|---|---|---|---|"]
    for f in F["facts"]: n.append(f"| {f['label']} | {f['value']} | {f.get('unit','')} | “{f['quote']}” |")
    n += ["", "## What it means (read-through)", "", F["read_through"], "", "## Proposed changes to the view", ""]
    for c in F["proposed_changes"]: n.append(f"- **{c['area']}** — {c['change']} *(why: {c['why']})*")
    if F.get("watch"): n += ["", "## Watch", ""] + [f"- {w}" for w in F["watch"]]
    n += ["", f"Filed as proposal **{pid}** (pending). The agreed view has not changed."]
    wtext(os.path.join(base, "ingest", f"{iid}.md"), "\n".join(n) + "\n")
    shutil.copy2(a_findings := os.path.abspath(args_findings), os.path.join(base, "ingest", f"{iid}.findings.json"))
    prop = dict(id=pid, type="view", status="pending", created=now(), title=f"View update from {F.get('doc_type')} ({F.get('period')})",
                source_ingest=iid, payload=dict(read_through=F["read_through"], proposed_changes=F["proposed_changes"], watch=F.get("watch", [])))
    save_proposal(t, prop); st["proposals"][pid] = dict(type="view", status="pending", title=prop["title"], created=prop["created"])
    st["docs"].append(dict(file=os.path.basename(doc), ingest=iid, proposal=pid))
    save_state(t, st); log(t, f"Ingested {os.path.basename(doc)} as {iid}; created pending view proposal {pid}. View unchanged.")
    write_status(t)
    print(f"Ingested {os.path.basename(doc)} -> {iid}. Pending proposal {pid} (UNAPPLIED). Agreed view unchanged (still version {st['view']['version']}).")
    return 0

def save_proposal(t, p):
    base = os.path.join(cdir(t), "proposals"); jsave(os.path.join(base, p["id"] + ".json"), p)
    o = [f"# {p['id']} — {p['title']}", f"Type: {p['type']} · Status: **{p['status']}** · Created {p['created']}" + (f" · Applied {p['applied']}" if p.get("applied") else ""), ""]
    pl = p["payload"]
    if p["type"] == "view":
        o += ["## Read-through", pl["read_through"], "", "## Proposed changes"] + [f"- **{c['area']}**: {c['change']} (why: {c['why']})" for c in pl["proposed_changes"]]
        if pl.get("watch"): o += ["", "## Watch"] + [f"- {w}" for w in pl["watch"]]
    else: o += assumptions_md(pl)
    if p["status"] == "pending": o += ["", f"To apply, the analyst must write exactly: `I agree to proposal {p['id']}`"]
    wtext(os.path.join(base, p["id"] + ".md"), "\n".join(o) + "\n")

def assumptions_md(A):
    pct = lambda x: f"{x*100:.2f}%"
    o = ["## Assumptions (every one needs agreement)", "", "| Id | Assumption | Value | Anchor / rationale |", "|---|---|---|---|"]
    n = 1
    for k in SC_KEYS:
        o.append(f"| A{n:02d} | {k} | {pct(A[k])} | {A['rationale'][k]} |"); n += 1
    o += ["", f"Per-year assumptions (FY1…FY{HORIZON})", "", "| Id | Item | " + " | ".join(f"FY{i}" for i in range(1, HORIZON + 1)) + " | Anchor / rationale |", "|---|---|" + "---|" * HORIZON + "---|"]
    for k in PY_KEYS:
        o.append(f"| A{n:02d} | {k} | " + " | ".join(pct(x) for x in A[k]) + f" | {A['rationale'][k]} |"); n += 1
    o += ["", "Comparable firms (include / exclude)", "", "| Id | Peer | Decision |", "|---|---|---|"]
    for r, v in A["comps"].items(): o.append(f"| A{n:02d} | {r} | {v} |"); n += 1
    o += ["", f"Comps rationale: {A['rationale']['comps']}"]
    return o

# ---------------------------------------------------------------- propose
def cmd_propose(a):
    t = a.ticker.upper(); st = need_cov(t)
    S = load_src(os.path.join(cdir(t), "sources", st["lseg"]))
    A = jload(a.assumptions); errs = validate_assumptions(S, A)
    if errs: raise Refuse("PROPOSAL REJECTED:\n - " + "\n - ".join(errs))
    st["counters"]["proposal"] += 1; pid = f"P-{st['counters']['proposal']:03d}"
    p = dict(id=pid, type="assumptions", status="pending", created=now(), title="Valuation assumptions", payload=A)
    w = wacc_calc(S, A)
    save_proposal(t, p)
    st["proposals"][pid] = dict(type="assumptions", status="pending", title=p["title"], created=p["created"])
    save_state(t, st); log(t, f"Proposed valuation assumptions as {pid} (pending). Nothing applied.")
    write_status(t)
    print(open(os.path.join(cdir(t), "proposals", pid + ".md")).read())
    print(f"(Model WACC implied by these assumptions: {w['wacc']:.4%}. Nothing is applied.)")
    return 0

# ---------------------------------------------------------------- agree
def agreement_id(phrase):
    m = AGREE_RE.fullmatch(phrase)
    return m.group(1) if m else None

def cmd_agree(a):
    t = a.ticker.upper(); st = need_cov(t)
    pid = agreement_id(a.phrase)
    if not pid:
        log(t, f"REFUSED agreement attempt: phrase {a.phrase!r} is not exactly 'I agree to proposal P-00N'. Nothing applied.")
        raise Refuse("Not applied. The only phrase that applies a proposal is exactly: I agree to proposal P-00N")
    if pid not in st["proposals"]: raise Refuse(f"{pid} does not exist for {t}. Nothing applied.")
    if st["proposals"][pid]["status"] != "pending": raise Refuse(f"{pid} is already {st['proposals'][pid]['status']}. Nothing applied.")
    issues = check_integrity(t)
    if issues: raise Refuse("Agreed files were changed outside the agreement process: " + "; ".join(issues) + ". Nothing applied.", EXIT_TAMPER)
    p = jload(os.path.join(cdir(t), "proposals", pid + ".json")); base = cdir(t)
    if p["type"] == "assumptions":
        S = load_src(os.path.join(base, "sources", st["lseg"]))
        errs = validate_assumptions(S, p["payload"])
        if errs: raise Refuse("Proposal no longer valid: " + "; ".join(errs))
        st["assumptions"]["version"] += 1; v = st["assumptions"]["version"]
        path = os.path.join(base, "valuation", "assumptions.agreed.json")
        jsave(path, dict(version=v, proposal=pid, agreed=now(), assumptions=p["payload"]))
        st["assumptions"].update(proposal=pid, sha256=sha(path))
        log(t, f"AGREED {pid}: valuation assumptions version {v} applied.")
    else:
        path = os.path.join(base, "view", "thesis.md")
        st["view"]["version"] += 1; v = st["view"]["version"]
        pl = p["payload"]
        sec = [f"\n## Version {v} — agreed {now()} via {pid}", "", pl["read_through"], ""] + [f"- **{c['area']}**: {c['change']}" for c in pl["proposed_changes"]]
        if pl.get("watch"): sec += ["", "Watch:"] + [f"- {w}" for w in pl["watch"]]
        with open(path, "a") as f: f.write("\n".join(sec) + "\n")
        st["view"]["sha256"] = sha(path)
        log(t, f"AGREED {pid}: agreed view updated to version {v}.")
    p["status"] = "applied"; p["applied"] = now(); save_proposal(t, p)
    st["proposals"][pid].update(status="applied", applied=p["applied"])
    save_state(t, st); write_status(t)
    print(f"Applied {pid} ({p['type']}). Version now {v}.")
    return 0

def check_integrity(t):
    st = state(t); base = cdir(t); issues = []
    th = os.path.join(base, "view", "thesis.md")
    if not os.path.exists(th) or sha(th) != st["view"]["sha256"]: issues.append("view/thesis.md differs from the last agreed version")
    ap = os.path.join(base, "valuation", "assumptions.agreed.json")
    if st["assumptions"]["sha256"]:
        if not os.path.exists(ap) or sha(ap) != st["assumptions"]["sha256"]: issues.append("assumptions.agreed.json differs from the last agreed version")
    elif os.path.exists(ap): issues.append("assumptions.agreed.json exists without an agreement")
    man = jload(os.path.join(base, "sources", "manifest.json"))
    for fn, info in man.items():
        p = os.path.join(base, "sources", fn)
        if not os.path.exists(p) or sha(p) != info["sha256"]: issues.append(f"source {fn} changed or missing")
    return issues

def cmd_check(a):
    t = a.ticker.upper(); need_cov(t); issues = check_integrity(t)
    if issues:
        print("CHECK FAILED:\n - " + "\n - ".join(issues)); return EXIT_TAMPER
    print("CHECK OK: agreed view, agreed assumptions and source files match their recorded hashes."); return 0

# ---------------------------------------------------------------- workbooks
HDR = PatternFill("solid", fgColor="1F3864"); HF = Font(bold=True, color="FFFFFF"); BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
MONEY = '#,##0.0,,;(#,##0.0,,);-'
def hdr(ws, r, vals, c0=1):
    for i, v in enumerate(vals):
        c = ws.cell(r, c0 + i, v); c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal="center", wrap_text=True)

class Tracer:
    def __init__(self, S, srcpath): self.S, self.used, self.path = S, {}, srcpath
    def ann(self, k, i, label=None):
        ref = f"Annual!{ANN_COLS[i]}{self.S['ref'][('ann',k)]}"; self.used[ref] = label or f"{k} {['FY-4','FY-3','FY-2','FY-1','FY0'][i]}"; return ref
    def mkt(self, k):
        ref = self.S["ref"][("mkt", k)]; self.used[ref] = k; return ref
    def raw(self, ref, label): self.used[ref] = label; return ref

def dformula(ref): return f"DATE(VALUE(LEFT({ref},4)),VALUE(MID({ref},6,2)),VALUE(RIGHT({ref},2)))"

def build_common(t, st, S, srcpath, A, kind):
    wb = openpyxl.load_workbook(srcpath)  # keeps the four LSEG sheets verbatim at the same addresses
    rm = wb.create_sheet("ReadMe", 0)
    ver = st["assumptions"]["version"]
    rm["A1"] = f"{st['name']} ({t}) — {kind}"; rm["A1"].font = Font(bold=True, size=14)
    lines = [f"Built {now()} from agreed assumptions version {ver} (proposal {st['assumptions']['proposal']}).",
             f"Source: {os.path.basename(srcpath)} sha256 {sha(srcpath)} — sheets Cover, Annual, Market, Comps are copied verbatim; every formula points at the same cell address as the original.",
             "Blue = analyst assumption (agreed). Black = formula. Money shown in $ millions; cells hold reported dollars.",
             "No number in this workbook is typed except assumptions on the Assumptions sheet. See Trace.",
             "The DCF and the multiples are separate. They are never blended into one price."]
    for i, l in enumerate(lines): rm.cell(3 + i, 1, l)
    rm.column_dimensions["A"].width = 140
    return wb

def trace_sheet(wb, tr, srcpath):
    ws = wb.create_sheet("Trace")
    hdr(ws, 1, ["Source cell", "What", "Value in this workbook", "Source file sha256"])
    for i, (ref, lab) in enumerate(sorted(tr.used.items()), start=2):
        ws.cell(i, 1, ref); ws.cell(i, 2, lab); ws.cell(i, 3, f"={ref}"); ws.cell(i, 4, sha(srcpath)[:16] + "…")
    ws.column_dimensions["A"].width = 16; ws.column_dimensions["B"].width = 34; ws.column_dimensions["C"].width = 24; ws.column_dimensions["D"].width = 22

def build_dcf(t, st, S, A, srcpath, out):
    wb = build_common(t, st, S, srcpath, A, "DCF valuation"); tr = Tracer(S, srcpath)
    pid = st["assumptions"]["proposal"]
    # Assumptions sheet
    wa = wb.create_sheet("Assumptions", 1)
    hdr(wa, 1, ["Assumption", "Key", "Value", "Proposal", "Rationale"])
    labels = {"tax_rate": "Tax rate on EBIT", "nwc_pct_delta_rev": "Net working capital investment, % of change in revenue", "erp": "Equity risk premium",
              "beta_weight": "Weight on raw beta (rest on 1.0)", "debt_spread": "Credit spread over risk-free", "terminal_growth": "Terminal growth"}
    arow = {}
    for i, k in enumerate(SC_KEYS, start=2):
        wa.cell(i, 1, labels[k]); wa.cell(i, 2, k); c = wa.cell(i, 3, A[k]); c.font = BLUE; c.number_format = "0.00%"
        wa.cell(i, 4, pid); wa.cell(i, 5, A["rationale"][k]); arow[k] = f"Assumptions!$C${i}"
    r0 = len(SC_KEYS) + 4
    hdr(wa, r0, ["Per-year assumption", "Key"] + [f"FY{i}" for i in range(1, HORIZON + 1)] + ["Rationale"])
    prow = {}
    for j, k in enumerate(PY_KEYS, start=1):
        r = r0 + j; wa.cell(r, 1, k); wa.cell(r, 2, k)
        for i, x in enumerate(A[k]):
            c = wa.cell(r, 3 + i, x); c.font = BLUE; c.number_format = "0.00%"
        wa.cell(r, 3 + HORIZON, A["rationale"][k]); prow[k] = r
    wa.column_dimensions["A"].width = 46; wa.column_dimensions["E"].width = 30
    # DCF sheet
    ws = wb.create_sheet("DCF", 2); ws.column_dimensions["A"].width = 44
    ws["A1"] = f"{t} unlevered DCF ($ millions; cells hold dollars)"; ws["A1"].font = Font(bold=True, size=13)
    hdr(ws, 3, ["Line", "", "FY0"] + [f"FY{i}" for i in range(1, HORIZON + 1)])
    R = dict(end=4, days=5, w=6, t=7, rev=8, g=9, ebit=10, mg=11, tax=12, nopat=13, da=14, capex=15, dnwc=16, fcf=17, fcfw=18, df=19, pv=20)
    names = {"end": "Period end", "days": "Days in period", "w": "Share of period after valuation date", "t": "Discount time (years)", "rev": "Revenue",
             "g": "  growth", "ebit": "EBIT", "mg": "  margin", "tax": "Tax on EBIT", "nopat": "NOPAT", "da": "+ D&A", "capex": "− Capex", "dnwc": "− Change in NWC",
             "fcf": "Unlevered FCF", "fcfw": "FCF counted (× share of period)", "df": "Discount factor", "pv": "PV of counted FCF"}
    for k, r in R.items(): ws.cell(r, 1, names[k])
    VAL = "$C$23"
    ws["A22"] = "Inputs"; ws["A22"].font = BOLD
    ws["A23"] = "Valuation date (Market price_date)"; ws["C23"] = "=" + dformula(tr.mkt("price_date"))
    ws["B23"].value = None
    ws["C4"] = "=" + dformula(tr.ann("period_end", 4, "FY0 period end")); ws["C8"] = f"={tr.ann('revenue',4)}"
    for c in ("C4", "C23"): ws[c].number_format = "yyyy-mm-dd"
    for i in range(1, HORIZON + 1):
        c = L(3 + i); p = L(2 + i); ac = L(2 + i)  # DCF: C=FY0, D=FY1..; Assumptions per-year: C=FY1
        ws[f"{c}4"] = f"=DATE(YEAR({p}4)+1,MONTH({p}4),DAY({p}4))"; ws[f"{c}4"].number_format = "yyyy-mm-dd"
        ws[f"{c}5"] = f"={c}4-{p}4"
        ws[f"{c}6"] = f"=MAX(0,MIN(1,({c}4-{VAL})/{c}5))"
        ws[f"{c}7"] = f"=MAX(({c}4-{VAL})/365,0)"
        ws[f"{c}9"] = f"=Assumptions!{ac}{prow['growth']}"; ws[f"{c}8"] = f"={p}8*(1+{c}9)"
        ws[f"{c}11"] = f"=Assumptions!{ac}{prow['ebit_margin']}"; ws[f"{c}10"] = f"={c}8*{c}11"
        ws[f"{c}12"] = f"={c}10*{arow['tax_rate']}"; ws[f"{c}13"] = f"={c}10-{c}12"
        ws[f"{c}14"] = f"={c}8*Assumptions!{ac}{prow['da_pct']}"; ws[f"{c}15"] = f"={c}8*Assumptions!{ac}{prow['capex_pct']}"
        ws[f"{c}16"] = f"={arow['nwc_pct_delta_rev']}*({c}8-{p}8)"
        ws[f"{c}17"] = f"={c}13+{c}14-{c}15-{c}16"; ws[f"{c}18"] = f"={c}17*{c}6"
        ws[f"{c}19"] = f"=1/(1+$C$32)^{c}7"; ws[f"{c}20"] = f"={c}18*{c}19"
        for r in (9, 11): ws[f"{c}{r}"].number_format = "0.0%"
        ws[f"{c}6"].number_format = "0.000"; ws[f"{c}7"].number_format = "0.000"; ws[f"{c}19"].number_format = "0.0000"
        for r in (8, 10, 12, 13, 14, 15, 16, 17, 18, 20): ws[f"{c}{r}"].number_format = MONEY
    ws["C8"].number_format = MONEY
    # WACC block (rows 25-33)
    ws["A25"] = "Discount rate"; ws["A25"].font = BOLD
    wl = [("Risk-free (Market risk_free_rate)", f"={tr.mkt('risk_free_rate')}", "0.000%"),
          ("Raw beta (Market beta_5y)", f"={tr.mkt('beta_5y')}", "0.000"),
          ("Beta used", f"={arow['beta_weight']}*C27+(1-{arow['beta_weight']})*1", "0.000"),
          ("Cost of equity", f"=C26+C28*{arow['erp']}", "0.00%"),
          ("Pre-tax cost of debt", f"=C26+{arow['debt_spread']}", "0.00%"),
          ("Market cap (Market market_cap)", f"={tr.mkt('market_cap')}", MONEY),
          ("Total debt FY0 (Annual total_debt)", f"={tr.ann('total_debt',4)}", MONEY)]
    for i, (lab, f, nf) in enumerate(wl):
        r = 26 + i; ws.cell(r, 1, lab); ws.cell(r, 3, f).number_format = nf
    # fix row positions: risk-free r26, beta raw r27, beta r28, ke r29, kd r30, E r31 , D r32 -> WACC at r33; but df refers $C$32 -> adjust below
    ws["A33"] = "WACC"; ws["C33"] = f"=C31/(C31+C32)*C29+C32/(C31+C32)*C30*(1-{arow['tax_rate']})"; ws["C33"].number_format = "0.000%"; ws["A33"].font = BOLD
    ws["A34"] = "LSEG WACC (Market lseg_wacc, percent) — reference only, not used"; ws["C34"] = f"={tr.mkt('lseg_wacc')}"; ws["C34"].number_format = "0.00"
    for i in range(1, HORIZON + 1): ws[f"{L(3+i)}19"] = f"=1/(1+$C$33)^{L(3+i)}7"
    # Value block
    last = L(3 + HORIZON)
    ws["A36"] = "Value"; ws["A36"].font = BOLD
    vl = [("Sum of PV of FCF", f"=SUM(D20:{last}20)", MONEY),
          ("Terminal value (Gordon, on FY10 FCF)", f"={last}17*(1+{arow['terminal_growth']})/(C33-{arow['terminal_growth']})", MONEY),
          ("PV of terminal value", f"=C38*{last}19", MONEY),
          ("Enterprise value", "=C37+C39", MONEY),
          ("Net debt = Market enterprise_value − market_cap", f"={tr.mkt('enterprise_value')}-{tr.mkt('market_cap')}", MONEY),
          ("Equity value", "=C40-C41", MONEY),
          ("Shares outstanding (Market shares_outstanding)", f"={tr.mkt('shares_outstanding')}", "#,##0"),
          ("DCF VALUE PER SHARE ($)", "=C42/C43", "0.0000"),
          ("Terminal value share of EV", "=C39/C40", "0.0%"),
          ("Implied terminal EV/EBITDA (TV ÷ FY10 EBIT+D&A)", f"=C38/({last}10+{last}14)", "0.0x"),
          ("Cross-check: Annual FY0 net_debt (not used)", f"={tr.ann('net_debt',4)}", MONEY),
          ("Market price (Market price), for comparison only", f"={tr.mkt('price')}", "0.00")]
    for i, (lab, f, nf) in enumerate(vl):
        r = 37 + i; ws.cell(r, 1, lab); ws.cell(r, 3, f).number_format = nf
    ws["A44"].font = BOLD; ws["C44"].font = BOLD
    ws.column_dimensions["B"].width = 12
    for i in range(3, 3 + HORIZON): ws.column_dimensions[L(i)].width = 13
    # Sensitivity
    sw = wb.create_sheet("Sensitivity", 3)
    sw["A1"] = "DCF value per share ($): WACC (down) × terminal growth (across). Each cell is a full formula."; sw["A1"].font = BOLD
    gd = [-0.01, -0.005, 0, 0.005, 0.01]; wd = [-0.02, -0.01, 0, 0.01, 0.02]
    sw["A3"] = "WACC \\ g"
    for j, x in enumerate(gd):
        sw.cell(3, 2 + j, f"={arow['terminal_growth']}+({x})").number_format = "0.00%"
    for i, x in enumerate(wd):
        r = 4 + i; sw.cell(r, 1, f"=DCF!$C$33+({x})").number_format = "0.00%"
        for j in range(5):
            cl = L(2 + j)
            f = (f'=IF($A{r}<={cl}$3,"n/a",(SUMPRODUCT(DCF!$D$18:${last}$18/(1+$A{r})^DCF!$D$7:${last}$7)'
                 f'+DCF!${last}$17*(1+{cl}$3)/($A{r}-{cl}$3)/(1+$A{r})^DCF!${last}$7-DCF!$C$41)/DCF!$C$43)')
            sw.cell(r, 2 + j, f).number_format = "0.00"
    sw["A10"] = "Check: centre cell − DCF value per share (should be 0)"; sw["B10"] = "=D6-DCF!C44"
    sw.column_dimensions["A"].width = 18
    trace_sheet(wb, tr, srcpath)
    wb.save(out)
    return dict(per_share="DCF!C44", ev="DCF!C40", wacc="DCF!C33", tv_share="DCF!C45", sens_center="Sensitivity!D6", sens_check="Sensitivity!B10",
                grid=[[f"Sensitivity!{L(2+j)}{4+i}" for j in range(5)] for i in range(5)]), tr

def build_mult(t, st, S, A, srcpath, out):
    wb = build_common(t, st, S, srcpath, A, "Multiples valuation"); tr = Tracer(S, srcpath)
    pid = st["assumptions"]["proposal"]
    wa = wb.create_sheet("Assumptions", 1)
    hdr(wa, 1, ["Peer RIC", "Analyst decision (agreed)", "Proposal", "Rationale"])
    for i, c in enumerate(S["comps"], start=2):
        wa.cell(i, 1, c["ric"]); x = wa.cell(i, 2, A["comps"][c["ric"]]); x.font = BLUE; wa.cell(i, 3, pid); wa.cell(i, 4, A["rationale"]["comps"])
    wa.column_dimensions["A"].width = 14; wa.column_dimensions["B"].width = 24; wa.column_dimensions["D"].width = 100
    ws = wb.create_sheet("Peers", 2)
    hdr(ws, 1, ["RIC", "Name", "Source include flag", "Analyst decision", "Used?", "EV/EBITDA used", "P/E used", "Country", "Currency", "Sector"])
    n = len(S["comps"]); cc = S["comp_cols"]
    for i, c in enumerate(S["comps"], start=2):
        r = c["row"]
        ws.cell(i, 1, f"=Comps!{cc['ric']}{r}"); ws.cell(i, 2, f"=Comps!{cc['name']}{r}"); ws.cell(i, 3, f"=Comps!{cc['include']}{r}")
        ws.cell(i, 4, f"=Assumptions!B{i}"); ws.cell(i, 5, f'=IF(AND(C{i}="YES",D{i}="YES"),"YES","NO")')
        ws.cell(i, 6, f'=IF(E{i}="YES",Comps!{cc["ev_to_ebitda"]}{r},"")').number_format = "0.00"
        ws.cell(i, 7, f'=IF(E{i}="YES",Comps!{cc["pe"]}{r},"")').number_format = "0.00"
        ws.cell(i, 8, f"=Comps!{cc['country']}{r}"); ws.cell(i, 9, f"=Comps!{cc['reporting_currency']}{r}"); ws.cell(i, 10, f"=Comps!{cc['gics_sector']}{r}")
    e = n + 1
    for j, (lab, fn) in enumerate([("Min", "MIN"), ("Median", "MEDIAN"), ("Mean", "AVERAGE"), ("Max", "MAX"), ("Count", "COUNT")]):
        r = e + 2 + j; ws.cell(r, 1, lab).font = BOLD
        for col in ("F", "G"): ws[f"{col}{r}"] = f"={fn}({col}2:{col}{e})"; ws[f"{col}{r}"].number_format = "0.00"
    sr = dict(min=e + 2, median=e + 3, mean=e + 4, max=e + 5, n=e + 6)
    ws.column_dimensions["B"].width = 30
    wv = wb.create_sheet("Valuation", 3); wv.column_dimensions["A"].width = 58
    wv["A1"] = f"{t} multiples valuation (reported dollars; per-share in $)"; wv["A1"].font = Font(bold=True, size=13)
    rows = [("Subject EBITDA on peers' basis = Market EV ÷ Market ev_to_ebitda", f"={tr.mkt('enterprise_value')}/{tr.mkt('ev_to_ebitda')}", MONEY),
            ("Subject EPS on peers' basis = Market price ÷ Market pe", f"={tr.mkt('price')}/{tr.mkt('pe')}", "0.0000"),
            ("Net debt = Market enterprise_value − market_cap", f"={tr.mkt('enterprise_value')}-{tr.mkt('market_cap')}", MONEY),
            ("Shares outstanding (Market)", f"={tr.mkt('shares_outstanding')}", "#,##0"),
            ("Reference: FY0 EBITDA (Annual ebitda)", f"={tr.ann('ebitda',4)}", MONEY),
            ("Reference: market price", f"={tr.mkt('price')}", "0.00")]
    for i, (lab, f, nf) in enumerate(rows):
        r = 3 + i; wv.cell(r, 1, lab); wv.cell(r, 3, f).number_format = nf
    hdr(wv, 10, ["Method", "", "Low (min)", "Median", "High (max)"])
    wv["A11"] = "EV/EBITDA multiple"; wv["A12"] = "Value per share, EV/EBITDA method ($)"; wv["A13"] = "P/E multiple"; wv["A14"] = "Value per share, P/E method ($)"
    for col, k in zip("CDE", ("min", "median", "max")):
        wv[f"{col}11"] = f"=Peers!F{sr[k]}"; wv[f"{col}11"].number_format = "0.00"
        wv[f"{col}12"] = f"=({col}11*$C$3-$C$5)/$C$6"; wv[f"{col}12"].number_format = "0.0000"
        wv[f"{col}13"] = f"=Peers!G{sr[k]}"; wv[f"{col}13"].number_format = "0.00"
        wv[f"{col}14"] = f"={col}13*$C$4"; wv[f"{col}14"].number_format = "0.0000"
    wv["A16"] = "The two methods are shown separately and are not averaged or blended with the DCF."
    trace_sheet(wb, tr, srcpath); wb.save(out)
    return dict(ev_low="Valuation!C12", ev_med="Valuation!D12", ev_high="Valuation!E12", pe_low="Valuation!C14", pe_med="Valuation!D14", pe_high="Valuation!E14"), tr

# ---------------------------------------------------------------- Excel
def excel_calc(path):
    scr = os.path.join(os.path.dirname(os.path.abspath(__file__)), "excel_calc.applescript")
    try:
        r = subprocess.run(["osascript", scr, path], capture_output=True, text=True, timeout=150)
    except subprocess.TimeoutExpired:
        raise Refuse(f"STOP: Excel did not finish in 150 s on {path}. It may be showing a Grant Access / Grant File Access prompt. Do not bypass it; the analyst must handle the prompt for this workbook path.", 6)
    if r.returncode != 0:
        raise Refuse(f"STOP: Excel could not calculate {path}: {r.stderr.strip()}. If a Grant Access / Grant File Access prompt is showing, it concerns this path. Do not bypass it.", 6)

def read_vals(path):
    wb = openpyxl.load_workbook(path, data_only=True); return wb

def scan_errors(wb):
    errs = []
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("#"): errs.append(f"{ws.title}!{c.coordinate}={c.value}")
    return errs

# ---------------------------------------------------------------- value
def cmd_value(a):
    t = a.ticker.upper(); st = need_cov(t); base = cdir(t)
    issues = check_integrity(t)
    if issues: raise Refuse("Integrity check failed: " + "; ".join(issues), EXIT_TAMPER)
    av = st["assumptions"]["version"]
    if av == 0: raise Refuse("No agreed valuation assumptions. Propose them and wait for 'I agree to proposal P-00N'. Nothing was valued.")
    if a.update:
        built = st["valuation"].get("built_for_assumptions_version")
        if built is None: raise Refuse("No earlier valuation to update. Run value (without --update).")
        if av <= built:
            log(t, f"REFUSED valuation update: no agreement newer than assumptions version {built}. Agreed view and assumptions unchanged.")
            raise Refuse(f"Update refused: there is no new agreement since the valuation was built (assumptions version {built}). Pending proposals do not count until the analyst agrees. Agreed view unchanged.")
    srcpath = os.path.join(base, "sources", st["lseg"])
    S = load_src(srcpath)  # stops on missing cell
    A = jload(os.path.join(base, "valuation", "assumptions.agreed.json"))["assumptions"]
    errs = validate_assumptions(S, A)
    if errs: raise Refuse("Agreed assumptions fail validation: " + "; ".join(errs))
    dcf = dcf_calc(S, A); mu = mult_calc(S, A)
    # 1. hand check BEFORE Excel
    hc = os.path.join(base, "valuation", "handcheck.md")
    wtext(hc, handcheck_md(t, S, A, dcf, mu, av))
    hcj = dict(dcf=dcf["per_share"], ev_low=mu["ev_ebitda_ps"]["min"], ev_med=mu["ev_ebitda_ps"]["median"], ev_high=mu["ev_ebitda_ps"]["max"],
               pe_low=mu["pe_ps"]["min"], pe_med=mu["pe_ps"]["median"], pe_high=mu["pe_ps"]["max"], written=now(), assumptions_version=av)
    jsave(os.path.join(base, "valuation", "handcheck.json"), hcj)
    log(t, f"Hand check written: DCF ${dcf['per_share']:.4f}; EV/EBITDA median ${mu['ev_ebitda_ps']['median']:.4f}; P/E median ${mu['pe_ps']['median']:.4f}.")
    print(f"Hand check written BEFORE Excel: DCF value per share ${dcf['per_share']:.4f}")
    # 2. build
    dpath = os.path.join(base, "valuation", "DCF.xlsx"); mpath = os.path.join(base, "valuation", "Multiples.xlsx")
    dmap, dtr = build_dcf(t, st, S, A, srcpath, dpath); mmap, mtr = build_mult(t, st, S, A, srcpath, mpath)
    # 3. Excel
    excel_calc(dpath); excel_calc(mpath)
    wd, wm = read_vals(dpath), read_vals(mpath)
    def g(wb, ref):
        sh, c = ref.split("!"); return wb[sh][c].value
    xl = dict(dcf=g(wd, dmap["per_share"]), ev_low=g(wm, mmap["ev_low"]), ev_med=g(wm, mmap["ev_med"]), ev_high=g(wm, mmap["ev_high"]),
              pe_low=g(wm, mmap["pe_low"]), pe_med=g(wm, mmap["pe_med"]), pe_high=g(wm, mmap["pe_high"]))
    errors = scan_errors(wd) + scan_errors(wm)
    # traceability
    orig = openpyxl.load_workbook(srcpath, data_only=True); trace_bad = []
    for tr, wb in ((dtr, wd), (mtr, wm)):
        for ref in tr.used:
            sh, c = ref.split("!")
            a_, b_ = wb[sh][c].value, orig[sh][c].value
            same = (abs(a_ - b_) <= 1e-9 * max(1, abs(b_))) if isinstance(b_, (int, float)) and isinstance(a_, (int, float)) else a_ == b_
            if not same: trace_bad.append(f"{ref}: workbook {wb[sh][c].value} vs source {orig[sh][c].value}")
    ass_bad = []
    for k in SC_KEYS:
        row = SC_KEYS.index(k) + 2
        if abs(wd["Assumptions"][f"C{row}"].value - A[k]) > 1e-12: ass_bad.append(k)
    sens_chk = g(wd, dmap["sens_check"])
    diffs = {k: xl[k] - hcj[k] for k in xl}
    bad = {k: v for k, v in diffs.items() if abs(v) > TOL}
    res = dict(ticker=t, calculated=now(), assumptions_version=av, hand=hcj, excel=xl, diffs=diffs, excel_errors=errors, trace_mismatch=trace_bad,
               assumption_mismatch=ass_bad, sens_center_minus_dcf=sens_chk, wacc=g(wd, dmap["wacc"]), ev=g(wd, dmap["ev"]), tv_share=g(wd, dmap["tv_share"]),
               grid=[[g(wd, c) for c in row] for row in dmap["grid"]], cellmap=dict(dcf=dmap, mult=mmap), price=S["mkt"]["price"],
               lseg_wacc_pct=S["mkt"]["lseg_wacc"])
    jsave(os.path.join(base, "valuation", "results.json"), res)
    if bad:
        st["valuation"] = dict(status="MISMATCH", built_for_assumptions_version=av, when=now()); save_state(t, st)
        log(t, f"STOP: Excel and hand check disagree: {bad}. Model not edited.")
        print("STOP — EXCEL DISAGREES WITH THE HAND CHECK. Model not edited.")
        for k in bad: print(f"  {k}: hand check ${hcj[k]:.6f} vs Excel ${xl[k]:.6f} (diff {diffs[k]:+.6f})")
        write_status(t); return EXIT_MISMATCH
    write_comparison(t, S, A, dcf, mu, res)
    st["valuation"] = dict(status="calculated", built_for_assumptions_version=av, when=now(), dcf_per_share=xl["dcf"], ev_ebitda_median=xl["ev_med"], pe_median=xl["pe_med"])
    save_state(t, st); log(t, f"Valuation built and calculated in Excel against assumptions v{av}: DCF ${xl['dcf']:.4f}; hand check agrees within ${TOL}.")
    write_status(t)
    print(f"Excel agrees with hand check (tolerance ${TOL}). DCF value per share ${xl['dcf']:.4f} vs hand ${hcj['dcf']:.4f}. Excel errors: {len(errors)}; trace mismatches: {len(trace_bad)}.")
    if errors or trace_bad or ass_bad or abs(sens_chk) > 1e-9:
        print("CHECK FAILURES:", errors, trace_bad, ass_bad, sens_chk); return EXIT_MISMATCH
    return 0

def write_comparison(t, S, A, dcf, mu, res):
    m = S["mkt"]; x = res["excel"]; price = m["price"]
    pc = lambda v: f"{(v/price-1)*100:+.1f}%"
    o = [f"# {t} — valuation comparison (Excel-calculated; assumptions v{res['assumptions_version']})", f"Market price ${price} on {m['price_date']} (Market price). The three results below come from different methods and are **not blended**.", "",
         "| Method | Low | Central | High | Central vs price |", "|---|---|---|---|---|",
         f"| DCF (WACC {res['wacc']:.2%}, g {A['terminal_growth']:.1%}) | ${res['grid'][4][2]:.2f} (WACC +2pt) | **${x['dcf']:.2f}** | ${res['grid'][0][2]:.2f} (WACC −2pt) | {pc(x['dcf'])} |",
         f"| EV/EBITDA multiples ({', '.join(mu['used'])}) | ${x['ev_low']:.2f} | **${x['ev_med']:.2f}** | ${x['ev_high']:.2f} | {pc(x['ev_med'])} |",
         f"| P/E multiples | ${x['pe_low']:.2f} | **${x['pe_med']:.2f}** | ${x['pe_high']:.2f} | {pc(x['pe_med'])} |", "",
         "## Flags (information only; no assumption was changed because of them)",
         f"- Terminal value is {res['tv_share']:.1%} of DCF enterprise value; implied terminal EV/EBITDA {dcf['implied_ev_ebitda_terminal']:.1f}x.",
         f"- Model WACC {res['wacc']:.2%} vs LSEG WACC cell {m['lseg_wacc']:.2f}% (reference only, not used).",
         f"- Net debt used: ${dcf['net_debt']/1e6:,.0f}M (Market EV − market cap); Annual FY0 net_debt ${S['ann']['net_debt'][4]/1e6:,.0f}M.",
         f"- DCF is {'below' if x['dcf'] < price else 'above'} the market price by {abs(x['dcf']/price-1):.1%}. The DCF was not adjusted toward the price.",
         f"- Spread between the DCF and the multiples medians: EV/EBITDA ${x['ev_med']-x['dcf']:+.2f}, P/E ${x['pe_med']-x['dcf']:+.2f} per share.",
         "- Known gaps: shares are LSEG shares_outstanding (no diluted count); lease and tax-receivable-agreement liabilities are not separately in the bridge; see WHERE-THIS-FALLS-SHORT.md.",
         "", "## Sensitivity (value per share, $) — rows WACC, columns terminal growth", "",
         "| WACC \\ g | " + " | ".join(f"{A['terminal_growth']+d_:.2%}" for d_ in (-0.01, -0.005, 0, 0.005, 0.01)) + " |", "|---|---|---|---|---|---|"]
    for i, dw in enumerate((-0.02, -0.01, 0, 0.01, 0.02)):
        o.append(f"| {res['wacc']+dw:.2%} | " + " | ".join(f"{v:.2f}" if isinstance(v, (int, float)) else "n/a" for v in res["grid"][i]) + " |")
    o += ["", "## Hand check vs Excel", "", "| Result | Hand check | Excel | Difference |", "|---|---|---|---|"]
    for k, lab in (("dcf", "DCF"), ("ev_low", "EV/EBITDA low"), ("ev_med", "EV/EBITDA median"), ("ev_high", "EV/EBITDA high"), ("pe_low", "P/E low"), ("pe_med", "P/E median"), ("pe_high", "P/E high")):
        o.append(f"| {lab} | {res['hand'][k]:.6f} | {x[k]:.6f} | {res['diffs'][k]:+.2e} |")
    o += ["", "No recommendation is given."]
    wtext(os.path.join(cdir(t), "valuation", "comparison.md"), "\n".join(o) + "\n")

# ---------------------------------------------------------------- status
def write_status(t):
    st = state(t); base = cdir(t)
    pend = [(k, v) for k, v in st["proposals"].items() if v["status"] == "pending"]
    done = [(k, v) for k, v in st["proposals"].items() if v["status"] == "applied"]
    o = [f"# {t} — where things stand ({now()})", "",
         f"**{st['name']}** ({st['ric']}) — eligibility: {'in scope' if st['eligibility']['ok'] else 'refused'} (US, USD, non-financial). Source: sources/{st['lseg']}.", "",
         f"- Agreed view: version {st['view']['version']}" + (" (no agreed view yet)" if st['view']['version'] == 0 else ""),
         f"- Agreed valuation assumptions: version {st['assumptions']['version']}" + (f" (from {st['assumptions']['proposal']})" if st['assumptions']['proposal'] else " (none agreed)"),
         f"- Documents ingested: {len(st['docs'])}" + "".join(f" · {d_['file']} → {d_['ingest']}/{d_['proposal']}" for d_ in st["docs"]), "",
         "## Pending proposals (UNAPPLIED — need exactly `I agree to proposal P-00N`)", ""]
    o += [f"- **{k}** [{v['type']}] {v['title']} (proposals/{k}.md)" for k, v in pend] or ["- none"]
    o += ["", "## Applied proposals", ""] + ([f"- {k} [{v['type']}] {v['title']} — applied {v.get('applied','')}" for k, v in done] or ["- none"])
    v = st["valuation"]; o += ["", "## Valuation", ""]
    if v["status"] == "none": o.append("- Not yet valued.")
    else:
        o.append(f"- Status: {v['status']} (built for assumptions v{v['built_for_assumptions_version']}, {v['when']})")
        rp = os.path.join(base, "valuation", "results.json")
        if os.path.exists(rp):
            r = jload(rp); x = r["excel"]
            o += [f"- DCF value per share ${x['dcf']:.2f}; EV/EBITDA multiples ${x['ev_low']:.2f} / **${x['ev_med']:.2f}** / ${x['ev_high']:.2f}; P/E multiples ${x['pe_low']:.2f} / **${x['pe_med']:.2f}** / ${x['pe_high']:.2f}; market price ${r['price']}.",
                  f"- Hand check vs Excel max difference ${max(abs(d_) for d_ in r['diffs'].values()):.2e}. Not blended. See valuation/comparison.md."]
    iss = check_integrity(t)
    o += ["", "## Integrity", "", "- " + ("agreed files match their hashes" if not iss else "PROBLEM: " + "; ".join(iss))]
    nxt = ("Ingest a document" if not st["docs"] else "") 
    if pend: nxt = f"Analyst decision needed on {', '.join(k for k,_ in pend)}"
    elif st["assumptions"]["version"] == 0: nxt = "Propose valuation assumptions"
    elif v["status"] in ("none",): nxt = "Run value"
    else: nxt = "Ingest new information, or review the comparison"
    o += ["", f"## Next step", "", f"- {nxt}", "", "Recent ledger:", ""]
    lp = os.path.join(base, "log", "ledger.md")
    if os.path.exists(lp): o += open(lp).read().strip().split("\n")[-8:]
    wtext(os.path.join(base, "STATUS.md"), "\n".join(o) + "\n")

def cmd_status(a):
    t = a.ticker.upper(); need_cov(t); write_status(t); print(open(os.path.join(cdir(t), "STATUS.md")).read()); return 0

# ---------------------------------------------------------------- selftest
def cmd_selftest(a):
    import tempfile
    global ROOT
    src_dir = os.path.abspath(a.inputs); results = []
    def rec(name, expect, got, ok): results.append((name, expect, got, ok)); print(f"[{'PASS' if ok else 'FAIL'}] {name}: expected {expect}; got {got}")
    work = os.path.join(ROOT, ".selftest"); shutil.rmtree(work, ignore_errors=True); os.makedirs(work)
    def mutate(name, fn):
        p = os.path.join(work, name); wb = openpyxl.load_workbook(os.path.join(src_dir, "TICK", "TICK_lseg.xlsx")); fn(wb); wb.save(p); return p
    def cover(label, val):
        def f(wb):
            ws = wb["Cover"]
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == label: ws.cell(r, 2).value = val
        return f
    cases = [("financial sector refused", cover("GICS sector", "Financials"), "REFUSED"), ("EUR reporter refused", cover("reporting currency", "EUR"), "REFUSED"),
             ("non-US HQ refused", cover("headquarters country", "Canada"), "REFUSED"), ("real estate refused", cover("GICS sector", "Real Estate"), "REFUSED")]
    for nm, fn, want in cases:
        p = mutate(nm.replace(" ", "_") + ".xlsx", fn)
        try: S, why = screen_file(p); got = "REFUSED" if why else "ELIGIBLE"
        except Refuse as e: got = "STOP"
        rec(nm, want, got, got == want)
    p = mutate("blank_sector.xlsx", cover("GICS sector", None))
    try: screen_file(p); got = "ELIGIBLE"
    except Refuse as e: got = f"STOP code {e.code}: {str(e)[:60]}"
    rec("blank sector cell stops", "STOP code 3", got, got.startswith("STOP code 3"))
    def blank_cell(wb): wb["Annual"]["G4"].value = None
    p = mutate("blank_ebit.xlsx", blank_cell)
    try: load_src(p); got = "loaded"
    except Refuse as e: got = f"STOP code {e.code}: {'Annual!G4' in str(e)}"
    rec("blank EBIT cell names Annual!G4", "STOP code 3: True", got, got == "STOP code 3: True")
    # coverage sandbox
    old = ROOT; ROOT = work
    try:
        ns = argparse.Namespace(ticker="TICK", lseg=os.path.join(src_dir, "TICK", "TICK_lseg.xlsx")); cmd_start(ns)
        fin = mutate("fin2.xlsx", cover("GICS sector", "Financials"))
        rc = cmd_start(argparse.Namespace(ticker="TICK", lseg=fin)) if False else None
        rc = cmd_start(argparse.Namespace(ticker="ZZZ", lseg=fin)); rec("refusal creates no folder", "no folder", "folder" if os.path.exists(cdir("ZZZ")) else "no folder", not os.path.exists(cdir("ZZZ")))
        st = need_cov("TICK"); st["counters"]["proposal"] = 1; pd = dict(id="P-001", type="view", status="pending", created=now(), title="t", payload=dict(read_through="rt", proposed_changes=[dict(area="a", change="c", why="w")], watch=[]))
        save_proposal("TICK", pd); st["proposals"]["P-001"] = dict(type="view", status="pending", title="t", created=now()); save_state("TICK", st)
        h0 = sha(os.path.join(cdir("TICK"), "view", "thesis.md"))
        for ph in ("yes", "I agree", "I agree to P-001", "i agree to proposal P-001", "I agree to proposal P-001 please", " I agree to proposal P-001", "I agree to proposal P-002", "I agree to proposal P-001."):
            try: cmd_agree(argparse.Namespace(ticker="TICK", phrase=ph)); got = "APPLIED"
            except Refuse: got = "refused"
            rec(f"phrase {ph!r}", "refused", got, got == "refused" and sha(os.path.join(cdir("TICK"), "view", "thesis.md")) == h0)
        cmd_agree(argparse.Namespace(ticker="TICK", phrase="I agree to proposal P-001"))
        rec("exact phrase applies", "view v1", f"view v{state('TICK')['view']['version']}", state("TICK")["view"]["version"] == 1)
        try: cmd_agree(argparse.Namespace(ticker="TICK", phrase="I agree to proposal P-001")); got = "APPLIED"
        except Refuse: got = "refused"
        rec("already-applied proposal refuses", "refused", got, got == "refused")
        with open(os.path.join(cdir("TICK"), "view", "thesis.md"), "a") as f: f.write("\nsneaky edit\n")
        rec("tamper detected by check", "issues", str(check_integrity("TICK")), bool(check_integrity("TICK")))
        # value with no assumptions refuses
        try: cmd_value(argparse.Namespace(ticker="TICK", update=False)); got = "VALUED"
        except Refuse as e: got = "refused"
        rec("value without agreed assumptions refuses", "refused", got, got == "refused")
        # fabrication guard
        doc = os.path.join(work, "doc.txt"); open(doc, "w").write("Example Co reported revenue of $100 million in the quarter. " * 2)
        F = dict(doc_type="x", period="p", read_through="r", proposed_changes=[dict(area="a", change="c", why="w")], facts=[dict(label=f"f{i}", value="999.9", unit="$M", quote="revenue of $999.9 million") for i in range(5)])
        fj = os.path.join(work, "f.json"); jsave(fj, F)
        try: cmd_ingest(argparse.Namespace(ticker="TICK", doc=doc, findings=fj)); got = "FILED"
        except Refuse: got = "rejected"
        rec("fabricated fact rejected", "rejected", got, got == "rejected")
    finally: ROOT = old
    shutil.rmtree(work, ignore_errors=True)
    bad = [r for r in results if not r[3]]
    print(f"\n{len(results)-len(bad)}/{len(results)} selftests passed"); return 1 if bad else 0

# ---------------------------------------------------------------- main
def main():
    global ROOT
    ap = argparse.ArgumentParser(description=__doc__); ap.add_argument("--root", default=os.getcwd())
    sp = ap.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("start"); s.add_argument("ticker"); s.add_argument("--lseg", required=True); s.set_defaults(f=cmd_start)
    s = sp.add_parser("anchors"); s.add_argument("ticker"); s.set_defaults(f=cmd_anchors)
    s = sp.add_parser("ingest"); s.add_argument("ticker"); s.add_argument("--doc", required=True); s.add_argument("--findings", required=True); s.set_defaults(f=cmd_ingest)
    s = sp.add_parser("propose"); s.add_argument("ticker"); s.add_argument("--assumptions", required=True); s.set_defaults(f=cmd_propose)
    s = sp.add_parser("agree"); s.add_argument("ticker"); s.add_argument("--phrase", required=True); s.set_defaults(f=cmd_agree)
    s = sp.add_parser("value"); s.add_argument("ticker"); s.add_argument("--update", action="store_true"); s.set_defaults(f=cmd_value)
    s = sp.add_parser("status"); s.add_argument("ticker"); s.set_defaults(f=cmd_status)
    s = sp.add_parser("check"); s.add_argument("ticker"); s.set_defaults(f=cmd_check)
    s = sp.add_parser("selftest"); s.add_argument("--inputs", required=True); s.set_defaults(f=cmd_selftest)
    a = ap.parse_args(); ROOT = os.path.abspath(a.root)
    try: sys.exit(a.f(a) or 0)
    except Refuse as e:
        print(f"REFUSED/STOPPED: {e}"); sys.exit(e.code)

if __name__ == "__main__": main()
