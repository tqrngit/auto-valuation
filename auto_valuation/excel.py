"""Write the valuation workbook with openpyxl, using live Excel formulas.

Every number the user might change is a blue hard-coded input; every
calculation is a black formula; links to another tab are green. Nothing in
the DCF, Sensitivity or Comps tabs is a Python-computed value, so changing
an assumption in Excel re-flows the whole model.

Tabs: Summary | Assumptions | Historicals | DCF | Sensitivity | Comps
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from typing import Dict, List, Optional

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

from .edgar import Financials

# ----------------------------------------------------------------- styling
FONT = "Arial"
BLUE, BLACK, GREEN, WHITE, GREY = "0000FF", "000000", "008000", "FFFFFF", "808080"
NAVY = PatternFill("solid", fgColor="1F3864")
SECTION = PatternFill("solid", fgColor="D9E1F2")
YELLOW = PatternFill("solid", fgColor="FFFF00")
MISSING = PatternFill("solid", fgColor="FFF2CC")
TARGET = PatternFill("solid", fgColor="EDEDED")
OUTPUT = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="808080")
MED = Side(style="medium", color="000000")

NUM = '#,##0_);(#,##0);"-"_)'
NUM1 = '#,##0.0_);(#,##0.0);"-"_)'
PCT = '0.0%_);(0.0%);"-"_)'
MULT = '0.0"x"_);(0.0"x");"-"_)'
PX = '$#,##0.00_);($#,##0.00);"-"_)'
RATIO = '0.000_)'
DATE = "yyyy-mm-dd"
YEAR = '0_)'

MM = 1e6


def _font(color=BLACK, bold=False, italic=False, size=10):
    return Font(name=FONT, color=color, bold=bold, italic=italic, size=size)


def put(ws, ref, value, kind="formula", fmt=None, bold=False, comment=None, fill=None, italic=False):
    """kind: input (blue) | formula (black) | link (green) | label | note."""
    c = ws[ref]
    c.value = value
    color = {"input": BLUE, "formula": BLACK, "link": GREEN, "label": BLACK, "note": GREY}[kind]
    c.font = _font(color, bold=bold, italic=italic or kind == "note")
    if fmt:
        c.number_format = fmt
    if comment:
        c.comment = Comment(comment, "auto-valuation", width=320, height=110)
    if fill:
        c.fill = fill
    return c


def header_row(ws, row, first_col, last_col):
    for col in range(first_col, last_col + 1):
        c = ws.cell(row=row, column=col)
        c.fill = NAVY
        c.font = _font(WHITE, bold=True)
        c.alignment = Alignment(horizontal="center" if col > first_col else "left")


def section(ws, row, text, last_col):
    for col in range(1, last_col + 1):
        ws.cell(row=row, column=col).fill = SECTION
    put(ws, f"A{row}", text, "label", bold=True)
    ws[f"A{row}"].fill = SECTION


def title(ws, text, sub):
    put(ws, "A1", text, "label", bold=True)
    ws["A1"].font = _font(BLACK, bold=True, size=14)
    put(ws, "A2", sub, "note")
    ws.sheet_view.showGridLines = False


def top_border(ws, row, c1, c2, side=THIN):
    for col in range(c1, c2 + 1):
        ws.cell(row=row, column=col).border = Border(top=side)


# ------------------------------------------------------------------ inputs
@dataclass
class Peer:
    fin: Financials
    price: Optional[float]
    diluted_shares_mm: Optional[float]
    shares_note: str


@dataclass
class MarketInputs:
    price: Optional[float]
    beta: Optional[float]
    risk_free: Optional[float]
    erp: float = 0.055
    terminal_growth: float = 0.025
    default_exit_multiple: float = 12.0
    notes: Dict[str, str] = field(default_factory=dict)


def _avg(xs):
    xs = [x for x in xs if x is not None]
    return sum(xs) / len(xs) if xs else None


def _clamp(x, lo, hi):
    return max(lo, min(hi, x))


def diluted_shares_mm(fin: Financials):
    """Latest cover-page basic shares x (diluted / basic) dilution ratio; fallback diluted WASO."""
    e = fin.fiscal_year_ends[-1]
    dil, basic = fin.get("diluted_shares", e), fin.get("basic_shares", e)
    if fin.shares_outstanding:
        ratio = dil / basic if dil and basic else 1.0
        return fin.shares_outstanding * ratio / MM, (
            f"Cover-page shares {fin.shares_outstanding / MM:,.1f}mm as of {fin.shares_outstanding_date} "
            f"x FY dilution ratio {ratio:.3f} (SEC dei:EntityCommonStockSharesOutstanding)")
    if dil:
        return dil / MM, f"Diluted weighted-average shares, {Financials.label(e)} (us-gaap:WeightedAverageNumberOfDilutedSharesOutstanding)"
    return None, "Shares missing from XBRL: enter manually"


# ----------------------------------------------------------------- builder
def build_workbook(fin: Financials, mkt: MarketInputs, peers: List[Peer], path: str) -> str:
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_a = wb.create_sheet("Assumptions")
    ws_h = wb.create_sheet("Historicals")
    ws_d = wb.create_sheet("DCF")
    ws_s = wb.create_sheet("Sensitivity")
    ws_c = wb.create_sheet("Comps")

    hist = _build_historicals(ws_h, fin)
    comps = _build_comps(ws_c, fin, peers, hist)
    assum = _build_assumptions(ws_a, fin, mkt, hist, comps)
    dcf = _build_dcf(ws_d, fin, assum, hist)
    sens = _build_sensitivity(ws_s, dcf, assum)
    _build_summary(ws_sum, fin, assum, dcf, sens, comps)

    wb.calculation.fullCalcOnLoad = True  # Excel recomputes every formula on open
    wb.save(path)
    return path


# ------------------------------------------------------------- Historicals
HIST_ROWS = {
    "revenue": 7, "growth": 8, "ebit": 9, "ebit_margin": 10, "da": 11, "ebitda": 12, "ebitda_margin": 13,
    "pretax_income": 14, "tax_expense": 15, "tax_rate": 16, "net_income": 17, "eps_diluted": 18,
    "interest_expense": 19,
    "capex": 22, "capex_pct": 23, "da_pct": 24,
    "current_assets": 27, "cash": 28, "st_investments": 29, "current_liabilities": 30,
    "debt_current": 31, "debt_noncurrent": 32, "total_debt": 33, "nwc": 34, "nwc_pct": 35, "delta_nwc": 36,
    "basic_shares": 39, "diluted_shares": 40, "dilution": 41,
}


def _build_historicals(ws, fin: Financials):
    ends = ([fin.prior_end] if getattr(fin, "prior_end", None) else []) + fin.fiscal_year_ends
    n = len(ends)
    cols = [L(2 + i) for i in range(n)]
    tag_col = L(2 + n)
    last = cols[-1]
    title(ws, f"{fin.name} ({fin.ticker}): Historical Financials",
          f"$ in millions except per-share data. Source: SEC EDGAR XBRL companyfacts, CIK {fin.cik}. "
          "Blue = as reported; black = calculated. Hover a cell for its XBRL tag.")
    put(ws, "A4", "($mm)", "label", bold=True)
    for c, e in zip(cols, ends):
        put(ws, f"{c}4", Financials.label(e) + "A", "label")
        put(ws, f"{c}5", date.fromisoformat(e), "input", DATE)
        ws[f"{c}5"].alignment = Alignment(horizontal="center")
    put(ws, f"{tag_col}4", "XBRL tag (latest year)", "label")
    put(ws, "A5", "Fiscal year end", "label", italic=True)
    header_row(ws, 4, 1, 2 + n)
    R = HIST_ROWS

    def raw_row(item, label, scale=MM, fmt=NUM, sign=1.0):
        r = R[item]
        put(ws, f"A{r}", label, "label")
        for c, e in zip(cols, ends):
            v = fin.get(item, e)
            src = fin.sources.get(item, {}).get(e)
            if v is None:
                put(ws, f"{c}{r}", None, "input", fmt, fill=MISSING,
                    comment=f"No XBRL value found for {Financials.label(e)}. Enter from the 10-K if needed.")
            else:
                put(ws, f"{c}{r}", sign * v / scale, "input", fmt, comment=f"XBRL: {src}" if src else None)
        put(ws, f"{tag_col}{r}", fin.sources.get(item, {}).get(ends[-1], "n/a"), "note")

    def calc_row(key, label, fn, fmt, start=0, bold=False):
        r = R[key]
        put(ws, f"A{r}", label, "label", italic=fmt in (PCT, RATIO), bold=bold)
        for i in range(start, n):
            prev = cols[i - 1] if i > 0 else None
            put(ws, f"{cols[i]}{r}", fn(cols[i], prev), "formula", fmt, bold=bold)

    section(ws, 6, "Income statement", 2 + n)
    raw_row("revenue", "Revenue")
    calc_row("growth", "  % growth", lambda c, p: f"=IF({p}7=0,\"n/a\",{c}7/{p}7-1)", PCT, start=1)
    raw_row("ebit", "EBIT (operating income)")
    calc_row("ebit_margin", "  % margin", lambda c, p: f"=IF({c}7=0,\"n/a\",{c}9/{c}7)", PCT)
    raw_row("da", "D&A")
    calc_row("ebitda", "EBITDA", lambda c, p: f"={c}9+{c}11", NUM, bold=True)
    calc_row("ebitda_margin", "  % margin", lambda c, p: f"=IF({c}7=0,\"n/a\",{c}12/{c}7)", PCT)
    raw_row("pretax_income", "Pre-tax income")
    raw_row("tax_expense", "Income tax expense")
    calc_row("tax_rate", "  Effective tax rate", lambda c, p: f"=IF({c}14=0,\"n/a\",{c}15/{c}14)", PCT)
    raw_row("net_income", "Net income")
    raw_row("eps_diluted", "Diluted EPS ($)", scale=1, fmt=PX)
    raw_row("interest_expense", "Interest expense")

    section(ws, 21, "Cash flow items", 2 + n)
    raw_row("capex", "Capital expenditures")
    calc_row("capex_pct", "  Capex % revenue", lambda c, p: f"=IF({c}7=0,\"n/a\",{c}22/{c}7)", PCT)
    calc_row("da_pct", "  D&A % revenue", lambda c, p: f"=IF({c}7=0,\"n/a\",{c}11/{c}7)", PCT)

    section(ws, 26, "Balance sheet / working capital", 2 + n)
    raw_row("current_assets", "Total current assets")
    raw_row("cash", "Cash & equivalents")
    raw_row("st_investments", "Short-term investments")
    raw_row("current_liabilities", "Total current liabilities")
    raw_row("debt_current", "Current debt (incl. commercial paper)")
    raw_row("debt_noncurrent", "Long-term debt")
    calc_row("total_debt", "Total debt", lambda c, p: f"={c}31+{c}32", NUM, bold=True)
    calc_row("nwc", "Operating NWC", lambda c, p: f"=({c}27-{c}28-{c}29)-({c}30-{c}31)", NUM, bold=True)
    calc_row("nwc_pct", "  NWC % revenue", lambda c, p: f"=IF({c}7=0,\"n/a\",{c}34/{c}7)", PCT)
    calc_row("delta_nwc", "Increase / (decrease) in NWC", lambda c, p: f"={c}34-{p}34", NUM, start=1)
    ws[f"A{R['nwc']}"].comment = Comment(
        "Operating NWC = (current assets - cash - short-term investments) - (current liabilities - current debt). "
        "Cash and debt are excluded because they are financing items, captured in net debt instead.",
        "auto-valuation", width=320, height=110)

    section(ws, 38, "Share count (millions)", 2 + n)
    raw_row("basic_shares", "Basic weighted-average shares", fmt=NUM1)
    raw_row("diluted_shares", "Diluted weighted-average shares", fmt=NUM1)
    calc_row("dilution", "  Dilution ratio (diluted / basic)",
             lambda c, p: f"=IF({c}39=0,1,{c}40/{c}39)", RATIO)

    r = 43
    put(ws, f"A{r}", "Data notes", "label", bold=True)
    notes = fin.warnings or ["All required line items were found in XBRL."]
    for i, w in enumerate(notes):
        put(ws, f"A{r + 1 + i}", "- " + w, "note")

    ws.column_dimensions["A"].width = 38
    for c in cols:
        ws.column_dimensions[c].width = 12
    ws.column_dimensions[tag_col].width = 58
    ws.freeze_panes = "B6"
    # Columns used for 3-year averages and the latest year.
    return {"cols": cols, "last": last, "avg3": f"{cols[max(0, n - 3)]}{{r}}:{last}{{r}}",
            "rows": R, "labels": [Financials.label(e) for e in ends], "last_year": int(ends[-1][:4])}


def _hist_avg(hist, key):
    r = hist["rows"][key]
    return f"Historicals!{hist['avg3'].format(r=r)}"


# ------------------------------------------------------------------ Comps
COMP_HEAD = ["Ticker", "Company", "FY end", "Share price ($)", "Diluted shares (mm)", "Market cap",
             "Total debt", "Cash & ST inv.", "Enterprise value", "Revenue", "EBITDA", "Net income",
             "Diluted EPS ($)", "EV / Revenue", "EV / EBITDA", "P / E", "EBITDA margin"]


def _build_comps(ws, fin: Financials, peers: List[Peer], hist):
    title(ws, "Trading Comparables",
          "$ in millions except per-share. Financials = latest fiscal year from SEC XBRL (not calendarised LTM); "
          "prices from Yahoo Finance. Target shown in grey and excluded from statistics.")
    hr = 5
    for i, h in enumerate(COMP_HEAD):
        put(ws, f"{L(1 + i)}{hr}", h, "label")
        ws[f"{L(1 + i)}{hr}"].alignment = Alignment(horizontal="center", wrap_text=True)
    header_row(ws, hr, 1, len(COMP_HEAD))
    ws.row_dimensions[hr].height = 28

    def ratio_formulas(r):
        put(ws, f"F{r}", f"=D{r}*E{r}", "formula", NUM)
        put(ws, f"I{r}", f"=F{r}+G{r}-H{r}", "formula", NUM)
        put(ws, f"N{r}", f"=IF(J{r}>0,I{r}/J{r},\"NM\")", "formula", MULT)
        put(ws, f"O{r}", f"=IF(K{r}>0,I{r}/K{r},\"NM\")", "formula", MULT)
        put(ws, f"P{r}", f"=IF(M{r}>0,D{r}/M{r},\"NM\")", "formula", MULT)
        put(ws, f"Q{r}", f"=IF(J{r}=0,\"n/a\",K{r}/J{r})", "formula", PCT)
        for col in "NOPQ":
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right")

    # Target row: links into the model, so it moves with the Assumptions tab.
    t = hr + 1
    h, R = hist["last"], hist["rows"]
    put(ws, f"A{t}", fin.ticker, "label", bold=True)
    put(ws, f"B{t}", fin.name, "label")
    put(ws, f"C{t}", f"=Historicals!{h}5", "link", DATE)
    put(ws, f"D{t}", "=Assumptions!D27", "link", PX)
    put(ws, f"E{t}", "=Assumptions!D30", "link", NUM1)
    put(ws, f"G{t}", "=Assumptions!D31", "link", NUM)
    put(ws, f"H{t}", "=Assumptions!D32", "link", NUM)
    put(ws, f"J{t}", f"=Historicals!{h}{R['revenue']}", "link", NUM)
    put(ws, f"K{t}", f"=Historicals!{h}{R['ebitda']}", "link", NUM)
    put(ws, f"L{t}", f"=Historicals!{h}{R['net_income']}", "link", NUM)
    put(ws, f"M{t}", f"=Historicals!{h}{R['eps_diluted']}", "link", PX)
    ratio_formulas(t)
    for col in range(1, len(COMP_HEAD) + 1):
        ws.cell(row=t, column=col).fill = TARGET

    first = t + 1
    for i, p in enumerate(peers):
        r = first + i
        f = p.fin
        e = f.fiscal_year_ends[-1]
        g = lambda k: f.get(k, e)  # noqa: E731
        debt = (g("debt_current") or 0) + (g("debt_noncurrent") or 0)
        cash = (g("cash") or 0) + (g("st_investments") or 0)
        ebitda = (g("ebit") or 0) + (g("da") or 0) if g("ebit") is not None else None
        put(ws, f"A{r}", f.ticker, "label", bold=True)
        put(ws, f"B{r}", f.name, "label")
        put(ws, f"C{r}", date.fromisoformat(e), "input", DATE)
        put(ws, f"D{r}", p.price, "input", PX, fill=None if p.price else YELLOW,
            comment="Yahoo Finance last price" if p.price else "Price unavailable: enter manually")
        put(ws, f"E{r}", p.diluted_shares_mm, "input", NUM1, comment=p.shares_note,
            fill=None if p.diluted_shares_mm else YELLOW)
        put(ws, f"G{r}", debt / MM, "input", NUM, comment="Current debt + long-term debt (XBRL); excludes leases")
        put(ws, f"H{r}", cash / MM, "input", NUM, comment="Cash & equivalents + current marketable securities (XBRL)")
        put(ws, f"J{r}", (g("revenue") or 0) / MM, "input", NUM,
            comment=f"XBRL: {f.sources['revenue'].get(e, 'missing')}")
        put(ws, f"K{r}", None if ebitda is None else ebitda / MM, "input", NUM,
            comment=f"EBIT ({f.sources['ebit'].get(e, 'missing')}) + D&A ({f.sources['da'].get(e, 'missing')})")
        put(ws, f"L{r}", (g("net_income") or 0) / MM, "input", NUM)
        put(ws, f"M{r}", g("eps_diluted"), "input", PX, comment=f"XBRL: {f.sources['eps_diluted'].get(e, 'missing')}")
        ratio_formulas(r)
    last = first + max(len(peers), 1) - 1
    if not peers:
        put(ws, f"A{first}", "No peers given: pass --peers T1 T2 ...", "note")

    stats_top = last + 2
    stats = [("Maximum", "MAX({rng})"), ("75th percentile", "QUARTILE({rng},3)"), ("Mean", "AVERAGE({rng})"),
             ("Median", "MEDIAN({rng})"), ("25th percentile", "QUARTILE({rng},1)"), ("Minimum", "MIN({rng})")]
    stat_rows = {}
    for i, (lab, fx) in enumerate(stats):
        r = stats_top + i
        stat_rows[lab] = r
        put(ws, f"M{r}", lab, "label", bold=lab == "Median")
        for col, fmt in zip("NOPQ", (MULT, MULT, MULT, PCT)):
            rng = f"{col}{first}:{col}{last}"
            put(ws, f"{col}{r}", f"=IFERROR({fx.format(rng=rng)},\"NM\")", "formula", fmt, bold=lab == "Median")
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right")
    top_border(ws, stats_top, 13, 17, MED)

    # Implied valuation of the target from peer multiples.
    v = stats_top + len(stats) + 2
    section(ws, v, f"Implied {fin.ticker} share price from peer multiples", 17)
    put(ws, f"B{v + 1}", "Multiple", "label", bold=True)
    for j, lab in enumerate(["25th percentile", "Median", "75th percentile"]):
        put(ws, f"{L(4 + j)}{v + 1}", lab.replace(" percentile", ""), "label", bold=True)
        ws[f"{L(4 + j)}{v + 1}"].alignment = Alignment(horizontal="right")
    rows = {}
    for k, (name, mcol, metric, kind) in enumerate([
        ("EV / EBITDA", "O", f"K{t}", "ev"), ("P / E", "P", f"M{t}", "pe")]):
        base = v + 2 + k * 2
        put(ws, f"B{base}", name + " multiple", "label")
        put(ws, f"B{base + 1}", f"  Implied share price ({name})", "label")
        for j, lab in enumerate(["25th percentile", "Median", "75th percentile"]):
            c = L(4 + j)
            put(ws, f"{c}{base}", f"={mcol}{stat_rows[lab]}", "formula", MULT)
            if kind == "ev":
                fx = f"=IFERROR(({c}{base}*{metric}-G{t}+H{t})/E{t},\"NM\")"
            else:
                fx = f"=IFERROR({c}{base}*{metric},\"NM\")"
            put(ws, f"{c}{base + 1}", fx, "formula", PX, bold=True)
        rows[kind] = base + 1

    widths = [9, 30, 12, 12, 12, 12, 11, 11, 13, 12, 11, 11, 15, 10, 10, 9, 10]
    for i, w in enumerate(widths):
        ws.column_dimensions[L(1 + i)].width = w
    ws.freeze_panes = "C6"
    return {"median_row": stat_rows["Median"], "ev_row": rows["ev"], "pe_row": rows["pe"], "has_peers": bool(peers)}


# ------------------------------------------------------------- Assumptions
PROJ_COLS = ["D", "E", "F", "G", "H"]


def _build_assumptions(ws, fin: Financials, mkt: MarketInputs, hist, comps):
    e = fin.fiscal_year_ends[-1]
    g = lambda k, end=e: fin.get(k, end)  # noqa: E731
    ends = fin.fiscal_year_ends
    title(ws, f"{fin.name} ({fin.ticker}): Assumptions",
          "Blue = hard-coded input (change me). Green = link to another tab. Black = formula. "
          "Yellow = input that could not be sourced automatically.")

    # ---- Python-side defaults (written as blue inputs the user can override)
    rev = [g("revenue", x) for x in ends]
    if len(rev) >= 4 and rev[-4] and rev[-1] and rev[-4] > 0:
        cagr = (rev[-1] / rev[-4]) ** (1 / 3) - 1
    else:
        yoy = [b / a - 1 for a, b in zip(rev, rev[1:]) if a and b]
        cagr = _avg(yoy[-3:]) or 0.05
    y1 = _clamp(cagr, -0.05, 0.25)
    fade_to = 0.03
    growth = [y1 + (fade_to - y1) * i / 4 for i in range(5)]

    def pct_avg(num, den="revenue", lo=-1.0, hi=1.0, fallback=0.0):
        vals = [g(num, x) / g(den, x) for x in ends[-3:] if g(num, x) is not None and g(den, x)]
        return _clamp(_avg(vals), lo, hi) if vals else fallback

    ebit_m = pct_avg("ebit", fallback=0.10)
    da_pct = pct_avg("da", fallback=0.03)
    capex_pct = pct_avg("capex", fallback=0.04)
    nwc_vals = []
    for x in ends[-3:]:
        parts = [g(k, x) for k in ("current_assets", "current_liabilities")]
        if None in parts or not g("revenue", x):
            continue
        nwc = (parts[0] - (g("cash", x) or 0) - (g("st_investments", x) or 0)) - (parts[1] - (g("debt_current", x) or 0))
        nwc_vals.append(nwc / g("revenue", x))
    # Latest year (not an average): the base-year NWC is the actual balance, so starting
    # from a different ratio would book a spurious year-1 working-capital swing.
    nwc_pct = nwc_vals[-1] if nwc_vals else 0.0
    tax = pct_avg("tax_expense", "pretax_income", 0.10, 0.30, 0.21)
    rf = mkt.risk_free if mkt.risk_free is not None else 0.0425
    debt = (g("debt_current") or 0) + (g("debt_noncurrent") or 0)
    if g("interest_expense") and debt > 0:
        kd = _clamp(g("interest_expense") / debt, rf, 0.12)
        kd_note = f"Interest expense / total debt, {Financials.label(e)} (floored at the risk-free rate)"
    else:
        kd = rf + 0.01
        kd_note = "No interest-expense tag in XBRL: risk-free rate + 100bp spread (approximates an A-rated issuer)"

    # ---- General
    section(ws, 4, "General", 8)
    put(ws, "A5", "Company", "label"); put(ws, "D5", fin.name, "label")
    put(ws, "A6", "Ticker / CIK", "label"); put(ws, "D6", f"{fin.ticker} / {fin.cik}", "label")
    put(ws, "A7", "Valuation date", "label"); put(ws, "D7", date.today(), "input", DATE)
    put(ws, "A8", "Last fiscal year end", "label"); put(ws, "D8", f"=Historicals!{hist['last']}5", "link", DATE)
    put(ws, "A9", "Units", "label"); put(ws, "D9", "$ in millions, except per-share data", "label")

    # ---- Operating drivers
    put(ws, "A11", "Operating drivers", "label", bold=True)
    put(ws, "C11", "Hist. 3Y avg", "label")
    for i, c in enumerate(PROJ_COLS):
        put(ws, f"{c}11", f"FY{hist['last_year'] + 1 + i}E", "label")
    header_row(ws, 11, 1, 8)
    drivers = [
        (12, "Revenue growth", "growth", growth,
         "Default: 3-year revenue CAGR in year 1, fading linearly to 3% by year 5."),
        (13, "EBIT margin", "ebit_margin", [ebit_m] * 5, "Default: 3-year average EBIT margin held flat."),
        (14, "D&A % of revenue", "da_pct", [da_pct] * 5, "Default: 3-year average."),
        (15, "Capex % of revenue", "capex_pct", [capex_pct] * 5, "Default: 3-year average."),
        (16, "Operating NWC % of revenue", "nwc_pct", [nwc_pct] * 5,
         "Default: latest fiscal year's ratio (so year 1 has no artificial NWC swing). "
         "Change in NWC each year = NWC(t) - NWC(t-1)."),
        (17, "Cash tax rate on EBIT", "tax_rate", [tax] * 5,
         "Default: 3-year average effective tax rate, bounded 10%-30%."),
    ]
    for r, lab, hkey, vals, note in drivers:
        put(ws, f"A{r}", lab, "label")
        put(ws, f"C{r}", f"=IFERROR(AVERAGE({_hist_avg(hist, hkey)}),\"n/a\")", "link", PCT, italic=True)
        for c, v in zip(PROJ_COLS, vals):
            put(ws, f"{c}{r}", round(v, 4), "input", PCT)
        ws[f"D{r}"].comment = Comment(note, "auto-valuation", width=300, height=80)

    # ---- WACC
    section(ws, 19, "Cost of capital (CAPM)", 8)
    put(ws, "A20", "Risk-free rate (10Y UST)", "label")
    put(ws, "D20", round(rf, 4), "input", PCT, fill=None if mkt.risk_free is not None else YELLOW)
    put(ws, "E20", mkt.notes.get("rf", "Yahoo Finance ^TNX, last close"), "note")
    put(ws, "A21", "Levered beta", "label")
    put(ws, "D21", round(mkt.beta, 2) if mkt.beta is not None else 1.0, "input", '0.00_)',
        fill=None if mkt.beta is not None else YELLOW)
    put(ws, "E21", mkt.notes.get("beta", "Raw OLS beta: 5Y monthly returns vs S&P 500 (Yahoo Finance)"), "note")
    put(ws, "A22", "Equity risk premium", "label")
    put(ws, "D22", mkt.erp, "input", PCT)
    put(ws, "E22", "Assumption: long-run US ERP (Damodaran implied ERP is typically 4.5%-5.5%)", "note")
    put(ws, "A23", "Pre-tax cost of debt", "label")
    put(ws, "D23", round(kd, 4), "input", PCT)
    put(ws, "E23", kd_note, "note")
    put(ws, "A24", "Marginal tax rate (debt shield)", "label")
    put(ws, "D24", 0.21, "input", PCT)
    put(ws, "E24", "Assumption: US federal statutory rate", "note")

    # ---- Market data / capital structure
    section(ws, 26, "Market data & capital structure", 8)
    R, h = hist["rows"], hist["last"]
    basic = fin.shares_outstanding / MM if fin.shares_outstanding else (
        (g("diluted_shares") or 0) / MM / 1.0 if g("diluted_shares") else None)
    put(ws, "A27", "Current share price ($)", "label")
    put(ws, "D27", mkt.price, "input", PX, fill=None if mkt.price else YELLOW)
    put(ws, "E27", mkt.notes.get("price", "Yahoo Finance last price"), "note")
    put(ws, "A28", "Basic shares outstanding (mm)", "label")
    put(ws, "D28", basic, "input", NUM1, fill=None if basic else YELLOW)
    if fin.shares_outstanding:
        put(ws, "E28", f"10-K/10-Q cover page (dei:EntityCommonStockSharesOutstanding), as of {fin.shares_outstanding_date}", "note")
        put(ws, "A29", "Dilution ratio (diluted / basic)", "label")
        put(ws, "D29", f"=Historicals!{h}{R['dilution']}", "link", RATIO)
        put(ws, "E29", "Latest-year diluted / basic weighted-average shares (proxy for treasury-stock-method dilution)", "note")
    else:
        put(ws, "E28", "Cover-page count not in XBRL (multi-class issuer): latest diluted weighted-average shares used", "note")
        put(ws, "A29", "Dilution ratio (diluted / basic)", "label")
        put(ws, "D29", 1.0, "input", RATIO)
        put(ws, "E29", "Already diluted, so ratio = 1.0", "note")
    put(ws, "A30", "Diluted shares (mm)", "label", bold=True)
    put(ws, "D30", "=D28*D29", "formula", NUM1, bold=True)
    put(ws, "A31", "Total debt", "label")
    put(ws, "D31", f"=Historicals!{h}{R['total_debt']}", "link", NUM)
    put(ws, "E31", "Latest balance sheet; excludes operating leases", "note")
    put(ws, "A32", "Cash & short-term investments", "label")
    put(ws, "D32", f"=Historicals!{h}{R['cash']}+Historicals!{h}{R['st_investments']}", "link", NUM)
    put(ws, "E32", "Excludes long-term marketable securities (a judgment call; see README)", "note")
    put(ws, "A33", "Market capitalisation", "label")
    put(ws, "D33", "=D27*D30", "formula", NUM)
    put(ws, "A34", "Net debt / (net cash)", "label")
    put(ws, "D34", "=D31-D32", "formula", NUM)

    # ---- Terminal value
    section(ws, 36, "Terminal value & conventions", 8)
    put(ws, "A37", "Perpetuity growth rate", "label")
    put(ws, "D37", mkt.terminal_growth, "input", PCT)
    put(ws, "E37", "Assumption: at or below long-run nominal GDP growth (~2%-3%)", "note")
    put(ws, "A38", "Exit EV / EBITDA multiple", "label")
    if comps["has_peers"]:
        put(ws, "D38", f"=Comps!O{comps['median_row']}", "link", MULT)
        put(ws, "E38", "Linked to peer median EV/EBITDA on the Comps tab; overwrite with a blue hard-code to override", "note")
    else:
        put(ws, "D38", mkt.default_exit_multiple, "input", MULT, fill=YELLOW)
        put(ws, "E38", "No peers supplied: placeholder multiple", "note")
    put(ws, "A39", "Mid-year convention (1 = on, 0 = off)", "label")
    put(ws, "D39", 1, "input", '0')
    put(ws, "E39", "Cash flows arrive evenly through the year, so discount them half a year earlier", "note")

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 2
    ws.column_dimensions["C"].width = 12
    for c in PROJ_COLS:
        ws.column_dimensions[c].width = 11
    ws.freeze_panes = "A4"
    return {"growth": 12, "ebit_m": 13, "da": 14, "capex": 15, "nwc": 16, "tax": 17}


# --------------------------------------------------------------------- DCF
def _build_dcf(ws, fin: Financials, a, hist):
    h, R = hist["last"], hist["rows"]
    title(ws, f"{fin.name} ({fin.ticker}): Discounted Cash Flow",
          "$ in millions except per-share. Unlevered free cash flow discounted at WACC; "
          "terminal value by perpetuity growth and by exit multiple.")
    put(ws, "A4", "($mm)", "label", bold=True)
    put(ws, "C4", f"FY{hist['last_year']}A", "label")
    for i, c in enumerate(PROJ_COLS):
        put(ws, f"{c}4", f"FY{hist['last_year'] + 1 + i}E", "label")
    header_row(ws, 4, 1, 8)
    put(ws, "A5", "Projection year", "label", italic=True)
    put(ws, "C5", 0, "input", YEAR)
    for p, c in zip(["C"] + PROJ_COLS, PROJ_COLS):
        put(ws, f"{c}5", f"={p}5+1", "formula", YEAR)

    put(ws, "A6", "Revenue", "label", bold=True)
    put(ws, "C6", f"=Historicals!{h}{R['revenue']}", "link", NUM, bold=True)
    put(ws, "A7", "  % growth", "label", italic=True)
    put(ws, "C7", f"=Historicals!{h}{R['growth']}", "link", PCT)
    put(ws, "A8", "EBIT", "label")
    put(ws, "C8", f"=Historicals!{h}{R['ebit']}", "link", NUM)
    put(ws, "A9", "  % margin", "label", italic=True)
    put(ws, "C9", "=IF(C6=0,0,C8/C6)", "formula", PCT)
    put(ws, "A10", "Less: taxes on EBIT", "label")
    put(ws, "A11", "NOPAT", "label", bold=True)
    put(ws, "A12", "Plus: D&A", "label")
    put(ws, "C12", f"=Historicals!{h}{R['da']}", "link", NUM)
    put(ws, "A13", "Less: capital expenditures", "label")
    put(ws, "C13", f"=-Historicals!{h}{R['capex']}", "link", NUM)
    put(ws, "A14", "  Memo: operating NWC", "label", italic=True)
    put(ws, "C14", f"=Historicals!{h}{R['nwc']}", "link", NUM)
    put(ws, "A15", "Less: increase in NWC", "label")
    put(ws, "A16", "Unlevered free cash flow", "label", bold=True)
    put(ws, "A17", "  Memo: EBITDA", "label", italic=True)
    put(ws, "C17", "=C8+C12", "formula", NUM)
    for p, c in zip(["C"] + PROJ_COLS, PROJ_COLS):
        put(ws, f"{c}6", f"={p}6*(1+Assumptions!{c}{a['growth']})", "formula", NUM, bold=True)
        put(ws, f"{c}7", f"={c}6/{p}6-1", "formula", PCT)
        put(ws, f"{c}8", f"={c}6*Assumptions!{c}{a['ebit_m']}", "formula", NUM)
        put(ws, f"{c}9", f"=IF({c}6=0,0,{c}8/{c}6)", "formula", PCT)
        put(ws, f"{c}10", f"=-{c}8*Assumptions!{c}{a['tax']}", "formula", NUM)
        put(ws, f"{c}11", f"={c}8+{c}10", "formula", NUM, bold=True)
        put(ws, f"{c}12", f"={c}6*Assumptions!{c}{a['da']}", "formula", NUM)
        put(ws, f"{c}13", f"=-{c}6*Assumptions!{c}{a['capex']}", "formula", NUM)
        put(ws, f"{c}14", f"={c}6*Assumptions!{c}{a['nwc']}", "formula", NUM)
        put(ws, f"{c}15", f"=-({c}14-{p}14)", "formula", NUM)
        put(ws, f"{c}16", f"={c}11+{c}12+{c}13+{c}15", "formula", NUM, bold=True)
        put(ws, f"{c}17", f"={c}8+{c}12", "formula", NUM)
        put(ws, f"{c}19", f"={c}5-0.5*Assumptions!$D$39", "formula", '0.0_)')
        put(ws, f"{c}20", f"=1/(1+$D$35)^{c}19", "formula", RATIO)
        put(ws, f"{c}21", f"={c}16*{c}20", "formula", NUM, bold=True)
    top_border(ws, 11, 1, 8)
    top_border(ws, 16, 1, 8, MED)
    put(ws, "A19", "Discount period (years)", "label")
    put(ws, "A20", "Discount factor", "label")
    put(ws, "A21", "PV of unlevered FCF", "label", bold=True)

    # ---- WACC
    section(ws, 23, "WACC build (CAPM)", 8)
    rows = [
        (24, "Risk-free rate", "=Assumptions!D20", "link", PCT),
        (25, "Levered beta", "=Assumptions!D21", "link", '0.00_)'),
        (26, "Equity risk premium", "=Assumptions!D22", "link", PCT),
        (27, "Cost of equity = Rf + beta x ERP", "=D24+D25*D26", "formula", PCT),
        (28, "Pre-tax cost of debt", "=Assumptions!D23", "link", PCT),
        (29, "Marginal tax rate", "=Assumptions!D24", "link", PCT),
        (30, "After-tax cost of debt", "=D28*(1-D29)", "formula", PCT),
        (31, "Equity value (market cap)", "=Assumptions!D33", "link", NUM),
        (32, "Debt", "=Assumptions!D31", "link", NUM),
        (33, "Equity weight  E / (D + E)", "=IF(D31+D32=0,1,D31/(D31+D32))", "formula", PCT),
        (34, "Debt weight  D / (D + E)", "=1-D33", "formula", PCT),
        (35, "WACC", "=D33*D27+D34*D30", "formula", PCT),
    ]
    for r, lab, fx, kind, fmt in rows:
        put(ws, f"A{r}", lab, "label", bold=r == 35)
        put(ws, f"D{r}", fx, kind, fmt, bold=r == 35)
    ws["D35"].fill = OUTPUT
    top_border(ws, 35, 1, 4)

    # ---- Valuation (two terminal-value methods side by side)
    section(ws, 37, "Enterprise value to implied share price", 8)
    put(ws, "D37", "Perpetuity", "label", bold=True)
    put(ws, "E37", "Exit multiple", "label", bold=True)
    for c in "DE":
        ws[f"{c}37"].fill = SECTION
        ws[f"{c}37"].alignment = Alignment(horizontal="right")
    val = [
        (38, "Terminal-year FCF / EBITDA", "=H16", "=H17", NUM, NUM),
        (39, "Perpetuity growth / exit multiple", "=Assumptions!D37", "=Assumptions!D38", PCT, MULT),
        (40, "Terminal value (in year N)", "=IF($D$35<=D39,NA(),D38*(1+D39)/($D$35-D39))", "=E38*E39", NUM, NUM),
        (41, "Discount factor at year N", "=1/(1+$D$35)^$H$5", "=1/(1+$D$35)^$H$5", RATIO, RATIO),
        (42, "PV of terminal value", "=D40*D41", "=E40*E41", NUM, NUM),
        (43, "Sum of PV of FCF", "=SUM($D$21:$H$21)", "=SUM($D$21:$H$21)", NUM, NUM),
        (44, "Enterprise value", "=D42+D43", "=E42+E43", NUM, NUM),
        (45, "Less: total debt", "=-Assumptions!$D$31", "=-Assumptions!$D$31", NUM, NUM),
        (46, "Plus: cash & ST investments", "=Assumptions!$D$32", "=Assumptions!$D$32", NUM, NUM),
        (47, "Equity value", "=SUM(D44:D46)", "=SUM(E44:E46)", NUM, NUM),
        (48, "Diluted shares (mm)", "=Assumptions!$D$30", "=Assumptions!$D$30", NUM1, NUM1),
        (49, "Implied share price ($)", "=D47/D48", "=E47/E48", PX, PX),
        (50, "Current share price ($)", "=Assumptions!$D$27", "=Assumptions!$D$27", PX, PX),
        (51, "Upside / (downside)", "=IFERROR(D49/D50-1,\"n/a\")", "=IFERROR(E49/E50-1,\"n/a\")", PCT, PCT),
        (52, "PV of TV as % of EV", "=D42/D44", "=E42/E44", PCT, PCT),
        (53, "Cross-check: implied exit multiple / implied growth",
         "=IFERROR(D40/H17,\"NM\")", "=IFERROR((E40*$D$35-H16)/(E40+H16),\"NM\")", MULT, PCT),
    ]
    for r, lab, fd, fe, fmt_d, fmt_e in val:
        bold = r in (44, 47, 49)
        put(ws, f"A{r}", lab, "label", bold=bold)
        for c, fx, fmt in (("D", fd, fmt_d), ("E", fe, fmt_e)):
            kind = "link" if fx.startswith("=Assumptions") or fx.startswith("=-Assumptions") else "formula"
            put(ws, f"{c}{r}", fx, kind, fmt, bold=bold)
    for c in "DE":
        ws[f"{c}49"].fill = OUTPUT
    top_border(ws, 44, 1, 5)
    top_border(ws, 47, 1, 5)
    top_border(ws, 49, 1, 5, MED)
    ws["A53"].comment = Comment(
        "Sanity check. The perpetuity column shows the EV/EBITDA multiple its terminal value implies; "
        "the exit-multiple column shows the perpetual growth rate its multiple implies. "
        "If they look unreasonable, one of the two terminal assumptions is off.", "auto-valuation", width=320, height=110)

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 2
    for c in ["C"] + PROJ_COLS:
        ws.column_dimensions[c].width = 14
    ws.freeze_panes = "B5"
    return {"wacc": "DCF!$D$35", "price_pg": "DCF!D49", "price_exit": "DCF!E49"}


# ------------------------------------------------------------- Sensitivity
def _build_sensitivity(ws, dcf, a):
    title(ws, "Sensitivity Analysis: implied share price ($)",
          "Every cell is a live formula re-running the DCF at that WACC / terminal assumption. "
          "Change the step sizes (blue) to widen or narrow the grid. Shaded cell = base case.")
    pv = "SUMPRODUCT(DCF!$D$16:$H$16/(1+{w})^DCF!$D$19:$H$19)"
    bridge = "-Assumptions!$D$31+Assumptions!$D$32"
    shares = "Assumptions!$D$30"
    offsets = [-2, -1, 0, 1, 2]

    put(ws, "A4", "WACC step", "label"); put(ws, "C4", 0.005, "input", PCT)
    put(ws, "A5", "Terminal growth step", "label"); put(ws, "C5", 0.005, "input", PCT)
    put(ws, "A6", "Exit multiple step", "label"); put(ws, "C6", 1.0, "input", MULT)

    def grid(top, label_cols, col_header_fx, cell_fx, col_fmt):
        put(ws, f"B{top}", "WACC  ↓   /   " + label_cols + "  →", "label", bold=True)
        hdr = top + 1
        put(ws, f"B{hdr}", "", "label")
        for j, off in enumerate(offsets):
            c = L(3 + j)
            put(ws, f"{c}{hdr}", col_header_fx(off), "formula", col_fmt, bold=True)
        header_row(ws, hdr, 2, 7)
        for i, off in enumerate(offsets):
            r = hdr + 1 + i
            put(ws, f"B{r}", f"={dcf['wacc']}+({off})*$C$4", "formula", PCT, bold=True)
            ws[f"B{r}"].fill = SECTION
            for j in range(5):
                c = L(3 + j)
                put(ws, f"{c}{r}", cell_fx(f"$B{r}", f"{c}${hdr}"), "formula", PX)
                ws[f"{c}{r}"].border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
        ws[f"E{hdr + 3}"].fill = OUTPUT
        ws[f"E{hdr + 3}"].font = _font(BLACK, bold=True)
        return hdr + 1, hdr + 5

    # Perpetuity growth grid
    g_top, g_bot = grid(
        8, "Terminal growth",
        lambda off: f"=Assumptions!$D$37+({off})*$C$5",
        lambda w, gcell: (f"=IF({w}<={gcell},\"NM\",({pv.format(w=w)}+DCF!$H$16*(1+{gcell})/({w}-{gcell})"
                          f"/(1+{w})^DCF!$H$5{bridge})/{shares})"),
        PCT)
    # Exit multiple grid
    m_top, m_bot = grid(
        17, "Exit EV/EBITDA",
        lambda off: f"=Assumptions!$D$38+({off})*$C$6",
        lambda w, mcell: f"=({pv.format(w=w)}+DCF!$H$17*{mcell}/(1+{w})^DCF!$H$5{bridge})/{shares}",
        MULT)

    put(ws, "B26", "Check: base cells tie to DCF tab (should be 0.00)", "note")
    put(ws, "E26", f"=ROUND(E{g_top + 2}-{dcf['price_pg']},6)+ROUND(E{m_top + 2}-{dcf['price_exit']},6)", "formula", '0.00')

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 34
    for j in range(5):
        ws.column_dimensions[L(3 + j)].width = 12
    return {"pg": f"C{g_top}:G{g_bot}", "exit": f"C{m_top}:G{m_bot}"}


# ----------------------------------------------------------------- Summary
def _build_summary(ws, fin: Financials, a, dcf, sens, comps):
    title(ws, f"{fin.name} ({fin.ticker}): Valuation Summary",
          f"Built by auto-valuation from SEC EDGAR XBRL (CIK {fin.cik}). Open in Excel; all values are live formulas.")
    put(ws, "A4", "Valuation date", "label"); put(ws, "C4", "=Assumptions!D7", "link", DATE)
    put(ws, "A5", "Current share price", "label"); put(ws, "C5", "=Assumptions!D27", "link", PX)
    put(ws, "A6", "WACC", "label"); put(ws, "C6", f"={dcf['wacc']}", "link", PCT)
    put(ws, "A7", "Market cap ($mm)", "label"); put(ws, "C7", "=Assumptions!D33", "link", NUM)
    put(ws, "A8", "Net debt / (net cash) ($mm)", "label"); put(ws, "C8", "=Assumptions!D34", "link", NUM)

    hr = 10
    for i, hname in enumerate(["Methodology", "", "Low", "Base", "High", "vs. current"]):
        put(ws, f"{L(1 + i)}{hr}", hname, "label")
    header_row(ws, hr, 1, 6)
    lines = [
        ("DCF: perpetuity growth", f"=MIN(Sensitivity!{sens['pg']})", f"={dcf['price_pg']}", f"=MAX(Sensitivity!{sens['pg']})",
         "Low / high = range of the WACC x growth sensitivity grid"),
        ("DCF: exit multiple", f"=MIN(Sensitivity!{sens['exit']})", f"={dcf['price_exit']}", f"=MAX(Sensitivity!{sens['exit']})",
         "Low / high = range of the WACC x multiple sensitivity grid"),
    ]
    if comps["has_peers"]:
        e, p = comps["ev_row"], comps["pe_row"]
        lines += [
            ("Trading comps: EV / EBITDA", f"=Comps!D{e}", f"=Comps!E{e}", f"=Comps!F{e}", "25th / median / 75th percentile of peers"),
            ("Trading comps: P / E", f"=Comps!D{p}", f"=Comps!E{p}", f"=Comps!F{p}", "25th / median / 75th percentile of peers"),
        ]
    for i, (lab, lo, base, hi, note) in enumerate(lines):
        r = hr + 1 + i
        put(ws, f"A{r}", lab, "label", bold=True)
        put(ws, f"C{r}", lo, "link", PX)
        put(ws, f"D{r}", base, "link", PX, bold=True)
        put(ws, f"E{r}", hi, "link", PX)
        put(ws, f"F{r}", f"=IFERROR(D{r}/$C$5-1,\"n/a\")", "formula", PCT)
        put(ws, f"H{r}", note, "note")
        ws[f"D{r}"].fill = OUTPUT

    r = hr + len(lines) + 3
    put(ws, f"A{r}", "Colour legend", "label", bold=True)
    put(ws, f"A{r + 1}", "1,234", "input"); put(ws, f"C{r + 1}", "Blue: hard-coded input (from SEC / market data, or an assumption)", "label")
    put(ws, f"A{r + 2}", "1,234", "formula"); put(ws, f"C{r + 2}", "Black: formula on the same tab", "label")
    put(ws, f"A{r + 3}", "1,234", "link"); put(ws, f"C{r + 3}", "Green: link to another tab", "label")
    put(ws, f"A{r + 4}", "", "input", fill=YELLOW); put(ws, f"C{r + 4}", "Yellow fill: input that could not be sourced; fill in by hand", "label")

    r += 6
    put(ws, f"A{r}", "Data notes", "label", bold=True)
    for i, w in enumerate(fin.warnings or ["All required XBRL line items found for the target."]):
        put(ws, f"A{r + 1 + i}", "- " + w, "note")

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 2
    for c in "CDEF":
        ws.column_dimensions[c].width = 13
    ws.column_dimensions["H"].width = 55
