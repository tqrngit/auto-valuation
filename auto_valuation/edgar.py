"""SEC EDGAR XBRL "companyfacts" client.

The companyfacts endpoint returns every XBRL fact a company has ever filed,
grouped by taxonomy (us-gaap, dei, ...) -> tag -> unit -> list of facts.
Each fact carries the period (start/end), the value, the form it came from
(10-K, 10-Q, ...) and the date it was filed.

This module:
  1. Resolves a ticker to a 10-digit CIK (SEC's company_tickers.json).
  2. Downloads companyfacts with a compliant User-Agent and caches it on disk.
  3. Maps a priority list of XBRL tags onto the line items a DCF needs, keeping
     annual (10-K) values only, and records which tag fed each number.
  4. Degrades gracefully: a missing line item becomes None plus a warning,
     never an exception.
"""
from __future__ import annotations

import json
import os
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import requests

TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
FACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"

# SEC asks automated clients to identify themselves ("Company Name email").
# Set SEC_USER_AGENT to your own name and email before heavy use.
DEFAULT_USER_AGENT = "auto-valuation research tool admin@example.com"

CACHE_DIR = Path(os.environ.get("AUTO_VALUATION_CACHE", Path(__file__).resolve().parent.parent / ".cache"))
FACTS_TTL = 24 * 3600          # companyfacts change when a company files
TICKERS_TTL = 7 * 24 * 3600    # ticker -> CIK map rarely changes

ANNUAL_FORMS = ("10-K", "10-K/A", "20-F", "20-F/A", "40-F", "40-F/A", "10-KT")

# --------------------------------------------------------------------------
# Tag map. Order matters: the first tag with a value for a given period wins.
# Companies switch tags over time (e.g. "SalesRevenueNet" was replaced by
# "RevenueFromContractWithCustomerExcludingAssessedTax" under ASC 606), so we
# merge per period rather than picking one tag for the whole history.
# --------------------------------------------------------------------------
DURATION_TAGS: Dict[str, Sequence[str]] = {
    "revenue": (
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues",
        "SalesRevenueNet",
        "RevenueFromContractWithCustomerIncludingAssessedTax",
        "SalesRevenueGoodsNet",
        "SalesRevenueServicesNet",
    ),
    "ebit": ("OperatingIncomeLoss",),
    "pretax_income": (
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesDomestic",
    ),
    "tax_expense": ("IncomeTaxExpenseBenefit",),
    "net_income": ("NetIncomeLoss", "ProfitLoss", "NetIncomeLossAvailableToCommonStockholdersBasic"),
    "interest_expense": (
        "InterestExpense",
        "InterestExpenseNonoperating",
        "InterestExpenseDebt",
        "InterestAndDebtExpense",
    ),
    "da": (
        "DepreciationDepletionAndAmortization",
        "DepreciationAndAmortization",
        "DepreciationAmortizationAndAccretionNet",
        "DepreciationAmortizationAndOther",
        "Depreciation",
    ),
    "capex": (
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "PaymentsToAcquireProductiveAssets",
        "PaymentsForCapitalImprovements",
        "PaymentsToAcquireOtherPropertyPlantAndEquipment",
    ),
}

# Per-share and share-count durations use non-USD units.
EPS_TAGS = ("EarningsPerShareDiluted", "EarningsPerShareBasicAndDiluted", "EarningsPerShareBasic")
DILUTED_SHARES_TAGS = ("WeightedAverageNumberOfDilutedSharesOutstanding",)
BASIC_SHARES_TAGS = ("WeightedAverageNumberOfSharesOutstandingBasic",)

INSTANT_TAGS: Dict[str, Sequence[str]] = {
    "cash": (
        "CashAndCashEquivalentsAtCarryingValue",
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
        "Cash",
    ),
    "st_investments": (
        "MarketableSecuritiesCurrent",
        "ShortTermInvestments",
        "AvailableForSaleSecuritiesDebtSecuritiesCurrent",
        "AvailableForSaleSecuritiesCurrent",
    ),
    "current_assets": ("AssetsCurrent",),
    "current_liabilities": ("LiabilitiesCurrent",),
    # "DebtCurrent" already includes commercial paper / short-term borrowings.
    "debt_current_total": ("DebtCurrent", "LongTermDebtAndCapitalLeaseObligationsCurrent"),
    "ltd_current": ("LongTermDebtCurrent",),
    "commercial_paper": ("CommercialPaper",),
    "st_borrowings": ("ShortTermBorrowings", "OtherShortTermBorrowings"),
    "ltd_noncurrent": (
        "LongTermDebtNoncurrent",
        "LongTermDebtAndCapitalLeaseObligations",
        "LongTermNotesPayable",
        "SeniorLongTermNotes",
    ),
    "ltd_total": ("LongTermDebt",),
}


@dataclass
class Financials:
    ticker: str
    cik: str
    name: str
    fiscal_year_ends: List[str]                       # ISO dates, oldest -> newest
    data: Dict[str, Dict[str, Optional[float]]]       # item -> {fy_end: value}
    sources: Dict[str, Dict[str, str]]                # item -> {fy_end: xbrl tag}
    shares_outstanding: Optional[float] = None        # latest cover-page count
    shares_outstanding_date: Optional[str] = None
    warnings: List[str] = field(default_factory=list)

    def get(self, item: str, fy_end: str) -> Optional[float]:
        return self.data.get(item, {}).get(fy_end)

    def latest(self, item: str) -> Optional[float]:
        return self.get(item, self.fiscal_year_ends[-1])

    @staticmethod
    def label(fy_end: str) -> str:
        return "FY" + fy_end[:4]


# --------------------------------------------------------------------------
# HTTP + cache
# --------------------------------------------------------------------------
def _session() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": os.environ.get("SEC_USER_AGENT", DEFAULT_USER_AGENT),
        "Accept-Encoding": "gzip, deflate",
    })
    return s


_last_call = [0.0]


def _get_json(url: str, cache_file: Path, ttl: int, refresh: bool = False) -> dict:
    if not refresh and cache_file.exists() and time.time() - cache_file.stat().st_mtime < ttl:
        return json.loads(cache_file.read_text())
    # SEC fair-access limit is 10 requests/second; stay well under it.
    wait = 0.15 - (time.time() - _last_call[0])
    if wait > 0:
        time.sleep(wait)
    resp = _session().get(url, timeout=30)
    _last_call[0] = time.time()
    if resp.status_code == 404:
        raise LookupError(f"SEC returned 404 for {url}")
    resp.raise_for_status()
    payload = resp.json()
    cache_file.parent.mkdir(parents=True, exist_ok=True)
    cache_file.write_text(json.dumps(payload))
    return payload


def resolve_cik(ticker: str, refresh: bool = False) -> Tuple[str, str]:
    """Return (10-digit CIK, company name) for a ticker."""
    table = _get_json(TICKERS_URL, CACHE_DIR / "company_tickers.json", TICKERS_TTL, refresh)
    t = ticker.upper().replace(".", "-")
    for row in table.values():
        if row["ticker"].upper() == t:
            return str(row["cik_str"]).zfill(10), row["title"]
    raise LookupError(f"Ticker {ticker!r} not found in SEC company_tickers.json")


def fetch_companyfacts(cik: str, refresh: bool = False) -> dict:
    return _get_json(FACTS_URL.format(cik=cik), CACHE_DIR / f"companyfacts_{cik}.json", FACTS_TTL, refresh)


# --------------------------------------------------------------------------
# Fact extraction
# --------------------------------------------------------------------------
def _days(start: str, end: str) -> int:
    return (date.fromisoformat(end) - date.fromisoformat(start)).days


def _annual_series(facts: dict, tag: str, units: Sequence[str], instant: bool,
                   taxonomy: str = "us-gaap") -> Dict[str, float]:
    """{period_end: value} from annual filings; latest-filed value wins (captures restatements)."""
    node = facts.get("facts", {}).get(taxonomy, {}).get(tag)
    if not node:
        return {}
    best: Dict[str, Tuple[str, float]] = {}
    for unit in units:
        for f in node.get("units", {}).get(unit, []):
            if f.get("form") not in ANNUAL_FORMS:
                continue
            if instant:
                if "start" in f:
                    continue
            else:
                # A 10-K also contains quarterly breakdowns; keep ~12-month durations only.
                if "start" not in f or not 350 <= _days(f["start"], f["end"]) <= 380:
                    continue
            end, filed = f["end"], f.get("filed", "")
            if end not in best or filed > best[end][0]:
                best[end] = (filed, float(f["val"]))
    return {end: v for end, (_, v) in best.items()}


def _merge(facts: dict, tags: Sequence[str], units: Sequence[str], instant: bool
           ) -> Tuple[Dict[str, float], Dict[str, str]]:
    values: Dict[str, float] = {}
    source: Dict[str, str] = {}
    for tag in tags:
        for end, v in _annual_series(facts, tag, units, instant).items():
            if end not in values:
                values[end] = v
                source[end] = tag
    return values, source


def _latest_cover_shares(facts: dict) -> Tuple[Optional[float], Optional[str]]:
    """dei:EntityCommonStockSharesOutstanding from the most recent filing.

    Multi-class issuers (GOOGL, META) report one fact per class in the same
    filing, so we sum all facts from the latest accession number.
    """
    node = facts.get("facts", {}).get("dei", {}).get("EntityCommonStockSharesOutstanding")
    if not node:
        return None, None
    rows = node.get("units", {}).get("shares", [])
    if not rows:
        return None, None
    latest = max(rows, key=lambda r: (r.get("filed", ""), r["end"]))
    same = [r for r in rows if r.get("accn") == latest.get("accn") and r["end"] == latest["end"]]
    return float(sum(r["val"] for r in same)), latest["end"]


def _match(series: Dict[str, float], target_end: str, tolerance_days: int = 10) -> Tuple[Optional[float], Optional[str]]:
    """Find the value whose period end is within a few days of target (52/53-week years)."""
    if target_end in series:
        return series[target_end], target_end
    t = date.fromisoformat(target_end)
    for end, v in series.items():
        if abs((date.fromisoformat(end) - t).days) <= tolerance_days:
            return v, end
    return None, None


def load_financials(ticker: str, years: int = 6, refresh: bool = False) -> Financials:
    cik, name = resolve_cik(ticker, refresh)
    facts = fetch_companyfacts(cik, refresh)
    name = facts.get("entityName", name)
    warnings: List[str] = []

    raw: Dict[str, Dict[str, float]] = {}
    src: Dict[str, Dict[str, str]] = {}
    for item, tags in DURATION_TAGS.items():
        raw[item], src[item] = _merge(facts, tags, ("USD",), instant=False)
    raw["eps_diluted"], src["eps_diluted"] = _merge(facts, EPS_TAGS, ("USD/shares",), instant=False)
    raw["diluted_shares"], src["diluted_shares"] = _merge(facts, DILUTED_SHARES_TAGS, ("shares",), instant=False)
    raw["basic_shares"], src["basic_shares"] = _merge(facts, BASIC_SHARES_TAGS, ("shares",), instant=False)
    for item, tags in INSTANT_TAGS.items():
        raw[item], src[item] = _merge(facts, tags, ("USD",), instant=True)

    # Fiscal-year spine: every annual period end seen for revenue, net income or EBIT.
    # (A union, because some filers stop using a revenue tag; e.g. banks after 2019.)
    # Ends within 10 days of each other are the same fiscal year (52/53-week calendars).
    spine: List[str] = []
    for end in sorted(set(raw["revenue"]) | set(raw["net_income"]) | set(raw["ebit"])):
        if spine and (date.fromisoformat(end) - date.fromisoformat(spine[-1])).days <= 10:
            continue
        spine.append(end)
    if not spine:
        raise LookupError(f"{ticker}: no annual revenue, EBIT or net income facts found in XBRL")
    fy_ends = spine[-years:]
    # Balance-sheet items need one extra prior year-end to compute the change in NWC.
    prior_end = spine[-years - 1] if len(spine) > years else None

    data: Dict[str, Dict[str, Optional[float]]] = {}
    sources: Dict[str, Dict[str, str]] = {}
    all_ends = ([prior_end] if prior_end else []) + fy_ends
    for item, series in raw.items():
        data[item], sources[item] = {}, {}
        for end in all_ends:
            v, matched = _match(series, end)
            data[item][end] = v
            if matched:
                sources[item][end] = src[item][matched]

    # ---- Derived / fallback line items ---------------------------------
    for end in all_ends:
        # EBIT fallback: pre-tax income + interest expense.
        if data["ebit"].get(end) is None and data["pretax_income"].get(end) is not None:
            data["ebit"][end] = data["pretax_income"][end] + (data["interest_expense"].get(end) or 0.0)
            sources["ebit"][end] = "derived: pretax income + interest expense"
            if end in fy_ends:
                warnings.append(f"EBIT for {Financials.label(end)} derived from pre-tax income + interest (no OperatingIncomeLoss tag)")

        # Debt: current portion. Prefer one all-in tag to avoid double counting.
        cur = data["debt_current_total"].get(end)
        cur_src = sources["debt_current_total"].get(end)
        if cur is None:
            parts = [data[k].get(end) for k in ("ltd_current", "commercial_paper", "st_borrowings")]
            if any(p is not None for p in parts):
                cur = sum(p or 0.0 for p in parts)
                cur_src = "sum: LongTermDebtCurrent + CommercialPaper + ShortTermBorrowings"
        noncur = data["ltd_noncurrent"].get(end)
        noncur_src = sources["ltd_noncurrent"].get(end)
        if noncur is None and data["ltd_total"].get(end) is not None:
            noncur = data["ltd_total"][end] - (data["ltd_current"].get(end) or 0.0)
            noncur_src = "derived: LongTermDebt - LongTermDebtCurrent"
        data.setdefault("debt_current", {})[end] = cur
        data.setdefault("debt_noncurrent", {})[end] = noncur
        sources.setdefault("debt_current", {})[end] = cur_src or ""
        sources.setdefault("debt_noncurrent", {})[end] = noncur_src or ""

    # ---- Warnings for anything still missing in the latest year ----------
    must_have = {
        "revenue": "Revenue", "ebit": "EBIT", "da": "D&A", "capex": "Capex",
        "current_assets": "Current assets", "current_liabilities": "Current liabilities",
        "cash": "Cash", "diluted_shares": "Diluted shares", "eps_diluted": "Diluted EPS",
    }
    tried = {**DURATION_TAGS, **INSTANT_TAGS, "eps_diluted": EPS_TAGS, "diluted_shares": DILUTED_SHARES_TAGS}
    for item, label in must_have.items():
        missing = [Financials.label(e) for e in fy_ends if data[item].get(e) is None]
        if missing:
            warnings.append(f"{label}: no XBRL value for {', '.join(missing)} (tried {', '.join(tried[item])})")
    if data["current_assets"].get(fy_ends[-1]) is None and data["current_liabilities"].get(fy_ends[-1]) is None:
        warnings.insert(0, "No classified balance sheet (typical of banks/insurers): an unlevered DCF is not "
                           "meaningful here because debt is operating, not financing. Use P/E, P/TBV or a dividend discount model.")
    if data["debt_current"].get(fy_ends[-1]) is None and data["debt_noncurrent"].get(fy_ends[-1]) is None:
        warnings.append("Debt: no debt tags found for latest year; treated as zero (check the 10-K)")

    shares, shares_date = _latest_cover_shares(facts)
    if shares is None:
        warnings.append("Cover-page shares outstanding missing; using latest diluted weighted-average shares")

    fin = Financials(
        ticker=ticker.upper(), cik=cik, name=name, fiscal_year_ends=fy_ends,
        data=data, sources=sources, shares_outstanding=shares,
        shares_outstanding_date=shares_date, warnings=warnings,
    )
    fin.prior_end = prior_end  # type: ignore[attr-defined]
    return fin
