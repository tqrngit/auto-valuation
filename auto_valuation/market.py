"""Market inputs EDGAR does not have: share price, beta and the risk-free rate.

Uses Yahoo Finance's public chart endpoint (no API key). Every function
returns None on failure so the model still builds; the corresponding Excel
input is then highlighted yellow for you to fill in by hand.
"""
from __future__ import annotations

import json
import time
from pathlib import Path
from typing import List, Optional

import requests

from .edgar import CACHE_DIR

CHART_URL = "https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"
MARKET_TTL = 6 * 3600


def _chart(symbol: str, rng: str, interval: str) -> Optional[dict]:
    cache = CACHE_DIR / f"chart_{symbol.replace('^', 'IDX_')}_{rng}_{interval}.json"
    if cache.exists() and time.time() - cache.stat().st_mtime < MARKET_TTL:
        return json.loads(cache.read_text())
    try:
        r = requests.get(CHART_URL.format(symbol=symbol), params={"range": rng, "interval": interval},
                         headers={"User-Agent": "Mozilla/5.0 (auto-valuation)"}, timeout=20)
        r.raise_for_status()
        result = r.json()["chart"]["result"][0]
    except Exception:
        return None
    cache.parent.mkdir(parents=True, exist_ok=True)
    cache.write_text(json.dumps(result))
    return result


def share_price(ticker: str) -> Optional[float]:
    res = _chart(ticker.upper().replace(".", "-"), "5d", "1d")
    try:
        return float(res["meta"]["regularMarketPrice"])
    except Exception:
        return None


def risk_free_rate() -> Optional[float]:
    """10-year US Treasury yield (^TNX is quoted in percent)."""
    res = _chart("^TNX", "5d", "1d")
    try:
        return float(res["meta"]["regularMarketPrice"]) / 100.0
    except Exception:
        return None


def _monthly_closes(symbol: str) -> List[Optional[float]]:
    res = _chart(symbol, "5y", "1mo")
    try:
        return res["indicators"]["adjclose"][0]["adjclose"]
    except Exception:
        try:
            return res["indicators"]["quote"][0]["close"]
        except Exception:
            return []


def regression_beta(ticker: str, index: str = "^GSPC") -> Optional[float]:
    """Raw OLS beta of 5 years of monthly returns against the S&P 500.

    beta = Cov(r_stock, r_market) / Var(r_market)
    """
    s, m = _monthly_closes(ticker.upper().replace(".", "-")), _monthly_closes(index)
    n = min(len(s), len(m))
    s, m = s[-n:], m[-n:]
    rs, rm = [], []
    for i in range(1, n):
        if None in (s[i], s[i - 1], m[i], m[i - 1]):
            continue
        rs.append(s[i] / s[i - 1] - 1)
        rm.append(m[i] / m[i - 1] - 1)
    if len(rs) < 24:
        return None
    ms, mm = sum(rs) / len(rs), sum(rm) / len(rm)
    cov = sum((a - ms) * (b - mm) for a, b in zip(rs, rm)) / (len(rs) - 1)
    var = sum((b - mm) ** 2 for b in rm) / (len(rm) - 1)
    return cov / var if var else None
