#!/usr/bin/env python3
"""auto-valuation: ticker in, banker-style Excel DCF + comps out.

    python main.py AAPL --peers MSFT GOOGL META AMZN
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from auto_valuation import market
from auto_valuation.edgar import load_financials
from auto_valuation.excel import MarketInputs, Peer, build_workbook, diluted_shares_mm


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Build an Excel DCF + trading comps model from SEC EDGAR data.")
    p.add_argument("ticker", help="Target company ticker, e.g. AAPL")
    p.add_argument("--peers", nargs="*", default=[], help="4-5 peer tickers for the comps tab")
    p.add_argument("-o", "--output", help="Output .xlsx path (default: output/<TICKER>_valuation.xlsx)")
    p.add_argument("--years", type=int, default=6, help="Fiscal years of history to pull (default 6)")
    p.add_argument("--erp", type=float, default=0.055, help="Equity risk premium (default 0.055)")
    p.add_argument("--terminal-growth", type=float, default=0.025, help="Perpetuity growth (default 0.025)")
    p.add_argument("--price", type=float, help="Override the target's share price")
    p.add_argument("--beta", type=float, help="Override the regression beta")
    p.add_argument("--rf", type=float, help="Override the risk-free rate, e.g. 0.043")
    p.add_argument("--refresh", action="store_true", help="Ignore the on-disk cache and re-download")
    return p.parse_args(argv)


def main(argv=None) -> int:
    args = parse_args(argv)
    ticker = args.ticker.upper()
    peers_t = [t.upper() for t in args.peers if t.upper() != ticker]
    if peers_t and not 4 <= len(peers_t) <= 5:
        print(f"note: {len(peers_t)} peers given; 4-5 is typical for a comps set", file=sys.stderr)

    print(f"[1/4] Pulling SEC XBRL financials for {ticker} ...")
    fin = load_financials(ticker, years=args.years, refresh=args.refresh)
    print(f"      {fin.name} (CIK {fin.cik}), fiscal years {fin.fiscal_year_ends[0]} to {fin.fiscal_year_ends[-1]}")

    print("[2/4] Market data (price, beta, risk-free rate) ...")
    notes = {}
    price = args.price if args.price is not None else market.share_price(ticker)
    if args.price is not None:
        notes["price"] = "User override (--price)"
    beta = args.beta if args.beta is not None else market.regression_beta(ticker)
    if args.beta is not None:
        notes["beta"] = "User override (--beta)"
    rf = args.rf if args.rf is not None else market.risk_free_rate()
    if args.rf is not None:
        notes["rf"] = "User override (--rf)"
    mkt = MarketInputs(price=price, beta=beta, risk_free=rf, erp=args.erp,
                       terminal_growth=args.terminal_growth, notes=notes)
    for label, v in (("price", price), ("beta", beta), ("risk-free", rf)):
        print(f"      {label:10s} {v if v is not None else 'UNAVAILABLE (cell left yellow)'}")

    print(f"[3/4] Peers: {', '.join(peers_t) or 'none'}")
    peers = []
    for t in peers_t:
        try:
            pf = load_financials(t, years=2, refresh=args.refresh)
        except Exception as exc:  # one bad peer should not kill the model
            print(f"      skipping {t}: {exc}", file=sys.stderr)
            continue
        shares, note = diluted_shares_mm(pf)
        peers.append(Peer(fin=pf, price=market.share_price(t), diluted_shares_mm=shares, shares_note=note))
        for w in pf.warnings:
            fin.warnings.append(f"[{t}] {w}")

    out = Path(args.output or f"output/{ticker}_valuation.xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    print(f"[4/4] Writing {out} ...")
    build_workbook(fin, mkt, peers, str(out))
    if fin.warnings:
        print("Data notes:")
        for w in fin.warnings:
            print("  -", w)
    print(f"Done: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
