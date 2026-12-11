"""Recalculate a generated workbook without Excel and report formula errors.

    pip install formulas
    python tools/recalc.py output/AAPL_valuation.xlsx

Uses the `formulas` package (a pure-Python Excel engine). Returns a dict
{(sheet, cell): value} so other tools (render_preview.py) can reuse it.
"""
from __future__ import annotations

import re
import sys

import formulas


def recalc(path: str) -> dict:
    xl = formulas.ExcelModel().loads(path).finish()
    sol = xl.calculate()
    out = {}
    for key, val in sol.items():
        m = re.match(r"'?\[(.+?)\](.+?)'?!([A-Z]+\d+)$", key)
        if not m:
            continue
        v = val.value[0, 0] if hasattr(val, "value") else val
        out[(m.group(2).upper(), m.group(3))] = v
    return out


def errors(values: dict) -> list:
    bad = []
    for k, v in values.items():
        s = str(v)
        if s.startswith("#") and s not in ("#EMPTY",):
            bad.append((k, s))
    return bad


if __name__ == "__main__":
    vals = recalc(sys.argv[1])
    errs = errors(vals)
    print(f"{len(vals)} cells evaluated, {len(errs)} errors")
    for k, s in sorted(errs)[:50]:
        print(" ", k, s)
    sys.exit(1 if errs else 0)
