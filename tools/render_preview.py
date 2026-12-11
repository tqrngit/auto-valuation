"""Render sheets of a generated workbook to PNG (for the README) without Excel.

    pip install formulas
    python tools/render_preview.py output/AAPL_valuation.xlsx docs/img

Recalculates with tools/recalc.py, writes one HTML page per sheet that
reproduces fonts, colours, fills, borders and number formats, then asks
headless Google Chrome to screenshot each page.
"""
from __future__ import annotations

import datetime as dt
import html
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).parent))
from recalc import recalc  # noqa: E402

CHROME = os.environ.get("CHROME", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
SHEETS = {"Summary": (1100, 620), "DCF": (1100, 1130), "Sensitivity": (900, 560), "Comps": (1750, 700),
          "Assumptions": (1150, 860), "Historicals": (1400, 1000)}


def fmt(v, nf: str):
    if v is None or v == "":
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%Y-%m-%d")
    if not isinstance(v, (int, float)):
        return str(v)
    if "yyyy" in nf:
        return (dt.date(1899, 12, 30) + dt.timedelta(days=int(v))).isoformat()
    if nf in ("General", "0", "0_)") or nf.startswith("0_"):
        return f"{v:,.0f}" if abs(v) >= 1000 or float(v).is_integer() else f"{v:g}"
    if abs(v) < 1e-9 and '"-"' in nf:
        return "-"
    neg, a = v < 0, abs(v)
    if "%" in nf:
        s = f"{a * 100:.1f}%"
    elif '"x"' in nf:
        s = f"{a:.1f}x"
    elif "$" in nf:
        s = f"${a:,.2f}"
    elif "0.000" in nf:
        s = f"{a:.3f}"
    elif "0.00" in nf:
        s = f"{a:.2f}"
    elif "0.0" in nf:
        s = f"{a:,.1f}"
    else:
        s = f"{a:,.0f}"
    return f"({s})" if neg and "(" in nf else ("-" + s if neg else s)


def render(path: str, outdir: str):
    vals = recalc(path)
    wb = load_workbook(path)
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    profile = tempfile.mkdtemp(prefix="av-chrome-")  # separate profile: works while Chrome is open
    for name, (w, h) in SHEETS.items():
        ws = wb[name]
        rows = []
        max_col = ws.max_column
        widths = [(ws.column_dimensions[get_column_letter(c)].width or 9) * 7.2 for c in range(1, max_col + 1)]
        for r in range(1, ws.max_row + 1):
            tds = []
            for c in range(1, max_col + 1):
                cell = ws.cell(row=r, column=c)
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    v = vals.get((name.upper(), cell.coordinate))
                    if hasattr(v, "item"):
                        v = v.item()
                text = fmt(v, cell.number_format)
                st = [f"color:#{(cell.font.color.rgb if cell.font and cell.font.color and isinstance(cell.font.color.rgb, str) else 'FF000000')[-6:]}"]
                if cell.font.bold: st.append("font-weight:bold")
                if cell.font.italic: st.append("font-style:italic")
                if cell.font.size and cell.font.size > 11: st.append(f"font-size:{cell.font.size + 4}px")
                if cell.fill and cell.fill.fill_type == "solid":
                    st.append(f"background:#{cell.fill.fgColor.rgb[-6:]}")
                num = isinstance(v, (int, float)) and not isinstance(v, bool)
                align = cell.alignment.horizontal or ("right" if num else "left")
                st.append(f"text-align:{align}")
                if cell.alignment.wrap_text:
                    st.append("white-space:normal;line-height:13px")
                elif not num and text:
                    st.append("overflow:visible;position:relative;z-index:1")  # spill like Excel
                b = cell.border
                if b.top and b.top.style: st.append(f"border-top:{2 if b.top.style == 'medium' else 1}px solid #444")
                if b.left and b.left.style: st.append("border-left:1px solid #999;border-right:1px solid #999;border-bottom:1px solid #999")
                tds.append(f'<td style="{";".join(st)}">{html.escape(text)}</td>')
            rows.append("<tr>" + "".join(tds) + "</tr>")
        cols = "".join(f'<col style="width:{x:.0f}px">' for x in widths)
        page = f"""<html><head><meta charset="utf-8"><style>
body{{margin:0;padding:14px;background:#fff;font-family:Arial,Helvetica,sans-serif;font-size:12px}}
table{{border-collapse:collapse;table-layout:fixed}} td{{padding:2px 5px;height:17px;white-space:nowrap;overflow:hidden}}
.tab{{display:inline-block;padding:3px 12px;margin-bottom:8px;border:1px solid #bbb;border-bottom:none;background:#f3f3f3;font-weight:bold}}
</style></head><body><div class="tab">{name}</div><table style="width:{sum(widths):.0f}px">{cols}{''.join(rows)}</table></body></html>"""
        hp = out / f"_{name}.html"
        hp.write_text(page)
        png = out / f"{name.lower()}.png"
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--hide-scrollbars", f"--user-data-dir={profile}",
                        f"--window-size={w},{h}", f"--screenshot={png.resolve()}", hp.resolve().as_uri()],
                       check=True, capture_output=True)
        hp.unlink()
        print("wrote", png)


if __name__ == "__main__":
    render(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "docs/img")
