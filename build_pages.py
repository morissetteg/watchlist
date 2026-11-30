#!/usr/bin/env python3
"""Build one TradingView chart page per watchlist tab from the published Google Sheet.

Reads every tab whose column E header is "Market Cap" (equity tabs, sorted by market cap)
plus the tabs named in EXTRA_TABS (no market cap, kept in sheet order), and writes
<tab>.html plus an index.html into the output folder. Pages follow the sheet's tab order.

Usage:
    python build_pages.py --out ./watchlist-pages
    python build_pages.py --source watchlist.xlsx --out ./watchlist-pages   # local file instead
"""
import argparse
import html
import io
import json
import urllib.request
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

SHEET_XLSX = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vQWZEUeoRauMtLXrP6HqdZOXiH55q-"
              "H84BnaUqmJcf0Si5JzIW6wdnRONeCyNyF9lWWgcuYCcTiz69T/pub?output=xlsx")
CAD_PREFIXES = {"TSE", "CVE", "NEO", "CNSX"}  # GoogleFinance prefixes quoted in CAD
# Tabs without a Market Cap column to include anyway (lowercase tab names).
EXTRA_TABS = {"indices", "forex", "etf"}
# Display names for tabs that shouldn't just be title-cased.
DISPLAY_NAMES = {"etf": "ETF", "ai": "AI", "vtol": "VTOL"}

PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Condensed:wght@400;600&display=swap" rel="stylesheet">
<style>
  :root {
    color-scheme: dark;
    --bg: #000000; --card: #0d0d0d; --ink: #f2f2f2; --muted: #8c8c8c;
    --rule: #262626; --accent: #ffffff;
    --chart-min: 700px;   /* minimum chart width: change this to adjust columns */
  }
  * { box-sizing: border-box; }
  body { margin: 0; background: var(--bg); color: var(--ink);
         font-family: "IBM Plex Sans Condensed", "Arial Narrow", system-ui, sans-serif; }
  nav.sectors { display: flex; flex-wrap: wrap; gap: 6px; padding: 16px 24px 0; }
  nav.sectors a { padding: 6px 12px; border: 1px solid var(--rule); border-radius: 6px;
                  background: var(--card); color: var(--ink); text-decoration: none; font-size: 0.9rem; }
  nav.sectors a:hover { border-color: var(--accent); }
  nav.sectors a[aria-current="page"] { background: var(--accent); color: var(--bg); border-color: var(--accent); }
  header.page { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center;
                gap: 12px; padding: 24px 24px 4px; }
  header.page h1 { margin: 0; font-size: 1.6rem; font-weight: 600; }
  .tf { display: inline-flex; border: 1px solid var(--rule); border-radius: 6px; overflow: hidden; }
  .tf button { font: inherit; font-size: 0.95rem; padding: 6px 16px; border: 0; cursor: pointer;
               background: var(--card); color: var(--ink); }
  .tf button + button { border-left: 1px solid var(--rule); }
  .tf button:hover { background: #1a1a1a; }
  .tf button[aria-pressed="true"] { background: var(--accent); color: var(--bg); }
  .tf button:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
  .tf small { color: inherit; opacity: 0.7; margin-left: 4px; }
  @media (max-width: 600px) {
    header.page { grid-template-columns: 1fr; justify-items: center; }
  }
  .grid { display: grid; gap: 20px; padding: 16px 24px 24px;
          grid-template-columns: repeat(auto-fill, minmax(min(var(--chart-min), 100%), 1fr)); }
  .card { background: var(--card); border: 1px solid var(--rule); border-top: 2px solid var(--accent);
          border-radius: 6px; overflow: hidden; }
  .card .head { display: flex; align-items: baseline; gap: 12px; padding: 12px 16px;
                border-bottom: 1px solid var(--rule); }
  .ticker { font-weight: 600; font-size: 1.25rem; color: var(--accent); }
  .name { font-size: 1rem; flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .cap { font-size: 0.95rem; color: var(--muted); white-space: nowrap; }
  .chart { height: 420px; }
  .chart .tradingview-widget-container, .chart .tradingview-widget-container__widget { height: 100%; width: 100%; }
  footer { padding: 0 24px 32px; color: var(--muted); font-size: 0.85rem; }
</style>
</head>
<body>
<nav class="sectors">
__NAV__
</nav>
<header class="page">
  <h1>__TITLE__</h1>
  <div class="tf" role="group" aria-label="Chart resolution">
    <button type="button" data-tf="1D" aria-pressed="true">1D <small>80 days</small></button>
    <button type="button" data-tf="1W" aria-pressed="false">1W <small>2 years</small></button>
  </div>
  <span></span>
</header>
<main class="grid" id="grid"></main>
<footer>__FOOTER__</footer>
<script>
  const stocks = __DATA__;
  const HAS_CAPS = __HAS_CAPS__;
  // TradingView's widget only accepts fixed ranges; 3M is the closest to 80 days.
  const TF = {
    "1D": { interval: "D", range: "3M" },
    "1W": { interval: "W", range: "24M" }
  };
  const fmtCap = s => {
    if (s.cap == null) return "n/a";
    const v = s.cap / 1e9, cur = s.cur === "CAD" ? "C$" : "US$";
    return v >= 1 ? cur + v.toFixed(1) + "B" : cur + Math.round(v * 1000) + "M";
  };
  const esc = x => String(x).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));

  const grid = document.getElementById("grid");
  const holders = stocks.map(s => {
    const card = document.createElement("section");
    card.className = "card";
    card.innerHTML = `
      <div class="head">
        <span class="ticker">${esc(s.t)}</span>
        <span class="name" title="${esc(s.name)}">${esc(s.name)}</span>
        ${HAS_CAPS ? `<span class="cap">Mkt cap ≈ ${fmtCap(s)}</span>` : ""}
      </div>
      <div class="chart"><div class="tradingview-widget-container"></div></div>`;
    grid.appendChild(card);
    return { s, box: card.querySelector(".tradingview-widget-container") };
  });

  function render(tf) {
    const { interval, range } = TF[tf];
    holders.forEach(({ s, box }) => {
      box.innerHTML = '<div class="tradingview-widget-container__widget"></div>';
      const script = document.createElement("script");
      script.src = "https://s3.tradingview.com/external-embedding/embed-widget-advanced-chart.js";
      script.async = true;
      script.innerHTML = JSON.stringify({
        autosize: true, symbol: s.tv, interval, range, timezone: "America/Toronto",
        theme: "dark", backgroundColor: "#0d0d0d", gridColor: "rgba(255, 255, 255, 0.06)",
        style: "1", locale: "en", hide_top_toolbar: true, hide_legend: false, hide_side_toolbar: true,
        allow_symbol_change: false, save_image: false, withdateranges: false, details: false,
        calendar: false, support_host: "https://www.tradingview.com"
      });
      box.appendChild(script);
    });
  }

  const buttons = document.querySelectorAll(".tf button");
  buttons.forEach(b => b.addEventListener("click", () => {
    if (b.getAttribute("aria-pressed") === "true") return;
    buttons.forEach(x => x.setAttribute("aria-pressed", x === b ? "true" : "false"));
    render(b.dataset.tf);
  }));
  render("1D");
</script>
</body>
</html>
"""

INDEX = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Watchlists</title>
<style>
  :root { color-scheme: dark; }
  body { margin: 0; padding: 28px 24px; background: #000; color: #f2f2f2;
         font-family: "IBM Plex Sans Condensed", "Arial Narrow", system-ui, sans-serif; }
  h1 { font-size: 1.6rem; font-weight: 600; margin: 0 0 16px; }
  ul { list-style: none; padding: 0; display: grid; gap: 8px;
       grid-template-columns: repeat(auto-fill, minmax(180px, 1fr)); }
  a { display: block; padding: 10px 14px; border: 1px solid #262626; border-radius: 6px;
      background: #0d0d0d; color: #fff; text-decoration: none; }
  a:hover { border-color: #fff; }
  span { color: #8c8c8c; }
</style></head><body>
<h1>Watchlists</h1>
<ul>
__LINKS__
</ul>
</body></html>
"""


def load(source):
    if source.startswith("http"):
        with urllib.request.urlopen(source) as r:
            data = io.BytesIO(r.read())
        return load_workbook(data, data_only=True)
    return load_workbook(source, data_only=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", default=SHEET_XLSX)
    ap.add_argument("--out", default="watchlist-pages")
    ap.add_argument("--usdcad", type=float, default=1.38, help="FX rate used only for sorting")
    args = ap.parse_args()

    wb = load(args.source)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    asof = date.today().strftime("%b %d, %Y")
    pages = []

    for ws in wb:
        has_caps = str(ws.cell(1, 5).value or "").strip().lower() == "market cap"
        if not has_caps and ws.title.strip().lower() not in EXTRA_TABS:
            continue
        rows = []
        for r in ws.iter_rows(min_row=2, values_only=True):
            r = tuple(r) + (None,) * 5
            t, name, tv, gf, cap = r[:5]
            if not tv:
                continue
            row = {"t": t or str(tv).split(":")[-1], "name": name or "", "tv": tv}
            if has_caps:
                row["cur"] = "CAD" if str(gf or "").split(":")[0] in CAD_PREFIXES else "USD"
                row["cap"] = cap if isinstance(cap, (int, float)) and cap > 0 else None
            rows.append(row)
        if not rows:
            continue

        if has_caps:
            def usd(r):
                if r["cap"] is None:
                    return -1
                return r["cap"] / args.usdcad if r["cur"] == "CAD" else r["cap"]
            rows.sort(key=usd, reverse=True)
        title = DISPLAY_NAMES.get(ws.title.strip().lower(), ws.title.replace("_", " ").title())
        pages.append((f"{ws.title}.html", title, rows, has_caps))

    def nav(current):
        items = ['<a href="index.html"' + (' aria-current="page"' if current == "index.html" else "") + '>Home</a>']
        for f, t, _, _ in pages:
            cur = ' aria-current="page"' if f == current else ""
            items.append(f'<a href="{f}"{cur}>{html.escape(t)}</a>')
        return "\n".join(items)

    for fname, title, rows, has_caps in pages:
        footer = "Charts are live from TradingView."
        if has_caps:
            footer += (f" Market caps from Google Finance as of {asof}, in each listing’s currency;"
                       f" sorted using USD/CAD {args.usdcad:.2f}.")
        page = (PAGE.replace("__TITLE__", html.escape(title))
                    .replace("__NAV__", nav(fname))
                    .replace("__FOOTER__", footer)
                    .replace("__HAS_CAPS__", "true" if has_caps else "false")
                    .replace("__DATA__", json.dumps(rows, ensure_ascii=False, indent=1)))
        (out / fname).write_text(page, encoding="utf-8")
        note = f"({sum(r['cap'] is None for r in rows)} without market cap)" if has_caps else "(no market cap)"
        print(f"{fname:20} {len(rows):3} symbols  {note}")

    links = "\n".join(f'  <li><a href="{f}">{html.escape(t)} <span>· {len(r)}</span></a></li>'
                      for f, t, r, _ in pages)
    (out / "index.html").write_text(INDEX.replace("__LINKS__", links), encoding="utf-8")
    print(f"\nWrote {len(pages)} pages + index.html to {out.resolve()}")


if __name__ == "__main__":
    main()
