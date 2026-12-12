#!/usr/bin/env python3
"""Build one TradingView chart page per watchlist tab from the published Google Sheet.

Reads every tab whose column E header is "Market Cap" (equity tabs, sorted by market cap)
plus the tabs named in EXTRA_TABS (no market cap, kept in sheet order), and writes
<tab>.html plus an index.html into the output folder. Pages follow the sheet's tab order.

Tabs whose column C header is "Yahoo symbol" are drawn with TradingView's open-source
Lightweight Charts library from Yahoo Finance prices fetched at build time, instead of
TradingView embeds (for symbols TradingView won't show in embedded charts).

Usage:
    python build_pages.py --out ./watchlist-pages
    python build_pages.py --source watchlist.xlsx --out ./watchlist-pages   # local file instead
"""
import argparse
import html
import io
import json
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

SHEET_XLSX = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vQWZEUeoRauMtLXrP6HqdZOXiH55q-"
              "H84BnaUqmJcf0Si5JzIW6wdnRONeCyNyF9lWWgcuYCcTiz69T/pub?output=xlsx")
CAD_PREFIXES = {"TSE", "CVE", "NEO", "CNSX"}  # GoogleFinance prefixes quoted in CAD
# Tabs without a Market Cap column to include anyway (lowercase tab names).
EXTRA_TABS = {"indices", "forex", "etf"}
# Tabs with this column C header use Yahoo Finance data + Lightweight Charts.
YAHOO_HEADER = "yahoo symbol"
DAILY_DAYS = 80      # 1D view: last 80 calendar days of daily candles
WEEKLY_YEARS = 2     # 1W view: last 2 years of weekly candles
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
  .nodata { height: 100%; display: grid; place-items: center; color: var(--muted); font-size: 0.95rem; }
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
    <button type="button" data-tf="1D" aria-pressed="true">1D</button>
    <button type="button" data-tf="1W" aria-pressed="false">1W</button>
  </div>
  <span></span>
</header>
<main class="grid" id="grid"></main>
<footer>__FOOTER__</footer>
__SCRIPT__</body>
</html>
"""

TV_SCRIPT = r"""<script>
  const stocks = __DATA__;
  const HAS_CAPS = __HAS_CAPS__;
  // TradingView swaps in an intraday interval when a short range is set (3M gives 1h bars),
  // so 1D sets no range and relies on the chart's default zoom of a few months.
  const TF = {
    "1D": { interval: "D" },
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
    holders.forEach(({ s, box }) => {
      box.innerHTML = '<div class="tradingview-widget-container__widget"></div>';
      const script = document.createElement("script");
      script.src = "https://s3.tradingview.com/external-embedding/embed-widget-advanced-chart.js";
      script.async = true;
      script.innerHTML = JSON.stringify({
        ...TF[tf], autosize: true, symbol: s.tv, timezone: "America/Toronto",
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
"""

LW_SCRIPT = r"""<script src="https://unpkg.com/lightweight-charts@4.2.3/dist/lightweight-charts.standalone.production.js"></script>
<script>
  // Each symbol carries d (daily, last 80 days) and w (weekly, last 2 years) bars:
  // [date, open, high, low, close]
  const stocks = __DATA__;
  const esc = x => String(x).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
  const bars = a => a.map(([time, open, high, low, close]) => ({ time, open, high, low, close }));
  const UP = "#089981", DOWN = "#f23645";

  const grid = document.getElementById("grid");
  const charts = stocks.map(s => {
    const card = document.createElement("section");
    card.className = "card";
    const d = s.d || [];
    let last = "", precision = 2;
    if (d.length) {
      const close = d[d.length - 1][4];
      precision = Math.max(2, Math.min(6, 4 - Math.floor(Math.log10(Math.abs(close) || 1))));
      last = close.toFixed(precision);
      if (d.length > 1) {
        const chg = (close / d[d.length - 2][4] - 1) * 100;
        last += ` <span style="color:${chg >= 0 ? UP : DOWN}">${chg >= 0 ? "+" : ""}${chg.toFixed(2)}%</span>`;
      }
    }
    card.innerHTML = `
      <div class="head">
        <span class="ticker">${esc(s.t)}</span>
        <span class="name" title="${esc(s.name)}">${esc(s.name)}</span>
        <span class="cap">${last}</span>
      </div>
      <div class="chart"></div>`;
    grid.appendChild(card);
    const box = card.querySelector(".chart");
    if (!d.length && !(s.w || []).length) {
      box.innerHTML = `<div class="nodata">No data from Yahoo Finance for ${esc(s.y)}</div>`;
      return null;
    }
    const chart = LightweightCharts.createChart(box, {
      autoSize: true,
      layout: { background: { type: "solid", color: "#0d0d0d" }, textColor: "#8c8c8c",
                fontFamily: '"IBM Plex Sans Condensed", "Arial Narrow", system-ui, sans-serif' },
      grid: { vertLines: { color: "rgba(255, 255, 255, 0.06)" }, horzLines: { color: "rgba(255, 255, 255, 0.06)" } },
      rightPriceScale: { borderColor: "#262626" },
      timeScale: { borderColor: "#262626" },
      crosshair: { mode: 0 }
    });
    const series = chart.addCandlestickSeries({
      upColor: UP, downColor: DOWN, borderVisible: false, wickUpColor: UP, wickDownColor: DOWN,
      priceFormat: { type: "price", precision, minMove: Math.pow(10, -precision) }
    });
    return { s, chart, series };
  });

  function render(tf) {
    charts.forEach(c => {
      if (!c) return;
      c.series.setData(bars((tf === "1D" ? c.s.d : c.s.w) || []));
      c.chart.timeScale().fitContent();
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


def _sig(x):
    return float(f"{float(x):.6g}")


def fetch_yahoo(symbols):
    """Return {symbol: {"d": [...], "w": [...]}} with [date, o, h, l, c] bars."""
    out = {sym: {"d": [], "w": []} for sym in symbols}
    if not symbols:
        return out
    import pandas as pd
    import yfinance as yf

    cutoff = (date.today() - timedelta(days=DAILY_DAYS)).isoformat()
    for key, period, interval in (("d", "6mo", "1d"), ("w", f"{WEEKLY_YEARS}y", "1wk")):
        try:
            df = yf.download(symbols, period=period, interval=interval, group_by="ticker",
                             auto_adjust=False, progress=False, threads=True)
        except Exception as e:  # network / rate limit: leave these charts empty
            print(f"Yahoo {interval} download failed: {e}")
            continue
        for sym in symbols:
            try:
                sub = df[sym] if isinstance(df.columns, pd.MultiIndex) else df
            except KeyError:
                continue
            sub = sub.dropna(subset=["Open", "High", "Low", "Close"])
            by_date = {}
            for ts, row in sub.iterrows():
                t = ts.strftime("%Y-%m-%d")
                if key == "d" and t < cutoff:
                    continue
                by_date[t] = [t] + [_sig(row[c]) for c in ("Open", "High", "Low", "Close")]
            out[sym][key] = [by_date[t] for t in sorted(by_date)]
    return out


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
        yahoo = str(ws.cell(1, 3).value or "").strip().lower() == YAHOO_HEADER
        has_caps = not yahoo and str(ws.cell(1, 5).value or "").strip().lower() == "market cap"
        if not (yahoo or has_caps or ws.title.strip().lower() in EXTRA_TABS):
            continue
        rows = []
        for r in ws.iter_rows(min_row=2, values_only=True):
            r = tuple(r) + (None,) * 5
            t, name, tv, gf, cap = r[:5]
            if not tv:
                continue
            tv = str(tv).strip()
            if yahoo:
                rows.append({"t": t or tv, "name": name or "", "y": tv})
                continue
            row = {"t": t or tv.split(":")[-1], "name": name or "", "tv": tv}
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
        pages.append((f"{ws.title}.html", title, rows, has_caps, yahoo))

    ysyms = sorted({r["y"] for _, _, rows, _, yahoo in pages if yahoo for r in rows})
    ydata = fetch_yahoo(ysyms)
    for _, _, rows, _, yahoo in pages:
        if yahoo:
            for r in rows:
                r.update(ydata.get(r["y"], {"d": [], "w": []}))
    stamp = datetime.now(ZoneInfo("America/Toronto")).strftime("%b %d, %Y %H:%M ET")

    def nav(current):
        items = ['<a href="index.html"' + (' aria-current="page"' if current == "index.html" else "") + '>Home</a>']
        for f, t, *_ in pages:
            cur = ' aria-current="page"' if f == current else ""
            items.append(f'<a href="{f}"{cur}>{html.escape(t)}</a>')
        return "\n".join(items)

    for fname, title, rows, has_caps, yahoo in pages:
        footer = "Charts are live from TradingView."
        if yahoo:
            footer = (f"Prices from Yahoo Finance as of {stamp}, refreshed hourly. "
                      "Charts by TradingView Lightweight Charts.")
        elif has_caps:
            footer += (f" Market caps from Google Finance as of {asof}, in each listing’s currency;"
                       f" sorted using USD/CAD {args.usdcad:.2f}.")
        page = (PAGE.replace("__SCRIPT__", LW_SCRIPT if yahoo else TV_SCRIPT)
                    .replace("__TITLE__", html.escape(title))
                    .replace("__NAV__", nav(fname))
                    .replace("__FOOTER__", footer)
                    .replace("__HAS_CAPS__", "true" if has_caps else "false")
                    .replace("__DATA__", json.dumps(rows, ensure_ascii=False, indent=1)))
        (out / fname).write_text(page, encoding="utf-8")
        if yahoo:
            note = f"(Yahoo; {sum(not r['d'] for r in rows)} without data)"
        elif has_caps:
            note = f"({sum(r['cap'] is None for r in rows)} without market cap)"
        else:
            note = "(no market cap)"
        print(f"{fname:20} {len(rows):3} symbols  {note}")

    links = "\n".join(f'  <li><a href="{f}">{html.escape(t)} <span>· {len(r)}</span></a></li>'
                      for f, t, r, *_ in pages)
    (out / "index.html").write_text(INDEX.replace("__LINKS__", links), encoding="utf-8")
    print(f"\nWrote {len(pages)} pages + index.html to {out.resolve()}")


if __name__ == "__main__":
    main()
