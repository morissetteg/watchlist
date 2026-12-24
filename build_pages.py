#!/usr/bin/env python3
"""Build one chart page per watchlist tab from the published Google Sheet.

Each tab's row 1 names its columns: ticker, name, trading_view_symbol, google_finance_symbol,
yahoo_finance_symbol, market_cap, boolean_percentage. Every tab becomes a page, in sheet order,
except tabs whose name starts with "00". Tabs with market caps are sorted by market cap.
A tab with no trading_view_symbol values is drawn with TradingView's open-source Lightweight
Charts from Yahoo Finance prices fetched at build time (for symbols TradingView won't embed).
The older positional layout is still understood.

Usage:
    python build_pages.py --out ./watchlist-pages
    python build_pages.py --source watchlist.xlsx --out ./watchlist-pages   # local file instead
"""
import argparse
import re
import copy
import html
import io
import json
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

SHEET_XLSX = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vSZDYnrVjvvuCJhHz0uZSqHHdi1RIhb_"
              "8to2HVJn1JXJZIlMFvUxK367zhv6g1mCQ39tmLyvP9D62_b/pub?output=xlsx")
CAD_PREFIXES = {"TSE", "CVE", "NEO", "CNSX"}  # GoogleFinance prefixes quoted in CAD
# Sheet layout: row 1 holds these headers, in any order. Every tab is a watchlist page
# except tabs whose name starts with SKIP_PREFIX. A tab with no trading_view_symbol
# values is drawn from Yahoo Finance data with Lightweight Charts instead of TradingView.
COLUMNS = {
    "t": "ticker", "name": "name", "tv": "trading_view_symbol", "gf": "google_finance_symbol",
    "ys": "yahoo_finance_symbol", "cap": "market_cap", "pct": "boolean_percentage",
    "dual": "boolean_dual_listed", "cm": "comment", "cmd": "comment_date",
}
CA_TV_PREFIXES = {"TSX", "TSXV", "NEO", "CSE"}     # TradingView prefixes of Canadian listings
TV_TO_GF_PREFIX = {"TSX": "TSE", "TSXV": "CVE", "NEO": "NEO", "CSE": "CNSX", "NASDAQ": "NASDAQ",
                   "NYSE": "NYSE", "AMEX": "NYSEARCA", "BATS": "BATS"}
# Analyst targets from Yahoo are in USD for dual-listed companies (copied from the US listing),
# so those are converted to CAD. Canada-only companies' targets appear to be in CAD already.
CONVERT_CANADA_ONLY = False
SKIP_PREFIX = "00"
# Old layout (positional columns) is still read, so the site keeps working during the switch.
EXTRA_TABS = {"indices", "forex", "etf", "commodities"}
YAHOO_HEADER = "yahoo symbol"
HISTORY_YEARS = 5         # Yahoo charts: years of daily, weekly and monthly candles loaded
VISIBLE_DAYS = {"1D": 80, "1W": 730, "1M": None}  # shown on open/reset (None = everything)
# Tabs whose funds get a top-10 holdings table (from Yahoo Finance) under each chart.
# Yahoo symbol comes from column D; if empty it's derived from the TradingView symbol.
HOLDINGS_TABS = {"etf"}
TV_TO_YAHOO_SUFFIX = {"TSX": ".TO", "TSXV": ".V", "NEO": ".NE", "CSE": ".CN"}
# Stock tabs (tabs with market caps) get an analyst price-target box under each chart.
ANALYST_WINDOWS = (60, 120)   # days: "2M" and "4M" stats
ANALYST_TABLE_DAYS = 365      # analyst actions listed in the drop-down table
# Megacaps and Largecaps pages come from companiesmarketcap.com's ranking (US dollars),
# not from those sheet tabs: US and Canadian companies only, by market-cap band.
BIGCAPS_CSV = "https://companiesmarketcap.com/?download=csv"
BIGCAP_TABS = {"megacaps": (1.5e12, None), "largecaps": (5e11, 1.5e12)}   # [min, max) in USD
BIGCAP_COUNTRIES = {"United States", "Canada"}
YAHOO_EXCHANGES = {"NMS": "NASDAQ", "NGM": "NASDAQ", "NCM": "NASDAQ", "NASDAQ": "NASDAQ",
                   "NYQ": "NYSE", "NYSE": "NYSE", "ASE": "AMEX", "PCX": "AMEX", "BTS": "BATS",
                   "TOR": "TSX", "VAN": "TSXV", "NEO": "NEO", "CNQ": "CSE"}
# Last page of the site: one table of metrics for every stock (analyst targets and the
# 36-month high), written as plain HTML so Google Sheets can read it with IMPORTHTML.
RATINGS_FILE, RATINGS_TITLE = "metrics.html", "🎯 Metrics"
HIGH_MONTHS = 36   # trailing months (including the current one) for the highest monthly close
# Display names for tabs that shouldn't just be title-cased.
DISPLAY_NAMES = {"etf": "ETF", "ai": "AI", "vtol": "VTOL"}

NAV_CSS = """  /* Top menu: centered "Watchlists" dropdown on desktop, burger menu on mobile */
  nav.topnav { position: relative; z-index: 20; display: flex; justify-content: center; padding: 16px 24px 0; }
  .navbtn { display: inline-flex; align-items: center; gap: 8px; font: inherit; font-size: 0.95rem;
            padding: 8px 14px; border: 1px solid var(--rule); border-radius: 6px; cursor: pointer;
            background: var(--card); color: var(--ink); }
  .navbtn:hover, .navbtn[aria-expanded="true"] { border-color: var(--accent); }
  .navbtn svg { width: 16px; height: 16px; stroke: currentColor; fill: none; stroke-width: 2;
                stroke-linecap: round; stroke-linejoin: round; }
  .navbtn .chev { transition: transform 0.15s; }
  .navbtn[aria-expanded="true"] .chev { transform: rotate(180deg); }
  .navbtn .burger { display: none; }
  .navpanel { position: absolute; top: calc(100% + 6px); left: 50%; transform: translateX(-50%);
              width: min(260px, calc(100vw - 48px)); padding: 6px 0;
              max-height: calc(10 * 36px + 12px); overflow-y: auto; overscroll-behavior: contain;
              background: var(--card); border: 1px solid var(--rule); border-radius: 8px;
              box-shadow: 0 12px 32px rgba(0, 0, 0, 0.6); }
  .navpanel[hidden] { display: none; }
  .navpanel::-webkit-scrollbar { width: 10px; }
  .navpanel::-webkit-scrollbar-track { background: transparent; }
  .navpanel::-webkit-scrollbar-thumb { background: #4a4a4a; border-radius: 5px; border: 2px solid var(--card); }
  .navpanel::-webkit-scrollbar-thumb:hover { background: #6a6a6a; }
  @supports not selector(::-webkit-scrollbar) { .navpanel { scrollbar-width: thin; scrollbar-color: #4a4a4a transparent; } }
  .navpanel a { display: block; height: 36px; padding: 0 18px; line-height: 36px; color: var(--ink);
                text-decoration: none; font-size: 0.92rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .navpanel a:hover { background: #1a1a1a; }
  .navpanel a[aria-current="page"] { font-weight: 600; background: #161616; box-shadow: inset 2px 0 0 var(--accent); }
  @media (max-width: 700px) {
    nav.topnav { justify-content: flex-start; }
    .navbtn { padding: 8px 10px; }
    .navbtn .burger { display: block; width: 20px; height: 20px; }
    .navbtn .label, .navbtn .chev { display: none; }
    .navpanel { left: 24px; transform: none; width: min(300px, calc(100vw - 48px)); }
  }
"""

NAV_BLOCK = """<nav class="topnav">
  <button type="button" class="navbtn" aria-expanded="false" aria-controls="navpanel" aria-label="Watchlists">
    <svg class="burger" viewBox="0 0 20 20"><path d="M3 5h14M3 10h14M3 15h14"/></svg>
    <span class="label">Watchlists</span>
    <svg class="chev" viewBox="0 0 16 16"><path d="M3.5 6 8 10.5 12.5 6"/></svg>
  </button>
  <div class="navpanel" id="navpanel" hidden>
__NAV__
  </div>
</nav>
<script>
  (() => {
    const btn = document.querySelector(".navbtn"), panel = document.getElementById("navpanel");
    const set = open => { btn.setAttribute("aria-expanded", String(open)); panel.hidden = !open; };
    btn.addEventListener("click", e => {
      e.stopPropagation();
      set(panel.hidden);
      if (!panel.hidden) panel.querySelector('[aria-current="page"]')?.scrollIntoView({ block: "nearest" });
    });
    document.addEventListener("click", e => { if (!panel.hidden && !panel.contains(e.target)) set(false); });
    document.addEventListener("keydown", e => { if (e.key === "Escape" && !panel.hidden) { set(false); btn.focus(); } });
  })();
</script>"""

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
__NAV_CSS__
  header.page { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center;
                gap: 12px; padding: 24px 24px 4px; }
  header.page h1 { margin: 0; font-size: 1.6rem; font-weight: 600; }
  .refresh { justify-self: end; text-align: right; font-size: 1.05rem; color: var(--ink); line-height: 1.5; white-space: nowrap; }
  .refresh .dot { display: inline-block; width: 7px; height: 7px; border-radius: 50%; background: #089981;
                  margin-right: 6px; vertical-align: 1px; }
  .pnotes { padding: 6px 24px 0; color: var(--muted); font-size: 0.85rem; line-height: 1.5; }
  .pnotes span { display: block; }
  .pnotes b { color: var(--ink); font-weight: 600; }
  .refresh { max-width: 520px; }
  .refresh .sub { display: block; color: var(--muted); font-size: 0.8rem; line-height: 1.45; margin-top: 3px; }
  @media (max-width: 600px) { .refresh { justify-self: center; text-align: center; } }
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
  .name { font-size: 1rem; flex: 0 1 auto; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .head .flag { flex: none; font-size: 0.95rem; }
  .cap { font-size: 0.95rem; color: var(--ink); white-space: nowrap; margin-left: auto; }
  .chart { height: 420px; }
  .chart .tradingview-widget-container, .chart .tradingview-widget-container__widget { height: 100%; width: 100%; }
  .chart { position: relative; }
  .legend { position: absolute; top: 8px; left: 12px; z-index: 3; pointer-events: none;
            font-size: 0.85rem; color: var(--muted); font-variant-numeric: tabular-nums; }
  .legend b { font-weight: 400; color: var(--ink); margin-right: 10px; }
  .navbar { position: absolute; bottom: 40px; z-index: 4; display: flex; gap: 6px;
            transform: translateX(-50%); opacity: 0; pointer-events: none; transition: opacity 0.15s; }
  .navbar.on { opacity: 1; pointer-events: auto; }
  .navbar button { width: 30px; height: 30px; padding: 0; border-radius: 50%; cursor: pointer;
                   display: grid; place-items: center; color: var(--ink);
                   background: rgba(30, 30, 30, 0.9); border: 1px solid #3a3a3a; }
  .navbar button:hover { background: #2e2e2e; border-color: #5a5a5a; }
  .navbar button + .gap { margin-left: 8px; }
  .navbar svg { width: 16px; height: 16px; stroke: currentColor; fill: none; stroke-width: 1.8;
                stroke-linecap: round; stroke-linejoin: round; }
  .holdings { border-top: 1px solid var(--rule); padding: 10px 16px 12px; font-size: 0.85rem; }
  .holdings .hrow { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .holdings .hrow .atoggle { height: 30px; }
  .holdings .hbody { margin-top: 8px; }
  .holdings h3 { margin: 0; font-size: 0.8rem; font-weight: 400; color: var(--muted);
                 text-transform: uppercase; letter-spacing: 0.04em; }
  .holdings table { width: 100%; border-collapse: collapse; }
  .holdings td { padding: 3px 0; border-bottom: 1px solid #1a1a1a; }
  .holdings tr:last-child td { border-bottom: none; }
  .holdings td.sym { width: 5.5em; font-weight: 600; }
  .holdings td.nm { color: var(--muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 0; }
  .holdings td.w { width: 4.5em; text-align: right; font-variant-numeric: tabular-nums; }
  .holdings .none { color: var(--muted); }
  .stitle { margin: 0 0 8px; font-size: 0.95rem; font-weight: 600; color: var(--ink); }
  .comments { border-top: 1px solid var(--rule); padding: 12px 16px; }
  .comments p { margin: 0; font-family: "Iowan Old Style", "Palatino Linotype", Palatino, Georgia, "Times New Roman", serif;
                font-size: 1.02rem; line-height: 1.55; color: var(--ink); white-space: pre-line; }
  .comments .cdate { color: var(--muted); white-space: nowrap; }
  .analyst { border-top: 1px solid var(--rule); padding: 12px 16px; }
  .anote { color: var(--muted); font-size: 0.8rem; margin: 0 0 6px; }

  .arow { display: flex; gap: 8px; align-items: stretch; }
  .abox { flex: 1; display: grid; grid-template-columns: repeat(6, 1fr); border: 1px solid var(--rule);
          border-radius: 6px; background: var(--card); }
  .abox .m { padding: 7px 10px; display: flex; flex-direction: column; gap: 2px; min-width: 0; }
  .abox .m + .m { border-left: 1px solid var(--rule); }
  .abox .m:nth-child(4) { border-left-color: #4a4a4a; }
  .abox .m span { font-size: 0.82rem; color: var(--muted); letter-spacing: 0.03em; white-space: nowrap; }
  .abox .m b { font-weight: 600; font-size: 1rem; font-variant-numeric: tabular-nums; }
  .abox.empty { display: block; padding: 8px 12px; color: var(--muted); font-size: 0.85rem; }
  .atoggle { width: 36px; flex: none; border: 1px solid var(--rule); border-radius: 6px; cursor: pointer;
             background: var(--card); color: var(--ink); display: grid; place-items: center; }
  .atoggle:hover { border-color: var(--accent); }
  .atoggle svg { width: 16px; height: 16px; stroke: currentColor; fill: none; stroke-width: 2;
                 stroke-linecap: round; stroke-linejoin: round; transition: transform 0.15s; }
  .atoggle[aria-expanded="true"] svg { transform: rotate(180deg); }
  .atable { margin-top: 8px; max-height: 280px; overflow: auto; border: 1px solid var(--rule); border-radius: 6px; }
  .atable table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
  .atable th { position: sticky; top: 0; background: #141414; color: var(--muted); font-weight: 400;
               text-align: left; padding: 6px 10px; border-bottom: 1px solid var(--rule); }
  .atable td { padding: 5px 10px; border-bottom: 1px solid #1a1a1a; white-space: nowrap; }
  .atable td.num, .atable th.num { text-align: right; font-variant-numeric: tabular-nums; }
  .atable td.firm { white-space: normal; }
  @media (max-width: 560px) { .abox { grid-template-columns: repeat(3, 1fr); }
    .abox .m:nth-child(4) { border-left: none; } .abox .m:nth-child(n+4) { border-top: 1px solid var(--rule); } }
  .nodata { height: 100%; display: grid; place-items: center; color: var(--muted); font-size: 0.95rem; }
  footer { padding: 0 24px 32px; color: var(--muted); font-size: 0.85rem; }
</style>
</head>
<body>
__NAV_BLOCK__
<header class="page">
  <h1>__TITLE__</h1>
  <div class="tf" role="group" aria-label="Chart resolution">
    <button type="button" data-tf="1D" aria-pressed="true">1D</button>
    <button type="button" data-tf="1W" aria-pressed="false">1W</button>
    <button type="button" data-tf="1M" aria-pressed="false">1M</button>
  </div>
  <div class="refresh">__REFRESHED__</div>
</header>
<div class="pnotes">__PNOTES__</div>
<main class="grid" id="grid"></main>
__SCRIPT__<script>
  // Keep the notes under the title no wider than the first chart.
  (() => {
    const notes = document.querySelector(".pnotes"), card = document.querySelector(".card");
    if (!notes || !card) return;
    const fit = () => {
      const right = card.getBoundingClientRect().right - notes.getBoundingClientRect().left;
      notes.style.maxWidth = (right + parseFloat(getComputedStyle(notes).paddingRight)) + "px";
    };
    fit();
    new ResizeObserver(fit).observe(card);
  })();
</script>
</body>
</html>
"""

TV_SCRIPT = r"""<script>
  const stocks = __DATA__;
  const HAS_CAPS = __HAS_CAPS__;
  // TradingView swaps in an intraday interval when a short range is set (3M gives 1h bars),
  // so 1D sets no range and relies on the chart's default zoom of a few months.
  const TF = {
    "1D": { interval: "D" },
    "1W": { interval: "W", range: "24M" },
    "1M": { interval: "M" }
  };
  const fmtCap = s => {
    if (s.cap == null) return "n/a";
    const v = s.cap / 1e9, cur = s.cur === "CAD" ? "C$" : "US$";
    if (v >= 1000) return cur + (v / 1000).toFixed(2) + "T";
    return v >= 1 ? cur + v.toFixed(1) + "B" : cur + Math.round(v * 1000) + "M";
  };
  const esc = x => String(x).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));

  function commentHtml(s) {
    if (!s.cm || !s.cmd) return "";
    return `<div class="comments"><div class="stitle">Comments</div>` +
           `<p>${esc(s.cm)} <span class="cdate">(${esc(s.cmd)})</span></p></div>`;
  }

  function holdingsHtml(s) {
    if (!s.h || !s.h.length)
      return `<div class="holdings"><h3>Top holdings</h3><span class="none">Not available on Yahoo Finance</span></div>`;
    const rows = s.h.map(([sym, name, w]) =>
      `<tr><td class="sym">${esc(sym)}</td><td class="nm" title="${esc(name)}">${esc(name)}</td>` +
      `<td class="w">${w == null ? "" : w.toFixed(2) + "%"}</td></tr>`).join("");
    return `<div class="holdings"><div class="hrow"><h3>Top ${s.h.length} holdings</h3>
      <button type="button" class="atoggle" aria-expanded="false" data-what="holdings" title="Show holdings"
              aria-label="Show holdings"><svg viewBox="0 0 16 16"><path d="M3.5 6 8 10.5 12.5 6"/></svg></button></div>
      <div class="hbody" hidden><table>${rows}</table></div></div>`;
  }

  // Analyst box: a = { s: [[n, median, avg] for 2M, 4M], r: [[date, firm, stance, action, target], ...] }
  const FLAGS = { CA: "🇨🇦", US: "🇺🇸", CAUS: "🇨🇦 🇺🇸" };
  const FLAG_TITLES = { CA: "Listed in Canada", US: "Listed in the US", CAUS: "Listed in Canada and the US" };
  const LABELS = ["# TP 2M", "MED TP 2M", "AVG TP 2M", "# TP 4M", "MED TP 4M", "AVG TP 4M"];
  const tp = v => v == null ? "—" : v.toFixed(2);
  function analystHtml(s) {
    const a = s.a;
    if (!a || !a.r || !a.r.length)
      return `<div class="analyst"><div class="stitle">Analyst Ratings</div><div class="abox empty">No analyst data on Yahoo Finance</div></div>`;
    const vals = a.s.flatMap(([n, med, avg]) => [String(n), n ? tp(med) : "—", n ? tp(avg) : "—"]);
    const cells = LABELS.map((l, i) => `<div class="m"><span>${l}</span><b>${vals[i]}</b></div>`).join("");
    const rows = a.r.map(([d, firm, stance, action, t]) =>
      `<tr><td>${esc(d)}</td><td class="firm">${esc(firm)}</td><td>${esc(stance)}</td>` +
      `<td class="num">${t == null ? "—" : t.toFixed(2)}</td></tr>`).join("");
    const note = a.fx ? `<div class="anote">* Prices converted from USD to CAD at ${a.fx.toFixed(4)}</div>` : "";
    return `<div class="analyst"><div class="stitle">Analyst Ratings</div>${note}
      <div class="arow"><div class="abox">${cells}</div>
        <button type="button" class="atoggle" aria-expanded="false" data-what="analyst actions" title="Show analyst actions"
                aria-label="Show analyst actions"><svg viewBox="0 0 16 16"><path d="M3.5 6 8 10.5 12.5 6"/></svg></button></div>
      <div class="atable" hidden><table><thead><tr><th>Date</th><th>Firm</th><th>Stance</th>
        <th class="num">Target</th></tr></thead><tbody>${rows}</tbody></table></div></div>`;
  }

  const grid = document.getElementById("grid");
  grid.addEventListener("click", e => {
    const b = e.target.closest(".atoggle");
    if (!b) return;
    const open = b.getAttribute("aria-expanded") !== "true";
    b.setAttribute("aria-expanded", String(open));
    b.title = b.ariaLabel = (open ? "Hide " : "Show ") + (b.dataset.what || "details");
    const host = b.closest(".analyst, .holdings");
    host.querySelector(".atable, .hbody").hidden = !open;
  });
  const holders = stocks.map(s => {
    const card = document.createElement("section");
    card.className = "card";
    card.innerHTML = `
      <div class="head">
        <span class="ticker">${esc(s.t)}</span>
        <span class="name" title="${esc(s.name)}">${esc(s.name)}</span>
        ${FLAGS[s.flag] ? `<span class="flag" title="${FLAG_TITLES[s.flag]}">${FLAGS[s.flag]}</span>` : ""}
        ${HAS_CAPS ? `<span class="cap">Mkt cap ≈ ${fmtCap(s)}</span>` : ""}
      </div>
      <div class="chart"><div class="tradingview-widget-container"></div></div>
      ${commentHtml(s)}
      ${s.h === undefined ? "" : holdingsHtml(s)}
      ${s.a === undefined ? "" : analystHtml(s)}`;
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
  // Each symbol carries d (daily), w (weekly) and m (monthly) bars for the last 5 years:
  // [date, open, high, low, close]
  const stocks = __DATA__;
  const VISIBLE_DAYS = __VISIBLE_DAYS__;  // calendar days shown on open/reset per resolution
  const KEY = { "1D": "d", "1W": "w", "1M": "m" };
  const esc = x => String(x).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
  const bars = a => a.map(([time, open, high, low, close]) => ({ time, open, high, low, close }));
  const UP = "#089981", DOWN = "#f23645";

  const grid = document.getElementById("grid");
  const charts = stocks.map(s => {
    const card = document.createElement("section");
    card.className = "card";
    const d = s.d || [];
    // Percent rows (yields): values shown as "4.153%", changes in basis points.
    let precision = 2;
    if (d.length) {
      const close = d[d.length - 1][4];
      precision = s.pct ? 3 : Math.max(2, Math.min(6, 4 - Math.floor(Math.log10(Math.abs(close) || 1))));
    }
    const fmt = v => v.toFixed(precision) + (s.pct ? "%" : "");
    const change = (close, prev) => {
      if (s.pct) { const bp = (close - prev) * 100; return { up: bp >= 0, text: `${bp >= 0 ? "+" : ""}${bp.toFixed(1)} bp` }; }
      const pc = (close / prev - 1) * 100;
      return { up: pc >= 0, text: `${pc >= 0 ? "+" : ""}${pc.toFixed(2)}%` };
    };
    let last = "";
    if (d.length) {
      last = fmt(d[d.length - 1][4]);
      if (d.length > 1) {
        const c = change(d[d.length - 1][4], d[d.length - 2][4]);
        last += ` <span style="color:${c.up ? UP : DOWN}">${c.text}</span>`;
      }
    }
    card.innerHTML = `
      <div class="head">
        <span class="ticker">${esc(s.t)}</span>
        <span class="name" title="${esc(s.name)}">${esc(s.name)}</span>
        <span class="cap">${last}</span>
      </div>
      <div class="chart"></div>
      ${s.cm && s.cmd ? `<div class="comments"><div class="stitle">Comments</div><p>${esc(s.cm)} <span class="cdate">(${esc(s.cmd)})</span></p></div>` : ""}`;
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
      priceFormat: s.pct
        ? { type: "custom", minMove: Math.pow(10, -precision), formatter: fmt }
        : { type: "price", precision, minMove: Math.pow(10, -precision) }
    });
    // OHLC legend: shows the hovered candle, or the latest one when not hovering.
    const legend = document.createElement("div");
    legend.className = "legend";
    box.appendChild(legend);
    const show = (bar, prevClose) => {
      if (!bar) { legend.innerHTML = ""; return; }
      const color = bar.close >= bar.open ? UP : DOWN;
      let chg = "";
      if (prevClose) {
        const c = change(bar.close, prevClose);
        chg = ` <span style="color:${c.up ? UP : DOWN}">${c.text}</span>`;
      }
      legend.innerHTML = `O <b style="color:${color}">${fmt(bar.open)}</b>H <b style="color:${color}">${fmt(bar.high)}</b>` +
                         `L <b style="color:${color}">${fmt(bar.low)}</b>C <b style="color:${color}">${fmt(bar.close)}</b>${chg}`;
    };
    const entry = { s, chart, series, data: [], tf: "1D", showLast: null };
    // Default view: the last VISIBLE_DAYS[tf] calendar days (everything when null).
    entry.view = () => {
      const ts = chart.timeScale(), d = entry.data, days = VISIBLE_DAYS[entry.tf];
      chart.priceScale("right").applyOptions({ autoScale: true });
      if (!days || !d.length) { ts.fitContent(); return; }
      const to = d[d.length - 1].time;
      const start = new Date(to + "T00:00:00Z");
      start.setUTCDate(start.getUTCDate() - days);
      const from = start.toISOString().slice(0, 10);
      const i = d.findIndex(x => x.time >= from);
      ts.setVisibleLogicalRange({ from: Math.max(0, i) - 0.5, to: d.length - 0.5 });
    };
    entry.showLast = () => {
      const d = entry.data;
      show(d[d.length - 1], d.length > 1 ? d[d.length - 2].close : null);
    };
    chart.subscribeCrosshairMove(param => {
      const bar = param.time !== undefined ? param.seriesData.get(series) : null;
      if (!bar) { entry.showLast(); return; }
      const i = entry.data.findIndex(x => x.time === bar.time);
      show(bar, i > 0 ? entry.data[i - 1].close : null);
    });
    // Zoom / scroll / reset buttons, shown when hovering the lower centre of the chart.
    const ICONS = {
      out:   '<path d="M4 8h8"/>',
      in:    '<path d="M4 8h8M8 4v8"/>',
      left:  '<path d="M10 3.5 5.5 8 10 12.5"/>',
      right: '<path d="M6 3.5 10.5 8 6 12.5"/>',
      reset: '<path d="M3.2 8a4.8 4.8 0 1 0 1.5-3.5"/><path d="M3 2.5v3h3"/>'
    };
    const TITLES = { out: "Zoom out", in: "Zoom in", left: "Scroll left", right: "Scroll right", reset: "Reset chart" };
    const nav = document.createElement("div");
    nav.className = "navbar";
    nav.innerHTML = ["out", "in", "left", "right", "reset"].map(k =>
      `<button type="button" data-act="${k}" title="${TITLES[k]}" aria-label="${TITLES[k]}"` +
      `${k === "left" || k === "reset" ? ' class="gap"' : ""}><svg viewBox="0 0 16 16">${ICONS[k]}</svg></button>`).join("");
    box.appendChild(nav);
    const ts = chart.timeScale();
    nav.addEventListener("click", e => {
      const act = e.target.closest("button")?.dataset.act;
      const r = ts.getVisibleLogicalRange();
      if (!act || !r) return;
      const w = r.to - r.from;
      if (act === "in")    ts.setVisibleLogicalRange({ from: r.to - w * 0.75, to: r.to });
      if (act === "out")   ts.setVisibleLogicalRange({ from: r.to - w / 0.75, to: r.to });
      if (act === "left")  ts.setVisibleLogicalRange({ from: r.from - w * 0.2, to: r.to - w * 0.2 });
      if (act === "right") ts.setVisibleLogicalRange({ from: r.from + w * 0.2, to: r.to + w * 0.2 });
      if (act === "reset") entry.view();
    });
    box.addEventListener("mousemove", e => {
      const rect = box.getBoundingClientRect();
      const paneW = rect.width - chart.priceScale("right").width();
      const x = e.clientX - rect.left, y = e.clientY - rect.top;
      const near = y > rect.height * 0.55 && x > paneW * 0.2 && x < paneW * 0.8;
      nav.style.left = paneW / 2 + "px";
      nav.classList.toggle("on", near || nav.matches(":hover"));
    });
    box.addEventListener("mouseleave", () => nav.classList.remove("on"));
    return entry;
  });

  function render(tf) {
    charts.forEach(c => {
      if (!c) return;
      c.tf = tf;
      c.data = bars(c.s[KEY[tf]] || []);
      c.series.setData(c.data);
      c.view();
      c.showLast();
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

RATINGS_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Metrics</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Condensed:wght@400;600&display=swap" rel="stylesheet">
<style>
  :root { color-scheme: dark; --bg: #000; --card: #0d0d0d; --ink: #f2f2f2; --muted: #8c8c8c;
          --rule: #262626; --accent: #fff; }
  * { box-sizing: border-box; }
  body { margin: 0; background: var(--bg); color: var(--ink);
         font-family: "IBM Plex Sans Condensed", "Arial Narrow", system-ui, sans-serif; }
__NAV_CSS__
  header.page { padding: 24px 24px 4px; display: flex; align-items: baseline; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
  header.page h1 { margin: 0; font-size: 1.6rem; font-weight: 600; }
  .refresh { font-size: 1.05rem; text-align: right; white-space: nowrap; }
  .refresh .sub { display: block; color: var(--muted); font-size: 0.8rem; line-height: 1.45; margin-top: 3px; }
  .refresh .dot { display: inline-block; width: 7px; height: 7px; border-radius: 50%; background: #089981;
                  margin-right: 6px; vertical-align: 1px; }
  .notes { color: var(--muted); font-size: 0.88rem; line-height: 1.5; margin: 6px 24px 14px; }
  .wrap { padding: 0 24px 24px; overflow-x: auto; }
  table { border-collapse: collapse; background: var(--card); border: 1px solid var(--rule);
          border-radius: 6px; font-size: 0.95rem; min-width: 640px; }
  th, td { padding: 7px 14px; border-bottom: 1px solid var(--rule); white-space: nowrap; }
  th { color: var(--muted); font-weight: 400; text-align: right; position: sticky; top: 0; background: #141414;
       white-space: normal; vertical-align: bottom; line-height: 1.25; width: 1px; }
  td { text-align: right; font-variant-numeric: tabular-nums; }
  td:nth-child(-n+3), th:nth-child(-n+3) { text-align: left; }
  td:nth-child(1) { color: var(--muted); }
  td:nth-child(2) { font-weight: 600; }
  td:nth-child(4), th:nth-child(4), td:nth-child(7), th:nth-child(7),
  td:nth-child(10), th:nth-child(10), td:nth-child(12), th:nth-child(12) { border-left: 1px solid #3a3a3a; }
  table[hidden] { display: none; }
  .tools { padding: 0 24px 10px; }
  .tools button { font: inherit; font-size: 0.88rem; padding: 6px 12px; border: 1px solid var(--rule); border-radius: 6px;
                  background: var(--card); color: var(--ink); cursor: pointer; }
  .tools button:hover { border-color: var(--accent); }
  .grouped .ghead td { padding: 0; text-align: left; background: #141414; border-left: none; }
  .grouped .ghead button { all: unset; box-sizing: border-box; display: flex; align-items: center; gap: 8px; width: 100%;
                           padding: 9px 14px; cursor: pointer; font-weight: 600; color: var(--ink); }
  .grouped .ghead button:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
  .grouped .ghead span { color: var(--muted); font-weight: 400; }
  .grouped .ghead svg { width: 14px; height: 14px; stroke: currentColor; fill: none; stroke-width: 2;
                        stroke-linecap: round; stroke-linejoin: round; transition: transform 0.15s; }
  .grouped .grp.collapsed .ghead svg { transform: rotate(-90deg); }
  .grouped .grp.collapsed tr:not(.ghead) { display: none; }
  .grouped tbody tr:last-child td { border-bottom: 1px solid var(--rule); }
  tr:last-child td { border-bottom: none; }
  tbody tr:hover td { background: #161616; }
</style>
</head>
<body>
__NAV_BLOCK__
<header class="page"><h1>__TITLE__</h1><div class="refresh"><span class="dot"></span>Refreshed __STAMP__</div></header>
<p class="notes">__NOTE__</p>
<div class="wrap">
<table id="ratings">
<thead><tr><th>Google Finance Symbol</th><th>Ticker</th><th>Exchange(s)</th><th>#&nbsp;TP 2M</th><th>MED TP 2M</th><th>AVG TP 2M</th><th>#&nbsp;TP 4M</th><th>MED TP 4M</th><th>AVG TP 4M</th><th>36M High Close</th><th>Months Since High</th><th>36M High Weekly Close</th><th>Months Since Weekly High</th></tr></thead>
<tbody>
__ROWS__
</tbody>
</table>
</div>
__GROUPED__
</body>
</html>
"""

# Metrics page, browser only: hides the flat table and shows the same rows grouped by sector,
# collapsible. Google Sheets' IMPORTHTML doesn't run scripts, so it still reads the flat table.
GROUPED_JS = r"""<script>
  (() => {
    const groups = __GROUPS__;   // [[sector, [row keys...]], ...] in sheet order
    const flat = document.getElementById("ratings");
    const byKey = {};
    flat.querySelectorAll("tbody tr").forEach(tr => { byKey[tr.dataset.key] = tr; });
    const ncol = flat.tHead.rows[0].cells.length;
    const esc = x => String(x).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
    const table = document.createElement("table");
    table.className = "grouped";
    table.appendChild(flat.tHead.cloneNode(true));
    groups.forEach(([sector, keys]) => {
      const rows = keys.map(k => byKey[k]).filter(Boolean);
      if (!rows.length) return;
      const tb = document.createElement("tbody");
      tb.className = "grp collapsed";
      const head = tb.insertRow();
      head.className = "ghead";
      const cell = head.insertCell();
      cell.colSpan = ncol;
      cell.innerHTML = `<button type="button" aria-expanded="false"><svg viewBox="0 0 16 16"><path d="M3.5 6 8 10.5 12.5 6"/></svg>` +
                       `${esc(sector)} <span>· ${rows.length}</span></button>`;
      rows.forEach(r => tb.appendChild(r.cloneNode(true)));
      table.appendChild(tb);
    });
    const tools = document.createElement("div");
    tools.className = "tools";
    tools.innerHTML = '<button type="button" id="toggleAll">Expand all</button>';
    flat.parentNode.before(tools);
    flat.hidden = true;
    flat.after(table);
    const setGroup = (tb, open) => {
      tb.classList.toggle("collapsed", !open);
      tb.querySelector(".ghead button").setAttribute("aria-expanded", String(open));
    };
    table.addEventListener("click", e => {
      const b = e.target.closest(".ghead button");
      if (b) setGroup(b.closest("tbody"), b.getAttribute("aria-expanded") !== "true");
    });
    const all = document.getElementById("toggleAll");
    all.addEventListener("click", () => {
      const open = all.textContent === "Expand all";
      table.querySelectorAll("tbody.grp").forEach(tb => setGroup(tb, open));
      all.textContent = open ? "Collapse all" : "Expand all";
    });
  })();
</script>"""

INDEX = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Watchlists</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Condensed:wght@400;600&display=swap" rel="stylesheet">
<style>
  :root { color-scheme: dark; --bg: #000; --card: #0d0d0d; --ink: #f2f2f2; --muted: #8c8c8c;
          --rule: #262626; --accent: #fff; }
  * { box-sizing: border-box; }
  body { margin: 0; background: var(--bg); color: var(--ink);
         font-family: "IBM Plex Sans Condensed", "Arial Narrow", system-ui, sans-serif; }
__NAV_CSS__
  header.page { padding: 24px 24px 4px; }
  header.page h1 { margin: 0; font-size: 1.6rem; font-weight: 600; }
</style></head><body>
__NAV_BLOCK__
<header class="page"><h1>Watchlists</h1></header>
</body></html>
"""

# The shared menu goes into every template.
PAGE, RATINGS_PAGE, INDEX = (t.replace("__NAV_CSS__", NAV_CSS.rstrip("\n")).replace("__NAV_BLOCK__", NAV_BLOCK)
                             for t in (PAGE, RATINGS_PAGE, INDEX))


def load(source):
    if source.startswith("http"):
        with urllib.request.urlopen(source) as r:
            data = io.BytesIO(r.read())
        return load_workbook(data, data_only=True)
    return load_workbook(source, data_only=True)


def _sig(x):
    return float(f"{float(x):.6g}")


def _aggregate(daily, period_start):
    """Group daily [date, o, h, l, c] bars into weekly or monthly candles."""
    out = []
    for t, o, h, l, c in daily:
        key = period_start(date.fromisoformat(t)).isoformat()
        if out and out[-1][0] == key:
            bar = out[-1]
            bar[2], bar[3], bar[4] = max(bar[2], h), min(bar[3], l), c
        else:
            out.append([key, o, h, l, c])
    return out


def fetch_yahoo(symbols):
    """Return {symbol: {"d": [...], "w": [...], "m": [...]}} with [date, o, h, l, c] bars.

    Only daily candles are downloaded. Weekly and monthly candles are built from them,
    because Yahoo's own weekly/monthly bars sometimes carry a bad high or low on the
    current, unfinished candle (a long false wick)."""
    out = {sym: {"d": [], "w": [], "m": []} for sym in symbols}
    if not symbols:
        return out
    import pandas as pd
    import yfinance as yf

    cutoff = (date.today() - timedelta(days=365 * HISTORY_YEARS + 2)).isoformat()
    try:
        df = yf.download(symbols, period=f"{HISTORY_YEARS}y", interval="1d", group_by="ticker",
                         auto_adjust=False, progress=False, threads=True)
    except Exception as e:  # network / rate limit: leave these charts empty
        print(f"Yahoo daily download failed: {e}")
        return out
    for sym in symbols:
        try:
            sub = df[sym] if isinstance(df.columns, pd.MultiIndex) else df
        except KeyError:
            continue
        sub = sub.dropna(subset=["Open", "High", "Low", "Close"])
        by_date = {}
        for ts, row in sub.iterrows():
            t = ts.strftime("%Y-%m-%d")
            if t < cutoff:
                continue
            o, h, l, c = (_sig(row[k]) for k in ("Open", "High", "Low", "Close"))
            by_date[t] = [t, o, max(o, h, l, c), min(o, h, l, c), c]
        daily = [by_date[t] for t in sorted(by_date)]
        out[sym]["d"] = daily
        out[sym]["w"] = _aggregate(daily, lambda d: d - timedelta(days=d.weekday()))
        out[sym]["m"] = _aggregate(daily, lambda d: d.replace(day=1))
    return out
    import pandas as pd
    import yfinance as yf

    cutoff = (date.today() - timedelta(days=365 * HISTORY_YEARS + 2)).isoformat()
    period = f"{HISTORY_YEARS}y"
    for key, interval in (("d", "1d"), ("w", "1wk"), ("m", "1mo")):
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
                if t < cutoff:
                    continue
                by_date[t] = [t] + [_sig(row[c]) for c in ("Open", "High", "Low", "Close")]
            out[sym][key] = [by_date[t] for t in sorted(by_date)]
    return out


def fetch_holdings(symbols):
    """Return {symbol: [[ticker, name, weight_pct], ...]} (top 10) or [] when unavailable."""
    out = {}
    if not symbols:
        return out
    import yfinance as yf
    for sym in symbols:
        try:
            df = yf.Ticker(sym).funds_data.top_holdings
        except Exception as e:  # no fund data, network, rate limit
            print(f"Holdings for {sym} unavailable: {e}")
            out[sym] = []
            continue
        rows = []
        if df is not None and not df.empty:
            name_col = next((c for c in df.columns if "name" in c.lower()), None)
            w_col = next((c for c in df.columns if "percent" in c.lower() or "weight" in c.lower()), None)
            for idx, r in df.head(10).iterrows():
                name = str(r[name_col]) if name_col and r[name_col] == r[name_col] else ""
                w = float(r[w_col]) * 100 if w_col and r[w_col] == r[w_col] else None
                rows.append([str(idx), name, round(w, 2) if w is not None else None])
        out[sym] = rows
    return out


def comment_of(r):
    """(comment, formatted date) when the row has both, else None."""
    text, when = r.get("cm"), r.get("cmd")
    text = str(text).strip() if text not in (None, "") else ""
    if not text or when in (None, ""):
        return None
    if isinstance(when, (datetime, date)):
        when = f"{when:%b} {when.day}, {when.year}"
    return text, str(when).strip()


def ex_of(symbol):
    return str(symbol).split(":")[0].strip().upper()


def _truthy(v):
    return v is True or str(v or "").strip().lower() in {"true", "yes", "1", "x"}


def read_tab(ws):
    """Return the tab's rows as dicts with keys t, name, tv, gf, ys, cap, pct, or None to skip."""
    heads = [str(c.value or "").strip().lower() for c in ws[1]]
    new_layout = COLUMNS["tv"] in heads or COLUMNS["ys"] in heads
    if new_layout:
        if ws.title.strip().startswith(SKIP_PREFIX):
            return None
        col = {k: heads.index(h) if h in heads else None for k, h in COLUMNS.items()}
    else:  # old layout: A ticker, B name, C TradingView or Yahoo symbol, D, E Market Cap
        yahoo = heads[2:3] == [YAHOO_HEADER]
        has_cap = heads[4:5] == ["market cap"]
        if not (yahoo or has_cap or ws.title.strip().lower() in EXTRA_TABS):
            return None
        holdings = ws.title.strip().lower() in HOLDINGS_TABS
        col = {"t": 0, "name": 1, "tv": None if yahoo else 2,
               "gf": None if yahoo or holdings else 3, "ys": 2 if yahoo else (3 if holdings else None),
               "cap": 4 if has_cap else None, "pct": 3 if yahoo else None}
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        get = lambda k: r[col[k]] if col[k] is not None and col[k] < len(r) else None
        row = {k: get(k) for k in col}
        for k in ("t", "name", "tv", "gf", "ys"):
            row[k] = str(row[k]).strip() if row[k] not in (None, "") else ""
        if row["tv"] or row["ys"]:
            rows.append(row)
    return rows


def fetch_bigcaps(cache_dir, stamp):
    """Download companiesmarketcap's CSV and keep US/Canadian companies at or above the
    smallest band. On success the list is saved to cache_dir/bigcaps.json; on any failure the
    last saved list is returned unchanged. Returns (rows, fetched_stamp, fresh) or (None, None, False)."""
    import csv
    cache = Path(cache_dir) / "bigcaps.json"
    try:
        req = urllib.request.Request(BIGCAPS_CSV, headers={"User-Agent": "Mozilla/5.0 (watchlist-pages)"})
        with urllib.request.urlopen(req, timeout=60) as r:
            text = r.read().decode("utf-8-sig")
        floor = min(lo for lo, _ in BIGCAP_TABS.values())
        rows = []
        for rec in csv.DictReader(io.StringIO(text)):
            rec = {k.strip().lower(): (v or "").strip() for k, v in rec.items() if k}
            cap = float(rec.get("marketcap") or 0)
            if rec.get("country") in BIGCAP_COUNTRIES and cap >= floor and rec.get("symbol"):
                rows.append({"name": rec.get("name", ""), "ys": rec["symbol"], "cap": cap,
                             "country": rec["country"]})
        if not rows:
            raise ValueError("no qualifying companies found in the CSV")
        # exchange for the TradingView symbol (the CSV has none)
        import yfinance as yf
        for row in rows:
            tk = row["ys"].split(".")[0].replace("-", ".")
            ex = None
            try:
                ex = YAHOO_EXCHANGES.get(str(yf.Ticker(row["ys"]).fast_info["exchange"]).upper())
            except Exception:
                pass
            row["tv"] = f"{ex}:{tk}" if ex else tk
        Path(cache_dir).mkdir(parents=True, exist_ok=True)
        cache.write_text(json.dumps({"fetched": stamp, "rows": rows}), encoding="utf-8")
        return rows, stamp, True
    except Exception as e:
        print(f"companiesmarketcap fetch failed, keeping the last list: {e}")
        try:
            saved = json.loads(cache.read_text(encoding="utf-8"))
            return saved["rows"], saved["fetched"], False
        except Exception:
            return None, None, False


def fetch_usdcad():
    """Latest USD/CAD close from Yahoo (CAD=X), or None if unavailable."""
    try:
        import yfinance as yf
        df = yf.download("CAD=X", period="5d", interval="1d", progress=False, auto_adjust=False)
        close = df["Close"].dropna()
        v = float(close.iloc[-1].iloc[0] if hasattr(close.iloc[-1], "iloc") else close.iloc[-1])
        return v if 0.5 < v < 3 else None
    except Exception as e:
        print(f"USD/CAD rate unavailable: {e}")
        return None


def fetch_highs(symbols):
    """Return {symbol: (highest monthly close, months since it, "YYYY-MM",
                        highest weekly close, months since it, "week ending ...")}
    over the trailing HIGH_MONTHS months including the current month and week. Monthly and
    weekly closes are the last daily close of each period (split-adjusted)."""
    out = {}
    if not symbols:
        return out
    import pandas as pd
    import yfinance as yf
    today = date.today()
    now_idx = today.year * 12 + today.month - 1
    first = now_idx - (HIGH_MONTHS - 1)
    start = date(first // 12, first % 12 + 1, 1)
    try:
        df = yf.download(symbols, start=start.isoformat(), interval="1d", group_by="ticker",
                         auto_adjust=False, progress=False, threads=True)
    except Exception as e:
        print(f"Yahoo price download for highs failed: {e}")
        return out
    for sym in symbols:
        try:
            close = (df[sym] if isinstance(df.columns, pd.MultiIndex) else df)["Close"].dropna()
        except KeyError:
            continue
        if close.empty:
            continue
        monthly, weekly = {}, {}
        for ts, v in close.items():
            monthly[ts.year * 12 + ts.month - 1] = float(v)   # last daily close of each month
            d = ts.date()
            weekly[d - timedelta(days=d.weekday())] = (float(v), d)   # last daily close of each week
        best = max((i for i in monthly if i >= first), key=lambda i: monthly[i], default=None)
        if best is None:
            continue
        wk = max(weekly, key=lambda k: weekly[k][0])
        wv, wd = weekly[wk]
        out[sym] = (_sig(monthly[best]), now_idx - best, f"{best // 12}-{best % 12 + 1:02d}",
                    _sig(wv), now_idx - (wd.year * 12 + wd.month - 1), f"week ending {wd:%b} {wd.day}, {wd.year}")
    return out


def fetch_analysts(symbols):
    """Return {symbol: {"s": [[n, median, avg] per window], "r": [[date, firm, stance, action, tp]]}}
    or None for a symbol when Yahoo couldn't be reached."""
    out = {}
    if not symbols:
        return out
    import statistics
    from concurrent.futures import ThreadPoolExecutor
    import pandas as pd
    import yfinance as yf
    today = date.today()

    def one(sym):
        try:
            df = yf.Ticker(sym).upgrades_downgrades
        except Exception as e:
            print(f"Analyst data for {sym} unavailable: {e}")
            return sym, None
        rows = []
        if df is not None and not df.empty:
            df = df.reset_index()
            cols = {c.lower(): c for c in df.columns}
            dcol = next((c for c in df.columns if "date" in c.lower()), None)
            tcol = cols.get("currentpricetarget")
            cutoff = today - timedelta(days=ANALYST_TABLE_DAYS)
            for _, r in df.iterrows():
                d = pd.Timestamp(r[dcol]).date() if dcol else None
                if d is None or d < cutoff:
                    continue
                t = r[tcol] if tcol else None
                t = round(float(t), 2) if t is not None and pd.notna(t) and float(t) > 0 else None
                pick = lambda k: str(r[cols[k]]) if k in cols and pd.notna(r[cols[k]]) else ""
                rows.append([d.isoformat(), pick("firm"), pick("tograde"), pick("action"), t])
        rows.sort(key=lambda x: x[0], reverse=True)
        stats = []
        for days in ANALYST_WINDOWS:
            since = (today - timedelta(days=days)).isoformat()
            tps = [x[4] for x in rows if x[0] >= since and x[4] is not None]
            stats.append([len(tps), round(statistics.median(tps), 2) if tps else None,
                          round(statistics.fmean(tps), 2) if tps else None])
        return sym, {"s": stats, "r": rows}

    with ThreadPoolExecutor(max_workers=4) as pool:
        for sym, res in pool.map(one, symbols):
            out[sym] = res
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", default=SHEET_XLSX)
    ap.add_argument("--out", default="watchlist-pages")
    ap.add_argument("--usdcad", type=float, default=1.38, help="FX rate used only for sorting")
    ap.add_argument("--cache-dir", default="cache", help="where the last good big-cap list is kept")
    args = ap.parse_args()

    wb = load(args.source)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    asof = date.today().strftime("%b %d, %Y").replace(" ", "\u00a0")   # non-breaking spaces: dates never split across lines
    pages = []

    fx = fetch_usdcad()
    fx_live = fx is not None
    fx = fx or args.usdcad
    print(f"USD/CAD: {fx:.4f} ({'live from Yahoo' if fx_live else 'fallback'})")
    list_notes = {}   # page file -> extra line under "Refreshed" (e.g. when its list was last updated)
    big_stamp = datetime.now(ZoneInfo("America/Toronto")).strftime("%b %d, %Y %H:%M ET").replace(" ", "\u00a0")   # non-breaking spaces: dates never split across lines
    big, big_fetched, big_fresh = fetch_bigcaps(args.cache_dir, big_stamp)
    print(f"companiesmarketcap: {'fresh' if big_fresh else ('cached from ' + str(big_fetched)) if big else 'unavailable'}")
    cap_file = Path(args.cache_dir) / "caps.json"
    try:
        cap_cache = json.loads(cap_file.read_text())
    except Exception:
        cap_cache = {}
    for ws in wb:
        band = BIGCAP_TABS.get(ws.title.strip().lower())
        if band and big:
            lo, hi = band
            sheet_rows = read_tab(ws) or []
            notes = {}
            for sr in sheet_rows:
                for key in (sr["t"], sr["ys"], sr["tv"].split(":")[-1]):
                    if key:
                        notes.setdefault(key.upper(), (sr.get("cm"), sr.get("cmd")))
            raw = []
            for b in big:
                if b["cap"] >= lo and (hi is None or b["cap"] < hi):
                    t = b["ys"].split(".")[0]
                    cm, cmd = next((notes[k] for k in (t.upper(), b["ys"].upper(), b["tv"].split(":")[-1].upper())
                                    if k in notes), (None, None))
                    raw.append({"t": t, "name": b["name"], "tv": b["tv"], "gf": "", "ys": b["ys"],
                                "cap": b["cap"], "pct": None, "dual": None, "cm": cm, "cmd": cmd})
            list_notes[f"{ws.title}.html"] = (f"List from companiesmarketcap.com, updated {big_fetched}"
                                              + ("" if big_fresh else " (latest update failed)"))
        else:
            raw = read_tab(ws)
        if not raw:
            continue
        yahoo = not any(r["tv"] for r in raw)
        # Stock tab: numeric market caps OR a filled boolean_dual_listed column. The second test keeps
        # sector pages intact when the published sheet's GOOGLEFINANCE formulas return errors/"Loading...".
        has_caps = not yahoo and (any(isinstance(r["cap"], (int, float)) and r["cap"] > 0 for r in raw)
                                  or any(r.get("dual") not in (None, "") for r in raw))
        holdings = ws.title.strip().lower() in HOLDINGS_TABS
        rows = []
        for r in raw:
            if yahoo:
                if r["ys"]:
                    rows.append({"t": r["t"] or r["ys"], "name": r["name"], "y": r["ys"],
                                 "pct": _truthy(r["pct"])})
                    if comment_of(r):
                        rows[-1]["cm"], rows[-1]["cmd"] = comment_of(r)
                continue
            if not r["tv"]:
                continue  # a TradingView tab: rows without a TradingView symbol are skipped
            tv = r["tv"]
            row = {"t": r["t"] or tv.split(":")[-1], "name": r["name"], "tv": tv}
            if comment_of(r):
                row["cm"], row["cmd"] = comment_of(r)
            if holdings:
                ex, _, tk = tv.partition(":")
                row["ys"] = r["ys"] or tk + TV_TO_YAHOO_SUFFIX.get(ex, "")
            if has_caps:  # stock tab: listing flag + analyst targets from Yahoo
                gx, _, gt = tv.partition(":")
                row["_gf"] = r["gf"] or (f"{TV_TO_GF_PREFIX[gx]}:{gt}" if gt and gx in TV_TO_GF_PREFIX else "")
                canadian = ex_of(tv) in CA_TV_PREFIXES or r["gf"].split(":")[0] in CAD_PREFIXES
                dual = _truthy(r.get("dual"))
                row["flag"] = "CAUS" if dual else ("CA" if canadian else "US")
                row["to_cad"] = dual or (canadian and CONVERT_CANADA_ONLY)
                ex, _, tk = tv.partition(":")
                row["as"] = r["ys"] or tk.replace(".", "-") + TV_TO_YAHOO_SUFFIX.get(ex, "")
                cap = r["cap"]
                if isinstance(cap, (int, float)) and cap > 0:
                    cap_cache[tv] = cap          # remember the last good value
                else:
                    cap = cap_cache.get(tv)      # sheet returned an error: reuse the last good value
                row["cur"] = "CAD" if r["gf"].split(":")[0] in CAD_PREFIXES else "USD"
                row["cap"] = cap if isinstance(cap, (int, float)) and cap > 0 else None
            rows.append(row)
        if not rows:
            continue

        if has_caps:
            def usd(r):
                if r["cap"] is None:
                    return -1
                return r["cap"] / fx if r["cur"] == "CAD" else r["cap"]
            rows.sort(key=usd, reverse=True)
        title = DISPLAY_NAMES.get(ws.title.strip().lower(), ws.title.replace("_", " ").title())
        pages.append((f"{ws.title}.html", title, rows, has_caps, yahoo))

    try:
        cap_file.parent.mkdir(parents=True, exist_ok=True)
        cap_file.write_text(json.dumps(cap_cache))
    except Exception as e:
        print(f"could not save market-cap cache: {e}")

    ysyms = sorted({r["y"] for _, _, rows, _, yahoo in pages if yahoo for r in rows})
    ydata = fetch_yahoo(ysyms)
    for _, _, rows, _, yahoo in pages:
        if yahoo:
            for r in rows:
                r.update(ydata.get(r["y"], {"d": [], "w": [], "m": []}))
    hsyms = sorted({r["ys"] for _, _, rows, _, _ in pages for r in rows if "ys" in r})
    hdata = fetch_holdings(hsyms)
    for _, _, rows, _, _ in pages:
        for r in rows:
            if "ys" in r:
                r["h"] = hdata.get(r.pop("ys"), [])
    asyms = sorted({r["as"] for _, _, rows, _, _ in pages for r in rows if "as" in r})
    adata = fetch_analysts(asyms)
    hdata_px = fetch_highs(asyms)
    for _, _, rows, _, _ in pages:
        for r in rows:
            if "as" in r:
                r["_hi"] = hdata_px.get(r["as"])
    for _, _, rows, _, _ in pages:
        for r in rows:
            if "as" in r:
                a = copy.deepcopy(adata.get(r.pop("as")))
                if a and r.pop("to_cad", False):  # Canadian and dual-listed: USD targets -> CAD
                    cv = lambda v: None if v is None else round(v * fx, 2)
                    a["s"] = [[n, cv(med), cv(avg)] for n, med, avg in a["s"]]
                    a["r"] = [x[:4] + [cv(x[4])] for x in a["r"]]
                    a["fx"] = round(fx, 4)
                r["a"] = a
            r.pop("to_cad", None)
    stamp = datetime.now(ZoneInfo("America/Toronto")).strftime("%b %d, %Y %H:%M ET").replace(" ", "\u00a0")   # non-breaking spaces: dates never split across lines

    def nav(current):
        items = []
        for f, t in [(p[0], p[1]) for p in pages] + [(RATINGS_FILE, RATINGS_TITLE)]:
            cur = ' aria-current="page"' if f == current else ""
            items.append(f'<a href="{f}"{cur}>{html.escape(t)}</a>')
        return "\n".join(items)

    def refreshed_html(fname):
        return f'<span class="dot"></span>Refreshed {stamp}'

    def usd_words(v):
        return f"US${v / 1e12:g} trillion" if v >= 1e12 else f"US${v / 1e9:g} billion"

    def notes_html(fname, footer):
        lines = []
        band = BIGCAP_TABS.get(fname[:-5].strip().lower()) if fname in list_notes else None
        if band:
            lo, hi = band
            rng = f"{usd_words(lo)} and up" if hi is None else f"{usd_words(lo)} to under {usd_words(hi)}"
            lines.append(f"<b>Threshold:</b> market cap of {html.escape(rng)}. US and Canadian companies only.")
        lines += [html.escape(x) for x in (list_notes.get(fname), footer.strip()) if x]
        return "".join(f"<span>{x}</span>" for x in lines)

    for fname, title, rows, has_caps, yahoo in pages:
        footer = "Charts are live from TradingView."
        if yahoo:
            footer = (f"Prices from Yahoo Finance as of {stamp}, refreshed hourly. "
                      "Charts by TradingView Lightweight Charts.")
        elif any("h" in r for r in rows):
            footer += f" Top holdings from Yahoo Finance as of {stamp}."
        elif has_caps and fname in list_notes:
            footer += (f" Companies and market caps (US dollars) from companiesmarketcap.com."
                       f" Analyst price targets from Yahoo Finance"
                       f" as of {stamp}; 2M and 4M cover the last {ANALYST_WINDOWS[0]} and"
                       f" {ANALYST_WINDOWS[1]} days.")
        elif has_caps:
            footer += (f" Market caps from Google Finance as of {asof}, in each listing’s currency;"
                       f" sorted using USD/CAD {fx:.4f}. Analyst price targets from Yahoo Finance"
                       f" as of {stamp}; 2M and 4M cover the last {ANALYST_WINDOWS[0]} and"
                       f" {ANALYST_WINDOWS[1]} days.")
        page = (PAGE.replace("__SCRIPT__", LW_SCRIPT if yahoo else TV_SCRIPT)
                    .replace("__VISIBLE_DAYS__", json.dumps(VISIBLE_DAYS))
                    .replace("__TITLE__", html.escape(title))
                    .replace("__NAV__", nav(fname))
                    .replace("__REFRESHED__", refreshed_html(fname))
                    .replace("__PNOTES__", notes_html(fname, footer))
                    .replace("__HAS_CAPS__", "true" if has_caps else "false")
                    .replace("__DATA__", json.dumps([{k: v for k, v in r.items() if not k.startswith("_")} for r in rows],
                                                    ensure_ascii=False, separators=(",", ":"))))
        (out / fname).write_text(page, encoding="utf-8")
        if yahoo:
            note = f"(Yahoo; {sum(not r['d'] for r in rows)} without data)"
        elif has_caps:
            note = f"({sum(r['cap'] is None for r in rows)} without market cap)"
        else:
            note = "(no market cap)"
        print(f"{fname:20} {len(rows):3} symbols  {note}")

    # Metrics page: every stock, one row per Google Finance symbol (so the same ticker on two
    # exchanges stays separate); blank cells where there's no data. Rows sorted by ticker.
    cands, tab_keys = {}, []
    for _, title, rows, has_caps, _ in pages:
        if not has_caps:
            continue
        keys = []
        for r in rows:
            key = r.get("_gf") or r["t"]
            keys.append(key)
            cands.setdefault(key, r)
        tab_keys.append((title, keys))
    # The same company listed in Canada and the US appears once, under its Canadian symbol.
    # Same company = same ticker and same name (so different companies sharing a ticker stay apart).
    def company(r):
        words = re.sub(r"[^a-z0-9 ]", " ", r["name"].lower()).split()
        words = [w for w in words if w not in {"inc", "corp", "corporation", "co", "company", "ltd", "limited",
                                              "plc", "holdings", "holding", "group", "the"}]
        return (r["t"].upper(), " ".join(words))
    by_company = {}
    for key, r in cands.items():
        by_company.setdefault(company(r), []).append(key)
    canon = {}
    for keys in by_company.values():
        keep = next((k for k in keys if k.split(":")[0] in CAD_PREFIXES), keys[0])
        for k in keys:
            canon[k] = keep
    ratings, groups = [], []
    for key, r in cands.items():
        if canon[key] == key:
            a = r.get("a")
            ratings.append((key, r["t"], r.get("flag"), a if a and a["s"][1][0] > 0 else None, r.get("_hi")))
    for title, keys in tab_keys:
        groups.append([title, list(dict.fromkeys(canon[k] for k in keys))])
    merged = sum(len(v) - 1 for v in by_company.values())
    ratings.sort(key=lambda x: (x[1], x[0]))
    num = lambda v: "" if v is None else f"{v:.2f}"
    px = lambda v: "" if v is None else (f"{v:.2f}" if v >= 1 else f"{v:.4f}")
    flags = {"CA": "🇨🇦", "US": "🇺🇸", "CAUS": "🇨🇦 🇺🇸"}
    def cells(a, hi):
        tp = "".join(f"<td>{n}</td><td>{num(med)}</td><td>{num(avg)}</td>" for n, med, avg in a["s"]) \
            if a else "<td></td>" * 6
        hm = (f'<td title="{hi[2]}">{px(hi[0])}</td><td>{hi[1]}</td>'
              f'<td title="{hi[5]}">{px(hi[3])}</td><td>{hi[4]}</td>') if hi else "<td></td>" * 4
        return tp + hm
    gf_cell = lambda key, t: html.escape(key) if key != t else ""
    trs = "\n".join(f'<tr data-key="{html.escape(key)}"><td>{gf_cell(key, t)}</td><td>{html.escape(t)}</td>'
                    f'<td>{flags.get(flag, "")}</td>{cells(a, hi)}</tr>'
                    for key, t, flag, a, hi in ratings)
    n_tp = sum(1 for x in ratings if x[3])
    rnote = "Analyst price targets and prices from Yahoo Finance."
    (out / RATINGS_FILE).write_text(
        RATINGS_PAGE.replace("__NAV__", nav(RATINGS_FILE)).replace("__TITLE__", html.escape(RATINGS_TITLE))
                    .replace("__NOTE__", rnote).replace("__STAMP__", stamp).replace("__ROWS__", trs)
                    .replace("__GROUPED__", GROUPED_JS.replace("__GROUPS__", json.dumps(groups, ensure_ascii=False))),
        encoding="utf-8")
    print(f"{RATINGS_FILE:20} {len(ratings):3} stocks ({n_tp} with targets, "
          f"{sum(1 for x in ratings if x[4])} with 36M highs)")

    links = "\n".join(f'  <li><a href="{f}">{html.escape(t)} <span>· {len(r)}</span></a></li>'
                      for f, t, r, *_ in pages)
    links += f'\n  <li><a href="{RATINGS_FILE}">{html.escape(RATINGS_TITLE)} <span>· {len(ratings)}</span></a></li>'
    # Landing page: index.html is a copy of the Indices page (or the first page if there's none).
    landing = next((f for f, t, *_ in pages if f[:-5].strip().lower() == "indices"), pages[0][0] if pages else None)
    if landing:
        (out / "index.html").write_text((out / landing).read_text(encoding="utf-8"), encoding="utf-8")
    print(f"\nWrote {len(pages)} pages + index.html to {out.resolve()}")


if __name__ == "__main__":
    main()
