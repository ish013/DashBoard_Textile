import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import re
import json
import io
import streamlit.components.v1 as components
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────
AUTO_REFRESH_SEC = 60

# Rates in the Chemical/Dye Rate History sheets don't change minute-to-minute, so
# the (comparatively expensive) rate-correction + re-aggregation pass is cached on
# its own, much longer interval — independent of the 60s production-data refresh.
# Bump this if you want corrections to reflect rate-history edits sooner/later.
RATE_REFRESH_SEC = 900  # 15 minutes

st.set_page_config(
    page_title="Dyeing Operations Dashboard",
    page_icon="🎨",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Real auto-refresh (the old <script> tag was stripped by Streamlit and never ran).
# pip install streamlit-autorefresh  — degrades gracefully if not installed.
# try:
#     from streamlit_autorefresh import st_autorefresh
#     st_autorefresh(interval=AUTO_REFRESH_SEC * 1000, key="auto_refresh_tick")
# except Exception:
#     pass



# ─────────────────────────────────────────────
# CSS  (original kept verbatim + a few cost classes)
# ─────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
.stApp { background-color: #f5f6fa; }

[data-testid="stSidebar"] { background: #ffffff !important; border-right: 1px solid #e2e6ed !important; box-shadow: 2px 0 12px rgba(0,0,0,0.04); }
[data-testid="stSidebar"] * { color: #374151 !important; }
[data-testid="stSidebar"] h3 { color: #111827 !important; font-weight: 700 !important; }

[data-testid="metric-container"] {
  background: #ffffff; border: 1px solid #e8ecf2; border-radius: 16px;
  padding: 20px 24px !important; box-shadow: 0 1px 4px rgba(0,0,0,0.05);
  transition: box-shadow .2s, border-color .2s;
}
[data-testid="metric-container"]:hover { box-shadow: 0 4px 16px rgba(0,0,0,0.10); border-color: #d97706; }
[data-testid="stMetricValue"] { font-family: 'JetBrains Mono', monospace !important; font-size: 1.75rem !important; font-weight: 700 !important; color: #111827 !important; }
[data-testid="stMetricLabel"] { font-size: 0.72rem !important; color: #6b7280 !important; text-transform: uppercase; letter-spacing: .07em; font-weight: 600 !important; }

.ratio-metric-card { background: linear-gradient(135deg, #fffbeb, #fef3c7); border: 1.5px solid #fde68a; border-radius: 16px; padding: 20px 24px; box-shadow: 0 1px 4px rgba(217,119,6,0.10); transition: box-shadow .2s, border-color .2s; height: 100%; }
.ratio-metric-card:hover { box-shadow: 0 4px 16px rgba(217,119,6,0.18); border-color: #d97706; }
.ratio-metric-label { font-size: 0.72rem; color: #92400e; text-transform: uppercase; letter-spacing: .07em; font-weight: 600; margin-bottom: 6px; }
.ratio-metric-value { font-family: 'JetBrains Mono', monospace; font-size: 1.75rem; font-weight: 700; color: #92400e; line-height: 1.1; }
.ratio-metric-sub { font-size: 0.72rem; color: #b45309; margin-top: 5px; font-weight: 500; }

/* cost variant of the ratio widget (blue/green) */
.cost-metric-card { background: linear-gradient(135deg,#ecfdf5,#d1fae5); border:1.5px solid #a7f3d0; border-radius:16px; padding:20px 24px; box-shadow:0 1px 4px rgba(5,150,105,0.10); height:100%; }
.cost-metric-label { font-size:0.72rem;color:#065f46;text-transform:uppercase;letter-spacing:.07em;font-weight:600;margin-bottom:6px; }
.cost-metric-value { font-family:'JetBrains Mono',monospace;font-size:1.75rem;font-weight:700;color:#065f46;line-height:1.1; }
.cost-metric-sub { font-size:0.72rem;color:#047857;margin-top:5px;font-weight:500; }

.filter-bar-wrap { background:#ffffff;border:1px solid #e8ecf2;border-radius:16px;padding:16px 20px 10px;margin-bottom:20px;box-shadow:0 1px 4px rgba(0,0,0,0.04); }
.filter-bar-title { font-size:0.75rem;font-weight:700;color:#6b7280;text-transform:uppercase;letter-spacing:.08em;margin-bottom:10px; }

[data-testid="stPlotlyChart"] > div { border-radius:16px !important;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,0.06); }
.stMultiSelect [data-baseweb="tag"] { background:#fef3c7 !important;color:#92400e !important;border-radius:6px !important; }
[data-testid="stExpander"] { background:#ffffff !important;border:1px solid #e8ecf2 !important;border-radius:14px !important;box-shadow:0 1px 4px rgba(0,0,0,0.04); }

.live-badge { display:inline-flex;align-items:center;gap:6px;background:#f0fdf4;border:1px solid #bbf7d0;border-radius:20px;padding:5px 12px;font-size:12px;color:#15803d;font-weight:500; }
.live-dot { width:7px;height:7px;border-radius:50%;background:#22c55e;animation:pulse 2s infinite; }
@keyframes pulse { 0%,100%{opacity:1}50%{opacity:.3} }

.sum-table { width:100%;border-collapse:collapse;font-family:'Inter',sans-serif;font-size:13px;background:#ffffff;border-radius:12px;overflow:hidden; }
.sum-table th { background:#f3f4f6;color:#6b7280;text-transform:uppercase;font-size:11px;letter-spacing:.06em;padding:11px 16px;border-bottom:1px solid #e5e7eb;text-align:left;font-weight:600; }
.sum-table td { padding:10px 16px;color:#1f2937;border-bottom:1px solid #f3f4f6;font-family:'JetBrains Mono',monospace;font-size:12px; }
.sum-table td:first-child { font-family:'Inter',sans-serif;color:#d97706;font-weight:600; }
.sum-table tr:hover td { background:#fafafa; }

.section-header { background:linear-gradient(135deg,#1e3a5f,#2d5f8a);color:#fff;border-radius:14px;padding:14px 22px;margin:24px 0 16px;display:flex;align-items:center;gap:12px;font-size:1rem;font-weight:700;letter-spacing:-.2px; }

.insight-card { background:#ffffff;border:1px solid #e8ecf2;border-radius:14px;padding:14px 18px;margin-bottom:10px;box-shadow:0 1px 4px rgba(0,0,0,0.05);display:flex;align-items:flex-start;gap:12px;font-size:13px;color:#374151; }
.insight-icon { font-size:20px;flex-shrink:0;margin-top:1px; }
.insight-text strong { color:#111827; }
.insight-card.warn  { border-left:4px solid #f59e0b;background:#fffbeb; }
.insight-card.risk  { border-left:4px solid #ef4444;background:#fef2f2; }
.insight-card.good  { border-left:4px solid #10b981;background:#f0fdf4; }
.insight-card.info  { border-left:4px solid #3b82f6;background:#eff6ff; }

.leaderboard-table { width:100%;border-collapse:collapse;font-family:'Inter',sans-serif;font-size:12px;background:#ffffff;border-radius:12px;overflow:hidden; }
.leaderboard-table th { background:#1e3a5f;color:#ffffff;padding:9px 14px;text-align:left;font-size:11px;letter-spacing:.05em;font-weight:600; }
.leaderboard-table td { padding:9px 14px;color:#1f2937;border-bottom:1px solid #f3f4f6;font-family:'JetBrains Mono',monospace;font-size:11px; }
.leaderboard-table td:first-child { font-family:'Inter',sans-serif;font-weight:700;color:#d97706;text-align:center; }
.leaderboard-table td:nth-child(2) { font-family:'Inter',sans-serif;color:#111827;font-weight:600; }
.leaderboard-table tr:hover td { background:#fef3c7; }

.mom-card { background:#ffffff;border:1px solid #e8ecf2;border-radius:14px;padding:18px 20px;text-align:center;box-shadow:0 1px 4px rgba(0,0,0,0.05); }
.mom-card .val { font-family:'JetBrains Mono',monospace;font-size:1.6rem;font-weight:700;color:#111827; }
.mom-card .lbl { font-size:11px;color:#6b7280;text-transform:uppercase;letter-spacing:.07em;margin-top:4px;font-weight:600; }
.mom-card .delta-pos { color:#10b981;font-size:13px;font-weight:600;margin-top:4px; }
.mom-card .delta-neg { color:#ef4444;font-size:13px;font-weight:600;margin-top:4px; }
.mom-card .delta-neu { color:#6b7280;font-size:13px;font-weight:600;margin-top:4px; }

.day-header { background:linear-gradient(135deg,#1e3a5f,#2d5f8a);color:#fff;border-radius:14px;padding:16px 24px;margin-bottom:16px;display:flex;align-items:center;justify-content:space-between; }

.prod-sheet-table { width:100%;border-collapse:collapse;font-family:'Inter',sans-serif;font-size:12px; }
.prod-sheet-table th { background:#1e3a5f;color:#ffffff;padding:8px 10px;text-align:center;font-size:11px;letter-spacing:.04em;border:1px solid #2d4f7a; }
.prod-sheet-table td { padding:7px 10px;border:1px solid #e5e7eb;color:#1f2937;text-align:center;font-family:'JetBrains Mono',monospace;font-size:11px; }
.prod-sheet-table tr:nth-child(even) td { background:#f8faff; }
.prod-sheet-table tr:hover td { background:#fef3c7; }
.prod-sheet-total td { background:#1e3a5f !important;color:#ffffff !important;font-weight:700; }
/* Total ₹/Kg threshold highlight — higher specificity (.prod-sheet-total td.tpk-…)
   than the plain ".prod-sheet-total td" rule above, so these always win. */
.prod-sheet-total td.tpk-yellow { background:#fde68a !important; color:#92400e !important; }
.prod-sheet-total td.tpk-red    { background:#fecaca !important; color:#b91c1c !important; }

.stButton > button { border-radius:10px !important;font-weight:600 !important;font-size:0.85rem !important;transition:all .15s !important; }
.chart-card { background:#ffffff;border:1px solid #e8ecf2;border-radius:16px;padding:4px;box-shadow:0 1px 4px rgba(0,0,0,0.05);margin-bottom:4px; }

.section-divider-label { display:flex;align-items:center;gap:12px;margin:28px 0 20px; }
.section-divider-label span { font-size:1.05rem;font-weight:800;color:#111827;letter-spacing:-.3px;white-space:nowrap; }
.section-divider-label hr { flex:1;border:none;border-top:2px solid #e8ecf2;margin:0; }

hr { border-color:#e8ecf2 !important; }
h2, h3 { color:#111827 !important;font-weight:700 !important; }

/* ── Executive hero band ── */
.hero-band { background:linear-gradient(135deg,#0f2544 0%,#1e3a5f 45%,#2d5f8a 100%);
  border-radius:20px; padding:22px 26px 20px; margin:4px 0 14px;
  box-shadow:0 12px 32px rgba(30,58,95,.28); animation:fadeUp .5s ease both; }
.hero-title { color:rgba(255,255,255,.85); font-size:.78rem; font-weight:700; letter-spacing:.12em;
  text-transform:uppercase; margin-bottom:14px; display:flex; justify-content:space-between; align-items:center; }
.hero-title .ht-scope { font-size:.72rem; font-weight:600; background:rgba(255,255,255,.12);
  border:1px solid rgba(255,255,255,.18); border-radius:20px; padding:4px 12px; letter-spacing:.04em; }
.hero-grid { display:flex; flex-wrap:wrap; gap:12px; }
.hero-kpi { flex:1 1 138px; min-width:138px; background:rgba(255,255,255,.07);
  border:1px solid rgba(255,255,255,.13); border-radius:14px; padding:13px 16px;
  transition:background .2s, transform .2s; }
.hero-kpi:hover { background:rgba(255,255,255,.13); transform:translateY(-2px); }
.hk-lbl { font-size:.64rem; color:#bcd3ea; text-transform:uppercase; letter-spacing:.08em; font-weight:600; }
.hk-val { font-family:'JetBrains Mono',monospace; font-size:1.42rem; font-weight:700; color:#ffffff; margin-top:5px; line-height:1.1; }
.hk-sub { font-size:.68rem; color:#8fb3d9; margin-top:4px; font-weight:500; }

/* ── Decision signal chips ── */
.chip-row { display:flex; flex-wrap:wrap; gap:8px; margin:0 0 18px; animation:fadeUp .6s ease both; }
.chip { display:inline-flex; align-items:center; gap:7px; border-radius:20px; padding:6px 14px;
  font-size:12px; font-weight:600; border:1px solid; }
.chip.ok   { background:#f0fdf4; border-color:#bbf7d0; color:#15803d; }
.chip.warn { background:#fffbeb; border-color:#fde68a; color:#92400e; }
.chip.risk { background:#fef2f2; border-color:#fecaca; color:#b91c1c; animation:chipPulse 2.4s infinite; }
@keyframes chipPulse { 0%,100%{box-shadow:0 0 0 0 rgba(239,68,68,.25)} 50%{box-shadow:0 0 0 5px rgba(239,68,68,0)} }

/* ── Premium tab navigation ── */
.stTabs [data-baseweb="tab-list"] { gap:6px; background:#ffffff; padding:6px; border-radius:14px;
  border:1px solid #e8ecf2; box-shadow:0 1px 4px rgba(0,0,0,.04); flex-wrap:wrap; }
.stTabs [data-baseweb="tab"] { border-radius:10px; padding:8px 18px; font-weight:600; font-size:.85rem;
  color:#6b7280; background:transparent; transition:all .18s; }
.stTabs [data-baseweb="tab"]:hover { background:#f3f4f6; color:#111827; }
.stTabs [aria-selected="true"] { background:linear-gradient(135deg,#1e3a5f,#2d5f8a) !important;
  color:#ffffff !important; box-shadow:0 3px 10px rgba(30,58,95,.30); }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display:none; }
.stTabs [data-baseweb="tab-panel"] { padding-top:18px; }

@keyframes fadeUp { from{opacity:0;transform:translateY(8px)} to{opacity:1;transform:translateY(0)} }

/* ── Print / PDF export (used by the "Download as PDF" button) ──
   Hides everything except the element carrying .print-area when a
   print is triggered from inside it (see print_pdf_button()). */
@media print {
  [data-testid="stSidebar"],
  [data-testid="stHeader"],
  [data-testid="stToolbar"],
  .stButton,
  #MainMenu,
  footer,
  .stTabs [data-baseweb="tab-list"],
  .live-badge,
  .filter-bar-wrap { display: none !important; }
  .stApp { background: #ffffff !important; }
  .prod-sheet-table, .prod-sheet-table th, .prod-sheet-table td,
  .prod-sheet-total td {
    -webkit-print-color-adjust: exact; print-color-adjust: exact;
  }
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# PARTY NAME MERGES  (old name → merged display name)
# Add more entries here anytime two parties should be combined into one.
# Matching is exact (after whitespace trim) against the "Party Name" field
# coming from Zoho, so make sure the left-hand keys match Zoho's spelling.
# ─────────────────────────────────────────────
PARTY_MERGE_MAP = {
    "Arven Tex Fab": "Arven Tex Fab /Variety",
    "Variety": "Arven Tex Fab /Variety",
}

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def fmt_in(n):
    try:
        n = int(n)
        s = str(abs(n))
        sign = "-" if n < 0 else ""
        if len(s) <= 3:
            return sign + s
        last3 = s[-3:]
        rest  = s[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:]); rest = rest[:-2]
        if rest:
            groups.append(rest)
        return sign + ",".join(reversed(groups)) + "," + last3
    except:
        return str(n)

def fmt_cur(n):
    try:
        return "₹" + fmt_in(int(round(float(n))))
    except:
        return "₹0"

# Party Ledger "Total ₹/Kg" threshold highlight (client-specified):
#   > 10  → red     (high-cost lot, needs attention)
#   > 7   → yellow  (caution)
#   <= 7  → no highlight — leave the cell as-is (client explicitly does not
#           want a green highlight for the normal/low range)
# Returns (bg, fg) hex pair, or None if no highlight should be applied.
# Shared by the on-screen table / PDF (hex used as inline CSS) and the Excel
# export (hex used as openpyxl fill/font colors, without the "#").
def total_per_kg_colors(val):
    try:
        v = float(val)
    except (TypeError, ValueError):
        v = 0.0
    if v > 10:
        return "#fecaca", "#b91c1c"   # red bg, red text
    elif v > 7:
        return "#fde68a", "#92400e"   # yellow bg, amber text
    else:
        return None

def total_per_kg_class(val):
    """CSS class name for the HTML/PDF table cell — a dedicated class with higher
    specificity than '.prod-sheet-total td' beats it in the normal cascade, instead
    of relying on inline-style-vs-stylesheet !important precedence (which some
    browsers/render contexts were not resolving the way we expected)."""
    try:
        v = float(val)
    except (TypeError, ValueError):
        v = 0.0
    if v > 10:
        return "tpk-red"
    elif v > 7:
        return "tpk-yellow"
    return ""

PLOTLY_CFG = dict(
    scrollZoom=True, displayModeBar=True,
    modeBarButtonsToRemove=["select2d", "lasso2d", "autoScale2d"],
    modeBarButtonsToAdd=["pan2d"], displaylogo=False, dragmode="pan",
)
PLOTLY_LAYOUT = dict(
    paper_bgcolor="rgba(255,255,255,1)", plot_bgcolor="rgba(248,249,252,1)",
    font=dict(family="Inter", color="#6b7280", size=12),
    margin=dict(l=10, r=10, t=44, b=10),
    legend=dict(bgcolor="rgba(255,255,255,0.9)", bordercolor="#e5e7eb", borderwidth=1, font=dict(color="#374151", size=11)),
    xaxis=dict(gridcolor="#f0f0f0", zerolinecolor="#e5e7eb", linecolor="#e5e7eb"),
    yaxis=dict(gridcolor="#f0f0f0", zerolinecolor="#e5e7eb", linecolor="#e5e7eb"),
    dragmode="pan",
    hoverlabel=dict(bgcolor="#111827", font_size=12, font_family="Inter",
                    font_color="#ffffff", bordercolor="#111827"),
)
PALETTE = ["#d97706","#3b82f6","#8b5cf6","#10b981","#ef4444","#f59e0b","#06b6d4","#ec4899","#84cc16","#f43f5e","#6366f1","#14b8a6","#fb923c","#a855f7","#64748b"]

def apply_layout(fig, title="", height=320, show_legend=True):
    fig.update_layout(**PLOTLY_LAYOUT,
        title=dict(text=title, font=dict(size=14, color="#111827"), x=0),
        height=height, showlegend=show_legend)
    fig.update_xaxes(showgrid=True, gridwidth=1)
    fig.update_yaxes(showgrid=True, gridwidth=1)
    return fig

def pc(fig, **kwargs):
    st.plotly_chart(fig, use_container_width=True, config=PLOTLY_CFG, **kwargs)

def parse_dates(series):
    formats = ["%d-%b-%Y","%d %B %Y","%d-%m-%Y","%Y-%m-%d","%m/%d/%Y","%d/%m/%Y","%d %b %Y","%d/%b/%Y","%d-%b-%y"]
    for fmt in formats:
        parsed = pd.to_datetime(series, format=fmt, errors="coerce")
        if parsed.notna().sum() > len(series) * 0.5:
            mask = parsed.isna()
            if mask.any():
                parsed[mask] = pd.to_datetime(series[mask], errors="coerce")
            return parsed
    return pd.to_datetime(series, errors="coerce")

def section_header(icon, title, subtitle=""):
    sub_html = f"<div style='font-size:.78rem;opacity:.75;margin-top:3px;font-weight:400;'>{subtitle}</div>" if subtitle else ""
    st.markdown(f"""<div class="section-header"><div style="font-size:22px;">{icon}</div>
      <div><div>{title}</div>{sub_html}</div></div>""", unsafe_allow_html=True)

def insight_card(text, kind="info", icon=None):
    icons = {"warn": "⚠️", "risk": "🔴", "good": "✅", "info": "💡"}
    ic = icon or icons.get(kind, "💡")
    st.markdown(f"""<div class="insight-card {kind}"><div class="insight-icon">{ic}</div>
      <div class="insight-text">{text}</div></div>""", unsafe_allow_html=True)

def section_divider(label):
    st.markdown(f"""<div class="section-divider-label"><span>{label}</span><hr/></div>""", unsafe_allow_html=True)

def ratio_widget(ratio_val):
    st.markdown(f"""<div class="ratio-metric-card">
      <div class="ratio-metric-label">📐 Mtr ÷ KG Ratio</div>
      <div class="ratio-metric-value">{ratio_val}x</div>
      <div class="ratio-metric-sub">Every 1 kg = {ratio_val} metres</div></div>""", unsafe_allow_html=True)

def cost_widget(value, label, sub):
    st.markdown(f"""<div class="cost-metric-card">
      <div class="cost-metric-label">{label}</div>
      <div class="cost-metric-value">{value}</div>
      <div class="cost-metric-sub">{sub}</div></div>""", unsafe_allow_html=True)


def print_pdf_button(label="🖨️ Download / Print as PDF"):
    """One-click browser print-to-PDF for the WHOLE current page.
    Kept for any small/simple view. NOT used for the Party Ledger anymore —
    see open_print_window() below, which avoids the Out-of-Memory crash on
    large tables by printing a separate, lightweight document instead of the
    whole heavy dashboard (sidebar + hidden tabs + charts all still in the DOM)."""
    components.html(f"""
        <button onclick="window.parent.print()" style="
            width:100%;background:linear-gradient(135deg,#1e3a5f,#2d5f8a);color:#fff;border:none;
            border-radius:10px;padding:10px 18px;font-weight:600;font-size:0.85rem;
            font-family:'Inter',sans-serif;cursor:pointer;
            box-shadow:0 3px 10px rgba(30,58,95,.25);">
            {label}
        </button>
    """, height=48)


def open_print_window(inner_html, title="Report", label="🖨️ Download / Print as PDF"):
    """Prints ONLY `inner_html` in a brand-new, bare browser tab — not the live
    dashboard. This is what actually fixes the 'Out of Memory' crash: the old
    approach (window.parent.print()) made the browser paginate the entire
    Streamlit app (sidebar, every hidden tab, every Plotly chart still sitting
    in the DOM) *plus* a table that can run into thousands of rows on a wide
    date range — too much for the print renderer to hold in memory at once.
    A separate plain-HTML tab has none of that overhead: no React/Streamlit
    runtime, no charts, no other views, just the table itself."""
    safe_html  = json.dumps(inner_html)
    safe_title = json.dumps(title)
    components.html(f"""
        <button id="pdf-btn" style="
            width:100%;background:linear-gradient(135deg,#1e3a5f,#2d5f8a);color:#fff;border:none;
            border-radius:10px;padding:10px 18px;font-weight:600;font-size:0.85rem;
            font-family:'Inter',sans-serif;cursor:pointer;
            box-shadow:0 3px 10px rgba(30,58,95,.25);">
            {label}
        </button>
        <script>
        document.getElementById('pdf-btn').addEventListener('click', function() {{
            var w = window.open('', '_blank');
            if (!w) {{ alert('Please allow pop-ups for this site, then click the button again.'); return; }}
            var html = {safe_html};
            var title = {safe_title};
            w.document.open();
            w.document.write(
                '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + title + '</title>' +
                '<style>' +
                '@page {{ size: A4 landscape; margin: 10mm; }}' +
                'body{{font-family:Arial,Helvetica,sans-serif;margin:0;color:#1f2937;}}' +
                'h2{{margin:0 0 4px;}}' +
                '.sub{{color:#6b7280;font-size:12px;margin-bottom:14px;}}' +
                'table{{width:100%;border-collapse:collapse;font-size:11px;}}' +
                'th{{background:#1e3a5f;color:#fff;padding:6px 8px;text-align:center;font-size:10px;border:1px solid #2d4f7a;}}' +
                'td{{padding:5px 8px;border:1px solid #e5e7eb;text-align:center;font-size:10px;}}' +
                'tr:nth-child(even) td{{background:#f8faff;}}' +
                '.prod-sheet-total td{{background:#1e3a5f !important;color:#fff !important;font-weight:700;-webkit-print-color-adjust:exact;print-color-adjust:exact;}}' +
                '.prod-sheet-total td.tpk-yellow{{background:#fde68a !important;color:#92400e !important;}}' +
                '.prod-sheet-total td.tpk-red{{background:#fecaca !important;color:#b91c1c !important;}}' +
                'tr{{page-break-inside:avoid;}}' +
                '</style></head><body>' + html + '</body></html>'
            );
            w.document.close();
            w.focus();
            setTimeout(function() {{ w.print(); }}, 350);
        }});
        </script>
    """, height=48)


def build_ledger_excel(lots, items, grand_gqty, grand_chem, grand_dye, grand_amount, date_from, date_to):
    """Build the Party Ledger / Challan Report as a real .xlsx workbook — same
    layout as the on-screen table: one header row per lot, its chemical/dye
    line-items underneath, a bold Sub Total row, and a grand-total row at the
    very end. Returns raw xlsx bytes, ready for st.download_button."""
    headers = ["#", "Date", "Customer", "Lot No", "Product", "Colour / Item", "G.Qty",
               "Qty (kg)", "Rate", "Amount", "Chem ₹/Kg", "Dye ₹/Kg", "Total ₹/Kg"]
    n_cols = len(headers)

    wb = Workbook()
    ws = wb.active
    ws.title = "Party Ledger"

    navy_fill  = PatternFill("solid", fgColor="1E3A5F")
    white_bold = Font(color="FFFFFF", bold=True)
    grey_font  = Font(color="6B7280")
    thin       = Side(style="thin", color="D9D9D9")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left   = Alignment(horizontal="left", vertical="center")

    # title
    ws.cell(row=1, column=1,
            value=f"Party Ledger / Challan Report  —  From {date_from.strftime('%d/%m/%Y')} "
                  f"To {date_to.strftime('%d/%m/%Y')}  ·  filtered by Chemical/Dye Date")
    ws.cell(row=1, column=1).font = Font(bold=True, size=13)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)

    # header row
    header_row = 3
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=c, value=h)
        cell.fill = navy_fill; cell.font = white_bold
        cell.alignment = center; cell.border = cell_border

    r_idx = header_row + 1
    for i, r in lots.iterrows():
        gqty = r["Weight"]
        ws.append([i + 1, r["Recipe Date"].strftime("%d-%m-%Y"), r["Party Name"],
                   r.get("LOT NO.", ""), r["QUALITY"], r["SHADE"], round(gqty), "", "", "", "", "", ""])
        r_idx += 1

        lot_all = items[items["_parent"] == r["_id"]]
        dye_items  = lot_all[lot_all["Type"] == "Dye"].sort_values("Cost", ascending=False)
        chem_items = lot_all[lot_all["Type"] == "Chemical"].sort_values("Cost", ascending=False)
        lot_chem = lot_dye = 0.0

        for _, it in dye_items.iterrows():
            qty_kg = it["Quantity_g"] / 1000.0
            lot_dye += it["Cost"]
            ws.append(["", "", "", "", "", it["Item"], "", round(qty_kg, 2),
                       round(it["Rate_per_Kg"], 2), round(it["Cost"], 2), "", "", ""])
            for c in range(1, n_cols + 1):
                ws.cell(row=r_idx, column=c).font = grey_font
            r_idx += 1

        for _, it in chem_items.iterrows():
            qty_kg = it["Quantity_g"] / 1000.0
            lot_chem += it["Cost"]
            ws.append(["", "", "", "", "", it["Item"], "", round(qty_kg, 2),
                       round(it["Rate_per_Kg"], 2), round(it["Cost"], 2), "", "", ""])
            for c in range(1, n_cols + 1):
                ws.cell(row=r_idx, column=c).font = grey_font
            r_idx += 1

        lot_amount = lot_chem + lot_dye
        chem_per_kg  = (lot_chem / gqty) if gqty else 0
        dye_per_kg   = (lot_dye / gqty) if gqty else 0
        total_per_kg = (lot_amount / gqty) if gqty else 0
        ws.append([f"Sub Total {r.get('LOT NO.', '')}", "", "", "", "", "", round(gqty),
                   "", "", round(lot_amount, 2), round(chem_per_kg, 2),
                   round(dye_per_kg, 2), round(total_per_kg, 2)])
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r_idx, column=c)
            cell.fill = navy_fill; cell.font = white_bold
        # Total ₹/Kg (col 13) — threshold highlight overrides the navy sub-total
        # fill for just this cell: >10 red, >7 yellow, <=7 left as default navy.
        tpk_colors = total_per_kg_colors(total_per_kg)
        if tpk_colors:
            tpk_bg, tpk_fg = tpk_colors
            tpk_cell = ws.cell(row=r_idx, column=13)
            tpk_cell.fill = PatternFill("solid", fgColor=tpk_bg.lstrip("#"))
            tpk_cell.font = Font(color=tpk_fg.lstrip("#"), bold=True)
        r_idx += 1

    # borders + alignment for every data row
    for row in ws.iter_rows(min_row=header_row + 1, max_row=r_idx - 1, min_col=1, max_col=n_cols):
        for cell in row:
            cell.border = cell_border
            cell.alignment = left if cell.column in (3, 5, 6) else center

    # grand totals summary block
    r_idx += 1
    summary = [
        ("Lots", len(lots)),
        ("Total G.Qty (kg)", round(grand_gqty)),
        ("Total Chemical Amount", round(grand_chem, 2)),
        ("Total Dye Amount", round(grand_dye, 2)),
        ("Total Amount", round(grand_amount, 2)),
    ]
    for label, value in summary:
        ws.cell(row=r_idx, column=1, value=label).font = Font(bold=True)
        ws.cell(row=r_idx, column=2, value=value).font = Font(bold=True)
        r_idx += 1

    # column widths
    widths = [5, 12, 22, 12, 16, 18, 10, 10, 10, 12, 10, 10, 11]
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def render_executive_snapshot(data, full=None, label=""):
    """Hero band with the headline numbers + traffic-light decision chips.
    This is the first thing a stakeholder sees — everything below is drill-down."""
    wt = int(data["Weight"].sum()); mt = int(data["MTRS"].sum()); lots = len(data)
    parties = data["Party Name"].nunique(); days = data["Production Date"].nunique()
    ratio = round(mt / wt, 2) if wt else 0

    def pct_of(part, whole):
        return f"{part/whole*100:.1f}% of total" if whole and part != whole else "all data"

    kpis = [
        ("⚖️", "Weight (kg)", fmt_in(wt), pct_of(wt, int(full["Weight"].sum())) if full is not None else ""),
        ("📏", "Metres", fmt_in(mt), pct_of(mt, int(full["MTRS"].sum())) if full is not None else ""),
        ("🧵", "Lots", fmt_in(lots), f"{parties} parties"),
        ("📐", "Mtr ÷ KG", f"{ratio}x", "efficiency ratio"),
    ]
    if days > 1:
        kpis.append(("📅", "Working Days", str(days), f"{fmt_in(int(round(wt/days)))} kg/day"))
    if HAS_COST:
        cost = data["Total Cost"].sum()
        ckg = cost / wt if wt else 0
        dye_c = data["Total Dye Cost"].sum(); chem_c = data["Total Chemical Cost"].sum()
        share = dye_c / (dye_c + chem_c) * 100 if (dye_c + chem_c) else 0
        kpis += [("💰", "Total Cost", fmt_cur(cost), f"₹{ckg:.2f} / kg"),
                 ("🧴", "Dye Share", f"{share:.0f}%", f"chemical {100-share:.0f}%")]

    cells = "".join(
        f"<div class='hero-kpi'><div class='hk-lbl'>{i} {l}</div>"
        f"<div class='hk-val'>{v}</div><div class='hk-sub'>{s}&nbsp;</div></div>"
        for i, l, v, s in kpis)
    st.markdown(f"""<div class="hero-band">
      <div class="hero-title"><span>📊 Executive Snapshot</span><span class="ht-scope">{label}</span></div>
      <div class="hero-grid">{cells}</div></div>""", unsafe_allow_html=True)

    # traffic-light decision signals
    chips = []
    pshare = data.groupby("Party Name")["Weight"].sum()
    if wt and not pshare.empty:
        top_p = pshare.idxmax(); top_pct = pshare.max() / wt * 100
        cls = "risk" if top_pct > 40 else ("warn" if top_pct > 30 else "ok")
        chips.append((cls, f"🏭 Top party {top_p}: {top_pct:.0f}% of volume"))
    if lots:
        sp = (data["Weight"] < 200).sum() / lots * 100
        cls = "risk" if sp > 30 else ("warn" if sp > 15 else "ok")
        chips.append((cls, f"📦 Small lots (&lt;200 kg): {sp:.0f}%"))
    if "Total Cost Amount" in data.columns and data["Total Cost Amount"].sum() > 0:
        tt = data[data["Business Type"].isin(["Airmesh", "Towel", "Thin Quality"])]
        if not tt.empty:
            nred = int((tt["Total Cost Amount"] >= 10).sum())
            chips.append(("risk" if nred else "ok", f"🚦 Cost flags ≥₹10: {nred}"))
    if "M.No." in data.columns and data["M.No."].nunique() > 1:
        mwt = data.groupby("M.No.")["Weight"].sum()
        n_under = int((mwt < mwt.mean() * 0.7).sum())
        chips.append(("warn" if n_under else "ok", f"⚙️ Underutilized machines: {n_under}"))
    html = "".join(f"<span class='chip {c}'>{t}</span>" for c, t in chips)
    st.markdown(f"<div class='chip-row'>{html}</div>", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# ZOHO CREATOR — TOKEN & DATA
# ─────────────────────────────────────────────
def get_access_token():
    cfg = st.secrets["zoho_creator"]
    resp = requests.post(
        "https://accounts.zoho.in/oauth/v2/token",
        params={
            "refresh_token": cfg["refresh_token"],
            "client_id":     cfg["client_id"],
            "client_secret": cfg["client_secret"],
            "grant_type":    "refresh_token",
        }, timeout=15,
    )
    resp.raise_for_status()
    data = resp.json()
    if "access_token" not in data:
        raise RuntimeError(f"Zoho token error: {data}")
    return data["access_token"]


def dv(val):
    """Extract a Zoho display value (handles lookup/dropdown dict shapes)."""
    if isinstance(val, dict):
        out = (val.get("display_value") or val.get("display_Value")
               or val.get("value") or val.get("zc_display_value") or "")
        if isinstance(out, dict):           # zc_display_value can itself be a dict
            return " ".join(str(x) for x in out.values())
        return out
    return val


def _to_num(x):
    try:
        return float(re.sub(r"[^0-9.\-]", "", str(x)) or 0)
    except Exception:
        return 0.0


def _parse_delimited_subrow(text):
    """Parse a Zoho sub-form display string into clean fields.
    Layout (validated against live data, Cost = Qty_kg × Rate holds for every row):
        Chemical: Name, Cost, Quantity_g, Percentage, Rate_per_Kg [, Chemical_Date]
        Dye:      Name, Cost, Percentage, Quantity_g, Rate_per_Kg [, Dye_Date]
    Cost is always first number, Rate always last of the 4 numeric fields; the two
    middles are Qty & % in some order, disambiguated by which one reproduces
    Cost = (Qty/1000) × Rate.
    A 6th field (the item's own date, e.g. "18-Sep-2026") was added after Chemical_Date/
    Dye_Date were exposed as report columns — it's the LAST field, and can be blank
    (trailing comma, e.g. "XNI,626.22,4500.00,0.90,139.16,"). Kept backward-compatible
    with the older 5-field strings (no date column) some cached/older reports may still
    send."""
    parts = [p.strip() for p in str(text).split(",")]
    if len(parts) < 5:
        return None
    if len(parts) >= 6:
        date_str = parts[-1]
        num_parts = parts[-5:-1]
        name = ", ".join(parts[:-5]).strip()
    else:
        date_str = None
        num_parts = parts[-4:]
        name = ", ".join(parts[:-4]).strip()
    nums = [_to_num(p) for p in num_parts]
    cost, rate = nums[0], nums[3]
    m1, m2 = nums[1], nums[2]
    if rate > 0:
        qty, pct = (m1, m2) if abs((m1/1000)*rate - cost) <= abs((m2/1000)*rate - cost) else (m2, m1)
    else:
        qty, pct = (m1, m2) if m1 >= m2 else (m2, m1)
    return {"Item": name or "Unknown", "Cost": cost, "Quantity_g": qty,
            "Rate_per_Kg": rate, "Percentage": pct, "Item_Date": date_str or None}


def _subrow_from_item(item):
    """Build one clean sub-form row from any Zoho shape (delimited display_value,
    zc_display_value key-value map, or fully expanded field dict)."""
    if not isinstance(item, dict):
        if isinstance(item, str):
            return _parse_delimited_subrow(item)
        return None
    # 1) collapsed display_value carrying comma-delimited data
    disp = item.get("display_value")
    if isinstance(disp, str) and disp.count(",") >= 4:
        parsed = _parse_delimited_subrow(disp)
        if parsed:
            return parsed
    # 2) expanded fields (zc_display_value map or direct keys)
    flat = {}
    for k, v in item.items():
        if k == "zc_display_value" and isinstance(v, dict):
            for kk, vv in v.items():
                flat[str(kk).split(".")[-1].lower()] = dv(vv)
        elif k in ("display_value", "zc_display_value", "ID", "id"):
            continue
        else:
            flat[str(k).split(".")[-1].lower()] = dv(v)
    if not flat:
        return None
    row = {"Item": None, "Quantity_g": 0, "Rate_per_Kg": 0, "Cost": 0, "Percentage": 0, "Item_Date": None}
    leftover = []
    for k, val in flat.items():
        if "date" in k:
            row["Item_Date"] = val
        elif "rate" in k:
            row["Rate_per_Kg"] = _to_num(val)
        elif "percent" in k or k.endswith("%"):
            row["Percentage"] = _to_num(val)
        elif "cost" in k or "amount" in k:
            row["Cost"] = _to_num(val)
        elif "quant" in k or "gram" in k or "qty" in k:
            row["Quantity_g"] = _to_num(val)
        elif "chemical" in k or "dye" in k or k in ("name", "item"):
            row["Item"] = val
        else:
            leftover.append(val)
    if not row["Item"] and leftover:
        row["Item"] = leftover[0]
    row["Item"] = row["Item"] or "Unknown"
    return row


def _collect_subform(lst, fieldname, rid, lot, chem_rows, dye_rows):
    """Classify a sub-form by its FIELD NAME (chem vs dye) and append one row per line-item.
    The line-item text doesn't contain the words chemical/dye, so the column name is the
    only reliable signal."""
    fn = str(fieldname).lower()
    if "dye" in fn:
        target = dye_rows
    elif "chem" in fn:
        target = chem_rows
    else:
        return
    for it in lst:
        r = _subrow_from_item(it)
        if r and r.get("Item") not in (None, "", "Unknown") or (r and (r["Cost"] or r["Quantity_g"])):
            r["_parent"] = rid
            r["LOT NO."] = lot
            target.append(r)


def _explode_record(rec, chem_rows, dye_rows):
    """Pull every sub-form list out of a record (a main row or a lines-report row)."""
    rid = rec.get("ID") or rec.get("id")
    lot = (dv(rec.get("LOT_NO")) or dv(rec.get("Lot_No")) or dv(rec.get("LOT NO.")) or "")
    found = False
    for k, v in rec.items():
        if isinstance(v, list) and v:
            _collect_subform(v, k, rid, lot, chem_rows, dye_rows)
            found = True
    return found


def _fetch_record_detail(base_url, headers, rid):
    try:
        resp = requests.get(f"{base_url}/{rid}", headers=headers,
                            params={"field_config": "all"}, timeout=20)
        if resp.status_code == 200:
            return resp.json().get("data", {})
    except Exception:
        pass
    return {}


@st.cache_data(ttl=900, show_spinner="Loading recipe line-items…")
def _load_lines_report(report_name):
    """Fetch a dedicated sub-form report (one row per parent lot, with the chemical & dye
    sub-form columns) and explode it into flat chem / dye tables.
    Returns (chem_rows, dye_rows, ldiag) — ldiag surfaces what was seen for debugging."""
    cfg   = st.secrets["zoho_creator"]
    owner = cfg["account_owner"]; app = cfg["app_name"]
    token = get_access_token()
    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report_name}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}
    chem_rows, dye_rows = [], []
    ldiag = {"report": report_name, "error": None, "records": 0,
             "list_fields": {}, "all_fields": []}
    start = 0; limit = 200
    while True:
        try:
            resp = requests.get(base_url, headers=headers,
                                params={"from": start, "limit": limit, "field_config": "all"}, timeout=25)
            resp.raise_for_status()
        except Exception as e:
            ldiag["error"] = str(e)
            break
        recs = resp.json().get("data", [])
        if not recs:
            break
        if not ldiag["all_fields"]:                     # capture column shape from first record
            ldiag["all_fields"] = list(recs[0].keys())
        for rec in recs:
            # capture a RAW sample of each sub-form field from the first record that
            # actually has a non-empty array — record #1 can easily have no chemical/
            # dye lines, which is why the diagnostic previously showed "None" here.
            for k, v in rec.items():
                if isinstance(v, list) and v and not ldiag["list_fields"].get(k):
                    ldiag["list_fields"][k] = v[0]
            _explode_record(rec, chem_rows, dye_rows)
        ldiag["records"] += len(recs)
        if len(recs) < limit:
            break
        start += limit
    return chem_rows, dye_rows, ldiag



@st.cache_data(ttl=900, show_spinner="Loading recipe line-items (per-record — set 'lines_report' in secrets to make this instant)…")
def _load_subform_details(record_ids, detail_cap=1500):
    """Fallback when no dedicated lines-report is configured: pull sub-forms per record
    via detail fetch, run in parallel. Probes the first record; only fetches the rest if
    detail carries sub-forms. Cached 15 min so the 60s auto-refresh doesn't re-hit the API."""
    cfg    = st.secrets["zoho_creator"]
    owner  = cfg["account_owner"]; app = cfg["app_name"]; report = cfg["report_name"]
    token  = get_access_token()
    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}

    chem_rows, dye_rows = [], []
    if not record_ids:
        return chem_rows, dye_rows
    probe = _fetch_record_detail(base_url, headers, record_ids[0])
    has_sub = any(isinstance(v, list) and v for v in probe.values())
    if not has_sub:
        return chem_rows, dye_rows

    def _work(rid):
        detail = _fetch_record_detail(base_url, headers, rid)
        detail.setdefault("ID", rid)
        c, y = [], []
        _explode_record(detail, c, y)
        return c, y

    ids = list(record_ids[:detail_cap])
    workers = int(cfg.get("detail_fetch_workers", 16))
    with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
        for c, y in ex.map(_work, ids):
            chem_rows.extend(c); dye_rows.extend(y)
    return chem_rows, dye_rows


@st.cache_data(ttl=900, show_spinner="Loading chemical & dye rate history…")
def _load_rate_history(report_name, lookup_field):
    """Fetch an SCD-2 rate-history report (Chemical_Rate_History_Report /
    Dye_Rate_History_Report) and build:  name -> [(effective_from, effective_to, rate), ...]
    Matching downstream is done by trimmed item NAME (not internal ID) — the lines
    report only exposes display-value names, and both sides draw from the same
    lookup master, so name matching is safe and avoids a second ID-fetch round trip.
    If two ranges genuinely overlap for the same item, the row with the LATEST
    Effective_From wins (most recently entered correction takes precedence)."""
    cfg   = st.secrets["zoho_creator"]
    owner = cfg["account_owner"]; app = cfg["app_name"]
    token = get_access_token()
    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report_name}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}
    rate_map = {}
    start = 0; limit = 200
    while True:
        try:
            resp = requests.get(base_url, headers=headers,
                                params={"from": start, "limit": limit, "field_config": "all"}, timeout=25)
            resp.raise_for_status()
        except Exception:
            break
        recs = resp.json().get("data", [])
        if not recs:
            break
        for rec in recs:
            name = dv(rec.get(lookup_field))
            if isinstance(name, dict):
                name = dv(name)
            name = str(name).strip()
            rate = _to_num(dv(rec.get("Rate_per_Kg")))
            eff_from = parse_dates(pd.Series([str(dv(rec.get("Effective_From")))])).iloc[0]
            eff_to   = parse_dates(pd.Series([str(dv(rec.get("Effective_To")))])).iloc[0]
            if name and rate > 0:
                rate_map.setdefault(name, []).append((eff_from, eff_to, rate))
        if len(recs) < limit:
            break
        start += limit
    # sort each item's ranges by Effective_From ascending so "latest wins" is a simple
    # last-match-in-loop pick when ranges overlap
    for name in rate_map:
        rate_map[name].sort(key=lambda t: (t[0] if pd.notna(t[0]) else pd.Timestamp.min))
    return rate_map


def _rate_on_date(rate_map, name, date):
    """Return the correct Rate_per_Kg for `name` effective on `date`, or 0 if no match.
    When multiple ranges cover the same date (overlap / data-entry mistake in the
    rate-history sheet), the range with the latest Effective_From wins."""
    ranges = rate_map.get(str(name).strip())
    if not ranges or pd.isna(date):
        return 0.0
    best_rate, best_from = 0.0, None
    for eff_from, eff_to, rate in ranges:
        if pd.isna(eff_from) or pd.isna(eff_to):
            continue
        if eff_from <= date <= eff_to:
            if best_from is None or eff_from > best_from:
                best_rate, best_from = rate, eff_from
    return best_rate


@st.cache_data(ttl=RATE_REFRESH_SEC, show_spinner="Applying SCD-2 rate corrections…")
def _apply_scd2_rate_corrections(df, df_chem, df_dye):
    """Operators sometimes enter a lot before the rate-history sheet is updated,
    so the rate/cost stored on each chemical/dye line-item can be stale. Here we
    look up the rate that was actually EFFECTIVE on that lot's Production Date
    from the Chemical/Dye Rate History reports, recompute Cost & Percentage on
    every line-item, then re-aggregate up into the parent lot's Total Chemical
    Cost / Total Dye Cost / Total Cost / % fields — the same correction the
    Fix_All_Costs() Deluge function does, just applied live at read time so it
    never goes stale again and fixes the sub-form line-items too (which
    Fix_All_Costs() could not reach). If no rate-history match is found for an
    item/date, the originally-stored rate/cost is kept as a fallback rather than
    zeroing it out.

    Cached on its own RATE_REFRESH_SEC interval (independent of the 60s production
    data refresh) since rate-history edits don't happen minute-to-minute — this
    keeps the correction pass from re-running on every single auto-refresh tick."""
    try:
        chem_rate_map = _load_rate_history("Chemical_Rate_History_Report", "Chemical_Lookup")
        dye_rate_map  = _load_rate_history("Dye_Rate_History_Report", "Dye_Lookup")
    except Exception:
        chem_rate_map, dye_rate_map = {}, {}

    def _apply_rate_correction(sub, rate_map):
        if sub.empty or "Quantity_g" not in sub.columns or "Production Date" not in sub.columns:
            return sub
        sub = sub.copy()
        corrected_rate = sub.apply(
            lambda r: _rate_on_date(rate_map, r.get("Item", ""), r.get("Production Date")), axis=1)
        # fall back to the originally-stored rate when no rate-history match exists
        sub["Rate_per_Kg"] = corrected_rate.where(corrected_rate > 0, sub["Rate_per_Kg"])
        sub["Cost"] = (sub["Quantity_g"] / 1000.0) * sub["Rate_per_Kg"]
        wt = pd.to_numeric(sub.get("Weight", 0), errors="coerce").fillna(0)
        sub["Percentage"] = 0.0
        mask = wt > 0
        sub.loc[mask, "Percentage"] = (sub.loc[mask, "Quantity_g"] / 1000.0) / wt[mask] * 100
        return sub

    if chem_rate_map:
        df_chem = _apply_rate_correction(df_chem, chem_rate_map)
    if dye_rate_map:
        df_dye = _apply_rate_correction(df_dye, dye_rate_map)

    df = df.copy()
    if not df.empty:
        if not df_chem.empty and "_parent" in df_chem.columns:
            c_agg = df_chem.groupby("_parent").agg(
                _cc=("Cost", "sum"), _cp=("Percentage", "sum")).reset_index()
            df = df.merge(c_agg, left_on="_id", right_on="_parent", how="left", suffixes=("", "_cagg"))
            df["Total Chemical Cost"] = df["_cc"].fillna(df["Total Chemical Cost"]).round(2)
            df["Total Chemical %"]    = df["_cp"].fillna(df["Total Chemical %"]).round(2)
            df.drop(columns=[c for c in ["_cc", "_cp", "_parent"] if c in df.columns], inplace=True)
        if not df_dye.empty and "_parent" in df_dye.columns:
            d_agg = df_dye.groupby("_parent").agg(
                _dc=("Cost", "sum"), _dp=("Percentage", "sum")).reset_index()
            df = df.merge(d_agg, left_on="_id", right_on="_parent", how="left", suffixes=("", "_dagg"))
            df["Total Dye Cost"] = df["_dc"].fillna(df["Total Dye Cost"]).round(2)
            df["Total Dye %"]    = df["_dp"].fillna(df["Total Dye %"]).round(2)
            df.drop(columns=[c for c in ["_dc", "_dp", "_parent"] if c in df.columns], inplace=True)
        df["Total Cost"] = (df["Total Chemical Cost"] + df["Total Dye Cost"]).round(2)
        # Total_Cost_Amount = Total Cost per KG (verified against sample record: 1656.44 / 301 ≈ 5.5)
        wt_all = pd.to_numeric(df["Weight"], errors="coerce").fillna(0)
        df["Total Cost Amount"] = 0.0
        mwt = wt_all > 0
        df.loc[mwt, "Total Cost Amount"] = (df.loc[mwt, "Total Cost"] / wt_all[mwt]).round(2)

    return df, df_chem, df_dye


# Production data is re-read from Zoho every 15 minutes (PRODUCTION_REFRESH_SEC), so
# edits/deletes made in Zoho (e.g. a duplicate lot removed) show up without a restart.
# The 🔄 Refresh button at the top still reloads everything immediately.
PRODUCTION_REFRESH_SEC = 900  # 15 minutes

@st.cache_data(ttl=PRODUCTION_REFRESH_SEC, show_spinner="Loading production data…")
def load_data():
    cfg          = st.secrets["zoho_creator"]
    owner        = cfg["account_owner"]      # e.g. fibernomad
    app          = cfg["app_name"]           # e.g. data-analytics
    report       = cfg["report_name"]        # e.g. Production_Entry_Form_Report
    access_token = get_access_token()

    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers  = {"Authorization": f"Zoho-oauthtoken {access_token}"}
    # field_config=all returns detail-layout fields (needed so sub-forms aren't collapsed)
    detail_cap = int(cfg.get("detail_fetch_cap", 1500))

    # Zoho returns records in pages of 200. If a record is edited while the pages are being
    # read, the order shifts and the same record can come back on two pages (one lot shown
    # twice) while another is skipped. So: read all pages, and if any record ID repeats,
    # read everything again (up to 3 tries). Finally keep each record ID only once.
    def _fetch_all_pages():
        recs, start_index, limit = [], 0, 200
        while True:
            resp = requests.get(base_url, headers=headers,
                                params={"from": start_index, "limit": limit, "field_config": "all"}, timeout=20)
            resp.raise_for_status()
            records = resp.json().get("data", [])
            if not records:
                break
            recs.extend(records)
            if len(records) < limit:
                break
            start_index += limit
        return recs

    for _attempt in range(3):
        all_records = _fetch_all_pages()
        _ids = [r.get("ID") for r in all_records]
        if len(_ids) == len(set(_ids)):
            break
    _seen, _unique = set(), []
    for r in all_records:
        rid = r.get("ID")
        if rid is not None and rid in _seen:
            continue
        _seen.add(rid)
        _unique.append(r)
    all_records = _unique

    if not all_records:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), datetime.now(), 0, {}

    # ── lightweight field snapshot (kept tiny; only surfaced when sub-forms fail) ──
    diag = {"columns": list(all_records[0].keys()) if all_records else [],
            "main_list_fields": {}, "subform_path": "none", "lines": {}}
    for k, v in all_records[0].items():
        if isinstance(v, list):
            diag["main_list_fields"][k] = (len(v), v[0] if v else None)

    # ── split main fields from sub-forms; explode any inline sub-forms ──
    main_rows, chem_rows, dye_rows = [], [], []
    for rec in all_records:
        rid  = rec.get("ID") or rec.get("id") or len(main_rows)
        main = {"_id": rid}
        for k, v in rec.items():
            if isinstance(v, list):
                continue
            main[k] = dv(v)
        _explode_record(rec, chem_rows, dye_rows)
        main_rows.append(main)
    if chem_rows or dye_rows:
        diag["subform_path"] = "inline (production report)"

    # ── line-items aren't in the production report → dedicated lines-report (preferred)
    #    or per-record detail fetch (fallback) ──
    lines_report = cfg.get("lines_report") or cfg.get("subform_report")
    if not (chem_rows or dye_rows):
        if lines_report:
            d_chem, d_dye, ldiag = _load_lines_report(lines_report)
            diag["lines"] = ldiag
            diag["subform_path"] = f"lines report '{lines_report}'"
        else:
            record_ids = [m["_id"] for m in main_rows if m.get("_id") is not None]
            d_chem, d_dye = _load_subform_details(tuple(record_ids), detail_cap)
            diag["subform_path"] = "per-record detail fetch (slow — set 'lines_report')"
        chem_rows.extend(d_chem); dye_rows.extend(d_dye)

    df      = pd.DataFrame(main_rows)
    df_chem = pd.DataFrame(chem_rows)
    df_dye  = pd.DataFrame(dye_rows)

    # ── main column normalisation (clean names now, but stay tolerant) ──
    col_map = {
        "Production_Date": "Production Date", "Production Date": "Production Date",
        "Party_Name": "Party Name", "Party Name": "Party Name",
        "QUALITY": "QUALITY", "Quality": "QUALITY",
        "SHADE": "SHADE", "Shade": "SHADE",
        "SIZE": "SIZE", "Size": "SIZE",
        "MTRS": "MTRS", "Mtrs": "MTRS",
        "Weight": "Weight", "WEIGHT": "Weight",
        "LOT_NO": "LOT NO.", "Lot_No": "LOT NO.", "Lot No.": "LOT NO.", "LOT NO.": "LOT NO.",
        "MASTER_NAME": "MASTER NAME", "Master_Name": "MASTER NAME", "Masrer_Name": "MASTER NAME",
        "Master Name": "MASTER NAME", "Masrer Name": "MASTER NAME", "MASTER NAME": "MASTER NAME",
        "M_No": "M.No.", "M_NO": "M.No.", "Machine_No": "M.No.", "M.No.": "M.No.", "M_No_": "M.No.",
        "Business_Type": "Business Type", "Business Type": "Business Type",
        "Total_Chemical_Cost": "Total Chemical Cost", "Total Chemical Cost": "Total Chemical Cost",
        "Total_Dye_Cost": "Total Dye Cost", "Total Dye Cost": "Total Dye Cost",
        "Total_Chemical_Percentage": "Total Chemical %", "Total Chemical Percentage": "Total Chemical %",
        "Total_Dye_Percentage": "Total Dye %", "Total Dye Percentage": "Total Dye %",
        "Total_Cost": "Total Cost", "Total Cost": "Total Cost",
        "Total_Cost_Amount": "Total Cost Amount", "Total Cost Amount": "Total Cost Amount",
        "Last_Updated": "Last Updated", "Last Updated": "Last Updated",
    }
    df.rename(columns={k: v for k, v in col_map.items() if k in df.columns}, inplace=True)

    # tolerant pass: catch Zoho variants like collision-suffixed names (Total_Chemical_Cost1),
    # case/separator differences, etc. Normalise → strip non-alphanumerics → strip trailing digits.
    def _norm(s):
        return re.sub(r"\d+$", "", re.sub(r"[^a-z0-9]", "", str(s).lower()))
    canon = {
        "productiondate": "Production Date", "partyname": "Party Name", "quality": "QUALITY",
        "shade": "SHADE", "size": "SIZE", "mtrs": "MTRS", "weight": "Weight", "lotno": "LOT NO.",
        "mastername": "MASTER NAME", "mno": "M.No.", "machineno": "M.No.", "businesstype": "Business Type",
        "totalchemicalcost": "Total Chemical Cost", "totaldyecost": "Total Dye Cost",
        "totalchemicalpercentage": "Total Chemical %", "totaldyepercentage": "Total Dye %",
        "totalcost": "Total Cost", "totalcostamount": "Total Cost Amount", "lastupdated": "Last Updated",
    }
    for col in list(df.columns):
        if col in canon.values() or "." in str(col):   # already clean, or lookup-metadata like Shade.Added_Time
            continue
        target = canon.get(_norm(col))
        if target and target not in df.columns:
            df.rename(columns={col: target}, inplace=True)

    # numeric coercion — main
    for c in ["MTRS", "Weight", "Total Cost", "Total Cost Amount", "Total Chemical Cost", "Total Dye Cost",
              "Total Chemical %", "Total Dye %"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
        else:
            df[c] = 0.0
    # derive Total Cost if missing
    if df["Total Cost"].sum() == 0 and (df["Total Chemical Cost"].sum() or df["Total Dye Cost"].sum()):
        df["Total Cost"] = df["Total Chemical Cost"] + df["Total Dye Cost"]

    # dates
    if "Production Date" in df.columns:
        df["Production Date"] = parse_dates(df["Production Date"].astype(str))
    else:
        date_cols = [c for c in df.columns if "date" in c.lower()]
        if date_cols:
            df.rename(columns={date_cols[0]: "Production Date"}, inplace=True)
            df["Production Date"] = parse_dates(df["Production Date"].astype(str))
        else:
            raise KeyError(f"'Production Date' not found. Columns: {list(df.columns)}")

    # categoricals
    for col in ["Party Name", "QUALITY", "SHADE", "MASTER NAME", "Business Type", "M.No."]:
        if col in df.columns:
            df[col] = df[col].fillna("Unknown").astype(str).str.strip()
            df[col] = df[col].replace({"": "Unknown", "None": "Unknown", "nan": "Unknown"})
        else:
            df[col] = "Unknown"

    # merge party names that should be treated as a single party (see PARTY_MERGE_MAP above)
    if "Party Name" in df.columns:
        df["Party Name"] = df["Party Name"].replace(PARTY_MERGE_MAP)

    failed = df["Production Date"].isna().sum()
    df = df.dropna(subset=["Production Date"])
    df = df[df["Party Name"].str.strip().ne("")]

    # ── sub-form numeric cleanup ──
    for sub in (df_chem, df_dye):
        if not sub.empty:
            for c in ["Quantity_g", "Rate_per_Kg", "Cost", "Percentage"]:
                if c in sub.columns:
                    sub[c] = pd.to_numeric(sub[c], errors="coerce").fillna(0)
            sub["Item"] = sub.get("Item", "Unknown")
            sub["Item"] = sub["Item"].fillna("Unknown").astype(str).str.strip().replace(
                {"": "Unknown", "None": "Unknown", "nan": "Unknown"})
            # the item's own Chemical_Date / Dye_Date (comes from the sub-form itself,
            # separate from the lot's Production Date) — blank for some chemical rows.
            if "Item_Date" in sub.columns:
                sub["Item_Date"] = parse_dates(sub["Item_Date"].astype(str))
            else:
                sub["Item_Date"] = pd.NaT

    # attach key dimensions to sub-forms for filtering / grouping
    if not df.empty:
        id_set = set(df["_id"])
        lot_to_id = {}
        if "LOT NO." in df.columns:
            lot_to_id = {str(l).strip(): i for i, l in zip(df["_id"], df["LOT NO."])
                         if str(l).strip() not in ("", "nan", "Unknown", "None")}
        for sub in (df_chem, df_dye):
            if sub.empty or "_parent" not in sub.columns:
                continue
            match = sub["_parent"].isin(id_set).mean()
            if match < 0.5 and lot_to_id and "LOT NO." in sub.columns:
                remapped = sub["LOT NO."].astype(str).str.strip().map(lot_to_id)
                sub["_parent"] = remapped.fillna(sub["_parent"])

        dims = df[["_id", "Production Date", "Party Name", "QUALITY", "SHADE",
                   "MASTER NAME", "Business Type", "Weight"]].copy()
        if not df_chem.empty:
            df_chem = df_chem.merge(dims, left_on="_parent", right_on="_id", how="left")
        if not df_dye.empty:
            df_dye = df_dye.merge(dims, left_on="_parent", right_on="_id", how="left")

        # ── "Recipe Date" — one effective date per lot, used ONLY by the Party
        # Ledger's own date filter (everything else keeps using Production Date).
        # Chemical_Date and Dye_Date are entered together and are the same value,
        # but Chemical_Date sometimes comes in blank — so take whichever of a lot's
        # chemical/dye line-item dates is present. NO fallback to Production Date:
        # Chemical_Date/Dye_Date were only added as report columns recently, so
        # older lots genuinely have no chemical/dye date at all — those lots are
        # correctly left out of the Party Ledger (there's no valid chem/dye date
        # to place them on) rather than being shown under a borrowed Production
        # Date, which was misleading (e.g. showing a June date with no real
        # chemical/dye entry behind it).
        date_parts = []
        if not df_chem.empty and "_parent" in df_chem.columns and "Item_Date" in df_chem.columns:
            date_parts.append(df_chem[["_parent", "Item_Date"]])
        if not df_dye.empty and "_parent" in df_dye.columns and "Item_Date" in df_dye.columns:
            date_parts.append(df_dye[["_parent", "Item_Date"]])
        if date_parts:
            item_dates = pd.concat(date_parts, ignore_index=True).dropna(subset=["Item_Date"])
        else:
            item_dates = pd.DataFrame(columns=["_parent", "Item_Date"])
        if not item_dates.empty:
            lot_date_map = item_dates.groupby("_parent")["Item_Date"].min()
            df["Recipe Date"] = df["_id"].map(lot_date_map)
        else:
            df["Recipe Date"] = pd.NaT
        # (no fallback to Production Date — see comment above)

    df, df_chem, df_dye = _apply_scd2_rate_corrections(df, df_chem, df_dye)

    return df, df_chem, df_dye, datetime.now(), failed, diag

# ─────────────────────────────────────────────
# INWARD / OUTWARD — STOCK REPORT
# ─────────────────────────────────────────────
@st.cache_data(ttl=900, show_spinner="Loading Inward/Outward data…")
def load_inward_outward_data():
    """Fetch the Inward & Outward report (Date_field, Party_Name, Inward, Outward,
    Inward_Meter, Outward_Meter) the same way load_data() fetches the production
    report.

    IMPORTANT — per client decision: KG and Meter are kept as two completely
    separate figures everywhere downstream. There is NO conversion between them
    (no GSM/ratio-based estimate) — a meter entry is never added into a kg total
    or vice versa. Each unit gets its own independent total in the dashboard."""
    cfg   = st.secrets["zoho_creator"]
    owner = cfg["account_owner"]
    app   = cfg["app_name"]
    # Override in secrets.toml with io_report_name = "..." if you rename the report
    report = cfg.get("io_report_name", "Inward_Outward_Report")
    token  = get_access_token()

    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}

    all_records = []
    start, limit = 0, 200
    while True:
        resp = requests.get(base_url, headers=headers,
                             params={"from": start, "limit": limit, "field_config": "all"},
                             timeout=20)
        resp.raise_for_status()
        recs = resp.json().get("data", [])
        if not recs:
            break
        all_records.extend(recs)
        if len(recs) < limit:
            break
        start += limit

    empty_cols = ["Date", "Party Name", "Inward", "Outward", "Inward (Mtr)", "Outward (Mtr)"]
    if not all_records:
        return pd.DataFrame(columns=empty_cols)

    rows = []
    for rec in all_records:
        rows.append({
            "Date":          dv(rec.get("Date_field")),
            "Party Name":    dv(rec.get("Party_Name")),
            "Inward":        _to_num(dv(rec.get("Inward"))),
            "Outward":       _to_num(dv(rec.get("Outward"))),
            # Separate Meter fields (added to the Zoho form alongside the
            # original KG fields) — field link names confirmed live:
            # Inward_Meter / Outward_Meter. Kept as their own columns, never
            # merged into the KG figures above.
            "Inward (Mtr)":  _to_num(dv(rec.get("Inward_Meter"))),
            "Outward (Mtr)": _to_num(dv(rec.get("Outward_Meter"))),
        })
    df = pd.DataFrame(rows)
    df["Date"] = parse_dates(df["Date"])
    # apply the same party-name merge map used elsewhere, for consistency
    df["Party Name"] = df["Party Name"].replace(PARTY_MERGE_MAP)
    return df


def build_stock_pivot(io_df, month_start, month_end, value_col="Inward", avg_mode="running"):
    scope = io_df[(io_df["Date"] >= month_start) & (io_df["Date"] <= month_end)]
    if scope.empty:
        return pd.DataFrame(), [], pd.Series(dtype=float), pd.Series(dtype=float)

    pivot = scope.pivot_table(index="Date", columns="Party Name", values=value_col,
                               aggfunc="sum", fill_value=0)

    full_days = pd.date_range(month_start, month_end, freq="D")
    pivot = pivot.reindex(full_days, fill_value=0)

    party_totals = pivot.sum(axis=0).sort_values(ascending=False)
    # Zoho keeps a row for every party for every day (mostly zeros), and a
    # party may only use one unit (KG or Meter). Show only parties that have
    # a non-zero total for THIS column, so the table isn't padded with empty columns.
    party_totals = party_totals[party_totals > 0]
    if party_totals.empty:
        return pd.DataFrame(), [], pd.Series(dtype=float), pd.Series(dtype=float)
    parties = list(party_totals.index)
    pivot = pivot[parties]

    days_in_month = len(full_days)
    today = pd.Timestamp.now().normalize()

    if avg_mode == "running":
        # Days elapsed so far in this month (same divisor for every party) —
        # if the month is already over, this equals the full days_in_month.
        if today < month_start:
            running_days = 0
        elif today >= month_end:
            running_days = days_in_month
        else:
            running_days = (today - month_start).days + 1
        running_days = max(running_days, 1)  # avoid divide-by-zero
        avg_per_day = party_totals / running_days
    elif avg_mode == "entries":
        days_with_entry = (pivot > 0).sum(axis=0).replace(0, pd.NA)
        avg_per_day = (party_totals / days_with_entry).fillna(0)
    else:  # "calendar"
        avg_per_day = party_totals / days_in_month

    return pivot, parties, party_totals, avg_per_day


def render_inward_outward_html(pivot, parties, party_totals, avg_per_day):
    """On-screen table — reuses the existing .prod-sheet-table CSS class
    already defined in this file, so it matches the rest of the dashboard."""
    html = ["<table class='prod-sheet-table'>"]

    # Avg per day row
    html.append("<tr><th>Avg / day</th>")
    for p in parties:
        html.append(f"<td>{avg_per_day[p]:.1f}</td>")
    html.append(f"<td><b>{avg_per_day.sum():.1f}</b></td></tr>")

    # Header row
    html.append("<tr><th>Date</th>")
    for p in parties:
        html.append(f"<th>{p}</th>")
    html.append("<th>Total</th></tr>")

    # Day rows (Sunday shaded, matching the client's sheet)
    for day, row in pivot.iterrows():
        is_sunday = day.weekday() == 6
        row_cls = " style='background:#e5e7eb;'" if is_sunday else ""
        html.append(f"<tr{row_cls}><td>{day.strftime('%d/%m/%Y')}</td>")
        row_total = 0
        for p in parties:
            v = row[p]
            row_total += v
            html.append(f"<td>{v:g}</td>")
        html.append(f"<td><b>{row_total:g}</b></td></tr>")

    # Grand total row
    html.append("<tr class='prod-sheet-total'><td><b>Total</b></td>")
    grand = 0
    for p in parties:
        t = party_totals[p]
        grand += t
        html.append(f"<td><b>{t:g}</b></td>")
    html.append(f"<td style='background:#10b981;color:#fff;'><b>{grand:g}</b></td></tr>")

    html.append("</table>")
    st.markdown("".join(html), unsafe_allow_html=True)


def build_stock_excel(pivot, parties, party_totals, avg_per_day, month_label, value_label="Inward"):
    """Downloadable .xlsx version of the same table, styled like the client's
    sheet (yellow total row, green grand-total cell, grey Sunday rows)."""
    wb = Workbook()
    ws = wb.active
    ws.title = f"Stock {value_label}"

    n_cols = len(parties) + 2  # Date + parties + Total
    navy_fill   = PatternFill("solid", fgColor="1E3A5F")
    yellow_fill = PatternFill("solid", fgColor="FFFF00")
    green_fill  = PatternFill("solid", fgColor="92D050")
    grey_fill   = PatternFill("solid", fgColor="D9D9D9")
    white_bold  = Font(color="FFFFFF", bold=True)
    bold        = Font(bold=True)
    thin   = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    # Title
    ws.cell(row=1, column=1, value=f"STOCK {value_label.upper()} — {month_label}")
    ws.cell(row=1, column=1).font = Font(bold=True, size=13)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)

    # Avg-per-day row
    ws.cell(row=2, column=1, value="Avg per day").font = bold
    for c, p in enumerate(parties, start=2):
        ws.cell(row=2, column=c, value=round(avg_per_day[p], 1))
    ws.cell(row=2, column=n_cols, value=round(avg_per_day.sum(), 1)).font = bold

    # Header row
    header_row = 3
    ws.cell(row=header_row, column=1, value="Date")
    for c, p in enumerate(parties, start=2):
        ws.cell(row=header_row, column=c, value=p)
    ws.cell(row=header_row, column=n_cols, value="Total")
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = navy_fill; cell.font = white_bold; cell.alignment = center; cell.border = border

    # Day rows
    r = header_row + 1
    for day, row_vals in pivot.iterrows():
        ws.cell(row=r, column=1, value=day.strftime("%d/%m/%Y"))
        row_total = 0
        for c, p in enumerate(parties, start=2):
            v = row_vals[p]
            row_total += v
            ws.cell(row=r, column=c, value=round(v, 2))
        ws.cell(row=r, column=n_cols, value=round(row_total, 2)).font = bold
        if day.weekday() == 6:  # Sunday
            for c in range(1, n_cols + 1):
                ws.cell(row=r, column=c).fill = grey_fill
        for c in range(1, n_cols + 1):
            ws.cell(row=r, column=c).border = border
            ws.cell(row=r, column=c).alignment = center
        r += 1

    # Grand total row
    ws.cell(row=r, column=1, value="Total").font = bold
    grand = 0
    for c, p in enumerate(parties, start=2):
        t = party_totals[p]
        grand += t
        cell = ws.cell(row=r, column=c, value=round(t, 2))
        cell.fill = yellow_fill; cell.font = bold
    gcell = ws.cell(row=r, column=n_cols, value=round(grand, 2))
    gcell.fill = green_fill; gcell.font = white_bold
    for c in range(1, n_cols + 1):
        ws.cell(row=r, column=c).border = border
        ws.cell(row=r, column=c).alignment = center

    ws.column_dimensions["A"].width = 14
    for c in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.freeze_panes = ws.cell(row=header_row + 1, column=2)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def render_inward_outward_view():
    io_df = load_inward_outward_data()
    if io_df.empty:
        st.warning("⚠️ No Inward/Outward records found."); return

    io_df = io_df.dropna(subset=["Date"])

    # Apply the same Party Name filter used by the other views
    if sel_parties:
        io_df = io_df[io_df["Party Name"].isin(sel_parties)]

    if io_df.empty:
        st.info("No Inward/Outward data for the selected party filter."); return

    months = sorted(io_df["Date"].dt.to_period("M").unique(), reverse=True)
    month_labels = {m: m.strftime("%B %Y") for m in months}

    c1, c2, c3 = st.columns([2, 2, 2])
    with c1:
        sel_month = st.selectbox("Month", months, format_func=lambda m: month_labels[m])
    with c2:
        # Unit is picked FIRST and kept fully separate from Inward/Outward below —
        # per client: KG and Meter are two independent figures, never combined
        # or converted into one another anywhere in this report.
        unit_choice = st.radio("Unit", ["KG", "Meter"], horizontal=True)
    with c3:
        show_choice = st.radio("Show", ["Inward", "Outward", "Both"], horizontal=True)

    month_start = sel_month.to_timestamp()
    month_end = month_start + pd.offsets.MonthEnd(0)

    # Map the (Unit, Inward/Outward) choice to the matching column in io_df.
    # KG uses the original "Inward"/"Outward" columns; Meter uses the separate
    # "Inward (Mtr)"/"Outward (Mtr)" columns — the two are never summed together.
    col_for = {
        ("KG", "Inward"):    "Inward",
        ("KG", "Outward"):   "Outward",
        ("Meter", "Inward"): "Inward (Mtr)",
        ("Meter", "Outward"):"Outward (Mtr)",
    }
    shows = ["Inward", "Outward"] if show_choice == "Both" else [show_choice]
    value_cols = [col_for[(unit_choice, s)] for s in shows]

    for value_col in value_cols:
        pivot, parties, totals, avg_per_day = build_stock_pivot(
            io_df, month_start, month_end, value_col=value_col, avg_mode="running")

        if pivot.empty:
            st.info(f"No {value_col} data for this month."); continue

        unit_suffix = "kg" if unit_choice == "KG" else "metres"
        section_header("📦", f"Stock {value_col} — {month_labels[sel_month]}",
                        f"Date × Party, in {unit_suffix} — matching the client's sheet format")
        render_inward_outward_html(pivot, parties, totals, avg_per_day)

        xlsx_bytes = build_stock_excel(pivot, parties, totals, avg_per_day,
                                        month_labels[sel_month], value_label=value_col)
        safe_name = re.sub(r"[^a-z0-9]+", "_", value_col.lower()).strip("_")
        st.download_button(
            f"⬇️ Download {value_col} as Excel",
            data=xlsx_bytes,
            file_name=f"stock_{safe_name}_{sel_month.strftime('%Y_%m')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_{safe_name}",
        )
        if len(value_cols) > 1:
            st.divider()


# ═══════════════════════════════════════════════════════════
# FACTORY SHEETS  (NEW — additive only)
# Boiler / Dyeing / Stenter / Compressor / Summersible daily log, matching the
# client's paper "SF - Factory Sheets" register: one row per day-of-month
# (1..days_in_month) + a bold TOTAL row, split into 4 grouped tables —
# Dyeing Data Analysis, Stenter Data Analysis, Compressor, Summersible —
# each with the same 2-row grouped header style as the paper sheet.
#
# Lives in a separate Zoho Creator report ("Overall_Report" in the "data-analytics"
# app, per the client's URL) — NOT the same report as Production Entry.
# Override the owner/app/report via secrets.toml if these ever change:
#   [zoho_creator]
#   factory_account_owner = "founder_in0"
#   factory_app_name      = "data-analytics"
#   factory_report_name   = "Overall_Report"
#
# Field-name matching: rather than hard-coding Zoho's internal API link names
# (which we can't verify without live access to that report), every expected
# column is matched against whatever field keys Zoho actually returns, by
# normalizing both sides (lowercase, strip all non-alphanumerics) and
# comparing. A couple of known spelling variants (Bolier/Boiler,
# Summersible/Submersible) are tried as fallbacks. Anything that still can't
# be matched shows up in the "Field mapping diagnostic" expander with the raw
# field names Zoho actually sent, so a mismatch is a quick fix rather than a
# silent wrong number.
# ═══════════════════════════════════════════════════════════

# Every field from the Zoho form, grouped exactly like the paper register.
# (equipment_label, [(logical_key, column_label, agg), ...])  agg: "sum" for
# raw counters (hour/unit/ampere/prod/water/lot/conv), "avg" for computed
# ratio/percentage/average fields.
FACTORY_REPORT_GROUPS = {
    "dyeing": {
        "title": "🎨 Dyeing Data Analysis",
        "blocks": [
            ("BOILER", [
                ("boiler_hour", "HOUR", "sum"),
                ("boiler_conv", "CONV.", "sum"),
                ("boiler_percentage", "%", "avg"),
                ("boiler_water", "WATER", "sum"),
            ]),
            ("BOILER (ELECTRICAL)", [
                ("boiler_elec_unit", "UNIT", "sum"),
                ("boiler_elec_per_hour_avg", "PER HOUR AVG", "avg"),
                ("boiler_elec_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
            ("DYEING", [
                ("dyeing_prod", "D.PROD", "sum"),
                ("dyeing_lot", "LOT", "sum"),
                ("dyeing_water", "WATER", "sum"),
                ("dyeing_lr", "LR", "avg"),
            ]),
            ("DYEING A (ELECTRICAL)", [
                ("dyeing_a_unit", "UNIT", "sum"),
                ("dyeing_a_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
            ("DYEING B (ELECTRICAL)", [
                ("dyeing_b_unit", "UNIT", "sum"),
                ("dyeing_b_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
        ],
    },
    "stenter": {
        "title": "🧵 Stenter Data Analysis",
        "blocks": [
            ("THERMOPACK", [
                ("thermopack_hour", "HOUR", "sum"),
                ("thermopack_conv", "CONV.", "sum"),
                ("thermopack_percentage", "%", "avg"),
            ]),
            ("ELECTRICAL", [
                ("electrical_unit", "UNIT", "sum"),
                ("electrical_per_hour_avg", "PER HOUR AVG", "avg"),
                ("electrical_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
            ("STENMECH", [
                ("stenmech_hours", "HOURS", "sum"),
                ("stenmech_unit", "UNIT", "sum"),
                ("stenmech_prod", "D.PROD", "sum"),
                ("stenmech_avg_prod", "AVG PROD", "avg"),
                ("stenmech_per_hour_avg", "AVG PER HOUR", "avg"),
            ]),
            ("LUCY", [
                ("lucy_hours", "HOURS", "sum"),
                ("lucy_unit", "UNIT", "sum"),
                ("lucy_prod", "D.PROD", "sum"),
                ("lucy_avg_prod", "AVG PROD", "avg"),
                ("lucy_avg_per_hour", "AVG PER HOUR", "avg"),
            ]),
            ("HARISH", [
                ("harish_hours", "HOURS", "sum"),
                ("harish_unit", "UNIT", "sum"),
                ("harish_prod", "D.PROD", "sum"),
                ("harish_avg_prod", "AVG PROD", "avg"),
                ("harish_per_hour_avg", "AVG PER HOUR", "avg"),
            ]),
        ],
    },
    "compressor_summersible": {
        "title": "🌀 Compressor & Summersible",
        "blocks": [
            ("COMPRESSOR", [
                ("compressor_hour", "HOUR", "sum"),
                ("compressor_unit", "UNIT", "sum"),
                ("compressor_per_hour_avg", "PER HOUR AVG", "avg"),
                ("compressor_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
            ("SUMMERSIBLE", [
                ("summersible_hour", "HOUR", "sum"),
                ("summersible_unit", "UNIT", "sum"),
                ("summersible_per_hour_avg", "PER HOUR AVG", "avg"),
                ("summersible_total_ampere", "TOTAL AMPERE", "sum"),
            ]),
            # Drain water meter (Overall form → Drain_Water_Reading). READING is the meter
            # as entered; UNIT = next day's reading − that day's reading (see
            # _add_drain_water_units). TOTAL row: closing reading / month's total units.
            ("DRAIN WATER", [
                ("drain_water_reading", "READING", "last"),
                ("drain_water_unit", "UNIT", "sum"),
            ]),
        ],
    },
}

# Flat logical_key -> expected Zoho display label, used for fuzzy field matching.
# Hand-written to match the exact labels in the Zoho form designer (from the
# client's screenshots) rather than guessed, since Zoho's auto-generated API
# link names don't always follow a predictable pattern from the label alone.
FACTORY_FIELD_LABELS = {"date": "Date"}
FACTORY_FIELD_LABELS.update({
    "boiler_hour": "Bolier Hour",
    "boiler_conv": "Bolier Conv",
    "boiler_percentage": "Bolier Percentage",
    "boiler_water": "Bolier Water",
    "boiler_elec_unit": "Bolier(Electrical) Unit",
    "boiler_elec_per_hour_avg": "Bolier(Electrical) Per Hour Avg",
    "boiler_elec_total_ampere": "Bolier(Electrical) Total Ampere",
    "dyeing_prod": "Dyeing Prod",
    "dyeing_lot": "Dyeing Lot",
    "dyeing_water": "Dyeing Water",
    "dyeing_lr": "Dyeing LR",
    "dyeing_a_unit": "Dyeing A (Electrical) Unit",
    "dyeing_a_total_ampere": "Dyeing A (Electrical) Total Ampere",
    "dyeing_b_unit": "Dyeing B (Electrical) Unit",
    "dyeing_b_total_ampere": "Dyeing B (Electrical) Total Ampere",
    "thermopack_hour": "Thermopack Hour",
    "thermopack_conv": "Thermopack Conv",
    "thermopack_percentage": "Thermopack Percentage",
    "electrical_unit": "Electrical Unit",
    "electrical_per_hour_avg": "Electrical Per Hour Avg",
    "electrical_total_ampere": "Electrical Total Ampere",
    "stenmech_hours": "Stenmech Hours",
    "stenmech_unit": "Stenmech Unit",
    "stenmech_prod": "Stenmech Prod",
    "stenmech_avg_prod": "Stenmech Avg Prod",
    "stenmech_per_hour_avg": "Stenmech Per Hour Avg",
    "lucy_hours": "Lucy Hours",
    "lucy_unit": "Lucy Unit",
    "lucy_prod": "Lucy Prod",
    "lucy_avg_prod": "Lucy Avg Prod",
    "lucy_avg_per_hour": "Lucy Avg Per Hour",
    "harish_hours": "Harish Hours",
    "harish_unit": "Harish Unit",
    "harish_prod": "Harish Prod",
    "harish_avg_prod": "Harish Avg Prod",
    "harish_per_hour_avg": "Harish Per Hour Avg",
    "compressor_hour": "Compressor Hour",
    "compressor_unit": "Compressor Unit",
    "compressor_per_hour_avg": "Compressor Per Hour Avg",
    "compressor_total_ampere": "Compressor Total Ampere",
    "summersible_hour": "Summersible Hour",
    "summersible_unit": "Summersible Unit",
    "summersible_per_hour_avg": "Summersible Per Hour Avg",
    "summersible_total_ampere": "Summersible Total Ampere",
    "drain_water_reading": "Drain Water Reading",
})

# Verified exact Zoho API link names — confirmed live against the "Overall_Report"
# report on 2026-11-11 (3 sample records). Zoho's naming turned out NOT to
# match the form labels 1:1 in a couple of spots:
#   • "Lucy" fields are actually spelled "Lucky" in the API (Hours/Unit/Prod/
#     Avg Per Hour) — except Avg Prod, which really is "Lucy_Avg_Prod".
#   • Dyeing A's Unit field is just "Dyeing_A_Electrical" (no "_Unit" suffix),
#     unlike Dyeing B which does have "Dyeing_B_Electrical_Unit".
#   • The date field's link name is "Date_field", not "Date".
# These are tried FIRST (exact key lookup); fuzzy label-matching (below) is
# only a fallback for anything not in this table, in case the schema changes.
FACTORY_FIELD_LINKNAMES = {
    "date": "Date_field",
    "boiler_hour": "Bolier_Hour",
    "boiler_conv": "Bolier_Conv",
    "boiler_percentage": "Bolier_Percentage",
    "boiler_water": "Bolier_Water",
    "boiler_elec_unit": "Bolier_Electrical_Unit",
    "boiler_elec_per_hour_avg": "Bolier_Electrical_Per_Hour_Avg",
    "boiler_elec_total_ampere": "Bolier_Electrical_Total_Ampere",
    "dyeing_prod": "Dyeing_Prod",
    "dyeing_lot": "Dyeing_Lot",
    "dyeing_water": "Dyeing_Water",
    "dyeing_lr": "Dyeing_LR",
    "dyeing_a_unit": "Dyeing_A_Electrical",
    "dyeing_a_total_ampere": "Dyeing_A_Electrical_Total_Ampere",
    "dyeing_b_unit": "Dyeing_B_Electrical_Unit",
    "dyeing_b_total_ampere": "Dyeing_B_Electrical_Total_Ampere",
    "thermopack_hour": "Thermopack_Hour",
    "thermopack_conv": "Thermopack_Conv",
    "thermopack_percentage": "Thermopack_Percentage",
    "electrical_unit": "Electrical_Unit",
    "electrical_per_hour_avg": "Electrical_Per_Hour_Avg",
    "electrical_total_ampere": "Electrical_Total_Ampere",
    "stenmech_hours": "Stenmech_Hours",
    "stenmech_unit": "Stenmech_Unit",
    "stenmech_prod": "Stenmech_Prod",
    "stenmech_avg_prod": "Stenmech_Avg_Prod",
    "stenmech_per_hour_avg": "Stenmech_Per_Hour_Avg",
    "lucy_hours": "Lucky_Hours",
    "lucy_unit": "Lucky_Unit",
    "lucy_prod": "Lucky_Prod",
    "lucy_avg_prod": "Lucy_Avg_Prod",
    "lucy_avg_per_hour": "Lucky_Avg_Per_Hour",
    "harish_hours": "Harish_Hours",
    "harish_unit": "Harish_Unit",
    "harish_prod": "Harish_Prod",
    "harish_avg_prod": "Harish_Avg_Prod",
    "harish_per_hour_avg": "Harish_Per_Hour_Avg",
    "compressor_hour": "Compressor_Hour",
    "compressor_unit": "Compressor_Unit",
    "compressor_per_hour_avg": "Compressor_Per_Hour_Avg",
    "compressor_total_ampere": "Compressor_Total_Ampere",
    "summersible_hour": "Summersible_Hour",
    "summersible_unit": "Summersible_Unit",
    "summersible_per_hour_avg": "Summersible_Per_Hour_Avg",
    "summersible_total_ampere": "Summersible_Total_Ampere",
    "drain_water_reading": "Drain_Water_Reading",
}


def _norm_key(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


# ─────────────────────────────────────────────
# METER READINGS → UNITS  (Overall form)
# From FACTORY_READINGS_FROM onwards, staff enter the cumulative METER READING in
# each machine's "Unit" field in Zoho (only the display label was changed to
# "Reading" — link names like Stenmech_Unit are unchanged). Before that date the
# same fields already hold daily units, so they are left exactly as they are.
#
#   Unit (day D) = NEXT entry's reading − day D's reading
#   (the reading entered on 9 Dec minus the one on 8 Dec = units used ON 8 Dec)
#
# Same rules as the Electrical tab:
#   • a reading of 0 / blank = "not entered that day" (never diffed)
#   • a skipped day leaves that day blank, and the entry before it absorbs the gap
#   • a negative difference (typo / meter reset) is blanked, not shown
#   • the LATEST reading day has no next reading yet, so its unit stays blank
#     until the next day's reading is entered
# Override the start date in secrets.toml:  factory_readings_from = "2026-12-07"
# ─────────────────────────────────────────────
FACTORY_READINGS_FROM_DEFAULT = "2026-12-07"

# unit field -> hours field used for its "per hour avg" (None = no per-hour column)
FACTORY_READING_FIELDS = {
    "boiler_elec_unit":  "boiler_hour",
    "dyeing_a_unit":     None,
    "dyeing_b_unit":     None,
    "electrical_unit":   "thermopack_hour",
    "stenmech_unit":     "stenmech_hours",
    "lucy_unit":         "lucy_hours",
    "harish_unit":       "harish_hours",
    "compressor_unit":   "compressor_hour",
    "summersible_unit":  "summersible_hour",
}
# unit field -> its per-hour-average field (recomputed here = unit ÷ hours,
# because Zoho's own formula would divide a READING by hours after cut-over)
FACTORY_PER_HOUR_FIELDS = {
    "boiler_elec_unit": "boiler_elec_per_hour_avg",
    "electrical_unit":  "electrical_per_hour_avg",
    "stenmech_unit":    "stenmech_per_hour_avg",
    "lucy_unit":        "lucy_avg_per_hour",
    "harish_unit":      "harish_per_hour_avg",
    "compressor_unit":  "compressor_per_hour_avg",
    "summersible_unit": "summersible_per_hour_avg",
}


def _convert_factory_readings_to_units(df):
    """Turn post-cut-over meter readings into daily units, and recompute every
    per-hour-average column as unit ÷ hours. Returns (df, info)."""
    info = {"cutover": None, "negative_blanked": {}}
    if df.empty or "Date" not in df.columns:
        return df, info
    try:
        cut_str = st.secrets["zoho_creator"].get("factory_readings_from", FACTORY_READINGS_FROM_DEFAULT)
    except Exception:
        cut_str = FACTORY_READINGS_FROM_DEFAULT
    cutover = pd.Timestamp(cut_str)
    info["cutover"] = cutover.strftime("%d-%b-%Y")

    df = (df.dropna(subset=["Date"]).sort_values("Date")
            .drop_duplicates(subset="Date", keep="last").reset_index(drop=True))
    after = df["Date"] >= cutover

    for ukey, hkey in FACTORY_READING_FIELDS.items():
        if ukey not in df.columns:
            continue
        vals = pd.to_numeric(df[ukey], errors="coerce")
        df[ukey + "__reading"] = vals.where(after)          # keep the raw reading for reference
        readings = vals.where(after & (vals > 0)).dropna()  # only real readings after cut-over
        diff = readings.shift(-1) - readings              # next reading − this reading → this day's units
        info["negative_blanked"][ukey] = int((diff < 0).sum())
        diff = diff.where(diff >= 0)
        units = diff.reindex(df.index)                       # skipped / first days stay blank
        # Before cut-over the field holds daily units — but staff sometimes typed the meter's
        # OPENING READING on the last day before cut-over (e.g. Stenmech 2,42,639 on 6 Dec).
        # A day's units can never be anywhere near the meter reading itself, so a pre-cut-over
        # value of at least half the first post-cut-over reading is a reading → shown blank.
        pre = vals.where(~after)
        if not readings.empty:
            pre = pre.where(~(pre >= readings.iloc[0] * 0.5))
        df[ukey] = pre.where(~after, units)                  # before cut-over: units as entered

        ph = FACTORY_PER_HOUR_FIELDS.get(ukey)
        if ph and hkey and hkey in df.columns:
            hrs = pd.to_numeric(df[hkey], errors="coerce")
            u = pd.to_numeric(df[ukey], errors="coerce")
            ok = (hrs > 0) & u.notna()
            df[ph] = None
            df.loc[ok, ph] = (u[ok] / hrs[ok]).round(2)
            df[ph] = pd.to_numeric(df[ph], errors="coerce")
    return df, info


def _add_drain_water_units(df):
    """Drain water (Overall form). Before DRAIN_READINGS_FROM the field held the day's
    water as entered (shown as UNIT, no reading). From that date it is a meter reading:
    UNIT (day D) = next entered reading − day D's reading; a 0/blank reading = not
    entered; a reading lower than the one before is blanked; the latest day stays
    blank until the next reading is entered."""
    if "drain_water_reading" not in df.columns or df.empty:
        return df
    df = df.sort_values("Date").reset_index(drop=True)
    vals = pd.to_numeric(df["drain_water_reading"], errors="coerce")
    after = df["Date"] >= pd.Timestamp(DRAIN_READINGS_FROM)
    readings = vals.where(after & (vals > 0)).dropna()
    diff = readings.shift(-1) - readings
    units = diff.where(diff >= 0).reindex(df.index)
    df["drain_water_unit"] = vals.where(~after & (vals > 0)).where(~after, units)
    df["drain_water_reading"] = vals.where(after & (vals > 0))
    return df


@st.cache_data(ttl=900, show_spinner="Loading Factory Sheet data…")
def load_factory_sheet_data():
    """Fetch the Factory Sheet report (Boiler/Dyeing/Stenter/Compressor/
    Summersible) and resolve every expected field by fuzzy name-match against
    whatever Zoho actually returns. Returns (df, diag)."""
    cfg    = st.secrets["zoho_creator"]
    owner  = cfg.get("factory_account_owner", "founder_in0")
    app    = cfg.get("factory_app_name", "data-analytics")
    report = cfg.get("factory_report_name", "Overall_Report")
    token  = get_access_token()

    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}

    all_records = []
    start, limit = 0, 200
    try:
        while True:
            resp = requests.get(base_url, headers=headers,
                                 params={"from": start, "limit": limit, "field_config": "all"},
                                 timeout=20)
            if resp.status_code != 200:
                return pd.DataFrame(), {"error": f"HTTP {resp.status_code}: {resp.text[:300]}",
                                         "raw_fields": [], "unresolved": [], "records": 0}
            recs = resp.json().get("data", [])
            if not recs:
                break
            all_records.extend(recs)
            if len(recs) < limit:
                break
            start += limit
    except Exception as e:
        return pd.DataFrame(), {"error": str(e), "raw_fields": [], "unresolved": [], "records": 0}

    if not all_records:
        return pd.DataFrame(), {"error": None, "raw_fields": [], "unresolved": [], "records": 0}

    sample = all_records[0]
    raw_keys = [k for k in sample.keys() if k not in ("ID", "id")]
    norm_to_actual = {}
    for k in raw_keys:
        norm_to_actual.setdefault(_norm_key(k), k)

    def _resolve(label):
        target = _norm_key(label)
        actual = norm_to_actual.get(target)
        if actual is None and "bolier" in target:
            actual = norm_to_actual.get(target.replace("bolier", "boiler"))
        if actual is None and "boiler" in target:
            actual = norm_to_actual.get(target.replace("boiler", "bolier"))
        if actual is None and "summersible" in target:
            actual = norm_to_actual.get(target.replace("summersible", "submersible"))
        if actual is None and "submersible" in target:
            actual = norm_to_actual.get(target.replace("submersible", "summersible"))
        return actual

    raw_key_set = set(raw_keys)
    resolved = {}
    unresolved = []
    for logical_key, label in FACTORY_FIELD_LABELS.items():
        # 1) verified exact link name (confirmed live against the report) wins
        verified = FACTORY_FIELD_LINKNAMES.get(logical_key)
        actual = verified if verified in raw_key_set else None
        # 2) fall back to fuzzy label-matching if the verified name isn't present
        #    (schema may have changed, or we're pointed at a different report)
        if actual is None:
            actual = _resolve(label)
        resolved[logical_key] = actual
        if actual is None:
            unresolved.append((logical_key, label))

    date_key = resolved.get("date")
    rows = []
    for rec in all_records:
        row = {"Date": dv(rec.get(date_key)) if date_key else None}
        for logical_key, actual in resolved.items():
            if logical_key == "date":
                continue
            row[logical_key] = _to_num(dv(rec.get(actual))) if actual else 0.0
        rows.append(row)

    df = pd.DataFrame(rows)
    df["Date"] = parse_dates(df["Date"])
    df, reading_info = _convert_factory_readings_to_units(df)
    df = _add_drain_water_units(df)
    diag = {"error": None, "raw_fields": raw_keys, "unresolved": unresolved, "records": len(all_records),
            "readings": reading_info}
    return df, diag


def build_factory_group_table(df, month_start, month_end, blocks):
    """Returns (grid, aggs): grid is a DataFrame indexed 1..days_in_month with
    MultiIndex columns (equipment_label, column_label); aggs maps each column
    to its aggregation type ("sum" or "avg"), used again for the TOTAL row."""
    days_in_month = (month_end - month_start).days + 1
    scope = df[(df["Date"] >= month_start) & (df["Date"] <= month_end)].copy()
    if not scope.empty:
        scope["Day"] = scope["Date"].dt.day

    grid = pd.DataFrame(index=range(1, days_in_month + 1))
    aggs = {}
    for equip_label, cols in blocks:
        for logical_key, col_label, agg in cols:
            col = (equip_label, col_label)
            if scope.empty or logical_key not in scope.columns:
                series = pd.Series(0.0, index=range(1, days_in_month + 1))
            else:
                grouped = scope.groupby("Day")[logical_key].sum() if agg == "sum" \
                    else scope.groupby("Day")[logical_key].mean()
                series = grouped.reindex(range(1, days_in_month + 1), fill_value=0.0)
            grid[col] = series
            aggs[col] = agg
    grid.columns = pd.MultiIndex.from_tuples(grid.columns)
    return grid, aggs


def _factory_total_row(grid, aggs):
    """TOTAL row values: sum of the day values for 'sum' columns, mean of the
    non-zero day values for 'avg' columns (matching how these paper registers
    treat a computed ratio column differently from a raw counter column)."""
    out = {}
    for c in grid.columns:
        if aggs[c] == "sum":
            out[c] = float(grid[c].sum())
        elif aggs[c] == "last":            # cumulative meter reading → closing reading of the month
            nz = grid[c][grid[c].fillna(0) != 0]
            out[c] = float(nz.iloc[-1]) if len(nz) else None
        else:
            nz = grid[c][grid[c] != 0]
            out[c] = float(nz.mean()) if len(nz) else 0.0
    return out


def _factory_fmt_cell(v):
    if v is None:
        return "—"
    try:
        if pd.isna(v):
            return "—"
    except (TypeError, ValueError):
        pass
    try:
        v = float(v)
    except Exception:
        return "—"
    if v == 0:
        return "—"
    return f"{v:,.0f}" if abs(v - round(v)) < 1e-9 else f"{v:,.2f}"


def render_factory_group_html(grid, totals):
    """grid: DataFrame indexed by day with MultiIndex (equipment_label, column_label)
    columns. totals: dict mapping each column to its precomputed TOTAL-row value
    (None/NaN is rendered blank) — computed by _factory_total_row or
    _electrical_total_row depending on the report type."""
    equip_spans = []
    for c in grid.columns:
        if not equip_spans or equip_spans[-1][0] != c[0]:
            equip_spans.append([c[0], 1])
        else:
            equip_spans[-1][1] += 1

    top_header = "<th>DAY</th>" + "".join(f"<th colspan='{span}'>{label}</th>" for label, span in equip_spans)
    sub_header = "<th></th>" + "".join(f"<th>{c[1]}</th>" for c in grid.columns)

    rows_html = ""
    for day, row in grid.iterrows():
        cells = "".join(f"<td>{_factory_fmt_cell(row[c])}</td>" for c in grid.columns)
        rows_html += f"<tr><td><b>{day}</b></td>{cells}</tr>"

    total_cells = "".join(f"<td><b>{_factory_fmt_cell(totals.get(c))}</b></td>" for c in grid.columns)

    st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;margin-bottom:20px;">
      <table class="prod-sheet-table"><thead><tr>{top_header}</tr><tr>{sub_header}</tr></thead>
      <tbody>{rows_html}<tr class="prod-sheet-total"><td><b>TOTAL</b></td>{total_cells}</tr></tbody></table></div>""",
      unsafe_allow_html=True)


def _xlsx_num(v):
    """None/NaN -> None (blank cell); else a plain rounded float for openpyxl."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    try:
        return round(float(v), 2)
    except Exception:
        return None


def build_factory_excel(grids_dict, month_label):
    """grids_dict: {sheet_title: (grid, totals)} — one sheet per selected report.
    `grid` is day-indexed with MultiIndex (equipment_label, column_label) columns;
    `totals` is a dict of the same columns -> precomputed TOTAL-row value (or
    None/NaN for a blank cell, e.g. a cumulative Reading column with no sensible
    total)."""
    wb = Workbook()
    wb.remove(wb.active)
    navy_fill   = PatternFill("solid", fgColor="1E3A5F")
    yellow_fill = PatternFill("solid", fgColor="FFFF00")
    white_bold  = Font(color="FFFFFF", bold=True)
    bold        = Font(bold=True)
    thin   = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    for sheet_title, (grid, totals) in grids_dict.items():
        safe_title = re.sub(r"[^\w\s-]", "", sheet_title).strip()[:31] or "Sheet"
        ws = wb.create_sheet(title=safe_title)
        n_cols = len(grid.columns) + 1

        ws.cell(row=1, column=1, value=f"{sheet_title.upper()} — {month_label}").font = Font(bold=True, size=13)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)

        equip_spans = []
        for c in grid.columns:
            if not equip_spans or equip_spans[-1][0] != c[0]:
                equip_spans.append([c[0], 1])
            else:
                equip_spans[-1][1] += 1

        r = 2
        ws.cell(row=r, column=1).fill = navy_fill
        ws.cell(row=r, column=1).border = border
        col_idx = 2
        for label, span in equip_spans:
            ws.cell(row=r, column=col_idx, value=label)
            if span > 1:
                ws.merge_cells(start_row=r, start_column=col_idx, end_row=r, end_column=col_idx + span - 1)
            for cc in range(col_idx, col_idx + span):
                cell = ws.cell(row=r, column=cc)
                cell.fill = navy_fill; cell.font = white_bold; cell.alignment = center; cell.border = border
            col_idx += span

        r += 1
        header_row = r
        ws.cell(row=r, column=1, value="DAY")
        for i, c in enumerate(grid.columns, start=2):
            ws.cell(row=r, column=i, value=c[1])
        for cc in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=cc)
            cell.fill = navy_fill; cell.font = white_bold; cell.alignment = center; cell.border = border

        r += 1
        for day, row_vals in grid.iterrows():
            ws.cell(row=r, column=1, value=day).font = bold
            for i, c in enumerate(grid.columns, start=2):
                ws.cell(row=r, column=i, value=_xlsx_num(row_vals[c]))
            for cc in range(1, n_cols + 1):
                ws.cell(row=r, column=cc).border = border
                ws.cell(row=r, column=cc).alignment = center
            r += 1

        ws.cell(row=r, column=1, value="TOTAL").font = bold
        ws.cell(row=r, column=1).fill = yellow_fill
        for i, c in enumerate(grid.columns, start=2):
            cell = ws.cell(row=r, column=i, value=_xlsx_num(totals.get(c)))
            cell.fill = yellow_fill; cell.font = bold
        for cc in range(1, n_cols + 1):
            ws.cell(row=r, column=cc).border = border
            ws.cell(row=r, column=cc).alignment = center

        ws.column_dimensions["A"].width = 8
        for cc in range(2, n_cols + 1):
            ws.column_dimensions[get_column_letter(cc)].width = 13
        ws.freeze_panes = ws.cell(row=header_row + 1, column=2)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ═══════════════════════════════════════════════════════════
# ELECTRICAL  (separate Zoho report: "Electrical_Report")
# LS Meter / LS Energy Meter / MDI / Colony / Solar / Drain Water — day-wise
# meter log. Unlike the other 4 Factory Sheet reports, this one stores only a
# cumulative METER READING per meter (confirmed live against Zoho), not a
# per-day "Unit" value — Unit is a derived figure: this entry's reading minus
# the immediately preceding entry's reading (same logic as reading a physical
# electricity/water meter), confirmed with the client using a live data
# example on 2026-11-11. A day with no Zoho entry shows blank, and the next
# entry that *does* exist absorbs the whole gap as a single Unit value rather
# than splitting it across the skipped days (matches their paper register).
# ═══════════════════════════════════════════════════════════

ELECTRICAL_GROUP_KEY = "electrical"
LS_MULTIPLIER = 5   # LS meter units = (next reading − this reading) × 5
SOLAR_UNITS_FROM = "2026-12-01"   # from this date the Solar field holds daily units, not a meter reading
# Drain water is now entered in the OVERALL form (moved from Electrical on 10-Dec-2026;
# all old values were copied across). Before DRAIN_READINGS_FROM the values are the
# day's water as entered; from that date they are meter readings (unit = next − this).
DRAIN_READINGS_FROM = "2026-11-02"
ELECTRICAL_GROUP_TITLE = "⚡ Electrical"

# Verified exact Zoho API link names (confirmed live against "Electrical_Report" on 2026-11-11).
ELECTRICAL_FIELD_LINKNAMES = {
    "date": "Date_field",
    "ls_reading": "LS_Reading",
    "ls_em_reading": "LS_ENERGY_METER_Reading",
    "mdi": "MDI",
    "colony_reading": "Colony_Reading",
    "solar_reading": "Solar_Reading",
}
# Human labels, used only as a fuzzy-match fallback if a verified link name
# above isn't found in what Zoho actually returns (schema drift safety net).
ELECTRICAL_FIELD_LABELS = {
    "date": "Date",
    "ls_reading": "LS Reading",
    "ls_em_reading": "LS Energy Meter Reading",
    "mdi": "MDI",
    "colony_reading": "Colony Reading",
    "solar_reading": "Solar Reading",
}


def _load_overall_drain_water(owner, app, token):
    """Drain water now lives in the Overall form (Overall_Report → Drain_Water_Reading).
    Returns a DataFrame [Date, drain_water_reading] — one row per Overall record."""
    report = st.secrets["zoho_creator"].get("factory_report_name", "Overall_Report")
    url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers = {"Authorization": f"Zoho-oauthtoken {token}"}
    rows, start, limit = [], 0, 200
    try:
        while True:
            resp = requests.get(url, headers=headers,
                                params={"from": start, "limit": limit, "field_config": "all"},
                                timeout=20)
            if resp.status_code != 200:
                break
            recs = resp.json().get("data", [])
            for rec in recs:
                val = _to_num(dv(rec.get("Drain_Water_Reading")))
                rows.append({"Date": dv(rec.get("Date_field")),
                             "drain_water_reading": val if val > 0 else None})
            if len(recs) < limit:
                break
            start += limit
    except Exception:
        pass
    df = pd.DataFrame(rows, columns=["Date", "drain_water_reading"])
    if len(df):
        df["Date"] = parse_dates(df["Date"])
        df = (df.dropna(subset=["Date"]).sort_values("Date")
                .drop_duplicates(subset="Date", keep="last"))
    return df


@st.cache_data(ttl=900, show_spinner="Loading Electrical data…")
def load_electrical_data():
    """Fetch the Electrical_Report (LS Meter / LS Energy Meter / MDI / Colony /
    Solar / Drain Water). Returns (df, diag) — df has one row per Zoho record
    with columns Date, ls_reading, ls_em_reading, mdi, colony_reading,
    solar_reading, drain_water_reading (raw readings — Unit is computed later,
    per-month, by build_electrical_grid)."""
    cfg    = st.secrets["zoho_creator"]
    owner  = cfg.get("factory_account_owner", "founder_in0")
    app    = cfg.get("factory_app_name", "data-analytics")
    report = cfg.get("electrical_report_name", "Electrical_Report")
    token  = get_access_token()

    base_url = f"https://creator.zoho.in/api/v2/{owner}/{app}/report/{report}"
    headers  = {"Authorization": f"Zoho-oauthtoken {token}"}

    all_records = []
    start, limit = 0, 200
    try:
        while True:
            resp = requests.get(base_url, headers=headers,
                                 params={"from": start, "limit": limit, "field_config": "all"},
                                 timeout=20)
            if resp.status_code != 200:
                return pd.DataFrame(), {"error": f"HTTP {resp.status_code}: {resp.text[:300]}"}
            recs = resp.json().get("data", [])
            if not recs:
                break
            all_records.extend(recs)
            if len(recs) < limit:
                break
            start += limit
    except Exception as e:
        return pd.DataFrame(), {"error": str(e)}

    if not all_records:
        return pd.DataFrame(), {"error": None}

    sample = all_records[0]
    raw_keys = [k for k in sample.keys() if k not in ("ID", "id")]
    raw_key_set = set(raw_keys)
    norm_to_actual = {}
    for k in raw_keys:
        norm_to_actual.setdefault(_norm_key(k), k)

    resolved = {}
    for logical_key, label in ELECTRICAL_FIELD_LABELS.items():
        verified = ELECTRICAL_FIELD_LINKNAMES.get(logical_key)
        actual = verified if verified in raw_key_set else norm_to_actual.get(_norm_key(label))
        resolved[logical_key] = actual

    date_key = resolved.get("date")
    rows = []
    for rec in all_records:
        row = {"Date": dv(rec.get(date_key)) if date_key else None}
        for logical_key, actual in resolved.items():
            if logical_key == "date":
                continue
            # A meter reading of 0 / blank means "not entered that day" (Zoho stores
            # skipped days as 0.00), NOT a real reading of zero — keep it as NaN so
            # it doesn't create a huge negative/positive Unit when diffed.
            val = _to_num(dv(rec.get(actual))) if actual else 0.0
            row[logical_key] = val if val > 0 else None
        rows.append(row)

    df = pd.DataFrame(rows)
    df["Date"] = parse_dates(df["Date"])
    # Drain water comes from the Overall form now, not Electrical.
    drain = _load_overall_drain_water(owner, app, token)
    df = df.dropna(subset=["Date"]).sort_values("Date").drop_duplicates(subset="Date", keep="last")
    df = df.merge(drain, on="Date", how="outer") if len(drain) else df.assign(drain_water_reading=None)
    return df, {"error": None, "records": len(all_records)}


def build_electrical_grid(edf, month_start, month_end):
    """Returns (grid, kinds). `edf` must already be sorted ascending by Date with
    one row per date (deduped) covering history before month_start too, so the
    first day of the month can diff against the last reading of the PRIOR
    month rather than showing a false blank — matches the client's own example
    ("1 July's Unit = 1 July reading − 30 June reading").
    `kinds` maps each column to "reading" (cumulative, shown as-is),
    "unit" (derived day-to-day consumption, summed in the TOTAL row), or
    "direct" (a standalone instantaneous value like MDI, maxed in the TOTAL row)."""
    edf = edf.dropna(subset=["Date"]).sort_values("Date").drop_duplicates(subset="Date", keep="last").reset_index(drop=True)

    reading_to_unit = {
        "ls_reading": "ls_unit",
        "ls_em_reading": "ls_em_unit",
        "colony_reading": "colony_unit",
        "solar_reading": "solar_unit",
        "drain_water_reading": "drainwater_unit",
    }
    for rcol, ucol in reading_to_unit.items():
        # Diff each meter against its LAST VALID reading (skipping days with no
        # entry), so the next real entry absorbs the gap. A negative result means
        # a typo or meter reset — blank it rather than show a bogus negative.
        valid = pd.to_numeric(edf[rcol], errors="coerce")
        valid = valid[valid > 0]
        # a day's Unit = NEXT reading − that day's reading (e.g. 2 Dec reading −
        # 1 Dec reading = units used ON 1 Dec). The latest day stays blank until
        # the next reading is entered; a skipped day is absorbed by the day before.
        unit = valid.shift(-1) - valid
        unit = unit.where(unit >= 0)
        if rcol == "ls_reading":
            unit = unit * LS_MULTIPLIER          # LS meter has a multiplying factor of 5 (confirmed by staff)
        unit = unit.reindex(edf.index)
        if rcol == "solar_reading":
            # From SOLAR_UNITS_FROM staff enter the DAY'S solar units in this field (label renamed
            # to "Solar Unit"), not a meter reading – so show the value as entered, no subtraction.
            raw = pd.to_numeric(edf[rcol], errors="coerce")
            after = edf["Date"] >= pd.Timestamp(SOLAR_UNITS_FROM)
            unit = unit.where(~after, raw.where(after))
            unit = unit.where(~(edf["Date"] == pd.Timestamp(SOLAR_UNITS_FROM) - pd.Timedelta(days=1)))  # last reading day has no next reading
        if rcol == "drain_water_reading":
            # Before DRAIN_READINGS_FROM the field held the day's water (show as entered);
            # from that date it is a meter reading (next − this, computed above).
            raw = pd.to_numeric(edf[rcol], errors="coerce")
            before = edf["Date"] < pd.Timestamp(DRAIN_READINGS_FROM)
            unit = unit.where(~before, raw.where(before))
        edf[ucol] = unit

    days_in_month = (month_end - month_start).days + 1
    scope = edf[(edf["Date"] >= month_start) & (edf["Date"] <= month_end)].copy()
    scope["Day"] = scope["Date"].dt.day
    by_day = scope.set_index("Day")

    # (equipment_label, [(data_key, column_label, kind), ...])
    col_specs = [
        ("LS (METER)", [("ls_reading", "READING", "reading"), ("ls_unit", "UNIT", "unit")]),
        ("LS (ENERGY MTR)", [("ls_em_reading", "READING", "reading"), ("ls_em_unit", "UNIT", "unit")]),
        ("MDI", [("mdi", "", "direct")]),
        ("COLONY", [("colony_reading", "READING", "reading"), ("colony_unit", "UNIT", "unit")]),
        ("SOLAR", [("solar_unit", "UNIT", "unit")]),
        ("DRAIN WATER", [("drainwater_unit", "UNIT", "unit")]),
    ]

    grid = pd.DataFrame(index=range(1, days_in_month + 1))
    kinds = {}
    for equip_label, cols in col_specs:
        for key, label, kind in cols:
            col = (equip_label, label)
            if key in by_day.columns:
                series = by_day[key].reindex(range(1, days_in_month + 1))
            else:
                series = pd.Series([None] * days_in_month, index=range(1, days_in_month + 1), dtype="float64")
            grid[col] = series
            kinds[col] = kind
    grid.columns = pd.MultiIndex.from_tuples(grid.columns)
    return grid, kinds


def _electrical_total_row(grid, kinds):
    """TOTAL row: sum of the month's derived Unit values for 'unit' columns
    (total consumption for the month), max for 'direct' (MDI = peak demand),
    and the last known reading of the month for 'reading' columns (a running
    cumulative column has no sensible sum)."""
    out = {}
    for c in grid.columns:
        series = grid[c].dropna()
        kind = kinds[c]
        if not len(series):
            out[c] = None
        elif kind == "unit":
            out[c] = float(series.sum())
        elif kind == "direct":
            out[c] = float(series.max())
        else:  # "reading" — closing reading for the month
            out[c] = float(series.iloc[-1])
    return out


def render_electrical_view():
    section_header("⚡", "Electrical", "LS Meter · LS Energy Meter · MDI · Colony · Solar — day-wise, from Zoho · Drain Water from the Overall form")

    edf, ediag = load_electrical_data()
    if ediag.get("error"):
        st.error(f"❌ Could not load the Electrical report: `{ediag['error']}`")
        st.info("""
**Setup checklist:**
1. Confirm `factory_account_owner` / `factory_app_name` / `electrical_report_name` under `[zoho_creator]`
   in `secrets.toml` (defaults assumed: `founder_in0` / `data-analytics` / `Electrical_Report`).
2. Make sure that report is not IP-restricted in Zoho Creator.
3. Make sure the same OAuth client/refresh token has access to that app too.
        """)
        return

    if edf.empty:
        st.warning("⚠️ No records found in the Electrical report."); return

    edf_dated = edf.dropna(subset=["Date"])
    if edf_dated.empty:
        st.info("No dated records in the Electrical report."); return

    months = sorted(edf_dated["Date"].dt.to_period("M").unique(), reverse=True)
    month_labels = {m: m.strftime("%B %Y") for m in months}

    sel_month = st.selectbox("📆 Month", months, format_func=lambda m: month_labels[m], key="electrical_month")
    month_start = sel_month.to_timestamp()
    month_end = month_start + pd.offsets.MonthEnd(0)

    # Pass the FULL history (not month-scoped) so day 1 of the month can diff
    # against the prior month's last reading rather than showing a false blank.
    grid, kinds = build_electrical_grid(edf, month_start, month_end)
    totals = _electrical_total_row(grid, kinds)

    section_divider(f"Electrical — {month_labels[sel_month]}")
    render_factory_group_html(grid, totals)

    xlsx_bytes = build_factory_excel({"Electrical": (grid, totals)}, month_labels[sel_month])
    st.caption("⚡ A day's UNIT = next day's meter reading − that day's reading (LS meter × 5). "
               "The latest day stays blank until the next reading is entered.")

    st.download_button(
        "⬇️ Download Electrical as Excel",
        data=xlsx_bytes,
        file_name=f"electrical_{sel_month.strftime('%Y_%m')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="dl_electrical",
    )


def render_factory_sheet_view():
    section_header("🏭", "Factory Sheets", "Boiler · Dyeing · Stenter · Compressor · Summersible — day-wise, from Zoho")

    fdf, fdiag = load_factory_sheet_data()
    if fdiag.get("error"):
        st.error(f"❌ Could not load the Factory Sheet report: `{fdiag['error']}`")
        st.info("""
**Setup checklist:**
1. Confirm `factory_account_owner` / `factory_app_name` / `factory_report_name` under `[zoho_creator]`
   in `secrets.toml` (defaults assumed: `founder_in0` / `data-analytics` / `Overall_Report`).
2. Make sure that report is not IP-restricted in Zoho Creator.
3. Make sure the same OAuth client/refresh token has access to that app too.
        """)
        return

    if fdf.empty:
        st.warning("⚠️ No records found in the Factory Sheet report."); return

    fdf = fdf.dropna(subset=["Date"])
    if fdf.empty:
        st.info("No dated records in the Factory Sheet report."); return

    _rinfo = fdiag.get("readings", {}) or {}
    if _rinfo.get("cutover"):
        st.caption(f"⚡ From {_rinfo['cutover']}, a day's machine UNIT = next day's meter reading − that day's reading "
                   f"(Zoho now stores readings; the latest day stays blank until the next reading is entered). Earlier dates show the units as entered. "
                   f"PER HOUR AVG = unit ÷ hours.")
        _neg = {k: v for k, v in _rinfo.get("negative_blanked", {}).items() if v}
        if _neg:
            st.warning("⚠️ Some readings were lower than the previous day (typo or meter reset) and were left blank: "
                       + ", ".join(f"{k.replace('_unit','').replace('_',' ').title()} ({v})" for k, v in _neg.items()))

    months = sorted(fdf["Date"].dt.to_period("M").unique(), reverse=True)
    month_labels = {m: m.strftime("%B %Y") for m in months}

    fc1, fc2 = st.columns([2, 4])
    with fc1:
        sel_month = st.selectbox("📆 Month", months, format_func=lambda m: month_labels[m], key="factory_month")
    month_start = sel_month.to_timestamp()
    month_end = month_start + pd.offsets.MonthEnd(0)

    group_options = {v["title"]: k for k, v in FACTORY_REPORT_GROUPS.items()}
    with fc2:
        sel_titles = st.multiselect("📋 Reports to show (pick any / all)", list(group_options.keys()),
            default=list(group_options.keys()), key="factory_reports_sel")

    if not sel_titles:
        st.info("Select at least one report above to view it."); return

    grids = {}
    for title in sel_titles:
        gkey = group_options[title]
        blocks = FACTORY_REPORT_GROUPS[gkey]["blocks"]
        grid, aggs = build_factory_group_table(fdf, month_start, month_end, blocks)
        totals = _factory_total_row(grid, aggs)
        grids[title] = (grid, totals)
        section_divider(f"{title} — {month_labels[sel_month]}")
        render_factory_group_html(grid, totals)

    xlsx_bytes = build_factory_excel(grids, month_labels[sel_month])
    st.download_button(
        "⬇️ Download Factory Sheets as Excel (selected reports)",
        data=xlsx_bytes,
        file_name=f"factory_sheets_{sel_month.strftime('%Y_%m')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="dl_factory_sheets",
    )


def subset_sub(parent_df, sub_df):
    """Filter a sub-form frame down to the parent rows currently in scope."""
    if sub_df is None or sub_df.empty or "_id" not in parent_df.columns:
        return pd.DataFrame()
    return sub_df[sub_df["_parent"].isin(set(parent_df["_id"]))].copy()


# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
hcol1, hcol2 = st.columns([6, 1])
with hcol1:
    st.markdown("""
    <div style="display:flex;align-items:center;gap:16px;padding:8px 0 20px;">
      <div style="width:48px;height:48px;border-radius:14px;background:linear-gradient(135deg,#1e3a5f,#2d5f8a);
        display:flex;align-items:center;justify-content:center;font-size:24px;box-shadow:0 4px 14px rgba(30,58,95,0.25);">🎨</div>
      <div>
        <div style="font-size:1.55rem;font-weight:800;color:#111827;letter-spacing:-.5px;">Dyeing Operations Dashboard</div>
        <div style="font-size:.82rem;color:#9ca3af;margin-top:2px;">Live · Zoho Creator · Production + Costing</div>
      </div>
    </div>""", unsafe_allow_html=True)
with hcol2:
    st.markdown("<div style='padding-top:18px;'></div>", unsafe_allow_html=True)
    if st.button("🔄 Refresh", use_container_width=True, type="primary"):
        st.cache_data.clear(); st.rerun()

# ─────────────────────────────────────────────
# LOAD DATA
# ─────────────────────────────────────────────
try:
    raw, raw_chem, raw_dye, fetched_at, date_parse_fails, diag = load_data()
    fetch_error = None
except Exception as e:
    fetch_error = str(e)
    raw = pd.DataFrame(); raw_chem = pd.DataFrame(); raw_dye = pd.DataFrame()
    fetched_at = None; date_parse_fails = 0; diag = {}

if fetch_error:
    st.error(f"❌ Could not connect to Zoho Creator: `{fetch_error}`")
    st.info("""
**Setup checklist:**
1. Add credentials to `.streamlit/secrets.toml` under `[zoho_creator]`
   (`account_owner`, `app_name`, `report_name`, `client_id`, `client_secret`, `refresh_token`)
2. Make sure the report is not IP-restricted in Zoho Creator
3. Verify field link names match what Zoho returns
4. Redeploy / restart the app
    """)
    st.stop()

if raw.empty:
    st.warning("⚠️ No records found in Zoho Creator report.")
    st.stop()

HAS_COST = raw["Total Cost"].sum() > 0
HAS_DYE  = not raw_dye.empty
HAS_CHEM = not raw_chem.empty

# Auto-diagnostic: shows ONLY when sub-forms didn't load (stakeholders never see it once it works).
# Force-show anytime with  debug = true  under [zoho_creator] in secrets.toml.
_debug_on = bool(st.secrets["zoho_creator"].get("debug"))
if _debug_on or not (HAS_CHEM or HAS_DYE):
    with st.expander("🔧 Recipe line-items — load diagnostic", expanded=not (HAS_CHEM or HAS_DYE)):
        st.markdown(f"**Path used:** {diag.get('subform_path','?')}  ·  "
                    f"**Chemical rows:** {len(raw_chem)}  ·  **Dye rows:** {len(raw_dye)}  ·  "
                    f"**Production rows:** {len(raw)}")
        # production report's list-fields (are sub-forms even present there?)
        mlf = diag.get("main_list_fields", {})
        if mlf:
            st.markdown("**Sub-form arrays in the production report:**")
            for k, (n, sample) in mlf.items():
                st.markdown(f"• `{k}` — {n} row(s)"); st.code(str(sample), language="json")
        else:
            st.write("Production report returns **no sub-form arrays** (expected — use the lines report).")
        # lines report results
        ld = diag.get("lines", {})
        if ld:
            if ld.get("error"):
                st.error(f"Lines report `{ld.get('report')}` error: {ld['error']}  "
                         "→ check the report link name and that it isn't IP-restricted.")
            st.caption(f"Lines report `{ld.get('report')}` — {ld.get('records',0)} records read. "
                       f"Columns: " + ", ".join(f"`{c}`" for c in ld.get("all_fields", [])))
            for k, sample in ld.get("list_fields", {}).items():
                st.markdown(f"• sub-form column `{k}`"); st.code(str(sample), language="json")
        elif diag.get("subform_path","").startswith("per-record"):
            st.warning("Using the slow per-record path. Add  `lines_report = \"Chemical_Lines_Report\"`  "
                       "under `[zoho_creator]` in secrets.toml to make this fast and reliable.")
        if not raw_chem.empty:
            st.markdown("**Chemical sample**"); st.dataframe(raw_chem.head(6), use_container_width=True)
        if not raw_dye.empty:
            st.markdown("**Dye sample**"); st.dataframe(raw_dye.head(6), use_container_width=True)


# ─────────────────────────────────────────────
# TOP FILTER BAR
# ─────────────────────────────────────────────
valid_dates = raw["Production Date"].dropna()
min_date    = valid_dates.min().date()
max_date    = valid_dates.max().date()
all_parties = sorted(raw["Party Name"].dropna().unique())
all_quality = sorted(raw["QUALITY"].dropna().unique())
all_shades  = sorted(raw["SHADE"].dropna().unique())
all_masters = sorted(raw["MASTER NAME"].dropna().unique())
all_biztypes = sorted(raw["Business Type"].dropna().unique())

# Read the current view early (it's already in session_state from the last
# button click) so the filter bar can hide fields that don't apply to
# Inward/Outward (which only has Date + Party — no Quality/Shade/Master/Business Type).
_view_for_filters = st.session_state.get("view", "month")
is_io_view = (_view_for_filters in ("io", "factory", "electrical"))

with st.expander("🔍  Filters — click to expand", expanded=False):
    st.markdown("<div class='filter-bar-title'>Filter the data below</div>", unsafe_allow_html=True)

    if "filter_reset_ctr" not in st.session_state:
        st.session_state["filter_reset_ctr"] = 0
    _rv = st.session_state["filter_reset_ctr"]

    if is_io_view:
        fc1, fc2 = st.columns([2, 2])
    else:
        fc1, fc2, fc3, fc4, fc5 = st.columns([2, 2, 2, 2, 2])

    with fc1:
        st.markdown("**📅 Date Range**")
        date_range = st.date_input("date_range", value=(min_date, max_date),
            min_value=min_date, max_value=max_date, label_visibility="collapsed", key=f"filter_date_range_{_rv}")
    with fc2:
        st.markdown("**🏭 Party**")
        sel_parties = st.multiselect("Party", all_parties, default=all_parties, label_visibility="collapsed", key=f"filter_parties_{_rv}")

    if is_io_view:
        # Not applicable to Inward/Outward — default to "no filter" so later code still works
        sel_quality  = all_quality
        sel_shades   = all_shades
        sel_masters  = all_masters
        sel_biztypes = all_biztypes
    else:
        with fc3:
            st.markdown("**🧵 Quality**")
            sel_quality = st.multiselect("Quality", all_quality, default=all_quality, label_visibility="collapsed", key=f"filter_quality_{_rv}")
        with fc4:
            st.markdown("**🎨 Shade**")
            sel_shades = st.multiselect("Shade", all_shades, default=all_shades, label_visibility="collapsed", key=f"filter_shades_{_rv}")
        with fc5:
            st.markdown("**👤 Master**")
            sel_masters = st.multiselect("Master", all_masters, default=all_masters, label_visibility="collapsed", key=f"filter_masters_{_rv}")

    fb1, fb2, fb3 = st.columns([2, 6, 1])
    if not is_io_view:
        with fb1:
            st.markdown("**🏷️ Business Type**")
            sel_biztypes = st.multiselect("Business Type", all_biztypes, default=all_biztypes, label_visibility="collapsed", key=f"filter_biztypes_{_rv}")
    with fb3:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        if st.button("↩️ Reset All", use_container_width=True):
            st.session_state["filter_reset_ctr"] += 1
            st.rerun()

# status strip
scol1, scol2 = st.columns([6, 2])
with scol1:
    if date_parse_fails > 0:
        st.warning(f"⚠️ {date_parse_fails} rows had unreadable dates and were skipped.")
with scol2:
    st.markdown(f"""<div style="text-align:right;padding-top:4px;">
      <span class="live-badge"><span class="live-dot"></span> Live &nbsp;·&nbsp; {fetched_at.strftime('%H:%M:%S') if fetched_at else '—'} &nbsp;·&nbsp; {len(raw):,} records</span>
    </div>""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# APPLY FILTERS
# ─────────────────────────────────────────────
df = raw.copy()
if len(date_range) == 2:
    s, e = pd.Timestamp(date_range[0]), pd.Timestamp(date_range[1])
    df = df[(df["Production Date"] >= s) & (df["Production Date"] <= e)]
if sel_parties:  df = df[df["Party Name"].isin(sel_parties)]
if sel_quality:  df = df[df["QUALITY"].isin(sel_quality)]
if sel_shades:   df = df[df["SHADE"].isin(sel_shades)]
if sel_masters:  df = df[df["MASTER NAME"].isin(sel_masters)]
if sel_biztypes: df = df[df["Business Type"].isin(sel_biztypes)]

if df.empty:
    st.warning("⚠️ No data matches the selected filters.")
    st.stop()

df_chem = subset_sub(df, raw_chem)
df_dye  = subset_sub(df, raw_dye)

# ─────────────────────────────────────────────
# VIEW TOGGLE
# ─────────────────────────────────────────────
st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)
_cur_view = st.session_state.get("view", "month")
_is_production = _cur_view in ("day", "month")

# Top-level tabs: Production · Party Ledger · Inward/Outward · Factory Sheets · Electrical
vt_col1, vt_col2, vt_col3, vt_col4, vt_col5, vt_spacer = st.columns([1, 1, 1, 1, 1, 2])
with vt_col1:
    prod_btn = st.button("🏭  Production", use_container_width=True,
        type="primary" if _is_production else "secondary")
with vt_col2:
    ledger_btn = st.button("🧾  Party Ledger", use_container_width=True,
        type="primary" if _cur_view == "ledger" else "secondary")
with vt_col3:
    io_btn = st.button("📦  Inward/Outward", use_container_width=True,
        type="primary" if _cur_view == "io" else "secondary")
with vt_col4:
    factory_btn = st.button("🏗️  Factory Sheets", use_container_width=True,
        type="primary" if _cur_view == "factory" else "secondary")
with vt_col5:
    electrical_btn = st.button("⚡  Electrical", use_container_width=True,
        type="primary" if _cur_view == "electrical" else "secondary")
if prod_btn:
    # reopen whichever Production sub-tab was used last (default: Month Wise)
    st.session_state["view"] = st.session_state.get("prod_subview", "month")
    st.rerun()
if ledger_btn:
    st.session_state["view"] = "ledger"
    st.rerun()
if io_btn:
    st.session_state["view"] = "io"
    st.rerun()
if factory_btn:
    st.session_state["view"] = "factory"
    st.rerun()
if electrical_btn:
    st.session_state["view"] = "electrical"
    st.rerun()

# Production sub-tabs: Day Wise / Month Wise (only shown inside Production)
if _is_production:
    st.markdown("<div style='height:6px'></div>", unsafe_allow_html=True)
    sub_col1, sub_col2, sub_spacer = st.columns([1, 1, 5])
    with sub_col1:
        day_btn = st.button("📅  Day Wise", use_container_width=True, key="sub_day",
            type="primary" if _cur_view == "day" else "secondary")
    with sub_col2:
        month_btn = st.button("📆  Month Wise", use_container_width=True, key="sub_month",
            type="primary" if _cur_view == "month" else "secondary")
    if day_btn:
        st.session_state["view"] = "day"
        st.session_state["prod_subview"] = "day"
        st.rerun()
    if month_btn:
        st.session_state["view"] = "month"
        st.session_state["prod_subview"] = "month"
        st.rerun()
current_view = st.session_state.get("view", "month")
st.divider()


# ═══════════════════════════════════════════════════════════
# EXISTING BUSINESS-DECISION SECTIONS  (kept intact)
# ═══════════════════════════════════════════════════════════
def render_machine_utilization(data):
    if "M.No." not in data.columns:
        st.info("ℹ️ Machine Number (M.No.) column not found in data."); return
    section_header("⚙️", "Machine Utilization Analysis", "Performance by machine number")
    mach = data.groupby("M.No.").agg(Lots=("MTRS","count"), Weight=("Weight","sum"), Metres=("MTRS","sum")).reset_index()
    mach["Avg KG/Lot"] = (mach["Weight"] / mach["Lots"]).round(1)
    mach = mach.sort_values("Weight", ascending=False)
    avg_weight = mach["Weight"].mean()
    mach["Status"] = mach["Weight"].apply(lambda w: "🔴 Under" if w < avg_weight*0.7 else ("🟢 Normal" if w <= avg_weight*1.3 else "🟡 Overloaded"))
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("⚙️ Total Machines", len(mach))
    k2.metric("🔴 Underutilized", int((mach["Weight"] < avg_weight*0.7).sum()))
    k3.metric("🟡 Overloaded", int((mach["Weight"] > avg_weight*1.3).sum()))
    k4.metric("📈 Avg KG/Machine", fmt_in(int(avg_weight)))
    c1, c2 = st.columns([2, 3])
    with c1:
        rows = "".join(f"<tr><td>{r['M.No.']}</td><td>{fmt_in(r['Weight'])}</td><td>{int(r['Lots'])}</td><td>{r['Avg KG/Lot']:.1f}</td><td>{r['Status']}</td></tr>" for _, r in mach.iterrows())
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;"><table class="leaderboard-table"><thead><tr><th>Machine</th><th>Weight (kg)</th><th>Lots</th><th>Avg KG/Lot</th><th>Status</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    with c2:
        colors = ["#ef4444" if s.startswith("🔴") else ("#f59e0b" if s.startswith("🟡") else "#10b981") for s in mach["Status"]]
        fig_m = go.Figure(go.Bar(y=mach["M.No."], x=mach["Weight"], orientation="h",
            marker=dict(color=colors, line=dict(width=0)),
            text=[f"{fmt_in(v)} kg" for v in mach["Weight"]], textposition="outside",
            textfont=dict(color="#374151", size=11, family="JetBrains Mono")))
        fig_m.add_vline(x=avg_weight, line_dash="dot", line_color="#6366f1", line_width=2, annotation_text="Avg", annotation_font_color="#6366f1")
        apply_layout(fig_m, "Machine-wise Production Weight (KG)", height=max(280, len(mach)*40), show_legend=False)
        fig_m.update_yaxes(showgrid=False); pc(fig_m)
    # if data["Production Date"].nunique() > 1:
    #     heat_data = data.groupby(["M.No.", data["Production Date"].dt.strftime("%d %b")])["Weight"].sum().reset_index()
    #     heat_data.columns = ["Machine", "Date", "Weight"]
    #     heat_pivot = heat_data.pivot(index="Machine", columns="Date", values="Weight").fillna(0)
    #     fig_heat = go.Figure(go.Heatmap(z=heat_pivot.values, x=heat_pivot.columns.tolist(), y=heat_pivot.index.tolist(),
    #         colorscale=[[0,"#f9fafb"],[0.5,"#fef3c7"],[1,"#d97706"]],
    #         text=[[fmt_in(int(v)) if v>0 else "" for v in row] for row in heat_pivot.values],
    #         texttemplate="%{text}", textfont=dict(size=9, color="#374151"),
    #         hovertemplate="Machine: %{y}<br>Date: %{x}<br>Weight: %{z} kg<extra></extra>", showscale=True))
    #     apply_layout(fig_heat, "Daily Production Heatmap — Machine × Date", height=max(280, len(heat_pivot)*32), show_legend=False)
    #     fig_heat.update_layout(margin=dict(l=60, r=10, t=40, b=60)); pc(fig_heat)


def render_master_productivity(data):
    section_header("👤", "Master Productivity Dashboard", "Ranked leaderboard with KPIs per master")
    agg = dict(Weight=("Weight","sum"), Metres=("MTRS","sum"), Lots=("MTRS","count"), Days=("Production Date","nunique"))
    if HAS_COST: agg["Cost"] = ("Total Cost", "sum")
    masters = data.groupby("MASTER NAME").agg(**agg).reset_index()
    masters["Avg KG/Lot"]   = (masters["Weight"] / masters["Lots"]).round(1)
    masters["Avg Mtrs/Day"] = (masters["Metres"] / masters["Days"]).round(0).astype(int)
    masters["Share %"]      = (masters["Weight"] / masters["Weight"].sum() * 100).round(1)
    if HAS_COST:
        masters["Cost/KG"] = (masters["Cost"] / masters["Weight"].replace(0, pd.NA)).round(2)
    masters = masters.sort_values("Weight", ascending=False).reset_index(drop=True)
    rank_icons = {0:"🥇",1:"🥈",2:"🥉"}
    cost_h  = "<th>Cost/KG</th>" if HAS_COST else ""
    rows = ""
    for i, r in masters.iterrows():
        badge = rank_icons.get(i, f"#{i+1}")
        cost_c = f"<td>₹{r['Cost/KG']:.2f}</td>" if HAS_COST and pd.notna(r['Cost/KG']) else ("<td>—</td>" if HAS_COST else "")
        rows += (f"<tr><td>{badge}</td><td>{r['MASTER NAME']}</td><td>{fmt_in(r['Weight'])}</td><td>{fmt_in(r['Metres'])}</td>"
                 f"<td>{int(r['Lots'])}</td><td>{r['Avg KG/Lot']:.1f}</td><td>{fmt_in(r['Avg Mtrs/Day'])}</td><td>{r['Share %']:.1f}%</td>{cost_c}</tr>")
    c1, c2 = st.columns([3, 2])
    with c1:
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;"><table class="leaderboard-table">
          <thead><tr><th>Rank</th><th>Master</th><th>Weight (kg)</th><th>Metres</th><th>Lots</th><th>Avg KG/Lot</th><th>Avg Mtrs/Day</th><th>Share %</th>{cost_h}</tr></thead>
          <tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    with c2:
        fig_mp = go.Figure(go.Bar(x=masters["MASTER NAME"], y=masters["Weight"],
            marker=dict(color=PALETTE[:len(masters)], line=dict(width=0)),
            text=[f"{fmt_in(v)}" for v in masters["Weight"]], textposition="outside",
            textfont=dict(color="#374151", size=11, family="JetBrains Mono")))
        apply_layout(fig_mp, "Master-wise Total Weight (KG)", height=300, show_legend=False)
        fig_mp.update_xaxes(showgrid=False); pc(fig_mp)


def render_small_lot_analysis(data):
    section_header("📦", "Small Lot Analysis", "Lot size distribution and operational cost risk")
    data = data.copy()
    cats = ["Small (<200 kg)", "Medium (200–300 kg)", "Large (300–500 kg)", "Extra Large (500+ kg)"]
    data["Lot Size"] = pd.cut(data["Weight"], bins=[-1, 199.99, 299.99, 499.99, float("inf")],
        labels=cats)
    lot_counts = data["Lot Size"].value_counts().reindex(cats).fillna(0).reset_index()
    lot_counts.columns = ["Category", "Count"]
    lot_counts["Pct"] = (lot_counts["Count"] / lot_counts["Count"].sum() * 100).round(1)
    small_pct = lot_counts.loc[lot_counts["Category"]=="Small (<200 kg)", "Pct"].values
    small_pct = small_pct[0] if len(small_pct) else 0
    c1, c2, c3, c4 = st.columns(4)
    for col, (_, row) in zip([c1, c2, c3, c4], lot_counts.iterrows()):
        col.metric(f"{row['Category']}", f"{int(row['Count'])} lots", delta=f"{row['Pct']:.1f}% of total")
    c_chart, c_warn = st.columns([2, 3])
    with c_chart:
        colors_lot = ["#ef4444", "#f59e0b", "#3b82f6", "#10b981"]
        fig_lot = go.Figure(go.Pie(labels=lot_counts["Category"], values=lot_counts["Count"], hole=0.55,
            marker=dict(colors=colors_lot, line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=12, color="#374151")))
        apply_layout(fig_lot, "Lot Size Distribution", height=300); pc(fig_lot)
    with c_warn:
        st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
        if small_pct >= 40:
            insight_card(f"<strong>{small_pct:.1f}% of all lots are Small (&lt;200 kg).</strong> Critically high — increases setup time, labour cost/kg, and dye wastage. Consider lot consolidation.", kind="risk")
        elif small_pct >= 20:
            insight_card(f"<strong>{small_pct:.1f}% of lots are Small (&lt;200 kg)</strong> — moderate overhead. Review batching opportunities.", kind="warn")
        else:
            insight_card(f"<strong>Small lot percentage is {small_pct:.1f}%</strong> — within acceptable range.", kind="good")
        if HAS_COST:
            small_df = data[data["Lot Size"] == "Small (<200 kg)"]
            big_df   = data[data["Lot Size"] == "Extra Large (500+ kg)"]
            if small_df["Weight"].sum() and big_df["Weight"].sum():
                ckg_small = small_df["Total Cost"].sum() / small_df["Weight"].sum()
                ckg_big   = big_df["Total Cost"].sum() / big_df["Weight"].sum()
                if ckg_big:
                    diff = (ckg_small - ckg_big) / ckg_big * 100
                    insight_card(f"Small lots cost <strong>₹{ckg_small:.2f}/kg</strong> vs <strong>₹{ckg_big:.2f}/kg</strong> for extra large lots — <strong>{diff:+.0f}%</strong> difference in processing cost per kg.", kind="info")
        party_small = (data[data["Lot Size"]=="Small (<200 kg)"].groupby("Party Name").size().reset_index(name="Small Lots").sort_values("Small Lots", ascending=False).head(5))
        if not party_small.empty:
            insight_card("Top parties by small lot count: <strong>" + ", ".join(f"{r['Party Name']} ({int(r['Small Lots'])})" for _, r in party_small.iterrows()) + "</strong>. Negotiate minimum batch sizes with these parties.", kind="info")


def render_party_dependency(data):
    section_header("🏭", "Party Dependency & Pareto Analysis", "Concentration risk and business dependency")
    party = data.groupby("Party Name").agg(Weight=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight", ascending=False).reset_index(drop=True)
    party["Contribution %"] = (party["Weight"] / party["Weight"].sum() * 100).round(2)
    party["Cumulative %"]   = party["Contribution %"].cumsum().round(2)
    party["Risk"] = party["Contribution %"].apply(lambda p: "🔴 High Risk" if p > 30 else ("🟡 Watch" if p > 15 else "🟢 Safe"))
    c1, c2 = st.columns([3, 2])
    with c1:
        bar_colors = ["#ef4444" if p>30 else ("#f59e0b" if p>15 else "#d97706") for p in party["Contribution %"]]
        fig_pareto = go.Figure()
        fig_pareto.add_trace(go.Bar(x=party["Party Name"], y=party["Weight"], name="Weight (kg)",
            marker=dict(color=bar_colors, line=dict(width=0)),
            text=[f"{fmt_in(v)}" for v in party["Weight"]], textposition="outside",
            textfont=dict(color="#374151", size=10, family="JetBrains Mono"), yaxis="y1"))
        fig_pareto.add_trace(go.Scatter(x=party["Party Name"], y=party["Cumulative %"], name="Cumulative %",
            mode="lines+markers", line=dict(color="#6366f1", width=2.5), marker=dict(size=6, color="#6366f1"), yaxis="y2"))
        fig_pareto.add_hline(y=80, line_dash="dot", line_color="#ef4444", annotation_text="80% line",
            annotation_font_color="#ef4444", yref="y2", line_width=1.5)
        fig_pareto.update_layout(paper_bgcolor="rgba(255,255,255,1)", plot_bgcolor="rgba(248,249,252,1)",
            font=dict(family="Inter", color="#6b7280", size=12), margin=dict(l=10, r=10, t=44, b=10),
            title=dict(text="Pareto Chart — Party-wise Production Weight", font=dict(size=14, color="#111827"), x=0),
            height=360, dragmode="pan",
            yaxis=dict(title="Weight (kg)", gridcolor="#f0f0f0", zerolinecolor="#e5e7eb", linecolor="#e5e7eb"),
            yaxis2=dict(title="Cumulative %", overlaying="y", side="right", range=[0,110], showgrid=False, ticksuffix="%"),
            xaxis=dict(tickangle=-30, showgrid=False, gridcolor="#f0f0f0", zerolinecolor="#e5e7eb", linecolor="#e5e7eb"),
            legend=dict(orientation="h", x=0, y=1.12, bgcolor="rgba(255,255,255,0.9)", bordercolor="#e5e7eb", borderwidth=1, font=dict(color="#374151", size=11)))
        pc(fig_pareto)
    with c2:
        rows = "".join(f"<tr><td>{r['Party Name']}</td><td>{fmt_in(r['Weight'])}</td><td>{int(r['Lots'])}</td><td>{r['Contribution %']:.1f}%</td><td>{r['Cumulative %']:.1f}%</td><td>{r['Risk']}</td></tr>" for _, r in party.iterrows())
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:360px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Party</th><th>Weight</th><th>Lots</th><th>Share%</th><th>Cumul%</th><th>Risk</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    high_risk = party[party["Contribution %"] > 30]
    if not high_risk.empty:
        for _, r in high_risk.iterrows():
            insight_card(f"<strong>{r['Party Name']}</strong> contributes <strong>{r['Contribution %']:.1f}%</strong> of total production weight — <strong>high business dependency risk</strong>.", kind="risk")
    parties_80 = int((party["Cumulative %"] <= 80).sum()) + 1
    insight_card(f"<strong>Top {parties_80} parties</strong> account for 80% of total production. Diversify beyond these to reduce risk.", kind="info")


def render_quality_efficiency(data):
    section_header("📐", "Quality Efficiency Analysis", "Metres per KG ratio by fabric quality")
    qual_eff = data.groupby("QUALITY").agg(Weight=("Weight","sum"), Metres=("MTRS","sum"), Lots=("MTRS","count")).reset_index()
    qual_eff = qual_eff[qual_eff["Weight"] > 0]
    qual_eff["MTRS/KG"] = (qual_eff["Metres"] / qual_eff["Weight"]).round(3)
    qual_eff = qual_eff.sort_values("MTRS/KG", ascending=False)
    avg_ratio = qual_eff["MTRS/KG"].mean()
    qual_eff["Outlier"] = qual_eff["MTRS/KG"].apply(lambda v: "🔴 Low" if v < avg_ratio*0.75 else ("🟡 High" if v > avg_ratio*1.25 else "🟢 Normal"))
    c1, c2 = st.columns([3, 2])
    with c1:
        colors_qe = ["#ef4444" if o.startswith("🔴") else ("#f59e0b" if o.startswith("🟡") else "#10b981") for o in qual_eff["Outlier"]]
        fig_qe = go.Figure(go.Bar(x=qual_eff["QUALITY"], y=qual_eff["MTRS/KG"],
            marker=dict(color=colors_qe, line=dict(width=0)),
            text=[f"{v:.2f}" for v in qual_eff["MTRS/KG"]], textposition="outside",
            textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        fig_qe.add_hline(y=avg_ratio, line_dash="dot", line_color="#6366f1", line_width=2, annotation_text=f"Avg {avg_ratio:.2f}", annotation_font_color="#6366f1")
        apply_layout(fig_qe, "MTRS per KG by Quality (Efficiency Ratio)", height=340, show_legend=False)
        fig_qe.update_xaxes(tickangle=-30, showgrid=False); pc(fig_qe)
    with c2:
        rows = "".join(f"<tr><td>{r['QUALITY']}</td><td>{fmt_in(r['Weight'])}</td><td>{fmt_in(r['Metres'])}</td><td><strong>{r['MTRS/KG']:.3f}</strong></td><td>{r['Outlier']}</td></tr>" for _, r in qual_eff.iterrows())
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:360px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Quality</th><th>Weight</th><th>Metres</th><th>MTRS/KG</th><th>Status</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    low_eff = qual_eff[qual_eff["Outlier"].str.startswith("🔴")]
    if not low_eff.empty:
        insight_card(f"Qualities <strong>{', '.join(low_eff['QUALITY'])}</strong> have a significantly <strong>low MTRS/KG ratio</strong> — worth investigating for heavy fabrics or data anomalies.", kind="risk")
    high_eff = qual_eff[qual_eff["Outlier"].str.startswith("🟡")]
    if not high_eff.empty:
        insight_card(f"Qualities <strong>{', '.join(high_eff['QUALITY'])}</strong> have a notably <strong>high MTRS/KG ratio</strong> — lightweight fabrics needing careful handling.", kind="info")


def render_mom_comparison(data, sel_month):
    section_header("📅", "Month-over-Month Performance", "Selected month vs previous month")
    data = data.copy()
    data["Month"] = data["Production Date"].dt.to_period("M")
    cur_df  = data[data["Month"] == sel_month]
    prev_m  = sel_month - 1
    prev_df = data[data["Month"] == prev_m]
    if prev_df.empty:
        st.info(f"ℹ️ No data for {prev_m.strftime('%B %Y')} to compare against."); return
    metrics = {"⚖️ Weight (kg)": ("Weight","sum"), "📏 Metres": ("MTRS","sum"), "🧵 Lots": ("MTRS","count")}
    if HAS_COST: metrics["💰 Total Cost"] = ("Total Cost","sum")
    cols = st.columns(len(metrics))
    for col, (label, (field, agg)) in zip(cols, metrics.items()):
        cur_val  = cur_df[field].sum()  if agg=="sum" else len(cur_df)
        prev_val = prev_df[field].sum() if agg=="sum" else len(prev_df)
        delta    = ((cur_val - prev_val) / prev_val * 100) if prev_val else 0
        delta_cls   = "delta-pos" if delta >= 0 else "delta-neg"
        delta_arrow = "▲" if delta > 0 else ("▼" if delta < 0 else "–")
        disp_cur  = fmt_cur(cur_val)  if "Cost" in label else fmt_in(int(cur_val))
        disp_prev = fmt_cur(prev_val) if "Cost" in label else fmt_in(int(prev_val))
        col.markdown(f"""<div class="mom-card"><div class="lbl">{label}</div><div class="val">{disp_cur}</div>
          <div class="{delta_cls}">{delta_arrow} {abs(delta):.1f}% vs {prev_m.strftime('%b %Y')}</div>
          <div style="font-size:11px;color:#9ca3af;margin-top:4px;">Prev: {disp_prev}</div></div>""", unsafe_allow_html=True)
    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    trend_data = data[data["Month"].isin([prev_m, sel_month])].copy()
    trend_data["Month_str"] = trend_data["Production Date"].dt.strftime("%B %Y")
    daily_trend = trend_data.groupby(["Month_str","Production Date"]).agg(Weight=("Weight","sum"), Metres=("MTRS","sum")).reset_index().sort_values("Production Date")
    daily_trend["Day"] = daily_trend["Production Date"].dt.day
    fig_trend = go.Figure()
    month_colors = {prev_m.strftime("%B %Y"): "#94a3b8", sel_month.strftime("%B %Y"): "#d97706"}
    for mname, grp in daily_trend.groupby("Month_str"):
        fig_trend.add_trace(go.Scatter(x=grp["Day"], y=grp["Weight"], name=mname, mode="lines+markers",
            line=dict(color=month_colors.get(mname, "#d97706"), width=2.5), marker=dict(size=5)))
    apply_layout(fig_trend, "Daily Weight Trend — Current vs Previous Month", height=280)
    fig_trend.update_xaxes(title_text="Day of Month"); fig_trend.update_yaxes(title_text="Weight (kg)"); pc(fig_trend)
    cur_wt, prev_wt = cur_df["Weight"].sum(), prev_df["Weight"].sum()
    if prev_wt:
        d = (cur_wt - prev_wt) / prev_wt * 100
        if d > 5:
            insight_card(f"Production weight <strong>increased by {d:.1f}%</strong> vs {prev_m.strftime('%B %Y')}. Ensure machine and staffing capacity can sustain this.", kind="good")
        elif d < -5:
            insight_card(f"Production weight <strong>declined by {abs(d):.1f}%</strong> vs {prev_m.strftime('%B %Y')}. Investigate order pipeline, machine downtime, or seasonal demand shifts.", kind="risk")
        else:
            insight_card(f"Production weight is <strong>relatively stable</strong> ({d:+.1f}% vs {prev_m.strftime('%B %Y')}). Consistent performance.", kind="info")


# ═══════════════════════════════════════════════════════════
# ADAPTED SECTIONS  (chemical / shade now sub-form sourced)
# ═══════════════════════════════════════════════════════════
def render_chemical_consumption(data, chem):
    section_header("🧪", "Chemical Consumption & Cost", "Itemised chemical usage and spend")
    if chem is None or chem.empty:
        st.info("ℹ️ No chemical sub-form data found for the current selection."); return
    g = chem.groupby("Item").agg(Cost=("Cost","sum"), Qty=("Quantity_g","sum"),
        AvgRate=("Rate_per_Kg","mean"), Uses=("Cost","count")).reset_index().sort_values("Cost", ascending=False)
    total_weight = data["Weight"].sum()
    g["Per KG (g)"] = (g["Qty"] / total_weight).round(2) if total_weight else 0
    c1, c2 = st.columns([2, 3])
    with c1:
        rows = ""
        for i, (_, r) in enumerate(g.iterrows()):
            badge = ["🥇","🥈","🥉"][i] if i < 3 else f"#{i+1}"
            rows += f"<tr><td>{badge}</td><td>{r['Item']}</td><td>{fmt_cur(r['Cost'])}</td><td>{r['Qty']:,.0f}</td><td>₹{r['AvgRate']:.1f}</td></tr>"
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:360px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Rank</th><th>Chemical</th><th>Total Cost</th><th>Qty (g)</th><th>Avg Rate/Kg</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    with c2:
        fig_chem = go.Figure(go.Bar(x=g["Item"].head(15), y=g["Cost"].head(15),
            marker=dict(color=PALETTE[:15], line=dict(width=0)),
            text=[fmt_cur(v) for v in g["Cost"].head(15)], textposition="outside", textfont=dict(color="#374151", size=10)))
        apply_layout(fig_chem, "Top Chemicals by Total Cost", height=320, show_legend=False)
        fig_chem.update_xaxes(tickangle=-30, showgrid=False); pc(fig_chem)
    # ── Chemical distribution pie (by cost/amount share) ──
    chem_dist = chem.groupby("Item").agg(Uses=("Cost","count"), Cost=("Cost","sum"), Qty=("Quantity_g","sum")).reset_index().sort_values("Cost", ascending=False)
    top_chem_dist = chem_dist.head(10).copy()
    others_uses = chem_dist.iloc[10:]["Uses"].sum(); others_cost = chem_dist.iloc[10:]["Cost"].sum(); others_qty = chem_dist.iloc[10:]["Qty"].sum()
    if others_cost > 0:
        top_chem_dist = pd.concat([top_chem_dist, pd.DataFrame([{"Item":"Others","Uses":others_uses,"Cost":others_cost,"Qty":others_qty}])], ignore_index=True)
    top_chem_dist["Weight_kg"] = top_chem_dist["Qty"] / 1000
    # pre-format the extra hover fields as plain text — Pie traces don't reliably support
    # multi-column customdata[i] indexing in hovertemplate, so build the string in Python instead.
    hover_extra = [f"Uses: {int(u)}<br>Cost: {fmt_cur(c)}<br>Weight Consumed: {w:,.2f} kg"
                   for u, c, w in zip(top_chem_dist["Uses"], top_chem_dist["Cost"], top_chem_dist["Weight_kg"])]
    fig_chem_pie = go.Figure(go.Pie(labels=top_chem_dist["Item"], values=top_chem_dist["Cost"], hole=0.52,
        marker=dict(colors=PALETTE[:len(top_chem_dist)], line=dict(color="#ffffff", width=2)),
        textinfo="label+percent", textfont=dict(size=11, color="#374151"),
        customdata=hover_extra,
        hovertemplate="<b>%{label}</b><br>Share: %{percent}<br>%{customdata}<extra></extra>"))
    apply_layout(fig_chem_pie, "Chemical Distribution (by Cost Share)", height=320)
    pc(fig_chem_pie)
    # Quality × chemical cost heatmap
    if "QUALITY" in chem.columns:
        top_items = g["Item"].head(8).tolist()
        qc = chem[chem["Item"].isin(top_items)].groupby(["QUALITY","Item"])["Cost"].sum().reset_index()
        if not qc.empty:
            piv = qc.pivot(index="QUALITY", columns="Item", values="Cost").fillna(0)
            piv = piv.loc[piv.sum(axis=1).nlargest(15).index]
            fig_hm = go.Figure(go.Heatmap(z=piv.values, x=piv.columns.tolist(), y=piv.index.tolist(),
                colorscale=[[0,"#f9fafb"],[0.5,"#fef3c7"],[1,"#d97706"]],
                text=[[fmt_in(int(v)) for v in row] for row in piv.values], texttemplate="%{text}", textfont=dict(size=9),
                hovertemplate="Quality: %{y}<br>Chemical: %{x}<br>Cost: ₹%{z}<extra></extra>", showscale=True))
            apply_layout(fig_hm, "Top Qualities × Chemical Cost (₹)", height=max(300, len(piv)*28), show_legend=False)
            fig_hm.update_layout(margin=dict(l=100, r=10, t=40, b=60)); pc(fig_hm)
    top = g.iloc[0]
    insight_card(f"<strong>{top['Item']}</strong> is the highest-spend chemical ({fmt_cur(top['Cost'])}, avg ₹{top['AvgRate']:.1f}/kg). Prioritise rate negotiation here.", kind="info")


def render_shade_complexity(data, chem, dye):
    section_header("🎨", "Shade Complexity Analysis", "Cost intensity by shade — pricing signals")
    parts = []
    if chem is not None and not chem.empty and "SHADE" in chem.columns:
        parts.append(chem.groupby("SHADE")["Cost"].sum().rename("Chem Cost"))
    if dye is not None and not dye.empty and "SHADE" in dye.columns:
        parts.append(dye.groupby("SHADE")["Cost"].sum().rename("Dye Cost"))
    if not parts:
        st.info("ℹ️ No chemical/dye sub-form data for shade complexity."); return
    sc = pd.concat(parts, axis=1).fillna(0).reset_index()
    sc["Total Cost"] = sc.drop(columns=["SHADE"]).sum(axis=1)
    wt = data.groupby("SHADE")["Weight"].sum().rename("Weight")
    sc = sc.merge(wt, on="SHADE", how="left")
    sc["Cost/KG"] = (sc["Total Cost"] / sc["Weight"].replace(0, pd.NA)).round(2)
    sc = sc.sort_values("Cost/KG", ascending=False).head(12)
    c1, c2 = st.columns([3, 2])
    with c1:
        fig_sc = go.Figure(go.Bar(y=sc["SHADE"], x=sc["Cost/KG"], orientation="h",
            marker=dict(color=sc["Cost/KG"], colorscale=[[0,"#fef3c7"],[0.5,"#f59e0b"],[1,"#d97706"]], showscale=False, line=dict(width=0)),
            text=[f"₹{v:.2f}" for v in sc["Cost/KG"]], textposition="outside", textfont=dict(color="#374151", size=11, family="JetBrains Mono")))
        apply_layout(fig_sc, "Top Shades by Cost per KG", height=360, show_legend=False)
        fig_sc.update_yaxes(showgrid=False); pc(fig_sc)
    with c2:
        rows = "".join(f"<tr><td>{r['SHADE']}</td><td>{fmt_cur(r.get('Dye Cost',0))}</td><td>{fmt_cur(r.get('Chem Cost',0))}</td><td><strong>₹{r['Cost/KG']:.2f}</strong></td></tr>" for _, r in sc.iterrows())
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:360px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Shade</th><th>Dye Cost</th><th>Chem Cost</th><th>Cost/KG</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    if not sc.empty:
        insight_card(f"Shade <strong>{sc.iloc[0]['SHADE']}</strong> has the highest cost per kg (₹{sc.iloc[0]['Cost/KG']:.2f}) — consider a <strong>premium pricing surcharge</strong>.", kind="warn")


def render_business_insights(data, chem, dye, scope_label=""):
    section_header("💡", "Business Insights Panel", f"Auto-generated insights · {scope_label}")
    insights = []
    party = data.groupby("Party Name")["Weight"].sum(); total_wt = party.sum()
    for pname, wt in party.items():
        pct = wt / total_wt * 100 if total_wt else 0
        if pct > 40:
            insights.append(("risk","🔴", f"<strong>{pname}</strong> contributes <strong>{pct:.1f}%</strong> of production weight — <strong>critically high</strong> dependency risk."))
        elif pct > 30:
            insights.append(("warn","⚠️", f"<strong>{pname}</strong> contributes <strong>{pct:.1f}%</strong> of production. Diversify order intake."))
    if "M.No." in data.columns:
        mach_wt = data.groupby("M.No.")["Weight"].sum(); avg_mwt = mach_wt.mean()
        for mno, wt in mach_wt.items():
            if avg_mwt and wt < avg_mwt*0.6:
                insights.append(("warn","⚙️", f"Machine <strong>{mno}</strong> processed <strong>{(1-wt/avg_mwt)*100:.0f}% less</strong> than average. Check for downtime or underallocation."))
    small_pct = (data["Weight"] < 200).sum() / len(data) * 100 if len(data) else 0
    if small_pct > 30:
        insights.append(("risk","📦", f"Small lots (&lt;200 kg) account for <strong>{small_pct:.1f}%</strong> of all lots — increasing cost per kg."))
    elif small_pct > 15:
        insights.append(("warn","📦", f"Small lots represent <strong>{small_pct:.1f}%</strong> of total lots. Monitor — above 30% is costly."))
    if dye is not None and not dye.empty:
        ds = dye.groupby("SHADE")["Cost"].sum() if "SHADE" in dye.columns else pd.Series(dtype=float)
        if not ds.empty:
            insights.append(("info","🎨", f"Shade <strong>{ds.idxmax()}</strong> carries the highest total dye spend ({fmt_cur(ds.max())}) — verify pricing covers it."))
    if HAS_COST and data["Weight"].sum():
        ckg = data["Total Cost"].sum() / data["Weight"].sum()
        insights.append(("info","💰", f"Blended processing cost is <strong>₹{ckg:.2f}/kg</strong> across {fmt_in(len(data))} lots. Track this against your charge-out rate."))
    master_wt = data.groupby("MASTER NAME")["Weight"].sum()
    if not master_wt.empty:
        tm = master_wt.idxmax()
        insights.append(("good","👤", f"Master <strong>{tm}</strong> supervised the highest production weight (<strong>{fmt_in(int(master_wt[tm]))} kg</strong>). Recognise and retain."))
    working_days = data["Production Date"].nunique()
    total_days = (data["Production Date"].max() - data["Production Date"].min()).days + 1
    if total_days > 0:
        util = working_days / total_days * 100
        if util < 70:
            insights.append(("warn","📅", f"Factory operational for only <strong>{working_days} of {total_days} days</strong> ({util:.0f}% utilization). Review downtime causes."))
    qual_eff = data.groupby("QUALITY").agg(Weight=("Weight","sum"), Metres=("MTRS","sum")).reset_index()
    qual_eff = qual_eff[qual_eff["Weight"] > 0]
    qual_eff["ratio"] = qual_eff["Metres"] / qual_eff["Weight"]
    if not qual_eff.empty:
        low_q = qual_eff[qual_eff["ratio"] < qual_eff["ratio"].mean()*0.6]
        if not low_q.empty:
            insights.append(("info","📐", f"Qualities <strong>{', '.join(low_q['QUALITY'])}</strong> have unusually low MTRS/KG ratios — verify data accuracy or processing parameters."))
    if not insights:
        insights.append(("good","✅", "No major risk signals detected. Operations appear within normal parameters."))
    for kind, icon, text in insights:
        insight_card(text, kind=kind, icon=icon)


# ═══════════════════════════════════════════════════════════
# NEW COST SECTIONS
# ═══════════════════════════════════════════════════════════
def render_cost_overview(data, chem=None, dye=None):
    if not HAS_COST:
        st.info("ℹ️ Cost data not available yet — once Total Cost / Dye / Chemical costs flow in, this section activates."); return
    section_header("💰", "Cost Overview", "Total spend, unit economics and dye-vs-chemical split")
    tot_cost = data["Total Cost"].sum()
    dye_cost = data["Total Dye Cost"].sum()
    chem_cost = data["Total Chemical Cost"].sum()
    weight  = data["Weight"].sum(); metres = data["MTRS"].sum()
    ckg = tot_cost / weight if weight else 0
    cmtr = tot_cost / metres if metres else 0
    dye_share = dye_cost / (dye_cost + chem_cost) * 100 if (dye_cost + chem_cost) else 0
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("💰 Total Cost", fmt_cur(tot_cost))
    k2.metric("🧴 Dye Cost", fmt_cur(dye_cost))
    k3.metric("🧪 Chemical Cost", fmt_cur(chem_cost))
    k4.metric("⚖️ Cost / KG", f"₹{ckg:.2f}", "blended processing cost")
    k5.metric("📏 Cost / Metre", f"₹{cmtr:.2f}", "per running metre")
    k6.metric("🧴 Dye Share", f"{dye_share:.0f}%", f"vs {100-dye_share:.0f}% chemical")
    # with k4: cost_widget(f"₹{ckg:.2f}", "⚖️ Cost / KG", "blended processing cost")
    # with k5: cost_widget(f"₹{cmtr:.2f}", "📏 Cost / Metre", "per running metre")
    # with k6: cost_widget(f"{dye_share:.0f}%", "🧴 Dye Share", f"vs {100-dye_share:.0f}% chemical")
    c1, c2 = st.columns([2, 3])
    with c1:
        fig_split = go.Figure(go.Pie(labels=["Dye Cost","Chemical Cost"], values=[dye_cost, chem_cost], hole=0.58,
            marker=dict(colors=["#8b5cf6","#06b6d4"], line=dict(color="#fff", width=2)),
            textinfo="label+percent", textfont=dict(size=12, color="#374151")))
        apply_layout(fig_split, "Cost Split — Dye vs Chemical", height=300); pc(fig_split)
    with c2:
        if data["Production Date"].nunique() > 1:
            daily = data.groupby("Production Date").agg(Cost=("Total Cost","sum"), Weight=("Weight","sum")).reset_index().sort_values("Production Date")
            daily["Cost/KG"] = (daily["Cost"] / daily["Weight"].replace(0, pd.NA)).round(2)
            fig_ck = go.Figure(go.Scatter(x=daily["Production Date"], y=daily["Cost/KG"], mode="lines+markers",
                line=dict(color="#10b981", width=2.5), marker=dict(size=5), fill="tozeroy", fillcolor="rgba(16,185,129,0.08)"))
            avg_ck = (daily["Cost/KG"]).mean()
            fig_ck.add_hline(y=avg_ck, line_dash="dot", line_color="#059669", annotation_text=f"Avg ₹{avg_ck:.2f}", annotation_font_color="#059669")
            apply_layout(fig_ck, "Cost per KG — Daily Trend", height=300, show_legend=False)
            fig_ck.update_yaxes(title_text="₹ / kg"); pc(fig_ck)
        else:
            party_ck = data.groupby("Party Name").agg(Cost=("Total Cost","sum"), Weight=("Weight","sum")).reset_index()
            party_ck["Cost/KG"] = (party_ck["Cost"] / party_ck["Weight"].replace(0, pd.NA)).round(2)
            party_ck = party_ck.sort_values("Cost/KG", ascending=True)
            fig_pk = go.Figure(go.Bar(y=party_ck["Party Name"], x=party_ck["Cost/KG"], orientation="h",
                marker=dict(color="#10b981", line=dict(width=0)),
                text=[f"₹{v:.2f}" for v in party_ck["Cost/KG"]], textposition="outside", textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
            apply_layout(fig_pk, "Cost per KG by Party", height=300, show_legend=False)
            fig_pk.update_yaxes(showgrid=False); pc(fig_pk)
    # cost/kg by party + quality + shade
    c3, c4, c5 = st.columns(3)
    with c3:
        pk = data.groupby("Party Name").agg(Cost=("Total Cost","sum"), Weight=("Weight","sum")).reset_index()
        pk["Cost/KG"] = (pk["Cost"] / pk["Weight"].replace(0, pd.NA)).round(2)
        pk = pk.sort_values("Cost/KG", ascending=False)
        avg_pk = (data["Total Cost"].sum()/data["Weight"].sum()) if data["Weight"].sum() else 0
        colors = ["#ef4444" if v > avg_pk*1.15 else ("#10b981" if v < avg_pk*0.85 else "#f59e0b") for v in pk["Cost/KG"]]
        fig = go.Figure(go.Bar(x=pk["Party Name"], y=pk["Cost/KG"], marker=dict(color=colors, line=dict(width=0)),
            text=[f"₹{v:.1f}" for v in pk["Cost/KG"]], textposition="outside", textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        fig.add_hline(y=avg_pk, line_dash="dot", line_color="#6366f1", annotation_text=f"Avg ₹{avg_pk:.2f}", annotation_font_color="#6366f1")
        apply_layout(fig, "Cost/KG by Party (red = above average)", height=320, show_legend=False)
        fig.update_xaxes(tickangle=-30, showgrid=False); pc(fig)
    with c4:
        qk = data.groupby("QUALITY").agg(Cost=("Total Cost","sum"), Weight=("Weight","sum")).reset_index()
        qk["Cost/KG"] = (qk["Cost"] / qk["Weight"].replace(0, pd.NA)).round(2)
        qk = qk.sort_values("Cost/KG", ascending=False).head(12)
        fig = go.Figure(go.Bar(x=qk["QUALITY"], y=qk["Cost/KG"],
            marker=dict(color=list(range(len(qk))), colorscale="Tealgrn", showscale=False, line=dict(width=0)),
            text=[f"₹{v:.1f}" for v in qk["Cost/KG"]], textposition="outside", textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        apply_layout(fig, "Cost/KG by Quality", height=320, show_legend=False)
        fig.update_xaxes(tickangle=-30, showgrid=False); pc(fig)
    with c5:
        sk = data.groupby("SHADE").agg(Cost=("Total Cost","sum"), Weight=("Weight","sum")).reset_index()
        sk["Cost/KG"] = (sk["Cost"] / sk["Weight"].replace(0, pd.NA)).round(2)
        sk = sk.sort_values("Cost/KG", ascending=False).head(12)
        fig = go.Figure(go.Bar(x=sk["SHADE"], y=sk["Cost/KG"],
            marker=dict(color=list(range(len(sk))), colorscale="Purpor", showscale=False, line=dict(width=0)),
            text=[f"₹{v:.1f}" for v in sk["Cost/KG"]], textposition="outside", textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        apply_layout(fig, "Cost/KG by Shade", height=320, show_legend=False)
        fig.update_xaxes(tickangle=-30, showgrid=False); pc(fig)

    # ── Combined Chemical + Dye item-level cost distribution ──
    if (chem is not None and not chem.empty) or (dye is not None and not dye.empty):
        section_divider("🧪🧴 Combined Chemical + Dye Cost Distribution")
        combined_rows = []
        if chem is not None and not chem.empty:
            cg = chem.groupby("Item").agg(Cost=("Cost","sum"), Qty=("Quantity_g","sum"), Uses=("Cost","count")).reset_index()
            cg["Type"] = "Chemical"
            combined_rows.append(cg)
        if dye is not None and not dye.empty:
            dg = dye.groupby("Item").agg(Cost=("Cost","sum"), Qty=("Quantity_g","sum"), Uses=("Cost","count")).reset_index()
            dg["Type"] = "Dye"
            combined_rows.append(dg)
        comb = pd.concat(combined_rows, ignore_index=True)
        # disambiguate items that share the same name across chemical & dye
        comb["Label"] = comb["Item"] + " (" + comb["Type"].str[:4] + ")"
        comb = comb.sort_values("Cost", ascending=False).reset_index(drop=True)
        top_comb = comb.head(15).copy()
        others_comb = comb.iloc[15:]
        if not others_comb.empty and others_comb["Cost"].sum() > 0:
            top_comb = pd.concat([top_comb, pd.DataFrame([{
                "Item": "Others", "Cost": others_comb["Cost"].sum(), "Qty": others_comb["Qty"].sum(),
                "Uses": others_comb["Uses"].sum(), "Type": "Mixed", "Label": "Others"}])], ignore_index=True)
        top_comb["Weight_kg"] = top_comb["Qty"] / 1000
        hover_extra_comb = [f"Type: {t}<br>Uses: {int(u)}<br>Cost: {fmt_cur(c)}<br>Weight Consumed: {w:,.2f} kg"
                             for t, u, c, w in zip(top_comb["Type"], top_comb["Uses"], top_comb["Cost"], top_comb["Weight_kg"])]
        combined_palette = ["#06b6d4" if t == "Chemical" else ("#8b5cf6" if t == "Dye" else "#9ca3af") for t in top_comb["Type"]]
        fig_comb = go.Figure(go.Pie(labels=top_comb["Label"], values=top_comb["Cost"], hole=0.5,
            marker=dict(colors=combined_palette, line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=10, color="#374151"),
            customdata=hover_extra_comb,
            hovertemplate="<b>%{label}</b><br>Share: %{percent}<br>%{customdata}<extra></extra>"))
        apply_layout(fig_comb, "All Chemicals + Dyes — Combined Cost Share", height=420)
        pc(fig_comb)
        tot_chem_spend = comb.loc[comb["Type"]=="Chemical","Cost"].sum()
        tot_dye_spend  = comb.loc[comb["Type"]=="Dye","Cost"].sum()
        grand_total = tot_chem_spend + tot_dye_spend
        if grand_total:
            top_item = comb.iloc[0]
            insight_card(f"<strong>{top_item['Item']}</strong> ({top_item['Type']}) is the single biggest line-item across both chemicals and dyes combined — {top_item['Cost']/grand_total*100:.1f}% of total chemical+dye spend ({fmt_cur(top_item['Cost'])}).", kind="info")


def render_dye_cost(data, dye):
    section_header("🧴", "Dye Cost Analysis", "Itemised dye spend, rates and Pareto")
    if dye is None or dye.empty:
        st.info("ℹ️ No dye sub-form data found for the current selection."); return
    g = dye.groupby("Item").agg(Cost=("Cost","sum"), Qty=("Quantity_g","sum"),
        AvgRate=("Rate_per_Kg","mean"), Uses=("Cost","count")).reset_index().sort_values("Cost", ascending=False).reset_index(drop=True)
    g["Share %"] = (g["Cost"] / g["Cost"].sum() * 100).round(1)
    g["Cumul %"] = g["Share %"].cumsum().round(1)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("🧴 Distinct Dyes", len(g))
    k2.metric("💰 Total Dye Spend", fmt_cur(g["Cost"].sum()))
    k3.metric("⚖️ Total Dye Qty", f"{g['Qty'].sum():,.0f} g")
    n80 = int((g["Cumul %"] <= 80).sum()) + 1
    k4.metric("🎯 Dyes = 80% spend", n80)
    c1, c2 = st.columns([3, 2])
    with c1:
        bar_colors = ["#ef4444" if c>80 else ("#f59e0b" if c>50 else "#8b5cf6") for c in g["Cumul %"]]
        fig = go.Figure()
        fig.add_trace(go.Bar(x=g["Item"], y=g["Cost"], name="Dye Cost", marker=dict(color=bar_colors, line=dict(width=0)),
            text=[fmt_cur(v) for v in g["Cost"]], textposition="outside", textfont=dict(color="#374151", size=9, family="JetBrains Mono"), yaxis="y1"))
        fig.add_trace(go.Scatter(x=g["Item"], y=g["Cumul %"], name="Cumulative %", mode="lines+markers",
            line=dict(color="#6366f1", width=2.5), marker=dict(size=6), yaxis="y2"))
        fig.add_hline(y=80, line_dash="dot", line_color="#ef4444", yref="y2", annotation_text="80%", annotation_font_color="#ef4444")
        fig.update_layout(**{k:v for k,v in PLOTLY_LAYOUT.items() if k not in ("yaxis","legend")},
            title=dict(text="Dye Spend Pareto", font=dict(size=14, color="#111827"), x=0), height=360,
            yaxis=dict(title="Cost (₹)", gridcolor="#f0f0f0"),
            yaxis2=dict(title="Cumul %", overlaying="y", side="right", range=[0,110], showgrid=False, ticksuffix="%"),
            legend=dict(orientation="h", x=0, y=1.12))
        fig.update_xaxes(tickangle=-30, showgrid=False); pc(fig)
    with c2:
        rows = ""
        for i, r in g.iterrows():
            badge = ["🥇","🥈","🥉"][i] if i < 3 else f"#{i+1}"
            qty_kg = r["Qty"] / 1000
            rows += f"<tr><td>{badge}</td><td>{r['Item']}</td><td>{qty_kg:,.2f} kg</td><td>{fmt_cur(r['Cost'])}</td><td>₹{r['AvgRate']:.1f}</td><td>{r['Share %']:.1f}%</td></tr>"
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:360px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Rank</th><th>Dye</th><th>Qty (kg)</th><th>Cost</th><th>Avg Rate/Kg</th><th>Share</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    
    # ── Dye distribution pie (by cost/amount share), mirrors Chemical Distribution ──
    top_dye_dist = g.head(10).copy()
    others = g.iloc[10:]
    if not others.empty and others["Cost"].sum() > 0:
        top_dye_dist = pd.concat([top_dye_dist, pd.DataFrame([{
            "Item": "Others", "Cost": others["Cost"].sum(), "Qty": others["Qty"].sum(),
            "AvgRate": others["AvgRate"].mean(), "Uses": others["Uses"].sum()}])], ignore_index=True)
    top_dye_dist["Weight_kg"] = top_dye_dist["Qty"] / 1000
    hover_extra_dye = [f"Uses: {int(u)}<br>Cost: {fmt_cur(c)}<br>Weight Consumed: {w:,.2f} kg"
                        for u, c, w in zip(top_dye_dist["Uses"], top_dye_dist["Cost"], top_dye_dist["Weight_kg"])]
    fig_dye_pie = go.Figure(go.Pie(labels=top_dye_dist["Item"], values=top_dye_dist["Cost"], hole=0.52,
        marker=dict(colors=PALETTE[:len(top_dye_dist)], line=dict(color="#ffffff", width=2)),
        textinfo="label+percent", textfont=dict(size=11, color="#374151"),
        customdata=hover_extra_dye,
        hovertemplate="<b>%{label}</b><br>Share: %{percent}<br>%{customdata}<extra></extra>"))
    apply_layout(fig_dye_pie, "Dye Distribution (by Cost Share)", height=320)
    pc(fig_dye_pie)
    # dye usage by shade
    # if "SHADE" in dye.columns:
    #     top_dyes = g["Item"].head(8).tolist()
    #     ds = dye[dye["Item"].isin(top_dyes)].groupby(["SHADE","Item"])["Cost"].sum().reset_index()
    #     if not ds.empty:
    #         piv = ds.pivot(index="SHADE", columns="Item", values="Cost").fillna(0)
    #         piv = piv.loc[piv.sum(axis=1).nlargest(15).index]
    #         fig_hm = go.Figure(go.Heatmap(z=piv.values, x=piv.columns.tolist(), y=piv.index.tolist(),
    #             colorscale=[[0,"#faf5ff"],[0.5,"#c4b5fd"],[1,"#7c3aed"]],
    #             text=[[fmt_in(int(v)) for v in row] for row in piv.values], texttemplate="%{text}", textfont=dict(size=9),
    #             hovertemplate="Shade: %{y}<br>Dye: %{x}<br>Cost: ₹%{z}<extra></extra>", showscale=True))
    #         apply_layout(fig_hm, "Top Shades × Dye Cost (₹)", height=max(300, len(piv)*28), show_legend=False)
    #         fig_hm.update_layout(margin=dict(l=100, r=10, t=40, b=60)); pc(fig_hm)
    top = g.iloc[0]
    insight_card(f"<strong>{top['Item']}</strong> drives {top['Share %']:.1f}% of dye spend ({fmt_cur(top['Cost'])}). A small rate cut here moves the total — prioritise this supplier negotiation.", kind="info")


def render_recipe_consistency(data):
    section_header("🧬", "Recipe Consistency & Waste Signals", "Cost-per-kg variation within the same shade × quality")
    if not HAS_COST:
        st.info("ℹ️ Needs cost data — activates once Total Cost flows in."); return
    d = data[data["Weight"] > 0].copy()
    d["Cost/KG"] = d["Total Cost"] / d["Weight"]
    grp = d.groupby(["SHADE","QUALITY"]).agg(Lots=("Cost/KG","count"), Avg=("Cost/KG","mean"),
        Std=("Cost/KG","std"), Min=("Cost/KG","min"), Max=("Cost/KG","max")).reset_index()
    grp = grp[grp["Lots"] >= 2].copy()
    if grp.empty:
        st.info("ℹ️ Not enough repeated shade × quality combinations in this selection to assess consistency."); return
    grp["CV %"] = (grp["Std"] / grp["Avg"] * 100).round(1)
    grp = grp.sort_values("CV %", ascending=False)
    high = grp[grp["CV %"] > 25]
    k1, k2, k3 = st.columns(3)
    k1.metric("🔁 Repeated combos", len(grp))
    k2.metric("⚠️ High variance (>25%)", len(high))
    k3.metric("📊 Avg variation", f"{grp['CV %'].mean():.1f}%")
    rows = ""
    for _, r in grp.head(20).iterrows():
        flag = "🔴" if r["CV %"] > 25 else ("🟡" if r["CV %"] > 12 else "🟢")
        rows += (f"<tr><td>{r['SHADE']}</td><td>{r['QUALITY']}</td><td>{int(r['Lots'])}</td>"
                 f"<td>₹{r['Avg']:.2f}</td><td>₹{r['Min']:.2f}</td><td>₹{r['Max']:.2f}</td><td>{flag} {r['CV %']:.1f}%</td></tr>")
    st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:380px;overflow-y:auto;"><table class="leaderboard-table"><thead><tr><th>Shade</th><th>Quality</th><th>Lots</th><th>Avg ₹/kg</th><th>Min</th><th>Max</th><th>Variation (CV)</th></tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)
    if not high.empty:
        worst = high.iloc[0]
        insight_card(f"<strong>{worst['SHADE']} / {worst['QUALITY']}</strong> swings from ₹{worst['Min']:.2f} to ₹{worst['Max']:.2f} per kg ({worst['CV %']:.0f}% variation) across {int(worst['Lots'])} lots. Same recipe should cost the same — high spread points to <strong>over-dosing, weighing errors, or inconsistent process</strong>. Standardise the recipe here first.", kind="risk")
    else:
        insight_card("Cost per kg is consistent within repeated shade × quality combos — recipes look well controlled.", kind="good")


def render_business_type(data):
    if "Business Type" not in data.columns or data["Business Type"].nunique() <= 1:
        st.info("ℹ️ Only one business type in the current selection — nothing to compare."); return
    section_header("🏷️", "Business Type Breakdown", "Volume and cost split by business type")
    agg = dict(Weight=("Weight","sum"), Metres=("MTRS","sum"), Lots=("MTRS","count"))
    if HAS_COST: agg["Cost"] = ("Total Cost","sum")
    bt = data.groupby("Business Type").agg(**agg).reset_index().sort_values("Weight", ascending=False)
    if HAS_COST:
        bt["Cost/KG"] = (bt["Cost"] / bt["Weight"].replace(0, pd.NA)).round(2)
    c1, c2 = st.columns(2)
    with c1:
        fig = go.Figure(go.Pie(labels=bt["Business Type"], values=bt["Weight"], hole=0.55,
            marker=dict(colors=PALETTE[:len(bt)], line=dict(color="#fff", width=2)),
            textinfo="label+percent", textfont=dict(size=12, color="#374151")))
        apply_layout(fig, "Weight Share by Business Type", height=300); pc(fig)
    with c2:
        ckg_h = "<th>Cost/KG</th>" if HAS_COST else ""
        rows = ""
        for _, r in bt.iterrows():
            ckg_c = (f"<td>₹{r['Cost/KG']:.2f}</td>" if HAS_COST and pd.notna(r['Cost/KG']) else ("<td>—</td>" if HAS_COST else ""))
            cost_c = f"{fmt_cur(r['Cost'])}" if HAS_COST else "—"
            rows += f"<tr><td>{r['Business Type']}</td><td>{fmt_in(r['Weight'])}</td><td>{int(r['Lots'])}</td><td>{cost_c}</td>{ckg_c}</tr>"
        st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;"><table class="leaderboard-table"><thead><tr><th>Business Type</th><th>Weight (kg)</th><th>Lots</th><th>Total Cost</th>{ckg_h}</tr></thead><tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)


def render_cost_flag_table(data):
    """Full lot-wise flag table — Airmesh / Towel / Thin Quality only.
    < 8 → no color, 8 to <10 → yellow, >= 10 → red on the Total Cost Amount cell only.
    Lycra is excluded (rule pending)."""
    section_header("🚦", "Cost Amount Flags", "Lot-wise Total Cost Amount check — Airmesh, Towel & Thin Quality")
    if "Total Cost Amount" not in data.columns or data["Total Cost Amount"].sum() == 0:
        st.info("ℹ️ Total_Cost_Amount field not available yet for this selection."); return
    target_types = ["Airmesh", "Towel", "Thin Quality"]
    d = data[data["Business Type"].isin(target_types)].copy()
    if d.empty:
        st.info("ℹ️ No Airmesh / Towel / Thin Quality lots found in this selection."); return

    def _flag(v):
        if v >= 10:
            return "🔴", "background:#fee2e2;color:#b91c1c;font-weight:700;"
        elif v >= 8:
            return "🟡", "background:#fef9c3;color:#92400e;font-weight:700;"
        return "—", ""

    d = d.sort_values(["Business Type", "Production Date"])

    # share % — each lot's weight as a % of the total weight of this flagged table
    total_flag_weight = d["Weight"].sum()
    d["Share %"] = (d["Weight"] / total_flag_weight * 100).round(2) if total_flag_weight else 0

    # same column set as the Day-view Production Sheet, plus Share % and Total Cost Amount at the end
    cost_cols = [c for c in ["Total Dye Cost", "Total Chemical Cost", "Total Cost"] if c in d.columns]
    display_cols = (["LOT NO.", "Party Name", "QUALITY", "SHADE", "SIZE", "M.No.", "MTRS", "Weight"]
                     + cost_cols + ["Business Type", "MASTER NAME"])
    display_cols = [c for c in display_cols if c in d.columns]
    money_cols = {"Total Dye Cost", "Total Chemical Cost", "Total Cost"}
    num_cols = {"MTRS", "Weight"}

    headers_html = "".join(f"<th>{c}</th>" for c in display_cols) + "<th>Share %</th><th>Total Cost Amount</th>"
    rows = ""
    for _, r in d.iterrows():
        cells = ""
        for col in display_cols:
            if col in num_cols:
                cells += f"<td>{fmt_in(r[col])}</td>"
            elif col in money_cols:
                cells += f"<td>{fmt_cur(r[col])}</td>"
            else:
                cells += f"<td>{r[col]}</td>"
        cells += f"<td>{r['Share %']:.2f}%</td>"
        val = r["Total Cost Amount"]
        badge, style = _flag(val)
        cells += f"<td style='{style}'>{val:.2f} {badge}</td>"
        rows += f"<tr>{cells}</tr>"
    st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;max-height:460px;overflow-y:auto;">
      <table class="leaderboard-table"><thead><tr>{headers_html}</tr></thead>
      <tbody>{rows}</tbody></table></div>""", unsafe_allow_html=True)

    n_red = int((d["Total Cost Amount"] >= 10).sum())
    n_yellow = int(((d["Total Cost Amount"] >= 8) & (d["Total Cost Amount"] < 10)).sum())
    n_ok = len(d) - n_red - n_yellow
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("🔴 Red (≥10)", n_red)
    k2.metric("🟡 Yellow (8–9.99)", n_yellow)
    k3.metric("⚪ No Flag (<8)", n_ok)
    k4.metric("🧵 Lots Checked", len(d))
    if n_red > 0:
        insight_card(f"<strong>{n_red} lot(s)</strong> among Airmesh / Towel / Thin Quality have a Total Cost Amount of <strong>₹10 or more</strong> — review pricing / recipe for these immediately.", kind="risk")
    elif n_yellow > 0:
        insight_card(f"<strong>{n_yellow} lot(s)</strong> are in the caution zone (₹8–9.99). Keep an eye on these before they cross ₹10.", kind="warn")
    else:
        insight_card("All checked lots are under ₹8 — no cost flags raised.", kind="good")


def render_cost_block(scope_df, scope_chem, scope_dye, scope_label=""):
    """The whole 💰 cost section, reused by day & month views."""
    section_divider("💰 Cost & Profitability Analysis")
    cost_tabs = st.tabs(["💰 Overview", "🧴 Dye Costs", "🧬 Recipe Consistency",
                         "🏷️ Business Type", "🚦 Cost Flags"])
    with cost_tabs[0]: render_cost_overview(scope_df, scope_chem, scope_dye)
    with cost_tabs[1]: render_dye_cost(scope_df, scope_dye)
    with cost_tabs[2]: render_recipe_consistency(scope_df)
    with cost_tabs[3]: render_business_type(scope_df)
    with cost_tabs[4]: render_cost_flag_table(scope_df)


def render_raw_data(view_df):
    """Raw data / Excel-mode expander, reused by both day & month views at their
    respective insertion points."""
    with st.expander("🗃️ View Raw Data — Excel Mode"):
        st.markdown(f"**{len(view_df):,} rows** after filters")
        display_df = view_df.copy()
        display_df["Production Date"] = display_df["Production Date"].dt.strftime("%d-%b-%Y")
        drop_helpers = [c for c in ["_id","Month","Month_str"] if c in display_df.columns]
        display_df = display_df.drop(columns=drop_helpers)

        # ── reorder columns to match the Zoho report exactly ──
        # maps the dashboard's internal column name → Zoho report header, in report order.
        zoho_order = [
            ("Production Date", "Production Date"),
            ("Party Name",      "Party Name"),
            ("QUALITY",         "Quality"),
            ("SIZE",            "Size"),
            ("SHADE",           "Shade"),
            ("M.No.",           "M.No."),
            ("MTRS",            "Mtrs"),
            ("Weight",          "Weight"),
            ("LOT NO.",         "Lot No."),
            ("MASTER NAME",     "Masrer Name"),
            ("Business Type",   "Business Type"),
            ("Total Cost",          "Total Cost"),
            ("Total Chemical Cost", "Total Chemical Cost"),
            ("Total Dye Cost",      "Total Dye Cost"),
            ("Total Chemical %",    "Total Chemical Percentage"),
            ("Total Dye %",         "Total Dye Percentage"),
            ("Total Cost Amount",   "Total_Cost_Amount"),
        ]
        ordered_internal = [src for src, _ in zoho_order if src in display_df.columns]
        rename_to_zoho   = {src: dst for src, dst in zoho_order if src in display_df.columns}
        display_df = display_df[ordered_internal].rename(columns=rename_to_zoho)
        col_search, col_download = st.columns([3, 1])
        with col_search:
            search = st.text_input("🔍 Search", placeholder="Type to filter any column...", label_visibility="collapsed")
        with col_download:
            csv = display_df.to_csv(index=False).encode("utf-8")
            st.download_button("⬇️ Download CSV", csv, "dyeing_data.csv", "text/csv", use_container_width=True)
        if search:
            mask = display_df.apply(lambda col: col.astype(str).str.contains(search, case=False, na=False)).any(axis=1)
            display_df = display_df[mask]
        st.markdown(f"<div style='color:#6b7280;font-size:11px;margin-bottom:6px;'>Showing <b>{len(display_df):,}</b> rows · MTRS: <b style='color:#d97706'>{fmt_in(display_df['Mtrs'].sum())}</b> · Weight: <b style='color:#3b82f6'>{fmt_in(display_df['Weight'].sum())}</b></div>", unsafe_allow_html=True)
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=400)
        agg1, agg2, agg3, agg4 = st.columns(4)
        agg1.metric("Sum MTRS", fmt_in(display_df['Mtrs'].sum()))
        agg2.metric("Avg MTRS", fmt_in(int(display_df['Mtrs'].mean())) if len(display_df) else "0")
        agg3.metric("Sum Weight", fmt_in(display_df['Weight'].sum()))
        agg4.metric("Avg Weight", fmt_in(int(display_df['Weight'].mean())) if len(display_df) else "0")


# ═══════════════════════════════════════════════════════════
# SOFTFLOW-STYLE PRODUCTION SHEET  (NEW — additive only, Day-Wise view only)
# Grouped by M.No., matching the handwritten paper register layout.
# Daily = selected date's numbers (respects top filters).
# Up to Date = true all-time cumulative from the very first record
# through the selected date (uses the full unfiltered "raw" dataset).
# ═══════════════════════════════════════════════════════════
def render_party_ledger_report(scope_df, scope_chem, scope_dye, date_from, date_to):
    """Challan-style register, matching the paper 'Production Sheet' layout the
    client uses today. Field mapping (client-confirmed):
        Date    = Production Date        Customer = Party Name
        Product = QUALITY                Colour   = SHADE
        G.Qty   = Weight
    Each lot is followed by its itemised chemical + dye lines (name, qty in kg,
    corrected rate, corrected amount — using the SCD-2 rate-correction pass) and
    a subtotal row, exactly like the physical register. Amount is a single
    combined column (per item, and Sub Total per lot); the per-kg rate is still
    broken out into Chem ₹/Kg / Dye ₹/Kg / Total ₹/Kg on the Sub Total row."""
    section_header("🧾", "Party Ledger / Challan Report",
                    f"From {date_from.strftime('%d/%m/%Y')} To {date_to.strftime('%d/%m/%Y')} "
                    f"&nbsp;·&nbsp; filtered by Chemical/Dye Date")

    if scope_df.empty:
        st.info("ℹ️ No lots in the selected date range.")
        return

    # combine corrected chemical + dye line-items, keyed by parent lot id, tagged by Type
    item_parts = []
    if scope_chem is not None and not scope_chem.empty:
        c = scope_chem[["_parent", "Item", "Quantity_g", "Rate_per_Kg", "Cost"]].copy()
        c["Type"] = "Chemical"
        item_parts.append(c)
    if scope_dye is not None and not scope_dye.empty:
        d = scope_dye[["_parent", "Item", "Quantity_g", "Rate_per_Kg", "Cost"]].copy()
        d["Type"] = "Dye"
        item_parts.append(d)
    items = pd.concat(item_parts, ignore_index=True) if item_parts else pd.DataFrame(
        columns=["_parent", "Item", "Quantity_g", "Rate_per_Kg", "Cost", "Type"])

    lots = scope_df.sort_values("Recipe Date").reset_index(drop=True)
    rows_html = ""
    grand_gqty = grand_chem = grand_dye = grand_amount = 0.0

    for i, r in lots.iterrows():
        gqty = r["Weight"]
        grand_gqty += gqty

        rows_html += (f"<tr>"
            f"<td>{i+1}</td>"
            f"<td>{r['Recipe Date'].strftime('%d-%m-%y')}</td>"
            f"<td style='text-align:left;'>{r['Party Name']}</td>"
            f"<td>{r.get('LOT NO.','')}</td>"
            f"<td style='text-align:left;'>{r['QUALITY']}</td>"
            f"<td style='text-align:left;'>{r['SHADE']}</td>"
            f"<td>{fmt_in(gqty)}</td>"
            f"<td colspan='6'></td></tr>")

        lot_all = items[items["_parent"] == r["_id"]]
        dye_items  = lot_all[lot_all["Type"] == "Dye"].sort_values("Cost", ascending=False)
        chem_items = lot_all[lot_all["Type"] == "Chemical"].sort_values("Cost", ascending=False)

        lot_chem = lot_dye = 0.0

        for _, it in dye_items.iterrows():
            qty_kg = it["Quantity_g"] / 1000.0
            lot_dye += it["Cost"]
            rows_html += (f"<tr style='color:#6b7280;'>"
                f"<td></td><td></td><td></td><td></td><td></td>"
                f"<td style='text-align:left;'>{it['Item']}</td><td></td>"
                f"<td>{qty_kg:.2f}</td><td>₹{it['Rate_per_Kg']:.2f}</td>"
                f"<td>{fmt_cur(it['Cost'])}</td>"
                f"<td></td><td></td><td></td></tr>")

        # thin divider between the Dye block and Chemical block (only when both exist)
        if not dye_items.empty and not chem_items.empty:
            rows_html += "<tr><td colspan='13' style='background:#cbd5e1;padding:1px;border:none;'></td></tr>"

        for _, it in chem_items.iterrows():
            qty_kg = it["Quantity_g"] / 1000.0
            lot_chem += it["Cost"]
            rows_html += (f"<tr style='color:#6b7280;'>"
                f"<td></td><td></td><td></td><td></td><td></td>"
                f"<td style='text-align:left;'>{it['Item']}</td><td></td>"
                f"<td>{qty_kg:.2f}</td><td>₹{it['Rate_per_Kg']:.2f}</td>"
                f"<td>{fmt_cur(it['Cost'])}</td>"
                f"<td></td><td></td><td></td></tr>")

        lot_amount = lot_chem + lot_dye
        grand_chem += lot_chem; grand_dye += lot_dye; grand_amount += lot_amount
        chem_per_kg  = (lot_chem  / gqty) if gqty else 0
        dye_per_kg   = (lot_dye   / gqty) if gqty else 0
        total_per_kg = (lot_amount / gqty) if gqty else 0
        # Dedicated classes (.prod-sheet-total td.tpk-…) — higher CSS specificity
        # than the shared ".prod-sheet-total td" navy rule, so they always win,
        # regardless of any inline-vs-stylesheet !important ordering quirks.
        tpk_class = total_per_kg_class(total_per_kg)
        rows_html += (f"<tr class='prod-sheet-total'>"
            f"<td colspan='6'><b>Sub Total {r.get('LOT NO.','')}</b></td>"
            f"<td><b>{fmt_in(gqty)}</b></td><td></td><td></td>"
            f"<td><b>{fmt_cur(lot_amount)}</b></td>"
            f"<td><b>{chem_per_kg:.2f}</b></td>"
            f"<td><b>{dye_per_kg:.2f}</b></td>"
            f"<td class='{tpk_class}'><b>{total_per_kg:.2f}</b></td></tr>")

    table_only_html = (
        "<table class='prod-sheet-table'>"
        "<thead><tr><th>#</th><th>Date</th><th>Customer</th><th>Lot No</th><th>Product</th>"
        "<th>Colour / Item</th><th>G.Qty</th><th>Qty (kg)</th><th>Rate</th><th>Amount</th>"
        "<th>Chem ₹/Kg</th><th>Dye ₹/Kg</th><th>Total ₹/Kg</th></tr></thead>"
        f"<tbody>{rows_html}</tbody></table>"
    )

    # ── PDF button at the TOP of the report ──
    # Printed via a separate bare tab (open_print_window), not the live
    # dashboard — see that function's docstring for why (Out-of-Memory fix).
    print_title = f"Party Ledger {date_from.strftime('%d-%m-%Y')} to {date_to.strftime('%d-%m-%Y')}"
    print_body = (
        f"<h2>Party Ledger / Challan Report</h2>"
        f"<div class='sub'>From {date_from.strftime('%d/%m/%Y')} To {date_to.strftime('%d/%m/%Y')} "
        f"&nbsp;·&nbsp; {len(lots)} lots &nbsp;·&nbsp; Total G.Qty {fmt_in(int(grand_gqty))} kg "
        f"&nbsp;·&nbsp; Total Amount {fmt_cur(grand_amount)}</div>"
        f"{table_only_html}"
    )
    pb1, pb2, pb3 = st.columns([2, 2, 4])
    with pb1:
        open_print_window(print_body, title=print_title, label="🖨️ Download Party Ledger as PDF")
    with pb2:
        excel_bytes = build_ledger_excel(lots, items, grand_gqty, grand_chem, grand_dye,
                                          grand_amount, date_from, date_to)
        st.download_button(
            "⬇️ Download as Excel", data=excel_bytes,
            file_name=f"party_ledger_{date_from:%Y%m%d}_{date_to:%Y%m%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True)
    if len(lots) > 400:
        st.caption("⚠️ Large date range — if the PDF still fails to generate, "
                    "narrow the date range and export in smaller batches.")

    st.markdown("""<div style="font-size:12px;color:#6b7280;margin-bottom:10px;">
      <b>Total ₹/Kg:</b>
      <span style="background:#fde68a;color:#92400e;border-radius:4px;padding:1px 8px;margin:0 4px;">&gt; 7</span>
      <span style="background:#fecaca;color:#b91c1c;border-radius:4px;padding:1px 8px;margin:0 4px;">&gt; 10</span>
      </div>""", unsafe_allow_html=True)

    st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;margin-bottom:16px;">
      {table_only_html}</div>""", unsafe_allow_html=True)

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("🧵 Lots", len(lots))
    k2.metric("⚖️ Total G.Qty (kg)", fmt_in(int(grand_gqty)))
    k3.metric("🧪 Total Chemical Amount", fmt_cur(grand_chem))
    k4.metric("🧴 Total Dye Amount", fmt_cur(grand_dye))
    k5.metric("💰 Total Amount", fmt_cur(grand_amount))



def render_softflow_sheet(day_df, raw_all, sel_day):
    section_divider("🧵 Softflow Production Sheet")

    if "M.No." not in day_df.columns:
        st.info("ℹ️ Machine Number (M.No.) column not found in data.")
        return

    display_cols = ["Party Name", "QUALITY", "SHADE", "SIZE", "MTRS", "Weight", "LOT NO."]
    display_cols = [c for c in display_cols if c in day_df.columns]

    # keep only machines that actually have lots today (paper sheet skips blanks)
    machines = [m for m in day_df["M.No."].unique() if not day_df[day_df["M.No."] == m].empty]
    def _mkey(m):
        try:
            return (0, float(m))
        except Exception:
            return (1, str(m))
    machines = sorted(machines, key=_mkey)

    rows_html = ""
    for m in machines:
        grp = day_df[day_df["M.No."] == m][display_cols].reset_index(drop=True)
        for i, r in grp.iterrows():
            mno_cell = f"<td rowspan='{len(grp)}' style='background:#f8faff;font-weight:700;color:#1e3a5f;vertical-align:middle;'>{m}</td>" if i == 0 else ""
            cells = ""
            for col in display_cols:
                if col in ("MTRS", "Weight"):
                    cells += f"<td><b>{fmt_in(r[col])}</b></td>"
                else:
                    cells += f"<td>{r[col]}</td>"
            rows_html += f"<tr>{mno_cell}{cells}</tr>"
        rows_html += f"<tr><td colspan='{len(display_cols)+1}' style='background:#1e3a5f;padding:2px;'></td></tr>"

    headers_html = "<th>M.No.</th>" + "".join(f"<th>{c}</th>" for c in display_cols)
    st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;margin-bottom:16px;">
      <table class="prod-sheet-table"><thead><tr>{headers_html}</tr></thead>
      <tbody>{rows_html}</tbody></table></div>""", unsafe_allow_html=True)

    # ── Daily vs Up-to-Date strip ──
    daily_metres = day_df["MTRS"].sum()
    daily_weight = day_df["Weight"].sum()
    daily_lots   = len(day_df)

    cum_df = raw_all[raw_all["Production Date"].dt.date <= sel_day]
    cum_metres = cum_df["MTRS"].sum()
    cum_weight = cum_df["Weight"].sum()
    cum_lots   = len(cum_df)

    strip_rows = [
        ("📏 Meters", fmt_in(int(daily_metres)), fmt_in(int(cum_metres))),
        ("⚖️ Weight (kg)", fmt_in(int(daily_weight)), fmt_in(int(cum_weight))),
        ("🧵 Lots", fmt_in(int(daily_lots)), fmt_in(int(cum_lots))),
    ]
    cols = st.columns(3)
    for col, (label, daily_val, cum_val) in zip(cols, strip_rows):
        col.markdown(f"""<div class="mom-card">
          <div class="lbl">{label}</div>
          <div class="val">{daily_val}</div>
          <div style="font-size:11px;color:#9ca3af;margin-top:4px;">Daily</div>
          <div class="val" style="font-size:1.15rem;margin-top:10px;">{cum_val}</div>
          <div style="font-size:11px;color:#9ca3af;margin-top:4px;">Up to Date (all-time cumulative)</div>
        </div>""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════
# DAY WISE VIEW
# ═══════════════════════════════════════════════════════════
if current_view == "day":
    available_days = sorted(df["Production Date"].dt.date.unique(), reverse=True)
    sel_day = st.selectbox("📅 Select Date", available_days,
        format_func=lambda d: d.strftime("%d %B %Y — %A"), label_visibility="visible")
    day_df = df[df["Production Date"].dt.date == sel_day]
    if day_df.empty:
        st.warning("No data for this date."); st.stop()
    day_chem = subset_sub(day_df, df_chem)
    day_dye  = subset_sub(day_df, df_dye)

    master_today = day_df["MASTER NAME"].value_counts().idxmax()
    cost_strip = f" &nbsp;·&nbsp; Cost: {fmt_cur(day_df['Total Cost'].sum())}" if HAS_COST else ""
    st.markdown(f"""<div class="day-header"><div>
        <div style="font-size:1.1rem;font-weight:800;letter-spacing:-.3px;">📋 Production Sheet — {sel_day.strftime('%d %B %Y')}</div>
        <div style="font-size:.82rem;opacity:.8;margin-top:4px;">Master: {master_today} &nbsp;·&nbsp; {sel_day.strftime('%A')}</div></div>
      <div style="text-align:right;font-size:.82rem;opacity:.7;">Lots: {len(day_df)} &nbsp;·&nbsp; Metres: {fmt_in(day_df['MTRS'].sum())} &nbsp;·&nbsp; Weight: {fmt_in(day_df['Weight'].sum())} kg{cost_strip}</div>
    </div>""", unsafe_allow_html=True)

    render_executive_snapshot(day_df, full=df, label=sel_day.strftime("%d %B %Y"))

    st.divider()
    # st.markdown("#### 📋 Lot-wise Production Sheet")
    # cost_cols = [c for c in ["Total Dye Cost","Total Chemical Cost","Total Cost"] if c in day_df.columns and HAS_COST]
    # display_cols = ["LOT NO.","Party Name","QUALITY","SHADE","SIZE","M.No.","MTRS","Weight"] + cost_cols + ["Business Type","MASTER NAME"]
    # display_cols = [c for c in display_cols if c in day_df.columns]
    # sheet_df = day_df[display_cols].copy().reset_index(drop=True); sheet_df.index = sheet_df.index + 1
    # headers_html = "".join(f"<th>{c}</th>" for c in display_cols)
    # money_cols = set(["Total Dye Cost","Total Chemical Cost","Total Cost"])
    # rows_html_sheet = ""
    # for i, row in sheet_df.iterrows():
    #     cells = ""
    #     for col in display_cols:
    #         if col in ["MTRS","Weight"]:
    #             cells += f"<td><b>{fmt_in(row[col])}</b></td>"
    #         elif col in money_cols:
    #             cells += f"<td>{fmt_cur(row[col])}</td>"
    #         else:
    #             cells += f"<td>{row[col]}</td>"
    #     rows_html_sheet += f"<tr><td><b>{i}</b></td>{cells}</tr>"
    # total_cells = ""
    # for col in display_cols:
    #     if col in ["MTRS","Weight"]:
    #         total_cells += f"<td><b>{fmt_in(day_df[col].sum())}</b></td>"
    #     elif col in money_cols:
    #         total_cells += f"<td><b>{fmt_cur(day_df[col].sum())}</b></td>"
    #     elif col == "LOT NO.":
    #         total_cells += "<td><b>TOTAL</b></td>"
    #     else:
    #         total_cells += "<td>—</td>"
    # st.markdown(f"""<div style="overflow-x:auto;border-radius:12px;border:1px solid #e5e7eb;margin-bottom:16px;"><table class="prod-sheet-table">
    #   <thead><tr><th>#</th>{headers_html}</tr></thead>
    #   <tbody>{rows_html_sheet}<tr class="prod-sheet-total"><td><b>∑</b></td>{total_cells}</tr></tbody></table></div>""", unsafe_allow_html=True)

    st.divider()
    dc1, dc2 = st.columns(2)
    with dc1:
        p_day = day_df.groupby("Party Name").agg(Weight=("Weight","sum"), Metres=("MTRS","sum")).reset_index().sort_values("Weight", ascending=True)
        p_day["Share"] = (p_day["Weight"] / p_day["Weight"].sum() * 100).round(1)
        fig_pd = go.Figure(go.Bar(y=p_day["Party Name"], x=p_day["Weight"], orientation="h",
            marker=dict(color=p_day["Weight"], colorscale=[[0,"#fef3c7"],[0.5,"#f59e0b"],[1,"#d97706"]], showscale=False, line=dict(width=0)),
            text=[f"{fmt_in(v)} kg ({s}%)" for v,s in zip(p_day["Weight"], p_day["Share"])], textposition="outside",
            textfont=dict(color="#374151", size=11, family="JetBrains Mono")))
        apply_layout(fig_pd, "Party-wise Production (KG) — Today", height=320, show_legend=False)
        fig_pd.update_yaxes(showgrid=False); pc(fig_pd)
    with dc2:
        q_day = day_df.groupby("QUALITY").agg(Weight=("Weight","sum")).reset_index().sort_values("Weight", ascending=False).head(10)
        q_day["Share"] = (q_day["Weight"] / q_day["Weight"].sum() * 100).round(1)
        fig_qd = go.Figure(go.Bar(x=q_day["QUALITY"], y=q_day["Weight"],
            marker=dict(color=list(range(len(q_day))), colorscale="Oranges", showscale=False, line=dict(width=0)),
            text=[f"{fmt_in(v)}\n({s}%)" for v,s in zip(q_day["Weight"], q_day["Share"])], textposition="outside",
            textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        apply_layout(fig_qd, "Quality-wise (KG) — Today", height=320, show_legend=False)
        fig_qd.update_xaxes(tickangle=-30, showgrid=False); pc(fig_qd)
    dc3, dc4 = st.columns(2)
    with dc3:
        shade_day = day_df.groupby("SHADE").agg(Lots=("MTRS","count"), Weight=("Weight","sum")).reset_index().sort_values("Lots", ascending=False)
        fig_sd = go.Figure(go.Pie(labels=shade_day["SHADE"], values=shade_day["Lots"], hole=0.52,
            marker=dict(colors=PALETTE[:len(shade_day)], line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=11, color="#374151"),
            customdata=shade_day["Weight"],
            hovertemplate="<b>%{label}</b><br>Lots: %{value}<br>Share: %{percent}<br>Weight: %{customdata:,.0f} kg<extra></extra>"))
        apply_layout(fig_sd, "Shade Distribution — Today", height=300); pc(fig_sd)
    with dc4:
        master_day = day_df.groupby("MASTER NAME").agg(Lots=("MTRS","count"), Weight=("Weight","sum")).reset_index().sort_values("Lots", ascending=False)
        fig_md = go.Figure(go.Pie(labels=master_day["MASTER NAME"], values=master_day["Lots"], hole=0.55,
            marker=dict(colors=["#d97706","#3b82f6","#8b5cf6","#10b981","#ef4444"], line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=12, color="#374151"),
            customdata=master_day["Weight"],
            hovertemplate="<b>%{label}</b><br>Lots: %{value}<br>Share: %{percent}<br>Weight: %{customdata:,.0f} kg<extra></extra>"))
        apply_layout(fig_md, "Master Allocation — Today", height=300); pc(fig_md)

    section_divider("📋 Party-wise Summary — Today")
    day_sum = day_df.groupby("Party Name").agg(Metres=("MTRS","sum"), Weight_kg=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight_kg", ascending=False)
    day_sum["Avg KG/Lot"] = (day_sum["Weight_kg"] / day_sum["Lots"]).round(1)
    day_sum["Avg Mtrs/Lot"] = (day_sum["Metres"] / day_sum["Lots"]).round(0).astype(int)
    day_sum["Share % (Weight)"] = (day_sum["Weight_kg"] / day_sum["Weight_kg"].sum() * 100).round(1)
    rows_day = "".join(f"<tr><td>{r['Party Name']}</td><td>{fmt_in(r['Metres'])}</td><td>{fmt_in(r['Weight_kg'])}</td><td>{int(r['Lots'])}</td><td>{r['Avg KG/Lot']:.1f}</td><td>{fmt_in(r['Avg Mtrs/Lot'])}</td><td>{r['Share % (Weight)']:.1f}%</td></tr>" for _, r in day_sum.iterrows())
    st.markdown(f"""<div style="background:#fff;border:1px solid #e8ecf2;border-radius:14px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,0.05);"><table class="sum-table"><thead><tr><th>Party</th><th>Metres</th><th>Weight (kg)</th><th>Lots</th><th>Avg KG/Lot</th><th>Avg Mtrs/Lot</th><th>Share % (Weight)</th></tr></thead><tbody>{rows_day}</tbody></table></div>""", unsafe_allow_html=True)

    render_raw_data(day_df)

    # ── NEW: Softflow-style production sheet (additive only) ──
    render_softflow_sheet(day_df, raw, sel_day)

    st.divider()
    section_divider("🧠 Business Decision Analysis — Day View")
    an_tabs = st.tabs(["⚙️ Machines", "👤 Masters", "📦 Lot Sizes", "🏭 Parties",
                       "🧪 Chemicals", "🎨 Shades", "📐 Quality"])
    with an_tabs[0]: render_machine_utilization(day_df)
    with an_tabs[1]: render_master_productivity(day_df)
    with an_tabs[2]: render_small_lot_analysis(day_df)
    with an_tabs[3]: render_party_dependency(day_df)
    with an_tabs[4]: render_chemical_consumption(day_df, day_chem)
    with an_tabs[5]: render_shade_complexity(day_df, day_chem, day_dye)
    with an_tabs[6]: render_quality_efficiency(day_df)

    st.divider()
    render_cost_block(day_df, day_chem, day_dye, scope_label=sel_day.strftime("%d %B %Y"))

    st.divider()
    render_business_insights(day_df, day_chem, day_dye, scope_label=sel_day.strftime("%d %B %Y"))


# ═══════════════════════════════════════════════════════════
# MONTH WISE VIEW
# ═══════════════════════════════════════════════════════════
elif current_view == "month":
    df["Month"]     = df["Production Date"].dt.to_period("M")
    df["Month_str"] = df["Production Date"].dt.strftime("%B %Y")
    available_months = sorted(df["Month"].unique(), reverse=True)
    month_labels = {str(m): df[df["Month"]==m]["Month_str"].iloc[0] for m in available_months}
    sel_month_str = st.selectbox("📆 Select Month", [str(m) for m in available_months],
        format_func=lambda m: month_labels[m], label_visibility="visible")
    sel_month = pd.Period(sel_month_str, freq="M")
    month_df  = df[df["Month"] == sel_month]
    if month_df.empty:
        st.warning("No data for this month."); st.stop()
    month_chem = subset_sub(month_df, df_chem)
    month_dye  = subset_sub(month_df, df_dye)

    render_executive_snapshot(month_df, full=df, label=month_labels[sel_month_str])

    st.divider()
    daily = month_df.groupby("Production Date").agg(Metres=("MTRS","sum"), Weight=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Production Date")
    avg_wt = daily["Weight"].mean()
    bar_colors_wt = ["#d97706" if v >= avg_wt*1.1 else "#ef4444" if v < avg_wt*0.7 else "#f59e0b" for v in daily["Weight"]]
    fig_wt_day = go.Figure(go.Bar(x=daily["Production Date"], y=daily["Weight"], marker_color=bar_colors_wt,
        text=[fmt_in(int(v)) for v in daily["Weight"]], textposition="outside", textfont=dict(size=9, family="JetBrains Mono", color="#374151")))
    fig_wt_day.add_hline(y=avg_wt, line_dash="dot", line_color="#d97706", line_width=1.5, annotation_text=f"Avg {fmt_in(int(avg_wt))} kg", annotation_font_color="#374151", annotation_position="top right")
    apply_layout(fig_wt_day, "Daily Production Weight (KG)", height=280, show_legend=False); pc(fig_wt_day)

    row2_c1, row2_c2 = st.columns(2)
    with row2_c1:
        party_df = month_df.groupby("Party Name").agg(Weight=("Weight","sum"), Metres=("MTRS","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight", ascending=True)
        party_df["Share"] = (party_df["Weight"] / party_df["Weight"].sum() * 100).round(1)
        fig_party = go.Figure(go.Bar(y=party_df["Party Name"], x=party_df["Weight"], orientation="h",
            marker=dict(color=party_df["Weight"], colorscale=[[0,"#fef3c7"],[0.5,"#f59e0b"],[1,"#d97706"]], showscale=False, line=dict(width=0)),
            text=[f"{fmt_in(v)} ({s}%)" for v,s in zip(party_df["Weight"], party_df["Share"])], textposition="outside",
            textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        apply_layout(fig_party, "Party-wise Production (KG)", height=380, show_legend=False)
        fig_party.update_yaxes(showgrid=False); pc(fig_party)
    with row2_c2:
        quality_df = month_df.groupby("QUALITY").agg(Weight=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight", ascending=False).head(12)
        quality_df["Share"] = (quality_df["Weight"] / quality_df["Weight"].sum() * 100).round(1)
        fig_qual = go.Figure(go.Bar(x=quality_df["QUALITY"], y=quality_df["Weight"],
            marker=dict(color=list(range(len(quality_df))), colorscale="Oranges", showscale=False, line=dict(width=0)),
            text=[f"{fmt_in(int(v))}\n({s}%)" for v,s in zip(quality_df["Weight"], quality_df["Share"])], textposition="outside",
            textfont=dict(color="#374151", size=10, family="JetBrains Mono")))
        apply_layout(fig_qual, "Top Fabric Qualities by KG", height=380, show_legend=False)
        fig_qual.update_xaxes(tickangle=-30, showgrid=False); pc(fig_qual)

    c3, c4 = st.columns(2)
    with c3:
        shade_df = month_df.groupby("SHADE").agg(Lots=("MTRS","count"), Weight=("Weight","sum")).reset_index().sort_values("Lots", ascending=False)
        top_shades = shade_df.head(10).copy()
        others_lots = shade_df.iloc[10:]["Lots"].sum(); others_wt = shade_df.iloc[10:]["Weight"].sum()
        if others_lots > 0:
            top_shades = pd.concat([top_shades, pd.DataFrame([{"SHADE":"Others","Lots":others_lots,"Weight":others_wt}])], ignore_index=True)
        fig_shade = go.Figure(go.Pie(labels=top_shades["SHADE"], values=top_shades["Lots"], hole=0.52,
            marker=dict(colors=PALETTE[:len(top_shades)], line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=11, color="#374151"),
            customdata=top_shades["Weight"],
            hovertemplate="<b>%{label}</b><br>Lots: %{value}<br>Share: %{percent}<br>Weight: %{customdata:,.0f} kg<extra></extra>"))
        apply_layout(fig_shade, "Shade Distribution (Lots)", height=320)
        fig_shade.update_layout(legend=dict(orientation="v", x=1.02, y=0.5, font=dict(size=11, color="#374151"))); pc(fig_shade)
    with c4:
        master_df = month_df.groupby("MASTER NAME").agg(Lots=("MTRS","count"), Weight=("Weight","sum")).reset_index().sort_values("Lots", ascending=False)
        fig_master = go.Figure(go.Pie(labels=master_df["MASTER NAME"], values=master_df["Lots"], hole=0.55,
            marker=dict(colors=["#d97706","#3b82f6","#8b5cf6","#10b981","#ef4444"], line=dict(color="#ffffff", width=2)),
            textinfo="label+percent", textfont=dict(size=12, color="#374151"),
            customdata=master_df["Weight"],
            hovertemplate="<b>%{label}</b><br>Lots: %{value}<br>Share: %{percent}<br>Weight: %{customdata:,.0f} kg<extra></extra>"))
        apply_layout(fig_master, "Master Allocation", height=320); pc(fig_master)

    # c5, c6 = st.columns(2)
    # with c5:
    #     lots_df = month_df.groupby("Production Date").size().reset_index(name="Lots").sort_values("Production Date")
    #     avg_lots = lots_df["Lots"].mean()
    #     bar_colors_lots = ["#d97706" if v >= avg_lots*1.1 else "#ef4444" if v < avg_lots*0.7 else "#f59e0b" for v in lots_df["Lots"]]
    #     fig_lots = go.Figure(go.Bar(x=lots_df["Production Date"], y=lots_df["Lots"], marker_color=bar_colors_lots,
    #         text=lots_df["Lots"], textposition="outside", textfont=dict(size=10, family="JetBrains Mono", color="#374151")))
    #     fig_lots.add_hline(y=avg_lots, line_dash="dot", line_color="#d97706", line_width=1.5, annotation_text=f"Avg {avg_lots:.1f} lots/day", annotation_font_color="#374151", annotation_position="top right")
    #     apply_layout(fig_lots, "Lots Processed Per Day", height=280, show_legend=False); pc(fig_lots)
    # with c6:
    #     scatter_df = month_df.groupby("Party Name").agg(Metres=("MTRS","sum"), Weight=("Weight","sum"), Lots=("MTRS","count")).reset_index()
    #     fig_scatter = px.scatter(scatter_df, x="Metres", y="Weight", size="Lots", color="Party Name",
    #         color_discrete_sequence=PALETTE, text="Party Name", size_max=50,
    #         hover_data={"Lots":True,"Metres":":,.0f","Weight":":,.0f"})
    #     fig_scatter.update_traces(textposition="top center", textfont=dict(size=10, color="#374151"))
    #     apply_layout(fig_scatter, "Metres vs Weight by Party (bubble = lots)", height=280); pc(fig_scatter)

    lots_df = month_df.groupby("Production Date").size().reset_index(name="Lots").sort_values("Production Date")
    avg_lots = lots_df["Lots"].mean()
    bar_colors_lots = ["#d97706" if v >= avg_lots*1.1 else "#ef4444" if v < avg_lots*0.7 else "#f59e0b" for v in lots_df["Lots"]]
    fig_lots = go.Figure(go.Bar(x=lots_df["Production Date"], y=lots_df["Lots"], marker_color=bar_colors_lots,
        text=lots_df["Lots"], textposition="outside", textfont=dict(size=10, family="JetBrains Mono", color="#374151")))
    fig_lots.add_hline(y=avg_lots, line_dash="dot", line_color="#d97706", line_width=1.5, annotation_text=f"Avg {avg_lots:.1f} lots/day", annotation_font_color="#374151", annotation_position="top right")
    apply_layout(fig_lots, "Lots Processed Per Day", height=280, show_legend=False); pc(fig_lots)


    section_divider("📋 Party-wise Summary")
    summary = month_df.groupby("Party Name").agg(Metres=("MTRS","sum"), Weight_kg=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight_kg", ascending=False)
    summary["Avg KG/Lot"] = (summary["Weight_kg"] / summary["Lots"]).round(1)
    summary["Avg Mtrs/Lot"] = (summary["Metres"] / summary["Lots"]).round(0).astype(int)
    summary["Share % (Weight)"] = (summary["Weight_kg"] / summary["Weight_kg"].sum() * 100).round(1)
    rows_html = "".join(f"<tr><td>{r['Party Name']}</td><td>{fmt_in(r['Metres'])}</td><td>{fmt_in(r['Weight_kg'])}</td><td>{int(r['Lots'])}</td><td>{r['Avg KG/Lot']:.1f}</td><td>{fmt_in(r['Avg Mtrs/Lot'])}</td><td>{r['Share % (Weight)']:.1f}%</td></tr>" for _, r in summary.iterrows())
    st.markdown(f"""<div style="background:#fff;border:1px solid #e8ecf2;border-radius:14px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,0.05);"><table class="sum-table"><thead><tr><th>Party</th><th>Metres</th><th>Weight (kg)</th><th>Lots</th><th>Avg KG/Lot</th><th>Avg Mtrs/Lot</th><th>Share % (Weight)</th></tr></thead><tbody>{rows_html}</tbody></table></div>""", unsafe_allow_html=True)

    # with st.expander("🧵 Quality-wise Breakdown"):
    #     q_summary = month_df.groupby(["QUALITY","SHADE"]).agg(Metres=("MTRS","sum"), Weight=("Weight","sum"), Lots=("MTRS","count")).reset_index().sort_values("Weight", ascending=False)
    #     col_a, col_b = st.columns([2,1])
    #     with col_a:
    #         q_rows = "".join(f"<tr><td>{r['QUALITY']}</td><td>{r['SHADE']}</td><td>{fmt_in(r['Weight'])}</td><td>{fmt_in(r['Metres'])}</td><td>{int(r['Lots'])}</td></tr>" for _, r in q_summary.iterrows())
    #         q_style = "<style>.q-table{width:100%;border-collapse:collapse;font-size:12px;}.q-table th{background:#f3f4f6;color:#6b7280;text-transform:uppercase;font-size:10px;letter-spacing:.06em;padding:9px 12px;border-bottom:1px solid #e5e7eb;text-align:left;font-weight:600;}.q-table td{padding:8px 12px;color:#1f2937;border-bottom:1px solid #f9fafb;font-family:'JetBrains Mono',monospace;font-size:11px;}.q-table td:first-child{color:#d97706;font-family:'Inter',sans-serif;font-weight:600;}.q-table td:nth-child(2){color:#3b82f6;font-family:'Inter',sans-serif;}.q-table tr:hover td{background:#fafafa;}</style>"
    #         q_table = f'<div style="max-height:360px;overflow-y:auto;border-radius:10px;border:1px solid #e5e7eb;"><table class="q-table"><thead><tr><th>Quality</th><th>Shade</th><th>Weight (kg)</th><th>Metres</th><th>Lots</th></tr></thead><tbody>{q_rows}</tbody></table></div>'
    #         st.markdown(q_style + q_table, unsafe_allow_html=True)
    #     with col_b:
    #         fig_qtree = px.treemap(q_summary.head(30), path=["QUALITY","SHADE"], values="Weight", color="Weight", color_continuous_scale="Oranges")
    #         fig_qtree.update_layout(paper_bgcolor="rgba(255,255,255,1)", font=dict(color="#374151"), height=380, margin=dict(l=0,r=0,t=0,b=0))
    #         fig_qtree.update_coloraxes(showscale=False); pc(fig_qtree)

    render_raw_data(month_df)

    st.divider()
    section_divider("🧠 Business Decision Analysis — Month View")
    an_tabs = st.tabs(["⚙️ Machines", "👤 Masters", "📦 Lot Sizes", "🏭 Parties",
                       "🧪 Chemicals", "🎨 Shades", "📐 Quality", "📅 Month vs Month"])
    with an_tabs[0]: render_machine_utilization(month_df)
    with an_tabs[1]: render_master_productivity(month_df)
    with an_tabs[2]: render_small_lot_analysis(month_df)
    with an_tabs[3]: render_party_dependency(month_df)
    with an_tabs[4]: render_chemical_consumption(month_df, month_chem)
    with an_tabs[5]: render_shade_complexity(month_df, month_chem, month_dye)
    with an_tabs[6]: render_quality_efficiency(month_df)
    with an_tabs[7]: render_mom_comparison(df, sel_month)

    st.divider()
    render_cost_block(month_df, month_chem, month_dye, scope_label=month_labels[sel_month_str])

    st.divider()
    render_business_insights(month_df, month_chem, month_dye, scope_label=month_labels[sel_month_str])


# ═══════════════════════════════════════════════════════════
# PARTY LEDGER / CHALLAN VIEW  (NEW — additive only)
# Matches the paper "Production Sheet" register: date-range based,
# grouped by lot, with itemised chemical + dye lines using the
# SCD-2 corrected rate/cost, plus a subtotal row per lot.
#
# Filtered by "Recipe Date" (the Chemical_Date / Dye_Date entered on the lot's
# own sub-form line-items — NOT Production Date), per client request. A lot's
# Chemical_Date and Dye_Date are the same value, but Chemical_Date sometimes
# comes in blank, so Recipe Date already falls back lot-by-lot to whichever of
# the two is present (computed once in load_data()), and further falls back to
# Production Date only for a lot with no chemical/dye date recorded at all.
# ═══════════════════════════════════════════════════════════
elif current_view == "ledger":
    ledger_valid_dates = df["Recipe Date"].dropna()
    if not ledger_valid_dates.empty:
        ledger_min_date = ledger_valid_dates.min().date()
        ledger_max_date = ledger_valid_dates.max().date()
    else:
        ledger_min_date, ledger_max_date = min_date, max_date

    lc1, lc2 = st.columns([2, 6])
    with lc1:
        ledger_range = st.date_input("Ledger date range (by Chemical/Dye date)",
            value=(ledger_min_date, ledger_max_date),
            min_value=ledger_min_date, max_value=ledger_max_date, label_visibility="visible",
            key="ledger_date_range")
    if len(ledger_range) == 2:
        l_from, l_to = pd.Timestamp(ledger_range[0]), pd.Timestamp(ledger_range[1])
        ledger_df = df[(df["Recipe Date"] >= l_from) & (df["Recipe Date"] <= l_to)]
    else:
        l_from = l_to = pd.Timestamp(ledger_range[0])
        ledger_df = df[df["Recipe Date"] == l_from]
    ledger_chem = subset_sub(ledger_df, df_chem)
    ledger_dye  = subset_sub(ledger_df, df_dye)
    render_party_ledger_report(ledger_df, ledger_chem, ledger_dye, l_from, l_to)
elif current_view == "io":
    render_inward_outward_view()
elif current_view == "factory":
    render_factory_sheet_view()
elif current_view == "electrical":
    render_electrical_view()


# ─────────────────────────────────────────────
# FOOTER
# ─────────────────────────────────────────────
min_d = df['Production Date'].min().strftime('%b %d') if not df.empty else ''
max_d = df['Production Date'].max().strftime('%b %d, %Y') if not df.empty else ''
cost_foot = f" · {fmt_cur(df['Total Cost'].sum())} cost" if HAS_COST else ""
st.markdown(f"""<div style="text-align:center;margin-top:32px;color:#9ca3af;font-size:.8rem;border-top:1px solid #e8ecf2;padding-top:16px;">
  🎨 Dyeing Operations Dashboard · {min_d} – {max_d} ·
  {fmt_in(len(df))} lots · {fmt_in(int(df['MTRS'].sum()))} metres · {fmt_in(int(df['Weight'].sum()))} kg{cost_foot} ·
  <span style="color:#16a34a;">● Live</span> · Zoho Creator · Refreshes every {PRODUCTION_REFRESH_SEC // 60} min (or click 🔄 Refresh)
</div>""", unsafe_allow_html=True)
