"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   SAMPADHA — FIN RESEARCH REPORT GENERATOR  v1.0                            ║
║   Produces exact format of Sampadha Fin Research Report                     ║
║                                                                              ║
║   STRUCTURE (matches uploaded WIPRO sample):                                ║
║     • Title: "Fin Research Report" + Company Name (centered, bold)          ║
║     • 1. Company Overview & Key Metrics (10-row 4-col KV table)             ║
║     • 2. Price & Technical Charts                                           ║
║         2.1  Daily + Weekly Candlestick (side-by-side, dark theme)          ║
║         2.2  Shareholding Pie Chart                                         ║
║         2.3  Ownership Summary (3-row 4-col KV table)                       ║
║         2.4  Top Shareholders (5-row data table)                            ║
║         2.5  Recent Block / Bulk Deals (data table)                         ║
║     • 3. Analyst Reports & Triggers                                         ║
║         3.1  Recent Analyst Reports (5-row, 7-col data table)               ║
║         3.2  Key Triggers & Events (bullets)                                ║
║     • 4. Final Verdict & Recommendations                                    ║
║         Positive Points  (green numbered list, up to 30)                    ║
║         Negative Points  (red numbered list, up to 30)                      ║
║     • 5. Disclaimer (25 bullet points, 8pt)                                 ║
║     • 6. Disclosure (13 bullet points, 8pt)                                 ║
║                                                                              ║
║   DATA SOURCE: Trendlyne.com only (no yfinance, no mixing)                 ║
║                                                                              ║
║   HOW TO USE:                                                                ║
║     1. Paste this ENTIRE file into ONE Jupyter/Colab cell                   ║
║     2. Edit STOCK_SYMBOL (or STOCK_LIST) at the very bottom                 ║
║     3. Run — .docx saved in your current folder                             ║
╚══════════════════════════════════════════════════════════════════════════════╝
"""

# ════════════════════════════════════════════════════════════════════════════
# AUTO-INSTALL
# ════════════════════════════════════════════════════════════════════════════
import subprocess, sys

_PKGS = {"requests": "requests", "bs4": "beautifulsoup4",
         "docx": "python-docx", "matplotlib": "matplotlib", "pandas": "pandas"}
print("🔧 Checking packages...", end=" ")
for _imp, _pip in _PKGS.items():
    try:
        __import__(_imp)
    except ImportError:
        print(f"\n  📦 {_pip}...", end=" ", flush=True)
        subprocess.check_call([sys.executable, "-m", "pip", "install", _pip, "-q",
                               "--disable-pip-version-check"],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        print("done")
print("✅ All ready!\n")

# ════════════════════════════════════════════════════════════════════════════
# IMPORTS
# ════════════════════════════════════════════════════════════════════════════
import re, os, time, warnings, tempfile
from datetime import datetime
from typing import Optional

warnings.filterwarnings("ignore")

import requests
import pandas as pd
from bs4 import BeautifulSoup

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mticker
from matplotlib.patches import Rectangle

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

print("✅ Imports OK\n")

# ════════════════════════════════════════════════════════════════════════════
# CONSTANTS
# ════════════════════════════════════════════════════════════════════════════
BASE = "https://trendlyne.com"
_UA  = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
_CHART_TMP = tempfile.gettempdir()

# Exact color palette from the sample WIPRO report
C = dict(
    teal  = RGBColor(0x1A, 0x5F, 0x7A),   # Headers, section titles
    white = RGBColor(0xFF, 0xFF, 0xFF),
    green = RGBColor(0x00, 0x70, 0x26),   # Positives
    red   = RGBColor(0xC0, 0x00, 0x00),   # Negatives
    grey  = RGBColor(0x60, 0x60, 0x60),   # Captions
    amber = RGBColor(0xBF, 0x8F, 0x00),
    black = RGBColor(0x00, 0x00, 0x00),
)

# Chart theme (exact match to sample)
DARK_BG       = "#0D1B2A"
CANDLE_UP     = "#2ECC71"   # green/teal for up days
CANDLE_DOWN   = "#FF6B6B"   # red for down days
PIE_COLORS    = ["#00BFFF", "#FFD700", "#FF6B6B", "#50FA7B"]


# ════════════════════════════════════════════════════════════════════════════
# STOCK MAP  (all IDs live-verified)
# Format: "NSE_SYMBOL": (trendlyne_id, trendlyne_code, url_slug)
# ════════════════════════════════════════════════════════════════════════════
STOCK_MAP = {
    # IT
    "TCS":        (1372, "TCS",        "tata-consultancy-services-ltd"),
    "INFY":       (630,  "INFY",       "infosys-ltd"),
    "WIPRO":      (1526, "WIPRO",      "wipro-ltd"),
    "HCLTECH":    (531,  "HCLTECH",    "hcl-technologies-ltd"),
    "TECHM":      (1374, "TECHM",      "tech-mahindra-ltd"),
    # Conglomerate
    "RELIANCE":   (1127, "RELIANCE",   "reliance-industries-ltd"),
    "LT":         (800,  "LT",         "larsen-toubro-ltd"),
    # Banking
    "HDFCBANK":   (533,  "HDFCBANK",   "hdfc-bank-ltd"),
    "ICICIBANK":  (584,  "ICICIBANK",  "icici-bank-ltd"),
    "AXISBANK":   (140,  "AXISBANK",   "axis-bank-ltd"),
    "KOTAKBANK":  (758,  "KOTAKBANK",  "kotak-mahindra-bank-ltd"),
    "SBIN":       (1193, "SBIN",       "state-bank-of-india"),
    "INDUSINDBK": (625,  "INDUSINDBK", "indusind-bank-ltd"),
    "BANKBARODA": (162,  "BANKBARODA", "bank-of-baroda"),
    "BAJFINANCE": (150,  "BAJFINANCE", "bajaj-finance-ltd"),
    "BAJAJFINSV": (147,  "BAJAJFINSV", "bajaj-finserv-ltd"),
    "HDFCLIFE":   (65394,"HDFCLIFE",   "hdfc-life-insurance-company-ltd"),
    # Consumer
    "HINDUNILVR": (560,  "HINDUNILVR", "hindustan-unilever-ltd"),
    "ITC":        (647,  "ITC",        "itc-ltd"),
    "NESTLEIND":  (930,  "NESTLEIND",  "nestle-india-ltd"),
    "BRITANNIA":  (220,  "BRITANNIA",  "britannia-industries-ltd"),
    "DABUR":      (303,  "DABUR",      "dabur-india-ltd"),
    "MARICO":     (840,  "MARICO",     "marico-ltd"),
    # Auto
    "TATAMOTORS": (1362, "TMPV",       "tata-motors-passenger-vehicles-ltd"),
    "MARUTI":     (842,  "MARUTI",     "maruti-suzuki-india-ltd"),
    "BAJAJ-AUTO": (144,  "BAJAJ-AUTO", "bajaj-auto-ltd"),
    "HEROMOTOCO": (540,  "HEROMOTOCO", "hero-motocorp-ltd"),
    "EICHERMOT":  (360,  "EICHERMOT",  "eicher-motors-ltd"),
    "TITAN":      (1403, "TITAN",      "titan-company-ltd"),
    # Pharma
    "SUNPHARMA":  (1316, "SUNPHARMA",  "sun-pharmaceutical-industries-ltd"),
    "DRREDDY":    (346,  "DRREDDY",    "dr-reddy-s-laboratories-ltd"),
    "CIPLA":      (268,  "CIPLA",      "cipla-ltd"),
    "DIVISLAB":   (336,  "DIVISLAB",   "divi-s-laboratories-ltd"),
    "APOLLOHOSP": (93,   "APOLLOHOSP", "apollo-hospitals-enterprise-ltd"),
    # Infra & Energy
    "POWERGRID":  (1057, "POWERGRID",  "power-grid-corporation-of-india-ltd"),
    "NTPC":       (959,  "NTPC",       "ntpc-ltd"),
    "ONGC":       (974,  "ONGC",       "oil-and-natural-gas-corporation-ltd"),
    "COALINDIA":  (275,  "COALINDIA",  "coal-india-ltd"),
    "BPCL":       (215,  "BPCL",       "bharat-petroleum-corporation-ltd"),
    "ADANIPORTS": (27,   "ADANIPORTS", "adani-ports-special-economic-zone-ltd"),
    # Metals
    "TATASTEEL":  (1454, "TATASTEEL",  "tata-steel-ltd"),
    "JSWSTEEL":   (699,  "JSWSTEEL",   "jsw-steel-ltd"),
    "HINDALCO":   (549,  "HINDALCO",   "hindalco-industries-ltd"),
    "VEDL":       (1289, "VEDL",       "vedanta-ltd"),
    # Cement & Paints
    "ULTRACEMCO": (1443, "ULTRACEMCO", "ultratech-cement-ltd"),
    "ASIANPAINT": (117,  "ASIANPAINT", "asian-paints-ltd"),
    "PIDILITIND": (1037, "PIDILITIND", "pidilite-industries-ltd"),
    "HAVELLS":    (525,  "HAVELLS",    "havells-india-ltd"),
    # Others
    "ZOMATO":     (589490, "ETERNAL",  "eternal-ltd"),
    "BHARTIARTL": (187,  "BHARTIARTL", "bharti-airtel-ltd"),
}


# ════════════════════════════════════════════════════════════════════════════
# HELPERS
# ════════════════════════════════════════════════════════════════════════════

def _n(val, default=None) -> Optional[float]:
    if val is None or str(val).strip() in ("", "N/A", "—", "-", "nan", "None", "NaN"):
        return default
    try:
        return float(re.sub(r"[₹%,\s]", "", str(val)))
    except ValueError:
        return default


def _parse_tables(html: str) -> list:
    if not html: return []
    soup = BeautifulSoup(html, "html.parser")
    out = []
    for tbl in soup.find_all("table"):
        rows = []
        for tr in tbl.find_all("tr"):
            cells = [td.get_text(" ", strip=True) for td in tr.find_all(["td", "th"])]
            if any(c for c in cells): rows.append(cells)
        if rows: out.append(rows)
    return out


def _save_fig(fig, tag: str) -> Optional[str]:
    try:
        path = os.path.join(_CHART_TMP, f"finrpt_{tag}.png")
        fig.savefig(path, dpi=130, bbox_inches="tight", facecolor=fig.get_facecolor())
        plt.close(fig)
        return path
    except Exception as e:
        print(f"  ⚠️  save_fig: {e}")
        plt.close("all")
        return None


# ════════════════════════════════════════════════════════════════════════════
# SESSION (with per-stock token extraction)
# ════════════════════════════════════════════════════════════════════════════

def _make_session(tl_id: int, tl_code: str, tl_slug: str) -> tuple:
    s = requests.Session()
    s.headers.update({
        "User-Agent":                _UA,
        "Accept-Language":           "en-IN,en;q=0.9",
        "Accept-Encoding":           "gzip, deflate, br",
        "Connection":                "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Cache-Control":             "max-age=0",
        "Sec-Fetch-Dest":            "document",
        "Sec-Fetch-Mode":            "navigate",
        "Sec-Fetch-Site":            "none",
        "Sec-Fetch-User":            "?1",
        "DNT":                       "1",
    })
    stock_url = f"{BASE}/equity/{tl_id}/{tl_code}/{tl_slug}/"
    token = None
    print("  🌐 Session & token…", end=" ", flush=True)
    try:
        s.get(BASE + "/", timeout=15,
              headers={"Accept": "text/html,application/xhtml+xml,*/*;q=0.8"})
        time.sleep(0.3)
        r = s.get(stock_url, timeout=20, allow_redirects=True,
                  headers={"Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
                           "Referer": BASE + "/"})
        csrf = s.cookies.get("csrftoken", "")
        time.sleep(0.4)
        if r.status_code == 200:
            for pat in [
                r"mapp/v1/stock/web/ohlc/\d+/([A-Z0-9]{20,}=+)/",
                r"get-fundamental_results-v2/\d+/([A-Z0-9]{20,}=+)/",
            ]:
                m = re.search(pat, r.text)
                if m:
                    token = m.group(1)
                    break
        if token and csrf:
            print(f"✅ csrf={csrf[:10]}… token={token[:14]}…")
        else:
            print(f"⚠️  csrf={bool(csrf)} token={bool(token)}")
    except Exception as e:
        print(f"⚠️  {e}")
    s.headers["Referer"] = stock_url
    return s, token


def _api(session: requests.Session, url: str, is_json: bool = True):
    session.headers["Accept"] = "application/json" if is_json else "text/html,*/*"
    session.headers["X-Requested-With"] = "XMLHttpRequest" if is_json else ""
    try:
        r = session.get(url, timeout=25)
        if r.status_code == 403:
            print(f"\n    ⛔ 403 — {url[-60:]}")
            return {} if is_json else ""
        r.raise_for_status()
        if is_json:
            if "json" not in r.headers.get("content-type", ""):
                return {}
            return r.json()
        return r.text
    except requests.JSONDecodeError:
        return {}
    except Exception as e:
        print(f"    ⚠️  {e}")
        return {} if is_json else ""


def _api_retry(session, url, is_json=True, stock_url="", max_tries=3):
    for attempt in range(max_tries):
        result = _api(session, url, is_json)
        is_empty = (not result) or (is_json and not result.get("body"))
        if not is_empty:
            return result
        if attempt < max_tries - 1 and stock_url:
            print(f"    🔄 Retry {attempt+1}/{max_tries-1}…", end=" ", flush=True)
            try:
                session.get(stock_url, timeout=15,
                            headers={"Accept": "text/html,application/xhtml+xml,*/*;q=0.8"})
                session.headers["Referer"] = stock_url
                time.sleep(1.5 + attempt)
                print("done")
            except Exception:
                pass
    return result


# ════════════════════════════════════════════════════════════════════════════
# STEP 1 — FETCH ALL TRENDLYNE DATA
# ════════════════════════════════════════════════════════════════════════════

def fetch_all_trendlyne(tl_id: int, tl_code: str, tl_slug: str) -> dict:
    print(f"\n{'─'*54}\n  STEP 1 — FETCH DATA ({tl_code})\n{'─'*54}")
    session, token = _make_session(tl_id, tl_code, tl_slug)
    stock_url = f"{BASE}/equity/{tl_id}/{tl_code}/{tl_slug}/"

    # 1. OHLC → price candles + DVM
    print("  📉 OHLC…", end=" ", flush=True)
    ohlc_body = {}
    if token:
        ohlc_resp = _api_retry(session,
                               f"{BASE}/mapp/v1/stock/web/ohlc/{tl_id}/{token}/",
                               stock_url=stock_url)
        ohlc_body = ohlc_resp.get("body", {})
    eod  = ohlc_body.get("eodData", [])
    live = ohlc_body.get("liveData", [])
    print(f"{'✅ '+str(len(eod))+' candles' if eod else '⚠️  0'}")

    # 2. Fundamentals
    print("  💰 Fundamentals…", end=" ", flush=True)
    fund_body = {}
    if token:
        fund_resp = _api_retry(session,
                               f"{BASE}/fundamentals/get-fundamental_results-v2/{tl_id}/{token}/",
                               stock_url=stock_url)
        fund_body = fund_resp.get("body", {})
    q_len = len(fund_body.get("quarterlyOrder", []))
    print(f"{'✅ '+str(q_len)+'Q' if q_len else '⚠️  0'}")

    # 3. Second-part HTML → TA + Shareholding
    print("  🏦 Shareholding…", end=" ", flush=True)
    sp_html = _api(session, f"{BASE}/equity/second-part-lazy-load-v2/{tl_id}/", is_json=False)
    sp_tables = _parse_tables(sp_html)
    print(f"{'✅ '+str(len(sp_tables))+' tables' if sp_tables else '⚠️  empty'}")

    # 4. Overview-second-part → analyst reports + events
    print("  📋 Analyst reports…", end=" ", flush=True)
    ovsp_resp = _api(session, f"{BASE}/equity/overview-second-part/{tl_id}/")
    ovsp_body = ovsp_resp.get("body", {})
    rr_list = ovsp_body.get("researchReports", {}).get("tableData", [])
    print(f"✅ {len(rr_list)} reports")

    return {
        "tl_id": tl_id, "tl_code": tl_code, "tl_slug": tl_slug, "token": token,
        "ohlc_body": ohlc_body, "eod_data": eod, "live_data": live,
        "fund_body": fund_body, "sp_html": sp_html, "sp_tables": sp_tables,
        "ovsp_body": ovsp_body, "rr_list": rr_list,
    }


# ════════════════════════════════════════════════════════════════════════════
# STEP 2 — EXTRACT ALL METRICS
# ════════════════════════════════════════════════════════════════════════════

def build_metrics(raw: dict) -> dict:
    fund_body = raw.get("fund_body", {})
    ohlc_body = raw.get("ohlc_body", {})

    pr_rows = fund_body.get("pr", {}).get("table_data", [])
    pr_hdr  = [h["name"] for h in fund_body.get("pr", {}).get("table_headers", [])]
    pr = {}
    if pr_rows:
        r0 = pr_rows[0]
        pr = r0 if isinstance(r0, dict) else dict(zip(pr_hdr, r0))

    def tlv(key, default="N/A"):
        v = pr.get(key)
        return str(v) if v not in (None, "", "None", "nan") else default

    sd = fund_body.get("stockData", {})
    company_name = sd.get("stockName", raw.get("tl_code", ""))

    eod  = raw.get("eod_data", [])
    live = raw.get("live_data", [])
    cmp_val = None
    if live and isinstance(live[0], (list, tuple)) and len(live[0]) >= 2:
        cmp_val = _n(live[0][1])
    if cmp_val is None:
        cmp_val = _n(tlv("Current Price"))
    if cmp_val is None and eod:
        try: cmp_val = float(eod[0][4])
        except Exception: pass

    hi52 = _n(tlv("52 Week High")) or _n(tlv("52 Weeks High Price"))
    lo52 = _n(tlv("52 Week Low"))  or _n(tlv("52 Weeks Low Price"))
    if hi52 is None and eod:
        try: hi52 = max(float(r[2]) for r in eod[:252] if len(r) >= 3)
        except Exception: pass
    if lo52 is None and eod:
        try: lo52 = min(float(r[3]) for r in eod[:252] if len(r) >= 4)
        except Exception: pass

    def _pct_change(days):
        if len(eod) < days + 1: return None
        try:
            now = float(eod[0][4])
            past = float(eod[days][4])
            return (now - past) / past * 100
        except Exception:
            return None

    chg_1m = _pct_change(21)
    chg_1y = _pct_change(252)
    if chg_1y is None: chg_1y = _n(tlv("1 Year Returns"))
    if chg_1m is None: chg_1m = _n(tlv("Month Price Change %"))

    sh_summary = _parse_shareholding(raw.get("sp_html", ""))

    metrics = {
        "company_name":       company_name,
        "nse_code":           sd.get("NSEcode", raw.get("tl_code", "N/A")),
        "bse_code":           sd.get("BSEcode", "N/A"),
        "isin":               sd.get("ISIN", "N/A"),
        "report_date":        datetime.now().strftime("%d %B %Y"),
        "current_price":      f"₹{cmp_val:,.2f}" if cmp_val else "N/A",
        "change_1y":          f"{chg_1y:+.2f}%" if chg_1y is not None else "N/A",
        "change_1m":          f"{chg_1m:+.2f}%" if chg_1m is not None else "N/A",
        "52w_high":           f"₹{hi52:,.2f}" if hi52 else "N/A",
        "52w_low":            f"₹{lo52:,.2f}" if lo52 else "N/A",
        "market_cap":         "₹ " + tlv("Market Capitalization"),
        "pe_ttm":             tlv("PE TTM Price to Earnings") + ("x" if tlv("PE TTM Price to Earnings") != "N/A" else ""),
        "fii_holding":        sh_summary.get("FII/FPI", "N/A"),
        "promoter_holding":   sh_summary.get("Promoters", "N/A"),
        "peg_ratio":          tlv("PEG TTM PE to Growth"),
        "div_yield":          tlv("Dividend yield 1yr %") + ("%" if tlv("Dividend yield 1yr %") != "N/A" else ""),
        "revenue_qtr":        tlv("Operating Revenue Qtr"),
        "net_profit_qtr":     tlv("Net Profit Qtr"),
        "rev_growth_qtr":     tlv("Revenue Growth Qtr YoY %") + ("%" if tlv("Revenue Growth Qtr YoY %") != "N/A" else ""),
        "npm_growth_annual":  tlv("Net Profit Annual YoY Growth %") + ("%" if tlv("Net Profit Annual YoY Growth %") != "N/A" else ""),
        "_cmp": cmp_val,
        "_pr":  pr,
        "_sd":  sd,
    }
    return metrics


def _parse_shareholding(sp_html: str) -> dict:
    if not sp_html:
        return {}
    decoded = sp_html.replace("&quot;", '"').replace("&amp;", "&")
    m = re.search(
        r'"Promoter"\s*,\s*([\d.]+).*?"MF"\s*,\s*([\d.]+).*?"FII"\s*,\s*([\d.]+).*?"Public"\s*,\s*([\d.]+)',
        decoded, re.DOTALL)
    if not m:
        return {}
    pr, mf, fii, pub = float(m.group(1)), float(m.group(2)), float(m.group(3)), float(m.group(4))
    return {
        "Promoters":      f"{pr:.2f}%",
        "Mutual Funds":   f"{mf:.2f}%",
        "FII/FPI":        f"{fii:.2f}%",
        "Public":         f"{pub:.2f}%",
        "_values":        {"Promoters": pr, "Mutual Funds": mf, "FII/FPI": fii, "Public": pub},
    }


# ════════════════════════════════════════════════════════════════════════════
# STEP 3 — SHAREHOLDERS, BLOCK DEALS, ANALYST REPORTS, TRIGGERS
# ════════════════════════════════════════════════════════════════════════════

def build_shareholders(raw: dict) -> list:
    sp_tables = raw.get("sp_tables", [])
    holders = []
    for tbl in sp_tables:
        if not tbl or len(tbl) < 2:
            continue
        header = " ".join(str(c).lower() for c in tbl[0])
        if "name" in header and ("category" in header or "stake" in header):
            for row in tbl[1:6]:
                if len(row) >= 2:
                    holders.append({
                        "Name":     row[0],
                        "Category": row[1] if len(row) > 1 else "N/A",
                        "Shares":   row[2] if len(row) > 2 else "N/A",
                        "Stake %":  row[3] if len(row) > 3 else "N/A",
                    })
            break
    return holders


def build_block_deals(raw: dict) -> list:
    sp_tables = raw.get("sp_tables", [])
    deals = []
    for tbl in sp_tables:
        if not tbl or len(tbl) < 2:
            continue
        header = " ".join(str(c).lower() for c in tbl[0])
        if "client" in header and ("action" in header or "date" in header):
            for row in tbl[1:5]:
                if len(row) >= 4:
                    deals.append({
                        "Client": row[0],
                        "Action": re.sub(r'\s+', ' ', row[2]).strip() if len(row) > 2 else "N/A",
                        "Date":   row[3] if len(row) > 3 else "N/A",
                        "Price":  row[4] if len(row) > 4 else "N/A",
                    })
            break
    return deals


def build_analyst_reports(raw: dict) -> tuple:
    rr_list = raw.get("rr_list", [])
    reports = []
    buys = holds = sells = 0
    for rep in rr_list[:8]:
        rt = str(rep.get("recoType", "")).strip()
        tp = rep.get("targetPrice"); rp = rep.get("recoPrice")
        up = rep.get("upside"); chg = rep.get("changeSinceReco", 0)
        if "Buy" in rt:                          buys  += 1
        elif "Hold" in rt or "Accumulate" in rt: holds += 1
        elif "Sell" in rt or "Reduce" in rt:     sells += 1
        reports.append({
            "Date":      rep.get("recoDate", "N/A"),
            "Broker":    rep.get("postAuthor", "N/A"),
            "Reco":      rt or "N/A",
            "Target (₹)":  f"₹{tp:,.0f}" if tp else "N/A",
            "Reco Px (₹)": f"₹{rp:,.0f}" if rp else "N/A",
            "Upside (%)":  f"{up:.1f}%" if up is not None else "N/A",
            "Chg Since":   f"{chg:.1f}%",
        })

    ovsp = raw.get("ovsp_body", {})
    triggers = []
    bm = ovsp.get("eventsData", {}).get("boardMeetingTableData", [])
    for b in (bm if isinstance(bm, list) else [])[:4]:
        p = b.get("purpose", ""); d = b.get("boardMeetDate", "")
        if p.strip():
            triggers.append(f"Board Meeting ({d}): {p}")
    if buys or holds or sells:
        triggers.append(f"Analyst poll: {buys} Buy | {holds} Hold | {sells} Sell")
    return reports, triggers


def build_verdicts(raw: dict) -> tuple:
    pi = (raw.get("fund_body", {}).get("parameterInsights") or {}).get("consolidated", {})
    positives = []
    negatives = []
    for v in pi.values():
        if not isinstance(v, dict):
            continue
        text = v.get("longtext", "").strip()
        if not text:
            continue
        color = v.get("color", "")
        if color == "positive":
            positives.append(text)
        elif color == "negative":
            negatives.append(text)
    return positives, negatives


# ════════════════════════════════════════════════════════════════════════════
# CHARTS
# ════════════════════════════════════════════════════════════════════════════

def _draw_candle(ax, x, o, h, l, c, width=0.6):
    color = CANDLE_UP if c >= o else CANDLE_DOWN
    ax.plot([x, x], [l, h], color=color, linewidth=0.8, zorder=2)
    body_low  = min(o, c)
    body_high = max(o, c)
    body_h    = max(body_high - body_low, 1e-6)
    rect = Rectangle((x - width/2, body_low), width, body_h,
                     facecolor=color, edgecolor=color, linewidth=0.5, zorder=3)
    ax.add_patch(rect)


def chart_candlesticks(raw: dict, sym: str) -> Optional[str]:
    eod = raw.get("eod_data", [])
    if len(eod) < 30:
        print("  ⚠️  Not enough EOD data")
        return None

    rows = []
    for row in eod[:252]:
        if isinstance(row, (list, tuple)) and len(row) >= 5:
            try:
                dt = datetime.fromisoformat(str(row[0]).replace("Z", "+00:00"))
                o = float(row[1]); h = float(row[2])
                l = float(row[3]); c = float(row[4])
                rows.append((dt, o, h, l, c))
            except Exception:
                pass
    rows.sort(key=lambda r: r[0])
    if len(rows) < 30:
        return None

    daily = rows
    df = pd.DataFrame(rows, columns=["date", "open", "high", "low", "close"])
    df.set_index("date", inplace=True)
    wk = df.resample("W").agg({"open": "first", "high": "max", "low": "min", "close": "last"}).dropna()
    weekly = [(idx.to_pydatetime(), r.open, r.high, r.low, r.close) for idx, r in wk.iterrows()]

    try:
        fig, axes = plt.subplots(1, 2, figsize=(16, 6), facecolor=DARK_BG)
        for ax, data, title in [
            (axes[0], daily,  f"{sym}  —  1-Year Daily Candlestick"),
            (axes[1], weekly, f"{sym}  —  Weekly Candlestick (1Y)"),
        ]:
            ax.set_facecolor(DARK_BG)
            for sp in ax.spines.values():
                sp.set_edgecolor("#2A4B6F")
            ax.tick_params(colors="white", labelsize=9)
            xs = [mdates.date2num(d) for d, *_ in data]
            w = 0.65 if len(data) > 80 else 4.0
            for (d, o, h, l, c), x in zip(data, xs):
                _draw_candle(ax, x, o, h, l, c, width=w)
            ax.xaxis_date()
            ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
            ax.xaxis.set_major_locator(mdates.MonthLocator(interval=1 if len(data) < 60 else 1))
            plt.setp(ax.get_xticklabels(), rotation=30, ha="right", color="white")
            ax.set_ylabel("Price (₹)", color="white", fontsize=10)
            ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"₹{x:,.0f}"))
            ax.set_title(title, color="white", fontsize=13, fontweight="bold", pad=10)
            ax.grid(False)

        plt.tight_layout()
        path = _save_fig(fig, f"{sym}_candles")
        print(f"  📊 Candlesticks → {path}")
        return path
    except Exception as e:
        print(f"  ⚠️  Candlestick chart: {e}")
        plt.close("all")
        return None


def chart_shareholding_pie(sh_summary: dict, sym: str) -> Optional[str]:
    vals = sh_summary.get("_values", {})
    if not vals:
        return None
    try:
        labels = list(vals.keys())
        sizes  = list(vals.values())
        fig, ax = plt.subplots(figsize=(8, 8), facecolor=DARK_BG)
        ax.set_facecolor(DARK_BG)
        wedges, texts, autotexts = ax.pie(
            sizes, labels=labels, colors=PIE_COLORS[:len(labels)],
            autopct="%1.1f%%", startangle=90, pctdistance=0.75, labeldistance=1.1,
            wedgeprops={"edgecolor": DARK_BG, "linewidth": 2},
        )
        for t in texts:
            t.set_color("white"); t.set_fontsize(11)
        for at in autotexts:
            at.set_color("white"); at.set_fontsize(11); at.set_fontweight("bold")
        ax.set_title(f"{sym}  —  Shareholding Pattern (Trendlyne)",
                     color="white", fontsize=14, fontweight="bold", pad=15, loc="left")
        legend_labels = [f"{l}: {s:.1f}%" for l, s in zip(labels, sizes)]
        ax.legend(legend_labels, loc="lower center", bbox_to_anchor=(0.5, -0.08),
                  ncol=2, facecolor=DARK_BG, labelcolor="white", fontsize=10,
                  framealpha=0.3, edgecolor="#2A4B6F")
        plt.tight_layout()
        path = _save_fig(fig, f"{sym}_pie")
        print(f"  📊 Pie chart → {path}")
        return path
    except Exception as e:
        print(f"  ⚠️  Pie chart: {e}")
        plt.close("all")
        return None


# ════════════════════════════════════════════════════════════════════════════
# DOCX HELPERS
# ════════════════════════════════════════════════════════════════════════════

def _sfmt(run, bold=False, size=10, color=None, italic=False):
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    if color:
        run.font.color.rgb = color


def _cbg(cell, hex6):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex6)
    tcPr.append(shd)


# ════════════════════════════════════════════════════════════════════════════
# DOCX GENERATION
# ════════════════════════════════════════════════════════════════════════════

def _add_page_break(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    r.add_break(__import__('docx.enum.text', fromlist=['WD_BREAK']).WD_BREAK.PAGE)
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after  = Pt(0)


def generate_report(sym: str, raw: dict, output_path: str = None) -> str:
    print(f"\n{'─'*54}\n  GENERATING FIN RESEARCH REPORT\n{'─'*54}")

    metrics        = build_metrics(raw)
    sh_summary     = _parse_shareholding(raw.get("sp_html", ""))
    holders        = build_shareholders(raw)
    deals          = build_block_deals(raw)
    reports, trigs = build_analyst_reports(raw)
    positives, negatives = build_verdicts(raw)

    candle_path = chart_candlesticks(raw, sym)
    pie_path    = chart_shareholding_pie(sh_summary, sym)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width  = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    sec.left_margin = sec.right_margin = Cm(2.0)

    normal_style = doc.styles["Normal"]
    normal_style.paragraph_format.space_before = Pt(2)
    normal_style.paragraph_format.space_after  = Pt(2)

    def _tight(p, before=3, after=3):
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after  = Pt(after)

    def p_title(text):
        p = doc.add_paragraph()
        _sfmt(p.add_run(text), bold=True, size=15, color=C["teal"])
        _tight(p, 4, 2)

    def p_company(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _sfmt(p.add_run(text), bold=True, size=22, color=C["teal"])
        _tight(p, 4, 6)

    def h1(text):
        p = doc.add_paragraph()
        _sfmt(p.add_run(text), bold=True, size=15, color=C["teal"])
        _tight(p, 8, 4)
        pPr = p._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        bot = OxmlElement("w:bottom")
        bot.set(qn("w:val"), "single"); bot.set(qn("w:sz"), "6")
        bot.set(qn("w:space"), "1");    bot.set(qn("w:color"), "1A5F7A")
        bdr.append(bot); pPr.append(bdr)

    def h2(text):
        p = doc.add_paragraph()
        _sfmt(p.add_run(text), bold=True, size=14, color=C["teal"])
        _tight(p, 6, 2)

    def h3(text):
        p = doc.add_paragraph()
        _sfmt(p.add_run(f"  {text}"), bold=True, size=11, color=C["teal"])
        _tight(p, 4, 2)

    def caption(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _sfmt(p.add_run(text), italic=True, size=9, color=C["grey"])
        _tight(p, 1, 4)

    def body_grey(text):
        p = doc.add_paragraph()
        _sfmt(p.add_run(text), size=10, color=C["grey"])
        _tight(p, 2, 2)

    def bullet_text(text, color=None, size=10):
        p = doc.add_paragraph(style="List Bullet")
        _sfmt(p.add_run(text), size=size, color=color or C["teal"])
        _tight(p, 1, 1)

    def embed_chart(path, width_cm=16.5, width_in=None, height_in=None):
        if path and os.path.exists(path):
            try:
                if width_in and height_in:
                    doc.add_picture(path, width=Inches(width_in), height=Inches(height_in))
                elif width_in:
                    doc.add_picture(path, width=Inches(width_in))
                else:
                    doc.add_picture(path, width=Cm(width_cm))
                try:
                    os.remove(path)
                except Exception:
                    pass
            except Exception as e:
                body_grey(f"[Chart error: {e}]")

    def kv_table_2col(rows):
        if not rows: return
        tbl = doc.add_table(rows=len(rows), cols=4)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        for row in tbl.rows:
            row.cells[0].width = Cm(4.2); row.cells[1].width = Cm(4.3)
            row.cells[2].width = Cm(4.2); row.cells[3].width = Cm(4.3)
        for ri, (k1, v1, k2, v2) in enumerate(rows):
            r = tbl.rows[ri]
            for ci, (k, v) in enumerate([(k1, v1), (k2, v2)]):
                lc = r.cells[ci*2]
                _cbg(lc, "D5E8F0")
                lc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                lc.paragraphs[0].paragraph_format.space_before = Pt(1)
                lc.paragraphs[0].paragraph_format.space_after  = Pt(1)
                _sfmt(lc.paragraphs[0].add_run(str(k)), bold=True, size=9, color=C["teal"])
                vc = r.cells[ci*2 + 1]
                vc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                vc.paragraphs[0].paragraph_format.space_before = Pt(1)
                vc.paragraphs[0].paragraph_format.space_after  = Pt(1)
                val_run = vc.paragraphs[0].add_run(str(v))
                s = str(v)
                clr = C["green"] if re.match(r"^\+", s) else (C["red"] if re.match(r"^-\d", s) else None)
                _sfmt(val_run, size=10, color=clr)

    def data_table(headers, rows, col_widths=None):
        if not headers: return
        nc = len(headers)
        tbl = doc.add_table(rows=len(rows) + 1, cols=nc)
        tbl.style = "Table Grid"
        if col_widths:
            for row in tbl.rows:
                for ci, w in enumerate(col_widths):
                    if ci < len(row.cells): row.cells[ci].width = Cm(w)
        for ci, h in enumerate(headers):
            cell = tbl.rows[0].cells[ci]
            _cbg(cell, "1A5F7A")
            cell.paragraphs[0].paragraph_format.space_before = Pt(1)
            cell.paragraphs[0].paragraph_format.space_after  = Pt(1)
            _sfmt(cell.paragraphs[0].add_run(str(h)), bold=True, size=9, color=C["white"])
        for ri, row in enumerate(rows):
            for ci in range(nc):
                cell = tbl.rows[ri+1].cells[ci]
                _cbg(cell, "F0F7FB" if ri % 2 == 0 else "FFFFFF")
                txt = str(row[ci]) if ci < len(row) else ""
                clr = None
                if ci < len(headers) and str(headers[ci]).lower() == "reco":
                    if "Buy" in txt:    clr = C["green"]
                    elif "Sell" in txt: clr = C["red"]
                    else:               clr = C["amber"]
                cell.paragraphs[0].paragraph_format.space_before = Pt(1)
                cell.paragraphs[0].paragraph_format.space_after  = Pt(1)
                _sfmt(cell.paragraphs[0].add_run(txt), size=9, color=clr)

    # ── HEADER ──────────────────────────────────────────────────────────
    p_title("Fin Research Report")
    p_company(metrics["company_name"].upper() + ".")

    # ── 1. COMPANY OVERVIEW ─────────────────────────────────────────────
    h3("1.  Company Overview & Key Metrics")
    kv_table_2col([
        ("Company",               metrics["company_name"],   "NSE Code",             metrics["nse_code"]),
        ("BSE Code",              metrics["bse_code"],        "ISIN",                 metrics["isin"]),
        ("Report Date",           metrics["report_date"],     "Current Price (₹)",    metrics["current_price"]),
        ("1-Year Change (%)",     metrics["change_1y"],       "1-Month Change (%)",   metrics["change_1m"]),
        ("52-Week High (₹)",      metrics["52w_high"],        "52-Week Low (₹)",      metrics["52w_low"]),
        ("Market Cap (crores)",   metrics["market_cap"],      "P/E TTM",              metrics["pe_ttm"]),
        ("FII Holding",           metrics["fii_holding"],     "Promoter Holding",     metrics["promoter_holding"]),
        ("PEG Ratio",             metrics["peg_ratio"],       "Dividend Yield (%)",   metrics["div_yield"]),
        ("Revenue Qtr (₹ Cr)",    metrics["revenue_qtr"],     "Net Profit Qtr (₹ Cr)",metrics["net_profit_qtr"]),
        ("Revenue Growth Qtr YoY",metrics["rev_growth_qtr"],  "Net Profit Gr Annual", metrics["npm_growth_annual"]),
    ])

    # ── 2. PRICE & TECHNICAL CHARTS ─────────────────────────────────────
    h1("2.  Price & Technical Charts")

    h2("2.1  Price Charts — Daily & Weekly Candlestick")
    embed_chart(candle_path, width_cm=16.5)
    caption("Left: Daily Candlestick (Green = Up Day, Red = Down Day)  │  Right: Weekly OHLC Aggregated")

    h2("2.2  Shareholding Pie Chart")
    embed_chart(pie_path, width_in=2.5, height_in=2.62)
    caption("Promoters vs FII vs DII vs Public")

    h2("2.3  Ownership Summary")
    values    = sh_summary.get("_values", {})
    pr_v      = values.get("Promoters",    0)
    mf_v      = values.get("Mutual Funds", 0)
    fii_v     = values.get("FII/FPI",      0)
    pub_v     = values.get("Public",       0)
    non_promo = 100 - pr_v if pr_v else 0
    inst_tot  = fii_v + mf_v
    kv_table_2col([
        ("Promoters (%)",           sh_summary.get("Promoters","N/A"),
         "Non-Promoter (%)",        f"{non_promo:.2f}%" if pr_v else "N/A"),
        ("Institutional Total (%)", f"{inst_tot:.2f}%" if inst_tot else "N/A",
         "Public / Retail (%)",     sh_summary.get("Public","N/A")),
        ("FII / FPI (%)",           sh_summary.get("FII/FPI","N/A"),
         "Mutual Funds / DII (%)",  sh_summary.get("Mutual Funds","N/A")),
    ])

    h2("2.4  Top Shareholders")
    if holders:
        data_table(
            ["Name", "Category", "Shares", "Stake %"],
            [[h["Name"], h["Category"], h["Shares"], h["Stake %"]] for h in holders],
            col_widths=[7.0, 3.5, 3.5, 3.0],
        )
    else:
        body_grey("No top shareholder data available.")

    h2("2.5  Recent Block / Bulk Deals")
    if deals:
        data_table(
            ["Client", "Action", "Date", "Price"],
            [[d["Client"], d["Action"], d["Date"], d["Price"]] for d in deals],
            col_widths=[7.5, 3.5, 3.0, 3.0],
        )
    else:
        body_grey("No recent block or bulk deals available.")

    # ── 3. ANALYST REPORTS ──────────────────────────────────────────────
    h1("3.  Analyst Reports & Triggers")

    h3("3.1  Recent Analyst Reports")
    if reports:
        data_table(
            ["Date", "Broker", "Reco", "Target (₹)", "Reco Px (₹)", "Upside (%)", "Chg Since"],
            [[r["Date"], r["Broker"], r["Reco"], r["Target (₹)"],
              r["Reco Px (₹)"], r["Upside (%)"], r["Chg Since"]] for r in reports],
            col_widths=[2.2, 3.5, 2.0, 2.0, 2.0, 2.0, 2.0],
        )
    else:
        body_grey("No recent analyst reports available.")

    h3("3.2  Key Triggers & Events")
    for trig in trigs:
        bullet_text(trig, color=C["teal"], size=10)
    if not trigs:
        body_grey("No key triggers currently available.")

    # ── 4. FINAL VERDICT ────────────────────────────────────────────────
    h1("4.  Final Verdict & Recommendations")
    body_grey(f"Analysis of {metrics['company_name']} ({sym}) as of today.")

    h3("Positive Points — Bullish Factors")
    if positives:
        for i, pt in enumerate(positives[:30], 1):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.3)
            _tight(p, 1, 1)
            _sfmt(p.add_run(f"{i}.  {pt}"), size=10, color=C["green"])
    else:
        body_grey("No positive signals detected.")

    h3("Negative Points — Bearish Factors & Risks")
    if negatives:
        for i, ng in enumerate(negatives[:30], 1):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.3)
            _tight(p, 1, 1)
            _sfmt(p.add_run(f"{i}.  {ng}"), size=10, color=C["red"])
    else:
        body_grey("No negative signals detected.")

    # ── 5. DISCLAIMER ───────────────────────────────────────────────────
    _add_page_break(doc)
    h1("5.  Disclaimer")
    for line in DISCLAIMER_LINES:
        bullet_text(line, color=C["black"], size=8)

    # ── 6. DISCLOSURE ───────────────────────────────────────────────────
    _add_page_break(doc)
    h1("6.  Disclosure")
    for line in DISCLOSURE_LINES:
        bullet_text(line, color=C["black"], size=8)

    if output_path is None:
        safe = re.sub(r"[^\w]", "_", sym)
        output_path = f"{safe}_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
    doc.save(output_path)
    kb = os.path.getsize(output_path) // 1024
    print(f"  ✅ Saved → {output_path}  ({kb} KB)")
    return output_path


# ════════════════════════════════════════════════════════════════════════════
# DISCLAIMER & DISCLOSURE TEXT
# ════════════════════════════════════════════════════════════════════════════

DISCLAIMER_LINES = [
    "SAMPADHA is registered as a research analyst with SEBI (Registration No INH200008006). The information and views presented in this report are prepared by SAMPADHA.",
    "This report is based on information obtained from public sources, the respective corporate under coverage or sources believed to be reliable, but SAMPADHA does not represent or warrant that it is accurate or complete.",
    "The report and information contained herein is strictly confidential and meant solely for the selected recipient.",
    "While we would endeavour to update the information herein on a reasonable basis, but SAMPADHA or its employees/associates/agents are under no obligation to update such information.",
    "This report and information herein is solely for informational purpose and shall not be used or considered as an offer document or solicitation of offer to buy or sell or subscribe for securities or other financial instruments.",
    "Though disseminated to all the customers simultaneously, not all customers may receive this report at the same time.",
    "SAMPADHA will not treat recipients as customers by virtue of their receiving this report.",
    "Nothing in this report constitutes investment or trading, legal, accounting and tax advice or a representation that any investment or strategy is suitable or appropriate to your specific circumstances.",
    "This material is for personal information and we are not responsible for any loss incurred based upon it.",
    "The investments or trades or strategies discussed or recommended in this report may not be suitable for all investors or traders or participants and they must make their own investment decisions based on their specific investment or trading objectives and financial position and using such independent advice, as they believe necessary.",
    "Investors or traders or participants must make their own investment decisions based on their specific investment/trading objectives and financial position and using such independent advisors as they believe necessary.",
    "Investors are advised to see Risk Disclosure Document to understand the risks associated before investing in the securities markets.",
    "Sampadha shall not be responsible for any errors or omissions in the report.",
    "The report is for information purposes only and is meant for the respective client only.",
    "Any third person should not use this report for any purpose.",
    "Clients are advised to use their own judgment when taking any actions based on reliance on any content of this report.",
    "Clients or any other person placing reliance on the report to undertake trading or any other activity do so entirely at their own risk.",
    "The risk of loss in trading/investment can be substantial and even more than the amount/margin given by you.",
    "You should carefully consider whether trading/investment is appropriate for you in light of your experience, objectives, financial resources and other relevant circumstances.",
    "Sampadha and any of its employees, directors, associates, group entities, and affiliates shall not be liable for losses, if any, incurred by you.",
    "You are further cautioned that trading/investments in financial markets are subject to market risks and are advised to seek independent third party trading/investment advice outside Sampadha before investing/trading.",
    "There is no guarantee/assurance as to returns, profits, or capital protection or appreciation.",
    "Sampadha and any of its employees, directors, associates, group entities, affiliates are not insiders of any company/corporate under coverage of this research report.",
    "Customer / Prospects having any query/feedback/ clarification may write to service@sampadha.com",
    "In case of grievances for any of the services rendered by Sampadha write to compliance@sampadha.com",
]

DISCLOSURE_LINES = [
    "SAMPADHA often may have or suggested or recommended multi day and multi directional stocks or index trading recommendations, some of which may be in conflict with this report.",
    "SAMPADHA encourages independence in research report preparation and strives to minimize conflict in preparation of research report.",
    "SAMPADHA, Research Analyst(s) have tie up with brokers, authorized persons, technology platform providers and service providers.",
    "SAMPADHA prohibits its analysts, persons reporting to analysts and their relatives from maintaining a financial interest in the securities or derivatives of any companies that the analysts cover.",
    "SAMPADHA or its associates or agents or employees collectively or Research Analysts do not own 1% or more equity of the subject company as of the date of this report.",
    "Sampadha or its associates or agents or employees have not received any compensation from the subject company(s) in the preceding twelve months.",
    "SAMPADHA or associates or agents or employees or have not managed or co-managed public offering of securities, have not received any compensation for investment banking or merchant banking or brokerage services, have not received any compensation for product or services other than investment banking or merchant banking or brokerage services from the subject company in the past twelve months.",
    "SAMPADHA or its analysts did not receive any compensation or other benefits from the companies mentioned in the report or third party in connection with preparation of the research report and have no financial interest in the subject company mentioned in this report.",
    "Accordingly, neither SAMPADHA nor Research Analysts have any material conflict of interest at the time of publication of this report.",
    "SAMPADHA Research Analyst or its employees or associates or agents, did not serve as an officer, director or employee of the subject company.",
    "SAMPADHA may have issued other reports or investment / trading / strategy research recommendations that are inconsistent with and reach different conclusion from the information presented in this report.",
    "Neither the SAMPADHA nor Research Analysts or employees or associates or agents have been engaged in market making activity for the companies mentioned in the report.",
    "We submit that no material disciplinary action has been taken on SAMPADHA or Research Analysts or employees or associates or agents by any regulatory authority impacting Research Analyst activities.",
]


# ════════════════════════════════════════════════════════════════════════════
# AUTO-RESOLVE
# ════════════════════════════════════════════════════════════════════════════

def _resolve_stock(sym: str) -> tuple:
    if sym in STOCK_MAP:
        return STOCK_MAP[sym]
    print(f"  🔍 Auto-resolving '{sym}'…", end=" ", flush=True)
    try:
        s = requests.Session()
        s.headers["User-Agent"] = _UA
        r = s.get(f"{BASE}/equity/{sym}/overview/", timeout=15, allow_redirects=True)
        m = re.search(r"/equity/(\d+)/([A-Z0-9\-]+)/([^/?#]+)/", r.url)
        if m:
            sid, code, slug = int(m.group(1)), m.group(2), m.group(3)
            STOCK_MAP[sym] = (sid, code, slug)
            print(f"✅ id={sid} code={code}")
            return (sid, code, slug)
        print(f"❌ URL pattern not found")
    except Exception as e:
        print(f"❌ {e}")
    raise ValueError(
        f"\n❌ Cannot resolve '{sym}'\n"
        f"  • Check NSE symbol spelling\n"
        f"  • Or add manually: find URL at trendlyne.com\n"
        f"  • Pre-mapped: {', '.join(sorted(STOCK_MAP.keys()))}\n"
    )


# ════════════════════════════════════════════════════════════════════════════
# MASTER PIPELINE
# ════════════════════════════════════════════════════════════════════════════

def analyze_stock(symbol: str, output_dir: str = ".") -> str:
    sym = symbol.upper().strip()
    print("\n" + "═" * 54)
    print(f"  🚀  FIN RESEARCH REPORT  |  {sym}")
    print(f"  📅  {datetime.now().strftime('%d %b %Y  %H:%M')}")
    print(f"  🔒  Source: Trendlyne.com only (no mixing)")
    print("═" * 54)

    tl_id, tl_code, tl_slug = _resolve_stock(sym)
    os.makedirs(output_dir, exist_ok=True)

    raw = fetch_all_trendlyne(tl_id, tl_code, tl_slug)
    safe = re.sub(r"[^\w]", "_", sym)
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    out = generate_report(
        sym, raw,
        output_path=os.path.join(output_dir, f"{safe}_Report_{ts}.docx"),
    )

    print(f"\n{'═'*54}")
    print(f"  🎉  DONE!  →  {os.path.abspath(out)}")
    print(f"{'═'*54}\n")

    try:
        from google.colab import files
        files.download(out)
    except ImportError:
        print(f"  💾 File at: {os.path.abspath(out)}")
    except Exception:
        pass
    return out


def analyze_multiple_stocks(
    symbols: list,
    output_dir: str = ".",
    folder_name: str = None,
    delay_seconds: int = 5,
) -> list:
    """
    Analyze multiple stocks — memory-safe for 120+ stocks.
    - Clears matplotlib state between stocks
    - Deletes temp chart PNGs immediately after embedding
    - Runs gc.collect() between stocks
    - Saves a running BATCH_SUMMARY.txt
    - Skips already-completed reports on re-run (resume support)
    """
    import gc

    if not symbols:
        return []

    seen   = set()
    unique = [s.upper().strip() for s in symbols
              if s.upper().strip() not in seen and not seen.add(s.upper().strip())]
    total  = len(unique)

    if folder_name is None:
        folder_name = f"Stock_Reports_{datetime.now().strftime('%Y%m%d_%H%M')}"
    reports_dir = os.path.join(output_dir, folder_name)
    os.makedirs(reports_dir, exist_ok=True)

    summary_path = os.path.join(reports_dir, "BATCH_SUMMARY.txt")

    print("\n" + "═" * 58)
    print(f"  📦  BATCH MODE — {total} stocks")
    print(f"  📁  {os.path.abspath(reports_dir)}")
    print(f"  ⏱️   Delay between stocks: {delay_seconds}s")
    print("═" * 58)
    print(f"\n  Stocks:\n  {', '.join(unique)}\n")

    results = []
    t_start = datetime.now()

    for i, sym in enumerate(unique, 1):
        safe_sym = re.sub(r"[^\w]", "_", sym)
        existing = [f for f in os.listdir(reports_dir)
                    if f.startswith(safe_sym + "_Report_") and f.endswith(".docx")]
        if existing:
            kb = os.path.getsize(os.path.join(reports_dir, existing[0])) // 1024
            print(f"\n  [{i}/{total}] ⏭️  {sym} — already done ({existing[0]})")
            results.append({"symbol": sym, "path": os.path.join(reports_dir, existing[0]),
                            "status": "⏭️ Skipped (exists)", "kb": kb})
            continue

        print(f"\n{'─'*58}")
        print(f"  [{i}/{total}]  ▶  {sym}  "
              f"(elapsed: {(datetime.now()-t_start).seconds}s)")
        print(f"{'─'*58}")

        try:
            plt.close("all")
            path = analyze_stock(sym, output_dir=reports_dir)
            kb   = os.path.getsize(path) // 1024
            results.append({"symbol": sym, "path": path, "status": "✅ OK", "kb": kb})
            print(f"  ✅ {sym}: {kb} KB → {os.path.basename(path)}")
        except Exception as e:
            err = str(e).split('\n')[0][:70]
            print(f"  ❌ {sym}: {err}")
            results.append({"symbol": sym, "path": None,
                            "status": f"❌ {err[:55]}", "kb": 0})

        plt.close("all")
        gc.collect()

        ok  = sum(1 for r in results if "✅" in r["status"])
        err = sum(1 for r in results if "❌" in r["status"])
        skp = sum(1 for r in results if "⏭️" in r["status"])
        lines = [
            f"BATCH SUMMARY — updated {datetime.now().strftime('%d %b %Y %H:%M')}",
            f"Progress: {i}/{total}  OK={ok}  Failed={err}  Skipped={skp}",
            f"Folder: {os.path.abspath(reports_dir)}",
            "─" * 55,
        ]
        for r in results:
            lines.append(f"  {r['status'][:2]}  {r['symbol']:15s}  "
                         f"{r['kb']:4d}KB  "
                         f"{os.path.basename(r['path']) if r['path'] else 'FAILED'}")
        try:
            with open(summary_path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))
        except Exception:
            pass

        if i < total:
            print(f"  ⏳ {delay_seconds}s before next stock…")
            time.sleep(delay_seconds)

    elapsed = (datetime.now() - t_start).seconds
    ok  = sum(1 for r in results if "✅" in r["status"])
    err = sum(1 for r in results if "❌" in r["status"])
    skp = sum(1 for r in results if "⏭️" in r["status"])
    print(f"\n{'═'*58}")
    print(f"  BATCH COMPLETE — {total} stocks in {elapsed}s")
    print(f"  ✅ OK: {ok}   ❌ Failed: {err}   ⏭️ Skipped: {skp}")
    print(f"  📁 Reports: {os.path.abspath(reports_dir)}")
    print(f"  📝 Summary: {summary_path}")
    print("═" * 58)

    try:
        from google.colab import files
        print(f"\n  📥 Colab: download individual files from the Files panel")
    except ImportError:
        pass

    return results


# ════════════════════════════════════════════════════════════════════════════
# ▼▼▼  EDIT BELOW AND RUN  ▼▼▼
# ════════════════════════════════════════════════════════════════════════════

# ── SINGLE STOCK ─────────────────────────────────────────────────────────────
STOCK_SYMBOL = "WIPRO"      # ← change to any NSE symbol
OUTPUT_DIR   = "."          # ← "." for Jupyter/local  |  "/content" for Colab

analyze_stock(STOCK_SYMBOL, output_dir=OUTPUT_DIR)


# ── MULTIPLE STOCKS ───────────────────────────────────────────────────────────
# Uncomment below to run batch mode:

# STOCK_LIST = ["ABCAPITAL","APLAPOLLO","ASHOKLEY","AUBANK","BHARATFORG","BSE",
#               "CUMMINSIND","FEDERALBNK","GLENMARK","HINDPETRO","INDIANB",
#               "INDUSTOWER","JBCHEPHARM","JINDALSTEL","JSL","KEI","LAURUSLABS"]
#
# analyze_multiple_stocks(
#     symbols       = STOCK_LIST,
#     output_dir    = OUTPUT_DIR,
#     folder_name   = "My_Stock_Reports",
#     delay_seconds = 5,
# )
