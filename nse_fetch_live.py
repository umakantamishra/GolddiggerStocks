#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════════════════╗
║         NSE OPTIONS LIVE DATA FETCHER & ANALYZER v7.0                      ║
║  Black-Scholes Greeks | GEX | VIX | Signals | P&L | Auto-HTML Update       ║
╚══════════════════════════════════════════════════════════════════════════════╝

USAGE:
  python nse_fetch_live.py                          # Interactive mode
  python nse_fetch_live.py --symbol NIFTY           # Fetch NIFTY live
  python nse_fetch_live.py --symbol BANKNIFTY       # Fetch BANKNIFTY live
  python nse_fetch_live.py --symbol NIFTY --expiry 27-03-2026
  python nse_fetch_live.py --csv path/to/chain.csv  # From local CSV
  python nse_fetch_live.py --loop 5                 # Auto-refresh every 5 min

DEPENDENCIES:
  pip install pandas openpyxl requests

NSE Data Source: nseindia.com (public API, no auth needed during market hours)
"""

import sys, os, math, json, time, argparse, csv, random
from datetime import datetime, date, timedelta
from pathlib import Path

# ─── Dependency check ─────────────────────────────────────────────────────────
try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("❌ Missing: pip install pandas openpyxl")
    sys.exit(1)

try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False
    print("⚠️  requests not found. Install with: pip install requests")
    print("   Live fetch disabled. Use --csv for local file mode.\n")

# ─── Config ───────────────────────────────────────────────────────────────────
RAW_DATA_DIR = Path(__file__).parent / "NSE_raw_data"
RAW_DATA_DIR.mkdir(exist_ok=True)

NSE_BASE_URL = "https://www.nseindia.com"
NSE_OPTION_URL = "https://www.nseindia.com/api/option-chain-indices?symbol={symbol}"
NSE_VIX_URL    = "https://www.nseindia.com/api/allIndices"

SESSION_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Referer": "https://www.nseindia.com/",
    "X-Requested-With": "XMLHttpRequest",
    "Connection": "keep-alive",
}

LOT_SIZES = {
    "NIFTY": 75, "BANKNIFTY": 35, "FINNIFTY": 65,
    "MIDCPNIFTY": 120, "SENSEX": 20, "BANKEX": 15,
}

RF_RATE = 6.5  # India risk-free rate %

# ─── Black-Scholes Core ───────────────────────────────────────────────────────
def _norm_cdf(x):
    return 0.5 * (1 + math.erf(x / math.sqrt(2)))

def _norm_pdf(x):
    return math.exp(-0.5 * x * x) / math.sqrt(2 * math.pi)

def _bs_d1(S, K, T, r, sigma):
    if T <= 0 or sigma <= 0 or S <= 0 or K <= 0:
        return 0.0
    return (math.log(S / K) + (r + 0.5 * sigma**2) * T) / (sigma * math.sqrt(T))

def _bs_d2(S, K, T, r, sigma):
    return _bs_d1(S, K, T, r, sigma) - sigma * math.sqrt(max(T, 1e-9))

def bs_price(S, K, T, r, sigma, is_call=True):
    if T <= 0:
        return max(0, S - K) if is_call else max(0, K - S)
    d1 = _bs_d1(S, K, T, r, sigma)
    d2 = _bs_d2(S, K, T, r, sigma)
    if is_call:
        return S * _norm_cdf(d1) - K * math.exp(-r * T) * _norm_cdf(d2)
    return K * math.exp(-r * T) * _norm_cdf(-d2) - S * _norm_cdf(-d1)

def calc_all_greeks(S, K, T, r, sigma, is_call=True):
    T = max(T, 1e-9)
    sigma = max(sigma, 0.001)
    d1 = _bs_d1(S, K, T, r, sigma)
    d2 = _bs_d2(S, K, T, r, sigma)
    nd1 = _norm_cdf(d1)
    npd1 = _norm_pdf(d1)
    price = bs_price(S, K, T, r, sigma, is_call)
    delta = nd1 if is_call else (nd1 - 1)
    gamma = npd1 / (S * sigma * math.sqrt(T))
    theta_raw = (-(S * npd1 * sigma) / (2 * math.sqrt(T)))
    if is_call:
        theta = (theta_raw - r * K * math.exp(-r * T) * _norm_cdf(d2)) / 365
    else:
        theta = (theta_raw + r * K * math.exp(-r * T) * _norm_cdf(-d2)) / 365
    vega  = S * npd1 * math.sqrt(T) * 0.01
    rho   = (K * T * math.exp(-r * T) * (_norm_cdf(d2) if is_call else -_norm_cdf(-d2))) / 100
    itm_prob = _norm_cdf(d2) * 100 if is_call else _norm_cdf(-d2) * 100
    bkeven = (K + price) if is_call else (K - price)
    return {
        "price":    round(price, 4),
        "delta":    round(delta, 6),
        "gamma":    round(gamma, 8),
        "theta":    round(theta, 4),
        "vega":     round(vega, 4),
        "rho":      round(rho, 4),
        "itm_prob": round(itm_prob, 2),
        "breakeven":round(bkeven, 2),
    }

# ─── GEX & Max Pain ──────────────────────────────────────────────────────────
def calc_gex(oi, gamma, S, lot_size):
    return round(oi * gamma * S * S * 0.01 * lot_size / 1e7, 4)

def calc_max_pain(strikes, ce_oi, pe_oi):
    best_strike, min_loss = None, float("inf")
    for K_test in strikes:
        loss = (sum(oi * max(K_test - K, 0) for K, oi in zip(strikes, ce_oi)) +
                sum(oi * max(K - K_test, 0) for K, oi in zip(strikes, pe_oi)))
        if loss < min_loss:
            min_loss = loss
            best_strike = K_test
    return best_strike

# ─── VIX Analysis ────────────────────────────────────────────────────────────
def vix_zone(vix):
    if   vix < 10:  return ("ULTRA LOW",  "💚 BEST BUY",  True,  "Aggressive OTM calls")
    elif vix < 15:  return ("LOW",        "💚 EXCELLENT", True,  "Buy ATM CE/OTM Calls")
    elif vix < 20:  return ("NORMAL",     "🟢 GOOD",      True,  "ATM straddle / CE buy")
    elif vix < 25:  return ("ELEVATED",   "🟡 CAUTION",   False, "Spreads / wait for dip")
    elif vix < 30:  return ("HIGH",       "🔴 AVOID BUY", False, "Iron condor / sell premium")
    else:           return ("EXTREME",    "🚨 PANIC",     False, "Wait / hedge only")

# ─── Signal Generator ────────────────────────────────────────────────────────
def generate_signal(delta, iv_pct, oi, chng_oi, spot_diff, vix, ce_pe="CE"):
    score = 0
    reasons = []

    # Delta quality
    ad = abs(delta)
    if 0.35 <= ad <= 0.55:
        score += 2; reasons.append("✅ ATM delta")
    elif 0.20 <= ad < 0.35:
        score += 1; reasons.append("✅ Near ATM")
    elif ad < 0.15:
        score -= 1; reasons.append("⚠️ Deep OTM")

    # IV quality
    if   iv_pct < 15:  score += 2; reasons.append("✅ IV cheap")
    elif iv_pct < 20:  score += 1; reasons.append("✅ IV fair")
    elif iv_pct > 30:  score -= 1; reasons.append("❌ IV expensive")

    # OI strength
    if oi > 5_000_000: score += 1; reasons.append("✅ High OI")
    elif oi < 500_000:  score -= 1; reasons.append("⚠️ Low OI")

    # OI change (fresh positions)
    if chng_oi > 0:    score += 1; reasons.append("✅ Fresh OI build")
    else:               score -= 1; reasons.append("⚠️ OI unwinding")

    # VIX alignment
    zone, _, buy_ok, _ = vix_zone(vix)
    if buy_ok:         score += 1; reasons.append("✅ VIX ok")
    else:               score -= 1; reasons.append("❌ VIX high")

    # Spot proximity
    if abs(spot_diff) <= 100:   score += 1; reasons.append("✅ ATM zone")
    elif abs(spot_diff) > 500:  score -= 1; reasons.append("⚠️ Deep OTM")

    score = max(0, min(score, 8))
    conf  = round(score / 8 * 100)

    if score >= 6:   sig = f"🟢 STRONG BUY {ce_pe}"
    elif score >= 4: sig = f"🟡 BUY {ce_pe} (moderate)"
    elif score >= 2: sig = f"🟠 WEAK {ce_pe} signal"
    else:            sig = f"🔴 AVOID {ce_pe}"

    return sig, score, conf, "; ".join(reasons)

# ─── NSE Live Fetch ───────────────────────────────────────────────────────────
def get_nse_session():
    if not HAS_REQUESTS:
        return None
    s = requests.Session()
    s.headers.update(SESSION_HEADERS)
    
    # Improved warm-up
    warmup_urls = [
        "https://www.nseindia.com",
        "https://www.nseindia.com/market-data/live-equity-market",
        "https://www.nseindia.com/option-chain"
    ]
    
    for attempt in range(3):
        try:
            for url in warmup_urls:
                r = s.get(url, timeout=12, allow_redirects=True)
                time.sleep(random.uniform(0.5, 1.5))
            
            # Verify with a small API call
            r = s.get("https://www.nseindia.com/api/option-chain-contract-info?symbol=NIFTY", timeout=10)
            if r.status_code == 200:
                print(f"  ✅ NSE session ready (cookies: {len(s.cookies)})")
                return s
            elif r.status_code in (403, 429):
                print(f"  ⚠️  NSE blocked (HTTP {r.status_code}), retrying {attempt+1}/3...")
                time.sleep(3 * (attempt + 1))
        except Exception as e:
            print(f"  ⚠️  Session attempt {attempt+1}: {e}")
            time.sleep(2)
    return s

def fetch_live_vix(session):
    try:
        r = session.get(NSE_VIX_URL, timeout=10)
        data = r.json()
        for item in data.get("data", []):
            if item.get("index") == "INDIA VIX":
                return round(float(item.get("last", 0)), 2)
    except Exception as e:
        # Fallback to general indices if VIX fails
        try:
            r = session.get("https://www.nseindia.com/api/allIndices", timeout=10)
            data = r.json()
            for item in data.get("data", []):
                if "VIX" in item.get("index", "").upper():
                    return round(float(item.get("last", 0)), 2)
        except: pass
    return None

def fetch_live_chain(symbol="NIFTY", expiry_date=None, session=None, type_override=None):
    if not HAS_REQUESTS:
        return None, None, None
    if session is None:
        session = get_nse_session()
    
    # Handle indices vs equities
    ALL_INDICES = ["NIFTY", "BANKNIFTY", "FINNIFTY", "MIDCPNIFTY", "SENSEX", "BANKEX"]
    stype = type_override or ("indices" if symbol.upper() in ALL_INDICES else "equities")
    
    # Try different endpoints
    urls = [
        f"https://www.nseindia.com/api/option-chain-v3?type={stype.capitalize()}&symbol={symbol.upper()}&expiry={expiry_date}" if expiry_date else None,
        f"https://www.nseindia.com/api/option-chain-{stype}?symbol={symbol.upper()}"
    ]
    urls = [u for u in urls if u]
    
    data = None
    for url in urls:
        for attempt in range(3):
            try:
                r = session.get(url, timeout=15)
                if r.status_code == 200:
                    if len(r.content) > 500: # Not a block page
                        data = r.json()
                        break
                elif r.status_code in (403, 429):
                    time.sleep(2)
            except:
                pass
        if data: break

    # Proxy fallback if still no data
    if data is None:
        print("  🔀 Direct failed — trying proxy...")
        PROXIES = [
            "https://api.allorigins.win/raw?url=",
            "https://corsproxy.io/?",
        ]
        for url in urls:
            for proxy in PROXIES:
                try:
                    import urllib.parse
                    target = proxy + urllib.parse.quote(url, safe="")
                    pr = requests.get(target, timeout=15)
                    if pr.status_code == 200:
                        data = pr.json()
                        print(f"  ✅ Got data via proxy")
                        break
                except: pass
            if data: break

    if data is None:
        print(f"  ❌ All fetch methods failed")
        return None, None, None

    records = data.get("records", {})
    expiry_dates = records.get("expiryDates", [])
    spot = records.get("underlyingValue", 0)
    all_data = records.get("data", [])
    timestamp = records.get("timestamp", "")

    if not expiry_dates:
        print("  ❌ No expiry dates in response")
        return None, None, None

    # Pick expiry
    if expiry_date:
        chosen = expiry_date
    else:
        chosen = expiry_dates[0]  # Nearest expiry
        print(f"  📅 Using nearest expiry: {chosen}")

    print(f"  📅 Available expiries: {expiry_dates[:6]}")

    rows = []
    for item in all_data:
        if item.get("expiryDate") != chosen:
            continue
        K = item.get("strikePrice", 0)
        ce = item.get("CE", {})
        pe = item.get("PE", {})
        rows.append({
            "STRIKE":    K,
            "CE_OI":     ce.get("openInterest", 0),
            "CE_COI":    ce.get("changeinOpenInterest", 0),
            "CE_VOL":    ce.get("totalTradedVolume", 0),
            "CE_IV":     ce.get("impliedVolatility", 0),
            "CE_LTP":    ce.get("lastPrice", 0),
            "CE_CHNG":   ce.get("change", 0),
            "CE_BID":    ce.get("bidprice", 0),
            "CE_ASK":    ce.get("askPrice", 0),
            "PE_OI":     pe.get("openInterest", 0),
            "PE_COI":    pe.get("changeinOpenInterest", 0),
            "PE_VOL":    pe.get("totalTradedVolume", 0),
            "PE_IV":     pe.get("impliedVolatility", 0),
            "PE_LTP":    pe.get("lastPrice", 0),
            "PE_CHNG":   pe.get("change", 0),
            "PE_BID":    pe.get("bidprice", 0),
            "PE_ASK":    pe.get("askPrice", 0),
        })

    df = pd.DataFrame(rows).sort_values("STRIKE").reset_index(drop=True)
    return df, float(spot), {"expiry": chosen, "timestamp": timestamp, "all_expiries": expiry_dates}

def load_csv_chain(csv_path):
    df = pd.read_csv(csv_path)
    # Normalize common column name variants
    col_map = {
        "OI": "CE_OI", "CHNG IN OI": "CE_COI", "VOLUME": "CE_VOL",
        "IV": "CE_IV", "LTP": "CE_LTP", "CHNG": "CE_CHNG",
        "BID QTY": "CE_BIDQTY", "BID": "CE_BID", "ASK": "CE_ASK",
        "ASK QTY": "CE_ASKQTY", "STRIKE PRICE": "STRIKE",
    }
    for old, new in col_map.items():
        if old in df.columns:
            df = df.rename(columns={old: new})
    return df

# ─── Main Analysis Engine ─────────────────────────────────────────────────────
def analyze_chain(df, spot, vix, expiry_str, rf=6.5, lot_size=75):
    # Parse expiry
    for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y"):
        try:
            expiry_dt = datetime.strptime(expiry_str, fmt)
            break
        except ValueError:
            pass
    # Guard: always assign valid date
    if expiry_dt is None:
        expiry_dt = datetime.now() + timedelta(days=7)
    if expiry_dt is None:
        expiry_dt = datetime.now() + timedelta(days=7)

    dte = max((expiry_dt.date() - date.today()).days, 0)
    T   = max(dte, 0.001) / 365
    r   = rf / 100

    results = []
    for _, row in df.iterrows():
        K = float(row.get("STRIKE", 0))
        if K <= 0:
            continue

        ce_iv  = float(row.get("CE_IV", 0) or 0) / 100
        pe_iv  = float(row.get("PE_IV", 0) or 0) / 100
        sigma  = vix / 100
        ce_sig_val = ce_iv if ce_iv > 0.01 else sigma
        pe_sig_val = pe_iv if pe_iv > 0.01 else sigma

        ce_g = calc_all_greeks(spot, K, T, r, ce_sig_val, True)
        pe_g = calc_all_greeks(spot, K, T, r, pe_sig_val, False)

        ce_oi  = float(row.get("CE_OI", 0) or 0)
        pe_oi  = float(row.get("PE_OI", 0) or 0)
        ce_coi = float(row.get("CE_COI", 0) or 0)
        pe_coi = float(row.get("PE_COI", 0) or 0)
        ce_ltp = float(row.get("CE_LTP", 0) or 0)
        pe_ltp = float(row.get("PE_LTP", 0) or 0)

        ce_gex = calc_gex(ce_oi, ce_g["gamma"], spot, lot_size)
        pe_gex = calc_gex(pe_oi, pe_g["gamma"], spot, lot_size)
        net_gex = round(ce_gex - pe_gex, 4)

        spot_diff = round(K - spot, 0)
        atm_label = "🎯ATM" if abs(spot_diff) <= 50 else ("ITM" if K < spot else "OTM")

        ce_sig, ce_sc, ce_cf, ce_rsn = generate_signal(
            ce_g["delta"], float(row.get("CE_IV", 0) or vix),
            ce_oi, ce_coi, spot_diff, vix, "CE")
        pe_sig, pe_sc, pe_cf, pe_rsn = generate_signal(
            abs(pe_g["delta"]), float(row.get("PE_IV", 0) or vix),
            pe_oi, pe_coi, spot_diff, vix, "PE")

        results.append({
            # CE side
            "CE_OI":     ce_oi,
            "CE_COI":    ce_coi,
            "CE_VOL":    float(row.get("CE_VOL", 0) or 0),
            "CE_IV":     float(row.get("CE_IV", 0) or 0),
            "CE_LTP":    ce_ltp,
            "CE_Delta":  ce_g["delta"],
            "CE_Gamma":  ce_g["gamma"],
            "CE_Theta":  ce_g["theta"],
            "CE_Vega":   ce_g["vega"],
            "CE_Breakeven": ce_g["breakeven"],
            "CE_ITMProb":ce_g["itm_prob"],
            "CE_GEX_Cr": ce_gex,
            "CE_Score":  ce_sc,
            "CE_Signal": ce_sig,
            "CE_Conf%":  ce_cf,
            "CE_Reason": ce_rsn,
            # Centre
            "STRIKE":    K,
            "Spot_Diff": spot_diff,
            "ATM":       atm_label,
            "DTE":       dte,
            "NET_GEX":   net_gex,
            # PE side
            "PE_Score":  pe_sc,
            "PE_Signal": pe_sig,
            "PE_Conf%":  pe_cf,
            "PE_Reason": pe_rsn,
            "PE_GEX_Cr": pe_gex,
            "PE_ITMProb":pe_g["itm_prob"],
            "PE_Breakeven":pe_g["breakeven"],
            "PE_Vega":   pe_g["vega"],
            "PE_Theta":  pe_g["theta"],
            "PE_Gamma":  pe_g["gamma"],
            "PE_Delta":  pe_g["delta"],
            "PE_LTP":    pe_ltp,
            "PE_IV":     float(row.get("PE_IV", 0) or 0),
            "PE_VOL":    float(row.get("PE_VOL", 0) or 0),
            "PE_COI":    pe_coi,
            "PE_OI":     pe_oi,
        })

    out = pd.DataFrame(results)
    if out.empty:
        return out, {}

    # Key levels
    ce_oi_list = out["CE_OI"].tolist()
    pe_oi_list = out["PE_OI"].tolist()
    strike_list = out["STRIKE"].tolist()

    total_ce_oi = sum(ce_oi_list)
    total_pe_oi = sum(pe_oi_list)
    pcr = round(total_pe_oi / max(total_ce_oi, 1), 3)

    max_pain_k = calc_max_pain(strike_list, ce_oi_list, pe_oi_list)
    ce_wall_k  = out.loc[out["CE_OI"].idxmax(), "STRIKE"]
    pe_wall_k  = out.loc[out["PE_OI"].idxmax(), "STRIKE"]

    sigma_use  = vix / 100
    move_1sd   = round(spot * sigma_use * math.sqrt(T), 0)
    gamma_flip = out.loc[out["NET_GEX"].abs().idxmin(), "STRIKE"]

    best_ce_row = out.nlargest(1, "CE_Score").iloc[0]
    best_pe_row = out.nlargest(1, "PE_Score").iloc[0]

    meta = {
        "spot": spot, "vix": vix, "dte": dte,
        "expiry": expiry_str, "lot_size": lot_size,
        "pcr": pcr,
        "max_pain": max_pain_k,
        "ce_wall": ce_wall_k,
        "pe_wall": pe_wall_k,
        "move_1sd": move_1sd,
        "up_1sd": spot + move_1sd,
        "dn_1sd": spot - move_1sd,
        "total_ce_oi": total_ce_oi,
        "total_pe_oi": total_pe_oi,
        "gamma_flip": gamma_flip,
        "best_ce_strike": best_ce_row["STRIKE"],
        "best_ce_signal": best_ce_row["CE_Signal"],
        "best_ce_conf":   best_ce_row["CE_Conf%"],
        "best_pe_strike": best_pe_row["STRIKE"],
        "best_pe_signal": best_pe_row["PE_Signal"],
        "best_pe_conf":   best_pe_row["PE_Conf%"],
        "vix_zone":       vix_zone(vix),
        "market_bias":    "BULLISH" if pcr > 1.2 else ("BEARISH" if pcr < 0.8 else "NEUTRAL"),
        "timestamp":      datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
    }
    return out, meta

# ─── Save to Excel ────────────────────────────────────────────────────────────
def save_to_excel(df, meta, symbol="NIFTY"):
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    fname = RAW_DATA_DIR / f"{symbol}_chain_{ts}.xlsx"

    wb = openpyxl.Workbook()

    # ── Sheet 1: RAW DATA ──
    ws_raw = wb.active
    ws_raw.title = "RAW_CHAIN"
    ws_raw.sheet_properties.tabColor = "1F6B4A"

    hdr_fill = PatternFill("solid", fgColor="1a1a2e")
    hdr_font = Font(bold=True, color="FFFFFF", size=10, name="Arial")
    atm_fill = PatternFill("solid", fgColor="1a472a")
    ce_fill   = PatternFill("solid", fgColor="0d3b59")
    pe_fill   = PatternFill("solid", fgColor="4a1a0a")
    ctr_fill  = PatternFill("solid", fgColor="2d2d2d")

    cols = list(df.columns)
    for ci, col in enumerate(cols, 1):
        c = ws_raw.cell(1, ci, col)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws_raw.column_dimensions[get_column_letter(ci)].width = 14

    for ri, (_, row) in enumerate(df.iterrows(), 2):
        is_atm = str(row.get("ATM", "")).startswith("🎯")
        for ci, col in enumerate(cols, 1):
            val = row[col]
            if hasattr(val, "item"):
                val = val.item()
            c = ws_raw.cell(ri, ci, val)
            c.alignment = Alignment(horizontal="center")
            c.font = Font(name="Arial", size=9)
            if is_atm:
                c.fill = atm_fill
                c.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")

    # ── Sheet 2: SIGNALS ──
    ws_sig = wb.create_sheet("SIGNALS")
    ws_sig.sheet_properties.tabColor = "FFD700"
    sig_hdrs = ["STRIKE","ATM","CE_Signal","CE_Score","CE_Conf%","CE_Reason",
                "PE_Signal","PE_Score","PE_Conf%","PE_Reason","NET_GEX"]
    for ci, h in enumerate(sig_hdrs, 1):
        c = ws_sig.cell(1, ci, h)
        c.font = hdr_font; c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")
        ws_sig.column_dimensions[get_column_letter(ci)].width = 20

    buy_fill  = PatternFill("solid", fgColor="1a472a")
    sell_fill = PatternFill("solid", fgColor="4a1a0a")
    neut_fill = PatternFill("solid", fgColor="3a3a1a")

    for ri, (_, row) in enumerate(df.iterrows(), 2):
        for ci, col in enumerate(sig_hdrs, 1):
            val = row.get(col, "")
            if hasattr(val, "item"): val = val.item()
            c = ws_sig.cell(ri, ci, val)
            c.alignment = Alignment(horizontal="center", wrap_text=True)
            c.font = Font(name="Arial", size=9, color="FFFFFF")
            score = row.get("CE_Score", 0)
            if score >= 6:   c.fill = buy_fill
            elif score <= 2: c.fill = sell_fill
            else:             c.fill = neut_fill

    # ── Sheet 3: SUMMARY ──
    ws_sum = wb.create_sheet("SUMMARY")
    ws_sum.sheet_properties.tabColor = "4169E1"
    ws_sum["A1"] = f"NSE {symbol} Options Analysis — {meta.get('timestamp', '')}"
    ws_sum["A1"].font = Font(bold=True, size=14, name="Arial", color="4169E1")
    ws_sum.merge_cells("A1:D1")

    summary_rows = [
        ("", ""),
        ("📌 MARKET PARAMETERS", ""),
        ("Spot Price", meta.get("spot")),
        ("India VIX%", meta.get("vix")),
        ("DTE", meta.get("dte")),
        ("Expiry", meta.get("expiry")),
        ("Lot Size", meta.get("lot_size")),
        ("", ""),
        ("📊 KEY LEVELS", ""),
        ("PCR", meta.get("pcr")),
        ("Max Pain", meta.get("max_pain")),
        ("CE Wall (Resistance)", meta.get("ce_wall")),
        ("PE Wall (Support)", meta.get("pe_wall")),
        ("1σ Move ±", meta.get("move_1sd")),
        ("Up Target (1σ)", meta.get("up_1sd")),
        ("Down Target (1σ)", meta.get("dn_1sd")),
        ("Gamma Flip", meta.get("gamma_flip")),
        ("", ""),
        ("🎯 BEST SIGNALS", ""),
        ("Best CE Strike", meta.get("best_ce_strike")),
        ("Best CE Signal", meta.get("best_ce_signal")),
        ("Best CE Confidence", f"{meta.get('best_ce_conf', 0)}%"),
        ("Best PE Strike", meta.get("best_pe_strike")),
        ("Best PE Signal", meta.get("best_pe_signal")),
        ("Best PE Confidence", f"{meta.get('best_pe_conf', 0)}%"),
        ("", ""),
        ("🌡️ VIX & BIAS", ""),
        ("VIX Zone", meta.get("vix_zone", ("",))[0] if meta.get("vix_zone") else ""),
        ("Buy Status", meta.get("vix_zone", ("","","",))[1] if meta.get("vix_zone") else ""),
        ("Market Bias", meta.get("market_bias")),
    ]

    key_fill  = PatternFill("solid", fgColor="1a1a2e")
    val_fill  = PatternFill("solid", fgColor="0d0d1a")
    sect_fill = PatternFill("solid", fgColor="14213d")

    for ri, (k, v) in enumerate(summary_rows, 3):
        ck = ws_sum.cell(ri, 1, k)
        cv = ws_sum.cell(ri, 2, v if v is not None else "")
        ws_sum.column_dimensions["A"].width = 30
        ws_sum.column_dimensions["B"].width = 28
        if k.startswith("📌") or k.startswith("📊") or k.startswith("🎯") or k.startswith("🌡️"):
            ck.font = Font(bold=True, name="Arial", size=10, color="FFD700")
            ck.fill = sect_fill
            cv.fill = sect_fill
        elif k:
            ck.font = Font(name="Arial", size=9, color="AAAAFF")
            cv.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
            ck.fill = key_fill
            cv.fill = val_fill
        ck.alignment = Alignment(horizontal="left")
        cv.alignment = Alignment(horizontal="right")

    wb.save(fname)
    print(f"\n  ✅ Excel saved: {fname}")

    # Also save a master CSV for HTML dashboard to read
    csv_path = RAW_DATA_DIR / f"{symbol}_latest.csv"
    df.to_csv(csv_path, index=False)
    meta_path = RAW_DATA_DIR / f"{symbol}_meta.json"
    # Convert non-serializable types
    meta_clean = {}
    for k, v in meta.items():
        if isinstance(v, (int, float, str, bool, list, tuple)):
            meta_clean[k] = v if not isinstance(v, tuple) else list(v)
        else:
            meta_clean[k] = str(v)
    with open(meta_path, "w") as f:
        json.dump(meta_clean, f, indent=2)
    print(f"  ✅ CSV saved:   {csv_path}")
    print(f"  ✅ Meta saved:  {meta_path}")
    return fname

# ─── Console Report ───────────────────────────────────────────────────────────
def print_report(df, meta, symbol="NIFTY"):
    vzone = meta.get("vix_zone", ("", "", False, ""))
    print(f"\n{'═'*70}")
    print(f"  🎯 NSE {symbol} OPTION CHAIN ANALYSIS — {meta.get('timestamp','')}")
    print(f"{'═'*70}")
    print(f"  Spot: {meta['spot']:.2f}  |  VIX: {meta['vix']:.2f}% ({vzone[0]})  |  DTE: {meta['dte']}")
    print(f"  Expiry: {meta['expiry']}  |  Lot: {meta['lot_size']}  |  RF: {RF_RATE}%")
    print(f"\n  📊 KEY LEVELS:")
    print(f"    PCR:        {meta['pcr']:.3f}  →  {meta['market_bias']}")
    print(f"    Max Pain:   {meta['max_pain']:.0f}")
    print(f"    CE Wall:    {meta['ce_wall']:.0f}  (resistance)")
    print(f"    PE Wall:    {meta['pe_wall']:.0f}  (support)")
    print(f"    1σ Range:   {meta['dn_1sd']:.0f} — {meta['up_1sd']:.0f}  (±{meta['move_1sd']:.0f})")
    print(f"    Gamma Flip: {meta['gamma_flip']:.0f}")
    print(f"\n  🎯 BEST SIGNALS:")
    print(f"    CE: {meta['best_ce_signal']} @ {meta['best_ce_strike']:.0f}  ({meta['best_ce_conf']}% conf)")
    print(f"    PE: {meta['best_pe_signal']} @ {meta['best_pe_strike']:.0f}  ({meta['best_pe_conf']}% conf)")
    print(f"\n  🌡️  VIX: {vzone[1]}  →  {vzone[3]}")
    print(f"{'═'*70}")

    # Print ATM +/- 5 strikes
    atm_df = df[df["ATM"].str.startswith("🎯", na=False)]
    if not atm_df.empty:
        atm_idx = atm_df.index[0]
    else:
        atm_idx = (df["STRIKE"] - meta["spot"]).abs().idxmin()

    lo = max(0, atm_idx - 5)
    hi = min(len(df), atm_idx + 6)
    sub = df.iloc[lo:hi]

    print(f"\n  {'CE SIG':<22} {'CE Δ':>7} {'CE θ':>7} {'CE ν':>7} {'STRIKE':>8} {'PE SIG':<22} {'PE Δ':>7} {'PE θ':>7} {'NET GEX':>9}")
    print(f"  {'─'*100}")
    for _, r in sub.iterrows():
        atm_mark = " ◀ATM" if str(r.get("ATM","")).startswith("🎯") else "     "
        print(f"  {str(r['CE_Signal']):<22} {r['CE_Delta']:>7.4f} {r['CE_Theta']:>7.3f} {r['CE_Vega']:>7.3f} "
              f"{r['STRIKE']:>8.0f}{atm_mark}  {str(r['PE_Signal']):<22} {r['PE_Delta']:>7.4f} {r['PE_Theta']:>7.3f} "
              f"{r['NET_GEX']:>9.4f}")
    print(f"\n{'═'*70}\n")

# ─── Main ─────────────────────────────────────────────────────────────────────
def run(args):
    symbol    = args.symbol.upper() if hasattr(args, "symbol") and args.symbol else "NIFTY"
    lot_size  = LOT_SIZES.get(symbol, 75)
    rf        = args.rf if hasattr(args, "rf") and args.rf else RF_RATE

    print(f"\n{'═'*55}")
    print(f"  📡 NSE OPTIONS LIVE ANALYZER v7.0")
    print(f"  Symbol: {symbol}  |  Lot: {lot_size}")
    print(f"{'═'*55}\n")

    # Fetch or load data
    if hasattr(args, "csv") and args.csv:
        print(f"  📂 Loading CSV: {args.csv}")
        df_raw = load_csv_chain(args.csv)
        spot   = float(input("  Spot price: ") if not (hasattr(args,"spot") and args.spot) else args.spot)
        vix    = float(input("  India VIX%: ") if not (hasattr(args,"vix") and args.vix) else args.vix)
        expiry = args.expiry if (hasattr(args,"expiry") and args.expiry) else input("  Expiry (DD-MMM-YYYY): ")
    else:
        if not HAS_REQUESTS:
            print("  ❌ requests not installed. Use --csv mode or: pip install requests")
            return

        print(f"  🌐 Fetching live data from NSE...")
        session = get_nse_session()
        vix = fetch_live_vix(session)
        if vix:
            print(f"  ✅ India VIX: {vix}%")
        else:
            print(f"  ⚠️  VIX fetch failed. Using default 18.5")
            vix = 18.5

        expiry_arg = args.expiry if (hasattr(args,"expiry") and args.expiry) else None
        df_raw, spot, chain_meta = fetch_live_chain(symbol, expiry_arg, session)
        if df_raw is None or df_raw.empty:
            print("  ❌ Failed to fetch chain. Try --csv mode.")
            return
        expiry = chain_meta["expiry"]
        print(f"  ✅ Spot: {spot:.2f}")
        print(f"  ✅ {len(df_raw)} strikes loaded")

    # Analyze
    print(f"\n  ⚙️  Running analysis...")
    df_out, meta = analyze_chain(df_raw, spot, vix, expiry, rf, lot_size)
    if df_out.empty:
        print("  ❌ Analysis returned no data")
        return

    print_report(df_out, meta, symbol)
    save_to_excel(df_out, meta, symbol)
    print(f"\n  ✅ Done! Open NSE_Options_Dashboard.html in browser for full view.\n")

def main():
    parser = argparse.ArgumentParser(description="NSE Options Live Analyzer v7.0")
    parser.add_argument("--symbol",  default="NIFTY",  help="NIFTY / BANKNIFTY / FINNIFTY")
    parser.add_argument("--expiry",  default="",       help="Expiry date e.g. 27-Mar-2026")
    parser.add_argument("--spot",    type=float,       help="Spot price (optional override)")
    parser.add_argument("--vix",     type=float,       help="India VIX percent")
    parser.add_argument("--rf",      type=float,       default=RF_RATE, help="Risk-free rate percent")
    parser.add_argument("--csv",     default="",       help="Local CSV file path")
    parser.add_argument("--loop",    type=int,         default=0, help="Auto-refresh minutes (0=once)")
    args = parser.parse_args()

    if args.loop > 0:
        print(f"  🔄 Auto-refresh every {args.loop} minutes. Ctrl+C to stop.")
        while True:
            try:
                run(args)
                print(f"  ⏳ Next fetch in {args.loop} minutes...")
                time.sleep(args.loop * 60)
            except KeyboardInterrupt:
                print("\n  🛑 Stopped by user.")
                break
    else:
        run(args)

if __name__ == "__main__":
    main()
