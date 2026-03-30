#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════════════╗
║  NSE Options Local Server v3.1  —  Full-Stack Data Engine               ║
╠══════════════════════════════════════════════════════════════════════════╣
║  ✅ Local HTTP server — zero CORS, instant response                      ║
║  ✅ Smart cookie/session management (auto-refresh on 403)                ║
║  ✅ Rotating User-Agent pool (Chrome 129-131, Firefox, Safari)          ║
║  ✅ Cloudscraper bypass (pip install cloudscraper) — optional           ║
║  ✅ Dynamic sec-ch-ua fingerprinting per UA                              ║
║  ✅ Exponential backoff + 5-retry with smart block detection             ║
║  ✅ Off-market fetch with user confirmation flag                         ║
║  ✅ Manual fetch always available (--force flag)                         ║
║  ✅ Intraday screener — buy + sell signals, ranked                       ║
║  ✅ Multi-symbol fetch in one request                                    ║
║  ✅ Snapshot history (500 points per symbol)                             ║
║  ✅ Auto-refresh during market hours only                                ║
║  ✅ After-hours works with ?force=true query param                       ║
║  ✅ Excel + JSON save on every fetch                                     ║
╠══════════════════════════════════════════════════════════════════════════╣
║  INSTALL (optional bypass):                                              ║
║    pip install cloudscraper                                              ║
║                                                                          ║
║  USAGE:                                                                  ║
║    python nse_server.py                           # Default port 5000   ║
║    python nse_server.py --port 5000 --auto 3      # 3-min refresh       ║
║    python nse_server.py --symbols NIFTY,BANKNIFTY # Multi-symbol        ║
║    python nse_server.py --force                   # Fetch even off-mkt  ║
║    python nse_server.py --no-auto                 # Manual fetch only   ║
║                                                                          ║
║  API ENDPOINTS:                                                          ║
║    GET /api/status          → server health + last fetch info            ║
║    GET /api/chain?symbol=X  → cached chain (fast)                       ║
║    GET /api/fetch?symbol=X  → live fetch from NSE (slower)              ║
║    GET /api/fetch?symbol=X&force=true  → fetch even after hours         ║
║    GET /api/vix             → India VIX                                  ║
║    GET /api/screener?symbol=X&type=buy  → ranked buy/sell signals       ║
║    GET /api/screener?symbol=X&type=sell → sell signals                  ║
║    GET /api/screener?symbol=X&type=all  → both buy + sell               ║
║    GET /api/multi?symbols=NIFTY,BANKNIFTY → multi-symbol fetch          ║
║    GET /api/history?symbol=X → snapshot history (pcr,spot,vix,walls)   ║
║    GET /api/symbols          → available symbols                         ║
║    GET /api/market_status    → market open/closed + session info        ║
║    GET /api/refresh_session  → force cookie refresh                     ║
║    GET /api/gift             → GIFT Nifty price + change                ║
╚══════════════════════════════════════════════════════════════════════════╝
"""
import sys, os, json, math, time, random, threading, argparse, traceback, sqlite3
sys.stdout.reconfigure(encoding='utf-8')
from datetime import datetime, date, timedelta
from pathlib import Path
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

# ── System Constants ────────────────────────────────────────────────────────
ALL_INDEX_SYMS = ["NIFTY", "BANKNIFTY", "FINNIFTY", "MIDCPNIFTY", "SENSEX", "BANKEX", "NIFTYNXT50"]

try:
    import requests
except ImportError:
    print("❌  Missing: pip install requests"); sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    HAS_XL = True
except ImportError:
    HAS_XL = False

# ── Paths & Config ──────────────────────────────────────────────────────────
BASE     = Path(__file__).parent
RAW_DIR  = BASE / "NSE_raw_data"
# User request: Separate folder for Option Chain data
OPTION_CHAIN_DIR = BASE / "Option_Chain_Data"
OPTION_CHAIN_DIR.mkdir(exist_ok=True)
RAW_DIR.mkdir(exist_ok=True)
DB_PATH  = RAW_DIR / "nse_cache.db"
NSE_HOME = "https://www.nseindia.com"
BSE_HOME = "https://www.bseindia.com"

def _db_init():
    """Create SQLite tables if not exist"""
    conn = sqlite3.connect(str(DB_PATH))
    c = conn.cursor()
    # OI Spurts table
    c.execute("""CREATE TABLE IF NOT EXISTS oi_spurts (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        fetch_date  TEXT NOT NULL,
        fetch_time  TEXT NOT NULL,
        fetch_ts    REAL NOT NULL,
        symbol      TEXT NOT NULL,
        ltp         REAL,
        pchange     REAL,
        oi          INTEGER,
        oi_change   INTEGER,
        oi_change_pct REAL,
        volume      INTEGER,
        iv          REAL,
        expiry      TEXT,
        signal      TEXT
    )""")
    # 52W High/Low table
    c.execute("""CREATE TABLE IF NOT EXISTS week52 (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        fetch_date  TEXT NOT NULL,
        fetch_ts    REAL NOT NULL,
        symbol      TEXT NOT NULL,
        series      TEXT,
        high52      REAL,
        low52       REAL,
        high_dt     TEXT,
        low_dt      TEXT
    )""")
    # Generic key-value cache table (for other endpoints)
    c.execute("""CREATE TABLE IF NOT EXISTS kv_cache (
        key         TEXT PRIMARY KEY,
        value       TEXT NOT NULL,
        fetch_date  TEXT NOT NULL,
        fetch_ts    REAL NOT NULL
    )""")
    conn.commit()
    conn.close()

_db_init()

def _db_save_oi_spurts(rows, fetch_date, fetch_time, fetch_ts):
    """Save OI spurts rows; replace today's data"""
    conn = sqlite3.connect(str(DB_PATH))
    c = conn.cursor()
    c.execute("DELETE FROM oi_spurts WHERE fetch_date=?", (fetch_date,))
    for r in rows:
        c.execute("""INSERT INTO oi_spurts
            (fetch_date,fetch_time,fetch_ts,symbol,ltp,pchange,oi,oi_change,oi_change_pct,volume,iv,expiry,signal)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (fetch_date, fetch_time, fetch_ts,
             r.get('symbol',''), r.get('ltp',0), r.get('pChange',0),
             r.get('oi',0), r.get('oiChange',0), r.get('oiChangePct',0),
             r.get('volume',0), r.get('iv',0), r.get('expiry',''), r.get('signal','')))
    conn.commit()
    conn.close()

def _db_load_oi_spurts(fetch_date=None):
    """Load OI spurts — latest date if fetch_date not specified"""
    conn = sqlite3.connect(str(DB_PATH))
    c = conn.cursor()
    if not fetch_date:
        c.execute("SELECT DISTINCT fetch_date FROM oi_spurts ORDER BY fetch_ts DESC LIMIT 1")
        row = c.fetchone()
        if not row: conn.close(); return [], None
        fetch_date = row[0]
    c.execute("""SELECT fetch_date,fetch_time,symbol,ltp,pchange,oi,oi_change,oi_change_pct,
                        volume,iv,expiry,signal
                 FROM oi_spurts WHERE fetch_date=? ORDER BY ABS(oi_change_pct) DESC""", (fetch_date,))
    rows = [{'fetch_date':r[0],'fetch_time':r[1],'symbol':r[2],'ltp':r[3],'pChange':r[4],
             'oi':r[5],'oiChange':r[6],'oiChangePct':r[7],'volume':r[8],'iv':r[9],
             'expiry':r[10],'signal':r[11]} for r in c.fetchall()]
    conn.close()
    return rows, fetch_date

def _db_save_week52(rows, fetch_date, fetch_ts):
    """Save 52W H/L; replace today's data"""
    conn = sqlite3.connect(str(DB_PATH))
    c = conn.cursor()
    c.execute("DELETE FROM week52 WHERE fetch_date=?", (fetch_date,))
    for r in rows:
        c.execute("""INSERT INTO week52
            (fetch_date,fetch_ts,symbol,series,high52,low52,high_dt,low_dt)
            VALUES (?,?,?,?,?,?,?,?)""",
            (fetch_date, fetch_ts, r.get('symbol',''), r.get('series','EQ'),
             r.get('high52',0), r.get('low52',0), r.get('high_dt',''), r.get('low_dt','')))
    conn.commit()
    conn.close()

def _db_load_week52(fetch_date=None):
    """Load 52W H/L — latest date if not specified"""
    conn = sqlite3.connect(str(DB_PATH))
    c = conn.cursor()
    if not fetch_date:
        c.execute("SELECT DISTINCT fetch_date FROM week52 ORDER BY fetch_ts DESC LIMIT 1")
        row = c.fetchone()
        if not row: conn.close(); return [], None
        fetch_date = row[0]
    c.execute("""SELECT fetch_date,symbol,series,high52,low52,high_dt,low_dt
                 FROM week52 WHERE fetch_date=? ORDER BY symbol""", (fetch_date,))
    rows = [{'fetch_date':r[0],'symbol':r[1],'series':r[2],'high52':r[3],
             'low52':r[4],'high_dt':r[5],'low_dt':r[6]} for r in c.fetchall()]
    conn.close()
    return rows, fetch_date

def _parse_52w_csv(text):
    """Parse CM_52_wk_High_low CSV into list of dicts"""
    import csv, io
    rows = []
    lines = text.strip().split("\n")
    hdr_idx = -1
    for i, line in enumerate(lines[:10]):
        if 'SYMBOL' in line.upper():
            hdr_idx = i; break
    if hdr_idx < 0:
        return rows
    reader = csv.DictReader(io.StringIO("\n".join(lines[hdr_idx:])))
    for r in reader:
        sym  = (r.get('SYMBOL') or r.get('Symbol') or '').strip()
        ser  = (r.get('SERIES') or 'EQ').strip()
        h52  = r.get('Adjusted_52_Week_High') or r.get('52_Week_High') or r.get('WEEK_HIGH') or '0'
        l52  = r.get('Adjusted_52_Week_Low')  or r.get('52_Week_Low')  or r.get('WEEK_LOW')  or '0'
        hdt  = r.get('52_Week_High_Date') or r.get('HIGH_DATE') or ''
        ldt  = r.get('52_Week_Low_DT')    or r.get('LOW_DATE')  or ''
        try:
            h52 = float(str(h52).replace(',','').strip())
            l52 = float(str(l52).replace(',','').strip())
        except: continue
        if sym and h52 > 0:
            rows.append({'symbol':sym,'series':ser.strip(),'high52':h52,'low52':l52,
                         'high_dt':str(hdt).strip(),'low_dt':str(ldt).strip()})
    return rows


PORT_DEFAULT   = 5000
AUTO_MINS      = 5
MARKET_OPEN    = (9, 15)   # 9:15 AM IST
MARKET_CLOSE   = (15, 35)  # 3:35 PM IST
SESSION_TTL    = 180       # seconds — 3 min keeps cookies fresh
MAX_HISTORY    = 500       # snapshot history per symbol

LOT = {
    # Contracts
    "NIFTY":65, "BANKNIFTY":15, "FINNIFTY":25,
    "MIDCPNIFTY":75, "SENSEX":10, "BANKEX":15,
    "NIFTYNXT50":15,
    # Common F&O Stocks (Main ones, others discovered via metadata)
    "RELIANCE":250, "HDFCBANK":550, "ICICIBANK":700,
    "INFY":400, "TCS":175, "SBIN":1500, "TATASTEEL":5500,
    "ITC":1600, "AXISBANK":625, "KOTAKBANK":400,
    "BHARTIARTL":950, "LT":300, "BAJFINANCE":125,
    "MARUTI":100, "M&M":700, "SUNPHARMA":700,
    "HINDALCO":1400, "JSWSTEEL":675, "TATAMOTORS":1425,
}
INDEX_SYMS = set(LOT.keys())
RF = 6.5  # default risk-free rate %

# Legacy reference — actual headers built dynamically via _make_headers()
NSE_HEADERS = {
    "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept":          "application/json, text/plain, */*",
    "Accept-Language": "en-IN,en-GB;q=0.9,en-US;q=0.8,en;q=0.7",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection":      "keep-alive",
    "Referer":         "https://www.nseindia.com/option-chain",
    "X-Requested-With":"XMLHttpRequest",
    "sec-ch-ua":       '"Google Chrome";v="131", "Chromium";v="131", "Not-A.Brand";v="99"',
    "sec-ch-ua-mobile":"?0",
    "sec-ch-ua-platform": '"Windows"',
    "Sec-Fetch-Dest":  "empty",
    "Sec-Fetch-Mode":  "cors",
    "Sec-Fetch-Site":  "same-origin",
    "DNT":             "1",
    "Cache-Control":   "no-cache",
    "Pragma":          "no-cache",
}

# ── Global State ────────────────────────────────────────────────────────────
STATE = {
    "chains":      {},     # sym → processed chain dict
    "vix":         None,   # {value, change, pct, ts}
    "history":     {},     # sym → [{ts,spot,vix,pcr,ce_wall,pe_wall,...}]
    "status":      "starting",
    "last_fetch":  None,
    "fetches":     0,
    "errors":      0,
    "session_age": 0,
    "server_start": datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
}
SESSION     = None
CFFI_SESSION = None
SESSION_AGE = 0
LOCK        = threading.Lock()

def ensure_cffi_session():
    global CFFI_SESSION, SESSION_AGE
    if not HAS_CURL_CFFI: return None
    
    now = time.time()
    if CFFI_SESSION is None or (now - SESSION_AGE) > SESSION_TTL:
        print(f"  [cffi] Building fresh session…")
        try:
            s = creq.Session()
            headers = _make_headers()
            # Warm up
            s.get(NSE_HOME, headers=headers, impersonate="chrome120", timeout=20)
            time.sleep(1)
            s.get("https://www.nseindia.com/option-chain", headers=headers, impersonate="chrome120", timeout=20)
            CFFI_SESSION = s
            SESSION_AGE = now
            print(f"  [cffi] ✅ Ready")
        except Exception as e:
            print(f"  [cffi] ❌ Failed: {e}")
            CFFI_SESSION = None
    return CFFI_SESSION

# ── Market Hours ────────────────────────────────────────────────────────────
def is_market_open() -> bool:
    """Return True if NSE market is currently open (Mon-Fri, 9:15-15:35 IST)."""
    now = datetime.now()
    # Check weekday (0=Mon, 4=Fri)
    if now.weekday() > 4:
        return False
    hm = now.hour * 60 + now.minute
    open_hm  = MARKET_OPEN[0]  * 60 + MARKET_OPEN[1]
    close_hm = MARKET_CLOSE[0] * 60 + MARKET_CLOSE[1]
    return open_hm <= hm <= close_hm

def market_status_dict() -> dict:
    now = datetime.now()
    open_ = is_market_open()
    hm    = now.hour * 60 + now.minute
    open_hm  = MARKET_OPEN[0]  * 60 + MARKET_OPEN[1]
    close_hm = MARKET_CLOSE[0] * 60 + MARKET_CLOSE[1]
    mins_to_open  = (open_hm  - hm) if hm < open_hm  else None
    mins_to_close = (close_hm - hm) if open_ else None
    return {
        "open":         open_,
        "status":       "OPEN" if open_ else "CLOSED",
        "time_ist":     now.strftime("%H:%M:%S"),
        "date":         now.strftime("%d-%b-%Y"),
        "weekday":      now.strftime("%A"),
        "mins_to_open":  mins_to_open,
        "mins_to_close": mins_to_close,
        "session_age_s": int(time.time() - SESSION_AGE) if SESSION_AGE else 0,
        "note": ("Market is OPEN" if open_ else
                 "Market CLOSED — use ?force=true to fetch anyway"),
    }

# ── Session Management ───────────────────────────────────────────────────────
# ── Cloudscraper / TLS-client optional upgrades ────────────────────────────
try:
    import cloudscraper
    HAS_CLOUDSCRAPER = True
except ImportError:
    HAS_CLOUDSCRAPER = False

try:
    import tls_client
    HAS_TLS_CLIENT = True
except ImportError:
    HAS_TLS_CLIENT = False

try:
    from curl_cffi import requests as creq
    HAS_CURL_CFFI = True
except ImportError:
    HAS_CURL_CFFI = False

# Rotating User-Agents — Chrome 120-131, Windows/Mac mix
_UA_POOL = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) Gecko/20100101 Firefox/133.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_2_1) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.2 Safari/605.1.15",
]

# NSE API endpoints for warm-up (mimic real browser navigation)
_WARMUP_URLS = [
    "https://www.nseindia.com",
    "https://www.nseindia.com/market-data/live-equity-market",
    "https://www.nseindia.com/option-chain",
]

def _pick_ua() -> str:
    return random.choice(_UA_POOL)

def _make_headers(ua: str = None) -> dict:
    ua = ua or _pick_ua()
    # Determine sec-ch-ua string from UA
    if "Firefox" in ua:
        sec_ch_ua = '"Firefox";v="133", "Gecko";v="133"'
        sec_ch_mobile = "?0"
        sec_ch_plat   = '"Windows"'
    elif "Macintosh" in ua and "Safari" in ua and "Chrome" not in ua:
        sec_ch_ua = '"Safari";v="17", "Not(A:Brand";v="99"'
        sec_ch_mobile = "?0"
        sec_ch_plat   = '"macOS"'
    else:
        v = "131"
        try: v = ua.split("Chrome/")[1].split(".")[0]
        except: pass
        sec_ch_ua = f'"Google Chrome";v="{v}", "Chromium";v="{v}", "Not-A.Brand";v="99"'
        sec_ch_mobile = "?0"
        sec_ch_plat   = '"Windows"' if "Windows" in ua else '"macOS"'

    return {
        "User-Agent":         ua,
        "Accept":             "application/json, text/plain, */*",
        "Accept-Language":    "en-IN,en-GB;q=0.9,en-US;q=0.8,en;q=0.7",
        "Accept-Encoding":    "gzip, deflate, br",
        "Connection":         "keep-alive",
        "Referer":            "https://www.nseindia.com/option-chain",
        "X-Requested-With":   "XMLHttpRequest",
        "sec-ch-ua":          sec_ch_ua,
        "sec-ch-ua-mobile":   sec_ch_mobile,
        "sec-ch-ua-platform": sec_ch_plat,
        "Sec-Fetch-Dest":     "empty",
        "Sec-Fetch-Mode":     "cors",
        "Sec-Fetch-Site":     "same-origin",
        "DNT":                "1",
        "Cache-Control":      "no-cache",
        "Pragma":             "no-cache",
    }

def _is_html_response(content: bytes) -> bool:
    """Return True if NSE returned a bot-block/Cloudflare page instead of JSON."""
    if not content:
        return True
    # Check for HTML signature
    try:
        head = content[:500].lower()
        if b'<!doctype html' in head or b'<html' in head or b'<head' in head or b'<body' in head:
            return True
    except:
        pass
    # NSE known block page sizes (usually ~15KB range)
    sz = len(content)
    if 14000 <= sz <= 16500:
        return True
    return False

def _try_cloudscraper_get(url: str, timeout: int = 20) -> bytes | None:
    """Use cloudscraper if available — bypasses Cloudflare JS challenges."""
    if not HAS_CLOUDSCRAPER:
        return None
    try:
        scraper = cloudscraper.create_scraper(
            browser={"browser": "chrome", "platform": "windows", "mobile": False}
        )
        scraper.headers.update(_make_headers())
        r = scraper.get(url, timeout=timeout)
        if r.status_code == 200 and not _is_html_response(r.content):
            return r.content
    except Exception as e:
        pass
    return None

def build_session(verbose=True) -> requests.Session:
    """Build a fresh NSE session with proper cookie warm-up and fingerprinting."""
    global SESSION, SESSION_AGE
    ua = _pick_ua()
    s = requests.Session()
    s.headers.update(_make_headers(ua))

    # Warm-up: visit homepage then option-chain to get NSE cookies
    ok = False
    warmup_urls = [
        "https://www.nseindia.com",
        "https://www.nseindia.com/market-data/live-equity-market",
        "https://www.nseindia.com/option-chain",
    ]
    for i, url in enumerate(warmup_urls):
        try:
            r = s.get(url, timeout=15, allow_redirects=True)
            if r.status_code == 200:
                ok = True
            # Stagger delays — mimic human browsing
            delay = random.uniform(1.5, 2.5) if i == 0 else random.uniform(0.5, 1.2)
            time.sleep(delay)
        except Exception as e:
            if verbose:
                print(f"  [session] warn {url}: {e}")

    # Extra step: Get initial cookies for option chain specifically
    try:
        s.get("https://www.nseindia.com/api/option-chain-contract-info?symbol=NIFTY", timeout=12)
        time.sleep(0.5)
    except: pass

    # Update Referer after warm-up
    s.headers.update({"Referer": "https://www.nseindia.com/option-chain"})

    cookies = len(s.cookies)
    if verbose:
        cookie_names = list(s.cookies.keys())
        has_nsit = any('nsit' in k.lower() or 'nseappid' in k.lower() for k in cookie_names)
        status = "✅" if (ok and cookies >= 3) else ("⚠️ low cookies" if cookies < 3 else "⚠️")
        print(f"  [session] {status} Ready — {cookies} cookies {cookie_names[:4]} UA:{ua[:40]}")
        if not has_nsit:
            print(f"  [session] ⚠️  NSE auth cookies missing — NSE may be blocking. Try again in 30s.")

    SESSION     = s
    SESSION_AGE = time.time()
    return s

def ensure_session():
    """Ensure session is fresh; rebuild if TTL expired or cookies lost."""
    global SESSION, SESSION_AGE
    if SESSION is None:
        build_session()
        return
    age = time.time() - SESSION_AGE
    if age > SESSION_TTL:
        print(f"  [session] TTL {int(age)}s — refreshing…")
        try:
            # Light refresh: just hit homepage
            SESSION.headers.update(_make_headers())  # Rotate UA
            r = SESSION.get(NSE_HOME, timeout=8)
            if r.status_code != 200:
                print(f"  [session] Refresh fail ({r.status_code}) — rebuilding full session")
                build_session(verbose=False)
            else:
                SESSION_AGE = time.time()
                print(f"  [session] Refresh success")
        except Exception as e:
            print(f"  [session] Refresh error: {e}")
            build_session(verbose=False)

# ── NSE HTTP Fetch ───────────────────────────────────────────────────────────
def nse_get(url: str, retries: int = 5) -> dict | None:
    """
    Fetch NSE JSON with smart retry logic:
    1. Try curl_cffi (best bypass)
    2. Try regular requests session (with proper cookies)
    3. On HTML block: rebuild session with new UA
    4. Exponential backoff between retries
    """
    global SESSION
    last_err = None

    # Method 0: curl_cffi (Fastest & Most Reliable)
    if HAS_CURL_CFFI:
        for attempt in range(min(retries, 3)):
            try:
                # Use fresh session for each major attempt to avoid stale cookies
                print(f"    [cffi] Fetching: {url}")
                s = creq.Session()
                h = _make_headers()
                
                # Step 1: Visit home
                s.get("https://www.nseindia.com", headers=h, impersonate="chrome120", timeout=15)
                time.sleep(1.0)
                # Step 2: Visit option-chain page
                s.get("https://www.nseindia.com/option-chain", headers=h, impersonate="chrome120", timeout=15)
                time.sleep(0.5)
                
                r = s.get(url, impersonate="chrome120", timeout=25, headers=h)
                
                if r.status_code == 200:
                    if not _is_html_response(r.content):
                        try:
                            data = r.json()
                            print(f"    [cffi] ✅ Success (sz={len(r.content)})")
                            return data
                        except Exception as je:
                            print(f"    [cffi] JSON Parse Error: {je}")
                            last_err = f"cffi_json_{str(je)}"
                    else:
                        sz = len(r.content)
                        print(f"    [cffi] Bot-block page (sz={sz})")
                        last_err = f"cffi_html_block_{sz}"
                else:
                    print(f"    [cffi] HTTP {r.status_code}")
                    last_err = f"cffi_http_{r.status_code}"
                time.sleep(1.5)
            except Exception as e:
                print(f"    [cffi] Error: {e}")
                last_err = f"cffi_exc_{str(e)}"
                time.sleep(2)

    # Method 1: Standard requests session
    ensure_session()
    for attempt in range(retries):
        try:
            # Rotate UA every 2 attempts
            if attempt > 0 and attempt % 2 == 0:
                SESSION.headers.update(_make_headers())

            r = SESSION.get(url, timeout=20)

            if r.status_code == 200:
                if _is_html_response(r.content):
                    sz = len(r.content)
                    print(f"  [nse] Bot-block page (attempt {attempt+1}/{retries}, sz={sz}) — rebuilding session")
                    last_err = f"html_block_{sz}"
                    # On 3rd+ attempt, try cloudscraper
                    if attempt >= 2 and HAS_CLOUDSCRAPER:
                        print(f"  [nse] Trying cloudscraper bypass…")
                        raw = _try_cloudscraper_get(url)
                        if raw:
                            try:
                                return json.loads(raw)
                            except:
                                pass
                    build_session(verbose=False)
                    backoff = min(3 + attempt * 3, 15)
                    print(f"  [nse] Waiting {backoff}s before retry…")
                    time.sleep(backoff)
                    continue

                try:
                    data = r.json()
                    if attempt > 0:
                        print(f"  [nse] ✅ Success on attempt {attempt+1}")
                    return data
                except Exception as je:
                    print(f"  [nse] JSON parse error (attempt {attempt+1}, sz={len(r.content)}): {je}")
                    last_err = str(je)
                    build_session(verbose=False)
                    time.sleep(2)
                    continue

            elif r.status_code == 429:
                wait = int(r.headers.get("Retry-After", 10)) + random.randint(2, 5)
                print(f"  [nse] Rate-limited (429) — waiting {wait}s")
                time.sleep(wait)
                build_session(verbose=False)

            elif r.status_code in (403, 401):
                print(f"  [nse] HTTP {r.status_code} (attempt {attempt+1}) — refreshing session")
                build_session(verbose=False)
                time.sleep(2 ** attempt)

            else:
                print(f"  [nse] HTTP {r.status_code} — retrying")
                time.sleep(1.5)

        except requests.exceptions.ConnectionError as e:
            print(f"  [nse] Connection error: {e}")
            last_err = str(e)
            time.sleep(3)
        except requests.exceptions.Timeout:
            print(f"  [nse] Timeout (attempt {attempt+1})")
            time.sleep(2)
        except Exception as e:
            print(f"  [nse] Error: {e}")
            last_err = str(e)
            time.sleep(2)

    error_msg = f"❌ All {retries} attempts failed. Details: {last_err}"
    if any(x in str(last_err).lower() for x in ["timeout", "timed out", "timedout"]):
        error_msg = f"📡 Network Timeout (CURL 28/Timeout). Check connection. Details: {last_err}"
    elif "resolv" in str(last_err).lower():
        error_msg = f"🌐 DNS Resolve Failed. Details: {last_err}"
    elif "html_block" in str(last_err).lower():
        error_msg = f"🛡️ NSE Bot Block (HTML). Wait 30s or rebuild session. Details: {last_err}"
    elif "http_" in str(last_err).lower():
        error_msg = f"⚠️ Server Error (HTTP {str(last_err).split('_')[-1]}). Details: {last_err}"
    
    print(f"  [nse] {error_msg}")
    return {"ok": False, "error": error_msg}

def fetch_vix() -> dict | None:
    data = nse_get("https://www.nseindia.com/api/allIndices")
    if not data:
        return None
    for item in data.get("data", []):
        if item.get("index") == "INDIA VIX":
            try:
                return {
                    "value":   round(float(item.get("last", 0)), 2),
                    "change":  round(float(item.get("change", 0)), 2),
                    "pct":     round(float(item.get("percentChange", 0)), 2),
                    "prev":    round(float(item.get("previousClose", 0)), 2),
                    "ts":      datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
                }
            except Exception:
                pass
    return None

# ── Signal Scoring ───────────────────────────────────────────────────────────
def buy_score(delta, iv, oi, coi, sd, vix, symbol="NIFTY") -> tuple[int, list[str]]:
    sc = 0; r = []
    # Dynamic thresholds based on symbol
    is_major = symbol in ["NIFTY", "BANKNIFTY", "FINNIFTY"]
    target_delta = 0.4 
    if delta >= target_delta: sc += 2; r.append("ITM/ATM Delta")
    if delta >= (target_delta + 0.1): sc += 1; r.append("Deep ITM")
    
    # OI Confidence - Lowered for better signal generation
    oi_thresh = 10000 if is_major else 2000
    if oi > oi_thresh: sc += 2; r.append("High OI Base")
    if coi > (oi_thresh / 5): sc += 2; r.append("COI Surge")
    elif coi > 0: sc += 1; r.append("OI Adding")
    elif coi < - (oi_thresh / 10): sc -= 1; r.append("OI Unwinding")
    
    # IV/VIX Edge
    if iv < (vix * 0.9): sc += 2; r.append("Undervalued IV")
    elif iv < vix: sc += 1; r.append("Fair IV")
    
    # Trend alignment
    if abs(sd) < (spot_step(symbol) * 2): sc += 1; r.append("Near Spot")
    
    return max(0, sc), r

def spot_step(symbol):
    if symbol == "NIFTY": return 50
    if symbol == "BANKNIFTY": return 100
    if symbol == "SENSEX": return 100
    return 10

def sell_score(delta, iv, oi, coi, vix, symbol="NIFTY") -> tuple[int, list[str]]:
    sc = 0; r = []
    is_major = symbol in ["NIFTY", "BANKNIFTY", "FINNIFTY"]
    
    if delta < 0.2: sc += 2; r.append("Safe Delta")
    if delta < 0.1: sc += 1; r.append("Far OTM")
    
    oi_thresh = 15000 if is_major else 3000
    if oi > oi_thresh: sc += 2; r.append("Strong Resistance")
    if coi > (oi_thresh / 4): sc += 2; r.append("Writing Support")
    
    if iv > (vix * 1.15): sc += 2; r.append("Premium Rich (High IV)")
    elif iv > vix: sc += 1; r.append("Good Premium")
    
    return sc, r

# ── Black-Scholes ────────────────────────────────────────────────────────────
def _n(x):  return 0.5 * (1 + math.erf(x / math.sqrt(2)))
def _np(x): return math.exp(-0.5 * x * x) / math.sqrt(2 * math.pi)

def calc_greeks(S, K, T, r, sigma, call=True) -> dict:
    T = max(T, 1e-9); sigma = max(sigma, 0.001)
    if S <= 0 or K <= 0:
        return {"delta":0,"gamma":0,"theta":0,"vega":0,"price":0,"itm_prob":0,"bkeven":K}
    sqT = math.sqrt(T)
    d1  = (math.log(S / K) + (r + 0.5 * sigma**2) * T) / (sigma * sqT)
    d2  = d1 - sigma * sqT
    eRT = math.exp(-r * T)
    price = (S * _n(d1) - K * eRT * _n(d2)) if call else (K * eRT * _n(-d2) - S * _n(-d1))
    price = max(0, price)
    delta = _n(d1) if call else (_n(d1) - 1)
    gamma = _np(d1) / (S * sigma * sqT)
    theta = (-(S * _np(d1) * sigma) / (2 * sqT) +
             (-r * K * eRT * _n(d2) if call else r * K * eRT * _n(-d2))) / 365
    vega      = S * _np(d1) * sqT * 0.01
    itm_prob  = _n(d2) * 100 if call else _n(-d2) * 100
    return {
        "delta":    round(delta,    5),
        "gamma":    round(gamma,    7),
        "theta":    round(theta,    4),
        "vega":     round(vega,     4),
        "price":    round(price,    2),
        "itm_prob": round(itm_prob, 2),
        "bkeven":   round(K + price if call else K - price, 2),
    }

# ── Signal Scoring ───────────────────────────────────────────────────────────
def buy_label(sc, side):
    if sc >= 7: return f"🟢 STRONG BUY {side}"
    if sc >= 5: return f"🟢 BUY {side}"
    if sc >= 3: return f"🟠 WEAK {side}"
    return f"🔴 AVOID {side}"

def sell_label(sc, side):
    if sc >= 7: return f"🔴 STRONG SELL {side}"
    if sc >= 5: return f"🔴 SELL {side}"
    if sc >= 3: return f"🟠 WEAK SELL {side}"
    return f"✅ HOLD {side}"

# ── Process Chain ────────────────────────────────────────────────────────────
def fetch_fo_symbols():
    """Download the latest F&O stocks list from NSE."""
    print("  [INIT] Harvester: Fetching Nifty F&O stock list...")
    try:
        url = "https://www.nseindia.com/api/equity-stockIndices?index=SECURITIES%20IN%20F%26O"
        raw = nse_get(url)
        if raw and "data" in raw:
            stocks = [d["symbol"] for d in raw["data"] if d.get("symbol")]
            # Filter out indices if they appear
            stocks = [s for s in stocks if s not in ALL_INDEX_SYMS]
            with LOCK:
                STATE["fo_stocks"] = sorted(stocks)
            print(f"  [INIT] Harvester: ✅ {len(stocks)} F&O stocks discovered.")
        else:
            print("  [INIT] Harvester: ⚠️ Could not fetch F&O list, using local defaults.")
    except Exception as e:
        print(f"  [INIT] Harvester: ⚠️ Error: {e}")

def parse_expiry(s: str) -> date:
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    return date.today() + timedelta(days=7)

def process_chain(raw: dict, symbol: str, expiry_filter: str,
                  vix_val: float, exps: list, rf: float = RF) -> dict | None:
    rec   = raw.get("records", {})
    spot  = float(rec.get("underlyingValue", 0) or raw.get("underlyingValue", 0) or raw.get("filtered", {}).get("underlyingValue", 0))
    items = rec.get("data", []) or raw.get("filtered", {}).get("data", []) or raw.get("data", [])
    if not exps or spot <= 0:
        return None

    chosen = expiry_filter if (expiry_filter and expiry_filter in exps) else exps[0]
    dte    = max((parse_expiry(chosen) - date.today()).days, 0)
    T      = max(dte, 0.001) / 365
    r      = rf / 100
    lot    = LOT.get(symbol, 75)
    sig    = vix_val / 100
    atol   = max(75, spot * 0.0035)  # ATM tolerance

    strikes = []
    for item in items:
        if item.get("expiryDate") and item.get("expiryDate") != chosen:
            continue
        K  = float(item.get("strikePrice", 0))
        ce = item.get("CE", {})
        pe = item.get("PE", {})

        ce_oi  = float(ce.get("openInterest",         0) or 0)
        ce_coi = float(ce.get("changeinOpenInterest",  0) or 0)
        ce_vol = float(ce.get("totalTradedVolume",     0) or 0)
        ce_iv  = float(ce.get("impliedVolatility",     0) or 0)
        ce_ltp = float(ce.get("lastPrice",             0) or 0)
        ce_bid = float(ce.get("bidprice",              0) or 0)
        ce_ask = float(ce.get("askPrice",              0) or 0)

        pe_oi  = float(pe.get("openInterest",          0) or 0)
        pe_coi = float(pe.get("changeinOpenInterest",  0) or 0)
        pe_vol = float(pe.get("totalTradedVolume",     0) or 0)
        pe_iv  = float(pe.get("impliedVolatility",     0) or 0)
        pe_ltp = float(pe.get("lastPrice",             0) or 0)
        pe_bid = float(pe.get("bidprice",              0) or 0)
        pe_ask = float(pe.get("askPrice",              0) or 0)

        csv = (ce_iv / 100) if ce_iv > 0.5 else sig
        psv = (pe_iv / 100) if pe_iv > 0.5 else sig

        ceg = calc_greeks(spot, K, T, r, csv, True)
        peg = calc_greeks(spot, K, T, r, psv, False)

        sd  = round(K - spot, 1)
        atm = "ATM" if abs(sd) <= atol else ("ITM" if K < spot else "OTM")

        ce_gex = round(ce_oi * ceg["gamma"] * spot * spot * 0.01 * lot / 1e7, 4)
        pe_gex = round(pe_oi * peg["gamma"] * spot * spot * 0.01 * lot / 1e7, 4)

        ce_buy_sc, ce_buy_r = buy_score(ceg["delta"],  ce_iv or vix_val, ce_oi, ce_coi, sd, vix_val)
        pe_buy_sc, pe_buy_r = buy_score(abs(peg["delta"]), pe_iv or vix_val, pe_oi, pe_coi, sd, vix_val)
        ce_sel_sc, ce_sel_r = sell_score(ceg["delta"],  ce_iv or vix_val, ce_oi, ce_coi, vix_val)
        pe_sel_sc, pe_sel_r = sell_score(peg["delta"],  pe_iv or vix_val, pe_oi, pe_coi, vix_val)

        strikes.append({
            "K": K, "ATM": atm, "sd": sd, "dte": dte,
            # CE data
            "CE_OI": ce_oi, "CE_COI": ce_coi, "CE_VOL": ce_vol,
            "CE_IV": ce_iv, "CE_LTP": ce_ltp, "CE_Bid": ce_bid, "CE_Ask": ce_ask,
            "CE_Delta": ceg["delta"],  "CE_Gamma": ceg["gamma"],
            "CE_Theta": ceg["theta"],  "CE_Vega":  ceg["vega"],
            "CE_Price": ceg["price"],  "CE_ITMProb": ceg["itm_prob"],
            "CE_GEX":   ce_gex,        "CE_BE": ceg["bkeven"],
            "CE_BuySc": ce_buy_sc,     "CE_BuySig": buy_label(ce_buy_sc,  "CE"),
            "CE_BuyConf": round(ce_buy_sc  / 8 * 100),
            "CE_BuyReason": " | ".join(ce_buy_r[:3]),
            "CE_SellSc": ce_sel_sc,    "CE_SellSig": sell_label(ce_sel_sc, "CE"),
            "CE_SellConf": round(ce_sel_sc / 8 * 100),
            "CE_SellReason": " | ".join(ce_sel_r[:3]),
            # PE data
            "PE_OI": pe_oi, "PE_COI": pe_coi, "PE_VOL": pe_vol,
            "PE_IV": pe_iv, "PE_LTP": pe_ltp, "PE_Bid": pe_bid, "PE_Ask": pe_ask,
            "PE_Delta": peg["delta"],  "PE_Gamma": peg["gamma"],
            "PE_Theta": peg["theta"],  "PE_Vega":  peg["vega"],
            "PE_Price": peg["price"],  "PE_ITMProb": peg["itm_prob"],
            "PE_GEX":   pe_gex,        "PE_BE": peg["bkeven"],
            "PE_BuySc": pe_buy_sc,     "PE_BuySig": buy_label(pe_buy_sc,  "PE"),
            "PE_BuyConf": round(pe_buy_sc  / 8 * 100),
            "PE_BuyReason": " | ".join(pe_buy_r[:3]),
            "PE_SellSc": pe_sel_sc,    "PE_SellSig": sell_label(pe_sel_sc, "PE"),
            "PE_SellConf": round(pe_sel_sc / 8 * 100),
            "PE_SellReason": " | ".join(pe_sel_r[:3]),
            # Centre
            "netGEX": round(ce_gex - pe_gex, 4),
        })

    strikes.sort(key=lambda x: x["K"])
    if not strikes:
        return None

    tce = sum(s["CE_OI"] for s in strikes)
    tpe = sum(s["PE_OI"] for s in strikes)
    pcr = round(tpe / tce, 4) if tce > 0 else 0

    ce_wall = max(strikes, key=lambda x: x["CE_OI"])["K"]
    pe_wall = max(strikes, key=lambda x: x["PE_OI"])["K"]
    mv      = round(spot * sig * math.sqrt(T))
    gflip   = min(strikes, key=lambda x: abs(x["netGEX"]))["K"]

    ks   = [s["K"]    for s in strikes]
    ceos = [s["CE_OI"] for s in strikes]
    peos = [s["PE_OI"] for s in strikes]
    mp   = min(ks, key=lambda Kt:
               sum(o * max(Kt - K, 0) for K, o in zip(ks, ceos)) +
               sum(o * max(K - Kt, 0) for K, o in zip(ks, peos)))

    best_ce = max(strikes, key=lambda x: x["CE_BuySc"])
    best_pe = max(strikes, key=lambda x: x["PE_BuySc"])
    bias    = "BULLISH" if pcr > 1.2 else ("BEARISH" if pcr < 0.8 else "NEUTRAL")
    ts      = datetime.now().strftime("%d-%b-%Y %H:%M:%S")
    net_gex = round(sum(s["netGEX"] for s in strikes), 3)

    return {
        "symbol":  symbol, "expiry": chosen, "expiries": exps,
        "spot":    spot, "vix": vix_val, "dte": dte, "lot": lot,
        "pcr":     pcr, "max_pain": mp, "ce_wall": ce_wall, "pe_wall": pe_wall,
        "gamma_flip": gflip, "net_gex": net_gex,
        "move_1sd":   mv,  "up_1sd": round(spot + mv), "dn_1sd": round(spot - mv),
        "bias":  bias,
        "total_ce_oi": tce, "total_pe_oi": tpe,
        "best_ce_strike": best_ce["K"], "best_ce_sig": best_ce["CE_BuySig"],
        "best_ce_score":  best_ce["CE_BuySc"], "best_ce_conf": best_ce["CE_BuyConf"],
        "best_pe_strike": best_pe["K"], "best_pe_sig": best_pe["PE_BuySig"],
        "best_pe_score":  best_pe["PE_BuySc"], "best_pe_conf": best_pe["PE_BuyConf"],
        "timestamp":    ts,
        "market_open":  is_market_open(),
        "strikes_count": len(strikes),
        "strikes": strikes,
    }

# ── Intraday Screener ────────────────────────────────────────────────────────
def build_screener(chain: dict, sig_type: str = "buy",
                   min_score: int = 4,  min_oi: float = 5000,
                   max_iv: float = 50,  min_delta: float = 0.0) -> dict:
    """
    Build ranked screener from chain data.
    sig_type: 'buy' | 'sell' | 'all'
    Returns ranked list of signals.
    """
    strikes = chain.get("strikes", [])
    spot    = chain.get("spot", 0)
    signals = []

    for s in strikes:
        # CE buy signal
        if sig_type in ("buy", "all"):
            ce_sc = s["CE_BuySc"]
            if (ce_sc >= min_score and s["CE_OI"] >= min_oi
                    and s["CE_IV"] <= max_iv
                    and abs(s["CE_Delta"]) >= min_delta):
                signals.append({
                    "rank":    0,
                    "side":    "CE",
                    "type":    "BUY",
                    "strike":  s["K"],
                    "atm":     s["ATM"],
                    "sd":      s["sd"],
                    "signal":  s["CE_BuySig"],
                    "score":   ce_sc,
                    "conf":    s["CE_BuyConf"],
                    "reason":  s["CE_BuyReason"],
                    "ltp":     s["CE_LTP"],
                    "delta":   s["CE_Delta"],
                    "gamma":   s["CE_Gamma"],
                    "theta":   s["CE_Theta"],
                    "vega":    s["CE_Vega"],
                    "iv":      s["CE_IV"],
                    "oi":      s["CE_OI"],
                    "coi":     s["CE_COI"],
                    "vol":     s["CE_VOL"],
                    "be":      s["CE_BE"],
                    "itm_prob":s["CE_ITMProb"],
                    "gex":     s["CE_GEX"],
                    "bid":     s.get("CE_Bid", 0),
                    "ask":     s.get("CE_Ask", 0),
                    "dte":     s["dte"],
                    "symbol":  chain["symbol"],
                })
            # PE buy signal
            pe_sc = s["PE_BuySc"]
            if (pe_sc >= min_score and s["PE_OI"] >= min_oi
                    and s["PE_IV"] <= max_iv
                    and abs(s["PE_Delta"]) >= min_delta):
                signals.append({
                    "rank":    0,
                    "side":    "PE",
                    "type":    "BUY",
                    "strike":  s["K"],
                    "atm":     s["ATM"],
                    "sd":      s["sd"],
                    "signal":  s["PE_BuySig"],
                    "score":   pe_sc,
                    "conf":    s["PE_BuyConf"],
                    "reason":  s["PE_BuyReason"],
                    "ltp":     s["PE_LTP"],
                    "delta":   s["PE_Delta"],
                    "gamma":   s["PE_Gamma"],
                    "theta":   s["PE_Theta"],
                    "vega":    s["PE_Vega"],
                    "iv":      s["PE_IV"],
                    "oi":      s["PE_OI"],
                    "coi":     s["PE_COI"],
                    "vol":     s["PE_VOL"],
                    "be":      s["PE_BE"],
                    "itm_prob":s["PE_ITMProb"],
                    "gex":     s["PE_GEX"],
                    "bid":     s.get("PE_Bid", 0),
                    "ask":     s.get("PE_Ask", 0),
                    "dte":     s["dte"],
                    "symbol":  chain["symbol"],
                })

        # Sell signals
        if sig_type in ("sell", "all"):
            ce_ss = s["CE_SellSc"]
            if ce_ss >= min_score and s["CE_OI"] >= min_oi:
                signals.append({
                    "rank":   0,
                    "side":   "CE",
                    "type":   "SELL",
                    "strike": s["K"],
                    "atm":    s["ATM"],
                    "signal": s["CE_SellSig"],
                    "score":  ce_ss,
                    "conf":   s["CE_SellConf"],
                    "reason": s["CE_SellReason"],
                    "ltp":    s["CE_LTP"],
                    "delta":  s["CE_Delta"],
                    "iv":     s["CE_IV"],
                    "oi":     s["CE_OI"],
                    "coi":    s["CE_COI"],
                    "theta":  s["CE_Theta"],
                    "vega":   s["CE_Vega"],
                    "gex":    s["CE_GEX"],
                    "dte":    s["dte"],
                    "symbol": chain["symbol"],
                })
            pe_ss = s["PE_SellSc"]
            if pe_ss >= min_score and s["PE_OI"] >= min_oi:
                signals.append({
                    "rank":   0,
                    "side":   "PE",
                    "type":   "SELL",
                    "strike": s["K"],
                    "atm":    s["ATM"],
                    "signal": s["PE_SellSig"],
                    "score":  pe_ss,
                    "conf":   s["PE_SellConf"],
                    "reason": s["PE_SellReason"],
                    "ltp":    s["PE_LTP"],
                    "delta":  s["PE_Delta"],
                    "iv":     s["PE_IV"],
                    "oi":     s["PE_OI"],
                    "coi":    s["PE_COI"],
                    "theta":  s["PE_Theta"],
                    "vega":   s["PE_Vega"],
                    "gex":    s["PE_GEX"],
                    "dte":    s["dte"],
                    "symbol": chain["symbol"],
                })

    # Sort by score desc, then conf desc
    signals.sort(key=lambda x: (-x["score"], -x["conf"]))
    for i, sig in enumerate(signals):
        sig["rank"] = i + 1

    strong = [s for s in signals if s["score"] >= 7]
    good   = [s for s in signals if 5 <= s["score"] < 7]

    return {
        "symbol":     chain["symbol"],
        "spot":       chain["spot"],
        "vix":        chain["vix"],
        "expiry":     chain["expiry"],
        "dte":        chain["dte"],
        "pcr":        chain["pcr"],
        "bias":       chain["bias"],
        "ce_wall":    chain["ce_wall"],
        "pe_wall":    chain["pe_wall"],
        "gamma_flip": chain["gamma_flip"],
        "sig_type":   sig_type,
        "count":      len(signals),
        "strong_count": len(strong),
        "good_count":   len(good),
        "signals":    signals,
        "timestamp":  datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
        "market_open": is_market_open(),
    }

# ── Save to Excel ────────────────────────────────────────────────────────────
def save_excel(chain: dict, symbol: str):
    if not HAS_XL:
        return
    try:
        ts    = datetime.now().strftime("%Y%m%d_%H%M")
        path  = RAW_DIR / f"{symbol}_chain_{ts}.xlsx"
        wb    = openpyxl.Workbook()
        ws    = wb.active
        ws.title = "CHAIN"

        HDR_FILL = PatternFill("solid", fgColor="0d0d1a")
        HDR_FONT = Font(bold=True, color="FFFFFF", size=9, name="Calibri")
        AL_CTR   = Alignment(horizontal="center", vertical="center")

        strikes = chain.get("strikes", [])
        if not strikes:
            return

        cols = list(strikes[0].keys())
        for ci, col in enumerate(cols, 1):
            c = ws.cell(1, ci, col)
            c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = AL_CTR
            ws.column_dimensions[get_column_letter(ci)].width = 13

        ATM_FILL = PatternFill("solid", fgColor="1a3a1a")
        BUY_FILL = PatternFill("solid", fgColor="0d3b14")

        for ri, s in enumerate(strikes, 2):
            is_atm = s.get("ATM") == "ATM"
            is_buy = s.get("CE_BuySc", 0) >= 5 or s.get("PE_BuySc", 0) >= 5
            for ci, col in enumerate(cols, 1):
                val = s.get(col, "")
                if isinstance(val, float):
                    val = round(val, 4)
                c = ws.cell(ri, ci, val)
                c.font = Font(name="Calibri", size=9, color="FFFFFF")
                c.alignment = AL_CTR
                if is_atm:  c.fill = ATM_FILL
                elif is_buy: c.fill = BUY_FILL

        # Summary sheet
        ws2 = wb.create_sheet("SUMMARY")
        meta = [
            ("Symbol",      chain.get("symbol")),
            ("Spot",        chain.get("spot")),
            ("VIX%",        chain.get("vix")),
            ("DTE",         chain.get("dte")),
            ("Expiry",      chain.get("expiry")),
            ("PCR",         chain.get("pcr")),
            ("Max Pain",    chain.get("max_pain")),
            ("CE Wall",     chain.get("ce_wall")),
            ("PE Wall",     chain.get("pe_wall")),
            ("Gamma Flip",  chain.get("gamma_flip")),
            ("1σ Move",     chain.get("move_1sd")),
            ("Bias",        chain.get("bias")),
            ("Net GEX",     chain.get("net_gex")),
            ("Timestamp",   chain.get("timestamp")),
        ]
        for ri, (k, v) in enumerate(meta, 1):
            ws2.cell(ri, 1, k).font  = Font(bold=True, name="Calibri", size=9, color="AAAAFF")
            ws2.cell(ri, 2, v).font  = Font(name="Calibri", size=9, color="FFFFFF", bold=True)

        wb.save(path)
        # Also save latest copy
        latest = RAW_DIR / f"{symbol}_latest.json"
        with open(latest, "w", encoding="utf-8") as f:
            # Save without strikes array (too big) for meta-only reads
            meta_only = {k: v for k, v in chain.items() if k != "strikes"}
            json.dump(meta_only, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [excel] Warning: {e}")

# ── Main Fetch Logic ─────────────────────────────────────────────────────────
def do_fetch(symbols: list, expiry_map: dict = None,
             force: bool = False, rf: float = RF, strike_filter: float = None,
             stype_override: str = None) -> dict:
    """
    Fetch and process chain(s).
    force=True bypasses market-hours check.
    Returns {sym: chain_dict} for successfully fetched symbols.
    """
    results = {"_errors": {}}

    # Fetch VIX first
    vix_data = fetch_vix()
    if vix_data:
        with LOCK:
            STATE["vix"] = vix_data
        print(f"  [VIX] {vix_data['value']}% ({vix_data.get('pct',0):+.2f}%)")
    vix_val = (vix_data["value"] if vix_data else
               (STATE["vix"]["value"] if STATE.get("vix") else 18.5))

    # All known indices
    # ALL_INDEX_SYMS moved to top

    for sym in symbols:
        sym = sym.upper()
        print(f"  [NSE] Fetching {sym}…")
        
        # Helper for fallback
        def try_fallback():
            print(f"    ⚠️  {sym}: NSE fetch failed. Falling back to local JSON...")
            path_opt = OPTION_CHAIN_DIR / f"{sym}_chain.json"
            path_raw = RAW_DIR / f"{sym}_chain.json"
            
            local_path = None
            if path_opt.exists() and path_raw.exists():
                # Pick newest
                if path_raw.stat().st_mtime > path_opt.stat().st_mtime:
                    local_path = path_raw
                else:
                    local_path = path_opt
            elif path_opt.exists():
                local_path = path_opt
            elif path_raw.exists():
                local_path = path_raw
            
            if local_path and local_path.exists():
                try:
                    with open(local_path, "r", encoding="utf-8") as f:
                        raw_json = json.load(f)

                    # Already processed (has 'strikes' key from a previous server run)
                    if "strikes" in raw_json and isinstance(raw_json.get("strikes"), list) and raw_json["strikes"]:
                        raw_json["source"] = "local_json"
                        with LOCK:
                            STATE["chains"][sym] = raw_json
                            STATE["status"] = "ok (local)"
                        print(f"    ✅ {sym}: Loaded pre-processed chain ({len(raw_json['strikes'])} strikes)")
                        results[sym] = raw_json
                        return True

                    # Raw NSE API format — process it through process_chain()
                    fb_exps = raw_json.get("records", {}).get("expiryDates", [])
                    if not fb_exps:
                        items = raw_json.get("records", {}).get("data", [])
                        seen = set()
                        fb_exps = []
                        for item in items:
                            ed = item.get("expiryDates") or item.get("expiryDate", "")
                            if ed and ed not in seen:
                                seen.add(ed)
                                fb_exps.append(ed)
                    fb_exp = (expiry_map or {}).get(sym) or (fb_exps[0] if fb_exps else "")
                    fb_vix = vix_val if vix_val else 18.5
                    chain = process_chain(raw_json, sym, fb_exp, fb_vix, fb_exps or [fb_exp])
                    if chain:
                        chain["source"] = "local_json"
                        with LOCK:
                            STATE["chains"][sym] = chain
                            STATE["status"] = f"ok (local_processed:{sym})"
                        print(f"    ✅ {sym}: Processed from local JSON — {len(chain['strikes'])} strikes | Spot:{chain['spot']} | PCR:{chain['pcr']}")
                        results[sym] = chain
                        # Save processed version to Option_Chain_Data
                        try:
                            pfile = OPTION_CHAIN_DIR / f"{sym}_chain.json"
                            pfile.write_text(json.dumps(chain), encoding="utf-8")
                        except: pass
                        return True
                    else:
                        print(f"    ✗ {sym}: process_chain() returned None — spot=0 or no data in file")
                except Exception as fb_e:
                    print(f"    ✗ {sym}: Fallback error: {fb_e}")
        # ── BSE SENSEX SUPPORT ───────────────────────────────────────────────
        if sym == "SENSEX":
            print(f"    [BSE] Fetching SENSEX Option Chain...")
            try:
                bse_url = "https://api.bseindia.com/BseIndiaAPI/api/DeriOptionChain/w?index_code=1&exptype=CUR"
                raw_bse = nse_get(bse_url)
                if raw_bse and "data" in raw_bse:
                    # Map BSE to NSE-like structure for process_chain
                    b_data = raw_bse["data"]
                    rows = []
                    exps = sorted(list(set(r.get("expiry_date") for r in b_data["oc"] if r.get("expiry_date"))))
                    target = (expiry_map or {}).get(sym) or (exps[0] if exps else "")
                    
                    for br in b_data["oc"]:
                        rows.append({
                            "strikePrice": float(br.get("strike_price",0)),
                            "expiryDate":  br.get("expiry_date"),
                            "CE": {
                                "openInterest": float(br.get("call_oi",0)),
                                "changeinOpenInterest": float(br.get("call_change_oi",0)),
                                "totalTradedVolume": float(br.get("call_volume",0)),
                                "lastPrice": float(br.get("call_ltp",0)),
                                "impliedVolatility": float(br.get("call_iv",0) or 0)
                            },
                            "PE": {
                                "openInterest": float(br.get("put_oi",0)),
                                "changeinOpenInterest": float(br.get("put_change_oi",0)),
                                "totalTradedVolume": float(br.get("put_volume",0)),
                                "lastPrice": float(br.get("put_ltp",0)),
                                "impliedVolatility": float(br.get("put_iv",0) or 0)
                            }
                        })
                    raw = {"records": {"underlyingValue": float(b_data.get("underlying_value",0)), "data": rows, "expiryDates": exps}}
                    chain = process_chain(raw, sym, target, vix_val, exps, rf)
                    if chain:
                        print(f"    ✅ [BSE] {sym} Processed — {len(chain['strikes'])} strikes")
                        with LOCK: STATE["chains"][sym] = chain
                        # Save to historical snapshot
                        save_processed(chain, sym, ts)
                        continue
            except Exception as be:
                print(f"    ⚠️  [BSE] Fetch error: {be}")
            
            if not try_fallback():
                print(f"    ✗ {sym}: Sensex fetch failed and no local data.")
            continue

        # 3a: Get Meta/Expiries
        meta_url = f"https://www.nseindia.com/api/option-chain-contract-info?symbol={sym}"
        mdata = nse_get(meta_url)
        
        if not mdata:
            if isinstance(mdata, dict) and "error" in mdata:
                results["_errors"][sym] = mdata["error"]
            try_fallback()
            continue

        expiries = mdata.get("expiryDates", [])
        if not expiries:
            print(f"    ⚠️  {sym}: No expiries found.")
            try_fallback()
            continue
            
        target_expiry = (expiry_map or {}).get(sym) or expiries[0]
        # Dynamically discover Lot Size if not in LOT dict
        dyn_lot = mdata.get("lotSize", 0)
        if dyn_lot and sym not in LOT:
            LOT[sym] = dyn_lot
            print(f"    [META] Discovered Lot Size for {sym}: {dyn_lot}")
        
        # 3c: Fetch Chain v3 with fallback to standard endpoints
        global ALL_INDEX_SYMS
        stype = stype_override or ("Indices" if sym in ALL_INDEX_SYMS else "Equities")
        
        # Try different endpoints in order of reliability
        endpoints = []
        if target_expiry:
            # v3 requires expiry and is the most reliable for current site
            endpoints.append(f"https://www.nseindia.com/api/option-chain-v3?type={stype}&symbol={sym}&expiry={target_expiry}")
        
        # Standard endpoints as fallback
        endpoints.append(f"https://www.nseindia.com/api/option-chain-{stype.lower()}?symbol={sym}")
        
        raw = None
        for url in endpoints:
            print(f"    [fetch] {sym} via {url.split('?')[0].split('/')[-1]}...")
            raw = nse_get(url)
            # Critical check: Does the response have the data we need?
            if raw and isinstance(raw, dict) and (raw.get("records", {}).get("data") or raw.get("filtered", {}).get("data")):
                print(f"    [fetch] ✅ Data received from {url.split('?')[0].split('/')[-1]}")
                break
            else:
                if raw:
                    print(f"    [fetch] ⚠️  Invalid JSON structure from {url.split('?')[0].split('/')[-1]}")
                raw = None # Reset for next attempt
        
        if not raw:
            if isinstance(raw, dict) and "error" in raw:
                results["_errors"][sym] = raw["error"]
            print(f"    [fetch] ✗ {sym}: Chain fetch failed (all endpoints)")
            try_fallback()
            continue
            
        chain = process_chain(raw, sym, target_expiry, vix_val, expiries, rf)
        if not chain:
            print(f"    ✗ {sym}: processing failed")
            try_fallback()
            continue

        # Filter by strike if requested
        if strike_filter:
            original_count = len(chain["strikes"])
            chain["strikes"] = [s for s in chain["strikes"] if abs(s["K"] - strike_filter) < 1.0]
            print(f"    🎯 Filtered: {strike_filter} (remaining {len(chain['strikes'])} strikes)")

        ts = datetime.now().strftime("%d-%b-%Y %H:%M:%S")
        # After processing, update state individually to avoid holding Lock too long
        with LOCK:
            STATE["chains"][sym]   = chain
            STATE["fetches"]      += 1
            STATE["last_fetch"]    = ts
            STATE["status"]        = f"ok ({sym})"
            if sym not in STATE["history"]:
                STATE["history"][sym] = []
            snap = {
                "ts": ts, "spot": chain["spot"], "vix": vix_val,
                "pcr": chain["pcr"], "ce_wall": chain["ce_wall"],
                "pe_wall": chain["pe_wall"], "gamma_flip": chain["gamma_flip"],
                "net_gex": chain["net_gex"], "bias": chain["bias"],
                "max_pain": chain["max_pain"],
            }
            STATE["history"][sym].append(snap)
            if len(STATE["history"][sym]) > MAX_HISTORY:
                STATE["history"][sym] = STATE["history"][sym][-MAX_HISTORY:]
            
            # User request: Maintain per-minute data for chart (historical JSONs)
            try:
                hist_dir = OPTION_CHAIN_DIR / "history" / sym
                hist_dir.mkdir(parents=True, exist_ok=True)
                # Cleanup old files (keep last 500 minutes)
                h_files = sorted(list(hist_dir.glob("*.json")))
                if len(h_files) > 500:
                    for old_f in h_files[:-500]: old_f.unlink()
                
                # --- FIX: Stop repeated saves after market hours (15:35) ---
                now_dt = datetime.now()
                is_after_market = now_dt.strftime('%H:%M') > '15:35'
                today_prefix = now_dt.strftime('%Y%m%d')
                
                skip_save = False
                if is_after_market:
                    # Count today's files after 15:35
                    today_after_files = [f for f in h_files if f.name.startswith(today_prefix) and f.name.split('_')[1] > "153500"]
                    if len(today_after_files) >= 2:
                        skip_save = True
                
                if not skip_save:
                    h_file = hist_dir / f"{now_dt.strftime('%Y%m%d_%H%M%S')}.json"
                    h_file.write_text(json.dumps(chain), encoding="utf-8")
                    print(f"    Saved hist: {h_file.name}")
                else:
                    print(f"    Skipping hist save for {sym} (Market Closed & After-hours limit reached)")
                
                # Update latest
                latest_p = OPTION_CHAIN_DIR / f"{sym}_latest.json"
                latest_p.write_text(json.dumps(chain), encoding="utf-8")
            except Exception as he:
                print(f"    ⚠️  Hist save error: {he}")

        save_excel(chain, sym)
        results[sym] = chain
        print(f"    ✓ {sym}: {len(chain['strikes'])} strikes | "
              f"Spot:{chain['spot']} | PCR:{chain['pcr']} | {chain['bias']}")
        time.sleep(random.uniform(0.8, 1.5))

    return results


# ── Auto-Refresh Thread ──────────────────────────────────────────────────────
def auto_thread(symbols: list, mins: int, expiry_map: dict, force: bool):
    print(f"  [AUTO] Every {mins} min — market hours only (force={force})")
    print(f"  [AUTO] Initial fetch on startup...")
    try:
        do_fetch(symbols, expiry_map, force=force)
    except Exception as e:
        print(f"  [AUTO] Initial fetch error: {e}")
        traceback.print_exc()

    while True:
        try:
            time.sleep(mins * 60)
            if not force and not is_market_open():
                now = datetime.now()
                print(f"  [AUTO] {now.strftime('%H:%M')} — market closed, skipping "
                      f"(use --force to override)")
                continue
            print(f"\n  [AUTO] {datetime.now().strftime('%H:%M:%S')} — fetching {symbols}…")
            do_fetch(symbols, expiry_map, force=force)
        except Exception as e:
            print(f"  [AUTO] Error: {e}")
            traceback.print_exc()
# ── HTTP Request Handler ─────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # silence Apache-style logs

    def handle_error(self):
        pass  # suppress error output for client disconnects

    def handle(self):
        try:
            super().handle()
        except (ConnectionAbortedError, ConnectionResetError,
                BrokenPipeError, OSError):
            pass  # browser closed connection — normal, ignore

    def send_json(self, obj: dict, code: int = 200):
        body = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
        try:
            self.send_response(code)
            self.send_header("Content-Type",   "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Access-Control-Allow-Origin",  "*")
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.send_header("Cache-Control",  "no-cache, no-store, must-revalidate")
            self.end_headers()
            self.wfile.write(body)
        except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError, OSError):
            pass  # Browser closed connection early — normal, ignore silently

    def do_OPTIONS(self):
        try:
            self.send_response(204)
            self.send_header("Access-Control-Allow-Origin",  "*")
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.end_headers()
        except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError, OSError):
            pass

    def do_GET(self):
        parsed = urlparse(self.path)
        path   = parsed.path.rstrip("/")
        qs     = parse_qs(parsed.query)

        def qp(k, default=""):
            return qs.get(k, [default])[0]

        sym    = qp("symbol", "NIFTY").upper()
        expiry = qp("expiry", "")
        strike = qp("strike", "")
        stype_in = qp("type", "").capitalize() # Indices | Equities
        force  = qp("force",  "false").lower() in ("1", "true", "yes")
        sig_t  = qp("sig_type", "buy").lower()     # buy | sell | all (renamed from type)
        min_sc = int(qp("min_score", "5"))
        min_oi = float(qp("min_oi",  "100000"))
        max_iv = float(qp("max_iv",  "50"))

        strike_f = float(strike) if strike else None

        # ── /api/status ──────────────────────────────────────────
        if path == "/api/status":
            with LOCK:
                self.send_json({
                    "ok": True,
                    "server":       "NSE Local Server v3.0",
                    "status":       STATE["status"],
                    "cached":       list(STATE["chains"].keys()),
                    "last_fetch":   STATE["last_fetch"],
                    "fetches":      STATE["fetches"],
                    "errors":       STATE["errors"],
                    "server_start": STATE["server_start"],
                    "market":       market_status_dict(),
                    "vix":          STATE.get("vix"),
                    "session_age_s": int(time.time() - SESSION_AGE) if SESSION_AGE else 0,
                    "ts":           datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
                })

        # ── /api/market_status ───────────────────────────────────
        elif path == "/api/market_status":
            self.send_json({"ok": True, **market_status_dict()})

        # ── /api/chain ───────────────────────────────────────────
        elif path == "/api/chain":
            with LOCK:
                d = STATE["chains"].get(sym)
            if d:
                # Ensure we send the full strikes array (crucial for dashboard)
                self.send_json({"ok": True, "source": d.get("source", "cache"), **d})
            else:
                self.send_json({
                    "ok": False,
                    "error": f"No cached data for {sym}.",
                    "hint":  f"Symbol {sym} either not fetched yet or invalid.",
                }, 202)

        # ── /api/fetch ───────────────────────────────────────────
        elif path == "/api/fetch":
            mkt = is_market_open()
            # Off-market guard: require force=true
            if not mkt and not force:
                self.send_json({
                    "ok":          False,
                    "market_open": False,
                    "error":       "Market is CLOSED. NSE proxy may be unavailable after hours.",
                    "hint":        "Add ?force=true to fetch anyway (data may be stale/blocked).",
                    "market":      market_status_dict(),
                    "cached_available": sym in STATE["chains"],
                    "last_fetch":  STATE.get("last_fetch"),
                }, 200)
                return

            if force and not mkt:
                print(f"  [FETCH] ⚠️  After-hours force fetch: {sym}")

            try:
                # Pass strike_filter and stype_override to do_fetch
                res = do_fetch([sym], {sym: expiry}, force=force, strike_filter=strike_f, stype_override=stype_in)
                if res and sym in res:
                    chain = res[sym]
                    self.send_json({"ok": True, "source": chain.get("source", "live"),
                                    "force_fetch": force, **chain})
                else:
                    err_msg = res.get("_errors", {}).get(sym) or "NSE fetch failed — Unknown error"
                    self.send_json({"ok": False, "error": err_msg}, 500)
            except Exception as e:
                # Return cached if available
                with LOCK:
                    cached = STATE["chains"].get(sym)
                if cached:
                    self.send_json({
                        "ok": True, "source": "stale_cache",
                        "warning": f"NSE fetch failed ({str(e)}). Returning last cached data.",
                        **cached,
                    })
                else:
                    self.send_json({
                        "ok":          False,
                        "error":       f"NSE fetch failed: {str(e)}",
                        "hint":        "Download CSV from nseindia.com and use file-drop in dashboard.",
                        "market_open": mkt,
                    }, 503)

        # ── /api/vix ─────────────────────────────────────────────
        elif path == "/api/vix":
            with LOCK:
                cached_vix = STATE.get("vix")
            if cached_vix:
                self.send_json({"ok": True, "source": "cache", **cached_vix})
            else:
                vix = fetch_vix()
                if vix:
                    with LOCK:
                        STATE["vix"] = vix
                    self.send_json({"ok": True, "source": "live", **vix})
                else:
                    self.send_json({"ok": False, "value": 18.5,
                                   "error": "VIX fetch failed"})

        # ── /api/screener ─────────────────────────────────────────
        elif path == "/api/screener":
            with LOCK:
                chain = STATE["chains"].get(sym)
            if not chain:
                # Try to fetch first
                vv = STATE["vix"]["value"] if STATE.get("vix") else 18.5
                raw = nse_get(f"https://www.nseindia.com/api/option-chain-indices?symbol={sym}")
                if raw:
                    chain = process_chain(raw, sym, expiry, vv)
                    if chain:
                        with LOCK:
                            STATE["chains"][sym] = chain
                if not chain:
                    self.send_json({"ok": False, "error": f"No data for {sym}"}, 404)
                    return

            screener = build_screener(chain, sig_type=sig_t,
                                      min_score=min_sc, min_oi=min_oi,
                                      max_iv=max_iv)
            self.send_json({"ok": True, **screener})

        # ── /api/multi ────────────────────────────────────────────
        elif path == "/api/multi":
            syms_raw = qp("symbols", "NIFTY,BANKNIFTY")
            syms     = [s.strip().upper() for s in syms_raw.split(",") if s.strip()]
            mkt      = is_market_open()

            if not mkt and not force:
                self.send_json({
                    "ok":          False,
                    "market_open": False,
                    "error":       "Market closed. Use ?force=true to fetch after hours.",
                    "symbols":     syms,
                    "market":      market_status_dict(),
                }, 200)
                return

            results = {}
            vv = STATE["vix"]["value"] if STATE.get("vix") else 18.5
            for s in syms:
                raw = nse_get(f"https://www.nseindia.com/api/option-chain-indices?symbol={s}")
                if raw:
                    c = process_chain(raw, s, "", vv)
                    if c:
                        with LOCK:
                            STATE["chains"][s] = c
                        results[s] = {
                            "spot": c["spot"], "pcr": c["pcr"], "bias": c["bias"],
                            "ce_wall": c["ce_wall"], "pe_wall": c["pe_wall"],
                            "best_ce": c["best_ce_strike"], "best_pe": c["best_pe_strike"],
                            "best_ce_score": c["best_ce_score"],
                            "best_pe_score": c["best_pe_score"],
                            "strikes": c["strikes_count"],
                            "timestamp": c["timestamp"],
                        }
                time.sleep(1)
            self.send_json({
                "ok": True, "fetched": list(results.keys()),
                "results": results,
                "ts": datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
            })


        # ── /api/nse-proxy ──────────────────────────────────────
        elif path == "/api/nse-proxy":
            target_url = qs.get("url", [""])[0]
            if not target_url:
                self.send_json({"ok": False, "msg": "url param required"}, 400)
            else:
                ensure_session()
                try:
                    r = SESSION.get(target_url, timeout=15)
                    if r.status_code == 200:
                        try:
                            data = r.json()
                            self.send_json({"ok": True, "data": data})
                        except:
                            # Return raw text
                            try:
                                self.send_response(200)
                                self.send_header("Content-Type", "text/plain; charset=utf-8")
                                self.send_header("Access-Control-Allow-Origin", "*")
                                self.end_headers()
                                self.wfile.write(r.content)
                            except (ConnectionAbortedError, BrokenPipeError): pass
                    else:
                        self.send_json({"ok": False, "status": r.status_code, "msg": f"NSE Server returned {r.status_code}"})
                except Exception as e:
                    self.send_json({"ok": False, "msg": f"Network error: {str(e)}"})

        # ── /api/nse-ad — Advance/Decline data ──────────────────
        elif path == "/api/nse-ad":
            ensure_session()
            ad_url = "https://www.nseindia.com/api/advance-decline?index=NIFTY%20500"
            try:
                r = SESSION.get(ad_url, timeout=15)
                if r.status_code == 200:
                    self.send_json({"ok": True, "data": r.json()})
                else:
                    self.send_json({"ok": False, "status": r.status_code})
            except Exception as e:
                self.send_json({"ok": False, "msg": str(e)})

        # ── /api/oi-spurts — OI Spurts (live + DB fallback + after-hours) ──
        elif path == "/api/oi-spurts":
            force    = qs.get("force", ["0"])[0] == "1"
            today    = datetime.now().strftime("%d-%b-%Y")
            fetch_ts = time.time()
            
            # ── In-memory cache (3-min TTL during market hours) ──
            cached_data = getattr(self.server, "_oi_cache", None)
            cached_ts   = getattr(self.server, "_oi_cache_ts", 0)
            if cached_data and not force and (fetch_ts - cached_ts) < 180:
                self.send_json({"ok":True,"source":"memory_cache","age":int(fetch_ts-cached_ts),**cached_data})
                return
            
            # ── Helper: classify and structure raw NSE items ──
            def classify_items(items):
                lb, sb, lu, sc = [], [], [], []
                for item in (items if isinstance(items, list) else []):
                    try:
                        sym   = item.get("symbol","") or item.get("underlying","") or ""
                        if not sym: continue
                        pchg  = float(item.get("latestPrice",0) or item.get("priceChangePercent",0) or item.get("pChange",0) or 0)
                        oipct = float(item.get("openInterestPerChange",0) or item.get("oiChangePct",0) or item.get("changeinOIPerChange",0) or 0)
                        row   = {
                            "symbol":sym,
                            "ltp":   float(item.get("latestPrice",0) or item.get("currentPrice",0) or 0),
                            "pChange": round(pchg,2),
                            "oi":    int(item.get("openInterest",0) or item.get("currentOI",0) or 0),
                            "oiChange": int(item.get("openInterestChange",0) or item.get("changeinOpenInterest",0) or 0),
                            "oiChangePct": round(oipct,2),
                            "volume": int(item.get("noOfContractsTraded",0) or item.get("totalTradedVolume",0) or 0),
                            "iv":    float(item.get("impliedVolatility",0) or 0),
                            "expiry": item.get("expiryDate","") or item.get("expiry","") or "",
                        }
                        pup = pchg >= 0; oiup = oipct >= 0
                        row["signal"] = "long_buildup" if pup and oiup else "short_buildup" if not pup and oiup else "long_unwinding" if not pup and not oiup else "short_covering"
                        [lb,sb,lu,sc][["long_buildup","short_buildup","long_unwinding","short_covering"].index(row["signal"])].append(row)
                    except: continue
                srt = lambda lst: sorted(lst, key=lambda x: abs(x.get("oiChangePct",0)), reverse=True)
                return {"long_buildup":srt(lb)[:50],"short_buildup":srt(sb)[:50],
                        "long_unwinding":srt(lu)[:50],"short_covering":srt(sc)[:50],
                        "total":len(lb)+len(sb)+len(lu)+len(sc)}
            
            # ── STEP 1: Try live NSE fetch ──
            live_ok = False
            ensure_session()
            for oi_url in [
                "https://www.nseindia.com/api/live-analysis-oi-spurts-underlyings",
                "https://www.nseindia.com/api/oi-spurts?limit=300",
                "https://www.nseindia.com/api/liveanalysis/oi-spurts",
            ]:
                try:
                    r = SESSION.get(oi_url, timeout=15)
                    if r.status_code == 200 and len(r.content) > 100:
                        raw  = r.json()
                        items = raw.get("data", raw) if isinstance(raw, dict) else raw
                        if isinstance(items, list) and len(items) > 0:
                            result = classify_items(items)
                            if result["total"] > 0:
                                result.update({"ok":True,"source":"live_nse","ts":datetime.now().strftime("%d-%b-%Y %H:%M:%S"),"date":today})
                                # Save to memory cache
                                self.server._oi_cache    = result
                                self.server._oi_cache_ts = fetch_ts
                                # Save to DB (all rows combined)
                                all_rows = result["long_buildup"]+result["short_buildup"]+result["long_unwinding"]+result["short_covering"]
                                _db_save_oi_spurts(all_rows, today, datetime.now().strftime("%H:%M:%S"), fetch_ts)
                                print(f"  [OI] ✅ Live: {result['total']} underlyings saved to DB")
                                self.send_json(result)
                                live_ok = True
                                break
                except Exception as e:
                    print(f"  [OI] warn {oi_url}: {e}")
                    continue
            
            if live_ok: return
            
            # ── STEP 2: DB fallback (today or most recent date) ──
            db_rows, db_date = _db_load_oi_spurts()
            if db_rows:
                result = classify_items([{**r, "latestPrice":r.get("ltp",0),
                    "priceChangePercent":r.get("pChange",0),
                    "openInterestPerChange":r.get("oiChangePct",0),
                    "openInterestChange":r.get("oiChange",0),
                    "openInterest":r.get("oi",0),
                    "noOfContractsTraded":r.get("volume",0),
                    "impliedVolatility":r.get("iv",0),
                    "expiryDate":r.get("expiry",""),
                    "symbol":r.get("symbol","")} for r in db_rows])
                stale = db_date != today
                result.update({"ok":True,"source":"db","db_date":db_date,"stale":stale,
                               "ts":db_rows[0].get("fetch_time","") if db_rows else "",
                               "date":db_date,
                               "msg": f"Showing data from {db_date}" + (" (previous trading day)" if stale else "")})
                print(f"  [OI] DB: {result['total']} rows from {db_date}")
                self.send_json(result)
                return
            
            # ── STEP 3: Nothing available ──
            self.send_json({"ok":False,"msg":"No OI spurts data available. Start server and try again."})


        # ── /api/live-market — Live indices + gainers/losers ─────
        elif path == "/api/live-market":
            ensure_session()
            index = qs.get("index", ["NIFTY 50"])[0]
            try:
                r = SESSION.get(f"https://www.nseindia.com/api/equity-stockIndices?index={index.replace(' ','%20')}", timeout=15)
                if r.status_code == 200:
                    self.send_json({"ok": True, "data": r.json()})
                else:
                    self.send_json({"ok": False})
            except Exception as e:
                self.send_json({"ok": False, "msg": str(e)})

        # ── /api/all-indices — All NSE indices ───────────────────
        elif path == "/api/all-indices":
            ensure_session()
            try:
                r = SESSION.get("https://www.nseindia.com/api/allIndices", timeout=15)
                if r.status_code == 200:
                    self.send_json({"ok": True, "data": r.json()})
                else:
                    self.send_json({"ok": False})
            except Exception as e:
                self.send_json({"ok": False, "msg": str(e)})

        # ── /api/premarket — Pre-market FO data ──────────────────
        elif path == "/api/premarket":
            ensure_session()
            try:
                r = SESSION.get("https://www.nseindia.com/api/market-data-pre-open?key=FO", timeout=15)
                if r.status_code == 200:
                    self.send_json({"ok": True, "data": r.json()})
                else:
                    self.send_json({"ok": False})
            except Exception as e:
                self.send_json({"ok": False, "msg": str(e)})

        # ── /api/file-check — Check if file exists in NSE_raw_data
        elif path == "/api/file-check":
            fname = qs.get("name", [""])[0].replace("/", "_").replace("\\", "_")
            fpath = RAW_DIR / fname
            exists = fpath.exists()
            size   = fpath.stat().st_size if exists else 0
            self.send_json({"ok": True, "exists": exists, "size": size,
                           "name": fname, "path": str(fpath) if exists else ""})

        # ── /api/files — List files in NSE_raw_data ─────────────
        elif path == "/api/files":
            files = []
            for p in sorted(RAW_DIR.iterdir()):
                if p.is_file() and not p.name.endswith(".tmp"):
                    files.append({
                        "name": p.name,
                        "size": p.stat().st_size,
                        "date": p.stat().st_mtime,
                        "sizeKB": round(p.stat().st_size / 1024, 1)
                    })
            self.send_json({"ok": True, "files": files, "count": len(files),
                           "dir": str(RAW_DIR)})

        # ── /api/delete-file — Delete a file from NSE_raw_data ──
        elif path == "/api/delete-file":
            fname = qs.get("name", [""])[0].replace("/", "_").replace("\\", "_")
            fpath = RAW_DIR / fname
            if fpath.exists() and fpath.is_file():
                try:
                    fpath.unlink()
                    self.send_json({"ok": True, "deleted": fname})
                except Exception as e:
                    self.send_json({"ok": False, "msg": str(e)})
            else:
                self.send_json({"ok": False, "msg": "File not found: " + fname})

        # ── /api/history ──────────────────────────────────────────
        elif path == "/api/history":
            # Load in-memory history
            with LOCK:
                hist = list(STATE["history"].get(sym, []))
            
            # If in-memory is empty, try to load from disk (historical snapshots)
            if not hist:
                try:
                    hist_dir = OPTION_CHAIN_DIR / "history" / sym
                    if hist_dir.exists():
                        # Get last 200 snapshots
                        m_files = sorted(list(hist_dir.glob("*.json")))[-200:]
                        for mf in m_files:
                            try:
                                hj = json.loads(mf.read_text(encoding="utf-8"))
                                # Extract summary for history chart
                                hist.append({
                                    "ts": hj.get("timestamp", mf.stem),
                                    "spot": hj.get("spot"),
                                    "vix": hj.get("vix"),
                                    "pcr": hj.get("pcr"),
                                    "ce_wall": hj.get("ce_wall"),
                                    "pe_wall": hj.get("pe_wall"),
                                    "bias": hj.get("bias")
                                })
                            except: continue
                except: pass

            self.send_json({
                "ok": True, "symbol": sym,
                "count": len(hist), "data": hist,
                "note": "Loaded from disk" if not STATE["history"].get(sym) else "Live"
            })

        # ── /api/symbols ──────────────────────────────────────────
        elif path == "/api/symbols":
            with LOCK:
                cached = list(STATE["chains"].keys())
            self.send_json({
                "ok": True,
                "all":    list(LOT.keys()),
                "cached": cached,
                "lot_sizes": LOT,
            })

        # ── /api/refresh_session ─────────────────────────────────

        elif path == "/api/bhav":
            # Download bhav copy, SAR, DAT, SPURRT files from NSE
            btype = qs.get("type", ["equity"])[0]
            # Accept explicit date param (DDMONYYYY) or auto-find last trading day
            explicit_date = qs.get("date", [None])[0]
            ensure_session()
            today = datetime.now()
            # Try last 7 days in case of holiday
            for days_back in range(0, 8):
                dt = today - timedelta(days=days_back)
                if dt.weekday() >= 5:  # skip weekends (Saturday=5, Sunday=6)
                    continue
                dd   = dt.strftime("%d")
                mm   = dt.strftime("%m")
                yyyy = dt.strftime("%Y")
                mon  = dt.strftime("%b").upper()
                date = f"{dd}{mm}{yyyy}"
                
                urls_to_try = []
                # Check if file already exists in NSE_raw_data (skip re-download)
                def check_existing(fname_pattern):
                    """Return content if file exists AND date in filename matches fname_pattern's date"""
                    import re as _re
                    # Extract date from pattern (8-digit DDMMYYYY like 20032026)
                    pat_date = _re.search(r'\d{8}', fname_pattern)
                    pat_date_str = pat_date.group(0) if pat_date else None
                    for p in RAW_DIR.iterdir():
                        if fname_pattern.lower() in p.name.lower() and p.stat().st_size > 200:
                            # If pattern has a date, file name must contain that same date
                            if pat_date_str and pat_date_str not in p.name:
                                continue  # Skip — different date, avoid stale cache
                            print(f"  [bhav] Using cached: {p.name} ({p.stat().st_size//1024}KB)")
                            try:
                                content = p.read_bytes()
                                try: return content.decode("utf-8-sig")
                                except: return content.decode("latin-1", errors="replace")
                            except: pass
                    return None

                if btype == "equity":
                    # Check cache first
                    cached = check_existing(f"sec_bhavdata_full_{date}") or check_existing(f"bhavdata_full_{date}")
                    if cached:
                        try:
                            self.send_response(200)
                            self.send_header("Content-Type", "text/csv; charset=utf-8")
                            self.send_header("Access-Control-Allow-Origin", "*")
                            self.send_header("X-Filename", f"sec_bhavdata_full_{date}.csv")
                            self.send_header("X-Source", "cache")
                            self.end_headers()
                            self.wfile.write(cached.encode("utf-8"))
                        except (ConnectionAbortedError, BrokenPipeError): pass
                        return
                    urls_to_try = [
                        # EXACT URL from user: nsearchives.nseindia.com/products/content/
                        f"https://nsearchives.nseindia.com/products/content/sec_bhavdata_full_{date}.csv",
                        # Alternate archives paths
                        f"https://archives.nseindia.com/content/historical/EQUITIES/{yyyy}/{mon}/sec_bhavdata_full_{date}.csv",
                        f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0{dd}0{mm}{yyyy}_F_0000.csv",
                        f"https://archives.nseindia.com/content/historical/EQUITIES/{yyyy}/{mon}/cm{dd}{mon}{yyyy}bhav.csv.zip",
                    ]
                elif btype == "fo":
                    cached = check_existing(f"FNO_BC{date}") or check_existing(f"fo{dd}{mon}{yyyy}bhav")
                    if cached:
                        try:
                            self.send_response(200)
                            self.send_header("Content-Type", "text/csv; charset=utf-8")
                            self.send_header("Access-Control-Allow-Origin", "*")
                            self.send_header("X-Filename", f"FNO_BC{date}.DAT")
                            self.send_header("X-Source", "cache")
                            self.end_headers()
                            self.wfile.write(cached.encode("utf-8"))
                        except (ConnectionAbortedError, BrokenPipeError): pass
                        return
                    urls_to_try = [
                        # Exact URL from user — primary
                        f"https://nsearchives.nseindia.com/content/trdops/FNO_BC{date}.DAT",
                        # nser fobhav() format (2020+)
                        f"https://archives.nseindia.com/content/historical/DERIVATIVES/{yyyy}/{mon}/fo{dd}{mon}{yyyy}bhav.csv.zip",
                        # nser fobhavtoday() alternate
                        f"https://archives.nseindia.com/content/fo/BhavCopy_NSE_FO_0{dd}0{mm}{yyyy}_F_0000.csv",
                        f"https://nsearchives.nseindia.com/content/fo/BhavCopy_NSE_FO_{dd}{mm}{yyyy}.csv",
                    ]
                elif btype == "w52":   # 52-Week High/Low
                    cached = check_existing(f"CM_52_wk_High_low_{date}")
                    if cached:
                        try:
                            self.send_response(200)
                            self.send_header("Content-Type", "text/csv; charset=utf-8")
                            self.send_header("Access-Control-Allow-Origin", "*")
                            self.send_header("X-Filename", f"CM_52_wk_High_low_{date}.csv")
                            self.send_header("X-Source", "cache")
                            self.end_headers()
                            self.wfile.write(cached.encode("utf-8"))
                        except (ConnectionAbortedError, BrokenPipeError): pass
                        return
                    urls_to_try = [
                        # Primary NSE archives URL (most reliable)
                        f"https://nsearchives.nseindia.com/content/CM_52_wk_High_low_{date}.csv",
                        # Alternate archives domain
                        f"https://archives.nseindia.com/content/CM_52_wk_High_low_{date}.csv",
                        # www.nseindia.com path (sometimes works during market hours)
                        f"https://www.nseindia.com/content/equities/CM_52_wk_High_low_{date}.csv",
                        # Historical EQUITIES folder path
                        f"https://archives.nseindia.com/content/historical/EQUITIES/{yyyy}/{mon}/CM_52_wk_High_low_{date}.csv",
                    ]
                elif btype == "var":
                    urls_to_try = [
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_1.DAT",
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_2.DAT",
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_3.DAT",
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_4.DAT",
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_5.DAT",
                        f"https://archives.nseindia.com/content/nsccl/C_VAR1_{date}_6.DAT",
                    ]
                elif btype in ("spurrt", "nsccl"):
                    urls_to_try = [
                        # FII/DII participant OI data (NSCCL)
                        f"https://archives.nseindia.com/content/nsccl/fao_participant_oi_{date}.csv",
                        f"https://www.nseindia.com/content/nsccl/fao_participant_oi_{date}.csv",
                        # Alternate NSCCL file formats
                        f"https://archives.nseindia.com/content/nsccl/fao_participant_vol_{date}.csv",
                        f"https://archives.nseindia.com/content/nsccl/CMVOLT_{date}.CSV",
                        # Settlement price (SPURRT-like)
                        f"https://archives.nseindia.com/content/nsccl/FOSett_prce_{date}.csv",
                        # Combined OI (another NSCCL file)
                        f"https://archives.nseindia.com/content/nsccl/combineoi_{date}.zip",
                    ]
                
                for url in urls_to_try:
                    try:
                        r = SESSION.get(url, timeout=20)
                        if r.status_code == 200 and len(r.content) > 200:
                            # Save to disk
                            fname = url.split("/")[-1]
                            fpath = RAW_DIR / fname
                            # Write to temp file first to avoid permission errors on locked files
                            tmp_path = RAW_DIR / (fname + ".tmp")
                            try:
                                with open(tmp_path, "wb") as f:
                                    f.write(r.content)
                                # Rename (overwrite)
                                if fpath.exists():
                                    try: fpath.unlink()
                                    except: pass
                                tmp_path.rename(fpath)
                            except Exception as fe:
                                print(f"  [bhav] file write warn: {fe}")
                                fpath = tmp_path  # use temp if rename failed
                            size_kb = len(r.content)//1024
                            print(f"  [bhav] ✅ Downloaded: {fname} ({size_kb}KB)")
                            # Save 52W to DB for after-hours access
                            if btype == "w52":
                                try:
                                    w52_parsed = _parse_52w_csv(text)
                                    if w52_parsed:
                                        _db_save_week52(w52_parsed, datetime.now().strftime("%d-%b-%Y"), time.time())
                                        print(f"  [52W-DB] Saved {len(w52_parsed)} stocks to DB")
                                except Exception as dbe:
                                    print(f"  [52W-DB] warn: {dbe}")
                            # Extract CSV from ZIP if needed
                            import io, zipfile as zf_mod
                            content_bytes = r.content
                            if fname.endswith(".zip"):
                                try:
                                    with zf_mod.ZipFile(io.BytesIO(content_bytes)) as zf:
                                        csv_names = [n for n in zf.namelist() if n.lower().endswith(".csv")]
                                        if csv_names:
                                            content_bytes = zf.read(csv_names[0])
                                            fname = csv_names[0]
                                            print(f"  [bhav] Extracted: {fname} from ZIP ({len(content_bytes)//1024}KB)")
                                except Exception as ze:
                                    print(f"  [bhav] ZIP extract warn: {ze}")
                            try:
                                text = content_bytes.decode("utf-8-sig")
                            except Exception:
                                text = content_bytes.decode("latin-1", errors="replace")
                            try:
                                self.send_response(200)
                                self.send_header("Content-Type", "text/csv; charset=utf-8")
                                self.send_header("Access-Control-Allow-Origin", "*")
                                self.send_header("Content-Length", str(len(text.encode("utf-8"))))
                                self.send_header("X-Filename", fname)
                                self.send_header("X-Filesize", str(size_kb)+"KB")
                                self.send_header("X-Date", date)
                                self.end_headers()
                                self.wfile.write(text.encode("utf-8"))
                            except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError, OSError):
                                pass  # Browser disconnected
                            return
                        elif r.status_code == 200 and len(r.content) <= 200:
                            print(f"  [bhav] ⚠️ Empty response ({len(r.content)}B) for {url.split('/')[-1]} — trying next URL")
                            continue  # Try next URL
                    except Exception as e:
                        print(f"  [bhav] warn {url}: {e}")
                        continue
            
            # Nothing found — return 404 with helpful message
            self.send_json({"ok": False, "msg": f"No bhav data found for last 5 trading days. NSE may not have published yet."}, 404)

        # ── /api/week52 — 52W H/L (live + DB fallback + after-hours) ──
        elif path == "/api/week52":
            force = qs.get("force", ["0"])[0] == "1"
            today = datetime.now().strftime("%d-%b-%Y")
            fetch_ts = time.time()
            
            # ── STEP 1: Try live fetch from NSE archives ──
            def try_fetch_52w():
                d = datetime.now()
                for days_back in range(0, 8):
                    dt = d - timedelta(days=days_back)
                    if dt.weekday() >= 5: continue
                    dd   = dt.strftime("%d"); mm = dt.strftime("%m")
                    yyyy = dt.strftime("%Y"); mon = dt.strftime("%b").upper()
                    date_str = f"{dd}{mm}{yyyy}"
                    for url in [
                        f"https://nsearchives.nseindia.com/content/CM_52_wk_High_low_{date_str}.csv",
                        f"https://archives.nseindia.com/content/CM_52_wk_High_low_{date_str}.csv",
                        f"https://www.nseindia.com/content/equities/CM_52_wk_High_low_{date_str}.csv",
                        f"https://archives.nseindia.com/content/historical/EQUITIES/{yyyy}/{mon}/CM_52_wk_High_low_{date_str}.csv",
                    ]:
                        try:
                            r = SESSION.get(url, timeout=20)
                            if r.status_code == 200 and len(r.content) > 500:
                                text = r.content.decode("utf-8-sig", errors="replace")
                                rows = _parse_52w_csv(text)
                                if rows:
                                    print(f"  [52W] ✅ {len(rows)} stocks from {url.split('/')[-1]}")
                                    return rows, dt.strftime("%d-%b-%Y"), date_str
                        except Exception as e:
                            print(f"  [52W] warn {url.split('/')[-1]}: {e}")
                            continue
                return None, None, None
            
            ensure_session()
            rows52, fetch_date52, date_code = try_fetch_52w()
            
            if rows52:
                _db_save_week52(rows52, fetch_date52, fetch_ts)
                self.send_json({"ok":True,"source":"live_nse","date":fetch_date52,"count":len(rows52),"rows":rows52})
                return
            
            # ── STEP 2: DB fallback ──
            db_rows, db_date = _db_load_week52()
            if db_rows:
                stale = db_date != today
                self.send_json({"ok":True,"source":"db","date":db_date,"stale":stale,"count":len(db_rows),"rows":db_rows,
                                "msg":f"Showing data from {db_date}" + (" (previous trading day)" if stale else "")})
                return
            
            self.send_json({"ok":False,"msg":"No 52W data. Will fetch after market close (6 PM+)."})

        # ── /api/db-status — DB summary ──────────────────────────────
        elif path == "/api/db-status":
            conn = sqlite3.connect(str(DB_PATH))
            c = conn.cursor()
            c.execute("SELECT COUNT(*), MAX(fetch_date), MIN(fetch_date) FROM oi_spurts")
            oi = c.fetchone()
            c.execute("SELECT COUNT(*), MAX(fetch_date), MIN(fetch_date) FROM week52")
            w52 = c.fetchone()
            conn.close()
            self.send_json({"ok":True,"db_path":str(DB_PATH),
                            "oi_spurts":{"total":oi[0],"latest":oi[1],"oldest":oi[2]},
                            "week52":{"total":w52[0],"latest":w52[1],"oldest":w52[2]}})

        elif path == "/api/refresh_session":
            build_session(verbose=True)
            self.send_json({
                "ok": True,
                "cookies": len(SESSION.cookies) if SESSION else 0,
                "ts":      datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
            })

        # ── /api/snapshot ─────────────────────────────────────────
        elif path == "/api/snapshot":
            # Return latest snapshot JSON from disk
            p = RAW_DIR / f"{sym}_latest.json"
            if p.exists():
                try:
                    data = json.loads(p.read_text(encoding="utf-8"))
                    self.send_json({"ok": True, "source": "disk", **data})
                except Exception as e:
                    self.send_json({"ok": False, "error": str(e)}, 500)
            else:
                self.send_json({"ok": False, "error": f"No snapshot for {sym}"}, 404)


        elif path == "/api/gift":
            # GIFT Nifty live price from NSE allIndices
            try:
                data = nse_get("https://www.nseindia.com/api/allIndices")
                gift_price = None; nifty_price = None
                if data and "data" in data:
                    for item in data["data"]:
                        idx = item.get("index","")
                        if "GIFT" in idx.upper() and "NIFTY" in idx.upper():
                            gift_price = {
                                "ok": True,
                                "index": idx,
                                "price": float(item.get("last",0)),
                                "change": float(item.get("change",0)),
                                "changePct": float(item.get("percentChange",0)),
                                "open": float(item.get("open",0)),
                                "high": float(item.get("dayHigh",0)),
                                "low":  float(item.get("dayLow",0)),
                                "ts": datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
                            }
                        if idx == "NIFTY 50":
                            nifty_price = float(item.get("last",0))
                if gift_price:
                    if nifty_price:
                        gift_price["niftySpot"] = nifty_price
                        gift_price["premium"]   = round(gift_price["price"] - nifty_price, 2)
                    self.send_json(gift_price)
                else:
                    # GIFT Nifty may not appear in allIndices — return NIFTY 50 as fallback
                    for item in (data.get("data",[]) if data else []):
                        if item.get("index") == "NIFTY 50":
                            self.send_json({
                                "ok": True, "index": "NIFTY 50 (fallback)",
                                "price": float(item.get("last",0)),
                                "change": float(item.get("change",0)),
                                "changePct": float(item.get("percentChange",0)),
                                "niftySpot": float(item.get("last",0)),
                                "premium": 0,
                                "ts": datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
                                "note": "GIFT Nifty not in allIndices — showing NIFTY 50"
                            }); return
                    self.send_json({"ok": False, "error": "GIFT Nifty not found in allIndices"}, 404)
            except Exception as e:
                self.send_json({"ok": False, "error": str(e)}, 500)

        elif path == "/api/pcr":
            # PCR for a symbol — from cached chain or live fetch
            with LOCK:
                chain = STATE.get("chains",{}).get(sym)
            if not chain:
                # Try live fetch
                vix_val = STATE.get("vix",{}).get("value",18.5) if STATE.get("vix") else 18.5
                raw = nse_get(f"https://www.nseindia.com/api/option-chain-indices?symbol={sym}")
                if raw:
                    chain = process(raw, sym, None, vix_val)
                    if chain:
                        with LOCK: STATE.setdefault("chains",{})[sym] = chain
            if chain and chain.get("strikes"):
                tce = sum(s.get("CE_OI",0) for s in chain["strikes"])
                tpe = sum(s.get("PE_OI",0) for s in chain["strikes"])
                pcr = round(tpe/tce, 4) if tce > 0 else 0
                bias = "BULLISH" if pcr>1.2 else ("BEARISH" if pcr<0.8 else "NEUTRAL")
                self.send_json({
                    "ok": True, "symbol": sym, "pcr": pcr,
                    "total_ce_oi": tce, "total_pe_oi": tpe,
                    "bias": bias, "ts": datetime.now().strftime("%d-%b-%Y %H:%M:%S"),
                    "expiry": chain.get("expiry",""),
                })
            else:
                self.send_json({"ok": False, "error": f"No chain data for {sym}"}, 404)

        # ── 404 ──────────────────────────────────────────────────
        else:
            self.send_json({
                "ok":    False,
                "error": f"Unknown endpoint: {path}",
                "endpoints": [
                    "/api/status", "/api/market_status",
                    "/api/chain?symbol=X",
                    "/api/fetch?symbol=X",
                    "/api/fetch?symbol=X&force=true",
                    "/api/screener?symbol=X&type=buy|sell|all",
                    "/api/multi?symbols=NIFTY,BANKNIFTY",
                    "/api/vix", "/api/history?symbol=X",
                    "/api/symbols", "/api/refresh_session",
                    "/api/snapshot?symbol=X",
                ],
            }, 404)

# ── Entry Point ──────────────────────────────────────────────────────────────
    def do_POST(self):
        parsed  = urlparse(self.path)
        path    = parsed.path.rstrip('/')
        headers = {'Access-Control-Allow-Origin': '*'}
        
        if path == '/api/save_csv':
            try:
                length = int(self.headers.get('Content-Length', 0))
                body   = json.loads(self.rfile.read(length))
                fname  = body.get('filename', 'data.csv').replace('/', '_').replace(chr(92), '_')
                # sanitise
                fname  = ''.join(c for c in fname if c.isalnum() or c in '._- ')
                if not fname: fname = 'data.csv'
                csv_content = body.get('content', '')
                save_path   = RAW_DIR / fname
                with open(save_path, 'w', encoding='utf-8-sig') as f:
                    f.write(csv_content)
                resp = json.dumps({'status': 'ok', 'path': str(save_path), 'rows': csv_content.count(chr(10))}).encode()
                self.send_response(200)
                for k, v in headers.items(): self.send_header(k, v)
                self.send_header('Content-Type', 'application/json')
                self.send_header('Content-Length', str(len(resp)))
                self.end_headers()
                self.wfile.write(resp)
            except Exception as e:
                resp = json.dumps({'status': 'error', 'msg': str(e)}).encode()
                self.send_response(500)
                for k, v in headers.items(): self.send_header(k, v)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(resp)
        else:
            self.send_response(404)
            self.end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()


def main():
    ap = argparse.ArgumentParser(
        description="NSE Options Local Server v3.0",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python nse_server.py                                  # Default (NIFTY+BANKNIFTY, 5min)
  python nse_server.py --port 5000 --auto 3             # 3-minute auto-refresh
  python nse_server.py --symbols NIFTY,BANKNIFTY,FINNIFTY
  python nse_server.py --force                          # Fetch even after market hours
  python nse_server.py --no-auto                        # Manual fetch only
  python nse_server.py --symbols NIFTY --expiry 27-Mar-2026
        """
    )
    ap.add_argument("--port",    type=int,   default=PORT_DEFAULT)
    ap.add_argument("--auto",    type=int,   default=AUTO_MINS, help="Auto-refresh minutes")
    ap.add_argument("--symbols", default="NIFTY,BANKNIFTY")
    ap.add_argument("--expiry",  default="",   help="Override expiry for all symbols")
    ap.add_argument("--rf",      type=float, default=RF, help="Risk-free rate %%")
    ap.add_argument("--force",   action="store_true",
                    help="Allow fetching after market hours (no user prompt)")
    ap.add_argument("--no-auto", action="store_true", help="Disable auto-refresh thread")
    args = ap.parse_args()

    syms    = [s.strip().upper() for s in args.symbols.split(",") if s.strip()]
    exp_map = {s: args.expiry for s in syms} if args.expiry else {}
    mkt     = is_market_open()

    print("=" * 60)
    print("  NSE Options Local Server v3.0")
    print(f"  Port:    {args.port}")
    print(f"  Symbols: {', '.join(syms)}")
    print(f"  Auto:    {'OFF' if args.no_auto else str(args.auto) + ' min (market hours)'}")
    print(f"  Force:   {args.force}")
    print(f"  Market:  {'OPEN' if mkt else 'CLOSED'}")
    print("=" * 60)

    # Off-market notice (no prompt - auto continue)
    if not mkt and not args.force:
        print()
        print("  [INFO] Market closed -- Server ready for bhav/archive data")
        print("  - Option chain: blocked by NSE after 3:30 PM (normal)")
        print("  - Bhav archives: always available via /api/bhav")
        print()

    # Harvest F&O symbols once at startup
    fetch_fo_symbols()
    
    # Build session
    print()
    print("  [INIT] Building NSE session…")
    if HAS_CURL_CFFI:
        print("  [cffi] curl_cffi is available (Primary bypass)")
    else:
        print("  [cffi] ⚠️  curl_cffi NOT found (pip install curl_cffi)")
    build_session()

    # Auto-refresh thread (now handles initial fetch too)
    if not args.no_auto:
        t = threading.Thread(
            target=auto_thread,
            args=(syms, args.auto, exp_map, args.force),
            daemon=True
        )
        t.start()
    else:
        # If auto is off, do one initial fetch in background to not block startup
        # We also need to pass the symbols and other config correctly
        threading.Thread(target=do_fetch, 
                        args=(syms, exp_map), 
                        kwargs={'force':(args.force or not mkt), 'rf':args.rf},
                        daemon=True).start()

    # HTTP server - Bind to all interfaces to avoid localhost resolution issues
    srv = HTTPServer(("0.0.0.0", args.port), Handler)
    print()
    print(f"  [SERVER] http://127.0.0.1:{args.port}")
    print(f"  Status:   http://127.0.0.1:{args.port}/api/status")
    print(f"  Chain:    http://127.0.0.1:{args.port}/api/chain?symbol=NIFTY")
    print(f"  Fetch:    http://127.0.0.1:{args.port}/api/fetch?symbol=NIFTY")
    print(f"  Force:    http://127.0.0.1:{args.port}/api/fetch?symbol=NIFTY&force=true")
    print(f"  Screener: http://127.0.0.1:{args.port}/api/screener?symbol=NIFTY&type=buy")
    print(f"  Multi:    http://127.0.0.1:{args.port}/api/multi?symbols=NIFTY,BANKNIFTY")
    print(f"  Press Ctrl+C to stop\n")

    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n  [STOP] Server stopped.")
        srv.shutdown()


if __name__ == "__main__":
    main()
