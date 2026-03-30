#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════════════════╗
║          NSE AUTO FETCHER v1.1  —  Browser Automation Engine               ║
╠══════════════════════════════════════════════════════════════════════════════╣
║  Method 0: curl_cffi (Fastest & Most Reliable - Bypasses Blocks)             ║
║  Method 1: undetected-chromedriver (Chrome — fallback)                      ║
║  Method 2: Selenium + Edge  (fallback)                                      ║
║  Method 3: requests + smart headers (last resort)                           ║
║                                                                             ║
║  ✅ Minimize karke dusra kaam karo — background mein chalta rahega          ║
║  ✅ Har 1 minute mein auto-fetch (configurable)                             ║
║  ✅ Market + off-market dono mein kaam karta hai                            ║
║  ✅ nse_server.py ke saath compatible (same JSON format)                    ║
║                                                                             ║
║  INSTALL:                                                                   ║
║    pip install undetected-chromedriver selenium requests curl_cffi           ║
║                                                                             ║
║  USAGE:                                                                     ║
║    python nse_auto_fetch.py                    # NIFTY only, 1-min loop    ║
║    python nse_auto_fetch.py --symbols NIFTY,BANKNIFTY,FINNIFTY             ║
║    python nse_auto_fetch.py --interval 2       # every 2 minutes           ║
║    python nse_auto_fetch.py --once             # fetch once and exit       ║
║    python nse_auto_fetch.py --headless false   # show browser window       ║
╚══════════════════════════════════════════════════════════════════════════════╝
"""

import sys, os, json, time, argparse, traceback, threading, math
from datetime import datetime, date, timedelta
from pathlib import Path

# ── Paths ────────────────────────────────────────────────────────────────────
BASE     = Path(__file__).parent
RAW_DIR  = BASE / "NSE_raw_data"
RAW_DIR.mkdir(exist_ok=True)
LOG_FILE = RAW_DIR / "fetch_log.txt"
CACHE    = RAW_DIR / "nse_live_cache.json"

# ── Symbols & Lot sizes ───────────────────────────────────────────────────────
LOT = {
    "NIFTY": 75, "BANKNIFTY": 35, "FINNIFTY": 65,
    "MIDCPNIFTY": 120, "SENSEX": 20, "BANKEX": 15,
}

NSE_CHAIN_URL = "https://www.nseindia.com/api/option-chain-indices?symbol={sym}"
NSE_CHAIN_URL_V3 = "https://www.nseindia.com/api/option-chain-v3?type={type}&symbol={sym}&expiry={expiry}"
NSE_META_URL  = "https://www.nseindia.com/api/option-chain-contract-info?symbol={sym}"
NSE_VIX_URL   = "https://www.nseindia.com/api/allIndices"
NSE_HOME      = "https://www.nseindia.com"
NSE_OC_PAGE   = "https://www.nseindia.com/option-chain"

# ── Colors (Windows ANSI) ────────────────────────────────────────────────────
os.system("color")  # enable ANSI on Windows
GRN  = "\033[92m"
RED  = "\033[91m"
YLW  = "\033[93m"
BLU  = "\033[94m"
CYN  = "\033[96m"
MAG  = "\033[95m"
DIM  = "\033[2m"
RST  = "\033[0m"
BOLD = "\033[1m"

def log(msg, color=""):
    now = datetime.now().strftime("%H:%M:%S")
    line = f"[{now}] {msg}"
    print(f"{color}{line}{RST}")
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass

def banner():
    print("==========================================================")
    print("       NSE AUTO FETCHER v1.0  -  Background Data Engine      ")
    print("  Minimize this window - data fetch hota rahega background me ")
    print("==========================================================")

# ═══════════════════════════════════════════════════════════════════════════════
#  METHOD 0 — curl_cffi  (FASTEST & MOST RELIABLE)
# ═══════════════════════════════════════════════════════════════════════════════
def fetch_via_curl_cffi(symbols):
    """Bypasses TLS/fingerprint detection using curl_cffi."""
    try:
        from curl_cffi import requests as creq
    except ImportError:
        return None, None

    log("Method 0: curl_cffi impersonating Chrome...", BLU)
    results = {}
    vix_val = None
    
    session = creq.Session()
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-IN,en-GB;q=0.9,en-US;q=0.8",
        "Referer": NSE_OC_PAGE,
    }

    try:
        # Step 1: Visit homepage for cookies
        log("  Visiting NSE homepage for session...", DIM)
        session.get(NSE_HOME, headers=headers, impersonate="chrome120", timeout=20)
        time.sleep(1)

        # Step 2: Fetch VIX
        log("  Fetching India VIX...", DIM)
        rv = session.get(NSE_VIX_URL, headers=headers, impersonate="chrome120", timeout=20)
        if rv.status_code == 200:
            vdata = rv.json()
            for item in vdata.get("data", []):
                if item.get("index", "").upper() == "INDIA VIX":
                    vix_val = round(float(item.get("last", 18.5)), 2)
                    log(f"  ✅ INDIA VIX: {vix_val}%", GRN)
                    break

        # Step 3: Fetch symbols
        for sym in symbols:
            # 3a: Get Meta (Expiry Dates)
            log(f"  Fetching meta for {sym}...", DIM)
            meta_url = NSE_META_URL.format(sym=sym)
            rm = session.get(meta_url, headers=headers, impersonate="chrome120", timeout=20)
            if rm.status_code != 200:
                log(f"  ❌ {sym} meta failed: {rm.status_code}", RED)
                continue
            
            mdata = rm.json()
            expiries = mdata.get("expiryDates", [])
            if not expiries:
                log(f"  ⚠️  {sym} — no expiry dates found", YLW)
                continue
            
            nearest_expiry = expiries[0]
            log(f"  Target: {sym} ({nearest_expiry})", DIM)

            # 3b: Get Chain v3
            stype = "Indices" if sym in ["NIFTY", "BANKNIFTY", "FINNIFTY", "MIDCPNIFTY"] else "Equities"
            url = NSE_CHAIN_URL_V3.format(type=stype, sym=sym, expiry=nearest_expiry)
            rc = session.get(url, headers=headers, impersonate="chrome120", timeout=25)
            
            if rc.status_code == 200:
                try:
                    jdata = rc.json()
                    if not jdata:
                        log(f"  \u26a0\ufe0f  {sym} \u2014 empty JSON", YLW)
                        continue
                    # FIX: Inject full expiryDates from meta into records
                    # so dashboard gets ALL expiries, not just the v3 target
                    if "records" not in jdata:
                        jdata["records"] = {}
                    if not jdata["records"].get("expiryDates"):
                        jdata["records"]["expiryDates"] = expiries
                    rec = jdata.get("records", {})
                    spot = rec.get("underlyingValue", 0) or jdata.get("underlyingValue", 0) or jdata.get("filtered", {}).get("underlyingValue", 0)
                    if spot > 0:
                        results[sym] = jdata
                        log(f"  \u2705 {sym} \u2014 Spot: {spot:.2f} | {len(expiries)} expiries", GRN)
                    else:
                        if rec.get("data"):
                            results[sym] = jdata
                            log(f"  \u2705 {sym} \u2014 Data exists, Spot: 0.0 | {len(expiries)} expiries", GRN)
                        else:
                            log(f"  \u26a0\ufe0f  {sym} \u2014 No records data in v3", YLW)
                except Exception:
                    log(f"  \u274c {sym} \u2014 JSON parse error", RED)
            else:
                log(f"  \u274c {sym} v3 failed: {rc.status_code}", RED)

        return results, vix_val
    except Exception as e:
        log(f"Method 0 error: {e}", RED)
        return None, None

# ═══════════════════════════════════════════════════════════════════════════════
#  METHOD 1 — undetected-chromedriver  (BEST BROWSER)
# ═══════════════════════════════════════════════════════════════════════════════
def try_load_uc():
    try:
        import undetected_chromedriver as uc
        return uc
    except Exception:
        return None

def fetch_via_uc(symbols, headless=True):
    """
    Use undetected-chromedriver to open Chrome, get NSE cookies,
    then fetch JSON via execute_script (XHR inside browser context).
    Returns dict: {sym: raw_json, ...}  + vix_value
    """
    uc = try_load_uc()
    if uc is None:
        return None, None

    log("Method 1: undetected-chromedriver starting Chrome...", BLU)
    driver = None
    results = {}
    vix_val = None

    try:
        opts = uc.ChromeOptions()
        if headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        opts.add_argument("--window-size=1280,800")
        opts.add_argument("--log-level=3")
        opts.add_argument("--silent")
        opts.add_argument("--dns-prefetch-disable")

        driver = uc.Chrome(options=opts, use_subprocess=True)
        driver.set_page_load_timeout(30)

        # Step 1: Visit homepage (get base cookies)
        log("  Visiting NSE homepage...", DIM)
        driver.get(NSE_HOME)
        time.sleep(3)

        # Step 2: Visit option-chain page (get session cookies)
        log("  Visiting option-chain page...", DIM)
        driver.get(NSE_OC_PAGE)
        time.sleep(4)

        # Step 3: Fetch VIX via JS XHR
        log("  Fetching India VIX...", DIM)
        try:
            vix_json = driver.execute_script("""
                var xhr = new XMLHttpRequest();
                xhr.open('GET', 'https://www.nseindia.com/api/allIndices', false);
                xhr.setRequestHeader('Accept', 'application/json, text/plain, */*');
                xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
                xhr.send();
                return xhr.responseText;
            """)
            if vix_json:
                vdata = json.loads(vix_json)
                for item in vdata.get("data", []):
                    if item.get("index") == "INDIA VIX":
                        vix_val = round(float(item.get("last", 18.5)), 2)
                        log(f"  ✅ INDIA VIX: {vix_val}%", GRN)
                        break
        except Exception as e:
            log(f"  VIX fetch warn: {e}", YLW)

        # Step 4: Fetch each symbol chain via JS XHR
        for sym in symbols:
            url = NSE_CHAIN_URL.format(sym=sym)
            log(f"  Fetching {sym} chain...", DIM)
            try:
                raw = driver.execute_script(f"""
                    var xhr = new XMLHttpRequest();
                    xhr.open('GET', '{url}', false);
                    xhr.setRequestHeader('Accept', 'application/json, text/plain, */*');
                    xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
                    xhr.send();
                    return xhr.responseText;
                """)
                if raw:
                    jdata = json.loads(raw)
                    spot = jdata.get("records", {}).get("underlyingValue", 0) or jdata.get("underlyingValue", 0) or jdata.get("filtered", {}).get("underlyingValue", 0)
                    if spot > 0:
                        results[sym] = jdata
                        log(f"  ✅ {sym} — Spot: {spot:.2f}  Strikes: {len(jdata.get('records',{}).get('data',[]))}", GRN)
                    else:
                        log(f"  ⚠️  {sym} — got response but spot=0", YLW)
                else:
                    log(f"  ❌ {sym} — empty response", RED)
            except Exception as e:
                log(f"  ❌ {sym} error: {e}", RED)

        return results, vix_val

    except Exception as e:
        log(f"Method 1 error: {e}", RED)
        return None, None
    finally:
        try:
            if driver:
                driver.quit()
        except Exception:
            pass

# ═══════════════════════════════════════════════════════════════════════════════
#  METHOD 2 — Selenium + Edge/Chrome  (FALLBACK)
# ═══════════════════════════════════════════════════════════════════════════════
def try_load_selenium():
    try:
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options as EdgeOptions
        from selenium.webdriver.chrome.options import Options as ChromeOptions
        from selenium.webdriver.edge.service import Service as EdgeService
        from selenium.webdriver.chrome.service import Service as ChromeService
        return webdriver, EdgeOptions, ChromeOptions, EdgeService, ChromeService
    except Exception:
        return None, None, None, None, None

def fetch_via_selenium(symbols, headless=True):
    """Use regular Selenium (Edge preferred, Chrome fallback)."""
    webdriver, EdgeOptions, ChromeOptions, EdgeService, ChromeService = try_load_selenium()
    if webdriver is None:
        return None, None

    log("Method 2: Selenium starting...", BLU)
    driver = None
    results = {}
    vix_val = None

    browsers_to_try = []

    # Try Edge first (usually pre-installed on Windows 10/11)
    try:
        opts = EdgeOptions()
        if headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--log-level=3")
        opts.add_experimental_option("excludeSwitches", ["enable-automation"])
        opts.add_experimental_option("useAutomationExtension", False)
        browsers_to_try.append(("Edge", lambda: webdriver.Edge(options=opts)))
    except Exception:
        pass

    # Try Chrome as fallback
    try:
        opts2 = ChromeOptions()
        if headless:
            opts2.add_argument("--headless=new")
        opts2.add_argument("--no-sandbox")
        opts2.add_argument("--disable-dev-shm-usage")
        opts2.add_argument("--disable-gpu")
        opts2.add_argument("--log-level=3")
        opts2.add_experimental_option("excludeSwitches", ["enable-automation"])
        opts2.add_experimental_option("useAutomationExtension", False)
        browsers_to_try.append(("Chrome", lambda: webdriver.Chrome(options=opts2)))
    except Exception:
        pass

    for browser_name, launch_fn in browsers_to_try:
        try:
            log(f"  Trying {browser_name}...", DIM)
            driver = launch_fn()
            driver.set_page_load_timeout(30)

            driver.get(NSE_HOME)
            time.sleep(3)
            driver.get(NSE_OC_PAGE)
            time.sleep(4)

            # VIX
            try:
                vix_json = driver.execute_script("""
                    var xhr = new XMLHttpRequest();
                    xhr.open('GET', 'https://www.nseindia.com/api/allIndices', false);
                    xhr.setRequestHeader('Accept', 'application/json');
                    xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
                    xhr.send();
                    return xhr.responseText;
                """)
                if vix_json:
                    vdata = json.loads(vix_json)
                    for item in vdata.get("data", []):
                        if item.get("index") == "India VIX":
                            vix_val = round(float(item.get("last", 18.5)), 2)
                            log(f"  ✅ India VIX: {vix_val}%", GRN)
                            break
            except Exception:
                pass

            # Chains
            for sym in symbols:
                url = NSE_CHAIN_URL.format(sym=sym)
                try:
                    raw = driver.execute_script(f"""
                        var xhr = new XMLHttpRequest();
                        xhr.open('GET', '{url}', false);
                        xhr.setRequestHeader('Accept', 'application/json');
                        xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
                        xhr.send();
                        return xhr.responseText;
                    """)
                    if raw:
                        jdata = json.loads(raw)
                        spot = jdata.get("records", {}).get("underlyingValue", 0) or jdata.get("underlyingValue", 0) or jdata.get("filtered", {}).get("underlyingValue", 0)
                        if spot > 0:
                            results[sym] = jdata
                            log(f"  ✅ {sym} — Spot: {spot:.2f}", GRN)
                        else:
                            log(f"  ⚠️  {sym} spot=0", YLW)
                except Exception as e:
                    log(f"  ❌ {sym}: {e}", RED)

            if results:
                log(f"  ✅ {browser_name} succeeded", GRN)
                break

        except Exception as e:
            log(f"  {browser_name} failed: {e}", YLW)
            try:
                if driver:
                    driver.quit()
            except Exception:
                pass
            driver = None

    try:
        if driver:
            driver.quit()
    except Exception:
        pass

    return (results if results else None), vix_val

# ═══════════════════════════════════════════════════════════════════════════════
#  METHOD 3 — requests (LAST RESORT)
# ═══════════════════════════════════════════════════════════════════════════════
try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False

_UA_POOL = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) Gecko/20100101 Firefox/133.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
]

_WARMUP = [NSE_HOME, "https://www.nseindia.com/market-data/live-equity-market", NSE_OC_PAGE]

def _build_session():
    import random
    if not HAS_REQUESTS:
        return None
    s = requests.Session()
    ua = random.choice(_UA_POOL)
    s.headers.update({
        "User-Agent":         ua,
        "Accept":             "application/json, text/plain, */*",
        "Accept-Language":    "en-IN,en-GB;q=0.9,en-US;q=0.8",
        "Accept-Encoding":    "gzip, deflate, br",
        "Referer":            NSE_OC_PAGE,
        "X-Requested-With":  "XMLHttpRequest",
        "Connection":        "keep-alive",
        "DNT":               "1",
        "Cache-Control":     "no-cache",
    })
    for url in _WARMUP:
        try:
            s.get(url, timeout=12)
            time.sleep(2)
        except Exception:
            pass
    return s

def fetch_via_requests(symbols, max_retries=3):
    if not HAS_REQUESTS:
        return None, None
    log("Method 3: requests (headers+cookies)...", BLU)
    results = {}
    vix_val = None

    s = _build_session()
    if s is None:
        return None, None

    # VIX
    for attempt in range(max_retries):
        try:
            r = s.get(NSE_VIX_URL, timeout=15)
            if r.status_code == 200 and r.content[:1] == b'{':
                vdata = r.json()
                for item in vdata.get("data", []):
                    if item.get("index") == "India VIX":
                        vix_val = round(float(item.get("last", 18.5)), 2)
                        break
                break
        except Exception:
            time.sleep(2)

    for sym in symbols:
        url = NSE_CHAIN_URL.format(sym=sym)
        for attempt in range(max_retries):
            try:
                r = s.get(url, timeout=20)
                if r.status_code == 200:
                    raw = r.content
                    if raw[:1] == b'{':
                        jdata = r.json()
                        spot = jdata.get("records", {}).get("underlyingValue", 0)
                        if spot > 0:
                            results[sym] = jdata
                            log(f"  ✅ {sym} — Spot: {spot:.2f}", GRN)
                            break
                        else:
                            log(f"  ⚠️  {sym} spot=0 (attempt {attempt+1})", YLW)
                    else:
                        log(f"  ⚠️  {sym} HTML response (attempt {attempt+1}) — rebuilding session", YLW)
                        s = _build_session()
                elif r.status_code in (403, 429):
                    log(f"  ❌ {sym} HTTP {r.status_code} — rebuilding session", RED)
                    s = _build_session()
                    time.sleep(5)
                time.sleep(2)
            except Exception as e:
                log(f"  ❌ {sym} attempt {attempt+1}: {e}", RED)
                time.sleep(3)

    return (results if results else None), vix_val

# ═══════════════════════════════════════════════════════════════════════════════
#  SAVE + PROCESS
# ═══════════════════════════════════════════════════════════════════════════════
def save_results(chain_data: dict, vix_val, symbols):
    """Save individual JSON files + combined nse_live_cache.json"""
    now = datetime.now()
    ts  = now.strftime("%d-%b-%Y %H:%M:%S")
    saved = []

    cache = {
        "timestamp": ts,
        "vix": vix_val or 18.5,
        "chains": {},
        "fetch_method": "",
        "symbols": symbols,
    }

    for sym, raw_json in chain_data.items():
        # Save raw JSON file (for nse_server.py compatibility)
        jfile = RAW_DIR / f"{sym}_chain.json"
        with open(jfile, "w", encoding="utf-8") as f:
            json.dump(raw_json, f)
        saved.append(sym)

        # Extract key summary for cache
        rec   = raw_json.get("records", {})
        spot  = rec.get("underlyingValue", 0)
        exps  = rec.get("expiryDates", [])
        items = rec.get("data", [])

        # Quick PCR for nearest expiry
        nearest = exps[0] if exps else ""
        ce_oi = sum(d.get("CE", {}).get("openInterest", 0) for d in items if d.get("expiryDate", d.get("expiryDates")) == nearest)
        pe_oi = sum(d.get("PE", {}).get("openInterest", 0) for d in items if d.get("expiryDate", d.get("expiryDates")) == nearest)
        pcr   = round(pe_oi / ce_oi, 3) if ce_oi > 0 else 1.0

        # CE/PE walls
        ce_wall_k = 0; ce_wall_oi = 0
        pe_wall_k = 0; pe_wall_oi = 0
        for d in items:
            if d.get("expiryDate", d.get("expiryDates")) != nearest:
                continue
            c_oi = d.get("CE", {}).get("openInterest", 0)
            p_oi = d.get("PE", {}).get("openInterest", 0)
            K    = d.get("strikePrice", 0)
            if c_oi > ce_wall_oi: ce_wall_oi = c_oi; ce_wall_k = K
            if p_oi > pe_wall_oi: pe_wall_oi = p_oi; pe_wall_k = K

        cache["chains"][sym] = {
            "spot":     spot,
            "vix":      vix_val or 18.5,
            "expiry":   nearest,
            "expiries": exps,           # all expiry dates (not truncated)
            "pcr":      pcr,
            "ce_wall":  ce_wall_k,
            "pe_wall":  pe_wall_k,
            "lot":      LOT.get(sym, 75),
            "bias":     "BULLISH" if pcr > 1.2 else ("BEARISH" if pcr < 0.8 else "NEUTRAL"),
            "timestamp": ts,
            "strikes_count": len([d for d in items if d.get("expiryDate", d.get("expiryDates")) == nearest]),
        }

    # Save combined cache (dashboard reads this)
    with open(CACHE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2)

    log(f"  💾 Saved: {', '.join(saved)} → NSE_raw_data/", GRN)
    log(f"  💾 Cache: nse_live_cache.json updated", GRN)
    return saved

# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN FETCH CYCLE
# ═══════════════════════════════════════════════════════════════════════════════
FETCH_COUNT    = 0
ERROR_COUNT    = 0
LAST_GOOD_DATA = {}   # sym → last known good raw_json (for off-hours reuse)
LAST_GOOD_VIX  = 18.5

def do_fetch(symbols, headless=True):
    global FETCH_COUNT, ERROR_COUNT, LAST_GOOD_DATA, LAST_GOOD_VIX
    FETCH_COUNT += 1
    start = time.time()
    log(f"\n{'═'*60}", CYN)
    log(f"  Fetch #{FETCH_COUNT} — {datetime.now().strftime('%d-%b-%Y %H:%M:%S')}", CYN + BOLD)
    log(f"  Symbols: {', '.join(symbols)}", DIM)
    log(f"{'═'*60}", CYN)

    chain_data = None
    vix_val    = None
    method_used = "none"

    # Method 0: curl_cffi (Fastest & Most Reliable)
    if not chain_data:
        chain_data, vix_val = fetch_via_curl_cffi(symbols)
        if chain_data:
            method_used = "curl_cffi"

    # Method 1: undetected-chromedriver
    if not chain_data and try_load_uc() is not None:
        chain_data, vix_val = fetch_via_uc(symbols, headless=headless)
        if chain_data:
            method_used = "undetected-chromedriver"

    # Method 2: Selenium
    if not chain_data:
        sel_mods = try_load_selenium()
        if sel_mods[0] is not None:
            chain_data, vix_val = fetch_via_selenium(symbols, headless=headless)
            if chain_data:
                method_used = "selenium"

    # Method 3: requests
    if not chain_data:
        chain_data, vix_val = fetch_via_requests(symbols)
        if chain_data:
            method_used = "requests"

    # Result
    elapsed = round(time.time() - start, 1)

    if chain_data:
        LAST_GOOD_DATA.update(chain_data)
        if vix_val:
            LAST_GOOD_VIX = vix_val
        save_results(chain_data, vix_val or LAST_GOOD_VIX, symbols)
        log(f"\n  ✅ SUCCESS via [{method_used}] in {elapsed}s", GRN + BOLD)
        log(f"  VIX: {vix_val or LAST_GOOD_VIX}%", GRN)
        for sym, jd in chain_data.items():
            spot = jd.get("records", {}).get("underlyingValue", 0)
            log(f"  {sym}: ₹{spot:.2f}", GRN)
    else:
        ERROR_COUNT += 1
        log(f"\n  ❌ ALL 3 METHODS FAILED (fetch #{FETCH_COUNT})", RED + BOLD)
        if LAST_GOOD_DATA:
            log(f"  ♻️  Using last known good data from previous fetch", YLW)
            save_results(LAST_GOOD_DATA, LAST_GOOD_VIX, symbols)
        log(f"  Errors so far: {ERROR_COUNT}", RED)

    log(f"\n  Fetches: {FETCH_COUNT}  |  Errors: {ERROR_COUNT}  |  Success rate: {round((FETCH_COUNT-ERROR_COUNT)/FETCH_COUNT*100)}%", DIM)
    return chain_data is not None

# ═══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    parser = argparse.ArgumentParser(
        description="NSE Auto Fetcher v1.0 — Browser Automation Engine",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--symbols",  default="NIFTY,BANKNIFTY",
                        help="Comma-separated symbols (default: NIFTY,BANKNIFTY)")
    parser.add_argument("--interval", type=float, default=1.0,
                        help="Refresh interval in minutes (default: 1)")
    parser.add_argument("--once",     action="store_true",
                        help="Fetch once and exit")
    parser.add_argument("--headless", default="true",
                        help="Run browser headless: true/false (default: true)")
    parser.add_argument("--test",     action="store_true",
                        help="Test mode: fetch once, print result, exit")
    args = parser.parse_args()

    symbols  = [s.strip().upper() for s in args.symbols.split(",") if s.strip()]
    is_headless = args.headless.lower() not in ("false", "0", "no")
    interval = max(0.5, args.interval) * 60  # convert to seconds

    banner()
    log(f"Symbols  : {', '.join(symbols)}", CYN)
    log(f"Interval : {args.interval} minute(s)", CYN)
    log(f"Headless : {is_headless}", CYN)
    log(f"Log file : {LOG_FILE}", CYN)
    log(f"Data dir : {RAW_DIR}", CYN)
    
    # Force clean older errors from logs if they are too big
    if os.path.exists(LOG_FILE) and os.path.getsize(LOG_FILE) > 5 * 1024 * 1024:
        with open(LOG_FILE, "w") as f: f.write("--- Log Rotated ---\n")

    # Check available methods
    log(f"\n  Checking available fetch methods...", DIM)
    try:
        from curl_cffi import requests as creq
        curl_ok = True
    except ImportError:
        curl_ok = False
    uc_ok  = try_load_uc() is not None
    sel_ok = try_load_selenium()[0] is not None
    rq_ok  = HAS_REQUESTS
    log(f"  ✅ curl_cffi             : {'YES' if curl_ok else '❌ NO (Fastest method missing)'}", GRN if curl_ok else YLW)
    log(f"  ✅ undetected-chromedriver : {'YES' if uc_ok else '❌ NO'}", GRN if uc_ok else YLW)
    log(f"  ✅ Selenium               : {'YES' if sel_ok else '❌ NO'}", GRN if sel_ok else YLW)
    log(f"  ✅ requests               : {'YES' if rq_ok else '❌ NO'}", GRN if rq_ok else YLW)

    if not (curl_ok or uc_ok or sel_ok or rq_ok):
        log("\n  ❌ No fetch methods available! Run:", RED)
        log("     pip install undetected-chromedriver selenium requests", RED)
        sys.exit(1)

    if args.once or args.test:
        ok = do_fetch(symbols, headless=is_headless)
        log(f"\n  Done. {'✅ Success' if ok else '❌ Failed'}", GRN if ok else RED)
        return

    # ── Main loop ──
    log(f"\n  🚀 Starting auto-fetch loop (Ctrl+C to stop)...\n", GRN + BOLD)
    log(f"  ⬇️  Minimize this window — data fetching will continue in background!\n", YLW + BOLD)

    next_fetch = 0  # fetch immediately on first run
    try:
        while True:
            now = time.time()
            if now >= next_fetch:
                do_fetch(symbols, headless=is_headless)
                next_fetch = time.time() + interval
                nxt = datetime.fromtimestamp(next_fetch).strftime("%H:%M:%S")
                log(f"\n  ⏳ Next fetch at {nxt}  (in {args.interval} min)  — You can minimize this window!\n", CYN)
            time.sleep(5)  # check every 5s
    except KeyboardInterrupt:
        log(f"\n\n  🛑 Stopped by user. Total fetches: {FETCH_COUNT}, Errors: {ERROR_COUNT}", YLW)
    except Exception as e:
        log(f"\n\n  🛑 CRASH: {e}", RED)
        traceback.print_exc()

if __name__ == "__main__":
    main()
