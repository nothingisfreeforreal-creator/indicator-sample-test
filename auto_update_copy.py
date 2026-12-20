"""
Zero-Intervention 3-Script Copy -> TradingCharts Auto Creator & Updater
=======================================================================
Fully automated end-to-end pipeline (isolated inside sample_browser_test/):
  1. Finds or downloads the latest NSE F&O BhavCopy .zip.
  2. Opens sample_browser_test/To_Succeed_Indicator_Generator_Copy.html
     (Original To_Succeed_Indicator_Generator.html is NEVER touched.)
  3. Extracts Pine v6 code for the 3 test scripts:
       - combo -> Test_MP_TP          (1. Options MP-TP)
       - nidx  -> Test_Nifty_MP_TP    (2. NIFTY 50 Index MP-TP)
       - rs    -> Test_Nifty_min_max  (3. NIFTY 50 Min R/S - Lite)
  4. Connects to dedicated auto Chrome (port 9223, sample_browser_test/chrome_profile)
     so there is NO "Allow remote debugging?" popup and login persists across runs.
  5. For each script on https://tradingcharts.co/terminal:
       - Opens ChartScript Editor -> "Open my script" -> searches exact script name.
       - If it EXISTS: selects it, pastes new code (Ctrl+V), Verify, Save (+ Add to Chart if not plotted).
       - If it DOES NOT EXIST yet: ensures fresh "Untitled script", pastes code, Verify,
         clicks Add to Chart, fills "Save script" name, and saves it!

Usage:
  cd "C:\\Users\\estim\\.gemini\\antigravity\\worktrees\\indictaior\\browser_automation_tool"

  # Create or update all 3 test scripts (Test_MP_TP, Test_Nifty_MP_TP, Test_Nifty_min_max):
  .\\sample_browser_test\\.venv\\Scripts\\python.exe .\\sample_browser_test\\auto_update_copy.py --all

  # Or update just one:
  .\\sample_browser_test\\.venv\\Scripts\\python.exe .\\sample_browser_test\\auto_update_copy.py --indicator nidx

  # Test extracting all 3 locally without touching TradingCharts:
  .\\sample_browser_test\\.venv\\Scripts\\python.exe .\\sample_browser_test\\auto_update_copy.py --all --extract-only

  # Update all 3 for a specific BhavCopy date and expiry (e.g. 2 Dec, exp 8 Dec):
  .\\sample_browser_test\\.venv\\Scripts\\python.exe .\\sample_browser_test\\auto_update_copy.py --all --date "2 Dec" --exp "8 Dec"
"""

from __future__ import annotations

import argparse
import ctypes
import datetime as dt
import json
import os
import re
import socket
import subprocess
import time
import urllib.request
from pathlib import Path
from playwright.sync_api import sync_playwright, BrowserContext, Frame, Locator, Page


BASE_DIR = Path(__file__).resolve().parent
HTML_COPY_PATH = BASE_DIR / "To_Succeed_Indicator_Generator_Copy.html"
REAL_HTML_PATH = BASE_DIR.parent / "indictaior" / "108ts indicator" / "To_Succeed_Indicator_Generator.html"
STOCKS_HTML_PATH = BASE_DIR.parent / "indictaior" / "108ts indicator" / "Nifty50_Stocks_MaxMin_RS_Generator.html"
OUTPUT_DIR = BASE_DIR / "output"
DOWNLOAD_CACHE_DIR = BASE_DIR / "downloads"
PROFILE_DIR = BASE_DIR / "chrome_profile"
LIVE_PROFILE_DIR = BASE_DIR / "chrome_profile_live"
TERMINAL_URL = "https://tradingcharts.co/terminal"
DEDICATED_CDP_PORT = 9223
LIVE_CDP_PORT = 9224

CHROME_PATHS = [
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
]


class HolidaySkipError(Exception):
    """Raised when scheduled/latest run lands on an official NSE holiday."""
    def __init__(self, date_val: dt.date, reason: str) -> None:
        self.date_val = date_val
        self.reason = reason
        super().__init__(f"{date_val.strftime('%d %b %Y')} is an NSE holiday ({reason}).")

USER_DOWNLOAD_DIRS = [
    Path.home() / "Downloads",
    Path.home() / "Downloads" / "data" / "bhavcopy",
    DOWNLOAD_CACHE_DIR,
]

INDICATOR_MAP = {
    "combo": {
        "name": "1. Options MP-TP",
        "output_sel": "#comboOutput",
        "summary_sel": "#comboLevelsSummary",
        "default_target": "Test_MP_TP",
        "live_target": "MP_TP",
    },
    "nidx": {
        "name": "2. NIFTY 50 Index MP-TP",
        "output_sel": "#nidxOutput",
        "summary_sel": "#nidxLevelsSummary",
        "default_target": "Test_Nifty_MP_TP",
        "live_target": "Nifty_MP_TP",
    },
    "rs": {
        "name": "3. NIFTY 50 Min R/S - Lite",
        "output_sel": "#rsOutput",
        "summary_sel": "#rsLevelsSummary",
        "default_target": "Test_Nifty_min_max",
        "live_target": "Nifty_min_max",
    },
    "stocks": {
        "name": "4. Nifty 50 Stocks Max-Min R/S",
        "output_sel": "#pineOutput",
        "summary_sel": "#statusBanner",
        "default_target": "Test_Stocks_MaxMin_RS",
        "live_target": "Test_Stocks_MaxMin_RS",
    },
}


def set_windows_clipboard(text: str) -> None:
    """Put exact Unicode text onto Windows clipboard so Ctrl+V in Monaco preserves indentation."""
    CF_UNICODETEXT = 13
    GMEM_MOVEABLE = 0x0002

    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p

    encoded = text.encode("utf-16-le") + b"\x00\x00"
    if not user32.OpenClipboard(None):
        raise RuntimeError("Could not open Windows clipboard.")
    try:
        user32.EmptyClipboard()
        h_global = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(encoded))
        if not h_global:
            raise MemoryError("GlobalAlloc failed for clipboard.")
        ptr = kernel32.GlobalLock(h_global)
        if not ptr:
            raise MemoryError("GlobalLock failed for clipboard.")
        try:
            ctypes.memmove(ptr, encoded, len(encoded))
        finally:
            kernel32.GlobalUnlock(h_global)
        if not user32.SetClipboardData(CF_UNICODETEXT, h_global):
            raise RuntimeError("SetClipboardData failed.")
    finally:
        user32.CloseClipboard()


def is_port_open(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(("127.0.0.1", port)) == 0


def ensure_dedicated_chrome(port: int = DEDICATED_CDP_PORT, profile_dir: Path = PROFILE_DIR) -> str:
    """Attach to existing dedicated Chrome on `port`, or launch it cleanly (no Allow popup!)."""
    if is_port_open(port):
        return f"http://127.0.0.1:{port}"

    chrome_exe = next((p for p in CHROME_PATHS if p.exists()), None)
    if not chrome_exe:
        raise RuntimeError("Could not find chrome.exe in standard Program Files locations.")

    profile_dir.mkdir(parents=True, exist_ok=True)
    print(f"[Chrome] Launching dedicated profile ({profile_dir.name}) on port {port}...")
    subprocess.Popen(
        [
            str(chrome_exe),
            f"--user-data-dir={profile_dir}",
            f"--remote-debugging-port={port}",
            "--no-first-run",
            TERMINAL_URL,
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    deadline = time.time() + 15.0
    while time.time() < deadline:
        if is_port_open(port):
            time.sleep(0.8)
            return f"http://127.0.0.1:{port}"
        time.sleep(0.3)

    raise RuntimeError(f"Dedicated Chrome did not open debugging port {port} in time.")


def resolve_cdp_endpoint(cdp_arg: str) -> str:
    """Resolve Chrome DevTools WebSocket URL from Chrome's DevToolsActivePort."""
    if cdp_arg.startswith("ws://") or cdp_arg.startswith("wss://"):
        return cdp_arg
    active_port_file = Path(os.environ.get("LOCALAPPDATA", "")) / "Google" / "Chrome" / "User Data" / "DevToolsActivePort"
    if active_port_file.exists():
        lines = [ln.strip() for ln in active_port_file.read_text(encoding="utf-8").splitlines() if ln.strip()]
        if len(lines) >= 2 and lines[0].isdigit() and lines[1].startswith("/"):
            if cdp_arg.lower() == "auto" or f":{lines[0]}" in cdp_arg:
                return f"ws://127.0.0.1:{lines[0]}{lines[1]}"
    return cdp_arg


def parse_user_date(raw: str) -> dt.date:
    """Parse flexible date inputs like '2 Dec', '2026-12-02', '02-12-2026', '20261202'."""
    s = raw.strip()
    ist_year = (dt.datetime.utcnow() + dt.timedelta(hours=5, minutes=30)).year
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%d-%m-%Y", "%d/%m/%Y", "%d %b %Y", "%d-%b-%Y", "%d %B %Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    for fmt in ("%d %b", "%d-%b", "%d %B", "%d-%B"):
        try:
            return dt.datetime.strptime(f"{s} {ist_year}", f"{fmt} %Y").date()
        except ValueError:
            pass
    raise ValueError(f"Could not parse date '{raw}'. Try formats like '2 Dec' or '2026-12-02'.")


def recent_trading_dates(max_days: int = 7) -> list[dt.date]:
    """Return candidate IST trading weekdays from newest to oldest (uses today after 7:00 PM IST)."""
    ist_now = dt.datetime.utcnow() + dt.timedelta(hours=5, minutes=30)
    cur = ist_now.date()
    if ist_now.hour < 19:
        cur -= dt.timedelta(days=1)
    dates: list[dt.date] = []
    while len(dates) < max_days:
        if cur.weekday() < 5:
            dates.append(cur)
        cur -= dt.timedelta(days=1)
    return dates


def _last_tuesday_of_month(year: int, month: int) -> dt.date:
    if month == 12:
        d = dt.date(year, 12, 31)
    else:
        d = dt.date(year, month + 1, 1) - dt.timedelta(days=1)
    while d.weekday() != 1:  # Tuesday = 1
        d -= dt.timedelta(days=1)
    return d


def get_latest_last_tuesday(ist_cutoff_hour: int = 19) -> dt.date:
    """Return latest Last Tuesday of month (stepping back if NSE holiday), matching Stocks generator."""
    ist_now = dt.datetime.utcnow() + dt.timedelta(hours=5, minutes=30)
    today = ist_now.date()
    y, m = today.year, today.month
    lt = _last_tuesday_of_month(y, m)
    if lt > today or (lt == today and ist_now.hour < ist_cutoff_hour):
        m -= 1
        if m < 1:
            m = 12
            y -= 1
        lt = _last_tuesday_of_month(y, m)
    while lt.weekday() >= 5 or check_nse_fo_holiday(lt) is not None:
        lt -= dt.timedelta(days=1)
    return lt


def _try_find_or_download_once(
    candidates: list[dt.date],
    context: BrowserContext | None = None,
) -> Path | None:
    """Single-pass check of local disk + NSE archives for `candidates` (newest first)."""
    DOWNLOAD_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Referer": "https://www.nseindia.com/",
        "Accept": "*/*",
    }

    for d in candidates:
        ymd = d.strftime("%Y%m%d")
        possible_names = (
            f"BhavCopy_NSE_FO_0_0_0_{ymd}_F_0000.csv.zip",
            f"fo_{ymd}.zip",
        )
        for folder in USER_DOWNLOAD_DIRS:
            for fname in possible_names:
                p = folder / fname
                if p.exists() and p.stat().st_size > 10_000:
                    print(f"[BhavCopy] Using existing file: {p}")
                    return p

        fname = possible_names[0]
        urls = [
            f"https://nsearchives.nseindia.com/content/fo/{fname}",
            f"https://archives.nseindia.com/content/fo/{fname}",
        ]
        for url in urls:
            try:
                req = urllib.request.Request(url, headers=headers)
                with urllib.request.urlopen(req, timeout=20) as r:
                    body = r.read()
                    if r.status == 200 and len(body) > 10_000 and body[:2] == b"PK":
                        dest = DOWNLOAD_CACHE_DIR / fname
                        dest.write_bytes(body)
                        print(f"[BhavCopy] Downloaded {fname} ({len(body):,} bytes) -> {dest}")
                        return dest
            except Exception as exc:
                print(f"[BhavCopy] urllib {url.split('/')[2]} failed for {ymd}: {exc}")

            if context is not None:
                try:
                    resp = context.request.get(url, headers=headers, timeout=20000)
                    if resp.ok:
                        body = resp.body()
                        if len(body) > 10_000 and body[:2] == b"PK":
                            dest = DOWNLOAD_CACHE_DIR / fname
                            dest.write_bytes(body)
                            print(f"[BhavCopy] Downloaded via Chrome {fname} ({len(body):,} bytes) -> {dest}")
                            return dest
                    else:
                        print(f"[BhavCopy] Chrome request status {resp.status} for {url}")
                except Exception as exc:
                    print(f"[BhavCopy] Chrome attempt {fname} failed: {exc}")
    return None


def check_nse_fo_holiday(target_d: dt.date) -> str | None:
    """Return holiday description if `target_d` is a weekend or official NSE F&O holiday, else None."""
    if target_d.weekday() >= 5:
        return target_d.strftime("%A (Weekend)")

    DOWNLOAD_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = DOWNLOAD_CACHE_DIR / f"nse_fo_holidays_{target_d.year}.json"
    fo_holidays: list[dict] = []

    # Refresh cache if missing or older than 7 days
    need_fetch = not cache_file.exists() or (time.time() - cache_file.stat().st_mtime) > 7 * 86400
    if not need_fetch:
        try:
            fo_holidays = json.loads(cache_file.read_text(encoding="utf-8"))
        except Exception:
            need_fetch = True

    if need_fetch:
        try:
            req = urllib.request.Request(
                "https://www.nseindia.com/api/holiday-master?type=trading",
                headers={
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                    "Accept": "application/json",
                    "Referer": "https://www.nseindia.com/",
                },
            )
            with urllib.request.urlopen(req, timeout=10) as r:
                data = json.loads(r.read().decode("utf-8"))
                fo_holidays = data.get("FO") or []
                has_target_year = any(str(x.get("tradingDate", "")).endswith(f"-{target_d.year}") for x in fo_holidays)
                if fo_holidays and has_target_year:
                    cache_file.write_text(json.dumps(fo_holidays, indent=2), encoding="utf-8")
        except Exception:
            if cache_file.exists():
                try:
                    fo_holidays = json.loads(cache_file.read_text(encoding="utf-8"))
                except Exception:
                    fo_holidays = []

    target_str = target_d.strftime("%d-%b-%Y")
    for item in fo_holidays:
        if str(item.get("tradingDate", "")).strip().lower() == target_str.lower():
            return str(item.get("description") or "NSE F&O Market Holiday")
    return None


def find_or_download_bhavcopy(
    context: BrowserContext | None = None,
    target_date: dt.date | None = None,
    require_today: bool = False,
    retry_mins: int = 0,
    retry_interval_sec: int = 900,
) -> Path:
    """
    Find BhavCopy .zip locally or download from NSE, checking NSE holiday calendar first
    and supporting auto-retry polling when today's BhavCopy hasn't been published yet.
    """
    if target_date is not None:
        holiday_reason = check_nse_fo_holiday(target_date)
        if holiday_reason:
            raise RuntimeError(f"{target_date.strftime('%d %b %Y')} is an NSE market holiday/weekend ({holiday_reason}) — no BhavCopy exists.")
        candidates = [target_date]
    elif require_today or retry_mins > 0:
        expected_d = recent_trading_dates(1)[0]
        holiday_reason = check_nse_fo_holiday(expected_d)
        if holiday_reason:
            raise HolidaySkipError(expected_d, holiday_reason)
        candidates = [expected_d]
    else:
        candidates = [d for d in recent_trading_dates(10) if not check_nse_fo_holiday(d)] or recent_trading_dates(7)

    deadline = time.time() + max(0, retry_mins) * 60
    attempt = 0
    while True:
        attempt += 1
        found = _try_find_or_download_once(candidates, context=context)
        if found is not None:
            return found

        remaining = deadline - time.time()
        if remaining <= 0:
            break

        wait_sec = min(max(5, retry_interval_sec), int(remaining))
        target_lbl = candidates[0].strftime("%d %b %Y")
        print(
            f"[Auto-Retry #{attempt}] BhavCopy for {target_lbl} not published yet. "
            f"Waiting {wait_sec}s (about {int(remaining // 60)}m left)...",
            flush=True,
        )
        time.sleep(wait_sec)

    if target_date is not None or require_today or retry_mins > 0:
        d = candidates[0]
        raise RuntimeError(
            f"BhavCopy for {d.strftime('%d %b %Y')} (BhavCopy_NSE_FO_0_0_0_{d.strftime('%Y%m%d')}_F_0000.csv.zip) "
            "was not found locally or on NSE archives."
        )

    all_local: list[Path] = []
    for folder in USER_DOWNLOAD_DIRS:
        if folder.exists():
            all_local.extend(folder.glob("BhavCopy_NSE_FO_*.zip"))
            all_local.extend(folder.glob("fo_*.zip"))
    if all_local:
        newest = max(all_local, key=lambda p: p.stat().st_mtime)
        print(f"[BhavCopy] Fallback to newest local archive: {newest}")
        return newest

    raise RuntimeError("Could not find or download an NSE F&O BhavCopy .zip file.")


def select_expiry_option(page: Page, exp_str: str) -> str:
    """Select the matching expiry option inside #filterExpiry for a user input like '8 Dec'."""
    target_d = parse_user_date(exp_str)
    options = page.locator("#filterExpiry option").evaluate_all(
        "els => els.map(e => ({ value: e.value, text: e.textContent.trim() }))"
    )
    available = [o["value"] for o in options if o["value"] and o["value"] != "__ALL__"]
    for val in available:
        try:
            opt_d = parse_user_date(val)
            if opt_d == target_d:
                page.select_option("#filterExpiry", val)
                page.wait_for_timeout(400)
                return val
        except ValueError:
            continue
    raise RuntimeError(
        f"Expiry '{exp_str}' ({target_d.strftime('%d %b %Y')}) not found in BhavCopy. "
        f"Available expiries: {', '.join(available[:10])}"
    )


def extract_stocks_generator(
    page: Page,
    target_script: str,
    bhav_file: Path | None,
    exp_str: str | None = None,
    preserve_title: bool = False,
) -> dict:
    """Open Nifty50_Stocks_MaxMin_RS_Generator.html (read-only) and extract Pine v6 code."""
    print(f"[Step 1] Opening generator: {STOCKS_HTML_PATH.name}")
    page.goto(STOCKS_HTML_PATH.as_uri(), wait_until="domcontentloaded", timeout=20000)
    page.locator("#pineOutput").wait_for(timeout=10000)

    if bhav_file is not None:
        print(f"  Loading BhavCopy: {bhav_file.name}")
        page.set_input_files("#fileInput", str(bhav_file))
    else:
        print("  Loading built-in sample data...")
        page.click("#sampleBtn")

    # Wait until Pine output updates with an indicator() declaration
    deadline = time.time() + 10.0
    pine_code = ""
    while time.time() < deadline:
        pine_code = (page.locator("#pineOutput").text_content() or "").strip()
        if "indicator(" in pine_code:
            break
        page.wait_for_timeout(300)

    if exp_str:
        target_d = parse_user_date(exp_str)
        page.select_option("#expiryModeSelect", "manual")
        page.wait_for_timeout(300)
        opts = page.locator("#expirySelect option").evaluate_all(
            "els => els.map(e => ({ value: e.value, text: e.textContent.trim() }))"
        )
        matched = None
        for o in opts:
            try:
                if o["value"] and parse_user_date(o["value"]) == target_d:
                    matched = o["value"]
                    break
            except ValueError:
                continue
        if not matched:
            raise RuntimeError(f"Expiry '{exp_str}' not found in Stocks generator (#expirySelect).")
        page.select_option("#expirySelect", matched)
        page.wait_for_timeout(500)
        pine_code = (page.locator("#pineOutput").text_content() or "").strip()

    if "indicator(" not in pine_code:
        raise RuntimeError("Failed to extract valid Pine v6 code from Nifty50_Stocks_MaxMin_RS_Generator.html")

    if target_script and not preserve_title:
        pine_code = re.sub(r'indicator\(\s*"([^"]+)"', f'indicator("{target_script}"', pine_code, count=1)

    status_text = " ".join(page.locator("#statusBanner").inner_text().split())
    count_text = page.locator("#countBadge").inner_text().strip()
    out_pine = OUTPUT_DIR / "extracted_stocks.pine"
    out_pine.write_text(pine_code, encoding="utf-8")

    meta = {
        "key": "stocks",
        "indicator_card": INDICATOR_MAP["stocks"]["name"],
        "target_script": target_script,
        "status_pill": count_text,
        "context": status_text,
        "summary": f"{count_text} | {status_text}",
        "lines": len(pine_code.splitlines()),
        "saved_pine": str(out_pine),
        "pine_code": pine_code,
    }
    print(f"  Status : {count_text} | {status_text}")
    print(f"  -> {target_script} ({meta['lines']} lines) saved to {out_pine.name}")
    return meta


def extract_all_from_copy(
    page: Page,
    jobs: list[tuple[str, str]],
    bhav_file: Path | None,
    symbol: str | None = None,
    exp_str: str | None = None,
    html_path: Path = HTML_COPY_PATH,
    preserve_title: bool = False,
    stocks_bhav_file: Path | None = None,
) -> list[dict]:
    """Open HTML indicator generator(s) read-only and extract Pine v6 for all requested jobs."""
    results: list[dict] = []
    main_jobs = [j for j in jobs if j[0] != "stocks"]
    stocks_jobs = [j for j in jobs if j[0] == "stocks"]

    if main_jobs:
        print(f"[Step 1] Opening generator: {html_path.name}")
        page.goto(html_path.as_uri(), wait_until="domcontentloaded", timeout=20000)
        page.locator("#renderContextBar").wait_for(timeout=10000)

        if bhav_file is not None:
            print(f"  Loading BhavCopy: {bhav_file.name}")
            page.set_input_files("#fileInput", str(bhav_file))
            try:
                page.locator("#renderStatusPill:not(.is-sample)").wait_for(timeout=8000)
            except Exception:
                page.wait_for_timeout(1500)
        else:
            page.wait_for_timeout(500)

        if symbol:
            sym_up = symbol.strip().upper()
            page.select_option("#filterSymbol", sym_up)
            page.wait_for_timeout(400)

        if exp_str:
            chosen_exp = select_expiry_option(page, exp_str)
            print(f"  Selected Expiry: {chosen_exp}")

        status_pill = page.locator("#renderStatusPill").inner_text().strip()
        context_text = " | ".join(page.locator("#renderContextItems").inner_text().split())
        print(f"  Status : {status_pill} | {context_text}")

        for indicator_key, target_script in main_jobs:
            cfg = INDICATOR_MAP[indicator_key]
            summary_text = " | ".join(page.locator(cfg["summary_sel"]).inner_text().split()) if page.locator(cfg["summary_sel"]).count() else ""
            pine_code = (page.locator(cfg["output_sel"]).text_content() or "").strip()

            if not pine_code or "indicator(" not in pine_code:
                raise RuntimeError(f"Failed to extract valid Pine v6 code from {cfg['output_sel']}")

            if target_script and not preserve_title:
                pine_code = re.sub(
                    r'indicator\(\s*"([^"]+)"',
                    f'indicator("{target_script}"',
                    pine_code,
                    count=1,
                )

            out_pine = OUTPUT_DIR / f"extracted_{indicator_key}.pine"
            out_pine.write_text(pine_code, encoding="utf-8")

            meta = {
                "key": indicator_key,
                "indicator_card": cfg["name"],
                "target_script": target_script,
                "status_pill": status_pill,
                "context": context_text,
                "summary": summary_text,
                "lines": len(pine_code.splitlines()),
                "saved_pine": str(out_pine),
                "pine_code": pine_code,
            }
            print(f"  -> {target_script} ({cfg['name']}, {meta['lines']} lines) saved to {out_pine.name}")
            results.append(meta)

    for _, target_script in stocks_jobs:
        results.append(
            extract_stocks_generator(
                page,
                target_script=target_script,
                bhav_file=stocks_bhav_file if stocks_bhav_file is not None else bhav_file,
                exp_str=exp_str,
                preserve_title=preserve_title,
            )
        )

    return results


def find_all_matching_buttons(page: Page, pattern: re.Pattern[str]) -> list[tuple[Frame, Locator, str]]:
    matches: list[tuple[Frame, Locator, str]] = []
    for frame in page.frames:
        try:
            btns = frame.locator("button, [role='button'], [role='tab']")
            count = min(btns.count(), 300)
            for i in range(count):
                loc = btns.nth(i)
                if not loc.is_visible():
                    continue
                text = (loc.inner_text() or "").strip()
                aria = (loc.get_attribute("aria-label") or "").strip()
                title = (loc.get_attribute("title") or "").strip()
                combined = " ".join(p for p in [text, aria, title] if p)
                if combined and pattern.search(combined):
                    matches.append((frame, loc, combined))
        except Exception:
            continue
    return matches


def find_matching_button(page: Page, pattern: re.Pattern[str]) -> tuple[Frame, Locator, str] | None:
    matches = find_all_matching_buttons(page, pattern)
    return matches[0] if matches else None


def find_monaco_editor(page: Page) -> Locator | None:
    for frame in page.frames:
        for sel in (".monaco-editor .view-lines", ".monaco-editor textarea.inputarea", ".monaco-editor", "textarea"):
            try:
                loc = frame.locator(sel).first
                if loc.count() > 0 and loc.is_visible():
                    return loc
            except Exception:
                continue
    return None


def wait_for_terminal_ready(page: Page, timeout_sec: int = 180) -> None:
    """Wait until TradingCharts terminal is loaded and signed in (no login modal blocking)."""
    deadline = time.time() + timeout_sec
    warned_login = False
    while time.time() < deadline:
        url_low = page.url.lower()
        sign_in_modal = False
        try:
            loc = page.locator("text=Sign in to TradingCharts, button:has-text('Continue with Google')").first
            sign_in_modal = loc.count() > 0 and loc.is_visible()
        except Exception:
            sign_in_modal = False

        if "tradingcharts.co" in url_low and not sign_in_modal:
            if find_monaco_editor(page) or find_matching_button(page, re.compile(r"chartscript\s*editor|pine\s*editor", re.IGNORECASE)):
                return

        if not warned_login and (sign_in_modal or "accounts.google.com" in url_low or "login" in url_low or "signin" in url_low):
            print("\n[First-Time Login] Please sign into TradingCharts once in Chrome.")
            warned_login = True
        page.wait_for_timeout(1000)
    raise RuntimeError("Timed out waiting for TradingCharts terminal to load.")


def wait_for_monaco(page: Page, timeout_sec: float = 5.0) -> Locator | None:
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        editor = find_monaco_editor(page)
        if editor:
            return editor
        page.wait_for_timeout(300)
    return None


def ensure_editor_open(page: Page) -> Locator:
    """Ensure ChartScript Editor panel and Monaco editor are open (handles minimized bar too)."""
    editor = find_monaco_editor(page)
    if editor:
        return editor

    dismiss_any_backdrop_or_dialog(page)

    # 1. If ChartScript Editor is minimized at bottom-right ('ChartScript Editor  ^  x'), expand it!
    hdr = page.locator("xpath=//*[normalize-space(text())='ChartScript Editor']/ancestor::div[.//button][1]").first
    if hdr.count() > 0 and hdr.is_visible():
        btns = hdr.locator("button")
        if btns.count() >= 1:
            print("  ChartScript Editor bar is minimized — clicking expand (^)...")
            btns.first.click()
            editor = wait_for_monaco(page, 4.0)
            if editor:
                return editor
        # If still not expanded, close minimized bar (x) so sidebar toggle opens it fresh
        if btns.count() >= 2:
            print("  Closing minimized bar (x) to re-open ChartScript Editor fresh...")
            btns.last.click()
            page.wait_for_timeout(500)

    # 2. Click sidebar / bottom-bar editor toggle
    toggles = find_all_matching_buttons(page, re.compile(r"chartscript\s*editor|pine\s*editor|script\s*editor", re.IGNORECASE))
    if not toggles:
        debug_shot = OUTPUT_DIR / "tc_debug_no_editor.png"
        page.screenshot(path=str(debug_shot), full_page=True)
        raise RuntimeError(f"Could not find 'ChartScript Editor' button on TradingCharts (saved {debug_shot}).")

    print(f"  Found {len(toggles)} editor toggle candidate(s): {[t[2] for t in toggles]}")
    for idx, (_, toggle_loc, label) in enumerate(toggles):
        print(f"  Clicking editor toggle #{idx + 1}: '{label}'...")
        try:
            toggle_loc.scroll_into_view_if_needed(timeout=2000)
        except Exception:
            pass
        toggle_loc.click()
        editor = wait_for_monaco(page, 6.0)
        if editor:
            return editor

        # Check if clicking toggle revealed a minimized header bar instead of expanded panel
        if hdr.count() > 0 and hdr.is_visible() and hdr.locator("button").count() >= 1:
            print("  Clicking expand (^) on ChartScript Editor bar...")
            hdr.locator("button").first.click()
            editor = wait_for_monaco(page, 4.0)
            if editor:
                return editor

    debug_shot = OUTPUT_DIR / "tc_debug_no_editor.png"
    page.screenshot(path=str(debug_shot), full_page=True)
    raise RuntimeError(f"Monaco editor was not detected after opening ChartScript Editor (saved {debug_shot}).")


def dismiss_any_backdrop_or_dialog(page: Page) -> None:
    """Close any lingering ChartScript menu backdrop or confirmation dialog."""
    for _ in range(3):
        ask = page.locator("div[data-ov='ask']").first
        if ask.count() > 0 and ask.is_visible():
            cancel_btn = ask.locator("button:has-text('Cancel')").first
            if cancel_btn.count() > 0 and cancel_btn.is_visible():
                cancel_btn.click()
                page.wait_for_timeout(300)
                continue
        menu = page.locator("div[role='menu'][aria-label='Script menu'], .sep-menu-backdrop").first
        if menu.count() > 0 and menu.is_visible():
            page.keyboard.press("Escape")
            page.wait_for_timeout(300)
            continue
        open_modal = page.locator("input[placeholder='Search']").first
        if open_modal.count() > 0 and open_modal.is_visible():
            page.keyboard.press("Escape")
            page.wait_for_timeout(300)
            continue
        break


def get_active_script_button(page: Page) -> Locator | None:
    """Locate the top-left script selector dropdown button inside ChartScript Editor toolbar."""
    toolbar_btn = page.locator(
        "xpath=//button[contains(normalize-space(.), 'Verify') or contains(normalize-space(.), 'Verified')]/ancestor::div[.//button[contains(normalize-space(.), 'Save')]][1]//button[1]"
    ).first
    if toolbar_btn.count() > 0 and toolbar_btn.is_visible():
        txt = (toolbar_btn.inner_text() or "").strip()
        if "verify" not in txt.lower() and "verified" not in txt.lower():
            return toolbar_btn
    btn = find_matching_button(page, re.compile(r"^(untitled script|test_|108ts_)", re.IGNORECASE))
    return btn[1] if btn else None


def open_script_modal_from_toolbar(page: Page, dropdown_btn: Locator) -> bool:
    """Click the script selector and navigate through 'Script menu' if needed to reach 'Open my script'."""
    dropdown_btn.click()
    page.wait_for_timeout(500)

    search_box = page.locator("input[placeholder='Search']").first
    if search_box.count() > 0 and search_box.is_visible():
        return True

    # If a saved script is open, clicking the button opens <div role="menu" aria-label="Script menu">
    menu = page.locator("div[role='menu'][aria-label='Script menu'], .sep-menu").first
    if menu.count() > 0 and menu.is_visible():
        open_item = menu.locator("[role='menuitem'], button").filter(has_text=re.compile(r"^open", re.IGNORECASE)).first
        if open_item.count() == 0:
            open_item = menu.locator("text=/open/i").first
        if open_item.count() > 0 and open_item.is_visible():
            open_item.click()
            page.wait_for_timeout(600)
            return page.locator("input[placeholder='Search']").first.is_visible()

    return False


def try_new_script_from_menu(page: Page, dropdown_btn: Locator) -> bool:
    """Try clicking 'New' inside Script menu to switch to a fresh 'Untitled script' without reloading."""
    dismiss_any_backdrop_or_dialog(page)
    dropdown_btn.click()
    page.wait_for_timeout(500)
    menu = page.locator("div[role='menu'][aria-label='Script menu'], .sep-menu").first
    if menu.count() > 0 and menu.is_visible():
        new_item = menu.locator("text=/^(new|create new|untitled)/i").first
        if new_item.count() > 0 and new_item.is_visible():
            new_item.click()
            page.wait_for_timeout(600)
            # If an unsaved-changes confirm dialog pops up, click Discard / OK / Yes
            ask = page.locator("div[data-ov='ask']").first
            if ask.count() > 0 and ask.is_visible():
                confirm_btn = ask.locator("button:not(:has-text('Cancel'))").last
                if confirm_btn.count() > 0:
                    confirm_btn.click()
                    page.wait_for_timeout(500)
            return True
    dismiss_any_backdrop_or_dialog(page)
    return False


def normalize_script_name(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.lower())


def read_modal_my_scripts(page: Page, modal: Locator) -> list[dict]:
    """Parse editable scripts under 'Script name' (before 'Shared with me') from 'Open my script' modal."""
    lines = [ln.strip() for ln in (modal.inner_text() or "").splitlines() if ln.strip()]
    scripts: list[dict] = []
    in_own = False
    for i, ln in enumerate(lines):
        if ln.lower() == "script name":
            in_own = True
            continue
        if ln.lower() == "shared with me":
            break
        if not in_own:
            continue
        if ln.lower().startswith("version:"):
            continue
        ver = ""
        if i + 1 < len(lines) and lines[i + 1].lower().startswith("version:"):
            ver = lines[i + 1]
        scripts.append({"name": ln, "version": ver})
    return scripts


def list_tradingcharts_scripts(page: Page) -> list[dict]:
    """Open ChartScript Editor -> 'Open my script' and return all editable user scripts."""
    page.bring_to_front()
    wait_for_terminal_ready(page)
    ensure_editor_open(page)
    dismiss_any_backdrop_or_dialog(page)

    dropdown_btn = get_active_script_button(page)
    if not dropdown_btn or not open_script_modal_from_toolbar(page, dropdown_btn):
        raise RuntimeError("Could not open 'Open my script' modal.")

    search_box = page.locator("input[placeholder='Search']").first
    modal = search_box.locator("xpath=ancestor::div[contains(., 'Open my script')][1]")
    scripts = read_modal_my_scripts(page, modal)
    dismiss_any_backdrop_or_dialog(page)

    out_file = OUTPUT_DIR / "my_scripts.json"
    out_file.write_text(json.dumps(scripts, indent=2), encoding="utf-8")
    return scripts


def open_or_prepare_script(page: Page, target_script: str) -> str:
    """
    Select `target_script` from 'Open my script' if it exists (exact or normalized match);
    otherwise ensure a fresh 'Untitled script' is open. Returns 'existing' or 'new'.
    """
    dismiss_any_backdrop_or_dialog(page)
    dropdown_btn = get_active_script_button(page)
    active_label = (dropdown_btn.inner_text() or "").strip() if dropdown_btn else ""

    if active_label and (
        target_script.lower() == active_label.lower()
        or normalize_script_name(target_script) == normalize_script_name(active_label)
    ):
        print(f"  Already open on existing '{active_label}'.")
        return "existing"

    if dropdown_btn and open_script_modal_from_toolbar(page, dropdown_btn):
        search_box = page.locator("input[placeholder='Search']").first
        modal = search_box.locator("xpath=ancestor::div[contains(., 'Open my script')][1]")

        # First search using target_script, then inspect editable scripts
        search_box.fill(target_script)
        page.wait_for_timeout(450)
        scripts = read_modal_my_scripts(page, modal)

        # If search didn't match due to underscores/spaces, clear search and fuzzy-match full list
        if not scripts:
            search_box.fill("")
            page.wait_for_timeout(450)
            scripts = read_modal_my_scripts(page, modal)

        norm_target = normalize_script_name(target_script)
        matched_name = None
        for s in scripts:
            if s["name"].lower() == target_script.lower() or normalize_script_name(s["name"]) == norm_target:
                matched_name = s["name"]
                break

        if matched_name:
            exact_row = modal.get_by_text(matched_name, exact=True).first
            if exact_row.count() > 0 and exact_row.is_visible():
                print(f"  Found existing '{matched_name}' in 'Open my script' — opening it...")
                exact_row.click()
                page.wait_for_timeout(900)
                return "existing"

        dismiss_any_backdrop_or_dialog(page)

    if "untitled script" in active_label.lower():
        print(f"  '{target_script}' not created yet — creating from 'Untitled script'...")
        return "new"

    if dropdown_btn and try_new_script_from_menu(page, dropdown_btn):
        print(f"  Switched to new 'Untitled script' for '{target_script}'...")
        return "new"

    print(f"  Reloading terminal to get a fresh 'Untitled script' for '{target_script}'...")
    page.reload(wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(2000)
    wait_for_terminal_ready(page)
    ensure_editor_open(page)
    return "new"


def push_one_script(page: Page, job: dict) -> dict:
    """Create or update a single script in TradingCharts ChartScript Editor."""
    target_script = job["target_script"]
    pine_code = job["pine_code"]
    print(f"\n[TradingCharts] Processing '{target_script}' ({job['indicator_card']})...")

    page.bring_to_front()
    wait_for_terminal_ready(page)
    ensure_editor_open(page)

    mode = open_or_prepare_script(page, target_script)

    # Paste via Windows clipboard (Ctrl+V) so Monaco never double-indents
    set_windows_clipboard(pine_code)
    editor = ensure_editor_open(page)
    editor.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    page.wait_for_timeout(150)
    page.keyboard.press("Control+V")
    page.wait_for_timeout(600)

    # 1. Verify
    verify_btn = find_matching_button(page, re.compile(r"^verify", re.IGNORECASE))
    if verify_btn:
        print(f"  Clicking '{verify_btn[2]}'...")
        verify_btn[1].click()
        page.wait_for_timeout(1800)

    compile_error = ""
    err_loc = page.locator("text=/Compile failed:/i").first
    if err_loc.count() > 0 and err_loc.is_visible():
        compile_error = err_loc.inner_text().strip()
        print(f"  [ERROR] {compile_error}")
        err_shot = OUTPUT_DIR / f"tc_{job['key']}_compile_error.png"
        page.screenshot(path=str(err_shot), full_page=True)
        raise RuntimeError(f"Aborted Save/Publish for '{target_script}' due to compile error: {compile_error}")

    # 2. Save / Add to Chart
    if mode == "existing":
        save_btn = find_matching_button(page, re.compile(r"^save$", re.IGNORECASE))
        if save_btn:
            print(f"  Clicking '{save_btn[2]}' to update existing script...")
            save_btn[1].click()
            page.wait_for_timeout(1200)
        add_btn = find_matching_button(page, re.compile(r"add to chart", re.IGNORECASE))
        if add_btn:
            print(f"  Clicking '{add_btn[2]}' to publish & update chart...")
            add_btn[1].click()
            page.wait_for_timeout(1200)
    else:
        add_btn = find_matching_button(page, re.compile(r"add to chart", re.IGNORECASE))
        if add_btn:
            print(f"  Clicking '{add_btn[2]}'...")
            add_btn[1].click()
            page.wait_for_timeout(1200)

    # 3. Handle "Save script" modal (when creating new)
    if page.locator("text=Save script").count() > 0 and page.locator("text=Save script").first.is_visible():
        print(f"  'Save script' dialog -> saving as '{target_script}'...")
        name_input = page.locator("div[role='dialog'] input, div.sep-dialog input, input[type='text']:visible").last
        if name_input.count() > 0 and name_input.is_visible():
            name_input.fill(target_script)
        save_dialog_btn = page.locator("div[role='dialog'] button:has-text('Save'), div.sep-dialog button:has-text('Save'), button:has-text('Save'):visible").last
        save_dialog_btn.click()
        page.wait_for_timeout(1500)

    # 4. Handle "Replace script?" modal if it pops up
    if page.locator("text=Replace script?").count() > 0 and page.locator("text=Replace script?").first.is_visible():
        print("  'Replace script?' dialog -> clicking 'Save as next version'...")
        page.locator("button:has-text('Save as next version')").first.click()
        page.wait_for_timeout(1500)

    shot_path = OUTPUT_DIR / f"tc_{job['key']}_final.png"
    page.screenshot(path=str(shot_path), full_page=True)
    return {
        "target_script": target_script,
        "mode": mode,
        "compile_error": compile_error or None,
        "screenshot": str(shot_path),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Intervention 3-Script 108TS Copy -> TradingCharts Updater")
    parser.add_argument("--live", action="store_true", help="Use real To_Succeed_Indicator_Generator.html, preserve titles, and update MP_TP / Nifty_MP_TP / Nifty_min_max in live Chrome profile (port 9224)")
    parser.add_argument("--preserve-title", action="store_true", help="Keep original indicator() title from HTML generator instead of renaming")
    parser.add_argument("--all", action="store_true", help="Create/update all 3 scripts")
    parser.add_argument("--job", action="append", default=[], help="Explicit card=script_name pair (repeatable), e.g. --job nidx=Test_Nifty_MP_TP")
    parser.add_argument("--indicator", choices=["combo", "nidx", "rs", "stocks"], default="nidx", help="Single indicator card (if --all/--job is not used)")
    parser.add_argument("--target-script", default=None, help="Override script name for single --indicator run")
    parser.add_argument("--file", default=None, help="Explicit BhavCopy .zip/.csv path (optional)")
    parser.add_argument("--date", default=None, help="Specific BhavCopy date, e.g. '2 Dec' or '2026-12-02'")
    parser.add_argument("--exp", default=None, help="Specific expiry date, e.g. '8 Dec' or '2026-12-08'")
    parser.add_argument("--symbol", default=None, help="Optional symbol filter, e.g. NIFTY or BANKNIFTY")
    parser.add_argument("--sample", action="store_true", help="Use HTML built-in sample data instead of live BhavCopy")
    parser.add_argument("--require-today", action="store_true", help="Require newest trading day (after 7 PM IST = today) without falling back to older days")
    parser.add_argument("--retry-mins", type=int, default=0, help="Auto-retry up to N minutes if BhavCopy is not published yet (e.g. 60)")
    parser.add_argument("--retry-interval", type=int, default=900, help="Seconds between auto-retry attempts (default: 900)")
    parser.add_argument("--attach-default", action="store_true", help="Attach to default Chrome (port 9222) instead of dedicated auto Chrome (port 9223)")
    parser.add_argument("--cdp", default="auto", help="Custom CDP endpoint when --attach-default is used")
    parser.add_argument("--extract-only", action="store_true", help="Only extract Pine code from HTML copy (no TradingCharts push)")
    parser.add_argument("--list-scripts", action="store_true", help="List all editable script names in TradingCharts and exit")
    args = parser.parse_args()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    start_ts = time.time()

    html_source = REAL_HTML_PATH if args.live else HTML_COPY_PATH
    preserve_title = args.preserve_title or args.live
    target_key = "live_target" if args.live else "default_target"

    if args.job:
        jobs = []
        for spec in args.job:
            if "=" not in spec:
                raise ValueError(f"Invalid --job '{spec}', expected card=ScriptName (e.g. nidx=Test_Nifty_MP_TP)")
            card, sname = spec.split("=", 1)
            card = card.strip().lower()
            if card not in INDICATOR_MAP:
                raise ValueError(f"Unknown card '{card}' in --job; choose from combo, nidx, rs")
            jobs.append((card, sname.strip() or INDICATOR_MAP[card][target_key]))
    elif args.all:
        jobs = [(k, INDICATOR_MAP[k][target_key]) for k in ("combo", "nidx", "rs")]
    else:
        name = args.target_script or INDICATOR_MAP[args.indicator][target_key]
        jobs = [(args.indicator, name)]

    target_date = parse_user_date(args.date) if args.date else None

    has_main = any(k != "stocks" for k, _ in jobs)
    has_stocks = any(k == "stocks" for k, _ in jobs)

    def resolve_all_bhav() -> tuple[Path | None, Path | None]:
        if args.file:
            explicit = Path(args.file).expanduser().resolve()
            return explicit, explicit
        if args.sample:
            return None, None
        main_p = None
        if has_main:
            main_p = find_or_download_bhavcopy(
                None,
                target_date=target_date,
                require_today=args.require_today,
                retry_mins=args.retry_mins,
                retry_interval_sec=args.retry_interval,
            )
        stocks_p = None
        if has_stocks:
            stocks_d = target_date if target_date is not None else get_latest_last_tuesday()
            stocks_p = find_or_download_bhavcopy(None, target_date=stocks_d)
        return main_p, stocks_p

    with sync_playwright() as p:
        if args.extract_only:
            try:
                bhav_path, stocks_bhav_path = resolve_all_bhav()
            except HolidaySkipError as h:
                print(f"[Holiday] {h} Skipping cleanly without retrying.")
                (OUTPUT_DIR / "run_report.json").write_text(
                    json.dumps({"status": "skipped_holiday", "summary": str(h)}, indent=2),
                    encoding="utf-8",
                )
                return
            browser = p.chromium.launch(channel="chrome", headless=True)
            context = browser.new_context(viewport={"width": 1366, "height": 900})
            try:
                page = context.new_page()
                extracted = extract_all_from_copy(
                    page,
                    jobs,
                    bhav_path,
                    symbol=args.symbol,
                    exp_str=args.exp,
                    html_path=html_source,
                    preserve_title=preserve_title,
                    stocks_bhav_file=stocks_bhav_path,
                )
            finally:
                context.close()
                browser.close()
            report = [{k: v for k, v in j.items() if k != "pine_code"} for j in extracted]
            (OUTPUT_DIR / "run_report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
            print(f"\nEXTRACT-ONLY COMPLETED ({len(extracted)} script(s)) in {time.time() - start_ts:.1f}s")
            return

        # When not just listing scripts, resolve/wait for BhavCopy BEFORE opening Chrome!
        bhav_path: Path | None = None
        stocks_bhav_path: Path | None = None
        if not args.list_scripts:
            try:
                bhav_path, stocks_bhav_path = resolve_all_bhav()
            except HolidaySkipError as h:
                print(f"[Holiday] {h} Skipping cleanly without retrying.")
                (OUTPUT_DIR / "run_report.json").write_text(
                    json.dumps({"status": "skipped_holiday", "summary": str(h)}, indent=2),
                    encoding="utf-8",
                )
                return

        if args.attach_default:
            cdp_endpoint = resolve_cdp_endpoint(args.cdp)
            print(f"Attaching to default Chrome at {cdp_endpoint} ...")
        elif args.live:
            cdp_endpoint = ensure_dedicated_chrome(LIVE_CDP_PORT, LIVE_PROFILE_DIR)
            print(f"Connecting to LIVE Chrome profile at {cdp_endpoint} ...")
        else:
            cdp_endpoint = ensure_dedicated_chrome(DEDICATED_CDP_PORT, PROFILE_DIR)
            print(f"Connecting to dedicated auto Chrome at {cdp_endpoint} ...")

        browser = p.chromium.connect_over_cdp(cdp_endpoint, timeout=60000)
        context = browser.contexts[0] if browser.contexts else browser.new_context()

        if args.list_scripts:
            tc_pages = [pg for pg in context.pages if "tradingcharts.co" in pg.url]
            tc_page = tc_pages[0] if tc_pages else context.new_page()
            if not tc_pages:
                tc_page.goto(TERMINAL_URL, wait_until="domcontentloaded", timeout=30000)
            scripts = list_tradingcharts_scripts(tc_page)
            print(f"Found {len(scripts)} editable script(s) in TradingCharts:")
            for s in scripts:
                print(f"  - {s['name']} ({s['version']})")
            return

        html_page = context.new_page()
        try:
            extracted = extract_all_from_copy(
                html_page,
                jobs,
                bhav_path,
                symbol=args.symbol,
                exp_str=args.exp,
                html_path=html_source,
                preserve_title=preserve_title,
                stocks_bhav_file=stocks_bhav_path,
            )
        finally:
            html_page.close()

        tc_pages = [pg for pg in context.pages if "tradingcharts.co" in pg.url]
        if tc_pages:
            tc_page = tc_pages[0]
        else:
            tc_page = context.new_page()
            tc_page.goto(TERMINAL_URL, wait_until="domcontentloaded", timeout=30000)

        results = []
        for job in extracted:
            res = push_one_script(tc_page, job)
            results.append({**{k: v for k, v in job.items() if k != "pine_code"}, **res})

        report_path = OUTPUT_DIR / "run_report.json"
        report_path.write_text(json.dumps({"elapsed_sec": round(time.time() - start_ts, 2), "scripts": results}, indent=2), encoding="utf-8")
        print(f"\nALL {len(results)} SCRIPT(S) PROCESSED in {time.time() - start_ts:.1f}s! Report: {report_path}")


if __name__ == "__main__":
    main()
