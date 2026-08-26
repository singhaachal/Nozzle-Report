"""
SEO Rank Checker - Human-Like Google Ranking Tool
WPS Office & Microsoft Excel Edition — v5

CHANGES in v4:
  - Auto geocoding for ANY city/location worldwide (no API key needed)
  - Uses Nominatim (OpenStreetMap) free geocoding API
  - In-memory cache so same location is only looked up once per run
  - Removed hardcoded city list entirely

FIXES in v3:
  - Location read from Excel Column C (per keyword)
  - Geolocation set dynamically from Excel location
  - Logs ALL websites seen on each page
  - Better domain detection (URL-based, not just body text)
  - Ctrl+F used for visual highlight only

SETUP (run once):
    pip install playwright pyautogui openpyxl psutil pygetwindow requests
    playwright install chrome

RUN:
    python seo_rank_checker.py
"""

import asyncio, random, time, logging, sys, re, threading, os
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox

import pyautogui
import pygetwindow as gw
import openpyxl
import requests

from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout

# ── Logging ──────────────────────────────────────────────────────────────────────────────
# Write logs to AppData so the EXE works from any install location (avoids WinError 5)
log_dir = Path(os.environ.get("APPDATA", ".")) / "SEOAutomationSuite" / "logs"
log_dir.mkdir(parents=True, exist_ok=True)
log_file = log_dir / f"seo_rank_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(log_file, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.05


# ── Location → GPS coordinate lookup (auto geocoding) ────────────────────────────────────────────
# Uses Nominatim (OpenStreetMap) — free, no API key required.
# Results are cached in memory so each unique location is only fetched once per run.

_coord_cache: dict[str, tuple[float, float]] = {}
DEFAULT_US_COORD = (39.5, -98.35)   # fallback: geographic center of US


def get_coordinates(location: str) -> tuple[float, float]:
    """
    Return (lat, lng) for any location string using live geocoding.
    Nominatim (OpenStreetMap) API — free, no API key needed.
    Caches results in memory so the same city is only fetched once per run.
    Falls back to US center only if the API call fails.
    """
    key = location.strip()
    if not key:
        return DEFAULT_US_COORD

    cache_key = key.lower()
    if cache_key in _coord_cache:
        coords = _coord_cache[cache_key]
        log.info(f"  Geolocation (cached): '{key}' → {coords}")
        return coords

    try:
        resp = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": key, "format": "json", "limit": 1},
            headers={"User-Agent": "SEORankChecker/4.0 (seo-tool)"},
            timeout=8,
        )
        data = resp.json()
        if data:
            lat = float(data[0]["lat"])
            lng = float(data[0]["lon"])
            coords = (lat, lng)
            _coord_cache[cache_key] = coords
            log.info(f"  Geolocation resolved: '{key}' → ({lat:.4f}, {lng:.4f})")
            return coords
        else:
            log.warning(f"  Geocoding: no result for '{key}' — using US center.")
    except Exception as e:
        log.warning(f"  Geocoding failed for '{key}': {e} — using US center.")

    _coord_cache[cache_key] = DEFAULT_US_COORD
    return DEFAULT_US_COORD



# ── Helpers ───────────────────────────────────────────────────────────────────
def human_sleep(mn, mx):
    time.sleep(random.uniform(mn, mx))

def human_type(text, wpm=40):
    base = 60 / (wpm * 5)
    for ch in text:
        pyautogui.write(ch, interval=0)
        d = base * random.uniform(0.5, 2.0)
        if random.random() < 0.06:
            d += random.uniform(0.3, 0.8)
        time.sleep(d)

def random_mouse_drift():
    for _ in range(random.randint(1, 3)):
        pyautogui.moveTo(random.randint(200, 1400), random.randint(150, 800),
                         duration=random.uniform(0.3, 0.7))
        human_sleep(0.1, 0.3)


# ── Excel reading ─────────────────────────────────────────────────────────────
def load_keywords(filepath: str) -> list[dict]:
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        padded = (list(row) + [None]*5)[:5]
        sr_no, keyword, location = padded[0], padded[1], padded[2]
        if not keyword:
            continue
        # Guard: if location cell is a bare number it's likely a Sr.No spill — treat as empty
        if location is not None and str(location).strip().lstrip("-").isdigit():
            location = ""
        rows.append({
            "sr_no"   : sr_no,
            "keyword" : str(keyword).strip(),
            "location": str(location).strip() if location else "",
        })

    wb.close()
    return rows

def get_excel_row_number(sr_no, keyword: str, filepath: str, location: str = ""):
    """
    Find the correct Excel row for this keyword.
    Matches by Sr.No first (most reliable), then by keyword+location combo,
    then keyword alone as last resort. This prevents duplicate keyword names
    (e.g. 'Custom rings' for 10 cities) from all mapping to the same row.
    """
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            cell_sr   = row[0]
            cell_kw   = str(row[1]).strip() if row[1] else ""
            cell_loc  = str(row[2]).strip() if len(row) > 2 and row[2] else ""
            # Best match: Sr.No matches exactly
            try:
                if cell_sr is not None and int(cell_sr) == int(sr_no):
                    wb.close()
                    return idx
            except (ValueError, TypeError):
                pass
            # Second: keyword + location both match
            if (cell_kw == keyword and location and
                    cell_loc.lower() == location.lower()):
                wb.close()
                return idx
        wb.close()
    except Exception as e:
        log.error(f"Row lookup failed for '{keyword}': {e}")
    return None


# ── WPS Office window ────────────────────────────────────────────────────
def find_excel_window():
    """
    Detects WPS Spreadsheet or Microsoft Excel windows.
    Logs all window titles at DEBUG level so misdetections can be diagnosed.
    """
    all_titles = gw.getAllTitles()
    log.debug(f"Open windows: {[t for t in all_titles if t.strip()]}")

    # Keywords that indicate a spreadsheet app window
    SPREADSHEET_KEYWORDS = [
        "wps spreadsheet", "wps office", "wps表格",   # WPS variants
        "microsoft excel", "excel",                    # Microsoft Excel
        ".xlsx", ".xls", ".csv",                       # Any open spreadsheet file
    ]

    # Titles to skip — bare app names with no file loaded
    SKIP_EXACT = {
        "wps spreadsheet", "wps office", "microsoft excel",
        "excel", "book1 - excel", "sheet1", ""
    }

    best = None
    for title in all_titles:
        t = title.strip()
        if not t or t.lower() in SKIP_EXACT:
            continue
        tl = t.lower()
        if any(kw in tl for kw in SPREADSHEET_KEYWORDS):
            wins = gw.getWindowsWithTitle(title)
            if wins:
                log.debug(f"  Spreadsheet window found: '{t}'")
                # Prefer windows with an actual filename (contains a dot)
                if best is None or "." in t:
                    best = wins[0]

    if best is None:
        log.warning("No spreadsheet window detected. Open titles were: "
                    + str([t for t in all_titles if t.strip()]))
    return best

def bring_excel_to_front(win) -> bool:
    try:
        if win.isMinimized:
            win.restore(); human_sleep(0.4, 0.7)
        win.activate(); human_sleep(0.6, 1.2)
        return True
    except Exception as e:
        log.warning(f"Excel focus failed: {e}"); return False

def navigate_to_cell(row_number: int):
    """
    Navigate to column E (Top Rank) in WPS Office or Microsoft Excel.
    Uses Ctrl+G (Go To) which works reliably in both WPS and Excel.
    Escapes any active edit mode first, waits for dialog, types address, confirms.
    """
    cell = f"E{row_number}"
    log.info(f"  -> Navigating to {cell}")

    # Bring spreadsheet to front
    win = find_excel_window()
    if win:
        bring_excel_to_front(win)
        human_sleep(0.5, 0.8)

    # Exit any active edit mode
    pyautogui.press("escape"); human_sleep(0.3, 0.5)
    pyautogui.press("escape"); human_sleep(0.2, 0.3)

    # Open Go To dialog (Ctrl+G works in both WPS Spreadsheet and Excel)
    pyautogui.hotkey("ctrl", "g"); human_sleep(1.0, 1.5)

    # Select all text in the reference field and type the cell address
    pyautogui.hotkey("ctrl", "a"); human_sleep(0.15, 0.25)
    pyautogui.typewrite(cell, interval=0.08)
    human_sleep(0.4, 0.6)

    # Confirm — Enter once to go to cell, second Enter closes dialog if still open
    pyautogui.press("enter"); human_sleep(0.6, 1.0)
    pyautogui.press("enter"); human_sleep(0.4, 0.6)
    log.info(f"  Navigated to {cell}")
def type_rank_in_excel(rank_value: str, row_number: int) -> bool:
    win = find_excel_window()
    if not win:
        messagebox.showerror("Spreadsheet Not Found",
            "Open the workbook in WPS Office or Microsoft Excel first.")
        return False
    if not bring_excel_to_front(win):
        return False
    random_mouse_drift(); human_sleep(0.4, 0.8)
    navigate_to_cell(row_number)

    # Re-focus WPS after navigate_to_cell (Go To dialog may have shifted focus)
    win2 = find_excel_window()
    if win2:
        bring_excel_to_front(win2)
        human_sleep(0.5, 0.8)

    # Verify we are in edit mode — press F2 to enter cell edit, then type
    pyautogui.press("f2"); human_sleep(0.3, 0.5)
    log.info(f"  → Typing into cell: {rank_value}")
    human_type(rank_value, wpm=random.randint(35, 50))
    human_sleep(0.2, 0.4)
    pyautogui.press("enter"); human_sleep(0.5, 1.0)

    # Save with Ctrl+S — press Enter to dismiss any save dialog
    pyautogui.hotkey("ctrl", "s"); human_sleep(2.0, 3.0)
    pyautogui.press("enter"); human_sleep(0.5, 0.8)
    log.info(f"  ✅ Value written and saved.")
    return True


# ── Automatic rank calculation ─────────────────────────────────────────────────
def normalize_url(url: str) -> str:
    """
    Normalize a URL for domain comparison:
    - strip scheme (http:// / https://)
    - strip leading www.
    - strip trailing slash
    - lowercase
    Used so subdomains (blog.example.com, shop.example.com, www.example.com)
    all compare cleanly against the base domain.
    """
    u = url.strip().lower()
    u = re.sub(r"^https?://", "", u)
    if u.startswith("www."):
        u = u[4:]
    u = u.rstrip("/")
    # Drop path/query — keep host only for the comparison
    u = u.split("/")[0]
    return u


def calculate_rank(keyword: str, domain: str, page_num: int, urls_on_page: list[str]) -> tuple[str | None, dict]:
    """
    Automatically determines the overall Google rank from the ordered list of
    organic URLs on the current results page — no manual entry required.

    Returns (overall_rank_str, details_dict) where details_dict contains
    page, position_on_page, and matched_url for logging.
    """
    domain_clean = normalize_url(domain)
    results_per_page = len(urls_on_page) if urls_on_page else 10

    for idx, u in enumerate(urls_on_page):
        u_clean = normalize_url(u)
        # Treat subdomains as matches: exact match or ends with ".<domain>"
        if u_clean == domain_clean or u_clean.endswith("." + domain_clean):
            position_on_page = idx + 1
            overall_rank = ((page_num - 1) * results_per_page) + position_on_page
            details = {
                "page": page_num,
                "position_on_page": position_on_page,
                "overall_rank": overall_rank,
                "matched_url": u,
            }
            return str(overall_rank), details

    return None, {}


# ── Browser helpers ───────────────────────────────────────────────────────────
async def human_scroll(page, times=3):
    for _ in range(times):
        await page.mouse.wheel(0, random.randint(250, 600))
        await asyncio.sleep(random.uniform(0.5, 1.2))


async def get_page_urls(page) -> list[str]:
    """
    Extract all organic result URLs from current Google results page.
    Uses multiple strategies to catch all result types including those
    rendered without h3 tags (knowledge panels, local packs, etc).
    """
    try:
        urls = await page.evaluate("""
            () => {
                const seen = new Set();
                const out  = [];

                const skip = (href) => {
                    if (!href || !href.startsWith('http')) return true;
                    const bad = [
                        'google.com', 'google.co', 'gstatic.com',
                        'googleapis.com', 'googleadservices.com',
                        'youtube.com', 'accounts.google', 'maps.google',
                        '/search?', '/imgres?', '/url?',
                    ];
                    return bad.some(b => href.includes(b));
                };

                // Strategy 1: h3-based links (standard organic results)
                document.querySelectorAll('div#search h3').forEach(h3 => {
                    const a = h3.closest('a') || h3.querySelector('a') ||
                              (h3.parentElement && h3.parentElement.querySelector('a'));
                    if (a && !skip(a.href) && !seen.has(a.href)) {
                        seen.add(a.href);
                        out.push(a.href);
                    }
                });

                // Strategy 2: data-ved links (catches results missing h3)
                document.querySelectorAll('div#search a[data-ved]').forEach(a => {
                    if (!skip(a.href) && !seen.has(a.href) &&
                        a.closest('h3') === null) {
                        // only add if not already captured via h3
                        const hasCite = a.querySelector('cite') ||
                                        a.parentElement.querySelector('cite');
                        if (hasCite) {
                            seen.add(a.href);
                            out.push(a.href);
                        }
                    }
                });

                // Strategy 3: cite-tag parent links (URL breadcrumb = organic result)
                document.querySelectorAll('div#search cite').forEach(cite => {
                    const a = cite.closest('a');
                    if (a && !skip(a.href) && !seen.has(a.href)) {
                        seen.add(a.href);
                        out.push(a.href);
                    }
                });

                // Strategy 4: broad fallback if nothing found yet
                if (out.length === 0) {
                    document.querySelectorAll('div#search a[href]').forEach(a => {
                        if (!skip(a.href) && !seen.has(a.href)) {
                            seen.add(a.href);
                            out.push(a.href);
                        }
                    });
                }

                return out;
            }
        """)
        return urls or []
    except Exception as e:
        log.warning(f"    URL extraction error: {e}")
        return []


async def is_captcha_page(page) -> bool:
    """Detect if Google is showing a CAPTCHA or unusual traffic page."""
    try:
        title = await page.title()
        url   = page.url
        body  = await page.inner_text("body")
        signals = [
            "unusual traffic" in body.lower(),
            "not a robot" in body.lower(),
            "captcha" in body.lower(),
            "recaptcha" in url.lower(),
            "sorry/index" in url.lower(),
            "google.com/sorry" in url.lower(),
        ]
        return any(signals)
    except Exception:
        return False


async def wait_for_captcha_solve(page) -> bool:
    """
    Show a popup telling the user to solve the CAPTCHA in Chrome.
    Clicking OK immediately starts polling the page every 3 s.
    Times out after 5 minutes total.
    Returns True if CAPTCHA cleared, False if timed out.
    """
    log.warning("  ⚠️  CAPTCHA detected! Waiting for manual solve...")

    ok_event = threading.Event()

    def show_popup():
        r = tk.Tk()
        r.withdraw()
        r.attributes("-topmost", True)
        messagebox.showwarning(
            "CAPTCHA Detected",
            "Google has shown a CAPTCHA in the Chrome window.\n\n"
            "1. Switch to the Chrome window\n"
            "2. Solve the CAPTCHA\n"
            "3. Click OK here to resume"
        )
        r.destroy()
        ok_event.set()  # unblock async loop as soon as user clicks OK

    t = threading.Thread(target=show_popup, daemon=True)
    t.start()

    # Poll every 3 s for up to 5 minutes (100 x 3 s = 300 s)
    for _ in range(100):
        await asyncio.sleep(3)
        if ok_event.is_set():
            # User clicked OK — give page a moment then check
            for _ in range(10):
                if not await is_captcha_page(page):
                    log.info("  ✅ CAPTCHA solved — resuming.")
                    return True
                await asyncio.sleep(3)
            log.error("  ❌ OK clicked but CAPTCHA still showing — skipping keyword.")
            return False
        # Also check page even before OK (user may have solved without clicking OK)
        if not await is_captcha_page(page):
            log.info("  ✅ CAPTCHA cleared — resuming.")
            return True

    log.error("  ❌ CAPTCHA not solved in 5 minutes — will show the prompt again and keep waiting.")
    return False


async def check_domain_on_page(page, domain: str) -> tuple[bool, list[str]]:
    """
    Returns (found, all_urls_on_page).
    Checks URLs first (accurate), then Ctrl+F for visual highlight.
    """
    urls = await get_page_urls(page)
    domain_clean = domain.lower().replace("www.", "").strip("/")

    # Check if domain appears in any result URL
    found = any(domain_clean in u.lower().replace("www.", "") for u in urls)

    # Ctrl+F to visually highlight domain in browser (also catches URLs in snippets)
    try:
        await page.keyboard.press("Control+f")
        await asyncio.sleep(random.uniform(0.5, 0.8))
        await page.keyboard.press("Control+a")
        await asyncio.sleep(0.1)
        for ch in domain:
            await page.keyboard.type(ch, delay=random.randint(60, 140))
        await asyncio.sleep(random.uniform(0.8, 1.3))
        if not found:
            # Fallback: body text check
            found = await page.evaluate(
                "(d) => document.body.innerText.toLowerCase().includes(d.toLowerCase())",
                domain_clean,
            )
        await page.keyboard.press("Escape")
        await asyncio.sleep(random.uniform(0.3, 0.6))
    except Exception as e:
        log.warning(f"    Ctrl+F error: {e}")
        try: await page.keyboard.press("Escape")
        except: pass

    return found, urls


async def go_to_next_page(page) -> bool:
    try:
        btn = page.locator("a#pnnext, a[aria-label='Next page']")
        if await btn.count() == 0:
            log.info("    No Next button — end of results.")
            return False
        await btn.first.scroll_into_view_if_needed()
        await asyncio.sleep(random.uniform(0.5, 1.0))
        await btn.first.click()
        await asyncio.sleep(random.uniform(3.0, 5.0))
        return True
    except Exception as e:
        log.warning(f"    Next page error: {e}"); return False


async def type_in_searchbox(page, query: str):
    box = page.locator("textarea[name='q'], input[name='q']")
    await box.click(); await asyncio.sleep(random.uniform(0.4, 0.9))
    await page.keyboard.press("Control+a"); await asyncio.sleep(0.15)
    await page.keyboard.press("Delete");    await asyncio.sleep(0.2)
    for ch in query:
        await page.keyboard.type(ch, delay=random.randint(80, 220))
        if random.random() < 0.06:
            await asyncio.sleep(random.uniform(0.3, 0.8))
    await asyncio.sleep(random.uniform(0.6, 1.4))
    await page.keyboard.press("Enter")
    await asyncio.sleep(random.uniform(3.0, 5.5))


# ── Main search loop ──────────────────────────────────────────────────────────
def checkpoint_path(filepath: str) -> str:
    """Return checkpoint file path in the script folder (always reliable)."""
    from pathlib import Path
    p = Path(filepath)
    # Save in same folder as the script, named after the Excel file
    script_dir = Path(__file__).parent
    safe_name = re.sub(r'[^a-zA-Z0-9_-]', '_', p.stem)
    return str(script_dir / f"checkpoint_{safe_name}.txt")


def save_checkpoint(filepath: str, keyword_index: int):
    """Save last completed keyword index to checkpoint file."""
    try:
        with open(checkpoint_path(filepath), "w") as f:
            f.write(str(keyword_index))
    except Exception as e:
        log.warning(f"Checkpoint save failed: {e}")


def load_checkpoint(filepath: str) -> int:
    """Load last completed keyword index. Returns 0 if no checkpoint."""
    try:
        cp = checkpoint_path(filepath)
        import os
        if os.path.exists(cp):
            with open(cp, "r") as f:
                return int(f.read().strip())
    except Exception:
        pass
    return 0


def clear_checkpoint(filepath: str):
    """Delete checkpoint file after successful full run."""
    try:
        import os
        cp = checkpoint_path(filepath)
        if os.path.exists(cp):
            os.remove(cp)
    except Exception:
        pass


async def process_keywords(filepath: str, domain: str, keywords: list[dict], start_from: int = 1) -> None:
    total = len(keywords)
    log.info(f"Starting — {total} keywords | domain: {domain} | from keyword #{start_from}")

    # Use location from first keyword for initial geolocation
    first_loc  = keywords[0]["location"] if keywords else "United States"
    lat, lng   = get_coordinates(first_loc)
    log.info(f"Initial geolocation: {first_loc} → ({lat}, {lng})")

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            channel="chrome",
            headless=False,
            args=[
                "--start-maximized",
                "--disable-blink-features=AutomationControlled",
                "--no-first-run",
                "--no-default-browser-check",
            ],
        )

        # Incognito context with geolocation from Excel location column
        context = await browser.new_context(
            viewport=None,
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0.0.0 Safari/537.36"
            ),
            locale="en-US",
            timezone_id="America/Chicago",
            geolocation={"latitude": lat, "longitude": lng, "accuracy": 10},
            permissions=["geolocation"],
        )

        await context.add_init_script("""
            Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
            Object.defineProperty(navigator, 'plugins',   { get: () => [1, 2, 3] });
            Object.defineProperty(navigator, 'language',  { get: () => 'en-US' });
            Object.defineProperty(navigator, 'languages', { get: () => ['en-US', 'en'] });
        """)

        page = await context.new_page()

        # Open Google with US region forced
        await page.goto("https://www.google.com/?gl=us&hl=en&pws=0",
                        wait_until="domcontentloaded")
        await asyncio.sleep(random.uniform(1.5, 2.5))

        # Accept cookies if shown
        try:
            btn = page.locator("button:has-text('Accept all'), button:has-text('I agree')")
            if await btn.count() > 0:
                await btn.first.click()
                await asyncio.sleep(random.uniform(0.8, 1.5))
        except Exception:
            pass

        # ── Per-keyword loop ──────────────────────────────────────────
        for i, kw_data in enumerate(keywords, start=1):
            # ── Resume: skip already-completed keywords ───────────────
            if i < start_from:
                log.info(f"[{i}/{total}] Skipping (already done) — '{kw_data["keyword"]}'")
                continue

            keyword  = kw_data["keyword"]
            location = kw_data["location"]   # ← from Excel Column C
            sr_no    = kw_data["sr_no"]

            log.info(f"\n[{i}/{total}] '{keyword}' | location: '{location}'")

            row_num = get_excel_row_number(sr_no, keyword, filepath, location)
            if not row_num:
                log.error(f"  Row not found — skipping."); continue

            if i > 1:
                delay = random.uniform(12, 20) if i % 3 == 0 else random.uniform(5, 10)
                log.info(f"  Waiting {delay:.1f}s…")
                await asyncio.sleep(delay)

            # Update geolocation dynamically per keyword's location
            kw_lat, kw_lng = get_coordinates(location)
            try:
                await context.set_geolocation({"latitude": kw_lat, "longitude": kw_lng, "accuracy": 10})
                log.info(f"  Geolocation set to ({kw_lat}, {kw_lng}) for '{location}'")
            except Exception as e:
                log.warning(f"  Could not update geolocation: {e}")

            query = f"{keyword} {location}".strip()
            log.info(f"  Query: '{query}'")

            try:
                found_result = {"found": False, "page": 0, "rank": None, "all_urls": []}

                search_attempt = 0
                while True:
                    search_attempt += 1
                    if search_attempt > 1:
                        log.info(f"  🔁 Re-running search for '{keyword}' after CAPTCHA was solved (attempt {search_attempt}).")

                    await page.goto("https://www.google.com/?gl=us&hl=en&pws=0",
                                    wait_until="domcontentloaded")
                    await asyncio.sleep(random.uniform(1.2, 2.2))
                    await type_in_searchbox(page, query)
                    await human_scroll(page, random.randint(2, 4))

                    found_result = {"found": False, "page": 0, "rank": None, "all_urls": []}
                    captcha_restart = False

                    for page_num in range(1, 11):
                        log.info(f"    Checking page {page_num}…")
                        await asyncio.sleep(random.uniform(1.2, 2.5))

                        # ── CAPTCHA check ─────────────────────────────────
                        if await is_captcha_page(page):
                            solved = False
                            while not solved:
                                solved = await wait_for_captcha_solve(page)
                                if not solved:
                                    log.warning("  ⚠️  CAPTCHA still not solved — continuing to wait (this keyword will NOT be skipped).")
                            log.info(f"  ✅ CAPTCHA solved — restarting search for '{keyword}' from page 1.")
                            captcha_restart = True
                            break

                        found, urls = await check_domain_on_page(page, domain)

                        # ── Log every URL seen on this page ───────────────
                        if urls:
                            log.info(f"    URLs on page {page_num} ({len(urls)} results):")
                            for rank_pos, url in enumerate(urls, 1):
                                marker = " ◀ MATCH" if domain.lower().replace("www.","") in url.lower().replace("www.","") else ""
                                log.info(f"      {rank_pos:>2}. {url}{marker}")
                        else:
                            log.info(f"    No URLs extracted from page {page_num}.")

                        found_result["all_urls"].extend(urls)

                        if found:
                            log.info(f"    ✅ '{domain}' FOUND on page {page_num}!")
                            found_result["found"] = True
                            found_result["page"]  = page_num
                            await human_scroll(page, random.randint(2, 3))

                            rank, details = calculate_rank(keyword, domain, page_num, urls)
                            if rank:
                                log.info(
                                    "    FOUND\n"
                                    f"    Google Page: {details['page']}\n"
                                    f"    Position on Page: {details['position_on_page']}\n"
                                    f"    Overall Rank: {details['overall_rank']}\n"
                                    f"    Matched URL:\n"
                                    f"    {details['matched_url']}"
                                )
                            else:
                                log.warning("    Domain matched via Ctrl+F/body-text but not in extracted URL list — no rank calculated.")
                            found_result["rank"] = rank
                            break
                        else:
                            log.info(f"    ✗ Not found on page {page_num}.")
                            if page_num < 10:
                                await human_scroll(page, random.randint(1, 2))
                                await asyncio.sleep(random.uniform(1.0, 2.0))
                                ok = await go_to_next_page(page)
                                if not ok: break

                    if captcha_restart:
                        # CAPTCHA was solved mid-search — redo this keyword's search from scratch.
                        continue
                    break  # search completed normally (found, beyond page 10, or nav failure)

                # ── Write to Excel ────────────────────────────────────
                if found_result["found"] and found_result["rank"]:
                    success = type_rank_in_excel(found_result["rank"], row_num)
                    log.info(f"  ✅ rank={found_result['rank']} page={found_result['page']} excel={'ok' if success else 'fail'}")
                    save_checkpoint(filepath, i)
                elif found_result["found"] and not found_result["rank"]:
                    log.warning("  Found but no rank entered — skipped.")
                else:
                    success = type_rank_in_excel("Beyond Top 100", row_num)
                    log.info(f"  ❌ Beyond Top 100 | excel={'ok' if success else 'fail'}")
                    save_checkpoint(filepath, i)

            except PlaywrightTimeout as e:
                log.error(f"  Timeout: {e}")
            except Exception as e:
                err_msg = str(e)
                log.error(f"  ❌ Error: {err_msg}", exc_info=True)
                # If browser/page was closed unexpectedly, stop the run gracefully
                if "closed" in err_msg.lower() or "target" in err_msg.lower():
                    log.error("  Browser or page closed unexpectedly — stopping run.")
                    save_checkpoint(filepath, i - 1)
                    break

        await asyncio.sleep(2)
        await browser.close()

    log.info("\n🎉 All done!")
    messagebox.showinfo("Complete",
        f"All {total} keywords processed.\nLog: {log_file}")


# ── Startup dialogs ───────────────────────────────────────────────────────────
def pick_file():
    root = tk.Tk(); root.withdraw(); root.attributes("-topmost", True)
    fp = filedialog.askopenfilename(
        title="Select the Excel Workbook (open in WPS Office or Excel)",
        filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
    root.destroy(); return fp or None

def ask_domain():
    root = tk.Tk(); root.withdraw(); root.attributes("-topmost", True)
    d = simpledialog.askstring("Customer Domain",
        "Enter the customer domain:\n\nExample: kzanderjewelry.com")
    root.destroy()
    return d.strip().lower() if d else None

def main():
    print("=" * 60)
    print("  SEO Rank Checker v5 — WPS Office & Excel | Location-Aware")
    print("=" * 60)

    filepath = pick_file()
    if not filepath: sys.exit(0)

    domain = ask_domain()
    if not domain: sys.exit(0)
    domain = domain.replace("https://","").replace("http://","").replace("www.","").strip("/")
    log.info(f"Domain: {domain} | File: {filepath}")

    try:
        keywords = load_keywords(filepath)
    except Exception as e:
        messagebox.showerror("Error", f"Could not read Excel:\n{e}"); sys.exit(1)

    if not keywords:
        messagebox.showwarning("No Data", "No keywords found."); sys.exit(0)

    log.info(f"Loaded {len(keywords)} keywords.")

    excel_win = find_excel_window()
    if not excel_win:
        if not messagebox.askyesno("WPS Not Found",
            "No WPS or Excel window detected.\nOpen your workbook first.\n\nContinue anyway?"):
            sys.exit(0)
    else:
        log.info(f"Spreadsheet window: '{excel_win.title}'")

    # ── Ask where to start ───────────────────────────────────────────────
    last_done = load_checkpoint(filepath)
    suggested = max(1, last_done + 1) if last_done > 0 else 1
    progress_text = f"Last saved progress: keyword #{last_done}" if last_done > 0 else "No saved progress found"

    root = tk.Tk(); root.withdraw()
    answer = simpledialog.askinteger(
        "Start From Which Keyword?",
        f"Total keywords loaded: {len(keywords)}\n"
        f"{progress_text}\n\n"
        f"Enter keyword number to start from:\n"
        f"(Enter 1 to start from the beginning)",
        initialvalue=suggested,
        minvalue=1,
        maxvalue=len(keywords)
    )
    root.destroy()

    if answer is None:
        log.info("Cancelled by user.")
        sys.exit(0)

    start_from = int(answer)
    log.info(f"Starting from keyword #{start_from}")
    if start_from == 1:
        clear_checkpoint(filepath)

    asyncio.run(process_keywords(filepath, domain, keywords, start_from))
    clear_checkpoint(filepath)
    log.info("✅ All keywords done! Checkpoint cleared.")

    # ── Offer to run recheck on Beyond Top 100 rows ──────────────────────
    _offer_recheck(filepath, domain)

def _offer_recheck(filepath: str, domain: str):
    """After main run, count Beyond Top 100 rows and offer to recheck them."""
    try:
        import openpyxl as _xl
        wb = _xl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        beyond_rows = []
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            padded = (list(row) + [None]*5)[:5]
            keyword = str(padded[1]).strip() if padded[1] else ""
            rank_val = str(padded[4]).strip() if padded[4] else ""
            if rank_val.lower() == "beyond top 100" and keyword:
                beyond_rows.append(idx)
        wb.close()
    except Exception as e:
        log.warning(f"Could not count Beyond Top 100 rows: {e}")
        return

    if not beyond_rows:
        log.info("No 'Beyond Top 100' rows found — recheck not needed.")
        return

    count = len(beyond_rows)
    root = tk.Tk(); root.withdraw(); root.attributes("-topmost", True)
    run_recheck = messagebox.askyesno(
        "Run Recheck?",
        f"{count} keyword(s) were marked 'Beyond Top 100'.\n\n"
        f"Would you like to run the recheck now to search pages 11–20 for these keywords?"
    )
    root.destroy()

    if not run_recheck:
        log.info("Recheck skipped by user.")
        return

    # Run recheck_beyond inline — import and call directly
    log.info(f"Starting recheck on {count} Beyond Top 100 keywords...")
    try:
        import importlib.util, os
        # Look for recheck_beyond.py next to this script
        script_dir = Path(__file__).parent
        recheck_path = script_dir / "recheck_beyond.py"
        if not recheck_path.exists():
            messagebox.showerror("Not Found",
                f"recheck_beyond.py not found at:\n{recheck_path}\n\n"
                "Run it manually from the scripts folder.")
            return
        spec = importlib.util.spec_from_file_location("recheck_beyond", recheck_path)
        rb = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(rb)
        # load the beyond rows using recheck_beyond's own loader
        rows = rb.load_beyond_rows(filepath, domain)
        if rows:
            asyncio.run(rb.recheck_keywords(filepath, domain, rows))
            log.info("✅ Recheck complete.")
        else:
            log.info("Recheck found no matching rows.")
    except Exception as e:
        log.error(f"Recheck failed: {e}", exc_info=True)
        messagebox.showerror("Recheck Error", f"Could not run recheck:\n{e}")

if __name__ == "__main__":
    main()
