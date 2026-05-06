"""
=================================================================
  Price Scraper  —  mokivezi.lt / ermitazas.lt / depo-diy.lt
=================================================================

USAGE (just this, nothing else):
  python scrape_prices.py

INPUT:   input.xlsx  — URLs in column A, Sheet1
OUTPUT:  output.xlsx — col B = PRICE, col C = CARD/DISCOUNT PRICE

The script installs ALL dependencies automatically on first run.
=================================================================
"""

import subprocess, sys, os

# ── Step 1: pip packages ──────────────────────────────────────────
PIP_PACKAGES = ["requests", "beautifulsoup4", "openpyxl", "playwright"]

for pkg in PIP_PACKAGES:
    import_name = "bs4" if pkg == "beautifulsoup4" else pkg
    try:
        __import__(import_name)
    except ImportError:
        print(f"[setup] Installing {pkg}...")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", pkg, "-q"],
            stdout=subprocess.DEVNULL
        )

# ── Step 2: Playwright browsers + system libs ────────────────────
def ensure_playwright():
    # Try launching; if it fails, install system deps then retry
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            b.close()
        return  # all good
    except Exception:
        pass

    print("[setup] Installing Playwright browser + system libraries (one-time, ~2 min)...")

    # Install chromium via playwright
    subprocess.call(
        [sys.executable, "-m", "playwright", "install", "chromium"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
    )

    # Install system libs via playwright's own helper
    subprocess.call(
        [sys.executable, "-m", "playwright", "install-deps", "chromium"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
    )

    # If still broken (Replit Nix env), install Nix packages
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            b.close()
        return
    except Exception:
        pass

    print("[setup] Trying Nix system libraries...")
    NIX_PKGS = [
        "nss", "nspr", "atk", "at-spi2-atk", "cups", "dbus", "glib",
        "expat", "libxkbcommon", "libgbm", "libdrm", "pango", "cairo",
        "alsa-lib", "xorg.libxcb", "xorg.libX11", "xorg.libXcomposite",
        "xorg.libXdamage", "xorg.libXext", "xorg.libXfixes",
        "xorg.libXrandr", "xorg.libXau", "xorg.libXdmcp",
    ]
    for pkg in NIX_PKGS:
        subprocess.call(
            ["nix-env", "-iA", f"nixpkgs.{pkg}"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )

    # Final check
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            b.close()
        print("[setup] Browser ready.\n")
    except Exception as e:
        print(f"[setup] WARNING: headless browser still not working: {e}")
        print("[setup] ermitazas/depo URLs will be skipped. mokivezi will still work.\n")

ensure_playwright()

# ── imports (all packages now installed) ─────────────────────────
import re, shutil
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

# ── config ────────────────────────────────────────────────────────
INPUT_FILE  = "input.xlsx"
OUTPUT_FILE = "output.xlsx"
SHEET_NAME  = "Sheet1"

MOKIVEZI_WORKERS   = 10   # parallel threads for mokivezi (fast, no browser)
PLAYWRIGHT_WORKERS = 4    # parallel browser instances for ermitazas/depo

HTTP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/124.0 Safari/537.36"
    ),
    "Accept-Language": "lt-LT,lt;q=0.9,en;q=0.8",
}

# ── site detection ────────────────────────────────────────────────
def detect_site(url):
    u = url.lower()
    if "mokivezi.lt"  in u: return "mokivezi"
    if "ermitazas.lt" in u: return "ermitazas"
    if "depo"         in u: return "depo"
    return "unknown"

# ── mokivezi (requests + bs4) ─────────────────────────────────────
def fetch_mokivezi(url):
    try:
        r = requests.get(url, headers=HTTP_HEADERS, timeout=15)
        r.raise_for_status()
        text = BeautifulSoup(r.text, "html.parser").get_text(separator="\n")

        # prices rendered as "6\n59\n\n€ / vnt."
        matches = re.findall(r'(\d{1,4})\s*\n\s*(\d{2})\s*\n\s*€\s*/\s*vnt', text)
        prices  = [float(f"{a}.{b}") for a, b in matches]

        if not prices:
            return (None, None)

        unique = sorted(set(prices))
        if len(unique) >= 2:
            return (unique[1], unique[0])   # (regular, card/lower)
        return (unique[0], None)

    except requests.HTTPError as e:
        return (f"HTTP {e.response.status_code}", None)
    except Exception as e:
        return (f"ERR:{type(e).__name__}", None)

# ── playwright helpers ────────────────────────────────────────────
def _prices_from_text(text):
    found = re.findall(r'(\d{1,5}[,\.]\d{2})\s*€', text)
    vals  = []
    for p in found:
        try:
            v = float(p.replace(",", "."))
            if v > 0.09:
                vals.append(round(v, 2))
        except ValueError:
            pass
    return sorted(set(vals))

def _jsonld_price(page):
    for tag in page.query_selector_all("script[type='application/ld+json']"):
        try:
            content = tag.inner_text()
            m = re.search(r'"price"\s*:\s*"?([\d.]+)"?', content)
            if m:
                return float(m.group(1))
        except Exception:
            pass
    return None

def fetch_playwright(url, site):
    try:
        from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
    except ImportError:
        return ("ERR:playwright_missing", None)

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page    = browser.new_page()
            page.set_extra_http_headers({"Accept-Language": "lt-LT,lt;q=0.9"})

            try:
                page.goto(url, timeout=30000, wait_until="domcontentloaded")
            except PWTimeout:
                browser.close()
                return ("ERR:timeout", None)

            regular  = None
            discount = None

            if site == "ermitazas":
                try:
                    page.wait_for_selector(
                        "[class*='price'],[class*='Price']", timeout=10000
                    )
                except PWTimeout:
                    pass

                jld    = _jsonld_price(page)
                prices = _prices_from_text(page.inner_text("body"))
                # filter out typical delivery prices (≤3.99) when bigger prices exist
                product = [p for p in prices if p > 3.99] or prices

                if jld and jld in product:
                    regular  = jld
                    lower    = [p for p in product if p < jld]
                    discount = lower[0] if lower else None
                elif len(product) >= 2:
                    regular, discount = product[-1], product[0]
                elif len(product) == 1:
                    regular = product[0]

            elif site == "depo":
                try:
                    page.wait_for_load_state("networkidle", timeout=15000)
                except PWTimeout:
                    pass

                jld    = _jsonld_price(page)
                prices = _prices_from_text(page.inner_text("body"))
                product = [p for p in prices if p > 0.5]

                if jld:
                    regular  = jld
                    lower    = [p for p in product if p < jld]
                    discount = lower[0] if lower else None
                elif len(product) >= 2:
                    regular, discount = product[-1], product[0]
                elif len(product) == 1:
                    regular = product[0]

            browser.close()
            return (regular, discount)

    except Exception as e:
        return (f"ERR:{type(e).__name__}", None)

# ── spreadsheet helpers ───────────────────────────────────────────
def extract_urls(ws):
    result = []
    for row in ws.iter_rows(min_col=1, max_col=1, values_only=False):
        cell = row[0]
        val  = str(cell.value).strip() if cell.value not in (None, 0) else ""
        if val.lower().startswith("http"):
            result.append((cell.row, val))
    return result

# ── main ──────────────────────────────────────────────────────────
def main():
    if not os.path.exists(INPUT_FILE):
        sys.exit(
            f"\nERROR: '{INPUT_FILE}' not found.\n"
            "Rename your spreadsheet to input.xlsx and place it here.\n"
        )

    shutil.copy2(INPUT_FILE, OUTPUT_FILE)
    wb = load_workbook(OUTPUT_FILE)

    if SHEET_NAME not in wb.sheetnames:
        sys.exit(
            f"\nERROR: Sheet '{SHEET_NAME}' not found.\n"
            f"Available: {wb.sheetnames}\n"
            "Rename your sheet tab to 'Sheet1' or edit SHEET_NAME in this script.\n"
        )

    ws = wb[SHEET_NAME]
    ws.cell(row=1, column=2).value = "PRICE"
    ws.cell(row=1, column=3).value = "CARD / DISCOUNT PRICE"

    all_urls = extract_urls(ws)
    if not all_urls:
        sys.exit("\nERROR: No URLs found in column A.\n")

    print(f"Found {len(all_urls)} URLs.\n")

    mokivezi_jobs = [(r, u) for r, u in all_urls if detect_site(u) == "mokivezi"]
    pw_jobs       = [(r, u) for r, u in all_urls if detect_site(u) in ("ermitazas", "depo")]
    unknown_jobs  = [(r, u) for r, u in all_urls if detect_site(u) == "unknown"]

    results = {}

    # mokivezi — parallel requests
    if mokivezi_jobs:
        print(f"── mokivezi.lt  ({len(mokivezi_jobs)} URLs, parallel) ───────────────")
        with ThreadPoolExecutor(max_workers=MOKIVEZI_WORKERS) as ex:
            future_map = {ex.submit(fetch_mokivezi, url): (row, url)
                          for row, url in mokivezi_jobs}
            done = 0
            for future in as_completed(future_map):
                row, url = future_map[future]
                reg, card = future.result()
                results[row] = (reg, card)
                done += 1
                slug = url.split("/")[-1][:55]
                print(f"  [{done:>3}/{len(mokivezi_jobs)}]  {str(reg):<10}  card={card}  {slug}")

    # ermitazas + depo — parallel playwright
    if pw_jobs:
        print(f"\n── ermitazas / depo  ({len(pw_jobs)} URLs, {PLAYWRIGHT_WORKERS} parallel browsers) ──")
        with ThreadPoolExecutor(max_workers=PLAYWRIGHT_WORKERS) as ex:
            future_map = {
                ex.submit(fetch_playwright, url, detect_site(url)): (row, url)
                for row, url in pw_jobs
            }
            done = 0
            for future in as_completed(future_map):
                row, url = future_map[future]
                reg, card = future.result()
                results[row] = (reg, card)
                done += 1
                slug = url.split("/")[-1][:55]
                site = detect_site(url)
                print(f"  [{done:>3}/{len(pw_jobs)}]  {site:<10}  {str(reg):<10}  card={card}  {slug}")

    # unknown
    for row, url in unknown_jobs:
        results[row] = ("ERR:unknown_site", None)
        print(f"  SKIP (unknown site): {url}")

    # write to sheet
    for row, (reg, card) in results.items():
        ws.cell(row=row, column=2).value = reg
        ws.cell(row=row, column=3).value = card

    wb.save(OUTPUT_FILE)

    found     = sum(1 for r, _ in results.values() if isinstance(r, float))
    discounts = sum(1 for _, c in results.values() if isinstance(c, float))
    nas       = sum(1 for r, _ in results.values() if r is None)
    errs      = sum(1 for r, _ in results.values() if isinstance(r, str))

    print(f"""
{'='*52}
  Done!  →  {OUTPUT_FILE}
{'='*52}
  Prices found      : {found}
  Discounts found   : {discounts}
  No price (N/A)    : {nas}
  Errors            : {errs}
{'='*52}
""")

if __name__ == "__main__":
    main()
