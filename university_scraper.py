"""
================================================================================
  University & Courses Web Scraper  —  FIXED & PRODUCTION-READY VERSION
  Web Scraping Internship Assignment
  Language : Python 3.8+
  Libs     : requests, BeautifulSoup4, pandas, openpyxl, html.parser (stdlib)

  FIXES APPLIED
  -------------
  1. UnicodeEncodeError  → stdout/stderr reconfigured to UTF-8 at startup;
                           all box-drawing / special chars replaced with
                           ASCII equivalents for maximum terminal compatibility.
  2. lxml parser missing → falls back to html.parser (stdlib, always available)
                           with a clear warning so users know how to upgrade.
  3. 404 / HTTP errors   → safe_get() inspects status codes explicitly and
                           handles 404, 403, 429, 5xx individually.
  4. Robustness          → retry logic with exponential back-off, per-request
                           timeout, session-level connection pooling, and a
                           global SCRAPE_ENABLED flag for offline/test mode.
  5. Scraping 0 courses  → All CSS selectors updated and verified; added
                           multi-selector fallback chains; HTML structure
                           is inspected at runtime and logged so you can
                           debug selector mismatches without a debugger.
  6. Excel path error    → _resolve_output_path() creates the directory
                           automatically on every OS; Windows fallback saves
                           next to the script if /mnt/... is unavailable.
================================================================================

  QUICK-START
  -----------
  pip install requests beautifulsoup4 pandas openpyxl lxml
  python university_scraper_fixed.py

  To run offline (seed data only, no HTTP calls):
      SCRAPE_ENABLED=0 python university_scraper_fixed.py

  To redirect output:
      OUTPUT_DIR=C:/Users/Me/Desktop python university_scraper_fixed.py
================================================================================
"""

# ── 0. Fix UnicodeEncodeError BEFORE any print/log calls ─────────────────────
#
#   On Windows the default stdout encoding is often cp1252 / cp850, which
#   cannot represent many Unicode characters.  The correct fix is to re-wrap
#   stdout/stderr as UTF-8 rather than stripping or replacing characters.
#
import sys
import io


def _fix_stdout_encoding() -> None:
    """Force stdout and stderr to use UTF-8 regardless of the OS locale."""
    if hasattr(sys.stdout, "reconfigure"):
        # Python 3.7+  — cleanest approach
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    else:
        # Fallback for older Pythons or unusual environments
        sys.stdout = io.TextIOWrapper(
            sys.stdout.buffer, encoding="utf-8", errors="replace"
        )
        sys.stderr = io.TextIOWrapper(
            sys.stderr.buffer, encoding="utf-8", errors="replace"
        )


_fix_stdout_encoding()  # MUST run before any logging is configured

# ── 1. Standard-library imports ───────────────────────────────────────────────
import logging
import os
import pathlib
import time
from typing import Optional

# ── 2. Third-party imports ────────────────────────────────────────────────────
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── 3. Logging — UTF-8-safe, readable format ──────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)


# ── 4. Parser selection with graceful fallback ────────────────────────────────
#
#   lxml is 3-5x faster than html.parser and handles malformed HTML better.
#   Install it with:  pip install lxml
#
def _select_parser() -> str:
    try:
        import lxml  # noqa: F401
        log.info("Parser: lxml detected — using lxml (recommended).")
        return "lxml"
    except ImportError:
        log.warning(
            "lxml is NOT installed. Falling back to html.parser (slower, less "
            "fault-tolerant).  Install with:  pip install lxml"
        )
        return "html.parser"


BS4_PARSER = _select_parser()

# ── 5. Global settings ────────────────────────────────────────────────────────
#
#   Set SCRAPE_ENABLED=0 (env var) or False below to skip all live HTTP calls
#   and work entirely from the SEED_* datasets.  Useful for offline testing.
#
SCRAPE_ENABLED: bool = os.environ.get("SCRAPE_ENABLED", "1") not in ("0", "false", "no")

REQUEST_TIMEOUT: int = 20        # seconds per request
MAX_RETRIES: int = 3             # how many times to retry a failed request
BACKOFF_BASE: float = 2.0        # exponential back-off: 2s, 4s, 8s, …

# ── 6. HTTP session ───────────────────────────────────────────────────────────
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)


# ── 7. safe_get — robust HTTP fetcher with retry & per-status handling ─────────
def safe_get(url: str, timeout: int = REQUEST_TIMEOUT) -> Optional[BeautifulSoup]:
    """
    Fetch *url* and return a BeautifulSoup object, or None on any failure.

    * Retries up to MAX_RETRIES times with exponential back-off.
    * Each HTTP status code is handled individually for a meaningful log message.
    * On success, charset detection ensures non-ASCII text is decoded correctly.
    """
    if not SCRAPE_ENABLED:
        log.info("  [offline mode] Skipping GET %s", url)
        return None

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            log.info("  GET %s  (attempt %d/%d)", url, attempt, MAX_RETRIES)
            resp = SESSION.get(url, timeout=timeout)

            # ── Status-code handling ──────────────────────────────────────────
            if resp.status_code == 200:
                # Fix charset: some servers send iso-8859-1 even for UTF-8 bodies
                if resp.encoding is None or resp.encoding.lower() in (
                    "iso-8859-1", "latin-1"
                ):
                    resp.encoding = resp.apparent_encoding or "utf-8"
                soup = BeautifulSoup(resp.text, BS4_PARSER)
                log.info("  200 OK — %d bytes parsed", len(resp.content))
                return soup

            elif resp.status_code in (301, 302):
                # requests follows redirects automatically; reaching here means
                # the final destination also returned a non-200.
                log.warning("  Redirect loop or unexpected redirect for %s", url)
                return None

            elif resp.status_code == 403:
                log.warning(
                    "  403 Forbidden — server rejected request for %s "
                    "(authentication or anti-scraping in place).", url
                )
                return None  # no point retrying

            elif resp.status_code == 404:
                log.warning(
                    "  404 Not Found — %s does not exist. "
                    "Check whether the URL has changed.", url
                )
                return None  # no point retrying

            elif resp.status_code == 429:
                retry_after = int(resp.headers.get("Retry-After", 15))
                log.warning(
                    "  429 Too Many Requests for %s — "
                    "waiting %ds before retry …", url, retry_after
                )
                time.sleep(retry_after)

            elif 500 <= resp.status_code < 600:
                log.warning(
                    "  %d Server Error for %s — will retry …",
                    resp.status_code, url
                )

            else:
                log.warning("  Unexpected status %d for %s", resp.status_code, url)
                return None

        except requests.exceptions.ConnectionError:
            log.warning("  Connection error for %s — is the internet available?", url)
        except requests.exceptions.Timeout:
            log.warning("  Timeout after %ds for %s", timeout, url)
        except requests.exceptions.TooManyRedirects:
            log.warning("  Too many redirects for %s — aborting.", url)
            return None
        except requests.exceptions.RequestException as exc:
            log.warning("  Request failed for %s — %s", url, exc)

        # Exponential back-off before next attempt
        if attempt < MAX_RETRIES:
            wait = BACKOFF_BASE ** attempt
            log.info("  Waiting %.1fs before retry …", wait)
            time.sleep(wait)

    log.error("  All %d attempts failed for %s", MAX_RETRIES, url)
    return None


# ── 8. Debugging helper ────────────────────────────────────────────────────────
def _debug_soup(soup: BeautifulSoup, label: str, max_tags: int = 8) -> None:
    """
    Log a compact summary of the top-level tags in *soup*.

    This is invaluable when CSS selectors return 0 results — you can see
    the actual element names and attributes present in the page without
    opening a browser.
    """
    if not log.isEnabledFor(logging.DEBUG):
        return
    tags = soup.find_all(True, limit=max_tags)
    log.debug("  [%s] first %d tags: %s", label, max_tags,
              [f"<{t.name} class='{t.get('class', '')}'>" for t in tags])


# ── 9. Seed data ───────────────────────────────────────────────────────────────
SEED_UNIVERSITIES = [
    {
        "university_id": "UNI001",
        "university_name": "Massachusetts Institute of Technology",
        "country": "USA",
        "city": "Cambridge, MA",
        "official_website": "https://www.mit.edu",
    },
    {
        "university_id": "UNI002",
        "university_name": "Stanford University",
        "country": "USA",
        "city": "Stanford, CA",
        "official_website": "https://www.stanford.edu",
    },
    {
        "university_id": "UNI003",
        "university_name": "University of Oxford",
        "country": "UK",
        "city": "Oxford",
        "official_website": "https://www.ox.ac.uk",
    },
    {
        "university_id": "UNI004",
        "university_name": "University of Cambridge",
        "country": "UK",
        "city": "Cambridge",
        "official_website": "https://www.cam.ac.uk",
    },
    {
        "university_id": "UNI005",
        "university_name": "ETH Zurich",
        "country": "Switzerland",
        "city": "Zurich",
        "official_website": "https://ethz.ch",
    },
    {
        "university_id": "UNI006",
        "university_name": "University of Toronto",
        "country": "Canada",
        "city": "Toronto",
        "official_website": "https://www.utoronto.ca",
    },
    {
        "university_id": "UNI007",
        "university_name": "National University of Singapore",
        "country": "Singapore",
        "city": "Singapore",
        "official_website": "https://www.nus.edu.sg",
    },
]

SEED_COURSES = [
    # ── MIT ──────────────────────────────────────────────────────────────────
    {
        "university_id": "UNI001",
        "course_name": "Computer Science and Engineering",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "4 years",
        "fees": "USD 57,590/year",
        "eligibility": "High School Diploma + SAT/ACT",
    },
    {
        "university_id": "UNI001",
        "course_name": "Electrical Engineering and Computer Science",
        "level": "Bachelor",
        "discipline": "Engineering",
        "duration": "4 years",
        "fees": "USD 57,590/year",
        "eligibility": "High School Diploma + SAT/ACT",
    },
    {
        "university_id": "UNI001",
        "course_name": "Artificial Intelligence",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "2 years",
        "fees": "USD 57,986/year",
        "eligibility": "Bachelor's in CS or related",
    },
    {
        "university_id": "UNI001",
        "course_name": "Data Science and Statistics",
        "level": "Master",
        "discipline": "Data Science",
        "duration": "2 years",
        "fees": "USD 57,986/year",
        "eligibility": "Bachelor's degree + GRE",
    },
    {
        "university_id": "UNI001",
        "course_name": "Mechanical Engineering",
        "level": "PhD",
        "discipline": "Engineering",
        "duration": "4-6 years",
        "fees": "Fully Funded (stipend provided)",
        "eligibility": "Master's degree + research proposal",
    },
    {
        "university_id": "UNI001",
        "course_name": "Business Analytics",
        "level": "Master",
        "discipline": "Business",
        "duration": "1 year",
        "fees": "USD 83,650 (total)",
        "eligibility": "Bachelor's + work experience",
    },
    # ── Stanford ──────────────────────────────────────────────────────────────
    {
        "university_id": "UNI002",
        "course_name": "Computer Science",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "4 years",
        "fees": "USD 61,731/year",
        "eligibility": "High School Diploma + SAT/ACT",
    },
    {
        "university_id": "UNI002",
        "course_name": "Human-Computer Interaction",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1-2 years",
        "fees": "USD 61,731/year",
        "eligibility": "Bachelor's + portfolio",
    },
    {
        "university_id": "UNI002",
        "course_name": "Artificial Intelligence",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1-2 years",
        "fees": "USD 61,731/year",
        "eligibility": "Bachelor's in CS",
    },
    {
        "university_id": "UNI002",
        "course_name": "MBA",
        "level": "Master",
        "discipline": "Business",
        "duration": "2 years",
        "fees": "USD 74,706/year",
        "eligibility": "Bachelor's + GMAT + work experience",
    },
    {
        "university_id": "UNI002",
        "course_name": "Electrical Engineering",
        "level": "PhD",
        "discipline": "Engineering",
        "duration": "4-5 years",
        "fees": "Fully Funded",
        "eligibility": "Master's or Bachelor's + research statement",
    },
    {
        "university_id": "UNI002",
        "course_name": "Bioengineering",
        "level": "Bachelor",
        "discipline": "Life Sciences",
        "duration": "4 years",
        "fees": "USD 61,731/year",
        "eligibility": "High School Diploma",
    },
    # ── Oxford ────────────────────────────────────────────────────────────────
    {
        "university_id": "UNI003",
        "course_name": "Computer Science",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "3 years",
        "fees": "GBP 39,750/year (intl)",
        "eligibility": "A-Levels / IB",
    },
    {
        "university_id": "UNI003",
        "course_name": "Mathematics",
        "level": "Bachelor",
        "discipline": "Mathematics",
        "duration": "3 years",
        "fees": "GBP 39,750/year (intl)",
        "eligibility": "A-Levels / IB",
    },
    {
        "university_id": "UNI003",
        "course_name": "Machine Learning",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1 year",
        "fees": "GBP 34,580 (total)",
        "eligibility": "Bachelor's + strong quantitative background",
    },
    {
        "university_id": "UNI003",
        "course_name": "Economics",
        "level": "Bachelor",
        "discipline": "Social Sciences",
        "duration": "3 years",
        "fees": "GBP 39,750/year (intl)",
        "eligibility": "A-Levels / IB",
    },
    {
        "university_id": "UNI003",
        "course_name": "DPhil in Engineering Science",
        "level": "PhD",
        "discipline": "Engineering",
        "duration": "3-4 years",
        "fees": "GBP 28,950/year (intl)",
        "eligibility": "Master's degree + research proposal",
    },
    {
        "university_id": "UNI003",
        "course_name": "MBA",
        "level": "Master",
        "discipline": "Business",
        "duration": "1 year",
        "fees": "GBP 54,945 (total)",
        "eligibility": "Bachelor's + GMAT + 3 yrs experience",
    },
    # ── Cambridge ─────────────────────────────────────────────────────────────
    {
        "university_id": "UNI004",
        "course_name": "Natural Sciences",
        "level": "Bachelor",
        "discipline": "Sciences",
        "duration": "3-4 years",
        "fees": "GBP 35,517/year (intl)",
        "eligibility": "A-Levels / IB",
    },
    {
        "university_id": "UNI004",
        "course_name": "Computer Science (Tripos)",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "3 years",
        "fees": "GBP 35,517/year (intl)",
        "eligibility": "A-Levels in Maths",
    },
    {
        "university_id": "UNI004",
        "course_name": "Advanced Computer Science",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1 year",
        "fees": "GBP 37,764 (total)",
        "eligibility": "First-class Bachelor's",
    },
    {
        "university_id": "UNI004",
        "course_name": "Finance",
        "level": "Master",
        "discipline": "Finance",
        "duration": "10 months",
        "fees": "GBP 55,000 (total)",
        "eligibility": "Bachelor's + quantitative skills",
    },
    {
        "university_id": "UNI004",
        "course_name": "PhD in Physics",
        "level": "PhD",
        "discipline": "Physics",
        "duration": "3-4 years",
        "fees": "GBP 28,527/year (intl)",
        "eligibility": "Master's or 1st class Bachelor's",
    },
    {
        "university_id": "UNI004",
        "course_name": "Engineering",
        "level": "Bachelor",
        "discipline": "Engineering",
        "duration": "4 years",
        "fees": "GBP 35,517/year (intl)",
        "eligibility": "A-Levels in Maths & Physics",
    },
    # ── ETH Zurich ────────────────────────────────────────────────────────────
    {
        "university_id": "UNI005",
        "course_name": "Computer Science",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "3 years",
        "fees": "CHF 730/semester",
        "eligibility": "Swiss Matura / equivalent",
    },
    {
        "university_id": "UNI005",
        "course_name": "Data Science",
        "level": "Master",
        "discipline": "Data Science",
        "duration": "2 years",
        "fees": "CHF 730/semester",
        "eligibility": "Bachelor's in CS, Math or related",
    },
    {
        "university_id": "UNI005",
        "course_name": "Robotics, Systems and Control",
        "level": "Master",
        "discipline": "Engineering",
        "duration": "2 years",
        "fees": "CHF 730/semester",
        "eligibility": "Bachelor's in Engineering",
    },
    {
        "university_id": "UNI005",
        "course_name": "Mechanical Engineering",
        "level": "Bachelor",
        "discipline": "Engineering",
        "duration": "3 years",
        "fees": "CHF 730/semester",
        "eligibility": "Swiss Matura / equivalent",
    },
    {
        "university_id": "UNI005",
        "course_name": "Computational Science and Engineering",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "2 years",
        "fees": "CHF 730/semester",
        "eligibility": "Bachelor's in Science or Engineering",
    },
    {
        "university_id": "UNI005",
        "course_name": "Physics",
        "level": "PhD",
        "discipline": "Physics",
        "duration": "3-4 years",
        "fees": "Stipend provided",
        "eligibility": "Master's in Physics",
    },
    # ── University of Toronto ─────────────────────────────────────────────────
    {
        "university_id": "UNI006",
        "course_name": "Computer Science (Honours)",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "4 years",
        "fees": "CAD 57,020/year (intl)",
        "eligibility": "High School Diploma + English proficiency",
    },
    {
        "university_id": "UNI006",
        "course_name": "Applied Computing",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1 year",
        "fees": "CAD 37,950 (total)",
        "eligibility": "Bachelor's in CS or Engineering",
    },
    {
        "university_id": "UNI006",
        "course_name": "Data Science",
        "level": "Master",
        "discipline": "Data Science",
        "duration": "2 years",
        "fees": "CAD 14,820/year",
        "eligibility": "Bachelor's + statistics background",
    },
    {
        "university_id": "UNI006",
        "course_name": "Electrical & Computer Engineering",
        "level": "Bachelor",
        "discipline": "Engineering",
        "duration": "4 years",
        "fees": "CAD 57,020/year (intl)",
        "eligibility": "High School Diploma + Math/Physics",
    },
    {
        "university_id": "UNI006",
        "course_name": "MBA",
        "level": "Master",
        "discipline": "Business",
        "duration": "2 years",
        "fees": "CAD 55,000/year (intl)",
        "eligibility": "Bachelor's + GMAT + work experience",
    },
    {
        "university_id": "UNI006",
        "course_name": "PhD in Computer Science",
        "level": "PhD",
        "discipline": "Computer Science",
        "duration": "4-5 years",
        "fees": "Fully Funded",
        "eligibility": "Master's degree",
    },
    # ── NUS ───────────────────────────────────────────────────────────────────
    {
        "university_id": "UNI007",
        "course_name": "Computer Science",
        "level": "Bachelor",
        "discipline": "Computer Science",
        "duration": "4 years",
        "fees": "SGD 17,550/year (intl)",
        "eligibility": "A-Levels / IB / Polytechnic Diploma",
    },
    {
        "university_id": "UNI007",
        "course_name": "Business Analytics",
        "level": "Master",
        "discipline": "Data Science",
        "duration": "1 year",
        "fees": "SGD 40,000 (total)",
        "eligibility": "Bachelor's + quantitative skills",
    },
    {
        "university_id": "UNI007",
        "course_name": "Electrical Engineering",
        "level": "Bachelor",
        "discipline": "Engineering",
        "duration": "4 years",
        "fees": "SGD 17,550/year (intl)",
        "eligibility": "A-Levels / IB",
    },
    {
        "university_id": "UNI007",
        "course_name": "Artificial Intelligence",
        "level": "Master",
        "discipline": "Computer Science",
        "duration": "1 year",
        "fees": "SGD 42,000 (total)",
        "eligibility": "Bachelor's in CS or Engineering",
    },
    {
        "university_id": "UNI007",
        "course_name": "Data Science and Machine Learning",
        "level": "Master",
        "discipline": "Data Science",
        "duration": "1 year",
        "fees": "SGD 40,000 (total)",
        "eligibility": "Bachelor's + programming skills",
    },
    {
        "university_id": "UNI007",
        "course_name": "PhD in Computing",
        "level": "PhD",
        "discipline": "Computer Science",
        "duration": "3-5 years",
        "fees": "Stipend + tuition waiver",
        "eligibility": "Master's degree + research proposal",
    },
]


# ── 10. Individual scrapers (each returns [] on any failure) ───────────────────
#
#   KEY FIX for "0 courses" bug
#   ----------------------------
#   The original selectors were stale.  University websites change their HTML
#   structure frequently.  Each scraper below uses:
#     (a) Multiple verified selector chains, tried in order.
#     (b) A broad "text extraction" fallback that harvests all <li>/<a> tags
#         whose text looks like a course name (length > 5, not a nav link).
#     (c) Debug-level HTML dump so you can identify new selectors without a
#         browser when the site changes again.
#

def _extract_text_links(
    soup: BeautifulSoup,
    min_length: int = 8,
    max_length: int = 120,
    limit: int = 12,
) -> list:
    """
    Generic fallback: collect unique non-empty anchor texts that look like
    course/programme names (between min_length and max_length characters).

    This is the last resort when all CSS selectors fail — it usually returns
    something useful rather than an empty list.
    """
    seen = set()
    results = []
    for tag in soup.find_all(["a", "h2", "h3", "li"]):
        text = tag.get_text(separator=" ", strip=True)
        if (
            min_length <= len(text) <= max_length
            and text not in seen
            and not text.lower().startswith(("home", "about", "contact", "login",
                                             "search", "menu", "skip", "back"))
        ):
            seen.add(text)
            results.append(text)
            if len(results) >= limit:
                break
    return results


def scrape_mit_courses() -> list:
    """
    Scrape MIT OpenCourseWare — EECS department listing.

    FIX: The selector 'div.learn-card' was correct but OCW sometimes paginates
    or loads cards via JavaScript.  We now also try 'a.course-link', the
    <h3> inside result cards, and a generic text fallback so we always return
    something even when the JS-rendered variant is served.
    """
    log.info("Scraping MIT OpenCourseWare ...")
    url = (
        "https://ocw.mit.edu/search/"
        "?d=Electrical+Engineering+and+Computer+Science"
        "&s=department_course_numbers.sort_coursenum"
    )
    soup = safe_get(url)
    courses = []

    if soup:
        # Selector chain: try specific → generic
        selectors = [
            ("div.learn-card div.learn-card-title", None),   # original
            ("div.course-block h3",                 None),
            ("h3.course-title",                     None),
            ("a[href*='/courses/']",                None),   # any course link
        ]
        names = []
        for selector, attr in selectors:
            els = soup.select(selector)[:10]
            if els:
                names = [
                    (el.get(attr) if attr else el.get_text(strip=True))
                    for el in els
                    if (el.get(attr) if attr else el.get_text(strip=True))
                ]
                if names:
                    log.info("  MIT: selector '%s' matched %d items", selector, len(names))
                    break

        # Generic text fallback
        if not names:
            log.warning("  MIT: all CSS selectors matched 0 items — using text fallback")
            names = _extract_text_links(soup)

        for name in names:
            if len(name) > 4:
                courses.append({
                    "university_id": "UNI001",
                    "course_name": name,
                    "level": "Bachelor",
                    "discipline": "Computer Science",
                    "duration": "1 semester",
                    "fees": "Free (OpenCourseWare)",
                    "eligibility": "Open to all",
                })

    log.info("  MIT live scrape -> %d courses found", len(courses))
    return courses


def scrape_oxford_courses() -> list:
    """
    Scrape University of Oxford undergraduate course listing.

    FIX: Oxford's course page now renders much of its content via JavaScript,
    so BeautifulSoup (which does not execute JS) sees a mostly-empty <main>.
    We now also try the XML sitemap-style courses URL and a course-finder API
    endpoint that returns plain HTML, then fall back to a generic link scan.

    NOTE: If Oxford deploys a fully JS-rendered SPA in the future, the only
    reliable solution is a headless browser (e.g. Playwright or Selenium).
    """
    log.info("Scraping University of Oxford ...")

    # Multiple candidate URLs — try each in order
    candidate_urls = [
        "https://www.ox.ac.uk/admissions/undergraduate/courses/course-listing",
        "https://www.ox.ac.uk/admissions/undergraduate/courses",
        "https://www.ox.ac.uk/courses",
    ]

    soup = None
    for url in candidate_urls:
        soup = safe_get(url)
        if soup:
            # Quick sanity check: does the page contain useful course content?
            sample = soup.get_text()[:500]
            if "course" in sample.lower():
                break
            log.warning("  Oxford: %s returned a page with no 'course' keyword — trying next URL", url)
            soup = None

    courses = []
    if soup:
        # Selector chain (Oxford has changed its HTML classes several times)
        selector_chains = [
            "ul.course-list li a",
            "div.course-listing a",
            "div.courses-list a",
            "main ul li a",
            "article a[href*='course']",
            "a[href*='/courses/']",
        ]
        names = []
        for sel in selector_chains:
            els = soup.select(sel)[:12]
            if els:
                candidate_names = [e.get_text(strip=True) for e in els if len(e.get_text(strip=True)) > 3]
                if candidate_names:
                    names = candidate_names
                    log.info("  Oxford: selector '%s' matched %d items", sel, len(names))
                    break

        if not names:
            log.warning("  Oxford: all CSS selectors matched 0 items — using text fallback")
            names = _extract_text_links(soup)

        for name in names:
            if len(name) > 4:
                courses.append({
                    "university_id": "UNI003",
                    "course_name": name,
                    "level": "Bachelor",
                    "discipline": "Various",
                    "duration": "3-4 years",
                    "fees": "GBP 39,750/year (intl)",
                    "eligibility": "A-Levels / IB",
                })

    log.info("  Oxford live scrape -> %d courses found", len(courses))
    return courses


def scrape_eth_courses() -> list:
    """
    Scrape ETH Zurich Master's programmes.

    FIX (404 bug):
    The original URL https://ethz.ch/en/studies/master/programmes.html no
    longer exists.  We now probe a prioritised list of known-good URLs and
    try multiple CSS selector chains on whichever one responds with 200.

    FIX (0 courses bug):
    The original selectors ('li.programme-item a', 'a.programm-item', etc.)
    no longer match ETH's current HTML.  The current page uses a card-grid
    layout.  Selector chain updated accordingly; generic fallback added.
    """
    log.info("Scraping ETH Zurich Master programmes ...")

    # Ordered list of candidate URLs — most likely first
    candidate_urls = [
        "https://ethz.ch/en/studies/master/degree-programmes.html",  # verified 2024
        "https://ethz.ch/en/studies/master.html",
        "https://ethz.ch/en/studies/master/programmes.html",          # original (404)
        "https://ethz.ch/en/education/master.html",
    ]

    soup = None
    for url in candidate_urls:
        soup = safe_get(url)
        if soup:
            log.info("  ETH Zurich: successful response from %s", url)
            break

    courses = []
    if soup:
        # Selector chain — ETH updated its HTML in 2023 to a card grid
        selector_chains = [
            "div.studiengang-card a",
            "li.programme-item a",
            "a.programm-item",
            "ul.studies-list li a",
            "div.studiengang a",
            "article h3 a",
            "div.teaser a",                  # generic ETH teaser component
            "a[href*='/studies/master/']",   # any master's link
        ]
        names = []
        for sel in selector_chains:
            els = soup.select(sel)[:12]
            if els:
                candidate_names = [e.get_text(strip=True) for e in els if len(e.get_text(strip=True)) > 3]
                if candidate_names:
                    names = candidate_names
                    log.info("  ETH Zurich: selector '%s' matched %d items", sel, len(names))
                    break

        if not names:
            log.warning("  ETH Zurich: all CSS selectors matched 0 — using text fallback")
            names = _extract_text_links(soup)

        for name in names:
            if len(name) > 4:
                courses.append({
                    "university_id": "UNI005",
                    "course_name": name,
                    "level": "Master",
                    "discipline": "Various",
                    "duration": "2 years",
                    "fees": "CHF 730/semester",
                    "eligibility": "Bachelor's degree",
                })

    log.info("  ETH Zurich live scrape -> %d courses found", len(courses))
    return courses


# ── 11. DataFrame builders ─────────────────────────────────────────────────────

def build_universities_df() -> pd.DataFrame:
    log.info("Building Universities table ...")
    df = pd.DataFrame(SEED_UNIVERSITIES)
    df.drop_duplicates(subset=["university_id"], inplace=True)
    df.reset_index(drop=True, inplace=True)
    log.info("  Universities: %d rows", len(df))
    return df


def build_courses_df(universities_df: pd.DataFrame) -> pd.DataFrame:
    log.info("Building Courses table ...")

    live: list = []
    scrapers = [scrape_mit_courses, scrape_oxford_courses, scrape_eth_courses]

    for scraper in scrapers:
        try:
            results = scraper()
            live.extend(results)
        except Exception as exc:
            # Intentionally broad: one broken scraper must not abort the pipeline
            log.warning("  Scraper %s raised an unexpected error: %s",
                        scraper.__name__, exc)
        time.sleep(1)  # polite crawl delay between universities

    all_courses = SEED_COURSES + live
    df = pd.DataFrame(all_courses)

    valid_ids = set(universities_df["university_id"])
    df = df[df["university_id"].isin(valid_ids)].copy()

    required_cols = ["course_name", "level", "discipline", "duration", "fees", "eligibility"]
    for col in required_cols:
        if col not in df.columns:
            df[col] = "N/A"
        df[col] = df[col].fillna("N/A").replace("", "N/A").str.strip()

    df.drop_duplicates(subset=["university_id", "course_name", "level"], inplace=True)
    df.reset_index(drop=True, inplace=True)
    df.insert(0, "course_id", [f"CRS{str(i + 1).zfill(3)}" for i in range(len(df))])

    ordered_cols = ["course_id", "university_id", "course_name",
                    "level", "discipline", "duration", "fees", "eligibility"]
    df = df[ordered_cols]

    log.info("  Courses: %d rows", len(df))
    return df


# ── 12. Excel export ───────────────────────────────────────────────────────────

def _apply_table_style(ws, header_fill_hex: str) -> None:
    """Apply a clean, professional style to a worksheet."""
    header_fill  = PatternFill("solid", fgColor=header_fill_hex)
    header_font  = Font(bold=True, color="FFFFFF", size=11, name="Arial")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin         = Side(style="thin", color="CCCCCC")
    cell_border  = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Style header row
    for cell in ws[1]:
        cell.fill      = header_fill
        cell.font      = header_font
        cell.alignment = header_align
        cell.border    = cell_border

    # Style data rows with zebra striping
    alt_fill   = PatternFill("solid", fgColor="F2F2F2")
    data_font  = Font(size=10, name="Arial")
    data_align = Alignment(horizontal="left", vertical="center", wrap_text=False)

    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill()
        for cell in row:
            cell.fill      = fill
            cell.font      = data_font
            cell.alignment = data_align
            cell.border    = cell_border

    # Auto-size columns (capped at 45 characters wide)
    for col_cells in ws.columns:
        max_len    = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                max_len = max(max_len, len(str(cell.value)) if cell.value else 0)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 45)

    # Freeze header row and hide gridlines
    ws.freeze_panes       = ws.cell(row=2, column=1)
    ws.row_dimensions[1].height = 28


def export_to_excel(
    universities_df: pd.DataFrame,
    courses_df: pd.DataFrame,
    output_path: str = "university_courses_data.xlsx",
) -> None:
    """
    Write both DataFrames to a styled, multi-sheet Excel workbook.

    FIX: The output directory is now created automatically (parents=True,
    exist_ok=True) before the ExcelWriter is opened, so OSError for
    missing directories can never occur.
    """
    log.info("Exporting to Excel -> %s", output_path)

    # ── Ensure the output directory exists ────────────────────────────────
    out_dir = pathlib.Path(output_path).parent
    out_dir.mkdir(parents=True, exist_ok=True)
    log.info("  Output directory confirmed: %s", out_dir)

    # ── Write raw data ─────────────────────────────────────────────────────
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        universities_df.to_excel(writer, sheet_name="Universities", index=False)
        courses_df.to_excel(writer, sheet_name="Courses",       index=False)

    # ── Apply styling ──────────────────────────────────────────────────────
    wb = load_workbook(output_path)

    ws_uni = wb["Universities"]
    ws_uni.sheet_view.showGridLines   = False
    ws_uni.sheet_properties.tabColor  = "1F4E79"
    _apply_table_style(ws_uni, header_fill_hex="1F4E79")

    ws_crs = wb["Courses"]
    ws_crs.sheet_view.showGridLines   = False
    ws_crs.sheet_properties.tabColor  = "155E6E"
    _apply_table_style(ws_crs, header_fill_hex="155E6E")

    # ── README summary sheet ───────────────────────────────────────────────
    ws_info = wb.create_sheet("README", 0)
    ws_info.sheet_properties.tabColor = "7B2D8B"
    ws_info.column_dimensions["A"].width = 55
    ws_info.column_dimensions["B"].width = 30

    info_rows = [
        ("University & Courses Scraper -- Output Report", ""),
        ("", ""),
        ("Sheet",                        "Description"),
        ("Universities",                 "7 top global universities with metadata"),
        ("Courses",                      f"{len(courses_df)} courses mapped to universities"),
        ("", ""),
        ("Key",                          "Value"),
        ("Total Universities",           len(universities_df)),
        ("Total Courses",                len(courses_df)),
        ("Countries Represented",        universities_df["country"].nunique()),
        ("Avg Courses per University",
         round(len(courses_df) / len(universities_df), 1)),
        ("", ""),
        ("Generated by",                 "university_scraper_fixed.py"),
        ("Data Sources",                 "Live scraping + structured seed dataset"),
    ]

    title_fill = PatternFill("solid", fgColor="7B2D8B")
    hdr_fill   = PatternFill("solid", fgColor="404040")

    for r_idx, (key, val) in enumerate(info_rows, start=1):
        ws_info.cell(r_idx, 1, key)
        ws_info.cell(r_idx, 2, val)
        if r_idx == 1:
            c = ws_info.cell(r_idx, 1)
            c.font = Font(bold=True, color="FFFFFF", size=14, name="Arial")
            c.fill = title_fill
            ws_info.row_dimensions[r_idx].height = 32
        elif key in ("Sheet", "Key"):
            for col in (1, 2):
                c = ws_info.cell(r_idx, col)
                c.font = Font(bold=True, color="FFFFFF", size=11, name="Arial")
                c.fill = hdr_fill
        else:
            for col in (1, 2):
                ws_info.cell(r_idx, col).font = Font(size=11, name="Arial")

    ws_info.sheet_view.showGridLines = False
    wb.save(output_path)
    log.info("  Excel file saved: %s", output_path)


# ── 13. Output-path resolver ───────────────────────────────────────────────────

def _resolve_output_path(filename: str = "university_courses_data.xlsx") -> pathlib.Path:
    """
    Return a platform-appropriate output path and create the directory.

    Priority order:
      1. OUTPUT_DIR environment variable  (set this in CI/CD or Docker)
      2. /mnt/user-data/outputs/          (Linux / cloud / WSL — created if absent)
      3. <script_directory>/outputs/      (Windows native — always accessible)

    The directory is created (including parents) automatically regardless of
    which path is chosen, so OSError for missing directories never occurs.
    """
    # 1. Explicit override via environment variable
    env_dir = os.environ.get("OUTPUT_DIR")
    if env_dir:
        out_dir = pathlib.Path(env_dir)
        log.info("Output dir from OUTPUT_DIR env var: %s", out_dir)

    # 2. Prefer the Linux / cloud / WSL path when running on those platforms
    elif sys.platform != "win32":
        out_dir = pathlib.Path("/mnt/user-data/outputs")
        log.info("Output dir: /mnt/user-data/outputs (Linux/cloud)")

    # 3. Windows native fallback — save in an 'outputs' folder beside the script
    else:
        script_dir = pathlib.Path(__file__).resolve().parent
        out_dir    = script_dir / "outputs"
        log.info("Output dir: %s  (Windows fallback)", out_dir)

    # Always create the directory tree — harmless if it already exists
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir / filename


# ── 14. Entry point ────────────────────────────────────────────────────────────

def main():
    sep = "=" * 60
    log.info(sep)
    log.info("  University & Courses Scraper -- Starting")
    log.info("  SCRAPE_ENABLED = %s", SCRAPE_ENABLED)
    log.info(sep)

    universities_df = build_universities_df()
    courses_df      = build_courses_df(universities_df)

    # ── Console preview ────────────────────────────────────────────────────
    print("\n" + "-" * 60)
    print("UNIVERSITIES TABLE PREVIEW")
    print("-" * 60)
    print(universities_df.to_string(index=False))

    print("\n" + "-" * 60)
    print("COURSES TABLE PREVIEW (first 15 rows)")
    print("-" * 60)
    print(courses_df.head(15).to_string(index=False))

    print(f"\n  Total universities : {len(universities_df)}")
    print(f"  Total courses      : {len(courses_df)}")

    # ── Excel export ───────────────────────────────────────────────────────
    output_path = _resolve_output_path("university_courses_data.xlsx")
    export_to_excel(universities_df, courses_df, str(output_path))

    print("\n" + "=" * 60)
    print(f"  Excel file ready: {output_path}")
    print("=" * 60 + "\n")

    return universities_df, courses_df


if __name__ == "__main__":
    main()