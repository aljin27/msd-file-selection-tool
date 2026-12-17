"""
CSI MSD File Selection Tool — single-file edition.

Workflow:
  1. Enter ASIN → Scrape CSI across ALL marketplaces (cached)
     - Discovers active marketplaces via domains_for_asin CSV
     - CSV-first fetch (all rows, 1 request per marketplace)
     - 3 concurrent workers; page-scroll fallback if CSV fails
  2. Upload PDF/DOCX files (SDS candidates, any language)
  3. Tool validates each file against SOP UTC codes via Nova
  4. Shows per-file verdict + UTC code + confidence %
  5. Highlights the recommended file (best valid SDS)
  6. Export results to Excel

PDF handling:
  - Digital-text PDF   -> pdfplumber text layer
  - Scanned image PDF  -> no text layer; pages rasterised and read by Nova vision
  - Subsetted font PDF -> text layer is "(cid:NN)" garbage (no ToUnicode map,
                          unrecoverable by any Python PDF library); same
                          rasterise-and-read-as-image fallback

Requires:
  - Nova API key (enter in Settings ⚙)
  - Log in to your catalog system in Chrome (cookies are read automatically;
    no debug port or Selenium session needed after the first login)
  - pip install PyQt5 selenium beautifulsoup4 pdfplumber python-docx requests
                openpyxl PyMuPDF cryptography mammoth
                "camelot-py[base]" opencv-python-headless paddlepaddle paddleocr
                easyocr pytesseract
    (cryptography = Chrome cookie decryption; PyMuPDF = page rasteriser;
     mammoth = legacy .doc reader; camelot = table supplement;
     opencv-python-headless + paddlepaddle + paddleocr = local scan OCR;
     pytesseract = Tesseract OCR fallback [requires Tesseract binary on PATH])
"""

__author__  = "aljin27"
__version__ = "1.2.1"

import base64
import csv as _csv_module
import json
import os
import re
import sys
import threading
import traceback
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import openpyxl
import pdfplumber
import requests
import docx
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from PyQt5.QtCore    import Qt, QThread, pyqtSignal, QSettings
from PyQt5.QtGui     import QColor, QFont
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QLineEdit, QPushButton, QTableWidget,
    QTableWidgetItem, QHeaderView, QFileDialog, QMessageBox,
    QCheckBox, QProgressBar, QGroupBox, QSplitter, QTextEdit,
    QDialog, QFormLayout, QDialogButtonBox, QToolButton, QFrame,
    QAbstractItemView, QComboBox,
)
# Selenium imported lazily inside CSIScraper (avoids DLL conflict with PyQt5 on Windows)

# ===========================================================================
# CSI SCRAPER
# ===========================================================================

CACHE_DIR = Path(os.environ.get("MSD_CACHE_DIR", str(Path.home() / ".msd_tool" / "cache")))
CACHE_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Configuration — override via environment variables or update these constants
# ---------------------------------------------------------------------------
# Base URL for the catalog system. Set the CATALOG_API_BASE environment variable
# to point to your own catalog API if deploying outside the default environment.
CATALOG_API_BASE = os.environ.get("CATALOG_API_BASE", "https://your-catalog-system.example.com")
# Cookie domain for Chrome cookie extraction (must match the catalog system login domain).
CATALOG_DOMAIN   = os.environ.get("CATALOG_DOMAIN",   ".your-catalog-domain.example.com")

# URL templates
CSI_VIEW_URL = (
    CATALOG_API_BASE + "/view"
    "?view=simple_product_data_view"
    "&marketplace_id={marketplace_id}"
    "&asin={asin}"
)
CSI_CSV_URL = CSI_VIEW_URL + "&display=csv"
CSI_DOMAINS_URL = (
    CATALOG_API_BASE + "/view"
    "?view=domains_for_asin"
    "&item_id={asin}"
    "&stage=prod"
    "&display=csv"
)

# Fallback marketplace list (used if domains_for_asin is unavailable).
# IDs confirmed from CSI's domains_for_asin view — matches the JS MARKETPLACES dict.
MARKETPLACE_IDS: dict = {
    "US": "1",          "CA": "7",          "MX": "771770",   "UK": "3",
    "DE": "4",          "FR": "5",          "IT": "35691",    "ES": "44551",
    "IN": "44571",      "JP": "6",          "AE": "338801",   "AU": "111172",
    "BR": "526970",     "NL": "328451",     "PL": "712115121","SE": "704403121",
    "BE": "679831071",  "IE": "753556201",  "SG": "104444012","SA": "338811",
    "ZA": "680844071",  "CN": "3240",
}
_ID_TO_CODE: dict = {v: k for k, v in MARKETPLACE_IDS.items()}

# Column indices in the #productdata table (0-based, used by page-fallback parser)
COL_ATTR        = 0
COL_STATE       = 1
COL_VALUE       = 2
COL_SOURCE      = 3
COL_LANG        = 4
COL_MARKETPLACE = 5

# Row states that carry meaningful values
ACCEPTED_STATES = {"approved", "approved_no_value"}

# Attributes that never carry a language tag in CSI (empty lang cell)
LANG_NEUTRAL_ATTRS = {
    "hazmat_chemical_status",
    "hazardous_chemical_status",
    "is_hazmat",
    "binding",
    "is_foldable_for_packaging",
    "item_weight",
    "unspsc_code",
    "external_product_id",
    "list_price",
    "repackage_type",
    "country_of_origin",
}

# Key attributes to collect — scraper keeps ALL attrs but flags these for SDS validation
SDS_RELEVANT_ATTRS = {
    "item_name",
    "brand",
    "brand_name",
    "manufacturer",
    "model_number",
    "part_number",
    "external_product_id",
    "special_ingredients",
    "bullet_point",
    "item_type_name",
    "size",
    "hazmat_chemical_status",
    "hazardous_chemical_status",
    "is_hazmat",
    "binding",
    "unspsc_code",
    "item_weight",
}

# LANG_NEUTRAL placeholder key
NEUTRAL = "LANG_NEUTRAL"


# Some CSI attributes render as a nested augmentor blob rather than a plain
# string, e.g. item_name arrives as:
#   $additional_links_augmentor_560::{ alternate_representations:[
#       {type:modular, value:"GYEON Rim Ceramic Wheel Coating Kit ..."} ],
#     value:'''GYEON Rim Ceramic Wheel Coating Kit ... | SiO2 ceramic ...''' }
# Matching against the raw blob pollutes the comparison with structural
# tokens (value, modular, type, alternate_representations), so pull the real
# text out: take the longest value:... payload in the blob.
_CSI_BLOB_RE   = re.compile(r"\$additional_links_augmentor|::\{")
_CSI_VALUE_RES = (
    re.compile(r"value:'''(.*?)'''", re.DOTALL),
    re.compile(r'value:"(.*?)"',     re.DOTALL),
    re.compile(r"value:'(.*?)'",     re.DOTALL),
)


def _unwrap_csi_value(text: str) -> str:
    """Return the human-readable value from a CSI cell, unwrapping blobs."""
    if not text or not _CSI_BLOB_RE.search(text):
        return text
    candidates = []
    for rx in _CSI_VALUE_RES:
        candidates.extend(m.group(1).strip() for m in rx.finditer(text))
    candidates = [c for c in candidates if c]
    return max(candidates, key=len) if candidates else text


# ---------------------------------------------------------------------------
# Exceptions
# ---------------------------------------------------------------------------

class CSIAuthError(Exception):
    """Raised when Chrome has no valid SSO session for the catalog system."""

class CSIScraperError(Exception):
    """Raised on scrape failures (table not found, pagination error, etc.)."""


# ---------------------------------------------------------------------------
# Chrome connection helper
# ---------------------------------------------------------------------------

def _port_open(port: int) -> bool:
    """Check if something is listening on localhost:port before attaching."""
    import socket
    try:
        s = socket.create_connection(("127.0.0.1", port), timeout=1)
        s.close()
        return True
    except (OSError, ConnectionRefusedError):
        return False


def connect_chrome(port: int = 9222):
    """
    1. If port 9222 is already open, attach to that Chrome session (preserves SSO cookies).
    2. Otherwise launch a fresh Chrome with remote debugging enabled.
    """
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.common.exceptions import WebDriverException
    if _port_open(port):
        try:
            opts = Options()
            opts.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
            driver = webdriver.Chrome(options=opts)
            driver.set_page_load_timeout(30)
            return driver
        except WebDriverException:
            pass   # port was open but attach still failed — fall through

    # Launch a new Chrome with the debug port so we can reuse the session later
    opts = Options()
    opts.add_argument(f"--remote-debugging-port={port}")
    opts.add_argument("--start-maximized")
    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(30)
    return driver


# ---------------------------------------------------------------------------
# Main scraper class
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Chrome cookie extraction helpers  (Windows, no Selenium / no debug port)
# ---------------------------------------------------------------------------

def _dpapi_decrypt(data: bytes) -> bytes:
    """Decrypt DPAPI-encrypted bytes via Windows CryptUnprotectData (ctypes stdlib)."""
    try:
        import ctypes, ctypes.wintypes
        class _BLOB(ctypes.Structure):
            _fields_ = [("cbData", ctypes.wintypes.DWORD),
                        ("pbData", ctypes.POINTER(ctypes.c_char))]
        buf   = ctypes.create_string_buffer(data, len(data))
        b_in  = _BLOB(len(data), buf)
        b_out = _BLOB()
        ok    = ctypes.windll.crypt32.CryptUnprotectData(
            ctypes.byref(b_in), None, None, None, None, 0, ctypes.byref(b_out))
        if ok:
            result = ctypes.string_at(b_out.pbData, b_out.cbData)
            ctypes.windll.kernel32.LocalFree(b_out.pbData)
            return result
    except Exception:
        pass
    return b""


def _decrypt_chrome_cookie(enc_val: bytes, aes_key: Optional[bytes]) -> str:
    """Decrypt one Chrome cookie (AES-256-GCM for v10/v11, DPAPI fallback)."""
    if not enc_val:
        return ""
    if enc_val[:3] in (b"v10", b"v11") and aes_key:
        try:
            from cryptography.hazmat.primitives.ciphers.aead import AESGCM
            return AESGCM(aes_key).decrypt(enc_val[3:15], enc_val[15:], None).decode("utf-8", "replace")
        except Exception:
            pass
    raw = _dpapi_decrypt(enc_val)
    return raw.decode("utf-8", "replace") if raw else ""


def _get_chrome_aes_key() -> Optional[bytes]:
    """Read and DPAPI-decrypt Chrome's AES-256 cookie key from Local State."""
    try:
        import base64 as _b64
        ls = (Path(os.environ.get("LOCALAPPDATA", ""))
              / "Google/Chrome/User Data/Local State")
        if not ls.exists():
            return None
        with open(ls, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        enc = _b64.b64decode(data["os_crypt"]["encrypted_key"])[5:]  # strip DPAPI prefix
        return _dpapi_decrypt(enc)
    except Exception:
        return None


def _build_session_from_chrome_cookies() -> Optional[requests.Session]:
    """
    Build a requests.Session with Amazon cookies read directly from Chrome's
    SQLite cookie database.  Works without a running browser or debug port
    (copies the DB to a temp path to bypass Chrome's file lock).
    Returns None if the cookie DB cannot be found or decrypted.
    """
    import shutil, sqlite3
    local_app = Path(os.environ.get("LOCALAPPDATA", ""))
    # Try both DB paths used by different Chrome versions
    db_path = None
    for p in (
        local_app / "Google/Chrome/User Data/Default/Network/Cookies",
        local_app / "Google/Chrome/User Data/Default/Cookies",
    ):
        if p.exists():
            db_path = p
            break
    if db_path is None:
        return None

    aes_key = _get_chrome_aes_key()
    tmp_db  = CACHE_DIR / "_cookies_tmp.db"
    try:
        shutil.copy2(str(db_path), str(tmp_db))
    except Exception:
        return None

    cookies: dict = {}
    try:
        conn = sqlite3.connect(str(tmp_db))
        rows = conn.execute(
            "SELECT name, encrypted_value FROM cookies "
            f"WHERE host_key LIKE '%.{CATALOG_DOMAIN.lstrip(chr(46))}' OR host_key = CATALOG_DOMAIN"
        ).fetchall()
        conn.close()
        for name, enc_val in rows:
            val = _decrypt_chrome_cookie(bytes(enc_val) if enc_val else b"", aes_key)
            if val:
                cookies[name] = val
    except Exception:
        return None
    finally:
        try: tmp_db.unlink()
        except Exception: pass

    if not cookies:
        return None

    sess = requests.Session()
    for name, val in cookies.items():
        sess.cookies.set(name, val, domain=CATALOG_DOMAIN)
    return sess


# ---------------------------------------------------------------------------
# Shared session singleton
# ---------------------------------------------------------------------------
# Created once per app run on the first scrape; reused for every subsequent
# ASIN so the user logs in at most once.  reset_shared_scraper() nulls it out
# so the next scrape rebuilds with fresh Chrome cookies (also called by the
# "Reset Session" toolbar button and on any auth failure).

_g_scraper: "Optional[CSIScraper]" = None
_g_scraper_lock = threading.Lock()


def get_shared_scraper() -> "CSIScraper":
    global _g_scraper
    with _g_scraper_lock:
        if _g_scraper is None:
            _g_scraper = CSIScraper()
        return _g_scraper


def reset_shared_scraper() -> None:
    """Drop the shared session. Next call to get_shared_scraper() rebuilds it."""
    global _g_scraper
    with _g_scraper_lock:
        _g_scraper = None


class CSIScraper:
    """
    Scrapes CSI simple_product_data_view for one ASIN across all marketplaces.

    Strategy (mirrors JS Tampermonkey script v2.1.0):
      1. Discover marketplaces via domains_for_asin CSV
      2. For each marketplace: CSV fetch first (all rows, 1 request),
         page-scroll fallback if CSV fails or returns <50 rows
      3. 3 concurrent workers via ThreadPoolExecutor
      4. Merge rows into the attributes dict (backward-compat) + per-marketplace
         extracted fields in dg_fields / marketplaces keys

    Pass either an existing `driver` or leave None to auto-connect
    to Chrome on the default debug port (9222).
    """

    def __init__(self, driver=None, debug_port: int = 9222):
        self.driver       = None
        self._owns_driver = False
        self._wait        = None
        self._driver_lock = threading.Lock()

        # ── Primary path: read cookies directly from Chrome's DB (no debug port) ──
        self._session = _build_session_from_chrome_cookies()

        # ── Fallback: Selenium (required only if cookie DB is unavailable) ──
        if self._session is None:
            from selenium.webdriver.support.ui import WebDriverWait
            if driver is not None:
                self.driver = driver
                self._owns_driver = False
            else:
                self.driver = connect_chrome(debug_port)
                self._owns_driver = True
            self._wait = WebDriverWait(self.driver, 25)

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def scrape_all(
        self,
        asin: str,
        force_refresh: bool = False,
        progress_cb=None,
    ) -> dict:
        """
        Scrape CSI for the given ASIN across ALL marketplaces.
        Returns the data dict (also cached to JSON).
        Raises CSIAuthError / CSIScraperError on failure.

        progress_cb: optional callable(str) for status updates to the UI.
        """
        asin = asin.strip().upper()
        cache_path = CACHE_DIR / f"{asin}_ALL.json"

        if not force_refresh and cache_path.exists():
            with open(cache_path, "r", encoding="utf-8") as fh:
                return json.load(fh)

        def _progress(msg):
            if progress_cb:
                progress_cb(msg)

        # ── Ensure session ──
        if self._session is None:
            # Chrome cookie DB unavailable — fall back to Selenium
            _progress("Reading Chrome cookies via Selenium...")
            self._navigate_initial(asin)
            self._session = self._get_requests_session()
        else:
            _progress(f"Verifying CSI access for {asin}...")
            # Quick sanity check: if we got an HTML login page, cookies expired
            test_url = CSI_CSV_URL.format(marketplace_id="1", asin=asin)
            try:
                r = self._session.get(test_url, timeout=15)
                got_text = r.text.lstrip("﻿").lstrip()
                if got_text.startswith("<"):
                    raise CSIAuthError(
                        "CSI session expired.\n\n"
                        "Open Chrome, go to your catalog system and log in "
                        "(SSO), then retry."
                    )
            except CSIAuthError:
                raise
            except Exception as e:
                raise CSIScraperError(f"CSI connection failed: {e}")

        # Discover which marketplaces this ASIN exists in
        _progress("Discovering marketplaces...")
        mkt_list = self._discover_marketplaces(asin)
        _progress(f"Fetching {len(mkt_list)} marketplace(s)...")

        # Fetch all marketplaces with 3 concurrent workers (mirrors JS)
        mkt_results: dict = {}
        lock         = threading.Lock()
        done_count   = [0]

        def _fetch_one(entry):
            code   = entry["code"]
            mid    = entry["id"]
            result = self._fetch_marketplace(asin, code, mid)
            with lock:
                mkt_results[code] = result
                done_count[0] += 1
                _progress(f"Fetched {done_count[0]}/{len(mkt_list)}: {code}")
            return code

        with ThreadPoolExecutor(max_workers=3) as pool:
            futures = [pool.submit(_fetch_one, entry) for entry in mkt_list]
            for _ in as_completed(futures):
                pass

        # Merge all marketplace rows into unified attributes dict (backward-compat)
        attributes: dict = {}
        for mkt in mkt_results.values():
            if mkt.get("error"):
                continue
            for row in mkt.get("_rows", []):
                if row.get("state", "approved").startswith("approved") and row.get("value"):
                    self._store_row(attributes, row)

        # Languages: collect all non-neutral lang tags from attributes
        languages = sorted({k for ad in attributes.values() for k in ad if k != NEUTRAL})

        # Best-marketplace DG fields: prefer US, then first successful marketplace
        dg_fields: dict = {}
        for pref_code in ("US", *[c for c in mkt_results if c != "US"]):
            m = mkt_results.get(pref_code, {})
            if not m.get("error"):
                dg_fields = {k: v for k, v in m.items() if not k.startswith("_")}
                break

        # Build clean per-marketplace dict (strip internal _rows key)
        clean_mkts: dict = {}
        for code, m in mkt_results.items():
            clean_mkts[code] = {k: v for k, v in m.items() if not k.startswith("_")}

        result = {
            "asin":           asin,
            "marketplace_id": "ALL",
            "languages":      languages,
            "attributes":     attributes,
            "marketplaces":   clean_mkts,
            "dg_fields":      dg_fields,
        }

        with open(cache_path, "w", encoding="utf-8") as fh:
            json.dump(result, fh, ensure_ascii=False, indent=2)

        return result

    # Backward-compat thin wrapper — validator calls scrape(), still works
    def scrape(
        self,
        asin: str,
        marketplace_id: str = "1",
        force_refresh: bool = False,
    ) -> dict:
        """
        Backward-compatible entry point. marketplace_id is ignored — all
        marketplaces are always fetched via scrape_all().
        """
        return self.scrape_all(asin, force_refresh=force_refresh)

    # ------------------------------------------------------------------
    # Auth + session
    # ------------------------------------------------------------------

    def _navigate_initial(self, asin: str):
        """Navigate to US CSI page via Selenium — establishes cookies and verifies auth."""
        if self.driver is None:
            raise CSIScraperError("Selenium driver not available for initial navigation.")
        url = CSI_VIEW_URL.format(marketplace_id="1", asin=asin)
        with self._driver_lock:
            self.driver.get(url)
            self._wait_for_table()
            soup = BeautifulSoup(self.driver.page_source, "html.parser")
        self._check_auth(soup)

    def _get_requests_session(self) -> requests.Session:
        """
        Build a requests.Session from the current Chrome session's cookies.
        Driver must have navigated to a catalog system page first so the
        relevant cookies are in scope.
        """
        sess = requests.Session()
        for c in self.driver.get_cookies():
            sess.cookies.set(
                c["name"], c["value"],
                domain=c.get("domain", CATALOG_DOMAIN),
                path=c.get("path", "/"),
            )
        try:
            ua = self.driver.execute_script("return navigator.userAgent") or ""
            if ua:
                sess.headers["User-Agent"] = ua
        except Exception:
            pass
        return sess

    # ------------------------------------------------------------------
    # Marketplace discovery
    # ------------------------------------------------------------------

    def _discover_marketplaces(self, asin: str) -> list:
        """
        Fetch domains_for_asin CSV. Returns list of {code, id, name, lang}.
        Falls back to the static MARKETPLACE_IDS dict on any error.
        """
        fallback = [{"code": c, "id": i, "name": "", "lang": ""}
                    for c, i in MARKETPLACE_IDS.items()]
        try:
            url  = CSI_DOMAINS_URL.format(asin=asin)
            resp = self._session.get(url, timeout=15)
            if not resp.ok:
                return fallback
            text = resp.text.lstrip("﻿")
            if text.lstrip().startswith("<"):
                return fallback     # got HTML (sign-in page)
            reader = _csv_module.reader(text.splitlines())
            header = next(reader, None)
            if not header:
                return fallback
            head = [h.strip() for h in header]
            ix   = {h: i for i, h in enumerate(head)}
            I = ix.get("marketplace_id",          -1)
            N = ix.get("marketplace_name",         -1)
            L = ix.get("default_language_tag",     -1)
            A = ix.get("is_approved",              -1)
            if I < 0:
                return fallback
            found = []
            for row in reader:
                if not row or len(row) <= I:
                    continue
                mid = row[I].strip()
                if not mid:
                    continue
                if A >= 0 and A < len(row) and row[A].strip().lower() == "false":
                    continue
                name = row[N].strip() if N >= 0 and N < len(row) else ""
                lang = row[L].strip() if L >= 0 and L < len(row) else ""
                code = _ID_TO_CODE.get(mid)
                if not code:
                    m2 = re.search(r'\.([a-z]{2,3})$', name, re.IGNORECASE)
                    code = (m2.group(1).upper().replace("COM", "US")
                            if m2 else f"MP{mid}")
                found.append({"code": code, "id": mid, "name": name, "lang": lang})
            return found if found else fallback
        except Exception:
            return fallback

    # ------------------------------------------------------------------
    # Per-marketplace fetch
    # ------------------------------------------------------------------

    def _fetch_marketplace(self, asin: str, code: str, marketplace_id: str) -> dict:
        """
        Fetch one marketplace. CSV-first (all rows in 1 request), page fallback.
        Returns a dict with extracted DG fields + internal _rows key.
        Mirrors JS fetchMarketplace().
        """
        url_html = CSI_VIEW_URL.format(marketplace_id=marketplace_id, asin=asin)
        url_csv  = CSI_CSV_URL.format(marketplace_id=marketplace_id, asin=asin)
        rows     = None
        method   = "csv"

        # CSV fetch — use a per-call session copy (requests.Session is not thread-safe)
        try:
            sess = requests.Session()
            sess.cookies.update(self._session.cookies)
            sess.headers.update(self._session.headers)
            resp = sess.get(url_csv, timeout=15)
            if resp.ok:
                rows = self._parse_csv_rows(resp.text)
        except Exception:
            rows = None

        # Page fallback if CSV failed or returned too few rows
        if rows is None or len(rows) < 50:
            method    = "page"
            page_rows = self._fetch_page_rows(asin, marketplace_id)
            if page_rows is not None:
                if rows is None or len(page_rows) > len(rows):
                    rows = page_rows

        if rows is None:
            return {"error": "Could not read CSI (sign-in expired or view changed)",
                    "url": url_html}
        if not rows:
            return {"error": "Not listed in this marketplace", "url": url_html}

        # Extract DG / product fields (mirrors JS extract())
        extracted = self._extract_dg_fields(rows)
        extracted["marketplace_id"] = marketplace_id
        extracted["url"]            = url_html
        extracted["method"]         = method
        extracted["_rows"]          = rows   # stripped before caching

        return extracted

    def _fetch_page_rows(self, asin: str, marketplace_id: str) -> Optional[list]:
        """
        Page-scroll fallback using Selenium pagination.
        Equivalent to JS loadInFrame() but using the existing driver instance.
        Returns list of CSV-compatible row dicts or None on failure.

        Note: acquires _driver_lock — only one page-scroll fallback runs at a
        time, since WebDriver is not thread-safe.
        """
        if self.driver is None:
            return None   # page-scroll fallback unavailable without Selenium
        try:
            with self._driver_lock:
                self._navigate(asin, marketplace_id)
                soup      = self._get_soup()
                all_rows: list = []

                while True:
                    for row in self._parse_table_page(soup):
                        all_rows.append({
                            "attr":    row["attr"],
                            "value":   row["value"],
                            "unit":    "",
                            "lang":    row.get("lang", ""),
                            "defLang": "",
                            "state":   row.get("state", "approved"),
                        })

                    token_val = self._get_next_token(soup)
                    if not token_val:
                        break
                    info = self._decode_token(token_val)
                    if info is None or info.get("last", -1) >= info.get("total", 0) - 1:
                        break

                    self._navigate(asin, marketplace_id, token=token_val)
                    soup = self._get_soup()

            return all_rows if all_rows else None
        except Exception:
            return None

    # ------------------------------------------------------------------
    # CSV parsing
    # ------------------------------------------------------------------

    @staticmethod
    def _parse_csv_rows(text: str) -> Optional[list]:
        """
        Parse CSI CSV export. Returns list of row dicts or None if not valid CSV.
        Each row: {attr, value, unit, lang, defLang, state}
        """
        t = text.lstrip("\ufeff")
        if t.lstrip().startswith("<"):
            return None     # HTML page (sign-in or error)
        lines = t.splitlines()
        if not lines:
            return None
        reader = _csv_module.reader(lines)
        header = next(reader, None)
        if not header:
            return None
        head = [h.strip() for h in header]
        ix   = {h: i for i, h in enumerate(head)}
        iA = ix.get("attribute", ix.get("attribute_name", -1))
        iV = ix.get("value",     -1)
        iU = ix.get("unit",      -1)
        iL = ix.get("language_tag",         -1)
        iD = ix.get("default_language_tag", -1)
        iS = ix.get("state",     -1)
        if iA < 0 or iV < 0:
            return None
        rows = []
        for row in reader:
            if len(row) < 2:
                continue
            attr = row[iA].strip() if iA < len(row) else ""
            if not attr:
                continue
            value = row[iV].strip()  if iV < len(row) else ""
            unit  = row[iU].strip()  if iU >= 0 and iU < len(row) else ""
            lang  = row[iL].strip()  if iL >= 0 and iL < len(row) else ""
            dLang = row[iD].strip()  if iD >= 0 and iD < len(row) else ""
            state = row[iS].strip()  if iS >= 0 and iS < len(row) else ""
            rows.append({
                "attr":    attr,
                "value":   _unwrap_csi_value(value),
                "unit":    unit,
                "lang":    lang,
                "defLang": dLang,
                "state":   state,
            })
        return rows

    # ------------------------------------------------------------------
    # DG / product field extraction  (mirrors JS extract())
    # ------------------------------------------------------------------

    @staticmethod
    def _extract_dg_fields(rows: list) -> dict:
        """
        Extract pre-computed product and DG/hazmat fields from CSV rows.
        Mirrors the JS extract() function exactly.
        """
        # Default language: first row that carries a defLang value
        def_lang = next((r["defLang"] for r in rows if r.get("defLang")), "")

        # Approved rows in the default language (or language-neutral blank)
        live = [
            r for r in rows
            if r.get("state", "approved").startswith("approved")
            and (not r.get("lang") or r.get("lang") == def_lang)
        ]

        def vals(attr: str) -> list:
            return list(dict.fromkeys(
                r["value"] for r in live if r["attr"] == attr and r["value"]
            ))

        def first(*attrs: str) -> str:
            for a in attrs:
                v = vals(a)
                if v:
                    return v[0]
            return ""

        def unit_of(*attrs: str):
            for a in attrs:
                r = next((x for x in live if x["attr"] == a and x["value"]), None)
                if r:
                    return {"value": r["value"], "unit": r.get("unit", "")}
            return None

        # hazmat value list (DG class, UN number, PG, shipping_name, country flags)
        hz = vals("hazmat")

        # GHS: Ion blob — extract approved H/EUH/SEH codes
        ghs_raw = next(
            (r["value"] for r in rows
             if r["attr"] == "ghs" and r.get("state", "").startswith("approved")),
            ""
        )
        ghs: list = []
        _GHS_RE = re.compile(
            r'\$ims_state:\{[^}]*value:(\w+)\}\s*,\s*value:([a-z0-9]+)\}',
            re.IGNORECASE
        )
        for m in _GHS_RE.finditer(ghs_raw):
            if m.group(1).lower().startswith("approved"):
                ghs.append(m.group(2).upper())

        size    = first("size")
        pk_m    = re.search(r'pack of\s*(\d+)', size, re.IGNORECASE)
        pk      = pk_m.group(1) if pk_m else first("item_package_quantity")

        country_flags = [v for v in hz if re.match(r'^[A-Z]{2}_', v)]
        tr       = first("transportation_restrictions")
        modes_m  = re.search(r'modes:\[([^\]]*)\]', tr)
        modes    = modes_m.group(1).replace('"', '') if modes_m else ""

        raw_title = first("item_name") or first("deprecated_display_item_name")
        title = (_unwrap_csi_value(raw_title).split(" | ")[0].strip()
                 if raw_title else "")

        codes = list(dict.fromkeys(
            vals("part_number") + vals("model_number")
            + vals("matching_part_number") + vals("model_name")
        ))
        ean = list(dict.fromkeys(
            vals("ean") + vals("upc") + vals("gtin") + vals("external_product_id")
        ))

        # variant_hint: most-frequent ALL-CAPS word not in brand or set_name
        base_text = (first("set_name") + " " + first("brand", "brand_name")).lower()
        skip_set  = set(re.split(r'\W+', base_text))
        SKIP_WORDS = {
            "ML", "OZ", "FL", "SIO2", "DIY", "UV", "USA",
            "PACK", "HEAT", "PH", "LED",
        }
        all_text = " ".join(filter(None, [
            title,
            first("deprecated_display_item_name"),
            *vals("bullet_point"),
        ]))
        counts: dict = {}
        for w in re.findall(r'\b[A-Z]{3,}[0-9]*\b', all_text):
            if w not in SKIP_WORDS and w.lower() not in skip_set:
                counts[w] = counts.get(w, 0) + 1
        variant_hint = max(counts, key=counts.get) if counts else ""

        return {
            "default_language":       def_lang,
            "title":                  title,
            "brand":                  first("brand", "brand_name"),
            "manufacturer":           first("manufacturer"),
            "codes":                  codes,
            "ean":                    ean,
            "dg_class":               next((v for v in hz if re.match(r'^\d(\.\d)?[A-Z]?$', v)), ""),
            "un":                     next((v for v in hz if re.match(r'^UN\d{4}$', v, re.I)), ""),
            "pg":                     next((v for v in hz if re.match(r'^(I|II|III)$', v)), ""),
            "shipping_name":          next((v for v in hz if len(v) > 12 and "_" not in v), ""),
            "item_form":              first("item_form"),
            "contains_liquid":        first("contains_liquid_contents") == "true",
            "volume":                 unit_of("item_hazmat_volume", "liquid_volume",
                                              "item_volume", "item_display_volume"),
            "product_type":           first("product_type"),
            "state_of_matter":        first("state_of_matter"),
            "size":                   size,
            "item_package_quantity":  pk,
            "total_product_quantity": first("total_product_quantity"),
            "ghs":                    list(dict.fromkeys(ghs)),
            "hazmat_country_flags":   country_flags,
            "transport_modes":        modes,
            "country_as_labeled":     first("country_as_labeled"),
            "set_name":               first("set_name"),
            "variation_dimensions":   first("variation_dimension_order"),
            "item_type_keyword":      first("item_type_keyword"),
            "gtin":                   first("gtin"),
            "variant_hint":           variant_hint,
            "records":                len(rows),
        }

    # ------------------------------------------------------------------
    # Navigation helpers (kept for page-scroll fallback)
    # ------------------------------------------------------------------

    def _navigate(self, asin: str, marketplace_id: str, token: str = ""):
        base = CSI_VIEW_URL.format(marketplace_id=marketplace_id, asin=asin)
        if token:
            base += "&token=" + urllib.parse.quote(token, safe="")
        self.driver.get(base)
        self._wait_for_table()

    def _wait_for_table(self):
        """Block until #productdata is present, with auth/redirect detection."""
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.common.exceptions import TimeoutException
        try:
            self._wait.until(EC.presence_of_element_located((By.ID, "productdata")))
        except TimeoutException:
            cur = self.driver.current_url
            if any(x in cur for x in ("/login", "oidc", "signin", "sso", "auth")):  # SSO redirect patterns
                raise CSIAuthError(
                    "Redirected to SSO login page. "
                    "Open Chrome, sign in to your catalog system, then retry."
                )
            raise CSIScraperError(
                f"CSI table (#productdata) not found.\nURL: {cur}\n"
                "Check ASIN or network connectivity."
            )

    def _get_soup(self) -> BeautifulSoup:
        return BeautifulSoup(self.driver.page_source, "html.parser")

    def _check_auth(self, soup: BeautifulSoup):
        """Raise CSIAuthError if the page looks like a login wall."""
        title = (soup.title.string or "") if soup.title else ""
        if any(x in title.lower() for x in ("sign in", "sso", "login")):
            raise CSIAuthError(
                "Catalog system returned an SSO sign-in page. "
                "Please authenticate in Chrome (SSO) first."
            )

    # ------------------------------------------------------------------
    # Language tag discovery (kept — used by validator to build lang list)
    # ------------------------------------------------------------------

    def _parse_summary_languages(self, soup: BeautifulSoup) -> list:
        full_text = soup.get_text(" ", strip=True)
        matches   = re.findall(r'"([a-z]{2,3}_[A-Z]{2,3})"', full_text)
        if matches:
            return sorted(set(matches))
        return sorted(set(self._collect_langs_from_table(soup)))

    def _collect_langs_from_table(self, soup: BeautifulSoup) -> list:
        tags  = []
        table = soup.find("table", id="productdata")
        if not table:
            return tags
        for row in table.find_all("tr"):
            for cell in row.find_all("td"):
                t = cell.get_text(strip=True)
                if re.match(r"^[a-z]{2,3}_[A-Z]{2,3}$", t):
                    tags.append(t)
        return tags

    @staticmethod
    def _infer_languages(attributes: dict) -> list:
        langs = set()
        for lang_dict in attributes.values():
            for k in lang_dict:
                if k != NEUTRAL:
                    langs.add(k)
        return sorted(langs)

    # ------------------------------------------------------------------
    # Table parsing (page-scroll fallback)
    # ------------------------------------------------------------------

    def _parse_table_page(self, soup: BeautifulSoup, target_marketplace: str = "") -> list:
        """Parse one page of #productdata table (page-scroll fallback)."""
        rows  = []
        table = soup.find("table", id="productdata")
        if not table:
            return rows

        for tr in table.find_all("tr"):
            cells     = tr.find_all("td")
            if len(cells) < 2:
                continue
            all_texts = [c.get_text(strip=True) for c in cells]

            # Attribute: first snake_case identifier cell
            attr     = ""
            attr_idx = -1
            for idx, t in enumerate(all_texts):
                norm = t.lower().replace(" ", "_")
                if norm and not norm.isdigit() and len(norm) > 1 and norm.replace("_", "").isalpha():
                    attr     = norm
                    attr_idx = idx
                    break
            if not attr or attr_idx < 0:
                continue

            # State
            state = ""
            for t in all_texts:
                ts = t.lower().replace(" ", "_")
                if ts in ACCEPTED_STATES:
                    state = ts
                    break
            if not state:
                state = "approved"

            # Value: first non-empty cell after the attr cell
            value = ""
            for t in all_texts[attr_idx + 1:]:
                ts = t.strip()
                if (ts
                        and ts.lower().replace(" ", "_") not in ACCEPTED_STATES
                        and not re.match(r'^[a-z]{2,3}_[A-Z]{2,3}$', ts)
                        and ts.lower() not in ("more tools", "")):
                    value = ts
                    break
            if not value:
                continue
            value = _unwrap_csi_value(value)

            # Language
            lang = ""
            for t in all_texts:
                if re.match(r'^[a-z]{2,3}_[A-Z]{2,3}$', t):
                    lang = t
                    break

            rows.append({
                "attr":        attr,
                "state":       state,
                "value":       value,
                "source":      "",
                "lang":        lang,
                "marketplace": "",
            })

        return rows

    @staticmethod
    def _store_row(attributes: dict, row: dict):
        """Write one parsed row into the attributes dict (deduplicated)."""
        attr  = row["attr"]
        lang  = row.get("lang") or NEUTRAL
        value = row["value"]
        if not attr or not value:
            return
        if attr not in attributes:
            attributes[attr] = {}
        if lang not in attributes[attr]:
            attributes[attr][lang] = []
        if value not in attributes[attr][lang]:
            attributes[attr][lang].append(value)

    # ------------------------------------------------------------------
    # Pagination helpers (page-scroll fallback)
    # ------------------------------------------------------------------

    def _get_next_token(self, soup: BeautifulSoup) -> Optional[str]:
        """Extract the pagination token from <input id="token">."""
        inp = soup.find("input", id="token")
        if inp:
            val = (inp.get("value") or "").strip()
            return val or None
        alt = soup.find("input", attrs={"name": "token", "type": "hidden"})
        if alt:
            val = (alt.get("value") or "").strip()
            return val or None
        return None

    @staticmethod
    def _decode_token(token: str) -> Optional[dict]:
        """Decode base64 pagination token."""
        try:
            padded  = token + "=" * (-len(token) % 4)
            decoded = base64.urlsafe_b64decode(padded).decode("utf-8")
            data    = json.loads(decoded)
            rf = data.get("resource_filter", data)
            return {
                "last":  int(rf.get("last_field_processed", -1)),
                "total": int(rf.get("total_size",           0)),
                "batch": int(rf.get("batch_size",           50)),
            }
        except Exception:
            return None


# ---------------------------------------------------------------------------
# Cache utilities (importable)
# ---------------------------------------------------------------------------

def clear_cache(asin: str, marketplace_id: str = "ALL") -> bool:
    """
    Delete cached JSON for an ASIN.
    Checks ALL-marketplace cache first, then single-marketplace fallback.
    Returns True if any file was deleted.
    """
    asin = asin.strip().upper()
    for suffix in ("ALL", marketplace_id, "1"):
        path = CACHE_DIR / f"{asin}_{suffix}.json"
        if path.exists():
            path.unlink()
            return True
    return False


def load_cached(asin: str, marketplace_id: str = "ALL") -> Optional[dict]:
    """
    Load cached scrape result without hitting CSI.
    Prefers ALL-marketplace cache; falls back to single-marketplace.
    """
    asin = asin.strip().upper()
    for suffix in ("ALL", marketplace_id, "1"):
        path = CACHE_DIR / f"{asin}_{suffix}.json"
        if path.exists():
            with open(path, "r", encoding="utf-8") as fh:
                return json.load(fh)
    return None


def list_cached() -> list:
    """List all cached ASINs: [{asin, marketplace_id, path}]"""
    out = []
    for p in CACHE_DIR.glob("*.json"):
        parts = p.stem.split("_", 1)
        if len(parts) == 2:
            out.append({"asin": parts[0], "marketplace_id": parts[1], "path": str(p)})
    return out


# ---------------------------------------------------------------------------
# SDS language -> CSI locale tag map (used by sds_validator.py)
# ---------------------------------------------------------------------------

SDS_LANG_TO_CSI_TAGS: dict = {
    "en": ["en_US", "en_GB", "en_CA", "en_AU", "en_IN"],
    "de": ["de_DE"],
    "fr": ["fr_FR", "fr_CA"],
    "es": ["es_ES", "es_US", "es_MX"],
    "pt": ["pt_BR", "pt_PT"],
    "it": ["it_IT"],
    "nl": ["nl_NL"],
    "pl": ["pl_PL"],
    "ja": ["ja_JP"],
    "ko": ["ko_KR"],
    "zh": ["zh_CN", "zh_TW"],
    "ar": ["ar_AE"],
    "he": ["he_IL"],
    "hi": ["hi_IN"],
    "sv": ["sv_SE"],
    "da": ["da_DK"],
    "fi": ["fi_FI"],
    "nb": ["nb_NO"],
    "tr": ["tr_TR"],
    "cs": ["cs_CZ"],
    "ro": ["ro_RO"],
    "hu": ["hu_HU"],
    "th": ["th_TH"],
}


def get_csi_tags_for_lang(lang_code: str) -> list:
    """
    Map a 2-char SDS language code (e.g. 'de') to CSI locale tags.
    Falls back to constructing a plausible tag for unknown codes.
    """
    code = lang_code.strip().lower()
    if code in SDS_LANG_TO_CSI_TAGS:
        return SDS_LANG_TO_CSI_TAGS[code]
    return [f"{code}_{code.upper()}"]


# ---------------------------------------------------------------------------
# CLI smoke-test
# ---------------------------------------------------------------------------


# ===========================================================================
# SDS VALIDATOR
# ===========================================================================

# Phase 1 scope: pick the correct SDS for an ASIN. Set to False to also run
# the downstream IFC classification checks (not validated against current SOP yet).
PHASE1_SELECTION_ONLY = True

# When the hallucination guard discards a fabricated date or identity field,
# refuse to return VALID for that file. A false VALID is the expensive error
# here: it puts the wrong SDS on a hazmat ASIN. Set False to only warn.
DOWNGRADE_ON_UNVERIFIED = True

# ── CSI attribute names used for "is this SDS for THIS product?" ──────────
# Verified against a live simple_product_data_view dump. Two traps:
#   * "brand_name" does not exist -- the attribute is "brand".
#   * "external_product_id" is frequently absent; the UPC/EAN is in
#     "ean" / "gtin". Omitting those means the SOP's UPC comparison
#     silently never runs.
CSI_TITLE_ATTRS = [
    "item_name", "deprecated_display_item_name", "set_name",
    "title_differentiation",
]
CSI_BRAND_ATTRS = [
    "brand", "manufacturer", "vendor_name", "item_name",
]
CSI_CODE_ATTRS = [
    "ean", "gtin", "part_number", "model_number", "model_name",
    "matching_part_number", "external_product_id",
]

SOURCE_INTERNAL = "internal"   # Files sourced from internal content management system
SOURCE_TT       = "tt"         # Attached in TT -> UTC_IF on fail
SOURCE_SUPPLIER = "supplier"   # Pandash/SC/VC/Asha/etc -> U_A/U_B code

# ---------------------------------------------------------------------------
# UTC codes (Section 7)
# ---------------------------------------------------------------------------
UTC_IF       = "UTC_IF"
UTC_DATE     = "U_B_IFC_Date"
UTC_16SEC    = "U_B_SDS_16sec"
UTC_A_IFC    = "U_A_IFC"
UTC_BRAND    = "U_B_IFC_Brandmismatch"
UTC_HCODE    = "U_B_IFC_Hcode"         # 2020-2021 SDS missing H-phrase
UTC_IFC      = "U_B_IFC"              # essential oil: wrong oil or missing FP
UTC_PHYS     = "U_B_IFC_Physical_State"
UTC_PICTO    = "U_B_IFC_Pictogram"
UTC_DP       = "U_B_SDS_DP_Conflict"
UTC_UC_SDS   = "U_B_UC_SDS"
UTC_FPBP     = "U_B_IFC_FP/BP"         # Class 3: BOTH FP and BP missing
UTC_FP       = "U_B_IFC_FP"            # Class 3/4: only FP missing
UTC_CCP      = "U_B_IFC_CCP"           # ingredient concentration exceeds Appendix A

DIRECT_INVALID_CODES = {
    UTC_DATE, UTC_16SEC, UTC_A_IFC, UTC_BRAND, UTC_HCODE, UTC_IFC,
    UTC_PHYS, UTC_PICTO, UTC_DP,
}
EXTRACTION_REQUIRED_CODES = {UTC_FPBP, UTC_FP, UTC_CCP}

# SOP Section 7 priority order. UTC_IF must be present and must come first,
# otherwise a Note D exemption sheet fails with no code attached.
UTC_PRIORITY_ORDER = [
    UTC_IF,
    UTC_DATE, UTC_16SEC, UTC_A_IFC, UTC_BRAND, UTC_HCODE, UTC_IFC,
    UTC_PHYS, UTC_PICTO, UTC_DP, UTC_UC_SDS, UTC_FPBP, UTC_FP, UTC_CCP,
]

# Must match the ifc_document_type values the extraction prompt asks for.
DOCTYPE_SDS         = "SDS"
DOCTYPE_DECLARATION = "SDS_Declaration"
DOCTYPE_EXEMPTION   = "Exemption_sheet"
DOCTYPE_LABEL       = "Label_image"
DOCTYPE_TDS         = "TDS"
DOCTYPE_COA         = "COA"
DOCTYPE_OTHER       = "Other"

# SOP 4.3.1 date cutoffs:
#   before 2020        -> U_B_IFC_Date (not selectable)
#   2020 through 2021  -> selectable only if Section 2/14 carries an H-phrase (SOP 4.3.4)
#   2022 or later      -> selectable
SDS_YEAR_MIN        = 2020   # below this -> invalid
SDS_YEAR_OK_FROM    = 2022   # at/above this -> valid outright

DATE_PRE_2020  = "pre_2020"
DATE_2020_2021 = "2020_2021"
DATE_2022_PLUS = "2022_plus"
DATE_FUTURE    = "future"
DATE_MISSING   = "missing"

# Date fields accepted as evidence of the SDS date, in order of authority.
# A revision date wins over an issue date, which wins over a print date.
ACCEPTED_DATE_FIELDS = (
    ("revision_date", "revision date"),
    ("issue_date",    "issue date"),
    ("print_date",    "print date"),
)

HAZMAT_KEYWORDS = {
    "alcohol", "ethanol", "isopropyl", "acetone", "methanol", "xylene",
    "toluene", "hydrogen peroxide", "sodium hydroxide", "hydrochloric",
    "acetic acid", "butyl acetate", "ethyl acetate", "propanol",
}


# ---------------------------------------------------------------------------
# Data classes
# ---------------------------------------------------------------------------

@dataclass
class SDSCheckResult:
    check_name: str
    passed: bool
    utc_code: Optional[str] = None
    rationale: str = ""
    confidence: float = 1.0
    meta: dict = field(default_factory=dict)
    def __bool__(self): return self.passed


@dataclass
class ValidationResult:
    filename: str
    verdict: str = "NEEDS_REVIEW"
    primary_utc: Optional[str] = None
    all_failing: list = field(default_factory=list)
    checks: list = field(default_factory=list)
    upload_source: str = SOURCE_SUPPLIER
    overall_confidence: float = 0.0
    notes: list = field(default_factory=list)
    extraction_required: bool = False
    date_range: str = DATE_MISSING
    sds_date: Optional[str] = None   # "YYYY-MM-DD", for newest-wins selection
    extraction_mode: str = ""        # "text" or "vision"
    sds_language:    str = ""        # 2-char ISO 639-1 code, e.g. "de", "tr"

    def effective_utc(self) -> Optional[str]:
        if self.verdict == "VALID": return None
        if self.upload_source in (SOURCE_INTERNAL, SOURCE_TT) and self.verdict == "INVALID":
            return UTC_IF
        return self.primary_utc

    def to_display_dict(self) -> dict:
        return {
            "file":                self.filename,
            "verdict":             self.verdict,
            "utc_code":            self.effective_utc() or "--",
            "confidence":          f"{self.overall_confidence:.0%}",
            "rationale":           "; ".join(self.notes[:2]),
            "extraction_required": "Yes" if self.extraction_required else "No",
            "date_range":          self.date_range,
            "extraction_mode":     self.extraction_mode,
            "sds_language":        self.sds_language,
        }


# ---------------------------------------------------------------------------
# Check functions
# ---------------------------------------------------------------------------

def check_file_type(extracted: dict) -> SDSCheckResult:
    """
    Is this file actually an SDS?

    ALLOWLIST, not a denylist: only a real SDS passes. The prompt can return
    TDS, COA, Label_image, SDS_Declaration or Other, and none of those is a
    selectable SDS -- a Technical Data Sheet in particular looks similar
    enough that letting it through silently would be the worst outcome.

    Note D: an exemption sheet attached where an SDS is required -> UTC_IF.
    An SDS_Declaration is the re-seller confirmation of 4.4.5 -- a supporting
    document, never the SDS itself.
    """
    doc_type = extracted.get("ifc_document_type") or DOCTYPE_OTHER
    conf     = extracted.get("doc_type_confidence", 0.75)

    if doc_type == DOCTYPE_EXEMPTION:
        return SDSCheckResult("File type", False, UTC_IF,
            "Exemption sheet attached -- SDS required (Note D).", 0.90,
            {"ifc_document_type": doc_type})

    if doc_type == DOCTYPE_DECLARATION:
        return SDSCheckResult("File type", False, UTC_A_IFC,
            "SDS Declaration is a supporting document, not an SDS.", conf,
            {"ifc_document_type": doc_type})

    if doc_type != DOCTYPE_SDS:
        return SDSCheckResult("File type", False, UTC_A_IFC,
            f"File is not an SDS (detected: {doc_type}).", conf,
            {"ifc_document_type": doc_type})

    # Declared SDS, but the model's own boolean disagrees -> don't guess.
    if extracted.get("is_sds") is False:
        return SDSCheckResult("File type", False, UTC_A_IFC,
            "Document type reported as SDS but is_sds=False -- ambiguous.",
            min(conf, 0.60), {"ifc_document_type": doc_type})

    return SDSCheckResult("File type", True, confidence=conf,
        meta={"ifc_document_type": doc_type})


def check_date(extracted: dict) -> SDSCheckResult:
    """
    SOP 4.4.2 -- year-cutoff date logic.
    before 2020 -> U_B_IFC_Date; 2020-2021 -> triggers H-phrase check;
    2022 or later -> valid; future-dated -> invalid.
    Revision, issue or print date are all accepted (revision wins).
    Returns meta[date_range] so validate() decides whether to run check_h_codes().
    """
    today = date.today()

    # Revision, issue and print date are all acceptable evidence of the SDS
    # date. Collect every one present, then use the highest-authority
    # (earliest in ACCEPTED_DATE_FIELDS) date that is not in the future.
    parsed, future, unparsed = [], [], []
    for key, label in ACCEPTED_DATE_FIELDS:
        raw = str(extracted.get(key) or "").strip()
        if not raw:
            continue
        dt = _parse_date(raw)
        if dt is None:
            unparsed.append(f"{label} {raw!r}")
        elif dt > today:
            future.append((dt, label))
        else:
            parsed.append((dt, label))

    if not parsed:
        # Every date on the document is in the future -> genuine defect.
        if future:
            dt, label = future[0]
            return SDSCheckResult("SDS date", False, UTC_DATE,
                f"SDS {label} {dt} is in the future.", 0.98,
                {"date_range": DATE_FUTURE})
        if unparsed:
            return SDSCheckResult("SDS date", False, UTC_DATE,
                f"Could not parse SDS date ({', '.join(unparsed)}).", 0.75,
                {"date_range": DATE_MISSING})
        return SDSCheckResult("SDS date", False, UTC_DATE,
            "No revision, issue or print date found.", 0.95,
            {"date_range": DATE_MISSING})

    # Priority: revision_date > issue_date > print_date (print only as last resort).
    # parsed is in ACCEPTED_DATE_FIELDS order, so parsed[0] is highest authority.
    sds_date, used_label = parsed[0]
    # Print date is the weakest evidence of when the SDS was authored.
    conf = 0.90 if used_label == "print date" else 0.98
    meta = {"date_range": None, "date_field": used_label, "sds_date": str(sds_date)}

    year = sds_date.year
    if year < SDS_YEAR_MIN:
        meta["date_range"] = DATE_PRE_2020
        return SDSCheckResult("SDS date", False, UTC_DATE,
            f"SDS {used_label} {sds_date} is before {SDS_YEAR_MIN}.", conf, meta)
    if year < SDS_YEAR_OK_FROM:
        meta["date_range"] = DATE_2020_2021
        return SDSCheckResult("SDS date", True,
            rationale=(f"SDS {used_label} {sds_date} "
                       f"({SDS_YEAR_MIN}-{SDS_YEAR_OK_FROM - 1}): "
                       f"H-phrase check required."),
            confidence=conf, meta=meta)
    meta["date_range"] = DATE_2022_PLUS
    return SDSCheckResult("SDS date", True,
        rationale=f"SDS {used_label} {sds_date} ({SDS_YEAR_OK_FROM}+).",
        confidence=conf, meta=meta)


def check_16_sections(extracted: dict) -> SDSCheckResult:
    """U_B_SDS_16sec -- must have all 16 GHS sections."""
    section_count    = extracted.get("section_count", 0)
    sections_present = extracted.get("sections_present", [])
    required = set(range(1, 17))
    found    = {int(s) for s in sections_present if str(s).isdigit()}
    missing  = required - found
    # Trust sections_present over section_count when they conflict
    actual_count = len(found) if found else section_count
    if actual_count < 16 or missing:
        missing_str = ", ".join(str(s) for s in sorted(missing)) if missing else "unknown"
        return SDSCheckResult("16-section check", False, UTC_16SEC,
            f"SDS has {actual_count} of 16 sections; missing: {missing_str}.", 0.90)
    return SDSCheckResult("16-section check", True, confidence=0.90)


def check_product_title(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """SOP 4.4.4.1 -- SDS Section 1 product title vs CSI item_name."""
    sds_title = (extracted.get("product_name") or "").strip()
    if not sds_title:
        return SDSCheckResult("Product title", True, confidence=0.5)
    csi_titles = _get_csi_values(csi_data, CSI_TITLE_ATTRS)
    if not csi_titles:
        return SDSCheckResult("Product title", True, confidence=0.5)
    if _fuzzy_brand_match(sds_title, csi_titles):
        return SDSCheckResult("Product title", True, confidence=0.85)
    return SDSCheckResult("Product title", False, UTC_A_IFC,
        f"SDS title {sds_title[:60]!r} not found in CSI item_name.", 0.80)


def check_product_code(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """
    SOP 4.4.4.2 -- UPC/SKU/model comparison.
    Case-insensitive, ignore hyphens/spaces. At least 1 code must match.
    """
    sds_codes = extracted.get("product_codes", [])
    # Real CSI attribute names (verified against a live ASIN). Note that
    # "external_product_id" is often absent -- the UPC/EAN lives in `ean`
    # and `gtin`, which SOP 4.4.4.2 Step 2 is explicitly about.
    csi_codes = _get_csi_values(csi_data, CSI_CODE_ATTRS)
    if not sds_codes:
        return SDSCheckResult("Product code", True, confidence=0.6, rationale="No codes in SDS -- skipped.")
    if not csi_codes:
        return SDSCheckResult("Product code", True, confidence=0.6, rationale="No codes in CSI -- skipped.")
    def norm(s): return re.sub(r"[-\s]", "", str(s)).lower()
    sds_norm = {norm(c) for c in sds_codes if c}
    csi_norm = {norm(c) for c in csi_codes if c}
    if sds_norm & csi_norm:
        return SDSCheckResult("Product code", True, confidence=0.92)
    return SDSCheckResult("Product code", False, UTC_A_IFC,
        f"SDS codes {list(sds_codes)[:3]} not in CSI codes {list(csi_codes)[:3]}.", 0.88)


def check_brand_match(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """SOP 4.4.5 -- Brand/manufacturer: SDS Sec 1 vs DPI. Case-insensitive."""
    sds_brand = (extracted.get("brand_name")        or "").strip()
    sds_mfr   = (extracted.get("manufacturer_name") or "").strip()
    sds_prod  = (extracted.get("product_name")      or "").strip()
    csi_brands = _get_csi_values(csi_data, CSI_BRAND_ATTRS)
    if not sds_brand and not sds_mfr:
        return SDSCheckResult("Brand match", False, UTC_BRAND,
            "No brand/manufacturer in SDS Section 1.", 0.80)
    # Skip check if CSI has no brand data — cannot make a determination
    if not csi_brands:
        return SDSCheckResult("Brand match", True, confidence=0.5,
            rationale="No brand data in CSI — brand check skipped.")
    for cand in filter(None, [sds_brand, sds_mfr, sds_prod]):
        if _fuzzy_brand_match(cand, csi_brands):
            return SDSCheckResult("Brand match", True, confidence=0.88)
    return SDSCheckResult("Brand match", False, UTC_BRAND,
        f"SDS brand {sds_brand or sds_mfr!r} not in CSI: {list(csi_brands)[:4]}.", 0.85)



def check_h_codes(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """
    SOP 4.4.2 (2020-2021 dated SDS ONLY) -- Section 2/14 must contain H-phrase/H-code.
    R-phrases alone not acceptable. Exception: Class 9 / UN3077 / UN3082 / non-hazmat.
    NOTE: Only called by SDSValidator.validate() when date_range == DATE_2020_2021.
    """
    h2  = extracted.get("h_codes_in_sec2",  [])
    h14 = extracted.get("h_codes_in_sec14", [])
    hall = extracted.get("h_codes", [])
    hazard_class = (extracted.get("hazard_class") or "").lower()
    all_h = set(h2) | set(h14) | set(hall)
    h_only = {c for c in all_h if re.match(r"^H\d{3}$", c, re.IGNORECASE)}
    non_haz = ("non-hazmat", "non hazmat", "not hazmat", "class 9", "9",
               "un3077", "un3082", "na1993", "non-regulated")
    if any(k in hazard_class for k in non_haz):
        return SDSCheckResult("H-code (2020-2021)", True, confidence=0.85,
            rationale="Non-hazmat/Class 9 exception.")
    if not h_only:
        return SDSCheckResult("H-code (2020-2021)", False, UTC_HCODE,
            "2020-2021 SDS: no GHS H-codes in Sec 2/14 (R-phrases not accepted).", 0.88)
    return SDSCheckResult("H-code (2020-2021)", True, confidence=0.88,
        rationale=f"H-codes found: {sorted(h_only)[:5]}.")


def check_essential_oil(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """SOP 4.4.9 / Sec 7 -- U_B_IFC for essential oil products."""
    is_eo = extracted.get("is_essential_oil", False)
    if not is_eo:
        return SDSCheckResult("Essential oil", True, confidence=1.0)
    fp = extracted.get("flash_point_f") or extracted.get("flash_point_c")
    if fp is None:
        return SDSCheckResult("Essential oil", False, UTC_IFC,
            "Essential oil SDS: Flash Point missing.", 0.88)
    sds_product = (extracted.get("product_name") or "").lower()
    csi_items   = _get_csi_values(csi_data, ["item_name", "bullet_point"])
    csi_text    = " ".join(csi_items).lower()
    if sds_product and csi_text and not _any_token_overlap(sds_product, csi_text, 1):
        return SDSCheckResult("Essential oil", False, UTC_IFC,
            f"Essential oil SDS names different oil: {sds_product[:50]!r} vs DPI.", 0.78)
    return SDSCheckResult("Essential oil", True, confidence=0.82)


def check_physical_state(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """SOP 4.4.6 -- Physical state Sec 9 vs product. Exception: density issue products."""
    sds_state = (extracted.get("physical_state") or "").lower()
    if not sds_state:
        return SDSCheckResult("Physical state", False, UTC_PHYS,
            "Physical state missing from SDS Section 9 and Section 1.", 0.80)
    DENSITY_EX = {"paste", "gel", "cream", "lube", "ointment", "silicone",
                  "putty", "lotion", "serum", "balm"}
    if any(t in sds_state for t in DENSITY_EX):
        return SDSCheckResult("Physical state", True, confidence=0.78,
            rationale="Density issue product -- mismatch ignored per SOP.")
    csi_binding = " ".join(_get_csi_values(csi_data, ["binding"])).lower()
    LIQUID_B = {"liquid", "solution", "emulsion", "suspension"}
    SOLID_B  = {"solid", "powder", "granule", "tablet", "pellet"}
    csi_liq  = any(b in csi_binding for b in LIQUID_B)
    csi_sol  = any(b in csi_binding for b in SOLID_B)
    if csi_liq and "liquid" not in sds_state and "solution" not in sds_state:
        return SDSCheckResult("Physical state", False, UTC_PHYS,
            f"CSI binding implies liquid; SDS state is {sds_state!r}.", 0.75)
    if csi_sol and sds_state in ("liquid", "solution"):
        return SDSCheckResult("Physical state", False, UTC_PHYS,
            f"CSI binding implies solid; SDS state is {sds_state!r}.", 0.75)
    return SDSCheckResult("Physical state", True, confidence=0.75)


def check_pictograms(extracted: dict) -> SDSCheckResult:
    """SOP 4.4.7.1.1.1 -- H-codes present but no GHS pictograms in Sec 2."""
    if extracted.get("h_codes") and extracted.get("has_pictograms") is False:
        return SDSCheckResult("Pictogram", False, UTC_PICTO,
            "H-codes present but no GHS pictograms in SDS Section 2.", 0.78)
    return SDSCheckResult("Pictogram", True, confidence=0.78)


def check_dp_conflict(extracted: dict, csi_data: dict) -> SDSCheckResult:
    """
    SOP 4.4.7.1.1.3 -- Ingredients conflict SDS vs DPI.
    Implements Scenario A/B decision table.
    Exception: if SDS Section 2/14 is hazmat -> comparison NOT required.
    """
    sds_ingredients = extracted.get("ingredients", [])
    dpi_vals   = _get_csi_values(csi_data, ["special_ingredients", "bullet_point"])
    sds_hazmat = bool(extracted.get("h_codes", []))
    # Exception: hazmat SDS -> skip
    if sds_hazmat:
        return SDSCheckResult("DP conflict", True, confidence=0.85,
            rationale="Hazmat SDS -- ingredient comparison not required (SOP exception).")
    sds_all    = [i.get("name", "") for i in sds_ingredients if isinstance(i, dict)]
    dpi_text   = " ".join(dpi_vals).lower()
    dpi_has_hm = any(k in dpi_text for k in HAZMAT_KEYWORDS)
    sds_has_hm = any(k in " ".join(sds_all).lower() for k in HAZMAT_KEYWORDS)
    if not sds_all and dpi_has_hm:
        return SDSCheckResult("DP conflict", False, UTC_DP,
            "SDS has no ingredients; DPI shows hazmat ingredient(s).", 0.78)
    if sds_all and not sds_has_hm and dpi_has_hm:
        return SDSCheckResult("DP conflict", False, UTC_DP,
            "SDS lists only non-hazmat ingredients; DPI shows hazmat ingredient(s).", 0.78)
    return SDSCheckResult("DP conflict", True, confidence=0.70)


def check_fp_bp(extracted: dict) -> SDSCheckResult:
    """
    SOP 4.4.7.1.2 / 4.4.7.1.3 -- FP/BP rules per hazard class.
    Class 3: FP<=100F valid; FP>100F -> UC_SDS; both missing -> FP/BP; only FP missing -> FP.
    Class 4: FP<100F valid; FP>=100F -> UC_SDS; FP missing -> FP.
    Non-hazmat liq: FP>100F valid; FP<=100F -> UC_SDS; missing -> valid.
    Non-hazmat sol: FP>200F valid; FP<=200F -> UC_SDS; missing -> valid.
    Open-cup preferred; range -> lowest value.
    """
    hazard_class = (extracted.get("hazard_class") or "").lower()
    fp_f = extracted.get("flash_point_f")
    fp_c = extracted.get("flash_point_c")
    bp_f = extracted.get("boiling_point_f")
    bp_c = extracted.get("boiling_point_c")
    if fp_f is None and fp_c is not None: fp_f = fp_c * 9/5 + 32
    if bp_f is None and bp_c is not None: bp_f = bp_c * 9/5 + 32
    has_fp = fp_f is not None
    has_bp = bp_f is not None

    is_class3  = "3" in hazard_class or "flammable liquid" in hazard_class
    is_class4  = "4" in hazard_class or "flammable solid" in hazard_class
    is_non_haz = any(x in hazard_class for x in
                     ("non-hazmat", "class 9", "not hazmat", "non-regulated"))

    if is_class3:
        if not has_fp and not has_bp:
            return SDSCheckResult("FP/BP", False, UTC_FPBP,
                "Class 3: both FP and BP missing.", 0.90)
        if not has_fp and has_bp:
            return SDSCheckResult("FP/BP", False, UTC_FP,
                "Class 3: only FP missing (BP present).", 0.90)
        if has_fp and fp_f > 100:
            return SDSCheckResult("FP/BP", False, UTC_UC_SDS,
                f"Class 3: FP {fp_f:.1f}F > 100F.", 0.92)
        return SDSCheckResult("FP/BP", True, confidence=0.90)

    if is_class4:
        if not has_fp:
            return SDSCheckResult("FP/BP", False, UTC_FP,
                "Class 4: FP missing.", 0.88)
        if has_fp and fp_f >= 100:
            return SDSCheckResult("FP/BP", False, UTC_UC_SDS,
                f"Class 4: FP {fp_f:.1f}F >= 100F.", 0.88)
        return SDSCheckResult("FP/BP", True, confidence=0.88)

    if is_non_haz:
        phys_state = (extracted.get("physical_state") or "").lower()
        is_solid   = phys_state in ("solid", "powder", "granule")
        threshold  = 200 if is_solid else 100
        if has_fp and fp_f <= threshold:
            return SDSCheckResult("FP/BP", False, UTC_UC_SDS,
                f"Non-hazmat: FP {fp_f:.1f}F <= {threshold}F threshold.", 0.85)
        return SDSCheckResult("FP/BP", True, confidence=0.80)

    return SDSCheckResult("FP/BP", True, confidence=0.50,
        rationale="Hazard class unknown -- FP/BP rules not applied.")


# ---------------------------------------------------------------------------
# Main validator
# ---------------------------------------------------------------------------

class SDSValidator:
    def __init__(self, csi_data: dict): self.csi_data = csi_data

    def validate(self, extracted: dict, filename: str,
                 upload_source: str = SOURCE_SUPPLIER) -> ValidationResult:
        """
        Run the SOP checks needed to decide whether this file is the right
        SDS for the ASIN.

        PHASE 1 = SDS SELECTION ONLY. The question answered here is
        "is this an SDS, is it for THIS product, and is it usable?" --
        not "what IFC class is the product?".

        The downstream classification checks (H-codes, essential oil,
        physical state, pictograms, DP conflict, FP/BP) are defined in this
        file but switched off via PHASE1_SELECTION_ONLY, because they answer
        a different question and several need DPI images the tool cannot see.
        """
        result = ValidationResult(filename=filename, upload_source=upload_source)
        file_type_check = check_file_type(extracted)

        # If it is not an SDS, every later check is meaningless -- and worse,
        # the date check would outrank it in UTC_PRIORITY_ORDER and report
        # "SDS is not dated" as the headline for a document that is not an
        # SDS at all. Stop here.
        if not file_type_check.passed:
            result.checks = [file_type_check]
            result.all_failing = [file_type_check.utc_code]
            result.primary_utc = file_type_check.utc_code
            result.verdict = "INVALID"
            result.notes = [file_type_check.rationale]
            result.overall_confidence = file_type_check.confidence
            return result

        date_check      = check_date(extracted)
        date_range      = date_check.meta.get("date_range", DATE_MISSING)
        result.date_range = date_range
        result.sds_date   = date_check.meta.get("sds_date")
        checks = [file_type_check, date_check]

        # A file with no usable date, a future date, or a pre-2020 date is
        # already unselectable -- stop here.
        if date_range not in (DATE_PRE_2020, DATE_MISSING, DATE_FUTURE):
            checks += [
                # Is it a compliant SDS?
                check_16_sections(extracted),
                # Is it for THIS product?
                check_product_title(extracted, self.csi_data),
                check_product_code(extracted, self.csi_data),
                check_brand_match(extracted, self.csi_data),
            ]
            # 2020-2021 SDS must carry an H-phrase to be usable at all.
            if date_range == DATE_2020_2021:
                checks.append(check_h_codes(extracted, self.csi_data))

            if not PHASE1_SELECTION_ONLY:
                checks += [
                    check_essential_oil(extracted, self.csi_data),
                    check_physical_state(extracted, self.csi_data),
                    check_pictograms(extracted),
                    check_dp_conflict(extracted, self.csi_data),
                    check_fp_bp(extracted),
                ]
        result.checks = checks
        failing = [c for c in checks if not c.passed and c.utc_code]
        result.all_failing = [c.utc_code for c in failing]
        for utc in UTC_PRIORITY_ORDER:
            if utc in result.all_failing:
                result.primary_utc = utc
                break
        result.extraction_required = bool(
            result.primary_utc and result.primary_utc in EXTRACTION_REQUIRED_CODES)
        result.overall_confidence = (sum(c.confidence for c in checks) / len(checks)) if checks else 0.0
        if failing:
            result.verdict = "INVALID"
            result.notes = [c.rationale for c in failing]
        elif result.overall_confidence < 0.70:
            result.verdict = "NEEDS_REVIEW"
            result.notes = ["Low confidence -- manual review recommended."]
        else:
            result.verdict = "VALID"
        return result


def select_best_sds(results: list) -> Optional[ValidationResult]:
    """
    Pick the SDS to use.

    Selection criteria: when more than one compliant SDS is available, use the
    NEWEST by created/revised date -- not the one the tool happens to be
    most confident about. Confidence is only the tie-breaker (equal or
    missing dates).
    """
    def rank(r):
        return (_parse_date(r.sds_date) or date.min, r.overall_confidence)

    valid = [r for r in results if r.verdict == "VALID"]
    if valid:
        return max(valid, key=rank)
    review = [r for r in results if r.verdict == "NEEDS_REVIEW"]
    if review:
        return max(review, key=rank)
    return None


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _parse_date(date_str: str) -> Optional[date]:
    for fmt in ("%Y-%m-%d","%d/%m/%Y","%m/%d/%Y","%d-%m-%Y",
                 "%Y/%m/%d","%d.%m.%Y","%B %d, %Y","%d %B %Y"):
        try: return datetime.strptime(date_str.strip(), fmt).date()
        except ValueError: continue
    m = re.search(r"\b(20\d{2})\b", date_str)
    if m:
        try: return date(int(m.group(1)), 1, 1)
        except ValueError: pass
    return None


def _get_csi_values(csi_data: dict, attr_names: list) -> list:
    attrs = csi_data.get("attributes", {})
    values = []
    for attr in attr_names:
        if attr in attrs:
            for lang_vals in attrs[attr].values():
                values.extend(lang_vals)
    return values


# \w is Unicode-aware in Python 3, so this tokenises Arabic, Hebrew, CJK and
# Cyrillic as well as Latin. An ASCII-only class such as [a-z0-9] silently
# produces an EMPTY token set for any non-Latin script, which makes every
# comparison fail -- fatal when multilingual SDS are in scope.
_TOKEN_RE = re.compile(r"\w{3,}", re.UNICODE)


def _tokens(text: str) -> set:
    return set(_TOKEN_RE.findall(text.lower()))


def _fuzzy_brand_match(sds_val: str, csi_values: list) -> bool:
    """
    Loose identity match between one SDS value and the CSI values.

    Matches on substring, on one distinctive shared token (4+ chars, which a
    brand name like "gyeon" or Arabic "جيون" satisfies), or on two shared
    tokens of any length. The single-distinctive-token rule exists because a
    translated title may share only the brand with the CSI title.
    """
    sds_lower = sds_val.lower().strip()
    if not sds_lower:
        return False
    st = _tokens(sds_lower)
    for csi_val in csi_values:
        csi_lower = (csi_val or "").lower().strip()
        if not csi_lower:
            continue
        if sds_lower in csi_lower or csi_lower in sds_lower:
            return True
        shared = st & _tokens(csi_lower)
        if any(len(t) >= 4 for t in shared) or len(shared) >= 2:
            return True
    return False


def _any_token_overlap(text_a: str, text_b: str, min_tokens: int = 1) -> bool:
    return len(_tokens(text_a) & _tokens(text_b)) >= min_tokens


# ===========================================================================
# NOVA SDS PARSER
# ===========================================================================

# AI completion API endpoint and model — set via environment variables.
# AI_API_URL : your LLM-compatible chat completions endpoint.
# AI_MODEL   : model name accepted by that endpoint.
NOVA_URL   = os.environ.get("AI_API_URL",   "https://your-ai-api.example.com/v1/chat/completions")
NOVA_MODEL = os.environ.get("AI_MODEL",     "your-model-name")
NOVA_TIMEOUT = 60
NOVA_VISION_TIMEOUT = 180      # image payloads are slower than text

# ── Vision / OCR fallback tuning ───────────────────────────────────────────
# Extraction pipeline for unusable text layers:
#   1. pdfplumber  — digital text layer (+ camelot table supplement)
#   2. PaddleOCR   — local OCR on PyMuPDF-rasterised pages (OpenCV preprocess)
#   3. Nova vision — cloud fallback when PaddleOCR unavailable / fails
CID_RATIO_THRESHOLD = 0.30     # >30% unmapped glyph chars -> unusable
MIN_USABLE_CHARS    = 50       # <50 chars of text -> treat as empty/scanned

# Real SDS are 28k-40k chars. The old 12k budget cut out sections 7-15 and
# mid-document date footers, which made good files fail the 16-section check.
PROMPT_MAX_CHARS    = 24000
VISION_MAX_PAGES    = 6        # cap payload size
VISION_DPI          = 150      # legible for OCR without bloating base64

EXTRACTION_MODE_TEXT   = "text"
EXTRACTION_MODE_OCR    = "paddleocr"   # local PaddleOCR on rasterised pages
EXTRACTION_MODE_VISION = "vision"      # Nova cloud vision fallback


# ---------------------------------------------------------------------------
# Extraction prompt
# ---------------------------------------------------------------------------

EXTRACTION_PROMPT = """You are an expert chemist reviewing an IFC classification document.
Extract all fields below and return ONLY valid JSON. Null for missing; true/false for booleans.

DOCUMENT IDENTIFICATION:
  ifc_document_type   (string — pick EXACTLY ONE from the list below)
  is_sds              (boolean: true only for SDS/MSDS)
  doc_type_confidence (float 0.0-1.0)
  ocr_quality         (float 0.0-1.0: 1.0=clean digital text, 0.3=blurry scan/OCR artifacts)

  DOCUMENT TYPE RULES — use this decision order:
  "SDS"             = Safety Data Sheet or Material Safety Data Sheet (MSDS). MUST have:
                      (a) title/header containing "Safety Data Sheet", "MSDS", "Fiche de
                      données de sécurité", "Sicherheitsdatenblatt", "Ficha de Datos de
                      Seguridad", "Veiligheidsblad", "Scheda di sicurezza", or equivalent
                      in any language, AND/OR
                      (b) structured sections covering hazard identification, composition,
                      first-aid, fire-fighting, and an emergency telephone number.
                      BOTH old-format MSDS (9 sections) and GHS SDS (16 sections) = "SDS".
  "TDS"             = Technical Data Sheet / Product Data Sheet / Specification Sheet.
                      Contains product specs, application instructions, performance data.
                      NO emergency phone, NO hazard sections, NO GHS pictograms. Mark "TDS"
                      even if product is hazardous — TDS ≠ SDS.
  "COA"             = Certificate of Analysis. Batch/lot testing results, pass/fail values.
  "SDS_Declaration" = Single-page reseller/supplier declaration letter confirming
                      they are selling a third-party product (not the SDS itself).
  "Exemption_sheet" = Document declaring a product is non-hazardous or DG-exempt.
  "Label_image"     = Product label or packaging image only (no safety data sections).
  "Other"           = Any document that does not fit the above types.

PRODUCT IDENTITY (Section 1):
  product_name        (string or null)
  brand_name          (string or null: brand/trade name)
  manufacturer_name   (string or null)
  product_codes       (array of strings: UPC/EAN/GTIN/SKU/model/article/item numbers
                       identifying the PRODUCT. Look in Section 1, Section 16,
                       and the page header/footer.
                       DO NOT include CAS numbers (e.g. 108-88-3), EC/EINECS
                       numbers (203-625-9), Annex VI Index numbers
                       (601-021-00-3), REACH registration numbers, UN numbers,
                       H-codes, phone numbers or waste codes. If the product
                       code field is blank, return an empty array -- do not
                       substitute an ingredient identifier.)
  is_essential_oil    (boolean: true if product is an essential/fragrance/diffuser oil)

DATES (extract every one that appears; do not guess or invent dates):
  revision_date       (string YYYY-MM-DD: most recent revision/update/version date, or null)
  issue_date          (string YYYY-MM-DD: issue/issued/preparation/prepared/effective date, or null)
  print_date          (string YYYY-MM-DD: print/printed/printing date, or null)

  DATE EXTRACTION RULES:
  - Convert ALL date formats to YYYY-MM-DD. Dates appear in headers, footers, page 1, Section 1.
  - Regional formats: US manufacturer address -> MM/DD/YYYY; all other regions -> DD/MM/YYYY or DD.MM.YYYY.
  - Month names in other languages (convert to their number):
      Turkish:  Oca=1 Şub=2 Mar=3 Nis=4 May=5 Haz=6 Tem=7 Ağu=8 Eyl=9 Eki=10 Kas=11 Ara=12
      Slovak:   jan=1 feb=2 mar=3 apr=4 máj=5 jún=6 júl=7 aug=8 sep=9 okt=10 nov=11 dec=12
      Czech:    led=1 úno=2 bře=3 dub=4 kvě=5 čvn=6 čvc=7 srp=8 zář=9 říj=10 lis=11 pro=12
      German:   Jan=1 Feb=2 Mär=3 Apr=4 Mai=5 Jun=6 Jul=7 Aug=8 Sep=9 Okt=10 Nov=11 Dez=12
      French:   janv=1 févr=2 mars=3 avr=4 mai=5 juin=6 juil=7 août=8 sept=9 oct=10 nov=11 déc=12
      Spanish:  ene=1 feb=2 mar=3 abr=4 may=5 jun=6 jul=7 ago=8 sep=9 oct=10 nov=11 dic=12
      Polish:   sty=1 lut=2 mar=3 kwi=4 maj=5 cze=6 lip=7 sie=8 wrz=9 paź=10 lis=11 gru=12
      Italian:  gen=1 feb=2 mar=3 apr=4 mag=5 giu=6 lug=7 ago=8 set=9 ott=10 nov=11 dic=12
      Portuguese: jan=1 fev=2 mar=3 abr=4 mai=5 jun=6 jul=7 ago=8 set=9 out=10 nov=11 dez=12
  - 2-digit years: assume 20XX (e.g. 23 -> 2023) unless context clearly implies otherwise.
  - Do NOT invent dates; return null only if genuinely absent after searching the whole document.

SECTIONS:
  section_count       (integer: number of GHS sections 1-16 found)
  sections_present    (array of integers e.g. [1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16])

HAZARD INFO:
  h_codes             (array of strings: ALL H-codes anywhere e.g. ["H225","H315"])
  h_codes_in_sec2     (array of strings: H-codes specifically from Section 2)
  h_codes_in_sec14    (array of strings: H-codes specifically from Section 14)
  hazard_class        (string: e.g. "Class 3", "Class 9", "non-hazmat", or null)
  has_pictograms      (boolean or null: true if GHS pictograms described/named in Section 2)
  physical_state      (string: solid|liquid|gas|aerosol|paste|gel|cream or null)

PHYSICAL PROPERTIES (Section 9):
  flash_point_f       (float or null: flash point Fahrenheit -- PREFER F; convert from C if needed)
  flash_point_c       (float or null: Celsius only when no F value exists)
  boiling_point_f     (float or null: boiling point Fahrenheit)
  boiling_point_c     (float or null: Celsius only when no F value exists)

INGREDIENTS (Section 2/3):
  ingredients         (array: [{name: str, cas: str|null, percent: str|null, is_hazmat: bool}])

OTHER:
  sds_language        (string: 2-char ISO 639-1 language code)
  issues_found        (array of strings: notable problems spotted)

Respond with ONLY the JSON object. No markdown fence. No explanation.

--- DOCUMENT TEXT START ---
{text}
--- DOCUMENT TEXT END ---
"""

# Vision variant of the same schema — reuses EXTRACTION_PROMPT so the field
# list is defined exactly once. Only the document-delivery section differs.
VISION_PROMPT = (
    EXTRACTION_PROMPT.split("--- DOCUMENT TEXT START ---")[0].rstrip()
    + "\n\nThe document is attached as page images, one image per page, in "
      "order. Read them directly — the text layer is missing or corrupt, so "
      "transcribe what you see, including rotated, skewed or low-quality "
      "scans. Set ocr_quality to reflect how legible the pages actually were "
      "(1.0 = crisp, 0.3 = barely readable). If a field is genuinely "
      "illegible, return null rather than guessing.\n"
)


# ---------------------------------------------------------------------------
# Parser class
# ---------------------------------------------------------------------------

class NovaSDSParser:
    """
    Sends SDS text to Nova and returns a structured extraction dict.
    Handles multilingual SDS (Nova auto-detects language).
    """

    def __init__(self, api_key: str):
        self.api_key = api_key
        self._session = requests.Session()
        self._session.headers.update({
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        })

    def parse(self, text: str, filename: str = "") -> dict:
        """
        Extract SDS fields from raw text.

        Returns the extraction dict even on partial failure —
        failed fields default to None / empty list.
        """
        text_trimmed = self._smart_trim(text, max_chars=PROMPT_MAX_CHARS)

        # NOTE: use .replace(), not .format() — EXTRACTION_PROMPT contains
        # literal JSON braces (e.g. "{name: str, cas: ...}") that .format()
        # would parse as replacement fields and raise KeyError: 'name'.
        prompt = EXTRACTION_PROMPT.replace("{text}", text_trimmed)

        return self._complete(
            [{"role": "user", "content": prompt}],
            filename=filename,
            timeout=NOVA_TIMEOUT,
            mode=EXTRACTION_MODE_TEXT,
        )

def _detect_image_mime(blob: bytes) -> str:
    """Detect image MIME type from magic bytes; fallback to image/png."""
    if blob[:2] == b'\xff\xd8':
        return "image/jpeg"
    if blob[:8] == b'\x89PNG\r\n\x1a\n':
        return "image/png"
    if blob[:4] in (b'GIF8', b'GIF9'):
        return "image/gif"
    if blob[:4] == b'RIFF' and len(blob) > 12 and blob[8:12] == b'WEBP':
        return "image/webp"
    return "image/png"  # safe fallback


    def parse_images(self, images: list, filename: str = "") -> dict:
        """
        OCR path: send rasterised PDF pages to Nova as vision input.

        Used when pdfplumber cannot recover usable text — scanned image PDFs
        and PDFs with subsetted fonts that have no ToUnicode map. Nova 2 Lite
        is multimodal, so this is the same endpoint with image content blocks.
        """
        if not images:
            return self._fallback(filename, error="No page images to read",
                                  mode=EXTRACTION_MODE_VISION)

        content = [{"type": "text", "text": VISION_PROMPT}]
        for img in images[:VISION_MAX_PAGES]:
            mime = _detect_image_mime(img)
            b64  = base64.b64encode(img).decode("ascii")
            content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{b64}"},
            })

        return self._complete(
            [{"role": "user", "content": content}],
            filename=filename,
            timeout=NOVA_VISION_TIMEOUT,
            mode=EXTRACTION_MODE_VISION,
        )

    # ------------------------------------------------------------------
    # Shared request path
    # ------------------------------------------------------------------

    def _complete(self, messages: list, filename: str,
                  timeout: int, mode: str) -> dict:
        """POST to Nova, parse the JSON reply, fall back safely on any error."""
        payload = {
            "model": NOVA_MODEL,
            "messages": messages,
            "temperature": 0.1,
            "max_tokens": 2000,
        }

        try:
            resp = self._session.post(NOVA_URL, json=payload, timeout=timeout)
            resp.raise_for_status()
            raw = resp.json()
            content = raw["choices"][0]["message"]["content"].strip()
            extracted = self._parse_json(content)
        except requests.RequestException as exc:
            return self._fallback(filename, error=str(exc), mode=mode)
        except (KeyError, IndexError, TypeError, ValueError,
                json.JSONDecodeError) as exc:
            return self._fallback(filename, error=f"Response parse error: {exc}",
                                  mode=mode)

        # Normalise and validate field types
        extracted = self._normalise(extracted)
        extracted["filename"]        = filename
        extracted["extraction_mode"] = mode
        return extracted

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _smart_trim(text: str, max_chars: int) -> str:
        """
        Trim text to max_chars, keeping Section 1 (identity) and
        Section 2 (hazards) which are most critical for validation.
        """
        if len(text) <= max_chars:
            return text

        # Harvest date/identity lines from the WHOLE document first, so
        # trimming can never hide them, then keep a large head and tail.
        key = _harvest_key_lines(text)
        block = ("--- KEY LINES (collected from the whole document) ---\n"
                 + key + "\n--- END KEY LINES ---\n\n") if key else ""

        budget = max_chars - len(block)
        if budget < 2000:                      # pathological: key block huge
            return (block + text)[:max_chars]
        if len(text) <= budget:
            return block + text

        head_len = int(budget * 0.70)
        tail_len = budget - head_len - 16
        return block + text[:head_len] + "\n[...]\n" + text[-tail_len:]

    @staticmethod
    def _parse_json(content: str) -> dict:
        """Extract JSON from Nova response, handling markdown code fences."""
        content = re.sub(r"^```(?:json)?\s*", "", content, flags=re.MULTILINE)
        content = re.sub(r"\s*```$", "", content, flags=re.MULTILINE)
        return json.loads(content.strip())

    @staticmethod
    def _normalise(d: dict) -> dict:
        """Coerce field types from Nova output."""
        # Ensure list fields are lists
        for list_field in ("h_codes", "h_codes_in_sec2", "h_codes_in_sec14",
                           "sections_present", "issues_found", "product_codes",
                           "ingredients"):
            if not isinstance(d.get(list_field), list):
                d[list_field] = []

        # Coerce section_count
        try:
            d["section_count"] = int(d.get("section_count") or 0)
        except (TypeError, ValueError):
            d["section_count"] = 0

        # If sections_present is populated but section_count is 0, infer count
        if d["sections_present"] and d["section_count"] == 0:
            d["section_count"] = len(d["sections_present"])

        # Coerce is_sds
        if not isinstance(d.get("is_sds"), bool):
            dt = str(d.get("document_type", "")).lower()
            d["is_sds"] = "sds" in dt or "msds" in dt or "safety data" in dt

        # Coerce doc_type_confidence
        try:
            d["doc_type_confidence"] = float(d.get("doc_type_confidence", 0.85))
        except (TypeError, ValueError):
            d["doc_type_confidence"] = 0.85

        # Normalise h_codes to uppercase strings
        d["h_codes"] = [str(h).upper().strip() for h in d["h_codes"]]

        return d

    @staticmethod
    def _fallback(filename: str, error: str = "",
                  mode: str = EXTRACTION_MODE_TEXT) -> dict:
        """Return a minimal safe dict when Nova fails."""
        return {
            "filename":            filename,
            "extraction_mode":     mode,
            "ifc_document_type":   "Other",
            "document_type":       "unknown",
            "is_sds":              False,
            "doc_type_confidence": 0.0,
            "ocr_quality":         0.0,
            "product_name":        None,
            "brand_name":          None,
            "manufacturer_name":   None,
            "product_codes":       [],
            "is_essential_oil":    False,
            "revision_date":       None,
            "issue_date":          None,
            "print_date":          None,
            "section_count":       0,
            "sections_present":    [],
            "h_codes":             [],
            "h_codes_in_sec2":     [],
            "h_codes_in_sec14":    [],
            "hazard_class":        None,
            "physical_state":      None,
            "has_pictograms":      None,
            "flash_point_f":       None,
            "flash_point_c":       None,
            "boiling_point_f":     None,
            "boiling_point_c":     None,
            "ingredients":         [],
            "sds_language":        None,
            "issues_found":        [f"Nova extraction failed: {error}"],
            "_nova_error":         error,
        }


# ===========================================================================
# GUI
# ===========================================================================

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------

ORG  = "Amazon"
APP  = "MSDFileSelector"
SETTINGS = QSettings(ORG, APP)

def get_nova_key() -> str:
    return SETTINGS.value("nova_api_key", "")

def set_nova_key(key: str):
    SETTINGS.setValue("nova_api_key", key)

# ---------------------------------------------------------------------------
# Colour palette
# ---------------------------------------------------------------------------

CLR_VALID   = QColor("#d4edda")   # green tint
CLR_INVALID = QColor("#f8d7da")   # red tint
CLR_REVIEW  = QColor("#fff3cd")   # yellow tint
CLR_BEST    = QColor("#cce5ff")   # blue tint — recommended file
CLR_HEADER  = QColor("#343a40")

VERDICT_STYLE = {
    "VALID":        ("VALID ✓",        "#155724", "#d4edda"),
    "INVALID":      ("INVALID ✗",      "#721c24", "#f8d7da"),
    "NEEDS_REVIEW": ("REVIEW ⚠",       "#856404", "#fff3cd"),
}

# ---------------------------------------------------------------------------
# Worker threads
# ---------------------------------------------------------------------------

class ScrapeWorker(QThread):
    """Runs CSI scraping in background."""
    finished    = pyqtSignal(dict)
    error       = pyqtSignal(str)
    progress    = pyqtSignal(str)
    auth_needed = pyqtSignal(str)   # emitted when SSO login required

    def __init__(self, asin: str, marketplace_id: str = "ALL", force_refresh: bool = False):
        super().__init__()
        self.asin           = asin
        self.marketplace_id = marketplace_id   # kept for API compat; scrape_all ignores it
        self.force_refresh  = force_refresh
        self._auth_done     = threading.Event()

    def notify_auth_done(self):
        """Called from the main thread after the user logs in."""
        self._auth_done.set()

    def run(self):
        try:
            self.progress.emit("Connecting to CSI...")
            # Reuse the module-level shared scraper so the user only needs to
            # log in once per app run.  On auth failure the stale session is
            # dropped and rebuilt after the user completes SSO login.
            scraper = get_shared_scraper()
            self.progress.emit(f"Loading {self.asin} from CSI (all marketplaces)...")
            try:
                data = scraper.scrape_all(
                    self.asin,
                    force_refresh=self.force_refresh,
                    progress_cb=self.progress.emit,
                )
            except CSIAuthError:
                # Drop the stale session -- post-login Chrome cookies will be
                # picked up when get_shared_scraper() rebuilds the instance.
                reset_shared_scraper()
                try:
                    # Navigate to your SSO login page
                    scraper.driver.get(CATALOG_API_BASE.rstrip("/").rsplit(".", 2)[0].replace("your-catalog-system", "your-sso-login") + "/login?reauth=1")
                except Exception:
                    pass
                self.auth_needed.emit(
                    "Amazon login required.\n\n"
                    "Please log in to Amazon in the Chrome window that just opened,\n"
                    "then click OK to continue."
                )
                self._auth_done.wait(timeout=180)   # 3-min window
                self.progress.emit("Retrying with fresh session...")
                # Rebuild with post-login cookies and store as new shared instance
                scraper = get_shared_scraper()
                data = scraper.scrape_all(
                    self.asin,
                    force_refresh=True,
                    progress_cb=self.progress.emit,
                )
            self.finished.emit(data)
        except CSIAuthError as exc:
            # Auth failed even after retry -- don't cache a broken session
            reset_shared_scraper()
            self.error.emit(f"Login failed or timed out:\n{exc}")
        except CSIScraperError as exc:
            self.error.emit(f"Scrape failed:\n{exc}")
        except Exception as exc:
            self.error.emit(f"Unexpected error:\n{exc}")


class ValidateWorker(QThread):
    """Runs Nova extraction + SDS validation in background."""
    file_done = pyqtSignal(int, dict)   # (row_index, result_dict)
    finished  = pyqtSignal(list)        # list of ValidationResult
    error     = pyqtSignal(str)
    progress  = pyqtSignal(str)

    def __init__(self, files: list, csi_data: dict, nova_key: str):
        super().__init__()
        self.files    = files   # list of (filepath, upload_source)
        self.csi_data = csi_data
        self.nova_key = nova_key

    def run(self):
        # An exception escaping QThread.run() is an unhandled exception in a
        # C++ virtual override: PyQt5 calls qFatal()/abort() and the whole app
        # dies with no dialog. Keep everything below inside try/except.
        try:
            parser    = NovaSDSParser(self.nova_key)
            validator = SDSValidator(self.csi_data)
            results   = []

            for idx, (filepath, upload_source) in enumerate(self.files):
                fname = Path(filepath).name
                self.progress.emit(f"Processing {fname}...")

                try:
                    # ── Step 1: text layer via pdfplumber / python-docx ──
                    text = _extract_text(filepath)
                    unusable, reason = _text_is_unusable(text)
                    ext = Path(filepath).suffix.lower()

                    extracted  = None
                    vision_note = ""

                    # ── Step 2: OCR fallback ──
                    # PDFs: scanned, CID-garbage, or digit-stripped.
                    # DOCX: a scan pasted into Word (no text layer).
                    # Priority: PaddleOCR (local) → Nova vision (cloud).
                    if unusable and ext in (".pdf", ".docx", ".doc"):
                        self.progress.emit(
                            f"{fname}: no usable text ({reason}) — running OCR...")
                        images = (_pdf_to_images(filepath) if ext == ".pdf"
                                  else _docx_to_images(filepath))
                        if images:
                            # ── 2a: local PaddleOCR ──────────────────────────
                            self.progress.emit(
                                f"{fname}: trying PaddleOCR ({len(images)} page(s))...")
                            ocr_text = _ocr_with_paddleocr(images)
                            ocr_unusable, ocr_reason = _text_is_unusable(ocr_text)
                            if ocr_text and not ocr_unusable:
                                # PaddleOCR succeeded — parse as text
                                # Re-detect sections from OCR output
                                scanned_secs = _detect_sections(ocr_text)
                                extracted = parser.parse(ocr_text, filename=fname)
                                if extracted and scanned_secs:
                                    if len(scanned_secs) > len(
                                            extracted.get("sections_present") or []):
                                        extracted["sections_present"] = scanned_secs
                                        extracted["section_count"] = len(scanned_secs)
                                        extracted["_sections_source"] = "ocr_scan"
                                if extracted:
                                    extracted["extraction_mode"] = EXTRACTION_MODE_OCR
                                vision_note = (
                                    f"Read via PaddleOCR ({len(images)} page(s)) — "
                                    f"text layer unusable: {reason}.")
                            else:
                                # ── 2b: EasyOCR fallback ─────────────────────
                                self.progress.emit(
                                    f"{fname}: trying EasyOCR ({len(images)} page(s))...")
                                easy_text = _ocr_with_easyocr(images)
                                easy_unusable, easy_reason = _text_is_unusable(easy_text)
                                if easy_text and not easy_unusable:
                                    scanned_secs = _detect_sections(easy_text)
                                    extracted = parser.parse(easy_text, filename=fname)
                                    if extracted and scanned_secs:
                                        if len(scanned_secs) > len(
                                                extracted.get("sections_present") or []):
                                            extracted["sections_present"] = scanned_secs
                                            extracted["section_count"] = len(scanned_secs)
                                            extracted["_sections_source"] = "ocr_scan"
                                    if extracted:
                                        extracted["extraction_mode"] = "easyocr"
                                    vision_note = (
                                        f"Read via EasyOCR ({len(images)} page(s)) — "
                                        f"text layer unusable: {reason}.")
                                else:
                                    # ── 2c: Tesseract fallback ────────────────
                                    self.progress.emit(
                                        f"{fname}: trying Tesseract OCR...")
                                    tess_text = _ocr_with_tesseract(images)
                                    tess_unusable, tess_reason = _text_is_unusable(tess_text)
                                    if tess_text and not tess_unusable:
                                        scanned_secs = _detect_sections(tess_text)
                                        extracted = parser.parse(tess_text, filename=fname)
                                        if extracted and scanned_secs:
                                            if len(scanned_secs) > len(
                                                    extracted.get("sections_present") or []):
                                                extracted["sections_present"] = scanned_secs
                                                extracted["section_count"] = len(scanned_secs)
                                                extracted["_sections_source"] = "ocr_scan"
                                        if extracted:
                                            extracted["extraction_mode"] = "tesseract"
                                        vision_note = (
                                            f"Read via Tesseract OCR ({len(images)} page(s)) — "
                                            f"text layer unusable: {reason}.")
                                    else:
                                        # ── 2d: Nova vision (final fallback) ──
                                        self.progress.emit(
                                            f"{fname}: all local OCR failed — sending to Nova vision...")
                                        extracted = parser.parse_images(images, filename=fname)
                                        failed_ocr = ", ".join(
                                            x for x in [ocr_reason, easy_reason, tess_reason] if x)
                                        vision_note = (
                                            f"Read via Nova vision ({len(images)} page(s)) — "
                                            f"text layer unusable: {reason}."
                                            + (f" Local OCR failed: {failed_ocr}."
                                               if failed_ocr else ""))
                        else:
                            vision_note = (
                                f"Text layer unusable ({reason}) and page images "
                                f"could not be rendered (PyMuPDF missing or PDF damaged).")

                    # ── Step 3: normal text path ──
                    if extracted is None and not unusable:
                        # Screen out non-SDS documents before paying for a
                        # call and before sending the file to the API.
                        sds_like, why_not = looks_like_sds(text)
                        if not sds_like:
                            self.progress.emit(f"{fname}: not an SDS — skipped")
                            vr = ValidationResult(
                                filename=fname,
                                verdict="INVALID",
                                primary_utc=UTC_A_IFC,
                                upload_source=upload_source,
                            )
                            vr.notes.append(f"Not an SDS: {why_not}")
                            vr.overall_confidence = 0.95
                            vr.checks = [SDSCheckResult(
                                "File type", False, UTC_A_IFC, why_not, 0.95)]
                            results.append(vr)
                            self.file_done.emit(idx, vr.to_display_dict())
                            continue
                        extracted = parser.parse(text, filename=fname)

                    # ── Section count: regex over the full text is authoritative ──
                    # The prompt sees only a trimmed view so Nova both under- and
                    # over-reports sections. The regex runs over the FULL document
                    # and is cheap, so we always prefer it when it finds anything.
                    # If the regex finds nothing (non-Latin-alphabet doc where the
                    # section-word regex has no match), Nova's result is kept.
                    if extracted is not None and text and not unusable:
                        scanned = _detect_sections(text)
                        if scanned:
                            extracted["sections_present"] = scanned
                            extracted["section_count"]    = len(scanned)
                            extracted["_sections_source"] = "text_scan"

                        # ── Hallucination guard ──
                        # Re-check every remaining model claim against the
                        # source text and discard anything unprovable.
                        verify_extraction(extracted, text)

                    if extracted is None:
                        # Nothing readable by either route.
                        vr = ValidationResult(
                            filename=fname,
                            verdict="NEEDS_REVIEW",
                            primary_utc=UTC_A_IFC,
                            upload_source=upload_source,
                        )
                        vr.notes.append(vision_note or
                                        "Could not extract text from file.")
                        vr.overall_confidence = 0.0
                    else:
                        vr = validator.validate(extracted, filename=fname,
                                                upload_source=upload_source)
                        vr.extraction_mode = extracted.get("extraction_mode", "")
                        vr.sds_language    = (extracted.get("sds_language") or "").upper()[:5]
                        if vision_note:
                            vr.notes.append(vision_note)

                        # Report anything the hallucination guard discarded.
                        unver = extracted.get("_unverified") or []
                        if unver:
                            vr.notes.append(
                                f"⚠ {len(unver)} unverifiable field(s) discarded: "
                                + "; ".join(unver[:4])
                                + ("..." if len(unver) > 4 else ""))

                            # Discarding a fabricated value stops it matching,
                            # but the check then merely "skips" -- which can
                            # still read as VALID. Never report VALID off an
                            # extraction that contained invented identity or
                            # date data; make a human confirm it instead.
                            if (DOWNGRADE_ON_UNVERIFIED
                                    and vr.verdict == "VALID"
                                    and any(k in u for u in unver for k in
                                            ("date", "product_code",
                                             "brand_name", "manufacturer_name",
                                             "product_name"))):
                                vr.verdict = "NEEDS_REVIEW"
                                vr.notes.append(
                                    "Verdict held at NEEDS_REVIEW: identity or "
                                    "date fields were fabricated by the model.")
                        extr_mode = extracted.get("extraction_mode", "")
                        if extr_mode == EXTRACTION_MODE_VISION:
                            vr.notes.append(
                                "Read via Nova vision — field values could not be "
                                "re-checked against a text layer.")
                        elif extr_mode == EXTRACTION_MODE_OCR:
                            vr.notes.append(
                                "Read via PaddleOCR — verify extracted values manually.")
                        elif extr_mode == "easyocr":
                            vr.notes.append(
                                "Read via EasyOCR — verify extracted values manually.")
                        elif extr_mode == "tesseract":
                            vr.notes.append(
                                "Read via Tesseract OCR — verify extracted values manually.")
                        # OCR quality note (no confidence penalty — flag for manual review)
                        ocr_q = extracted.get("ocr_quality", 1.0)
                        if isinstance(ocr_q, (int, float)):
                            if ocr_q < 0.6:
                                vr.notes.append(f"⚠ Poor OCR quality ({ocr_q:.0%}) — please review manually.")
                            elif ocr_q < 0.8:
                                vr.notes.append(f"OCR quality moderate ({ocr_q:.0%}) — verify extracted data.")
                except Exception as exc:
                    # One bad file must not abort the remaining files.
                    vr = ValidationResult(
                        filename=fname,
                        verdict="NEEDS_REVIEW",
                        primary_utc=UTC_A_IFC,
                        upload_source=upload_source,
                    )
                    vr.notes.append(f"Processing error: {type(exc).__name__}: {exc}")
                    vr.overall_confidence = 0.0

                results.append(vr)
                self.file_done.emit(idx, vr.to_display_dict())

            self.finished.emit(results)

        except Exception as exc:
            self.error.emit(
                f"Validation failed:\n{type(exc).__name__}: {exc}\n\n"
                f"{traceback.format_exc()}"
            )


# ---------------------------------------------------------------------------
# Text extraction helpers
# ---------------------------------------------------------------------------

def _extract_text(filepath: str) -> str:
    ext = Path(filepath).suffix.lower()
    try:
        if ext == ".pdf":
            return _pdf_to_text(filepath)
        elif ext in (".docx", ".doc"):
            return _docx_to_text(filepath)
        else:
            return ""
    except Exception as exc:
        return f"[extraction error: {exc}]"


def _pdf_to_text(filepath: str) -> str:
    """
    Extract text from PDF.
    Pass 1: pdfplumber text layer (fast, accurate for digital PDFs).
    Pass 2: camelot stream/lattice table extraction — supplements pdfplumber
            for Section 3 (composition/CAS) and Section 9 (flash point etc.)
            which pdfplumber often returns as fragments or misses entirely.
    camelot is optional; any failure is silently skipped.
    """
    pages = []
    try:
        with pdfplumber.open(filepath) as pdf:
            for page in pdf.pages:
                t = page.extract_text()
                if t:
                    pages.append(t)
    except Exception:
        pass  # let _text_is_unusable catch empty result

    # ── camelot table supplement ──────────────────────────────────────────────
    # stream flavor uses pdfminer (no external binary); lattice needs cv2.
    table_lines = []
    try:
        import camelot
        tbls = None
        for flavor in ("stream", "lattice"):
            try:
                tbls = camelot.read_pdf(filepath, pages="all", flavor=flavor)
                if tbls and tbls.n > 0:
                    break
            except Exception:
                tbls = None
        if tbls and tbls.n > 0:
            for tbl in tbls:
                for _, row in tbl.df.iterrows():
                    cells = [str(c).strip() for c in row if str(c).strip()]
                    if cells:
                        table_lines.append(" | ".join(cells))
    except ImportError:
        pass  # camelot not installed — text-layer only
    except Exception:
        pass  # malformed PDF table — skip

    return "\n".join(pages + table_lines)


def _docx_to_text(filepath: str) -> str:
    """
    Read a .docx SDS.

    Paragraphs alone are not enough: Word-format SDS almost always put
    Section 3 (composition/CAS/%) and Section 9 (flash point, boiling point,
    physical state) inside TABLES. Reading only doc.paragraphs silently
    drops exactly the data the checks need.
    """
    if Path(filepath).suffix.lower() == ".doc":
        # python-docx reads OOXML .docx only.
        # Try mammoth for legacy binary .doc (pip install mammoth).
        try:
            import mammoth
            with open(filepath, "rb") as _fh:
                _res = mammoth.extract_raw_text(_fh)
            return _res.value or ""
        except ImportError:
            raise ValueError(
                "Legacy .doc requires mammoth — pip install mammoth")
        except Exception as _exc:
            raise ValueError(f"Could not read .doc: {_exc}")

    doc = docx.Document(filepath)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]

    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            # Collapse the repeated cells Word emits for merged ranges.
            deduped, prev = [], None
            for c in cells:
                if c != prev:
                    deduped.append(c)
                prev = c
            line = " | ".join(x for x in deduped if x)
            if line:
                parts.append(line)

    return "\n".join(parts)


def _docx_to_images(filepath: str) -> list:
    """
    Pull embedded images out of a .docx for the vision path.

    Covers the scanned-Word case: someone photographs or scans a paper SDS
    and pastes the image into a Word document, leaving no text layer.
    """
    if Path(filepath).suffix.lower() == ".doc":
        return []
    images = []
    try:
        doc = docx.Document(filepath)
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                try:
                    blob = rel.target_part.blob
                except Exception:
                    continue
                if blob and len(blob) > 8192:     # skip logos/icons
                    images.append(blob)
    except Exception:
        return images
    return images[:VISION_MAX_PAGES]


# ---------------------------------------------------------------------------
# Vision / OCR fallback
# ---------------------------------------------------------------------------

# pdfplumber renders glyphs with no ToUnicode entry as literal "(cid:123)".
_CID_RE = re.compile(r"\(cid:\d+\)")


def _cid_ratio(text: str) -> float:
    """
    Fraction of the text that is unmapped-glyph noise: "(cid:NN)" runs,
    U+FFFD replacement chars, and Private Use Area codepoints.
    """
    if not text:
        return 0.0
    noise = sum(len(m.group(0)) for m in _CID_RE.finditer(text))
    noise += sum(1 for ch in text
                 if ch == "\ufffd" or "\ue000" <= ch <= "\uf8ff")
    return noise / len(text)


def _is_char_scrambled(text: str) -> bool:
    """
    Detect glyph-encoding scrambled text: PDFs whose ToUnicode map assigns
    glyphs to wrong Unicode code points, producing doubled/permuted characters
    (e.g. 'SSEECCCITÓINO' instead of 'SECCIÓN').

    Seen on Amazon EU SDS translations where the supplier PDF uses a custom
    Type1/Type3 font with a broken ToUnicode CMap — pdfplumber extracts
    text successfully but it is unreadable gibberish.

    Heuristic: ratio of consecutive identical alpha characters.
      Normal prose   < 3% (the occasional "ll", "ss", "tt")
      Scrambled text > 10% (nearly every glyph appears twice)
    """
    alpha = [c.lower() for c in text if c.isalpha()]
    if len(alpha) < 100:
        return False
    pairs = sum(1 for i in range(len(alpha) - 1) if alpha[i] == alpha[i + 1])
    # Threshold calibrated against real SDS corpus:
    #   Clean European PDFs (EN/DE/FR/TR/PL/CS): ≤ 3.1%
    #   Scrambled Amazon EU translation PDFs:     ≥ 4.9%
    # 4.0% splits this gap with ~0.9% margin on each side.
    return (pairs / len(alpha)) > 0.04


def _text_is_unusable(text: str) -> tuple:
    """
    Decide whether extracted text is good enough to send to Nova as text.
    Returns (unusable: bool, reason: str).
    """
    stripped = (text or "").strip()

    if stripped.startswith("[extraction error:"):
        return True, "text extraction failed"
    if len(stripped) < MIN_USABLE_CHARS:
        return True, f"only {len(stripped)} chars of extractable text"

    ratio = _cid_ratio(stripped)
    if ratio > CID_RATIO_THRESHOLD:
        return True, f"{ratio:.0%} unmapped-glyph (CID) characters"

    # Some PDFs extract readable words but drop every digit, because the
    # numerals use a subsetted font with no ToUnicode entry. There is no CID
    # marker and no replacement char -- the digits are simply absent. Every
    # SDS rule depends on numbers (dates, flash points, H-codes, Section
    # numbers), so text that talks like an SDS but has almost no digits is
    # worse than no text at all: it extracts "successfully" and silently
    # returns nulls. Send it to vision instead.
    if _looks_digit_stripped(stripped):
        return True, "text layer has lost its digits (numerals not mapped)"

    # Detect glyph-encoding scrambled text (doubled/permuted characters).
    if _is_char_scrambled(stripped):
        return True, "character-scrambled text (broken glyph-to-Unicode mapping)"

    return False, ""


# ===========================================================================
# HALLUCINATION GUARD -- re-check every model claim against the source text
# ===========================================================================
# The LLM is allowed to be fuzzy about FINDING things. It is not allowed to
# invent them. Every field below is re-verified in Python against the text the
# model was given: if a value cannot be found in the document, it is discarded
# rather than trusted. Discarded fields are recorded so the reviewer sees what
# happened instead of a silently different verdict.
#
# This matters most for the fields that drive selection: a hallucinated date
# changes which SDS wins "newest", and a hallucinated product code can turn a
# wrong-product SDS into a false VALID.

# CAS registry numbers carry a check digit, so they can be validated outright.
_CAS_SHAPE_RE  = re.compile(r"^\d{2,7}-\d{2}-\d$")
# Shapes that are NOT product codes but sit in Section 3 next to them.
_EC_SHAPE_RE   = re.compile(r"^\d{3}-\d{3}-\d$")          # EC / EINECS
_INDEX_SHAPE_RE= re.compile(r"^\d{3}-\d{3}-\d{2}-\d$")    # Annex VI Index
_REACH_SHAPE_RE= re.compile(r"^\d{2}-\d{10}-\d{2}(-\d+)?$")


def _cas_checksum_ok(cas: str) -> bool:
    """CAS check digit = sum(digit * position from right) mod 10."""
    if not _CAS_SHAPE_RE.match(cas or ""):
        return False
    digits = cas.replace("-", "")
    body, check = digits[:-1], int(digits[-1])
    total = sum(int(d) * (i + 1) for i, d in enumerate(reversed(body)))
    return total % 10 == check


def _norm_code(s: str) -> str:
    return re.sub(r"[^0-9a-z]", "", str(s).lower())


def _date_appears(iso: str, text: str) -> bool:
    """
    True if an ISO date plausibly appears in the text in any common rendering.
    Nova normalises to YYYY-MM-DD, but the document may show 01.09.2016,
    1/9/2016, 2016-09-01, or "1 September 2016".
    """
    dt = _parse_date(iso or "")
    if dt is None:
        return False
    y, m, d = dt.year, dt.month, dt.day
    seps = (".", "/", "-", " ")
    cands = {f"{y:04d}-{m:02d}-{d:02d}"}
    for s in seps:
        for a, b in ((d, m), (m, d)):
            cands.add(f"{a:02d}{s}{b:02d}{s}{y:04d}")
            cands.add(f"{a}{s}{b}{s}{y}")
            cands.add(f"{a:02d}{s}{b:02d}{s}{y % 100:02d}")
        cands.add(f"{y:04d}{s}{m:02d}{s}{d:02d}")
    low = text.lower()
    if any(c in low for c in cands):
        return True
    # Month-name forms, e.g. "4 June 2015" / "June 4, 2015"
    try:
        for fmt in ("%d %B %Y", "%B %d, %Y", "%b %d, %Y", "%d %b %Y"):
            if dt.strftime(fmt).lower() in low:
                return True
    except ValueError:
        pass
    # Last resort: a bare year alone is NOT accepted as proof of a full date.
    return False


def _number_appears(val, text: str) -> bool:
    """
    True if a numeric value appears in the text, tolerating European decimal
    commas ("73,4") and thousands formatting.
    """
    if val is None:
        return False
    try:
        f = float(val)
    except (TypeError, ValueError):
        return False
    whole = int(abs(f))
    forms = {str(whole)}
    if abs(f - whole) > 1e-9:
        s = f"{abs(f):.10f}".rstrip("0").rstrip(".")
        forms.add(s)
        forms.add(s.replace(".", ","))
    # Require the number as a standalone token, so "61" does not match "1612".
    return any(re.search(r"(?<!\d)" + re.escape(x) + r"(?!\d)", text)
               for x in forms)


def _temp_appears(val_f, val_c, text: str) -> bool:
    """
    A Fahrenheit value may be a legitimate conversion the model performed from
    a Celsius value in the document (the prompt asks for F). Accept either the
    F value or its Celsius equivalent appearing in the text.
    """
    if _number_appears(val_f, text):
        return True
    if val_f is not None:
        try:
            return _number_appears(round((float(val_f) - 32) * 5 / 9, 1), text) \
                or _number_appears(int(round((float(val_f) - 32) * 5 / 9)), text)
        except (TypeError, ValueError):
            pass
    return _number_appears(val_c, text)


def verify_extraction(extracted: dict, text: str) -> dict:
    """
    Re-check the model's output against the source text, in place.

    Unprovable values are set to None / [] and listed in
    extracted["_unverified"]. Returns the same dict for convenience.
    """
    dropped = []
    if not text or not extracted:
        return extracted

    low = text.lower()

    # ── 1. Dates. A hallucinated date changes which file wins "newest". ──
    for key in ("revision_date", "issue_date", "print_date"):
        val = extracted.get(key)
        if val and not _date_appears(str(val), text):
            dropped.append(f"{key}={val!r} not found in document")
            extracted[key] = None

    # ── 2. Product codes. These decide product identity. ──
    codes_in, codes_out = extracted.get("product_codes") or [], []
    for c in codes_in:
        cs = str(c).strip()
        if not cs:
            continue
        if (_CAS_SHAPE_RE.match(cs) or _EC_SHAPE_RE.match(cs)
                or _INDEX_SHAPE_RE.match(cs) or _REACH_SHAPE_RE.match(cs)):
            dropped.append(f"product_code={cs!r} is a CAS/EC/Index/REACH number")
            continue
        if _norm_code(cs) and _norm_code(cs) in _norm_code(text):
            codes_out.append(cs)
        else:
            dropped.append(f"product_code={cs!r} not found in document")
    extracted["product_codes"] = codes_out

    # ── 3. H-codes must literally appear. ──
    for key in ("h_codes", "h_codes_in_sec2", "h_codes_in_sec14"):
        keep = []
        for h in extracted.get(key) or []:
            hs = str(h).strip().upper()
            if hs and hs.lower() in low:
                keep.append(hs)
            elif hs:
                dropped.append(f"{key} {hs} not found in document")
        extracted[key] = keep

    # ── 4. Identity strings need at least one shared token with the text. ──
    for key in ("product_name", "brand_name", "manufacturer_name"):
        val = (extracted.get(key) or "").strip()
        if val and not (_tokens(val) & _tokens(text)):
            dropped.append(f"{key}={val[:40]!r} shares no term with document")
            extracted[key] = None

    # ── 5. Physical properties. ──
    if not _temp_appears(extracted.get("flash_point_f"),
                         extracted.get("flash_point_c"), text):
        if extracted.get("flash_point_f") is not None or \
           extracted.get("flash_point_c") is not None:
            dropped.append("flash point value not found in document")
        extracted["flash_point_f"] = extracted["flash_point_c"] = None
    if not _temp_appears(extracted.get("boiling_point_f"),
                         extracted.get("boiling_point_c"), text):
        if extracted.get("boiling_point_f") is not None or \
           extracted.get("boiling_point_c") is not None:
            dropped.append("boiling point value not found in document")
        extracted["boiling_point_f"] = extracted["boiling_point_c"] = None

    # ── 6. Ingredient CAS numbers: checksum AND presence. ──
    ing_keep = []
    for ing in extracted.get("ingredients") or []:
        if not isinstance(ing, dict):
            continue
        cas = str(ing.get("cas") or "").strip()
        if cas:
            if not _cas_checksum_ok(cas):
                dropped.append(f"CAS {cas!r} fails its check digit")
                ing["cas"] = None
            elif cas not in text:
                dropped.append(f"CAS {cas!r} not found in document")
                ing["cas"] = None
        ing_keep.append(ing)
    extracted["ingredients"] = ing_keep

    # ── 7. Hazard class: ALL tokens in the class string must appear in text ──
    # "Class 3" requires BOTH "class" AND "3" to be present -- "class" alone
    # could be a false match anywhere in a long SDS. any() would let "Class 3"
    # pass on "no hazard class terms here" just because "class" appears.
    haz = (extracted.get("hazard_class") or "").strip()
    if haz:
        haz_tokens = re.findall(r"\w+", haz.lower())   # keep digits, e.g. "3", "9"
        if haz_tokens and not all(
                re.search(r"\b" + re.escape(t) + r"\b", low) for t in haz_tokens):
            dropped.append(f"hazard_class={haz!r}: not all key terms found in document")
            extracted["hazard_class"] = None

    # ── 8. Physical state: word must appear in text ──
    state = (extracted.get("physical_state") or "").strip().lower()
    if state:
        if not re.search(r"\b" + re.escape(state) + r"\b", low):
            dropped.append(f"physical_state={state!r} not found in document")
            extracted["physical_state"] = None

    # ── 9. is_essential_oil: oil/essential/fragrance keyword must be present ──
    if extracted.get("is_essential_oil"):
        _eo_kw = re.compile(
            r"\bessential\s+oil\b|\bfragrance\s+oil\b|\bdiffuser\s+oil\b"
            r"|\baromatic\s+oil\b|\bperfume\s+oil\b",
            re.IGNORECASE)
        if not _eo_kw.search(text):
            dropped.append("is_essential_oil=True but no oil keyword found; cleared")
            extracted["is_essential_oil"] = False

    # ── 10. ifc_document_type: re-confirm SDS claim against structural evidence ──
    # looks_like_sds() ran as pre-flight only. Re-run here so a TDS that Nova
    # mislabelled as "SDS" gets caught before validation checks run.
    if (extracted.get("ifc_document_type") == "SDS"
            and len((text or "").strip()) >= MIN_USABLE_CHARS):
        sds_ok, reason = looks_like_sds(text)
        if not sds_ok:
            dropped.append(f"ifc_document_type=SDS overridden: {reason}")
            extracted["ifc_document_type"] = "Other"
            extracted["is_sds"] = False

    # ── 11. has_pictograms: at least one GHS pictogram name must appear in text ──
    # Soft: set to None (unknown) rather than False -- the text layer may not
    # have the pictogram names written out even when the images exist.
    # Skip on the vision path (no text layer to check against).
    if extracted.get("has_pictograms") is True and text:
        _picto_kw = re.compile(
            r"\bGHS0[1-9]\b|exclamation\s+mark|skull|corros"
            r"|\bflame\b|flammab|explod|oxidiz|environm|health\s+hazard"
            r"|\bpictogram\b",
            re.IGNORECASE)
        if not _picto_kw.search(text):
            dropped.append("has_pictograms=True but no pictogram name in text; set null")
            extracted["has_pictograms"] = None

    extracted["_unverified"] = dropped
    return extracted


# ---------------------------------------------------------------------------
# Deterministic section detection (does not use the LLM)
# ---------------------------------------------------------------------------
# Counting GHS sections is a regex job, not a model job, and doing it in
# Python means it runs over the FULL document instead of the trimmed prompt.
# The section word is translated per language...
_SEC_WORD_RE = re.compile(
    r"(?:SECTION|ABSCHNITT|B[OÖ]L[UÜ]M|SECCI[OÓ]N|SEZIONE|RUBRIQUE|"
    r"SEC[CÇ][AÃ]O|RUBRIEK|SEKCJA|ODDIEL|AVSNITT|KOHTA|SEKTION)"
    r"\s*[:\-]?\s*(\d{1,2})",
    re.IGNORECASE)
# Roman-numeral variant used in US MSDS format: "SECTION I - IDENTIFICATION"
_SEC_ROMAN_RE = re.compile(
    r"(?:SECTION|MSDS\s+SECTION)\s+([IVX]{1,6})\b",
    re.IGNORECASE)
_ROMAN_MAP = {
    "I":1,"II":2,"III":3,"IV":4,"V":5,"VI":6,"VII":7,"VIII":8,
    "IX":9,"X":10,"XI":11,"XII":12,"XIII":13,"XIV":14,"XV":15,"XVI":16,
}
# ...but the "N.M" subsection numbering (1.1, 9.1, 14.3) is identical in every
# language, which makes it the reliable signal for non-Latin documents.
_SUBSEC_RE = re.compile(r"(?<!\d)(\d{1,2})\.\d{1,2}\.?(?=[\s:])")


def _detect_sections(text: str) -> list:
    """Return the sorted GHS section numbers (1-16) present in the text."""
    found = set()
    for rx in (_SEC_WORD_RE, _SUBSEC_RE):
        for m in rx.finditer(text or ""):
            n = int(m.group(1))
            if 1 <= n <= 16:
                found.add(n)
    # Roman numeral sections (US MSDS format: SECTION I, SECTION VIII, etc.)
    for m in _SEC_ROMAN_RE.finditer(text or ""):
        n = _ROMAN_MAP.get(m.group(1).upper())
        if n:
            found.add(n)
    return sorted(found)


# ---------------------------------------------------------------------------
# Pre-flight: is this document an SDS at all?
# ---------------------------------------------------------------------------
# Folders of "SDS candidates" collect stray files -- a real run included an
# unrelated stock-award agreement. Screening those out in Python before the
# API call avoids paying for the request, avoids sending unrelated documents
# to a third party, and gives the reviewer a precise reason instead of a
# misleading "SDS is not dated".

# "Safety data sheet" as titled in the languages these documents arrive in.
_SDS_TITLE_RE = re.compile(
    r"safety\s*data\s*sheet|material\s*safety\s*data|\bm?sds\b|"
    r"sicherheitsdatenblatt|g[uü]venlik\s*bilgi\s*formu|"
    r"fiche\s*de\s*donn[eé]es\s*de\s*s[eé]curit|"
    r"ficha\s*de\s*(datos|informa[cç][oõ]es)\s*de\s*seguran|"
    r"ficha\s*de\s*datos\s*de\s*seguridad|"
    r"scheda\s*(di)?\s*dati\s*di\s*sicurezza|"
    r"veiligheidsinformatieblad|karta\s*charakterystyki|"
    r"безопасн|安全データシート|安全技术说明书|安全資料表|"
    r"물질안전보건자료|안전보건자료|ورقة\s*بيانات|גיליון\s*בטיחות",
    re.IGNORECASE)

# Corroborating GHS/regulatory fingerprints.
_GHS_MARK_RE = re.compile(
    r"\bH[23]\d{2}\b|\bEUH\d{3}\b|\bGHS\d{2}\b|1907/2006|1272/2008|"
    r"\bREACH\b|\bCAS\b[\s:-]*\d|hazard\s*statement|gefahrenhinweis",
    re.IGNORECASE)


def looks_like_sds(text: str) -> tuple:
    """
    Cheap structural screen. Returns (is_sds_like, reason).

    Conservative on purpose: a document is only rejected when SEVERAL signals
    agree that it is not an SDS, so an oddly formatted real SDS still passes.
    """
    t = text or ""
    if len(t.strip()) < MIN_USABLE_CHARS:
        return True, ""        # too short to judge; let the vision path decide

    has_title = bool(_SDS_TITLE_RE.search(t))
    ghs_hits  = len(_GHS_MARK_RE.findall(t))
    n_sections = len(_detect_sections(t))

    if has_title:
        return True, ""                       # titled as an SDS -> accept
    if ghs_hits >= 3 or n_sections >= 10:
        return True, ""                       # unmistakably SDS-shaped

    return False, (f"no SDS title, {ghs_hits} GHS marker(s), "
                   f"{n_sections}/16 sections -- does not look like an SDS")


# Lines worth lifting out of the whole document before the prompt is trimmed:
# dates and identity live in repeated page headers/footers, so a mid-document
# footer carrying the revision date would otherwise be cut away.
_KEY_LINE_RE = re.compile(
    r"revision|revis|überarbeit|druckdatum|print\s*date|baskı|revizyon|"
    r"version|fecha|datum|\bdate\b|product\s*code|material|artikel|"
    r"ürün\s*kodu|product\s*identifier|produktidentifikator|trade\s*name|"
    r"flash\s*point|flammpunkt|parlama|supplier|company\s*name|firmenname",
    re.IGNORECASE)


def _harvest_key_lines(text: str, max_lines: int = 40,
                       max_chars: int = 2500) -> str:
    """Collect de-duplicated date/identity lines from the entire document."""
    out, seen = [], set()
    total = 0
    for raw in (text or "").splitlines():
        line = raw.strip()
        if not (8 <= len(line) <= 200) or not _KEY_LINE_RE.search(line):
            continue
        norm = line.lower()
        if norm in seen:
            continue
        seen.add(norm)
        out.append(line)
        total += len(line) + 1
        if len(out) >= max_lines or total >= max_chars:
            break
    return "\n".join(out)


# Words that mean the document is talking about numbers it should be showing.
_NUMERIC_CONTEXT_RE = re.compile(
    r"flash\s*point|boiling\s*point|section|revision|\bdate\b|"
    r"°\s*[CF]|\bH\s*-?\s*(?:code|phrase|statement)|\bCAS\b|\bUN\b|%",
    re.IGNORECASE,
)


def _looks_digit_stripped(text: str) -> bool:
    """
    True when the text clearly discusses numeric SDS data yet contains
    almost no digits.
    """
    if len(text) < 400:
        return False            # too short to judge reliably
    hits = len(_NUMERIC_CONTEXT_RE.findall(text))
    if hits < 5:
        return False            # not obviously a numeric document
    digits = sum(ch.isdigit() for ch in text)
    return (digits / len(text)) < 0.002


def _pdf_to_images(filepath: str, dpi: int = VISION_DPI,
                   max_pages: int = VISION_MAX_PAGES) -> list:
    """
    Rasterise PDF pages to PNG bytes using PyMuPDF.

    PyMuPDF is used rather than pdf2image because it needs no external
    poppler binaries. Returns [] if PyMuPDF is unavailable or the file
    cannot be opened.
    """
    try:
        import fitz   # PyMuPDF
    except ImportError:
        return []

    images = []
    try:
        with fitz.open(filepath) as doc:
            for i in range(min(len(doc), max_pages)):
                pix = doc.load_page(i).get_pixmap(dpi=dpi)
                images.append(pix.tobytes("png"))
    except Exception:
        return images   # whatever rendered before the failure
    return images


# ---------------------------------------------------------------------------
# PaddleOCR path  (local OCR for scanned PDFs / scanned Word images)
# ---------------------------------------------------------------------------

def _preprocess_image_for_ocr(img_bytes: bytes) -> bytes:
    """
    OpenCV preprocessing pipeline for scanned-page images before PaddleOCR:
      grayscale -> fast denoise -> adaptive threshold -> deskew.
    Returns processed PNG bytes, or original bytes if cv2 is unavailable.
    """
    try:
        import cv2
        import numpy as np
        buf = np.frombuffer(img_bytes, dtype=np.uint8)
        img = cv2.imdecode(buf, cv2.IMREAD_COLOR)
        if img is None:
            return img_bytes
        # Grayscale
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        # Light denoising (h=10 preserves thin text strokes)
        gray = cv2.fastNlMeansDenoising(gray, h=10)
        # Adaptive thresholding — handles uneven lighting across scanned pages
        binary = cv2.adaptiveThreshold(
            gray, 255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY,
            blockSize=31, C=10,
        )
        # Deskew using minimum-area rectangle on dark pixels
        coords = np.column_stack(np.where(binary < 128))
        if len(coords) > 200:
            angle = cv2.minAreaRect(coords)[-1]
            if angle < -45:
                angle = 90 + angle
            if abs(angle) > 0.5:
                h_px, w_px = binary.shape
                M = cv2.getRotationMatrix2D((w_px // 2, h_px // 2), angle, 1.0)
                binary = cv2.warpAffine(
                    binary, M, (w_px, h_px),
                    flags=cv2.INTER_CUBIC,
                    borderMode=cv2.BORDER_REPLICATE,
                )
        ok, buf_out = cv2.imencode(".png", binary)
        return buf_out.tobytes() if ok else img_bytes
    except Exception:
        return img_bytes  # cv2 unavailable or any error — pass raw image


def _ocr_with_paddleocr(images: list) -> str:
    """
    Run PaddleOCR over a list of PNG byte blobs (one per page).

    Pipeline:
      1. OpenCV preprocessing (_preprocess_image_for_ocr)
      2. PaddleOCR text detection + recognition (use_angle_cls for rotated text)
      3. Filter low-confidence tokens (<0.5) to reduce noise

    Returns joined text string, or "" if PaddleOCR is not installed or fails.
    Caller should still run _text_is_unusable on the result to decide whether
    to fall through to the Nova vision path.
    """
    try:
        from paddleocr import PaddleOCR
    except ImportError:
        return ""  # PaddleOCR not installed — caller falls back to Nova vision

    try:
        import numpy as np
        import cv2
    except ImportError:
        return ""  # opencv-python-headless required for array conversion

    try:
        ocr_engine = PaddleOCR(
            use_angle_cls=True,
            lang="en",
            show_log=False,
            use_gpu=False,          # CPU-safe default; GPU used if CUDA present
        )
        lines = []
        for img_bytes in images:
            processed = _preprocess_image_for_ocr(img_bytes)
            buf = np.frombuffer(processed, dtype=np.uint8)
            img_arr = cv2.imdecode(buf, cv2.IMREAD_COLOR)
            if img_arr is None:
                continue
            result = ocr_engine.ocr(img_arr, cls=True)
            if not result:
                continue
            for block in result:
                if not block:
                    continue
                for line in block:
                    # line = [[x1,y1,...], [text, confidence]]
                    if not line or len(line) < 2 or not line[1]:
                        continue
                    text_val, conf = line[1][0], line[1][1]
                    if conf >= 0.50 and text_val.strip():
                        lines.append(text_val.strip())
        return "\n".join(lines)
    except Exception:
        return ""  # any PaddleOCR runtime error — fall back to Tesseract/Nova


def _ocr_with_easyocr(images: list) -> str:
    """
    EasyOCR fallback — fully pip-installable (no external binary).

    Strengths over Tesseract:
      - 80+ languages without extra language pack downloads
      - Better accuracy on low-contrast or rotated scans
      - Handles mixed-language SDS docs (e.g. English+German, EN+JP)

    Install: pip install easyocr
    GPU is used automatically if CUDA is present; CPU works fine for
    up to ~10 pages at ~2-5 s/page.

    Lang list auto-detected as English + a second pass with
    ['en','de','fr','es','it','pt','nl','pl','sv','ko','ja','ch_sim']
    so the same function covers European and Asian SDS documents.
    """
    try:
        import easyocr
    except ImportError:
        return ""  # easyocr not installed

    try:
        import numpy as np
        import cv2
    except ImportError:
        return ""

    # Wide language set covering the most common SDS source languages.
    # EasyOCR loads language models on first call (~1-2 s), then caches them.
    LANGS = ["en", "de", "fr", "es", "it", "pt", "nl", "pl", "sv",
             "ko", "ja", "ch_sim"]

    try:
        reader = easyocr.Reader(LANGS, gpu=False, verbose=False)
        lines_out = []
        for img_bytes in images:
            processed = _preprocess_image_for_ocr(img_bytes)
            buf = np.frombuffer(processed, dtype=np.uint8)
            img_arr = cv2.imdecode(buf, cv2.IMREAD_COLOR)
            if img_arr is None:
                continue
            # detail=0 returns plain strings; detail=1 returns [bbox, text, conf]
            results = reader.readtext(img_arr, detail=1, paragraph=False)
            for _bbox, text, conf in results:
                if conf >= 0.50 and text.strip():
                    lines_out.append(text.strip())
        return "\n".join(lines_out)
    except Exception:
        return ""


def _ocr_with_tesseract(images: list) -> str:
    """
    Tesseract OCR fallback when PaddleOCR is unavailable or returns too little text.

    Requires:
      pip install pytesseract
      Windows: install Tesseract binary from https://github.com/UB-Mannheim/tesseract/wiki
               and ensure it is on PATH (or set pytesseract.pytesseract.tesseract_cmd).
      Ubuntu:  sudo apt install tesseract-ocr

    Uses --oem 3 (LSTM + legacy) and --psm 6 (uniform block of text — best for
    SDS pages with dense paragraphs). OpenCV preprocessing (_preprocess_image_for_ocr)
    is applied first to improve accuracy on low-contrast scans.
    """
    try:
        import pytesseract
    except ImportError:
        return ""  # pytesseract not installed

    try:
        import numpy as np
        import cv2
    except ImportError:
        return ""

    try:
        from PIL import Image
        import io
    except ImportError:
        return ""

    # Tesseract config: LSTM engine, treat page as a single uniform text block.
    TESS_CONFIG = "--oem 3 --psm 6"

    lines_out = []
    try:
        for img_bytes in images:
            processed = _preprocess_image_for_ocr(img_bytes)
            # Tesseract works with PIL Image
            pil_img = Image.open(io.BytesIO(processed))
            page_text = pytesseract.image_to_string(pil_img, config=TESS_CONFIG)
            if page_text and page_text.strip():
                lines_out.append(page_text.strip())
        return "\n".join(lines_out)
    except pytesseract.TesseractNotFoundError:
        return ""  # Tesseract binary not on PATH — caller falls back to Nova vision
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Settings dialog
# ---------------------------------------------------------------------------

class SettingsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Settings")
        self.setMinimumWidth(500)

        form = QFormLayout()
        self.key_edit = QLineEdit(get_nova_key())
        self.key_edit.setEchoMode(QLineEdit.Password)
        self.key_edit.setPlaceholderText("Nova API key")
        form.addRow("Nova API Key:", self.key_edit)

        # Cookie status row (read-only info + test button)
        cookie_row = QHBoxLayout()
        self._cookie_status = QLabel()
        cookie_row.addWidget(self._cookie_status)
        test_btn = QPushButton("Test CSI cookies")
        test_btn.setFixedWidth(130)
        test_btn.clicked.connect(self._test_cookies)
        cookie_row.addWidget(test_btn)
        form.addRow("Chrome Cookies:", cookie_row)
        self._refresh_cookie_status()

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)

        layout = QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(btns)

    def _save(self):
        set_nova_key(self.key_edit.text().strip())
        self.accept()

    def _refresh_cookie_status(self):
        """Show whether Chrome cookies are readable."""
        sess = _build_session_from_chrome_cookies()
        if sess is not None:
            n = len(sess.cookies)
            self._cookie_status.setText(
                f"<span style='color:green'>✓ {n} catalog system cookies found</span>")
        else:
            self._cookie_status.setText(
                "<span style='color:red'>✗ Not found — log in to CSI in Chrome</span>")

    def _test_cookies(self):
        """Quick live test against CSI domains_for_asin."""
        sess = _build_session_from_chrome_cookies()
        if sess is None:
            QMessageBox.warning(self, "Cookies",
                "Chrome cookie database not found.\n\n"
                "Open Chrome and log in to your catalog system (SSO),\n"
                "then click Test again.")
            return
        try:
            # Test request against catalog system using a known ASIN
            test_asin = os.environ.get("CATALOG_TEST_ASIN", "B00000001")
            r = sess.get(
                CATALOG_API_BASE + "/view?view=simple_product_data_view"
                f"&marketplace_id=1&asin={test_asin}&display=csv",
                timeout=10
            )
            text = r.text.lstrip("\ufeff").lstrip()
            if text.startswith("<"):
                QMessageBox.warning(self, "Cookies",
                    "Cookies are present but the catalog system returned a login page — "
                    "they may have expired.\n\n"
                    "Open Chrome and log in to your catalog system again.")
            else:
                QMessageBox.information(self, "Cookies",
                    f"✓ CSI is accessible. {len(sess.cookies)} cookies loaded.")
        except Exception as exc:
            QMessageBox.critical(self, "Cookies", f"Test failed: {exc}")
        self._refresh_cookie_status()


# ---------------------------------------------------------------------------
# File row widget in upload list
# ---------------------------------------------------------------------------

SOURCE_LABELS = {
    SOURCE_SUPPLIER: "Supplier/External",
    SOURCE_INTERNAL: "Internal System",
    SOURCE_TT:       "TMS Attachment",
}

class FileRow:
    """Tracks one uploaded file + its upload source."""
    def __init__(self, filepath: str):
        self.filepath      = filepath
        self.filename      = Path(filepath).name
        self.upload_source = SOURCE_SUPPLIER
        self.result: Optional[ValidationResult] = None


# ---------------------------------------------------------------------------
# Main window
# ---------------------------------------------------------------------------

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSI MSD File Selection Tool v1.2")
        self.setMinimumSize(1050, 700)
        self.resize(1200, 780)

        self.csi_data:  Optional[dict] = None
        self.file_rows: list[FileRow]  = []
        self.results:   list[ValidationResult] = []

        self._build_ui()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        # ── Top toolbar ──
        toolbar = QHBoxLayout()
        settings_btn = QToolButton()
        settings_btn.setText("⚙ Settings")
        settings_btn.clicked.connect(self._open_settings)

        reset_session_btn = QToolButton()
        reset_session_btn.setText("🔄 Reset Session")
        reset_session_btn.setToolTip(
            "Clear the cached CSI session.\n"
            "The next scrape will re-authenticate with Amazon."
        )
        reset_session_btn.clicked.connect(self._on_reset_session)

        toolbar.addStretch()
        toolbar.addWidget(reset_session_btn)
        toolbar.addWidget(settings_btn)
        root.addLayout(toolbar)

        # ── ASIN row ──
        asin_grp = QGroupBox("Product (CSI)")
        asin_layout = QGridLayout(asin_grp)

        asin_layout.addWidget(QLabel("ASIN:"), 0, 0)
        self.asin_edit = QLineEdit()
        self.asin_edit.setPlaceholderText("e.g. B00EXAMPLE")
        self.asin_edit.setMaximumWidth(160)
        asin_layout.addWidget(self.asin_edit, 0, 1)

        self.scrape_btn = QPushButton("🔍 Scrape CSI")
        self.scrape_btn.setFixedWidth(130)
        self.scrape_btn.clicked.connect(self._on_scrape)
        asin_layout.addWidget(self.scrape_btn, 0, 2)

        self.refresh_btn = QPushButton("↺ Refresh")
        self.refresh_btn.setFixedWidth(80)
        self.refresh_btn.setToolTip("Force re-scrape (bypass cache)")
        self.refresh_btn.clicked.connect(lambda: self._on_scrape(force=True))
        asin_layout.addWidget(self.refresh_btn, 0, 3)

        self.csi_status_lbl = QLabel("No CSI data loaded.")
        self.csi_status_lbl.setStyleSheet("color: #6c757d; font-style: italic;")
        asin_layout.addWidget(self.csi_status_lbl, 1, 0, 1, 4)

        asin_layout.setColumnStretch(4, 1)
        root.addWidget(asin_grp)

        # ── Splitter: file upload (left) + results (right) ──
        splitter = QSplitter(Qt.Horizontal)

        # Left panel — file upload
        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.setContentsMargins(0, 0, 0, 0)

        upload_grp = QGroupBox("Uploaded Files")
        upload_v = QVBoxLayout(upload_grp)

        btn_row = QHBoxLayout()
        add_btn = QPushButton("+ Add Files")
        add_btn.clicked.connect(self._add_files)
        clear_btn = QPushButton("✕ Clear All")
        clear_btn.clicked.connect(self._clear_files)
        btn_row.addWidget(add_btn)
        btn_row.addWidget(clear_btn)
        btn_row.addStretch()
        upload_v.addLayout(btn_row)

        # Upload table: Filename | TT-sourced? | Status
        self.upload_table = QTableWidget(0, 3)
        self.upload_table.setHorizontalHeaderLabels(["Filename", "Upload Source", "Status"])
        self.upload_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.upload_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.upload_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.upload_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.upload_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.upload_table.setAlternatingRowColors(True)
        upload_v.addWidget(self.upload_table)

        self.validate_btn = QPushButton("▶ Validate Files")
        self.validate_btn.setEnabled(False)
        self.validate_btn.setStyleSheet("QPushButton { background:#0d6efd; color:white; padding:6px 14px; }"
                                         "QPushButton:disabled { background:#adb5bd; }")
        self.validate_btn.clicked.connect(self._on_validate)
        upload_v.addWidget(self.validate_btn)

        left_layout.addWidget(upload_grp)
        splitter.addWidget(left)

        # Right panel — results
        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)

        results_grp = QGroupBox("Validation Results")
        results_v = QVBoxLayout(results_grp)

        # Results table: File | Verdict | UTC Code | Confidence | Rationale | Recommended?
        self.results_table = QTableWidget(0, 9)
        self.results_table.setHorizontalHeaderLabels(
            ["File", "Verdict", "UTC Code", "Confidence", "Mode", "Lang",
             "Rationale", "Extr.Req?", "Best?"]
        )
        hh = self.results_table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.Stretch)
        hh.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(4, QHeaderView.ResizeToContents)  # Mode
        hh.setSectionResizeMode(5, QHeaderView.ResizeToContents)  # Lang
        hh.setSectionResizeMode(6, QHeaderView.Stretch)           # Rationale
        hh.setSectionResizeMode(7, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(8, QHeaderView.ResizeToContents)
        self.results_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.results_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.results_table.setAlternatingRowColors(True)
        results_v.addWidget(self.results_table)

        # Export button
        export_row = QHBoxLayout()
        self.export_btn = QPushButton("📥 Export to Excel")
        self.export_btn.setEnabled(False)
        self.export_btn.setToolTip("Export all results to an Excel workbook.")
        self.export_btn.clicked.connect(self._export_excel)
        export_row.addStretch()
        export_row.addWidget(self.export_btn)
        results_v.addLayout(export_row)

        # Recommendation banner
        self.recommend_lbl = QLabel("")
        self.recommend_lbl.setAlignment(Qt.AlignCenter)
        self.recommend_lbl.setWordWrap(True)
        self.recommend_lbl.setStyleSheet(
            "font-size:14px; font-weight:bold; padding:8px; border-radius:4px;"
        )
        results_v.addWidget(self.recommend_lbl)

        right_layout.addWidget(results_grp)
        splitter.addWidget(right)

        splitter.setSizes([380, 760])
        root.addWidget(splitter)

        # ── Progress bar + status ──
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setRange(0, 0)  # indeterminate
        root.addWidget(self.progress_bar)

        self.status_lbl = QLabel("Ready.")
        self.status_lbl.setStyleSheet("color: #495057;")
        root.addWidget(self.status_lbl)

    # ------------------------------------------------------------------
    # Actions
    # ------------------------------------------------------------------

    def _open_settings(self):
        dlg = SettingsDialog(self)
        dlg.exec_()

    def _on_scrape(self, force: bool = False):
        asin = self.asin_edit.text().strip().upper()
        if not asin:
            QMessageBox.warning(self, "Missing ASIN", "Enter an ASIN before scraping.")
            return

        # Check ALL-marketplace cache first (unless force refresh)
        if not force:
            cached = load_cached(asin)
            if cached:
                self._on_scrape_done(cached, from_cache=True)
                return

        self._set_busy(True, "Loading CSI data...")
        self.scrape_btn.setEnabled(False)
        self.refresh_btn.setEnabled(False)

        self._scrape_worker = ScrapeWorker(asin, force_refresh=force)
        self._scrape_worker.finished.connect(self._on_scrape_done)
        self._scrape_worker.error.connect(self._on_scrape_error)
        self._scrape_worker.progress.connect(self._set_status)
        self._scrape_worker.auth_needed.connect(self._on_auth_needed)
        self._scrape_worker.start()

    def _on_scrape_done(self, data: dict, from_cache: bool = False):
        self.csi_data = data
        langs    = data.get("languages", [])
        n_attr   = len(data.get("attributes", {}))
        n_mkts   = len(data.get("marketplaces", {}))
        cache_note = " (cached)" if from_cache else ""
        mkt_note   = f", {n_mkts} marketplaces" if n_mkts else ""
        self.csi_status_lbl.setText(
            f"✓ {data['asin']} — {n_attr} attributes{mkt_note}, "
            f"{len(langs)} languages: {', '.join(langs[:8])}{'...' if len(langs) > 8 else ''}"
            f"{cache_note}"
        )
        self.csi_status_lbl.setStyleSheet("color: #155724; font-style: normal;")
        self._update_validate_btn()
        self._set_busy(False)
        self._set_status(f"CSI data loaded{cache_note}.")
        self.scrape_btn.setEnabled(True)
        self.refresh_btn.setEnabled(True)

    def _on_auth_needed(self, msg: str):
        """Show login dialog; unblocks the ScrapeWorker thread when dismissed."""
        QMessageBox.information(self, "Login Required", msg)
        if hasattr(self, "_scrape_worker"):
            self._scrape_worker.notify_auth_done()

    def _on_reset_session(self):
        """Drop the shared CSI session so the next scrape re-authenticates."""
        reset_shared_scraper()
        self._set_status("Session reset — will re-authenticate on next scrape.")

    def _on_scrape_error(self, msg: str):
        self._set_busy(False)
        self.scrape_btn.setEnabled(True)
        self.refresh_btn.setEnabled(True)
        QMessageBox.critical(self, "CSI Scrape Error", msg)
        self._set_status("Scrape failed.")

    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Add SDS Files", "",
            "Documents (*.pdf *.docx *.doc);;PDF (*.pdf);;Word (*.docx *.doc)"
        )
        for path in paths:
            # Avoid duplicates
            if any(fr.filepath == path for fr in self.file_rows):
                continue
            fr = FileRow(path)
            self.file_rows.append(fr)
            self._add_upload_row(fr)
        self._update_validate_btn()

    def _add_upload_row(self, fr: FileRow):
        row = self.upload_table.rowCount()
        self.upload_table.insertRow(row)

        # Filename
        self.upload_table.setItem(row, 0, QTableWidgetItem(fr.filename))

        # Upload source combo
        combo = QComboBox()
        for key, label in SOURCE_LABELS.items():
            combo.addItem(label, key)
        combo.currentIndexChanged.connect(
            lambda idx, c=combo, f=fr: setattr(f, "upload_source", c.currentData()))
        self.upload_table.setCellWidget(row, 1, combo)

        # Status (pending)
        status_item = QTableWidgetItem("Pending")
        status_item.setForeground(QColor("#6c757d"))
        self.upload_table.setItem(row, 2, status_item)

    def _clear_files(self):
        self.file_rows.clear()
        self.upload_table.setRowCount(0)
        self.results_table.setRowCount(0)
        self.recommend_lbl.setText("")
        self._update_validate_btn()

    def _on_validate(self):
        nova_key = get_nova_key()
        if not nova_key:
            QMessageBox.warning(self, "No Nova Key",
                                "Enter your Nova API key in ⚙ Settings.")
            return
        if not self.file_rows:
            return

        # Reset results table
        self.results_table.setRowCount(0)
        self.results.clear()
        self.recommend_lbl.setText("")

        files = [(fr.filepath, fr.upload_source) for fr in self.file_rows]

        mode = "file-level checks (16 sections, date, type)" if not self.csi_data else "full validation"
        self._set_busy(True, f"Validating files — {mode}...")
        self.validate_btn.setEnabled(False)

        # Pass {} instead of None so _get_csi_values() never crashes on .get()
        self._validate_worker = ValidateWorker(files, self.csi_data or {}, nova_key)
        self._validate_worker.file_done.connect(self._on_file_done)
        self._validate_worker.finished.connect(self._on_validate_done)
        self._validate_worker.error.connect(self._on_validate_error)
        self._validate_worker.progress.connect(self._set_status)
        self._validate_worker.start()

    def _on_file_done(self, row_idx: int, disp: dict):
        """Update upload table status as each file completes."""
        if row_idx < self.upload_table.rowCount():
            status = disp["verdict"].split()[0]  # "VALID" / "INVALID" / "REVIEW"
            mode   = disp.get("extraction_mode", "")
            lang   = disp.get("sds_language", "")
            icon   = "🔍" if mode == "vision" else "📄"
            label  = f"{icon} {status}"
            if lang:
                label += f" [{lang}]"
            item = QTableWidgetItem(label)
            clr_map = {"VALID": "#155724", "INVALID": "#721c24", "REVIEW": "#856404"}
            item.setForeground(QColor(clr_map.get(status, "#000")))
            self.upload_table.setItem(row_idx, 2, item)

    def _on_validate_done(self, results: list):
        self.results = results
        self._set_busy(False)
        self.validate_btn.setEnabled(True)
        self.export_btn.setEnabled(True)
        self._populate_results_table(results)
        self._set_status(f"Validation complete — {len(results)} file(s) processed.")
        # Warn if any file had poor OCR
        poor_ocr = [r.filename for r in results
                    if any("Poor OCR" in n or "OCR quality moderate" in n for n in r.notes)]
        if poor_ocr:
            names = "\n".join(f"  • {f}" for f in poor_ocr)
            QMessageBox.warning(
                self, "OCR Quality Warning",
                f"The following file(s) had low OCR quality — results may be inaccurate. "
                f"Please review manually:\n\n{names}"
            )

    def _on_validate_error(self, msg: str):
        self._set_busy(False)
        self.validate_btn.setEnabled(True)
        QMessageBox.critical(self, "Validation Error", msg)

    # ------------------------------------------------------------------
    # Results population
    # ------------------------------------------------------------------

    def _populate_results_table(self, results: list):
        self.results_table.setRowCount(0)

        # Find best file
        best = select_best_sds(results)

        for vr in results:
            row = self.results_table.rowCount()
            self.results_table.insertRow(row)

            is_best = (best is not None and vr.filename == best.filename)
            utc     = vr.effective_utc() or "—"
            verdict_text, fg_color, bg_color = VERDICT_STYLE.get(
                vr.verdict, (vr.verdict, "#000", "#fff")
            )

            bg = QColor(CLR_BEST if is_best else bg_color)

            def _item(text: str) -> QTableWidgetItem:
                it = QTableWidgetItem(str(text))
                it.setBackground(bg)
                it.setForeground(QColor(fg_color))
                return it

            mode_icon = "🔍 OCR" if vr.extraction_mode == "vision" else "📄 Text"
            lang_disp = vr.sds_language or "—"

            self.results_table.setItem(row, 0, _item(vr.filename))
            self.results_table.setItem(row, 1, _item(verdict_text))
            self.results_table.setItem(row, 2, _item(utc))
            self.results_table.setItem(row, 3, _item(f"{vr.overall_confidence:.0%}"))
            self.results_table.setItem(row, 4, _item(mode_icon))
            self.results_table.setItem(row, 5, _item(lang_disp))
            self.results_table.setItem(row, 6, _item("; ".join(vr.notes[:2])))
            extr_cell = _item("Yes" if vr.extraction_required else "No")
            if vr.extraction_required:
                extr_cell.setForeground(QColor("#856404"))
            self.results_table.setItem(row, 7, extr_cell)
            best_cell = _item("★ BEST" if is_best else "")
            if is_best:
                best_cell.setForeground(QColor("#0d6efd"))
            self.results_table.setItem(row, 8, best_cell)

        # Recommendation banner
        if best:
            if best.verdict == "VALID":
                self.recommend_lbl.setText(f"✓ Recommended file: {best.filename}")
                self.recommend_lbl.setStyleSheet(
                    "font-size:14px; font-weight:bold; padding:8px; "
                    "border-radius:4px; background:#d4edda; color:#155724;"
                )
            else:
                self.recommend_lbl.setText(
                    f"⚠ No fully valid SDS found. Best candidate: {best.filename}"
                )
                self.recommend_lbl.setStyleSheet(
                    "font-size:14px; font-weight:bold; padding:8px; "
                    "border-radius:4px; background:#fff3cd; color:#856404;"
                )
        else:
            self.recommend_lbl.setText("✗ All files are invalid — no valid SDS found.")
            self.recommend_lbl.setStyleSheet(
                "font-size:14px; font-weight:bold; padding:8px; "
                "border-radius:4px; background:#f8d7da; color:#721c24;"
            )

    # ------------------------------------------------------------------
    # UI helpers
    # ------------------------------------------------------------------

    def _export_excel(self):
        """Export validation results to Excel workbook."""
        if not self.results:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Results", "sds_results.xlsx",
            "Excel Workbook (*.xlsx)"
        )
        if not path:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "SDS Results"

            asin = self.asin_edit.text().strip().upper() or "—"
            from datetime import datetime as _dt
            ts = _dt.now().strftime("%Y-%m-%d %H:%M")

            # Header info rows
            ws.append([f"ASIN: {asin}", "", f"Exported: {ts}"])
            ws.append([])

            # Column headers
            # SDS Date and Read Via are needed to audit the selection:
            # "newest wins" is unreviewable without the date, and a vision-read
            # file could not have its fields re-checked against a text layer.
            headers = ["File", "Verdict", "UTC Code", "SDS Date", "Confidence",
                       "Read Via", "Rationale", "Extr.Req?", "Best?",
                       "Upload Source"]
            ws.append(headers)
            hdr_row = ws.max_row
            hdr_fill = PatternFill("solid", fgColor="343A40")
            hdr_font = Font(bold=True, color="FFFFFF")
            for col_idx, _ in enumerate(headers, 1):
                cell = ws.cell(hdr_row, col_idx)
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center")

            best = select_best_sds(self.results)

            FILL_VALID   = PatternFill("solid", fgColor="D4EDDA")
            FILL_INVALID = PatternFill("solid", fgColor="F8D7DA")
            FILL_REVIEW  = PatternFill("solid", fgColor="FFF3CD")
            FILL_BEST    = PatternFill("solid", fgColor="CCE5FF")

            for vr in self.results:
                is_best   = best is not None and vr.filename == best.filename
                fill      = FILL_BEST if is_best else {
                    "VALID": FILL_VALID, "INVALID": FILL_INVALID
                }.get(vr.verdict, FILL_REVIEW)
                utc_code  = vr.effective_utc() or "—"
                rationale = "; ".join(vr.notes)
                read_via = "vision" if any(
                    "OCR/vision" in n or "Read via vision" in n
                    for n in vr.notes) else "text"
                row_data  = [
                    vr.filename,
                    vr.verdict,
                    utc_code,
                    vr.sds_date or "—",
                    f"{vr.overall_confidence:.0%}",
                    read_via,
                    rationale,
                    "Yes" if vr.extraction_required else "No",
                    "BEST" if is_best else "",
                    vr.upload_source,
                ]
                ws.append(row_data)
                for col_idx in range(1, len(row_data) + 1):
                    ws.cell(ws.max_row, col_idx).fill = fill

            # Auto-width
            col_widths = [60, 14, 22, 12, 12, 10, 80, 10, 8, 20]
            for i, w in enumerate(col_widths, 1):
                ws.column_dimensions[get_column_letter(i)].width = w

            ws.freeze_panes = f"A{hdr_row + 1}"
            wb.save(path)
            QMessageBox.information(self, "Export Complete",
                                    f"Results saved to:\n{path}")
        except Exception as exc:
            QMessageBox.critical(self, "Export Error", str(exc))

    def _update_validate_btn(self):
        # Validation runs with or without CSI data — files get file-only checks
        # (16-section, date, doc type) when no product data is loaded.
        can_validate = bool(self.file_rows)
        self.validate_btn.setEnabled(can_validate)
        if self.file_rows and not self.csi_data:
            self.validate_btn.setToolTip(
                "Validate uploaded files using file-level checks only\n"
                "(16 sections, date, doc type). Load an ASIN for full validation."
            )
        elif can_validate:
            self.validate_btn.setToolTip("Validate uploaded files against CSI product data.")
        else:
            self.validate_btn.setToolTip("Add files first.")

    def _set_busy(self, busy: bool, msg: str = ""):
        self.progress_bar.setVisible(busy)
        if msg:
            self._set_status(msg)

    def _set_status(self, msg: str):
        self.status_lbl.setText(msg)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    # Basic dark-ish palette for a professional look
    font = QFont("Segoe UI", 9)
    app.setFont(font)

    win = MainWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
