# MSD File Selection Tool

> **SDS/MSD candidate file validator** — PyQt5 desktop app that scrapes product data from a catalog API, runs OCR + AI extraction on uploaded Safety Data Sheets, and surfaces the best-matching SDS for a given product.

---

## What it does

| Step | Detail |
|------|--------|
| **1 — Catalog lookup** | Enter a product ID → app queries your catalog system across all configured marketplaces (CSV-first, 3 concurrent workers; page-scroll fallback). Result is cached locally. |
| **2 — File upload** | Upload one or more PDF / DOCX SDS candidates (any language). |
| **3 — Extraction** | Each file is processed: digital text layer → PaddleOCR (local) → AI vision (cloud fallback). Handles subsetted-font PDFs, scanned PDFs, and scanned Word images. |
| **4 — Validation** | 11 checks run against GHS compliance rules and catalog product data: 16 sections, revision date, product identity, brand, product codes, H-codes, physical state, flash/boiling point, essential oil flag, pictograms, document type. |
| **5 — Selection** | Best valid SDS recommended (newest by revision date; confidence as tie-breaker). |
| **6 — Export** | Results saved to Excel with per-file verdicts, UTC codes, rationale, and extraction mode. |

---

## Architecture

```
msd_tool.py (single-file, ~4 100 lines)
│
├── CSIScraper          — catalog system scraper (requests + Selenium fallback)
│   ├── Chrome cookie extraction (Windows / macOS / Linux paths)
│   ├── CSV-primary fetch (all marketplace rows, 1 req per market)
│   └── Page-scroll fallback parser
│
├── NovaSDSParser       — LLM extraction layer
│   ├── Text mode       — pdfplumber + camelot table supplement
│   ├── PaddleOCR mode  — local OCR for scanned PDFs
│   ├── EasyOCR mode    — 80+ language fallback
│   ├── Tesseract mode  — binary fallback
│   └── Vision mode     — AI cloud vision for unrecoverable text layers
│
├── SDS Validator       — 11 deterministic + LLM-assisted checks
│   ├── Hallucination guard  — re-verifies every model claim in source text
│   └── select_best_sds()   — newest-wins + confidence tie-breaker
│
└── MainWindow (PyQt5)  — ASIN input, file upload table, results table, export
```

---

## Requirements

```
Python >= 3.10
```

### Install dependencies

```bash
pip install PyQt5 selenium beautifulsoup4 pdfplumber python-docx requests \
            openpyxl PyMuPDF cryptography mammoth \
            "camelot-py[base]" opencv-python-headless \
            paddlepaddle paddleocr easyocr pytesseract
```

> **Notes**
> - `cryptography` — Chrome cookie decryption (Windows DPAPI / macOS Keychain)  
> - `PyMuPDF` — page rasteriser for scanned PDFs (no external binary needed)  
> - `mammoth` — legacy `.doc` reader  
> - `camelot-py[base]` — table extraction supplement for Section 3 / Section 9  
> - `paddlepaddle + paddleocr` — local OCR for scanned PDFs  
> - `pytesseract` — Tesseract fallback ([Windows binary](https://github.com/UB-Mannheim/tesseract/wiki))  
> - `easyocr` — 80+ language OCR fallback  

A minimal install (no local OCR, AI vision fallback only):

```bash
pip install PyQt5 selenium beautifulsoup4 pdfplumber python-docx requests openpyxl PyMuPDF cryptography mammoth
```

---

## Configuration

The tool reads from **environment variables**. Copy `.env.example` to `.env` and fill in your values, or export them directly.

| Variable | Required | Description |
|---|---|---|
| `AI_API_URL` | **Yes** | Your LLM chat-completions endpoint (OpenAI-compatible) |
| `AI_MODEL` | **Yes** | Model name accepted by that endpoint |
| `CATALOG_API_BASE` | **Yes** | Base URL of your product catalog API |
| `CATALOG_DOMAIN` | No | Cookie domain for Chrome auth (default: `.your-catalog-domain.example.com`) |
| `CATALOG_TEST_ASIN` | No | Product ID used for the "Test cookies" check in Settings |
| `MSD_CACHE_DIR` | No | Local cache directory (default: `~/.msd_tool/cache`) |

The **Nova API key** is entered at runtime via the **⚙ Settings** dialog — it is never stored in env or config files in plaintext (uses `QSettings` per-user).

---

## Catalog system integration

The scraper expects a catalog API that returns product attribute data in CSV format, keyed by product ID and marketplace. The URL structure is:

```
GET {CATALOG_API_BASE}/view
    ?view=simple_product_data_view
    &marketplace_id={id}
    &asin={product_id}
    &display=csv
```

And a marketplace-discovery endpoint:

```
GET {CATALOG_API_BASE}/view
    ?view=domains_for_asin
    &item_id={product_id}
    &stage=prod
    &display=csv
```

The scraper also supports a **Selenium page-scroll fallback** for pagination and a **Chrome cookie passthrough** (reads the existing Chrome login session — no separate auth integration needed).

---

## Running

```bash
python msd_tool.py
```

On first run:
1. Click **⚙ Settings** → enter your AI API key → click **Test CSI cookies** (Chrome must be logged into the catalog system).
2. Enter a product ID → **🔍 Scrape CSI** (fetches and caches catalog data).
3. Click **+ Add Files** → upload SDS PDFs / Word docs.
4. **▶ Validate Files** → results appear in the right panel with a recommendation banner.
5. **📥 Export to Excel** → save a formatted workbook.

---

## Validation logic

### Document-level checks (run on every file)

| Check | Codes on fail |
|---|---|
| Document is a recognisable SDS/MSDS | `UTC_DOC_TYPE` |
| Revision date present and ≥ 2015 | `UTC_DATE_MISSING` / `UTC_DATE_OLD` |
| Revision date ≤ 2021 (old SDS; H-codes must be present) | `UTC_DATE_2020` |
| ≥ 12 of 16 GHS sections present | `UTC_SECTION` |

### Product-matching checks (run when catalog data is loaded)

| Check | Codes on fail |
|---|---|
| Product name / title matches catalog | `UTC_TITLE` |
| Brand / manufacturer matches | `UTC_BRAND` |
| Product code (UPC/EAN/model) matches | `UTC_CODE` |
| H-codes present for 2020–2021 SDS | `UTC_HCODE` |

### Hallucination guard

Every field the AI returns is re-verified in Python against the source text before it drives any check. Fabricated dates, codes, or identity strings are discarded and logged — a false VALID is treated as the most expensive possible error.

---

## File structure

```
msd-file-selection-tool/
├── msd_tool.py          Main application (single file)
├── README.md
├── requirements.txt
├── .gitignore
└── .env.example         Environment variable template
```

---

## Known limitations / roadmap

- **Windows primary**: Chrome cookie path detection covers Win/macOS/Linux, but only Windows has been extensively tested.
- **Phase 1 only**: downstream IFC classification checks (flash point classification, physical state cross-check, pictogram → class cross-check) are written but gated behind `PHASE1_SELECTION_ONLY = True`. Set to `False` to enable.
- **Selenium fallback**: Page-scroll pagination fallback uses Selenium with `--remote-debugging-port=9222`. Chrome must be pre-launched with that flag for the fallback to work.

---

## License

MIT

---

*Author: [aljin27](https://github.com/aljin27)*
