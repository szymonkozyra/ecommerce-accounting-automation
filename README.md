# Ecommerce Accounting Automation

Python CLI tools that automate two repetitive monthly bookkeeping tasks for e-commerce sellers on Allegro:

1. Downloading supplier cost invoice PDFs from an IMAP mailbox with diacritic-insensitive keyword filtering, SHA-256 deduplication, and correction separation.
2. Transforming raw Allegro revenue, purchase cost, and commission exports into a formatted Excel ledger with dynamic summary formulas.

## Implemented Features

### `src/fetch_invoices.py`
- **Read-only IMAP:** Connects via `IMAP4_SSL` (`.env` credentials), filters inclusive `DD-MM-YYYY` ranges (`SINCE`/`BEFORE`), and opens folders read-only (`BODY.PEEK[]`) to keep message flags intact.
- **Normalized keyword matching:** Folds Polish diacritics (`ł -> l`) and precompiles PL/EN regexes (`INVOICE_SUBJECT_KEYWORDS`, `CORRECTION_KEYWORDS`) with strict boundaries for short codes (`fv`, `fs`, `fks`, <= 3 chars).
- **Attachment safety:** Decodes MIME headers, sanitizes filenames (path traversal, Windows reserved names, 150-char cap), verifies `%PDF-` magic bytes, and enforces `MAX_FILE_SIZE_MB` (default `1.0`).
- **Deduplication & sorting:** Extracts PDF text in memory (`pdfplumber`), deduplicates via `SHA-256` (raw-bytes fallback for scans/errors), and routes credit notes into `corrections/`.
- **Safe output:** Saves to `cost_invoices_MM_YYYY/` with numeric suffixes to prevent overwrites; optional `--open` flag on Windows.

### `src/generate_ledger.py`
- **Robust ingestion:** Loads Allegro `przychody.xlsx` (`operacje`), `koszty.csv`, and `prowizje.csv` with `utf-8-sig`/`cp1250` fallback, delimiter detection, outer-apostrophe cleanup, header mapping, and required-column validation.
- **Localized parsing:** Converts `ISO 8601 UTC` timestamps (`koszty.csv`) to `Europe/Warsaw`, parses `DD.MM.YYYY` dates (`dayfirst=True`), and handles PL/EN currency formats, `'-'` placeholders, and unit quantities (e.g. `2 szt.`).
- **Business logic:** Splits multi-segment (`|`) offers, detects returns and Allegro Lokalnie UUIDs, excludes private purchases (`PRIVATE_KEYWORDS_FILE`/`PRIVATE_KEYWORDS`), and appends refund rows to costs.
- **Commissions cleanup:** Extracts order UUIDs, drops `Podsumowanie miesiąca` rows, and tags positive net fee entries as `Zwrot prowizji`.
- **Secure Excel export:** Prevents formula injection (CWE-1236) via `write_string()` and `'` prefixing, handles empty ranges safely, and outputs a 4-tab `Ewidencja_MM_YYYY.xlsx` workbook.

## Data Flow

```mermaid
flowchart LR
    A[Email / IMAP Mailbox] --> B[src/fetch_invoices.py]
    B --> C[cost_invoices_MM_YYYY/ & corrections/]
    D[przychody.xlsx] --> E[src/generate_ledger.py]
    F[koszty.csv] --> E
    G[prowizje.csv] --> E
    H[config/private_keywords.txt] --> E
    E --> I[Ewidencja_MM_YYYY.xlsx]
```

## How to Export Input Files from Allegro

1. **`przychody.xlsx` (Revenue):**
   - Go to `moje-allegro/sprzedaz/srodki-i-historia-operacji`.
   - Select the full month range, filter operation type to `"wpłaty"`, generate the report, and export/save as `.xlsx` (sheet name `operacje`).
2. **`koszty.csv` (Purchases):**
   - Go to `moje-allegro/moje-konto/pobieranie-swoich-danych/utworz-raport`.
   - Select `"Dane dotyczące zakupów"` in `.csv` format (contains full purchase history; the script filters by the requested date range).
3. **`prowizje.csv` (Commissions & Fees):**
   - Go to `moje-allegro/moje-konto/rachunki/rozliczenia-z-allegro`.
   - Select the full month range and include all operation types **except** `"Pobranie opłat z wpływów"`, `"Podsumowanie miesiąca"`, and `"Wpłata"`.

> **Important:** Do **not** open and re-save raw CSV exports in Microsoft Excel before running the script. Excel can corrupt UTF-8 Polish characters and auto-convert dot-decimal prices (such as `5.19`) into dates.

## Sample Output Screenshots

All screenshots below are generated exclusively from anonymized, fictional data in `samples/` (including formula-injection test strings neutralized with a leading apostrophe).

### Invoice Fetcher Console Output (`src/fetch_invoices.py`)
![Invoice fetcher console output](docs/screenshots/fetch_invoices_console.png)

### Summary (`Podsumowanie`)
![Sample ledger summary](docs/screenshots/summary.png)

### Revenue (`Przychody`)
![Sample ledger revenue](docs/screenshots/revenue.png)

### Costs (`Koszty`)
![Sample ledger costs](docs/screenshots/costs.png)

### Commissions (`Prowizje`)
![Sample ledger commissions](docs/screenshots/commissions.png)

## Known Limitations & Manual Reconciliation Steps

The scripts automate extraction and initial ledger generation, while the following checks remain manual by design:

- **Supplier shipping & quantity discounts:** Allegro's `Dane dotyczące zakupów` CSV does not include delivery costs or volume discounts (`Dostawa` defaults to `0.00` for CSV purchase rows).
- **Return rows in `Koszty`:** Refund entries are seeded from `przychody.xlsx` using customer refund amounts and refund dates. Before final accounting, replace them with actual supplier credit-note amounts, supplier offer IDs, and credit-note issue dates (or remove cancelled, unshipped orders that have no invoice).
- **Buyer details on return rows in `Przychody`:** Allegro records refund entries under `SELLER_USERNAME`; replace the buyer field with the original buyer details when required.
- **Correction classification, proformas & secondary sources:** `fetch_invoices.py` scans one IMAP account per run; review `corrections/` for false positives (e.g. refund clauses in ordinary invoice footers), note that `"faktur"` / `"invoice"` also match proforma emails, and collect invoices from secondary mailboxes or retail portals manually.
- **Glued short codes:** ASCII boundary guards (`(?<![a-z0-9])fv(?![a-z0-9])`) match `FV/123`, `FV_123`, and `FV 123` while avoiding words like `fvs`, but do not match glued codes such as `FV123/2026`.

## Tech Stack

- Python 3.10+ (ledger generator verified on Python 3.14; avoid EOL Python 3.9)
- `pandas>=2.0.0` (required for `format="ISO8601"` timestamp parsing)
- `openpyxl>=3.1.0` (reading `.xlsx` revenue exports and writing typed sample fixtures)
- `xlsxwriter>=3.1.0` (styled Excel generation and formula writing)
- `pdfplumber>=0.10.0` (in-memory PDF text extraction)
- `python-dotenv>=1.0.0` (environment configuration)

## Configuration (`.env`)

| Variable | Script | Description |
| --- | --- | --- |
| `IMAP_SERVER` | `fetch_invoices.py` | IMAP server host (e.g. `imap.gmail.com`, `imap.poczta.onet.pl`) |
| `IMAP_PORT` | `fetch_invoices.py` | SSL port (default `993`) |
| `EMAIL_USER` | `fetch_invoices.py` | Mailbox login |
| `EMAIL_PASS` | `fetch_invoices.py` | App Password (recommended with 2FA) |
| `IMAP_FOLDER` | `fetch_invoices.py` | Default folder to scan (overridden by `--folder`) |
| `DATE_START` / `DATE_END` | `fetch_invoices.py` | Optional defaults for `--start` / `--end` (`DD-MM-YYYY`) |
| `INVOICES_OUTPUT_DIR` | `fetch_invoices.py` | Base output directory (default `data/invoices`) |
| `MAX_FILE_SIZE_MB` | `fetch_invoices.py` | Max PDF attachment size in MB (default `1.0`) |
| `INVOICE_SUBJECT_KEYWORDS` | `fetch_invoices.py` | Optional comma-separated override for `DEFAULT_SUBJECT_KEYWORDS` |
| `CORRECTION_KEYWORDS` | `fetch_invoices.py` | Optional comma-separated override for `DEFAULT_CORRECTION_KEYWORDS` |
| `SELLER_USERNAME` | `generate_ledger.py` | Allegro login used to detect refund entries |
| `PRIVATE_KEYWORDS_FILE` | `generate_ledger.py` | Path to file with excluded personal purchase keywords |
| `PRIVATE_KEYWORDS` | `generate_ledger.py` | Optional inline comma-separated keyword override |

## Quick Start

### 1. Clone, create a virtual environment, and install dependencies

```bash
git clone https://github.com/szymonkozyra/ecommerce-accounting-automation.git
cd ecommerce-accounting-automation
python -m venv .venv
```

Activate it:
- Windows (PowerShell): `.venv\Scripts\Activate.ps1`
- Linux / macOS: `source .venv/bin/activate`

Install packages:

```bash
pip install -r requirements.txt
```

### 2. Configure environment variables

```bash
cp .env.example .env
cp config/private_keywords.example.txt config/private_keywords.txt
```

On Windows PowerShell use `Copy-Item` instead of `cp`. Populate `.env` with your IMAP settings and `SELLER_USERNAME`.

> **App Passwords (2FA):** If your email provider enforces 2FA (Gmail, Onet, etc.), generate a dedicated App Password in your account security settings and put it in `EMAIL_PASS` instead of your regular password.

### 3. Test with anonymized sample data

Generate the fictional `samples/przychody.xlsx` workbook (with literal string cells so formula-injection fixtures are preserved) and run the ledger generator:

```bash
python samples/create_sample_revenue_xlsx.py
python src/generate_ledger.py --start 01-03-2026 --end 31-03-2026 --input-dir samples --output-dir data/output
```

### 4. Run on real monthly data

Download cost invoice PDFs over IMAP (uses `IMAP_FOLDER` from `.env` unless `--folder` is passed):

```bash
python src/fetch_invoices.py --start 01-03-2026 --end 31-03-2026 --output-dir data/invoices
```

Build the monthly Excel ledger (place real `przychody.xlsx`, `koszty.csv`, and `prowizje.csv` in `data/input/`):

```bash
python src/generate_ledger.py --start 01-03-2026 --end 31-03-2026 --input-dir data/input --output-dir data/output
```

Append `--open` on Windows to open the generated folder or workbook automatically.

## Security & Privacy

- All credentials and account-specific settings (`IMAP_SERVER`, `EMAIL_USER`, `EMAIL_PASS`, `SELLER_USERNAME`) are loaded solely from environment variables or `.env`.
- `.gitignore` excludes `.env`, `config/private_keywords.txt`, `data/`, real `*.csv`/`*.xlsx`/`*.pdf` files, local notes, and virtual environments.
- Only fictional, anonymized fixtures reside in `samples/`, and only screenshots produced from them belong in `docs/screenshots/`.
- All untrusted strings written to Excel are neutralized against formula injection (CWE-1236).
- Downloaded PDF attachments undergo filename sanitization and `%PDF-` magic-byte verification before being written to disk.