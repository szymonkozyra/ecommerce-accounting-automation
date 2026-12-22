# Ecommerce Accounting Automation

Python CLI tools that automate two repetitive monthly bookkeeping tasks for e-commerce sellers on Allegro:

1. Downloading supplier cost invoice PDFs from an IMAP mailbox with diacritic-insensitive keyword filtering, SHA-256 deduplication, and correction separation.
2. Transforming raw Allegro revenue, purchase cost, and commission exports into a formatted Excel ledger with dynamic summary formulas.

## Implemented Features

### `src/fetch_invoices.py`
- Connects securely over `IMAP4_SSL` using credentials loaded from `.env` and opens the target mailbox folder in read-only mode (`BODY.PEEK[]` avoids changing message flags).
- Filters emails by an inclusive date range (`DD-MM-YYYY`) using locale-independent IMAP search dates (`SINCE` / `BEFORE`).
- Normalizes text (lowercase, Polish diacritic folding with `ł -> l`, whitespace collapsing) before matching both email subjects and PDF correction keywords.
- Precompiles regex patterns supporting Polish and English default keywords (16 PL + 7 EN) configurable via `INVOICE_SUBJECT_KEYWORDS` and `CORRECTION_KEYWORDS`, using strict ASCII boundaries `(?<![a-z0-9])...(?![a-z0-9])` for short codes (`fv`, `fs`, `fks`, and any custom term up to 3 characters).
- Decodes MIME headers with unknown-charset fallback and sanitizes attachment filenames against path traversal, control characters, and Windows reserved device names (`CON`, `PRN`, `AUX`, `NUL`, `COM1-9`, `LPT1-9`), capping length at 150 characters.
- Validates `%PDF-` header magic bytes and enforces `MAX_FILE_SIZE_MB` (default `1.0`).
- Extracts PDF text in memory via `pdfplumber` (no temporary file written to disk), computes a `SHA-256` fingerprint from normalized alphanumeric text (falling back to raw PDF bytes for scanned/image-only PDFs or extraction errors), skips duplicates within a run, and routes detected credit notes/corrections into a `corrections/` subfolder.
- Saves files into `cost_invoices_MM_YYYY/` (appending numeric suffixes such as `(1)` to prevent overwriting existing folders or identically named PDFs).
- Supports an optional `--open` flag on Windows to open the destination directory.

### `src/generate_ledger.py`
- Loads three Allegro exports: revenue workbook (`.xlsx`, sheet `operacje`), purchase costs (`.csv`), and commissions/fees (`.csv`).
- Reads CSV files using `utf-8-sig` with `cp1250` fallback and delimiter detection (`;`, `,`, `\t`), stripping outer wrapping apostrophes added by Allegro exports without destroying internal apostrophes.
- Maps source headers to canonical names without duplicate target collisions and validates required columns before processing.
- Parses mixed date formats safely: **ISO 8601 UTC** timestamps in `koszty.csv` are parsed with `format="ISO8601"` and converted to `Europe/Warsaw` local time, while `DD.MM.YYYY HH:MM` timestamps in `przychody.xlsx` and `prowizje.csv` are parsed with `dayfirst=True`.
- Parses Polish and English currency formats (non-breaking spaces, Unicode minus, `zł`/`PLN`, mixed separators, and `'-'` placeholders on refund shipping cells) as well as integer or unit-labeled quantities (e.g. `2 szt.`).
- Splits Allegro offer descriptions (including multi-segment `|` orders), detects returns (via operation text, `refund` wording, or `SELLER_USERNAME`), labels Allegro Lokalnie UUID offers, and calculates unit prices safely.
- Excludes personal/private purchases via escaped regex matching from `PRIVATE_KEYWORDS_FILE` or `PRIVATE_KEYWORDS`.
- Appends revenue return rows as cost correction entries (see known limitations below).
- Extracts order UUIDs from `Szczegóły operacji`, filters out `Podsumowanie miesiąca` summary rows if present, and labels positive net fee rows as `Zwrot prowizji`.
- Prevents Excel formula injection (CWE-1236) by writing untrusted text strictly via `write_string()` and prefixing values starting with `=`, `+`, `-`, `@`, `\t`, or `\r` with `'`.
- Handles empty datasets safely (writes `0.0` instead of invalid `SUM(J2:J1)` ranges) and outputs a formatted 4-tab workbook (`Ewidencja_MM_YYYY.xlsx`).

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

## Generated Excel Structure

| Sheet | Column | Header | Description |
| --- | --- | --- | --- |
| `Podsumowanie` | A | `Kategoria` | `SUMA PRZYCHODÓW`, `SUMA KOSZTÓW TOWARÓW`, `SUMA PROWIZJI ALLEGRO`, `ZYSK NETTO (SALDO)` |
| `Podsumowanie` | B | `Wartość (PLN)` | Links to sheet totals (`=Przychody!J{row}`, `=Koszty!H{row}`, `=Prowizje!F{row}`) and net balance `=B2-B3+B4` (`Obciążenia` are negative) |
| `Przychody` | A | `Lp.` | Sequential row index |
| `Przychody` | B | `Data` | Operation date (`DD.MM.YYYY`) |
| `Przychody` | C | `Identyfikator płatności` | Payment UUID |
| `Przychody` | D | `Kupujący` | Buyer login and address string (sanitized against formula injection) |
| `Przychody` | E | `Numer oferty/zwrotu` | Offer ID or `[ZWROT]` + reference ID |
| `Przychody` | F | `Tytuł` | Parsed offer title(s) or refund description |
| `Przychody` | G | `Ilość sztuk` | Parsed integer quantity |
| `Przychody` | H | `Cena` | Unit price excluding shipping: `(total - shipping) / qty` |
| `Przychody` | I | `Dostawa` | Shipping amount (`0.00` if `'-'`, negative for returns) |
| `Przychody` | J | `Razem` | Total operation amount (red highlight if `< 0`; total row uses `=SUM(J2:J{n})`) |
| `Przychody` | K | `Suma narastająco` | Cumulative running sum of `Razem` |
| `Koszty` | A | `Lp.` | Sequential row index |
| `Koszty` | B | `Data` | Purchase date (`Europe/Warsaw`) or return date (`DD.MM.YYYY`) |
| `Koszty` | C | `Numer oferty` | Supplier offer ID (stored as text) or `[ZWROT]` |
| `Koszty` | D | `Tytuł` | Offer title or cost adjustment description |
| `Koszty` | E | `Ilość sztuk` | Parsed integer quantity |
| `Koszty` | F | `Cena jedn.` | Unit cost |
| `Koszty` | G | `Dostawa` | Shipping (`0.00` for CSV rows, return shipping for refund rows) |
| `Koszty` | H | `Razem` | `round(qty * unit_price, 2)` or refund amount (red highlight for returns/`< 0`; total row uses `=SUM(H2:H{n})`) |
| `Prowizje` | A | `Lp.` | Sequential row index |
| `Prowizje` | B | `Data` | Fee operation date (`DD.MM.YYYY`) |
| `Prowizje` | C | `Numer zamówienia` | Order UUID extracted from `Szczegóły operacji` |
| `Prowizje` | D | `Tytuł` | Offer/operation name (`Nazwa oferty`) |
| `Prowizje` | E | `Typ operacji` | `Zwrot prowizji` if net amount `> 0`, otherwise original `Typ operacji` |
| `Prowizje` | F | `Kwota` | `round(Uznania + Obciążenia, 2)` (green highlight if `> 0`; total row uses `=SUM(F2:F{n})`) |

## Known Limitations & Manual Reconciliation Steps

The scripts automate extraction and initial ledger generation, while the following checks remain manual by design:

- **Supplier shipping & quantity discounts:** Allegro's `Dane dotyczące zakupów` CSV does not include delivery costs or volume discounts (`Dostawa` defaults to `0.00` for CSV purchase rows).
- **Return rows in `Koszty`:** Refund entries are seeded from `przychody.xlsx` using customer refund amounts and refund dates. Before final accounting, replace them with actual supplier credit-note amounts, supplier offer IDs, and credit-note issue dates (or remove cancelled, unshipped orders that have no invoice).
- **Buyer details on return rows in `Przychody`:** Allegro records refund entries under `SELLER_USERNAME`; replace the buyer field with the original buyer details when required.
- **Duplicate rows in `koszty.csv`:** Because the purchase export has no order ID, identical rows purchased in the same second are not automatically dropped.
- **Correction classification, proformas & secondary sources:** `fetch_invoices.py` scans one IMAP account per run; review `corrections/` for false positives (e.g. refund clauses in ordinary invoice footers), note that `"faktur"` / `"invoice"` also match proforma emails, and collect invoices from secondary mailboxes or retail portals manually.
- **Glued short codes:** ASCII boundary guards (`(?<![a-z0-9])fv(?![a-z0-9])`) match `FV/123`, `FV_123`, and `FV 123` while avoiding words like `fvs`, but do not match glued codes such as `FV123/2026`.
- **Non-ASCII IMAP folder names:** Folder names with Polish diacritics require IMAP modified UTF-7 encoding; ASCII names are recommended.
- **Non-automated documents:** Monthly Allegro commission invoices, bank statements, off-Allegro purchases, and private asset sale deductions are handled outside these scripts.
- **Re-indexing after manual edits:** If you manually delete rows in `Koszty` inside Excel, renumber `Lp.` and re-sort by date.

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
- `przychody.xlsx` contains real buyer PII (names, company names, and postal addresses, covered by GDPR/RODO). Never commit raw exports, generated ledgers, invoices, or unredacted screenshots.
- `.gitignore` excludes `.env`, `config/private_keywords.txt`, `data/`, real `*.csv`/`*.xlsx`/`*.pdf` files, local notes, and virtual environments.
- Only fictional, anonymized fixtures reside in `samples/`, and only screenshots produced from them belong in `docs/screenshots/`.
- All untrusted strings written to Excel are neutralized against formula injection (CWE-1236).
- Downloaded PDF attachments undergo filename sanitization and `%PDF-` magic-byte verification before being written to disk.

## Roadmap

- Add `pytest` unit tests for text normalization, regex keyword matching, date parsing (`ISO 8601 UTC` + `DD.MM.YYYY`), currency parsing, formula sanitization, filename sanitization, and offer description splitting.
- Add persistent hash storage (SQLite/JSON) in `src/fetch_invoices.py` to deduplicate invoices across overlapping runs.
- Support multiple IMAP accounts in a single run, proforma exclusion keywords, and IMAP modified UTF-7 encoding for non-ASCII mailbox folder names.
- Unify both scripts behind a single subcommand CLI entrypoint.
- Evaluate optional Allegro REST API and KSeF API integrations to replace manual report exports and invoice checks.