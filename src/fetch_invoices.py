"""Download invoice PDF attachments from an IMAP mailbox with deduplication."""

from __future__ import annotations

import argparse
import email
import hashlib
import imaplib
import io
import logging
import os
import re
import sys
import unicodedata
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import datetime, timedelta
from email.header import decode_header
from email.message import Message
from pathlib import Path

import pdfplumber
from dotenv import load_dotenv

DEFAULT_SUBJECT_KEYWORDS: tuple[str, ...] = (
    # Polish
    "faktur",
    "korekt",
    "rachun",
    "paragon",
    "fv",
    "fs",
    "fks",
    "dokumenty do zamowienia",
    "dokument do twojego zamowienia",
    "dokument do zamowienia",
    "dokument sprzedaz",
    "dokumentow elektronicznych",
    "dokument elektroniczny",
    "wystawieniu dokumentow",
    "wystawienie dokumentow",
    "dowod zakupu",
    # English
    "invoice",
    "credit note",
    "credit memo",
    "receipt",
    "sales document",
    "purchase document",
    "tax document",
)

SHORT_WORD_KEYWORDS: frozenset[str] = frozenset({"fv", "fs", "fks"})

DEFAULT_CORRECTION_KEYWORDS: tuple[str, ...] = (
    "korekt",
    "koryguj",
    "storno",
    "zwrot",
    "credit note",
    "correction",
)

IMAP_MONTHS_EN: dict[int, str] = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dec",
}

WINDOWS_RESERVED_NAMES: frozenset[str] = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)

PDF_MAGIC_BYTES = b"%PDF-"
MAX_FILENAME_LENGTH = 150

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class FetchConfig:
    imap_server: str
    imap_port: int
    email_user: str
    email_pass: str
    imap_folder: str
    date_start: datetime
    date_end: datetime
    output_dir: Path
    max_file_size_mb: float
    subject_keywords: tuple[str, ...]
    correction_keywords: tuple[str, ...]
    open_output: bool = False


def normalize_text(value: str) -> str:
    """Lowercase, fold Polish diacritics, and collapse whitespace."""
    folded = value.lower().replace("ł", "l")
    ascii_folded = "".join(
        ch for ch in unicodedata.normalize("NFKD", folded)
        if not unicodedata.combining(ch)
    )
    return " ".join(ascii_folded.split())


def parse_csv_env_list(raw_value: str | None, fallback: tuple[str, ...]) -> tuple[str, ...]:
    """Parse a comma-separated env var into normalized unique terms; fall back if blank."""
    items = (
        tuple(dict.fromkeys(term for item in raw_value.split(",") if (term := normalize_text(item))))
        if raw_value
        else ()
    )
    if items:
        return items
    return tuple(dict.fromkeys(term for item in fallback if (term := normalize_text(item))))


def compile_keyword_pattern(
    keywords: Iterable[str],
    short_keywords: frozenset[str] = frozenset(),
    guard_short_len: bool = False,
) -> re.Pattern[str]:
    """Compile normalized keyword regex; guards short abbreviations with ASCII boundaries."""
    seen: set[str] = set()
    parts: list[str] = []
    for raw in keywords:
        norm = normalize_text(raw)
        if not norm or norm in seen:
            continue
        seen.add(norm)
        escaped = re.escape(norm)
        if norm in short_keywords or (guard_short_len and len(norm) <= 3):
            parts.append(rf"(?<![a-z0-9]){escaped}(?![a-z0-9])")
        else:
            parts.append(escaped)
    if not parts:
        raise ValueError("Keyword list cannot be empty after normalization.")
    return re.compile("|".join(parts))


def text_matches(text: str, pattern: re.Pattern[str]) -> bool:
    """Return True when normalized text matches the compiled keyword pattern."""
    if not text:
        return False
    return bool(pattern.search(normalize_text(text)))


def parse_cli_date(value: str) -> datetime:
    """Parse a DD-MM-YYYY date string."""
    return datetime.strptime(value.strip(), "%d-%m-%Y")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Download PDF invoice attachments from an IMAP mailbox."
    )
    parser.add_argument(
        "--start",
        default=os.getenv("DATE_START"),
        help="Start date inclusive (DD-MM-YYYY). Overrides DATE_START.",
    )
    parser.add_argument(
        "--end",
        default=os.getenv("DATE_END"),
        help="End date inclusive (DD-MM-YYYY). Overrides DATE_END.",
    )
    parser.add_argument(
        "--folder",
        default=os.getenv("IMAP_FOLDER"),
        help="IMAP folder name to scan. Overrides IMAP_FOLDER.",
    )
    parser.add_argument(
        "--output-dir",
        default=os.getenv("INVOICES_OUTPUT_DIR", "data/invoices"),
        help="Base directory for downloaded invoices.",
    )
    parser.add_argument(
        "--open",
        action="store_true",
        help="Open the destination folder after completion (Windows only).",
    )
    return parser.parse_args(argv)


def load_config(args: argparse.Namespace) -> FetchConfig:
    """Build runtime configuration from CLI arguments and environment variables."""
    imap_server = os.getenv("IMAP_SERVER", "").strip()
    email_user = os.getenv("EMAIL_USER", "").strip()
    email_pass = os.getenv("EMAIL_PASS", "").strip()
    imap_folder = (args.folder or "").strip() or "INBOX"

    missing = [
        name
        for name, value in (
            ("IMAP_SERVER", imap_server),
            ("EMAIL_USER", email_user),
            ("EMAIL_PASS", email_pass),
        )
        if not value
    ]
    if missing:
        raise ValueError(f"Missing required environment variables: {', '.join(missing)}")

    if not args.start or not args.end:
        raise ValueError("Start and end dates are required (--start/--end or DATE_START/DATE_END).")

    date_start = parse_cli_date(args.start)
    date_end = parse_cli_date(args.end)
    if date_end < date_start:
        raise ValueError("End date cannot be earlier than start date.")

    imap_port = int(os.getenv("IMAP_PORT", "993"))
    max_file_size_mb = float(os.getenv("MAX_FILE_SIZE_MB", "1.0"))
    if max_file_size_mb <= 0:
        raise ValueError("MAX_FILE_SIZE_MB must be greater than zero.")

    subject_keywords = parse_csv_env_list(
        os.getenv("INVOICE_SUBJECT_KEYWORDS"),
        DEFAULT_SUBJECT_KEYWORDS,
    )
    correction_keywords = parse_csv_env_list(
        os.getenv("CORRECTION_KEYWORDS"),
        DEFAULT_CORRECTION_KEYWORDS,
    )

    return FetchConfig(
        imap_server=imap_server,
        imap_port=imap_port,
        email_user=email_user,
        email_pass=email_pass,
        imap_folder=imap_folder,
        date_start=date_start,
        date_end=date_end,
        output_dir=Path(args.output_dir),
        max_file_size_mb=max_file_size_mb,
        subject_keywords=subject_keywords,
        correction_keywords=correction_keywords,
        open_output=bool(args.open),
    )


def format_imap_date(dt: datetime) -> str:
    """Format a datetime as an IMAP search date string independent of system locale."""
    return f"{dt.day:02d}-{IMAP_MONTHS_EN[dt.month]}-{dt.year}"


def decode_mime_header(raw_header: str | None) -> str:
    """Safely decode MIME-encoded email headers with charset fallbacks."""
    if not raw_header:
        return ""
    try:
        decoded_parts = decode_header(raw_header)
    except (ValueError, TypeError) as exc:
        logger.warning("Failed to parse MIME header: %s", exc)
        return str(raw_header)

    result: list[str] = []
    for content, charset in decoded_parts:
        if isinstance(content, bytes):
            encoding = charset or "utf-8"
            try:
                result.append(content.decode(encoding, errors="replace"))
            except LookupError:
                result.append(content.decode("utf-8", errors="replace"))
        else:
            result.append(str(content))
    return "".join(result)


def sanitize_filename(raw_name: str) -> str:
    """Sanitize attachment filenames against path traversal and Windows restrictions."""
    cleaned = re.sub(r"[\r\n\t\x00-\x1f]+", " ", raw_name).strip()
    cleaned = cleaned.replace("\\", "/")
    cleaned = Path(cleaned).name
    cleaned = re.sub(r'[/*?:"<>|]+', "_", cleaned)
    cleaned = cleaned.strip(" .")

    path_obj = Path(cleaned)
    stem = path_obj.stem.strip(" .") or "invoice"
    suffix = path_obj.suffix.lower() or ".pdf"

    if stem.upper() in WINDOWS_RESERVED_NAMES:
        stem = f"_{stem}"

    max_stem_len = max(1, MAX_FILENAME_LENGTH - len(suffix))
    stem = stem[:max_stem_len]
    return f"{stem}{suffix}"


def get_unique_dir(base_dir: Path) -> Path:
    """Return a non-existing directory path by appending a numeric suffix if needed."""
    if not base_dir.exists():
        return base_dir
    counter = 1
    while base_dir.with_name(f"{base_dir.name}({counter})").exists():
        counter += 1
    return base_dir.with_name(f"{base_dir.name}({counter})")


def get_unique_file_path(directory: Path, filename: str) -> Path:
    """Return a non-existing file path inside directory by appending a numeric suffix."""
    candidate = directory / filename
    if not candidate.exists():
        return candidate
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 1
    while (directory / f"{stem}({counter}){suffix}").exists():
        counter += 1
    return directory / f"{stem}({counter}){suffix}"


def analyze_pdf_bytes(
    payload: bytes,
    correction_pattern: re.Pattern[str],
) -> tuple[str, bool]:
    """Extract PDF text in memory to compute a SHA-256 fingerprint and detect corrections."""
    try:
        with pdfplumber.open(io.BytesIO(payload)) as pdf:
            full_text = "".join(page.extract_text() or "" for page in pdf.pages)
    except Exception as exc:
        logger.warning("Could not extract text from PDF attachment: %s", exc)
        return hashlib.sha256(payload).hexdigest(), False

    text_normalized = normalize_text(full_text)
    is_correction = bool(text_normalized and correction_pattern.search(text_normalized))
    alnum_text = "".join(ch for ch in text_normalized if ch.isalnum())
    if not alnum_text:
        return hashlib.sha256(payload).hexdigest(), is_correction

    digest = hashlib.sha256(alnum_text.encode("utf-8")).hexdigest()
    return digest, is_correction


def extract_message_from_fetch(fetch_data: list[object] | None) -> Message | None:
    """Extract email.message.Message object from an IMAP FETCH response."""
    if not fetch_data:
        return None
    for part in fetch_data:
        if isinstance(part, tuple) and len(part) >= 2 and isinstance(part[1], (bytes, bytearray)):
            return email.message_from_bytes(bytes(part[1]))
    return None


def quote_imap_folder(folder_name: str) -> str:
    """Quote an IMAP mailbox name when it contains whitespace or quotes."""
    if any(ch in folder_name for ch in (" ", '"', "\\")):
        escaped = folder_name.replace("\\", "\\\\").replace('"', '\\"')
        return f'"{escaped}"'
    return folder_name


def safe_logout(mail: imaplib.IMAP4_SSL | None) -> None:
    """Safely close an IMAP connection without masking original exceptions."""
    if mail is None:
        return
    try:
        mail.logout()
    except (imaplib.IMAP4.error, OSError):
        pass


def fetch_invoices(config: FetchConfig) -> int:
    """Connect to IMAP, filter invoice emails, deduplicate PDFs, and save them."""
    logger.info(
        "Scanning IMAP folder '%s' from %s to %s",
        config.imap_folder,
        config.date_start.strftime("%d-%m-%Y"),
        config.date_end.strftime("%d-%m-%Y"),
    )

    subject_pattern = compile_keyword_pattern(
        config.subject_keywords,
        short_keywords=SHORT_WORD_KEYWORDS,
        guard_short_len=True,
    )
    correction_pattern = compile_keyword_pattern(config.correction_keywords)

    mail: imaplib.IMAP4_SSL | None = None
    seen_hashes: set[str] = set()
    downloaded_count = 0
    skipped_duplicates = 0
    skipped_oversized = 0
    skipped_invalid_pdf = 0

    try:
        mail = imaplib.IMAP4_SSL(config.imap_server, config.imap_port)
        mail.login(config.email_user, config.email_pass)

        # VERIFY: Non-ASCII folder names (Polish diacritics) require IMAP modified UTF-7 encoding.
        folder_arg = quote_imap_folder(config.imap_folder)
        status, _ = mail.select(folder_arg, readonly=True)
        if status != "OK":
            raise RuntimeError(f"IMAP folder '{config.imap_folder}' could not be selected.")

        imap_start = format_imap_date(config.date_start)
        imap_end_exclusive = format_imap_date(config.date_end + timedelta(days=1))
        search_query = f'(SINCE "{imap_start}" BEFORE "{imap_end_exclusive}")'

        status, messages = mail.search(None, search_query)
        if status != "OK" or not messages or not messages[0]:
            logger.info("No messages found for search query: %s", search_query)
            return 0

        message_ids = messages[0].split()
        logger.info("Found %d messages to inspect.", len(message_ids))

        month_dir_name = f"cost_invoices_{config.date_start.strftime('%m_%Y')}"
        target_dir = get_unique_dir(config.output_dir / month_dir_name)
        corrections_dir = target_dir / "corrections"

        for msg_id in message_ids:
            try:
                fetch_status, msg_data = mail.fetch(msg_id, "(BODY.PEEK[])")
                if fetch_status != "OK":
                    logger.warning("Failed to fetch message ID %s (status=%s)", msg_id, fetch_status)
                    continue

                msg = extract_message_from_fetch(msg_data)
                if msg is None:
                    continue

                subject = decode_mime_header(msg.get("Subject"))
                if not text_matches(subject, subject_pattern):
                    continue

                for part in msg.walk():
                    if part.is_multipart():
                        continue

                    raw_filename = decode_mime_header(part.get_filename())
                    if not raw_filename or not raw_filename.strip().lower().endswith(".pdf"):
                        continue

                    safe_name = sanitize_filename(raw_filename)
                    payload = part.get_payload(decode=True)
                    if not payload:
                        continue

                    if not payload.lstrip().startswith(PDF_MAGIC_BYTES):
                        skipped_invalid_pdf += 1
                        logger.warning("Skipped '%s': invalid PDF header.", safe_name)
                        continue

                    size_mb = len(payload) / (1024 * 1024)
                    if size_mb > config.max_file_size_mb:
                        skipped_oversized += 1
                        logger.warning(
                            "Skipped '%s': file size %.2f MB exceeds limit %.2f MB.",
                            safe_name,
                            size_mb,
                            config.max_file_size_mb,
                        )
                        continue

                    content_hash, is_correction = analyze_pdf_bytes(
                        payload, correction_pattern
                    )
                    if content_hash in seen_hashes:
                        skipped_duplicates += 1
                        logger.info("Skipped duplicate attachment: '%s'", safe_name)
                        continue

                    dest_dir = corrections_dir if is_correction else target_dir
                    dest_dir.mkdir(parents=True, exist_ok=True)
                    final_path = get_unique_file_path(dest_dir, safe_name)
                    final_path.write_bytes(payload)

                    seen_hashes.add(content_hash)

                    downloaded_count += 1
                    doc_type = "CORRECTION" if is_correction else "INVOICE"
                    logger.info("[%s] Saved: %s", doc_type, final_path.name)

            except Exception as exc:
                logger.error("Error processing message ID %s: %s", msg_id, exc)
                continue

        logger.info(
            "Done. Downloaded: %d | Duplicates skipped: %d | Oversized skipped: %d | Invalid PDF skipped: %d",
            downloaded_count,
            skipped_duplicates,
            skipped_oversized,
            skipped_invalid_pdf,
        )

        if downloaded_count > 0:
            logger.info("Output directory: %s", target_dir.resolve())
            if config.open_output and sys.platform == "win32":
                os.startfile(str(target_dir.resolve()))  # type: ignore[attr-defined]
        else:
            logger.info("No matching invoice PDFs downloaded; no folder created.")

        return downloaded_count
    finally:
        safe_logout(mail)


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    logging.getLogger("pdfminer").setLevel(logging.ERROR)


def main(argv: list[str] | None = None) -> int:
    load_dotenv()
    configure_logging()
    try:
        args = parse_args(argv)
        config = load_config(args)
        fetch_invoices(config)
        return 0
    except Exception as exc:
        logger.error("Execution failed: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())