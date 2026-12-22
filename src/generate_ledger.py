"""Process Allegro sales, purchase cost, and commission exports into an Excel ledger."""

from __future__ import annotations

import argparse
import csv
import logging
import math
import os
import re
import sys
import warnings
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import xlsxwriter
from dotenv import load_dotenv

UUID_PATTERN = re.compile(
    r"[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}",
    re.IGNORECASE,
)
REFUND_UUID_PATTERN = re.compile(
    r"refund of payment\s+([a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12})",
    re.IGNORECASE,
)
QTY_PATTERN = re.compile(r"(\d+)\s*szt", re.IGNORECASE)
FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")

# VERIFY: Confirm these exact sheet/column names match your real Allegro exports.
REQUIRED_REVENUE_COLS = frozenset({"data", "kwota", "oferta", "identyfikator", "kupujący"})
REQUIRED_COST_COLS = frozenset({"Data", "Tytuł", "Sztuk", "Cena", "Numer oferty"})
REQUIRED_COMMISSION_COLS = frozenset({"Data", "Tytuł", "Typ", "Uznania", "Obciążenia", "Szczegóły"})

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class LedgerConfig:
    date_start: datetime
    date_end: datetime
    revenue_path: Path
    costs_path: Path
    commissions_path: Path
    revenue_sheet: str
    output_dir: Path
    seller_username: str
    private_keywords: tuple[str, ...]
    open_output: bool = False


def parse_cli_date(value: str) -> datetime:
    """Parse a DD-MM-YYYY date string."""
    return datetime.strptime(value.strip(), "%d-%m-%Y")


ISO_DATETIME_PATTERN = re.compile(
    r"^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?)?$"
)


def strip_wrapping_apostrophes(value: Any) -> str:
    """Strip only outer single quotes added by Allegro CSV exports."""
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if len(text) >= 2 and text.startswith("'") and text.endswith("'"):
        return text[1:-1].strip()
    return text.lstrip("'").strip()


def to_naive_datetime(series: pd.Series, local_tz: str = "Europe/Warsaw") -> pd.Series:
    """Parse ISO 8601 UTC timestamps and DD.MM.YYYY local dates into naive local datetimes."""
    cleaned = series.map(strip_wrapping_apostrophes)
    iso_mask = cleaned.str.match(ISO_DATETIME_PATTERN)
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

    if iso_mask.any():
        iso_parsed = pd.to_datetime(
            cleaned[iso_mask],
            format="ISO8601",
            utc=True,
            errors="coerce",
        )
        result.loc[iso_mask] = iso_parsed.dt.tz_convert(local_tz).dt.tz_localize(None)

    non_iso_mask = ~iso_mask & (cleaned != "")
    if non_iso_mask.any():
        other = pd.to_datetime(cleaned[non_iso_mask], dayfirst=True, errors="coerce")
        if isinstance(other.dtype, pd.DatetimeTZDtype):
            other = other.dt.tz_convert(local_tz).dt.tz_localize(None)
        result.loc[non_iso_mask] = other

    return result


def load_private_keywords() -> tuple[str, ...]:
    """Load private purchase filter keywords from PRIVATE_KEYWORDS_FILE or PRIVATE_KEYWORDS."""
    keywords: list[str] = []
    file_env = os.getenv("PRIVATE_KEYWORDS_FILE", "").strip()
    if file_env:
        kw_path = Path(file_env)
        if kw_path.exists():
            lines = kw_path.read_text(encoding="utf-8-sig").splitlines()
            keywords.extend(
                line.strip()
                for line in lines
                if line.strip() and not line.strip().startswith("#")
            )
        else:
            logger.warning("PRIVATE_KEYWORDS_FILE not found: %s", kw_path)

    inline_env = os.getenv("PRIVATE_KEYWORDS", "").strip()
    if inline_env:
        keywords.extend(item.strip() for item in inline_env.split(",") if item.strip())

    return tuple(dict.fromkeys(keywords))


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build an Excel revenue, cost, commission, and summary ledger from Allegro exports."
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
        "--input-dir",
        default=os.getenv("INPUT_DIR", "data/input"),
        help="Directory containing input exports.",
    )
    parser.add_argument(
        "--output-dir",
        default=os.getenv("OUTPUT_DIR", "data/output"),
        help="Directory for the generated Excel workbook.",
    )
    parser.add_argument(
        "--revenue-file",
        default=os.getenv("REVENUE_FILE", "przychody.xlsx"),
        help="Revenue workbook filename relative to --input-dir (or absolute path).",
    )
    parser.add_argument(
        "--costs-file",
        default=os.getenv("COSTS_FILE", "koszty.csv"),
        help="Costs CSV filename relative to --input-dir (or absolute path).",
    )
    parser.add_argument(
        "--commissions-file",
        default=os.getenv("COMMISSIONS_FILE", "prowizje.csv"),
        help="Commissions CSV filename relative to --input-dir (or absolute path).",
    )
    parser.add_argument(
        "--revenue-sheet",
        default=os.getenv("REVENUE_SHEET", "operacje"),
        help="Worksheet name inside the revenue Excel workbook.",
    )
    parser.add_argument(
        "--open",
        action="store_true",
        help="Open generated workbook after completion (Windows only).",
    )
    return parser.parse_args(argv)


def resolve_input_path(input_dir: Path, value: str) -> Path:
    candidate = Path(value)
    return candidate if candidate.is_absolute() else input_dir / candidate


def load_config(args: argparse.Namespace) -> LedgerConfig:
    if not args.start or not args.end:
        raise ValueError("Start and end dates are required (--start/--end or DATE_START/DATE_END).")

    date_start = parse_cli_date(args.start)
    date_end = parse_cli_date(args.end)
    if date_end < date_start:
        raise ValueError("End date cannot be earlier than start date.")

    input_dir = Path(args.input_dir)
    revenue_path = resolve_input_path(input_dir, args.revenue_file)
    costs_path = resolve_input_path(input_dir, args.costs_file)
    commissions_path = resolve_input_path(input_dir, args.commissions_file)

    missing_files = [
        str(path) for path in (revenue_path, costs_path, commissions_path) if not path.is_file()
    ]
    if missing_files:
        raise FileNotFoundError(f"Missing required input files: {', '.join(missing_files)}")

    return LedgerConfig(
        date_start=date_start,
        date_end=date_end,
        revenue_path=revenue_path,
        costs_path=costs_path,
        commissions_path=commissions_path,
        revenue_sheet=args.revenue_sheet,
        output_dir=Path(args.output_dir),
        seller_username=os.getenv("SELLER_USERNAME", "").strip().lower(),
        private_keywords=load_private_keywords(),
        open_output=bool(args.open),
    )


def get_unique_file_path(path: Path) -> Path:
    """Return a non-existing path by appending a numeric suffix if needed."""
    if not path.exists():
        return path
    counter = 1
    while path.with_name(f"{path.stem}({counter}){path.suffix}").exists():
        counter += 1
    return path.with_name(f"{path.stem}({counter}){path.suffix}")


def sanitize_excel_text(value: Any) -> str:
    """Prevent Excel/CSV formula injection on untrusted text values."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value)
    if text and text.startswith(FORMULA_PREFIXES):
        return f"'{text}"
    return text


def parse_money(val: Any) -> float:
    """Parse Polish or English formatted currency values safely into floats."""
    if val is None or pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(float(val)) else 0.0

    raw = str(val).strip()
    if not raw or raw.lower() in {"nan", "-"}:
        return 0.0

    cleaned = (
        raw.replace("'", "")
        .replace("\u2212", "-")
        .replace("\xa0", "")
        .replace("\u202f", "")
        .replace(" ", "")
    )
    cleaned = re.sub(r"(?i)(zł|zl|pln)", "", cleaned)

    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")

    try:
        parsed = float(cleaned)
        return parsed if math.isfinite(parsed) else 0.0
    except ValueError:
        logger.warning("Could not parse monetary value %r; defaulting to 0.0.", raw)
        return 0.0


def parse_quantity(val: Any) -> int:
    """Parse quantity strings such as '2 szt.' into integers."""
    if val is None or pd.isna(val):
        return 0
    raw = str(val).strip()
    if not raw or raw.lower() == "nan":
        return 0
    cleaned = raw.replace("'", "").replace("\xa0", " ").replace(",", ".")
    cleaned = re.sub(r"(?i)\s*szt\.?\s*", "", cleaned).strip()
    try:
        return int(float(cleaned))
    except ValueError:
        logger.warning("Could not parse quantity value %r; defaulting to 0.", raw)
        return 0


def detect_delimiter(sample_text: str) -> str:
    """Detect CSV delimiter among semicolon, comma, and tab."""
    header_line = next((line for line in sample_text.splitlines() if line.strip()), "")
    try:
        dialect = csv.Sniffer().sniff(sample_text, delimiters=";,\t")
        if dialect.delimiter in {";", ",", "\t"}:
            return dialect.delimiter
    except csv.Error:
        pass

    counts = {sep: header_line.count(sep) for sep in (";", ",", "\t")}
    best_sep = max(counts, key=counts.get)  # type: ignore[arg-type]
    return best_sep if counts[best_sep] > 0 else ";"


def read_csv_robust(path: Path) -> pd.DataFrame:
    """Read a CSV trying UTF-8-SIG then CP1250 with delimiter detection."""
    last_error: UnicodeDecodeError | None = None
    for encoding in ("utf-8-sig", "cp1250"):
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                sample = handle.read(8192)
            delimiter = detect_delimiter(sample)
            df = pd.read_csv(path, sep=delimiter, encoding=encoding, dtype=str)
            df.columns = [str(col).lstrip("\ufeff").replace("'", "").strip() for col in df.columns]
            logger.info("Loaded %s (encoding=%s, sep=%r, rows=%d)", path.name, encoding, delimiter, len(df))
            return df
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    raise ValueError(f"Failed to decode CSV '{path}' as UTF-8 or CP1250.") from last_error


def map_columns_by_rules(
    columns: list[str],
    rules: dict[str, tuple[str, ...]],
) -> dict[str, str]:
    """Map source CSV column names to canonical names without creating duplicate targets."""
    rename_map: dict[str, str] = {}
    used_sources: set[str] = set()
    for target, substrings in rules.items():
        for col in columns:
            if col in used_sources:
                continue
            col_lower = col.lower()
            if any(sub.lower() in col_lower for sub in substrings):
                rename_map[col] = target
                used_sources.add(col)
                break
    return rename_map


def validate_required_columns(df: pd.DataFrame, required: frozenset[str], source_name: str) -> None:
    missing = sorted(required - set(df.columns))
    if missing:
        raise ValueError(
            f"Missing required columns in {source_name}: {', '.join(missing)}. "
            f"Available columns: {', '.join(map(str, df.columns))}"
        )


def parse_offer_description(desc_raw: str, is_return: bool) -> tuple[str, str, int]:
    """Split Allegro offer field into offer/return identifier, clean title, and unit count."""
    normalized = desc_raw.replace(
        "Supplement for refund of payment",
        "Uzupełnienie za zwrot płatności",
    )
    orig_payment_uuid = ""
    if is_return:
        match_uuid = REFUND_UUID_PATTERN.search(desc_raw)
        if match_uuid:
            orig_payment_uuid = match_uuid.group(1)

    segments = [seg.strip() for seg in normalized.split("|")]
    total_qty = 0.0
    titles: list[str] = []
    nr_of_base = ""

    for idx, segment in enumerate(segments):
        parts = [part.strip() for part in segment.split(";")]
        if not parts:
            continue
        if idx == 0:
            nr_of_base = parts[0]

        last_part = parts[-1]
        match_qty = QTY_PATTERN.search(last_part)
        # Note: preserved original business logic; review refund segments without 'szt'.
        total_qty += float(match_qty.group(1)) if match_qty else 1.0

        if match_qty:
            titles.append("; ".join(parts[1:-1]) if len(parts) > 2 else parts[0])
        else:
            titles.append("; ".join(parts[1:]) if len(parts) > 1 else parts[0])

    if is_return:
        full_title = f"Uzupełnienie za zwrot płatności {orig_payment_uuid}".strip()
        nr_of_disp = f"[ZWROT]\n{nr_of_base}"
    else:
        full_title = " | ".join(dict.fromkeys(titles))
        full_title = UUID_PATTERN.sub("", full_title).strip()
        full_title = re.sub(r"^;\s*|;\s*$", "", full_title)
        if "-" in nr_of_base and len(nr_of_base) > 25:
            full_title = f"[Allegro Lokalnie] {full_title}"
        nr_of_disp = nr_of_base

    return nr_of_disp, full_title, int(total_qty)


def build_revenue_frame(
    config: LedgerConfig,
    dt_start: pd.Timestamp,
    dt_end_exclusive: pd.Timestamp,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Load, filter, and transform revenue operations from the Excel export."""
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
        df = pd.read_excel(config.revenue_path, sheet_name=config.revenue_sheet, engine="openpyxl")

    df.columns = [str(col).strip() for col in df.columns]
    validate_required_columns(
        df,
        REQUIRED_REVENUE_COLS,
        f"{config.revenue_path.name} [{config.revenue_sheet}]",
    )

    df = df.dropna(subset=["data", "kwota"]).copy()
    df["dt"] = to_naive_datetime(df["data"])
    dropped_dates = int(df["dt"].isna().sum())
    if dropped_dates:
        logger.warning("Dropped %d revenue rows with unparseable dates.", dropped_dates)
    df = df.dropna(subset=["dt"])
    df = df[(df["dt"] >= dt_start) & (df["dt"] < dt_end_exclusive)].sort_values("dt", ascending=True)

    if df.empty:
        empty_view = pd.DataFrame(
            columns=[
                "Lp.",
                "Data",
                "Identyfikator płatności",
                "Kupujący",
                "Numer oferty/zwrotu",
                "Tytuł",
                "Ilość sztuk",
                "Cena",
                "Dostawa",
                "Razem",
                "Suma narastająco",
            ]
        )
        return df, empty_view

    def classify_row(row: pd.Series) -> tuple[float, float, bool]:
        op_text = str(row.get("operacja", "")).lower()
        offer_text = str(row.get("oferta", "")).lower()
        buyer_text = str(row.get("kupujący", "")).lower()
        seller_match = bool(config.seller_username and config.seller_username in buyer_text)
        is_ret = "zwrot" in op_text or "refund" in offer_text or seller_match
        val = parse_money(row["kwota"])
        shipping = parse_money(row.get("dostawa", 0.0))
        return (-abs(val) if is_ret else abs(val), -abs(shipping) if is_ret else abs(shipping), is_ret)

    classified = df.apply(classify_row, axis=1)
    df["val"] = [item[0] for item in classified]
    df["dostawa_val"] = [item[1] for item in classified]
    df["is_return"] = [item[2] for item in classified]
    df["sum_n"] = df["val"].cumsum()

    parsed_offers = df.apply(
        lambda row: parse_offer_description(
            "" if pd.isna(row["oferta"]) else str(row["oferta"]),
            bool(row["is_return"]),
        ),
        axis=1,
    )
    df["nr_disp"] = [item[0] for item in parsed_offers]
    df["tyt_of"] = [item[1] for item in parsed_offers]
    df["il_of"] = [item[2] for item in parsed_offers]
    df["cena_jedn"] = df.apply(
        lambda row: round((row["val"] - row["dostawa_val"]) / row["il_of"], 2)
        if row["il_of"] != 0
        else 0.0,
        axis=1,
    )

    view_df = pd.DataFrame(
        {
            "Lp.": range(1, len(df) + 1),
            "Data": df["dt"].dt.strftime("%d.%m.%Y"),
            "Identyfikator płatności": df["identyfikator"].fillna("").astype(str),
            "Kupujący": df["kupujący"].fillna("").astype(str).str.replace(";", "; ", regex=False),
            "Numer oferty/zwrotu": df["nr_disp"],
            "Tytuł": df["tyt_of"],
            "Ilość sztuk": df["il_of"].astype(int),
            "Cena": df["cena_jedn"].astype(float),
            "Dostawa": df["dostawa_val"].astype(float),
            "Razem": df["val"].astype(float),
            "Suma narastająco": df["sum_n"].astype(float),
        }
    )
    return df, view_df


def build_costs_frame(
    config: LedgerConfig,
    df_revenue: pd.DataFrame,
    dt_start: pd.Timestamp,
    dt_end_exclusive: pd.Timestamp,
) -> pd.DataFrame:
    """Load purchase costs CSV, filter private keywords, and append return adjustments."""
    df_raw = read_csv_robust(config.costs_path)
    rename_map = map_columns_by_rules(
        list(df_raw.columns),
        {
            "Tytuł": ("Tytu",),
            "Data": ("Data",),
            "Sztuk": ("Liczba", "Sztuk"),
            "Cena": ("Cena",),
        },
    )
    df_k = df_raw.rename(columns=rename_map)
    validate_required_columns(df_k, REQUIRED_COST_COLS, config.costs_path.name)

    df_k["dt"] = to_naive_datetime(df_k["Data"].fillna("").astype(str).str.replace("'", "", regex=False))
    dropped_dates = int(df_k["dt"].isna().sum())
    if dropped_dates:
        logger.warning("Dropped %d cost rows with unparseable dates.", dropped_dates)
    df_k = df_k.dropna(subset=["dt"])
    df_k = df_k[(df_k["dt"] >= dt_start) & (df_k["dt"] < dt_end_exclusive)]

    if config.private_keywords:
        pattern = "|".join(re.escape(kw) for kw in config.private_keywords)
        before_count = len(df_k)
        df_k = df_k[~df_k["Tytuł"].fillna("").astype(str).str.contains(pattern, case=False, na=False)]
        logger.info("Filtered out %d private purchase rows.", before_count - len(df_k))

    rows: list[dict[str, Any]] = []
    for record in df_k.to_dict(orient="records"):
        unit_price = parse_money(record["Cena"])
        qty = parse_quantity(record["Sztuk"])
        total = round(unit_price * qty, 2)
        rows.append(
            {
                "dt": record["dt"],
                "data_str": record["dt"].strftime("%d.%m.%Y"),
                "offer_no": strip_wrapping_apostrophes(record["Numer oferty"]),
                "title": strip_wrapping_apostrophes(record["Tytuł"]),
                "qty": qty,
                "unit_price": unit_price,
                "shipping": 0.0,
                "total": total,
                "is_refund": False,
            }
        )

    # VERIFY: Confirm whether subtracting customer refund amount from supplier costs is intended.
    if not df_revenue.empty and "is_return" in df_revenue.columns:
        for record in df_revenue[df_revenue["is_return"]].to_dict(orient="records"):
            refund_id = "" if pd.isna(record["identyfikator"]) else str(record["identyfikator"])
            qty_ret = int(record["il_of"])
            total_ret = float(record["val"])
            shipping_ret = float(record["dostawa_val"])
            unit_ret = round((total_ret - shipping_ret) / qty_ret, 2) if qty_ret != 0 else 0.0
            rows.append(
                {
                    "dt": record["dt"],
                    "data_str": record["dt"].strftime("%d.%m.%Y"),
                    "offer_no": "[ZWROT]\n",
                    "title": f"Korekta kosztów zakupu - zwrot towaru do dostawcy (dot. zwrotu nr: {refund_id})",
                    "qty": qty_ret,
                    "unit_price": unit_ret,
                    "shipping": shipping_ret,
                    "total": total_ret,
                    "is_refund": True,
                }
            )

    if not rows:
        return pd.DataFrame(
            columns=["dt", "data_str", "offer_no", "title", "qty", "unit_price", "shipping", "total", "is_refund"]
        )
    return pd.DataFrame(rows).sort_values("dt", ascending=True).reset_index(drop=True)


def build_commissions_frame(
    config: LedgerConfig,
    dt_start: pd.Timestamp,
    dt_end_exclusive: pd.Timestamp,
) -> pd.DataFrame:
    """Load and normalize Allegro commissions and refunds from CSV."""
    df_raw = read_csv_robust(config.commissions_path)
    rename_map = map_columns_by_rules(
        list(df_raw.columns),
        {
            "Data": ("Data",),
            "Tytuł": ("Nazwa",),
            "Typ": ("Typ",),
            "Uznania": ("Uznania",),
            "Obciążenia": ("Obci",),
            "Szczegóły": ("Szczeg",),
        },
    )
    df_pr = df_raw.rename(columns=rename_map)
    validate_required_columns(df_pr, REQUIRED_COMMISSION_COLS, config.commissions_path.name)

    df_pr["dt"] = to_naive_datetime(df_pr["Data"].fillna("").astype(str))
    dropped_dates = int(df_pr["dt"].isna().sum())
    if dropped_dates:
        logger.warning("Dropped %d commission rows with unparseable dates.", dropped_dates)
    df_pr = df_pr.dropna(subset=["dt"])
    df_pr = df_pr[df_pr["Typ"].fillna("").astype(str).str.strip() != "Podsumowanie miesiąca"]
    df_pr = df_pr[(df_pr["dt"] >= dt_start) & (df_pr["dt"] < dt_end_exclusive)].sort_values(
        "dt", ascending=True
    )

    if df_pr.empty:
        return pd.DataFrame(columns=["dt", "order_id", "title", "op_type", "amount"])

    df_pr["order_id"] = (
        df_pr["Szczegóły"]
        .fillna("")
        .astype(str)
        .str.extract(f"({UUID_PATTERN.pattern})", flags=re.IGNORECASE, expand=False)
        .fillna("")
    )
    df_pr["amount"] = df_pr.apply(
        lambda row: round(parse_money(row["Uznania"]) + parse_money(row["Obciążenia"]), 2),
        axis=1,
    )
    df_pr["title"] = df_pr["Tytuł"].fillna("").astype(str)
    df_pr["op_type"] = df_pr.apply(
        lambda row: "Zwrot prowizji"
        if row["amount"] > 0
        else ("" if pd.isna(row["Typ"]) else str(row["Typ"])),
        axis=1,
    )
    return df_pr[["dt", "order_id", "title", "op_type", "amount"]].reset_index(drop=True)


def write_number_safe(
    ws: xlsxwriter.worksheet.Worksheet,
    row: int,
    col: int,
    value: float | int,
    cell_format: xlsxwriter.format.Format,
) -> None:
    if isinstance(value, (int, float)) and math.isfinite(float(value)):
        ws.write_number(row, col, value, cell_format)
    else:
        ws.write_number(row, col, 0.0, cell_format)


def export_excel_ledger(
    config: LedgerConfig,
    df_rev_view: pd.DataFrame,
    df_costs: pd.DataFrame,
    df_commissions: pd.DataFrame,
) -> Path:
    """Write formatted Excel workbook with Summary, Revenue, Costs, and Commissions tabs."""
    config.output_dir.mkdir(parents=True, exist_ok=True)
    target_path = get_unique_file_path(
        config.output_dir / f"Ewidencja_{config.date_start.strftime('%m_%Y')}.xlsx"
    )

    with pd.ExcelWriter(target_path, engine="xlsxwriter") as writer:
        wb = writer.book

        h_fmt = wb.add_format(
            {"bold": True, "bg_color": "#D7E4BC", "border": 1, "align": "center", "valign": "vcenter"}
        )
        c_fmt = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
        r_fmt = wb.add_format({"border": 1, "align": "right", "valign": "vcenter", "num_format": "#,##0.00"})
        w_fmt = wb.add_format({"border": 1, "text_wrap": True, "valign": "vcenter"})
        w_center_fmt = wb.add_format(
            {"border": 1, "text_wrap": True, "valign": "vcenter", "align": "center"}
        )
        y_fmt = wb.add_format(
            {"bg_color": "#FFFF00", "border": 1, "bold": True, "align": "right", "num_format": "#,##0.00"}
        )
        g_fmt = wb.add_format(
            {"bg_color": "#92D050", "border": 1, "bold": True, "align": "right", "num_format": "#,##0.00"}
        )
        red_val_fmt = wb.add_format(
            {
                "bg_color": "#FFC7CE",
                "font_color": "#9C0006",
                "border": 1,
                "align": "right",
                "valign": "vcenter",
                "num_format": "#,##0.00",
            }
        )
        green_val_fmt = wb.add_format(
            {
                "bg_color": "#C6EFCE",
                "font_color": "#006100",
                "border": 1,
                "align": "right",
                "valign": "vcenter",
                "num_format": "#,##0.00",
            }
        )

        ws_s = wb.add_worksheet("Podsumowanie")
        ws_p = wb.add_worksheet("Przychody")
        ws_k = wb.add_worksheet("Koszty")
        ws_pr = wb.add_worksheet("Prowizje")

        # --- PRZYCHODY ---
        for col_idx, col_name in enumerate(df_rev_view.columns):
            ws_p.write_string(0, col_idx, col_name, h_fmt)

        for row_idx, row in enumerate(df_rev_view.itertuples(index=False), start=1):
            write_number_safe(ws_p, row_idx, 0, int(row[0]), c_fmt)
            ws_p.write_string(row_idx, 1, sanitize_excel_text(row[1]), c_fmt)
            ws_p.write_string(row_idx, 2, sanitize_excel_text(row[2]), w_fmt)
            ws_p.write_string(row_idx, 3, sanitize_excel_text(row[3]), w_fmt)
            ws_p.write_string(row_idx, 4, sanitize_excel_text(row[4]), w_center_fmt)
            ws_p.write_string(row_idx, 5, sanitize_excel_text(row[5]), w_fmt)
            write_number_safe(ws_p, row_idx, 6, int(row[6]), c_fmt)
            write_number_safe(ws_p, row_idx, 7, float(row[7]), r_fmt)
            write_number_safe(ws_p, row_idx, 8, float(row[8]), r_fmt)
            total_val = float(row[9])
            ws_p.write_number(row_idx, 9, total_val, red_val_fmt if total_val < 0 else r_fmt)
            write_number_safe(ws_p, row_idx, 10, float(row[10]), r_fmt)

        ws_p.set_column("A:B", 10)
        ws_p.set_column("C:F", 22)
        ws_p.set_column("G:G", 10)
        ws_p.set_column("H:K", 15)

        row_sum_p = len(df_rev_view) + 1
        ws_p.write_string(row_sum_p, 8, "Suma przychodów:", y_fmt)
        if len(df_rev_view) > 0:
            ws_p.write_formula(row_sum_p, 9, f"=SUM(J2:J{row_sum_p})", y_fmt)
        else:
            ws_p.write_number(row_sum_p, 9, 0.0, y_fmt)

        # --- KOSZTY ---
        cols_k = ["Lp.", "Data", "Numer oferty", "Tytuł", "Ilość sztuk", "Cena jedn.", "Dostawa", "Razem"]
        for col_idx, col_name in enumerate(cols_k):
            ws_k.write_string(0, col_idx, col_name, h_fmt)

        for row_idx, rec in enumerate(df_costs.itertuples(index=False), start=1):
            write_number_safe(ws_k, row_idx, 0, row_idx, c_fmt)
            ws_k.write_string(row_idx, 1, sanitize_excel_text(rec.data_str), c_fmt)
            ws_k.write_string(row_idx, 2, sanitize_excel_text(rec.offer_no), w_center_fmt)
            ws_k.write_string(row_idx, 3, sanitize_excel_text(rec.title), w_fmt)
            write_number_safe(ws_k, row_idx, 4, int(rec.qty), c_fmt)
            write_number_safe(ws_k, row_idx, 5, float(rec.unit_price), r_fmt)
            write_number_safe(ws_k, row_idx, 6, float(rec.shipping), r_fmt)
            total_k = float(rec.total)
            k_fmt = red_val_fmt if (bool(rec.is_refund) or total_k < 0) else r_fmt
            write_number_safe(ws_k, row_idx, 7, total_k, k_fmt)

        ws_k.set_column("A:B", 10)
        ws_k.set_column("C:C", 20)
        ws_k.set_column("D:D", 50)
        ws_k.set_column("E:E", 12)
        ws_k.set_column("F:H", 15)

        row_sum_k = len(df_costs) + 1
        ws_k.write_string(row_sum_k, 6, "Suma kosztów:", y_fmt)
        if len(df_costs) > 0:
            ws_k.write_formula(row_sum_k, 7, f"=SUM(H2:H{row_sum_k})", y_fmt)
        else:
            ws_k.write_number(row_sum_k, 7, 0.0, y_fmt)

        # --- PROWIZJE ---
        cols_pr = ["Lp.", "Data", "Numer zamówienia", "Tytuł", "Typ operacji", "Kwota"]
        for col_idx, col_name in enumerate(cols_pr):
            ws_pr.write_string(0, col_idx, col_name, h_fmt)

        for row_idx, rec in enumerate(df_commissions.itertuples(index=False), start=1):
            write_number_safe(ws_pr, row_idx, 0, row_idx, c_fmt)
            ws_pr.write_string(row_idx, 1, rec.dt.strftime("%d.%m.%Y"), c_fmt)
            ws_pr.write_string(row_idx, 2, sanitize_excel_text(rec.order_id), w_fmt)
            ws_pr.write_string(row_idx, 3, sanitize_excel_text(rec.title), w_fmt)
            ws_pr.write_string(row_idx, 4, sanitize_excel_text(rec.op_type), w_fmt)
            amt = float(rec.amount)
            write_number_safe(ws_pr, row_idx, 5, amt, green_val_fmt if amt > 0 else r_fmt)

        ws_pr.set_column("A:B", 10)
        ws_pr.set_column("C:C", 40)
        ws_pr.set_column("D:D", 35)
        ws_pr.set_column("E:F", 20)

        row_sum_pr = len(df_commissions) + 1
        ws_pr.write_string(row_sum_pr, 4, "Suma prowizji:", y_fmt)
        if len(df_commissions) > 0:
            ws_pr.write_formula(row_sum_pr, 5, f"=SUM(F2:F{row_sum_pr})", y_fmt)
        else:
            ws_pr.write_number(row_sum_pr, 5, 0.0, y_fmt)

        # --- PODSUMOWANIE ---
        ws_s.write_string(0, 0, "Kategoria", h_fmt)
        ws_s.write_string(0, 1, "Wartość (PLN)", h_fmt)

        summary_rows = (
            ("SUMA PRZYCHODÓW", f"=Przychody!J{row_sum_p + 1}"),
            ("SUMA KOSZTÓW TOWARÓW", f"=Koszty!H{row_sum_k + 1}"),
            ("SUMA PROWIZJI ALLEGRO", f"=Prowizje!F{row_sum_pr + 1}"),
        )
        for idx, (label, formula) in enumerate(summary_rows, start=1):
            ws_s.write_string(idx, 0, label, c_fmt)
            ws_s.write_formula(idx, 1, formula, r_fmt)

        # VERIFY: Formula assumes commission charges in prowizje.csv are negative numbers.
        ws_s.write_string(4, 0, "ZYSK NETTO (SALDO)", g_fmt)
        ws_s.write_formula(4, 1, "=B2-B3+B4", g_fmt)
        ws_s.set_column("A:A", 35)
        ws_s.set_column("B:B", 20)

    return target_path


def generate_ledger(config: LedgerConfig) -> Path:
    dt_start = pd.Timestamp(config.date_start)
    dt_end_exclusive = pd.Timestamp(config.date_end) + pd.Timedelta(days=1)

    df_rev_raw, df_rev_view = build_revenue_frame(config, dt_start, dt_end_exclusive)
    df_costs = build_costs_frame(config, df_rev_raw, dt_start, dt_end_exclusive)
    df_commissions = build_commissions_frame(config, dt_start, dt_end_exclusive)

    output_path = export_excel_ledger(config, df_rev_view, df_costs, df_commissions)
    logger.info(
        "Report saved: %s (revenue=%d, costs=%d, commissions=%d)",
        output_path.resolve(),
        len(df_rev_view),
        len(df_costs),
        len(df_commissions),
    )

    if config.open_output and sys.platform == "win32":
        os.startfile(str(output_path.resolve()))  # type: ignore[attr-defined]
    return output_path


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def main(argv: list[str] | None = None) -> int:
    load_dotenv()
    configure_logging()
    try:
        args = parse_args(argv)
        config = load_config(args)
        generate_ledger(config)
        return 0
    except Exception as exc:
        logger.error("Execution failed: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())