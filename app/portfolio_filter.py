
"""Filter FIS ranking workbook using the user's personal portfolio."""

import logging
import re
from pathlib import Path

from openpyxl import load_workbook

from . import config

log = logging.getLogger(__name__)

PORTFOLIO_FILE = config.DATA_DIR / "portfolio" / "Portfolio-export.xlsx"
FIS_FILE = config.OUTPUT_DIR / "FIS_ranking_latest.xlsx"
PORTFOLIO_OUTPUT = config.OUTPUT_DIR / "FIS_ranking_portfolio.xlsx"

MIN_CURRENT_VALUE = 5_000_000


def normalize_symbol(value):
    """Normalize Persian and Arabic symbol names."""
    if value is None:
        return ""

    value = str(value).strip()
    value = value.replace("ي", "ی").replace("ك", "ک")
    value = re.sub(r"[\s\u200c\u200e\u200f]+", "", value)

    return value


def normalize_header(value):
    """Normalize Excel column headers."""
    return normalize_symbol(value)


def parse_value(value):
    """Convert Excel numeric or formatted text values to float."""
    if value is None:
        return None

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()

    if not text:
        return None

    # Persian and Arabic digits to English digits
    persian_digits = "۰۱۲۳۴۵۶۷۸۹"
    arabic_digits = "٠١٢٣٤٥٦٧٨٩"

    for i, digit in enumerate(persian_digits):
        text = text.replace(digit, str(i))

    for i, digit in enumerate(arabic_digits):
        text = text.replace(digit, str(i))

    # Remove thousands separators and currency text
    text = (
        text.replace(",", "")
        .replace("٬", "")
        .replace("،", "")
        .replace("ریال", "")
        .replace(" ", "")
    )

    try:
        return float(text)
    except (ValueError, TypeError):
        return None


def filter_portfolio():
    """
    Filter the first two FIS sheets using portfolio symbols
    whose current value is strictly greater than 5,000,000 IRR.
    """

    if not PORTFOLIO_FILE.exists():
        log.warning("Portfolio file not found: %s", PORTFOLIO_FILE)
        return None

    if not FIS_FILE.exists():
        log.warning("Latest FIS workbook not found: %s", FIS_FILE)
        return None

    portfolio_wb = None
    fis_wb = None

    try:
        # Read portfolio
        portfolio_wb = load_workbook(
            PORTFOLIO_FILE,
            read_only=True,
            data_only=True,
        )

        portfolio_ws = portfolio_wb.active

        if portfolio_ws.max_row < 2:
            raise ValueError("Portfolio file contains no data rows.")

        portfolio_headers = {
            normalize_header(cell.value): cell.column
            for cell in portfolio_ws[1]
            if cell.value is not None
        }

        symbol_col = portfolio_headers.get("نامنماد")
        value_col = portfolio_headers.get("ارزشفعلی")

        if symbol_col is None:
            raise ValueError(
                "Column 'نام نماد' not found in portfolio file."
            )

        if value_col is None:
            raise ValueError(
                "Column 'ارزش فعلی' not found in portfolio file."
            )

        eligible_symbols = set()
        total_rows = 0
        skipped_invalid = 0

        for row in portfolio_ws.iter_rows(
            min_row=2,
            values_only=True,
        ):
            total_rows += 1

            symbol = normalize_symbol(row[symbol_col - 1])
            current_value = parse_value(row[value_col - 1])

            if not symbol:
                skipped_invalid += 1
                continue

            if current_value is None:
                skipped_invalid += 1
                continue

            if current_value > MIN_CURRENT_VALUE:
                eligible_symbols.add(symbol)

        portfolio_wb.close()
        portfolio_wb = None

        if not eligible_symbols:
            raise ValueError(
                "No portfolio symbols have current value above "
                f"{MIN_CURRENT_VALUE:,} IRR. Filtering cancelled."
            )

        log.info(
            "Portfolio loaded | eligible_symbols=%d | total_rows=%d "
            "| invalid_rows=%d | minimum_value=%d",
            len(eligible_symbols),
            total_rows,
            skipped_invalid,
            MIN_CURRENT_VALUE,
        )

        # Load FIS workbook
        fis_wb = load_workbook(FIS_FILE)

        if len(fis_wb.worksheets) < 2:
            raise ValueError(
                "FIS workbook must contain at least two worksheets."
            )

        results = {}

        for ws in fis_wb.worksheets[:2]:

            headers = {
                normalize_header(cell.value): cell.column
                for cell in ws[1]
                if cell.value is not None
            }

            fis_symbol_col = headers.get("نماد")

            if fis_symbol_col is None:
                raise ValueError(
                    f"Column 'نماد' not found in sheet: {ws.title}"
                )

            deleted = 0
            remaining = 0

            # Delete unmatched rows from bottom to top
            for row_num in range(ws.max_row, 1, -1):

                symbol = normalize_symbol(
                    ws.cell(
                        row=row_num,
                        column=fis_symbol_col,
                    ).value
                )

                if symbol not in eligible_symbols:
                    ws.delete_rows(row_num, 1)
                    deleted += 1
                else:
                    remaining += 1

            results[ws.title] = {
                "remaining": remaining,
                "deleted": deleted,
            }

            log.info(
                "Portfolio filter | sheet=%s | remaining=%d | deleted=%d",
                ws.title,
                remaining,
                deleted,
            )

        # Save filtered workbook separately
        config.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

        fis_wb.save(PORTFOLIO_OUTPUT)

        log.info(
            "Portfolio workbook created: %s",
            PORTFOLIO_OUTPUT,
        )

        return PORTFOLIO_OUTPUT

    finally:
        if portfolio_wb is not None:
            portfolio_wb.close()

        if fis_wb is not None:
            fis_wb.close()
