
"""Filter FIS ranking workbook using the user's personal portfolio."""

import logging
import re
from pathlib import Path

from openpyxl import load_workbook

from . import config

log = logging.getLogger(__name__)

PORTFOLIO_FILE = config.DATA_DIR / "portfolio" / "Portfolio-export.xlsx"
PORTFOLIO_OUTPUT = config.OUTPUT_DIR / "FIS_ranking_portfolio.xlsx"


def normalize_symbol(value):
    if value is None:
        return ""

    value = str(value).strip()
    value = value.replace("ي", "ی").replace("ك", "ک")
    value = re.sub(r"[\s\u200c\u200e\u200f]+", "", value)

    return value


def filter_portfolio():
    """Filter the first two FIS sheets by symbols in the user's portfolio."""

    if not PORTFOLIO_FILE.exists():
        log.warning("Portfolio file not found: %s", PORTFOLIO_FILE)
        return None

    portfolio_wb = load_workbook(PORTFOLIO_FILE, read_only=True, data_only=True)
    portfolio_ws = portfolio_wb.active

    headers = {
        normalize_symbol(cell.value): cell.column
        for cell in portfolio_ws[1]
    }

    symbol_col = headers.get("نامنماد")

    if symbol_col is None:
        portfolio_wb.close()
        raise ValueError("Column 'نام نماد' not found in portfolio file.")

    symbols = {
        normalize_symbol(row[symbol_col - 1])
        for row in portfolio_ws.iter_rows(min_row=2, values_only=True)
        if normalize_symbol(row[symbol_col - 1])
    }

    portfolio_wb.close()

    if not symbols:
        raise ValueError("Portfolio contains no valid symbols. Filtering cancelled.")

    if not config.OUTPUT_DIR.exists():
        config.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if not config.OUTPUT_DIR.joinpath("FIS_ranking_latest.xlsx").exists():
        log.warning("Latest FIS workbook not found.")
        return None

    fis_file = config.OUTPUT_DIR / "FIS_ranking_latest.xlsx"
    wb = load_workbook(fis_file)

    results = {}

    for ws in wb.worksheets[:2]:

        headers = {
            normalize_symbol(cell.value): cell.column
            for cell in ws[1]
        }

        symbol_col = headers.get("نماد")

        if symbol_col is None:
            raise ValueError(
                f"Symbol column not found in sheet: {ws.title}"
            )

        deleted = 0

        for row in range(ws.max_row, 1, -1):
            symbol = normalize_symbol(
                ws.cell(row=row, column=symbol_col).value
            )

            if symbol not in symbols:
                ws.delete_rows(row)
                deleted += 1

        results[ws.title] = {
            "remaining": ws.max_row - 1,
            "deleted": deleted,
        }

        log.info(
            "Portfolio filter | %s | remaining=%d deleted=%d",
            ws.title,
            ws.max_row - 1,
            deleted,
        )

    wb.save(PORTFOLIO_OUTPUT)
    wb.close()

    log.info("Portfolio workbook created: %s", PORTFOLIO_OUTPUT)

    return PORTFOLIO_OUTPUT
