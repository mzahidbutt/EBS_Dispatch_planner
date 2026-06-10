"""
services/export_service.py
Saves a pandas DataFrame to a formatted Excel (.xlsx) file.

Features:
  - Auto column widths
  - Bold + coloured header row
  - Alternating row shading
  - Number formatting for QTY / ON_HAND columns
  - Returns (True, filepath) on success, (False, error_msg) on failure
"""

import os
import logging
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from config.settings import EXPORTS_DIR

logger = logging.getLogger(__name__)

# Colour palette
HEADER_BG   = "1A1A2E"   # dark navy
HEADER_FONT = "FFFFFF"   # white
ROW_ALT_BG  = "EEF0F8"   # light blue-grey
BORDER_COL  = "C0C4D6"


def _make_border():
    thin = Side(style="thin", color=BORDER_COL)
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def save_dataframe_to_excel(
    df: pd.DataFrame,
    filename: str,
    sheet_name: str = "Data",
) -> tuple[bool, str]:
    """
    Write df to EXPORTS_DIR/filename with full formatting.

    Parameters
    ----------
    df         : pd.DataFrame
    filename   : str   e.g. "orders.xlsx"
    sheet_name : str   worksheet tab name

    Returns
    -------
    (True,  full_path)    on success
    (False, error_message) on failure
    """
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    filepath = os.path.join(EXPORTS_DIR, filename)

    try:
        if df.empty:
            logger.warning(f"DataFrame is empty — saving empty workbook: {filename}")

        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name

        columns = list(df.columns)

        # ── Header row ──────────────────────────────────────────────────────
        header_fill = PatternFill("solid", fgColor=HEADER_BG)
        header_font = Font(bold=True, color=HEADER_FONT, size=10)
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.fill   = header_fill
            cell.font   = header_font
            cell.alignment = header_align
            cell.border = _make_border()

        ws.row_dimensions[1].height = 30

        # ── Data rows ────────────────────────────────────────────────────────
        alt_fill  = PatternFill("solid", fgColor=ROW_ALT_BG)
        data_font = Font(size=9)
        num_cols  = {"ORDER_QTY", "ON_HAND", "ORIGINAL_ON_HAND", "ORDERED_QUANTITY", "TRANSACTION_QUANTITY"}

        for row_idx, row_data in enumerate(df.itertuples(index=False), start=2):
            is_alt = (row_idx % 2 == 0)
            for col_idx, value in enumerate(row_data, start=1):
                col_name = columns[col_idx - 1]
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font   = data_font
                cell.border = _make_border()
                cell.alignment = Alignment(vertical="center")

                if is_alt:
                    cell.fill = alt_fill

                # Number format for quantity columns
                if col_name in num_cols:
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        # ── Auto column widths ───────────────────────────────────────────────
        for col_idx, col_name in enumerate(columns, start=1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(col_name))
            for row_idx in range(2, ws.max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            # Clamp width between 10 and 40
            ws.column_dimensions[col_letter].width = max(10, min(40, max_len + 3))

        # ── Freeze header row ────────────────────────────────────────────────
        ws.freeze_panes = "A2"

        # ── Auto-filter ──────────────────────────────────────────────────────
        if not df.empty:
            ws.auto_filter.ref = ws.dimensions

        wb.save(filepath)
        logger.info(f"Saved {len(df)} rows to {filepath}")
        return True, filepath

    except Exception as e:
        logger.error(f"Failed to save Excel file '{filename}': {e}")
        return False, str(e)
