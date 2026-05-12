"""Excel export service — generates multi-sheet validation workbooks."""

import math
from datetime import datetime
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from utils.logger import setup_logger

logger = setup_logger(__name__)

# ── Colour palette ────────────────────────────────────────────────────────────
_CLR_HEADER_BG  = "1E1E2E"
_CLR_HEADER_FG  = "CDD6F4"
_CLR_TRUE_BG    = "A6E3A1"
_CLR_TRUE_FG    = "1E1E2E"
_CLR_FALSE_BG   = "F38BA8"
_CLR_FALSE_FG   = "1E1E2E"
_CLR_SUMMARY_BG = "313244"
_CLR_SUMMARY_FG = "CDD6F4"
_CLR_ALT_ROW    = "F8F8FC"
_CLR_TITLE      = "1E1E2E"

_FILL_HEADER  = PatternFill("solid", fgColor=_CLR_HEADER_BG)
_FONT_HEADER  = Font(color=_CLR_HEADER_FG, bold=True, size=10)
_FILL_TRUE    = PatternFill("solid", fgColor=_CLR_TRUE_BG)
_FONT_TRUE    = Font(color=_CLR_TRUE_FG, bold=True)
_FILL_FALSE   = PatternFill("solid", fgColor=_CLR_FALSE_BG)
_FONT_FALSE   = Font(color=_CLR_FALSE_FG, bold=True)
_FILL_SUMMARY = PatternFill("solid", fgColor=_CLR_SUMMARY_BG)
_FONT_SUMMARY = Font(color=_CLR_SUMMARY_FG, bold=True)
_FILL_ALT     = PatternFill("solid", fgColor=_CLR_ALT_ROW)
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
_ALIGN_LEFT   = Alignment(horizontal="left",   vertical="center", wrap_text=False)
_THIN         = Side(style="thin", color="CCCCCC")
_THIN_BORDER  = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_MAX_COL_WIDTH = 55
_MIN_COL_WIDTH = 12
_CHECK_COL_WIDTH = 11


class ExcelExporter:
    """Generates styled Excel workbooks from validation results."""

    def export_full(self, result_df: pd.DataFrame, stats: dict) -> bytes:
        """Three-sheet workbook: Resumo + Validacao Completa + Divergencias."""
        div_df = _filter_divergences(result_df)
        wb = _new_workbook()
        self._create_summary_sheet(wb, stats)
        self._create_data_sheet(wb, result_df, "Validacao Completa")
        self._create_data_sheet(wb, div_df,    "Divergencias")
        logger.info("Workbook completo gerado: %d linhas, %d divergências", len(result_df), len(div_df))
        return _workbook_to_bytes(wb)

    def export_divergences(self, div_df: pd.DataFrame, stats: dict) -> bytes:
        """Two-sheet workbook: Resumo + Divergencias."""
        wb = _new_workbook()
        self._create_summary_sheet(wb, stats)
        self._create_data_sheet(wb, div_df.reset_index(drop=True), "Divergencias")
        logger.info("Workbook divergências gerado: %d linhas", len(div_df))
        return _workbook_to_bytes(wb)

    # ------------------------------------------------------------------
    # Sheet builders
    # ------------------------------------------------------------------

    @staticmethod
    def _create_summary_sheet(wb: Workbook, stats: dict) -> None:
        ws = wb.create_sheet("Resumo")
        ws.sheet_view.showGridLines = False

        def _kv(row: int, key: str, value, bold_value: bool = False):
            k = ws.cell(row=row, column=2, value=key)
            k.fill, k.font, k.alignment, k.border = _FILL_SUMMARY, _FONT_SUMMARY, _ALIGN_LEFT, _THIN_BORDER
            v = ws.cell(row=row, column=3, value=value)
            v.alignment = _ALIGN_CENTER
            v.border    = _THIN_BORDER
            if bold_value:
                v.font = Font(bold=True)

        # Title
        title = ws.cell(row=1, column=2, value="Relatório de Validação de Migração")
        title.font = Font(size=14, bold=True, color=_CLR_TITLE)
        title.alignment = _ALIGN_LEFT
        ws.merge_cells("B1:E1")
        ws.row_dimensions[1].height = 28
        ws.cell(row=2, column=2, value="")

        _kv(3,  "Data/Hora da Validação",     datetime.now().strftime("%d/%m/%Y %H:%M:%S"))
        _kv(4,  "Total de Registros",          stats["total_records"],   bold_value=True)
        _kv(5,  "Registros Validados",         stats["valid_records"],   bold_value=True)
        _kv(6,  "Registros com Divergência",   stats["invalid_records"], bold_value=True)
        _kv(7,  "Percentual de Sucesso",       f"{stats['success_pct']:.2f}%")
        _kv(8,  "Percentual de Erro",          f"{stats['error_pct']:.2f}%")
        _kv(9,  "Colunas Comparadas",          stats["columns_compared"])
        _kv(10, "Gerado por",                  "Validador de Migração de Dados")

        ws.column_dimensions["B"].width = 34
        ws.column_dimensions["C"].width = 30

    @staticmethod
    def _create_data_sheet(wb: Workbook, df: pd.DataFrame, title: str) -> None:
        ws = wb.create_sheet(title)
        ws.freeze_panes = "A2"

        if df.empty:
            ws.cell(row=1, column=1, value="Nenhum registro encontrado.")
            return

        check_col_names = {c for c in df.columns if c.startswith("Check_")}

        # Pre-compute content-aware column widths (samples first 100 rows)
        sample = df.head(100).fillna("").astype(str)
        col_widths: dict = {}
        for col_name in df.columns:
            if col_name in check_col_names:
                col_widths[col_name] = _CHECK_COL_WIDTH
            else:
                header_len = len(str(col_name))
                try:
                    data_max = int(sample[col_name].str.len().max() or 0)
                except Exception:
                    data_max = 0
                col_widths[col_name] = min(max(header_len + 4, data_max + 3, _MIN_COL_WIDTH), _MAX_COL_WIDTH)

        # Header row (single pass, widths set here)
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.fill = _FILL_HEADER
            cell.font = _FONT_HEADER
            cell.alignment = _ALIGN_CENTER
            cell.border = _THIN_BORDER
            ws.column_dimensions[get_column_letter(col_idx)].width = col_widths[col_name]

        ws.row_dimensions[1].height = 28

        # Data rows
        for row_idx, row_data in enumerate(df.itertuples(index=False), start=2):
            is_alt = row_idx % 2 == 0
            for col_idx, (col_name, val) in enumerate(zip(df.columns, row_data), start=1):
                clean_val = None if _is_na(val) else val
                cell = ws.cell(row=row_idx, column=col_idx, value=clean_val)
                cell.border    = _THIN_BORDER
                cell.alignment = _ALIGN_CENTER

                if col_name in check_col_names:
                    bool_val = bool(clean_val) if clean_val is not None else None
                    if bool_val is True:
                        cell.fill, cell.font, cell.value = _FILL_TRUE, _FONT_TRUE, "TRUE"
                    elif bool_val is False:
                        cell.fill, cell.font, cell.value = _FILL_FALSE, _FONT_FALSE, "FALSE"
                elif is_alt:
                    cell.fill = _FILL_ALT

        # Autofilter on the header row
        last_col = get_column_letter(len(df.columns))
        ws.auto_filter.ref = f"A1:{last_col}{len(df) + 1}"


# ------------------------------------------------------------------
# Module-level helpers
# ------------------------------------------------------------------

def _filter_divergences(df: pd.DataFrame) -> pd.DataFrame:
    """Return rows where at least one Check_ column is False."""
    check_cols = [c for c in df.columns if c.startswith("Check_")]
    if not check_cols:
        return df.iloc[0:0].reset_index(drop=True)
    return df[~df[check_cols].all(axis=1)].reset_index(drop=True)


def _new_workbook() -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def _is_na(val) -> bool:
    if val is None:
        return True
    if isinstance(val, float):
        return math.isnan(val)
    if val is pd.NaT or val is pd.NA:
        return True
    if isinstance(val, str):
        return val.strip() == ""
    try:
        return bool(pd.isna(val))
    except (TypeError, ValueError):
        return False


def _workbook_to_bytes(wb: Workbook) -> bytes:
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
