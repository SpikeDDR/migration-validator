"""Core data validation service — compares two DataFrames column by column."""

import math
from typing import Callable, List, Optional, Set, Tuple

import pandas as pd

from utils.date_utils import dates_equal, try_parse_datetime
from utils.logger import setup_logger
from utils.text_utils import normalize_string

logger = setup_logger(__name__)


class DataValidator:
    """
    Validates migration data by matching rows via a unique key and
    comparing every common column with configurable normalization rules.
    """

    def __init__(self, config: dict):
        self.config = config
        # Pre-fetch for inner comparison loop — avoids repeated dict lookups per cell
        self._decimal_tol  = config.get("decimal_tolerance", 2)
        self._time_tol     = config.get("time_tolerance", 0)
        self._norm_kwargs  = {
            "ignore_case":    config.get("ignore_case", True),
            "ignore_accents": config.get("ignore_accents", True),
            "ignore_spaces":  config.get("ignore_spaces", True),
        }

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def validate(
        self,
        df_origem: pd.DataFrame,
        df_sistema: pd.DataFrame,
        col_key: str,
        common_cols: Set[str],
        progress_callback: Optional[Callable[[int, str], None]] = None,
    ) -> Tuple[pd.DataFrame, dict]:
        """
        Compare df_origem against df_sistema row-by-row using col_key.

        Returns:
          result_df  – DataFrame with <col>_Sistema, <col>_Origem, Check_<col>
          stats      – summary dict with totals and percentages
        """
        def _progress(pct: int, msg: str):
            if progress_callback:
                progress_callback(pct, msg)

        cols_to_compare = sorted(common_cols - {col_key})
        logger.info(
            "Iniciando validação: chave='%s', %d colunas para comparar",
            col_key, len(cols_to_compare),
        )

        _progress(15, "Preparando e mesclando dados...")
        df_merged = self._merge(df_origem, df_sistema, col_key, cols_to_compare)

        if df_merged.empty:
            logger.warning("Nenhum registro encontrado após o merge.")
            return pd.DataFrame(columns=[col_key]), self._build_stats(0, 0, len(cols_to_compare))

        total_cols = len(cols_to_compare)
        _progress(20, f"Comparando {total_cols} colunas em {len(df_merged)} registros...")

        for idx, col in enumerate(cols_to_compare):
            pct = 20 + int((idx / total_cols) * 65)
            _progress(pct, f"Comparando '{col}' ({idx + 1}/{total_cols})...")

            s_orig = df_merged.get(f"{col}_Origem", pd.Series([None] * len(df_merged)))
            s_sist = df_merged.get(f"{col}_Sistema", pd.Series([None] * len(df_merged)))

            df_merged[f"Check_{col}"] = self._compare_series(s_orig, s_sist)

        _progress(85, "Ordenando colunas do resultado...")
        result_df = self._reorder_columns(df_merged, col_key, cols_to_compare)

        check_cols = [c for c in result_df.columns if c.startswith("Check_")]
        valid_count = int(result_df[check_cols].all(axis=1).sum())
        total_count = len(result_df)

        stats = self._build_stats(total_count, valid_count, len(cols_to_compare))
        logger.info(
            "Validação concluída: %d total, %d válidos, %d divergentes",
            total_count, valid_count, total_count - valid_count,
        )

        return result_df, stats

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _merge(
        self,
        df_origem: pd.DataFrame,
        df_sistema: pd.DataFrame,
        col_key: str,
        cols_to_compare: List[str],
    ) -> pd.DataFrame:
        df_o = df_origem[[col_key] + cols_to_compare].copy()
        df_s = df_sistema[[col_key] + cols_to_compare].copy()

        # Normalise key to string so merge works across int/str differences
        df_o[col_key] = df_o[col_key].astype(str).str.strip()
        df_s[col_key] = df_s[col_key].astype(str).str.strip()

        return pd.merge(df_o, df_s, on=col_key, how="inner", suffixes=("_Origem", "_Sistema"))

    def _compare_series(self, s_orig: pd.Series, s_sist: pd.Series) -> pd.Series:
        """Compare two Series element-wise, with vectorized fast paths for typed columns."""

        # Fast path: both numeric — round and compare in C-speed pandas
        if pd.api.types.is_numeric_dtype(s_orig) and pd.api.types.is_numeric_dtype(s_sist):
            equal = s_orig.round(self._decimal_tol).eq(s_sist.round(self._decimal_tol))
            equal[s_orig.isna() & s_sist.isna()] = True   # NaN==NaN should be TRUE
            return equal

        # Fast path: both datetime64 — compare with optional tolerance
        if pd.api.types.is_datetime64_any_dtype(s_orig) and pd.api.types.is_datetime64_any_dtype(s_sist):
            if self._time_tol > 0:
                equal = (s_orig - s_sist).abs() <= pd.Timedelta(seconds=self._time_tol)
            else:
                equal = s_orig.eq(s_sist)
            equal[s_orig.isna() & s_sist.isna()] = True
            return equal

        # Slow path: mixed / object columns — per-cell comparison
        results = [self._compare_values(v_o, v_s) for v_o, v_s in zip(s_orig, s_sist)]
        return pd.Series(results, dtype=bool)

    def _compare_values(self, v_orig, v_sist) -> bool:
        """
        Compare two scalar values.

        Priority: both-null → True; one-null → False; datetime; numeric; string.
        """
        orig_null = self._is_null(v_orig)
        sist_null = self._is_null(v_sist)

        if orig_null and sist_null:
            return True
        if orig_null != sist_null:
            return False

        dt_orig = try_parse_datetime(v_orig)
        dt_sist = try_parse_datetime(v_sist)

        if dt_orig is not None and dt_sist is not None:
            return dates_equal(dt_orig, dt_sist, time_tolerance_seconds=self._time_tol)

        n_orig = self._try_float(v_orig)
        n_sist = self._try_float(v_sist)

        if n_orig is not None and n_sist is not None:
            return round(n_orig, self._decimal_tol) == round(n_sist, self._decimal_tol)

        return normalize_string(v_orig, **self._norm_kwargs) == normalize_string(v_sist, **self._norm_kwargs)

    @staticmethod
    def _is_null(val) -> bool:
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

    @staticmethod
    def _try_float(val) -> Optional[float]:
        if val is None:
            return None
        try:
            return float(str(val).replace(",", "."))
        except (ValueError, TypeError):
            return None

    @staticmethod
    def _reorder_columns(df: pd.DataFrame, col_key: str, cols_to_compare: List[str]) -> pd.DataFrame:
        ordered = [col_key]
        for col in cols_to_compare:
            for suffix in (f"{col}_Sistema", f"{col}_Origem", f"Check_{col}"):
                if suffix in df.columns:
                    ordered.append(suffix)
        return df[ordered].reset_index(drop=True)

    @staticmethod
    def _build_stats(total: int, valid: int, cols_compared: int) -> dict:
        invalid = total - valid
        return {
            "total_records":    total,
            "valid_records":    valid,
            "invalid_records":  invalid,
            "success_pct":      (valid / total * 100) if total > 0 else 0.0,
            "error_pct":        (invalid / total * 100) if total > 0 else 0.0,
            "columns_compared": cols_compared,
        }
