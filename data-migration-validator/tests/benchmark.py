"""
Performance benchmark for the DataValidator and ExcelExporter.

Usage:
    python tests/benchmark.py [--rows N]

Runs validation + export for N rows (default: 10 000) and prints a timing summary.
Requires the test data files produced by generate_test_data.py.
If the files don't exist, they are generated on-the-fly.
"""

import argparse
import sys
import time
from pathlib import Path

# Allow running from the project root
sys.path.insert(0, str(Path(__file__).parent.parent))

import pandas as pd

from services.exporter import ExcelExporter
from services.validator import DataValidator
from tests.generate_test_data import build_origem, build_sistema


def _fmt(seconds: float) -> str:
    if seconds >= 1:
        return f"{seconds:.2f} s"
    return f"{seconds * 1000:.1f} ms"


def run_benchmark(n: int) -> None:
    print(f"\n{'='*55}")
    print(f"  Benchmark — {n:,} rows")
    print(f"{'='*55}")

    # ── Data preparation ──────────────────────────────────────
    t0 = time.perf_counter()
    df_o = build_origem(n)
    df_s = build_sistema(df_o)
    t_gen = time.perf_counter() - t0
    print(f"  Data generation   : {_fmt(t_gen)}")

    # ── Validation ────────────────────────────────────────────
    config = {
        "ignore_case": True,
        "ignore_accents": True,
        "ignore_spaces": True,
        "decimal_tolerance": 2,
        "time_tolerance": 0,
    }
    validator = DataValidator(config)
    col_key = "ID"
    common_cols = set(df_o.columns) & set(df_s.columns)

    t0 = time.perf_counter()
    result_df, stats = validator.validate(df_o, df_s, col_key, common_cols)
    t_val = time.perf_counter() - t0
    print(f"  Validation        : {_fmt(t_val)}")
    print(f"    Rows processed  : {stats['total_records']:,}")
    print(f"    Divergences     : {stats['invalid_records']:,} ({stats['error_pct']:.1f} %)")

    # ── Full export (3 sheets) ────────────────────────────────
    exporter = ExcelExporter()
    t0 = time.perf_counter()
    full_bytes = exporter.export_full(result_df, stats)
    t_full = time.perf_counter() - t0
    print(f"  Export (full)     : {_fmt(t_full)}  ({len(full_bytes)/1024:.0f} KB)")

    # ── Divergences-only export (2 sheets) ────────────────────
    div_df = result_df[
        ~result_df[[c for c in result_df.columns if c.startswith("Check_")]].all(axis=1)
    ].reset_index(drop=True)
    t0 = time.perf_counter()
    div_bytes = exporter.export_divergences(div_df, stats)
    t_div = time.perf_counter() - t0
    print(f"  Export (diverg.)  : {_fmt(t_div)}  ({len(div_bytes)/1024:.0f} KB)")

    # ── Summary ───────────────────────────────────────────────
    total = t_gen + t_val + t_full + t_div
    print(f"{'─'*55}")
    print(f"  TOTAL             : {_fmt(total)}")
    print(f"  Throughput        : {n / (t_val):.0f} rows/s (validation only)")
    print(f"{'='*55}\n")


def main() -> None:
    parser = argparse.ArgumentParser(description="Benchmark validator + exporter.")
    parser.add_argument("--rows", type=int, default=10_000, help="Row count (default: 10000)")
    args = parser.parse_args()
    run_benchmark(args.rows)


if __name__ == "__main__":
    main()
