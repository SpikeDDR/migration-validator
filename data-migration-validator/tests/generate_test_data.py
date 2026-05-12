"""
Generate paired test Excel files for the Data Migration Validator.

Usage:
    python tests/generate_test_data.py [--rows N] [--out-dir DIR]

Outputs two files into --out-dir (default: tests/data/):
    origem_<N>rows.xlsx   — the "source" dataset
    sistema_<N>rows.xlsx  — the "target" dataset, with intentional divergences

Divergence breakdown (for N=500):
    ~5%  rows have a name casing difference (uppercase)
    ~4%  rows have a value difference (off by 10 %)
    ~3%  rows have a date format difference (Y-m-d vs d/m/Y)
    ~2%  rows have a status mismatch
    ~1%  rows have a null vs filled-in discrepancy
"""

import argparse
import math
import os
import random
import string
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

SEED = 42
random.seed(SEED)

_STATUSES = ["Ativo", "Inativo", "Pendente", "Cancelado", "Concluído"]
_DEPARTMENTS = ["TI", "RH", "Financeiro", "Operações", "Comercial", "Jurídico"]


def _rand_name() -> str:
    first = random.choice([
        "Ana", "Bruno", "Carlos", "Diana", "Eduardo", "Fernanda",
        "Gabriel", "Helena", "Igor", "Juliana", "Kleber", "Lúcia",
        "Marcos", "Natália", "Otávio", "Patrícia", "Rafael", "Sabrina",
    ])
    last = random.choice([
        "Silva", "Santos", "Oliveira", "Souza", "Rodrigues", "Ferreira",
        "Alves", "Pereira", "Lima", "Gomes", "Costa", "Martins",
    ])
    return f"{first} {last}"


def _rand_date(start: date = date(2020, 1, 1), end: date = date(2024, 12, 31)) -> date:
    delta = (end - start).days
    return start + timedelta(days=random.randint(0, delta))


def _rand_cpf() -> str:
    digits = [random.randint(0, 9) for _ in range(11)]
    return f"{''.join(map(str, digits[:3]))}.{''.join(map(str, digits[3:6]))}.{''.join(map(str, digits[6:9]))}-{''.join(map(str, digits[9:]))}"


def build_origem(n: int) -> pd.DataFrame:
    rows = []
    for i in range(1, n + 1):
        rows.append({
            "ID":           i,
            "Nome":         _rand_name(),
            "CPF":          _rand_cpf(),
            "Departamento": random.choice(_DEPARTMENTS),
            "Valor":        round(random.uniform(1_000, 50_000), 2),
            "Data_Inicio":  _rand_date().strftime("%d/%m/%Y"),
            "Status":       random.choice(_STATUSES),
            "Observacao":   random.choice(["", "", "", "Revisado", "Urgente", "Pendente revisão"]),
        })
    return pd.DataFrame(rows)


def build_sistema(df_origem: pd.DataFrame) -> pd.DataFrame:
    df = df_origem.copy()
    n = len(df)

    def _pct(p: float) -> list:
        k = max(1, math.floor(n * p))
        return random.sample(range(n), k)

    # ~5 % — name casing divergence
    for i in _pct(0.05):
        df.at[i, "Nome"] = df.at[i, "Nome"].upper()

    # ~4 % — value off by ±10 %
    for i in _pct(0.04):
        factor = random.choice([0.90, 1.10])
        df.at[i, "Valor"] = round(df.at[i, "Valor"] * factor, 2)

    # ~3 % — date in a different format (Y-m-d instead of d/m/Y)
    for i in _pct(0.03):
        try:
            d = pd.to_datetime(df.at[i, "Data_Inicio"], dayfirst=True)
            df.at[i, "Data_Inicio"] = d.strftime("%Y-%m-%d")
        except Exception:
            pass

    # ~2 % — status mismatch
    for i in _pct(0.02):
        current = df.at[i, "Status"]
        options = [s for s in _STATUSES if s != current]
        df.at[i, "Status"] = random.choice(options)

    # ~1 % — blank Observacao → filled
    for i in _pct(0.01):
        if df.at[i, "Observacao"] == "":
            df.at[i, "Observacao"] = "Adicionado pelo sistema"

    return df


def save(df: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(path, index=False)
    print(f"  Saved {len(df):>6,} rows → {path}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate paired test Excel files.")
    parser.add_argument("--rows",    type=int, default=500, help="Number of rows (default: 500)")
    parser.add_argument("--out-dir", type=str, default="tests/data", help="Output directory")
    args = parser.parse_args()

    out = Path(args.out_dir)
    n = args.rows

    print(f"Generating {n:,} rows …")
    df_o = build_origem(n)
    df_s = build_sistema(df_o)

    save(df_o, out / f"origem_{n}rows.xlsx")
    save(df_s, out / f"sistema_{n}rows.xlsx")

    div = sum(
        1 for i in range(n)
        if any(df_o.iloc[i][c] != df_s.iloc[i][c] for c in df_o.columns if c != "ID")
    )
    print(f"Done. Divergent rows: {div} / {n} ({div/n*100:.1f} %)")


if __name__ == "__main__":
    main()
