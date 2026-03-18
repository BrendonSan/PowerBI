"""
Map rows and columns: generated report overzicht vs Reparatie.xlsx.

Usage (from project root):
  python map_overview_rows_columns.py

Optional:
  python map_overview_rows_columns.py --report output/rapport_inkooporders_reparatie_jan_feb.xlsx
  python map_overview_rows_columns.py --reparatie Reparatie.xlsx

Output: prints row and column lists for both files and a simple mapping table.
"""

from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


def get_base_dir() -> Path:
    return Path(__file__).resolve().parent


def read_overview_from_excel(
    path: Path,
    overview_sheet_name: str = "overzicht_2026",
) -> tuple[list[str], list[str]]:
    """
    Read row labels (column A, from row 2) and column labels (row 1, from column B).
    Returns (row_labels, col_labels).
    """
    if not path.exists():
        return [], []
    try:
        df = pd.read_excel(path, sheet_name=overview_sheet_name, index_col=0, header=0)
        row_labels = list(df.index.astype(str))
        col_labels = list(df.columns.astype(str))
        return row_labels, col_labels
    except Exception as e:
        print(f"  Error reading {path} sheet '{overview_sheet_name}': {e}")
        return [], []


def read_reparatie_sheet(path: Path, sheet_name: str | int = 0) -> tuple[list[str], list[str]]:
    """
    Read first column as row labels (from row 2), first row as column labels (from col 2).
    """
    if not path.exists():
        return [], []
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        if isinstance(sheet_name, int):
            ws = wb.worksheets[sheet_name]
        else:
            ws = wb[sheet_name]
        row_labels = []
        for r in range(2, ws.max_row + 1):
            val = ws.cell(r, 1).value
            if val is not None and str(val).strip():
                row_labels.append(str(val).strip())
            else:
                row_labels.append(f"(row {r})")
        col_labels = []
        for c in range(2, ws.max_column + 1):
            val = ws.cell(1, c).value
            if val is not None:
                col_labels.append(str(val).strip())
            else:
                col_labels.append(f"(col {c})")
        wb.close()
        return row_labels, col_labels
    except PermissionError as e:
        print(f"  Permission denied: {e}")
        print("  --> Sluit Reparatie.xlsx in Excel (en andere programma's) en run het script opnieuw.")
        return [], []
    except OSError as e:
        if getattr(e, "errno", None) == 13:
            print(f"  Bestand is in gebruik: {e}")
            print("  --> Sluit Reparatie.xlsx in Excel en run het script opnieuw.")
        else:
            print(f"  Error reading {path} sheet {sheet_name}: {e}")
        return [], []
    except Exception as e:
        print(f"  Error reading {path} sheet {sheet_name}: {e}")
        return [], []


def main() -> None:
    parser = argparse.ArgumentParser(description="Map rows/columns: report overzicht vs Reparatie.xlsx")
    parser.add_argument(
        "--report",
        type=Path,
        default=None,
        help="Path to generated report Excel",
    )
    parser.add_argument(
        "--reparatie",
        type=Path,
        default=None,
        help="Path to Reparatie.xlsx",
    )
    parser.add_argument(
        "--overview-year",
        type=int,
        default=2026,
        help="Overview sheet name is overzicht_<year>",
    )
    args = parser.parse_args()

    base = get_base_dir()
    report_path = args.report or (base / "output" / "rapport_inkooporders_reparatie_jan_feb.xlsx")
    reparatie_path = args.reparatie or (base / "Reparatie.xlsx")
    overview_sheet = f"overzicht_{args.overview_year}"

    print("=" * 70)
    print("MAPPING: Report overzicht vs Reparatie.xlsx")
    print("=" * 70)

    # --- Report overzicht ---
    print("\n--- 1) GENERATED REPORT (overzicht) ---")
    print(f"File: {report_path}")
    print(f"Sheet: {overview_sheet}")
    report_rows, report_cols = read_overview_from_excel(report_path, overview_sheet)
    print(f"Rows: {len(report_rows)}")
    for i, r in enumerate(report_rows, 1):
        print(f"  {i:2d}. {r}")
    print(f"Columns: {len(report_cols)}")
    for i, c in enumerate(report_cols, 1):
        print(f"  {i:2d}. {c}")

    # --- Reparatie.xlsx ---
    print("\n--- 2) REPARATIE.XLSX (reference) ---")
    print(f"File: {reparatie_path}")
    if not reparatie_path.exists():
        print("  File not found. Run from project root or set --reparatie.")
        rep_rows, rep_cols = [], []
    else:
        rep_rows, rep_cols = read_reparatie_sheet(reparatie_path, 0)
        print(f"Sheet: (first sheet)")
        print(f"Rows: {len(rep_rows)}")
        for i, r in enumerate(rep_rows, 1):
            print(f"  {i:2d}. {r}")
        print(f"Columns: {len(rep_cols)}")
        for i, c in enumerate(rep_cols, 1):
            print(f"  {i:2d}. {c}")

    # --- Row mapping ---
    print("\n--- 3) ROW MAPPING (report row -> Reparatie row) ---")
    if report_rows and rep_rows:
        rep_set = {s.strip().lower(): i for i, s in enumerate(rep_rows, 1)}
        for i, r in enumerate(report_rows, 1):
            r_lower = r.strip().lower()
            j = rep_set.get(r_lower)
            if j is not None:
                print(f"  Report {i:2d}. {r[:52]:52s}  ->  Reparatie row {j:2d}")
            else:
                best = next((rep_i for rep_i, rep_r in enumerate(rep_rows, 1) if r_lower in rep_r.lower() or rep_r.lower() in r_lower), None)
                if best is not None:
                    print(f"  Report {i:2d}. {r[:52]:52s}  ~>  Reparatie row {best:2d} (partial)")
                else:
                    print(f"  Report {i:2d}. {r[:52]:52s}  ->  (no match in Reparatie)")
    else:
        print("  (skipped: missing data)")

    # --- Column mapping ---
    print("\n--- 4) COLUMN MAPPING (report col -> Reparatie col) ---")
    if report_cols and rep_cols:
        rep_col_set = {s.strip().lower(): i for i, s in enumerate(rep_cols, 1)}
        for i, c in enumerate(report_cols, 1):
            c_lower = str(c).strip().lower()
            j = rep_col_set.get(c_lower)
            if j is not None:
                print(f"  Report col {i:2d}. {str(c)[:38]:38s}  ->  Reparatie col {j:2d}")
            else:
                best = next((rep_i for rep_i, rep_c in enumerate(rep_cols, 1) if c_lower in str(rep_c).lower() or str(rep_c).lower() in c_lower), None)
                if best is not None:
                    print(f"  Report col {i:2d}. {str(c)[:38]:38s}  ~>  Reparatie col {best:2d} (partial)")
                else:
                    print(f"  Report col {i:2d}. {str(c)[:38]:38s}  ->  (no match)")
    else:
        print("  (skipped: missing data)")

    # Rows only in report
    print("\n--- 5) ROWS ONLY IN REPORT (not in Reparatie) ---")
    if report_rows and rep_rows:
        rep_lower = {s.strip().lower() for s in rep_rows}
        only_report = [r for r in report_rows if r.strip().lower() not in rep_lower]
        for r in only_report:
            print(f"  {r}")
        if not only_report:
            print("  (none)")
    else:
        print("  (skipped)")

    # Rows only in Reparatie
    print("\n--- 6) ROWS ONLY IN REPARATIE (not in report) ---")
    if report_rows and rep_rows:
        report_lower = {s.strip().lower() for s in report_rows}
        only_rep = [r for r in rep_rows if r.strip().lower() not in report_lower]
        for r in only_rep:
            print(f"  {r}")
        if not only_rep:
            print("  (none)")
    else:
        print("  (skipped)")

    print("\n" + "=" * 70)


if __name__ == "__main__":
    main()
