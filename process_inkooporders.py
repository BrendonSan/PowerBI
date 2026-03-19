from __future__ import annotations

import argparse
import re
from copy import copy
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Optional, List, Any, Hashable

import numpy as np
import pandas as pd
import plotly.express as px
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook


@dataclass
class Config:
    """
    Simple configuration for file paths and column positions.

    Column letters C/H/B/F are translated to zero-based indices so that the
    script keeps working even if the header names change slightly.
    """

    # Base paths (relative to this script)
    base_dir: Path = Path(__file__).resolve().parent

    # Reparatie grootboek dump
    reparatie_rel_path: Path = Path(
        "data/Kosten reparatie/Dump Grootboek reparatie januari en februari.xlsx"
    )
    reparatie_sheet_name: Optional[str | int] = 0  # first sheet by default

    # Inkooporders dump (ERP / Tobias365)
    erp_rel_path: Path = Path(
        "data/Inkooporders/Dump inkooporders 04-03-2026.xlsx"
    )
    erp_sheet_name: Optional[str | int] = 0

    # Output report
    output_rel_path: Path = Path(
        "output/rapport_inkooporders_reparatie_jan_feb.xlsx"
    )
    output_html_rel_path: Path = Path(
        "output/rapport_inkooporders_reparatie_jan_feb.html"
    )

    # Year for the monthly overview table
    overview_year: int = 2026

    # Optioneel: Kasstroomoverzicht toevoegen aan overzicht_PowerBI
    kasstroom_rel_path: Optional[Path] = Path(
        "data/Kasstroomoverzicht/20260306 Kasstroomoverzicht per maand 2026.xlsx"
    )
    kasstroom_sheet_index: int = 0  # first (and only) tab
    kasstroom_sheet_name: Optional[str] = "T&T kasstroom"  # bladnaam; gebruikt als deze is gezet

    # Column letters (as in Excel) for the reparatie grootboek file
    reparatie_col_letter_inkoop_text: str = "H"  # contains ION codes in text
    reparatie_col_letter_datum: str = "C"  # booking/payment date
    reparatie_col_letter_bedrag: str = "K"  # amount (incl. BTW) per line

    # Column letters for the ERP inkooporder dump
    erp_col_letter_inkoop_nr: str = "B"
    erp_col_letter_begindatum: str = "F"
    erp_col_letter_medewerker: str = "C"  # Medewerker in Tobias365 (voor Credadmin-analyse)
    erp_col_letter_toe_omschrijving: str = "W"  # TOE-omschrijving (naam/adres woning)
    erp_col_letter_projectgroep: str = "S"  # filter: only these projectgroepen
    erp_projectgroep_filter: tuple[str, ...] = ("Reparatie", "Garantie")

    # Planmatig bronnen
    planmatig_grootboek_rel_path: Path = Path(
        "data/Plamatig/Dump Grootboek Planmatig.xlsx"
    )
    planmatig_grootboek_sheet_name: Optional[str | int] = 0
    planmatig_inkooporders_rel_path: Path = Path(
        "data/Plamatig/Inkooporders planmatig.xlsx"
    )
    planmatig_inkooporders_sheet_name: Optional[str | int] = 0

    # Column letters for Planmatig
    planmatig_col_letter_inkoop_text: str = "H"
    planmatig_col_letter_datum: str = "C"
    planmatig_col_letter_bedrag: str = "J"
    planmatig_col_letter_inkoop_nr: str = "A"
    planmatig_col_letter_begindatum: str = "R"
    planmatig_col_letter_project_id: str = "N"
    planmatig_overview_rows: tuple[str, ...] = (
        "Opdrachten Tobias365 2026",
        "Gefactureerde inkooporders (grootboek)",
        "Gegeven én gefactureerd deze maand",
        "Gegeven in andere maanden",
        "Kosten gefactureerde inkooporders",
        "Totaal inkooporders uit 2026",
        "Inkooporders uit januari 2026",
        "Inkooporders uit februari 2026",
        "Inkooporders uit overige maanden 2026",
        "Inkooporders uit 2025",
        "Inkooporders ouder dan 2025",
    )


def excel_col_letter_to_index(letter: str) -> int:
    """
    Convert an Excel column letter (e.g. 'A', 'C', 'H') to zero-based index.
    """
    letter = letter.strip().upper()
    if not letter.isalpha():
        raise ValueError(f"Invalid Excel column letter: {letter!r}")
    idx = 0
    for ch in letter:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def load_reparatie_grootboek(cfg: Config) -> pd.DataFrame:
    reparatie_path = cfg.base_dir / cfg.reparatie_rel_path
    if not reparatie_path.exists():
        raise FileNotFoundError(f"Reparatie grootboek bestand niet gevonden: {reparatie_path}")

    df = pd.read_excel(reparatie_path, sheet_name=cfg.reparatie_sheet_name)
    df.columns = [str(c).strip() for c in df.columns]

    # Get columns by index (from letters C, H, K)
    col_idx_inkoop_text = excel_col_letter_to_index(cfg.reparatie_col_letter_inkoop_text)
    col_idx_datum = excel_col_letter_to_index(cfg.reparatie_col_letter_datum)
    col_idx_bedrag = excel_col_letter_to_index(cfg.reparatie_col_letter_bedrag)

    inkoop_text_col_name = df.columns[col_idx_inkoop_text]
    datum_col_name = df.columns[col_idx_datum]
    amount_col_name = df.columns[col_idx_bedrag]

    # Ensure date column is datetime
    df[datum_col_name] = pd.to_datetime(df[datum_col_name], errors="coerce")

    # Extract inkooporder numbers of the form ION123456
    df["inkooporder_nr"] = (
        df[inkoop_text_col_name]
        .astype(str)
        .str.extract(r"(ION\d+)", expand=False)
    )

    # Filter rows where we actually have an inkooporder
    df_orders = df[df["inkooporder_nr"].notna()].copy()

    # Keep only relevant columns for now
    df_orders = df_orders[
        [
            "inkooporder_nr",
            datum_col_name,
            amount_col_name,
        ]
    ].rename(
        columns={
            datum_col_name: "datum",
            amount_col_name: "bedrag",
        }
    )

    # Aggregate per inkooporder: total including BTW is just the sum of the
    # amount column over the cost line + BTW line.
    grouped = (
        df_orders.groupby("inkooporder_nr", as_index=False)
        .agg(
            totale_kosten_incl_btw=("bedrag", "sum"),
            datum=("datum", "first"),
        )
    )

    return grouped


def load_erp_inkooporders(cfg: Config) -> pd.DataFrame:
    erp_path = cfg.base_dir / cfg.erp_rel_path
    if not erp_path.exists():
        raise FileNotFoundError(f"Inkooporders ERP-bestand niet gevonden: {erp_path}")

    try:
        df = pd.read_excel(erp_path, sheet_name=cfg.erp_sheet_name)
    except PermissionError:
        raise PermissionError(
            f"Geen toegang tot bestand: {erp_path}\n"
            "Sluit het bestand in Excel (en andere programma’s) en probeer opnieuw."
        ) from None

    df.columns = [str(c).strip() for c in df.columns]

    # Alleen inkooporders onder projectgroep Reparatie of Garantie (kolom S)
    idx_projectgroep = excel_col_letter_to_index(cfg.erp_col_letter_projectgroep)
    projectgroep_col = df.columns[idx_projectgroep]
    allowed = {v.strip().lower() for v in cfg.erp_projectgroep_filter}
    mask_project = (
        df[projectgroep_col].astype(str).str.strip().str.lower().isin(allowed)
    )
    df = df.loc[mask_project].copy()

    idx_inkoop = excel_col_letter_to_index(cfg.erp_col_letter_inkoop_nr)
    idx_begindatum = excel_col_letter_to_index(cfg.erp_col_letter_begindatum)
    idx_medewerker = excel_col_letter_to_index(cfg.erp_col_letter_medewerker)
    idx_toe = excel_col_letter_to_index(cfg.erp_col_letter_toe_omschrijving)

    inkoop_col_name = df.columns[idx_inkoop]

    # Prefer a column whose name actually contains 'begindatum' (case-insensitive),
    # fall back to the column at letter F if none is found.
    begindatum_candidates = [
        c for c in df.columns if "begindatum" in str(c).lower().replace(" ", "")
    ]
    if begindatum_candidates:
        begindatum_col_name = begindatum_candidates[0]
    else:
        begindatum_col_name = df.columns[idx_begindatum]

    # Normalise inkooporder number to match ION-codes from the grootboek.
    # We try, in this order:
    # 1) Extract explicit patterns like "ION025647" or "ION 025647"
    # 2) Otherwise, take the numeric part and format it as "ION" + 6 digits.
    raw = df[inkoop_col_name].astype(str).str.strip().str.upper()

    ion_from_text = raw.str.extract(r"(ION\s*\d+)", expand=False)
    ion_from_text = ion_from_text.str.replace(r"\s+", "", regex=True)

    numeric_only = raw.str.extract(r"(\d+)", expand=False)
    numeric_only = numeric_only.where(numeric_only.notna(), None)
    ion_from_numeric = numeric_only.apply(lambda x: f"ION{int(x):06d}" if x is not None else None)

    df["inkooporder_nr"] = ion_from_text.fillna(ion_from_numeric)

    df["begindatum"] = pd.to_datetime(df[begindatum_col_name], errors="coerce")

    # Medewerker-kolom (voor Credadmin-analyses)
    medewerker_col_name = df.columns[idx_medewerker]
    df["Medewerker"] = df[medewerker_col_name]

    # TOE-omschrijving (woning identificatie voor "gem. opdrachten per woning")
    toe_col_name = df.columns[idx_toe] if idx_toe < len(df.columns) else None
    if toe_col_name is not None:
        df["TOE-omschrijving"] = df[toe_col_name]
    else:
        df["TOE-omschrijving"] = None

    # Keep only the columns we need plus Medewerker (voor latere analyses)
    df_slim = df[["inkooporder_nr", "begindatum", "Medewerker", "TOE-omschrijving"]].copy()
    return df_slim


def load_planmatig_grootboek(cfg: Config) -> pd.DataFrame:
    grootboek_path = cfg.base_dir / cfg.planmatig_grootboek_rel_path
    if not grootboek_path.exists():
        raise FileNotFoundError(
            f"Planmatig grootboek bestand niet gevonden: {grootboek_path}"
        )

    df = pd.read_excel(grootboek_path, sheet_name=cfg.planmatig_grootboek_sheet_name)
    df.columns = [str(c).strip() for c in df.columns]

    idx_inkoop = excel_col_letter_to_index(cfg.planmatig_col_letter_inkoop_text)
    idx_datum = excel_col_letter_to_index(cfg.planmatig_col_letter_datum)
    idx_bedrag = excel_col_letter_to_index(cfg.planmatig_col_letter_bedrag)

    inkoop_text_col_name = df.columns[idx_inkoop]
    datum_col_name = df.columns[idx_datum]
    bedrag_col_name = df.columns[idx_bedrag]

    df[datum_col_name] = pd.to_datetime(df[datum_col_name], errors="coerce")
    df["inkooporder_nr"] = (
        df[inkoop_text_col_name].astype(str).str.extract(r"(ION\d+)", expand=False)
    )
    df_orders = df[df["inkooporder_nr"].notna()].copy()

    df_orders = df_orders[
        ["inkooporder_nr", datum_col_name, bedrag_col_name]
    ].rename(columns={datum_col_name: "datum", bedrag_col_name: "bedrag"})

    grouped = (
        df_orders.groupby("inkooporder_nr", as_index=False)
        .agg(totale_kosten_incl_btw=("bedrag", "sum"), datum=("datum", "first"))
    )
    return grouped


def load_planmatig_inkooporders(cfg: Config) -> pd.DataFrame:
    inkooporders_path = cfg.base_dir / cfg.planmatig_inkooporders_rel_path
    if not inkooporders_path.exists():
        raise FileNotFoundError(
            f"Planmatig inkooporders bestand niet gevonden: {inkooporders_path}"
        )

    try:
        df = pd.read_excel(
            inkooporders_path, sheet_name=cfg.planmatig_inkooporders_sheet_name
        )
    except PermissionError:
        raise PermissionError(
            f"Geen toegang tot bestand: {inkooporders_path}\n"
            "Sluit het bestand in Excel (en andere programma’s) en probeer opnieuw."
        ) from None

    df.columns = [str(c).strip() for c in df.columns]
    idx_inkoop = excel_col_letter_to_index(cfg.planmatig_col_letter_inkoop_nr)
    idx_begindatum = excel_col_letter_to_index(cfg.planmatig_col_letter_begindatum)
    idx_project_id = excel_col_letter_to_index(cfg.planmatig_col_letter_project_id)

    inkoop_col_name = df.columns[idx_inkoop]
    begindatum_col_name = df.columns[idx_begindatum]
    project_id_col_name = df.columns[idx_project_id]

    raw = df[inkoop_col_name].astype(str).str.strip().str.upper()
    ion_from_text = raw.str.extract(r"(ION\s*\d+)", expand=False)
    ion_from_text = ion_from_text.str.replace(r"\s+", "", regex=True)
    numeric_only = raw.str.extract(r"(\d+)", expand=False)
    numeric_only = numeric_only.where(numeric_only.notna(), None)
    ion_from_numeric = numeric_only.apply(
        lambda x: f"ION{int(x):06d}" if x is not None else None
    )
    df["inkooporder_nr"] = ion_from_text.fillna(ion_from_numeric)

    df["begindatum"] = pd.to_datetime(df[begindatum_col_name], errors="coerce")
    df["Project-ID"] = df[project_id_col_name].astype(str).str.strip()
    df.loc[df["Project-ID"].isin(["", "nan", "None"]), "Project-ID"] = None

    return df[["inkooporder_nr", "begindatum", "Project-ID"]].copy()


def merge_reparatie_with_erp(df_rep: pd.DataFrame, df_erp: pd.DataFrame) -> pd.DataFrame:
    merged = df_rep.merge(
        df_erp,
        on="inkooporder_nr",
        how="left",
        suffixes=("", "_erp"),
        indicator=True,
    )

    # Flag whether the inkooporder exists in the ERP dump, regardless of
    # whether begindatum could be parsed as a valid datetime.
    merged["Gevonden"] = merged["_merge"].eq("both").map(
        lambda x: "Gevonden!" if x else ""
    )

    # Order final columns
    final_cols = [
        "inkooporder_nr",
        "totale_kosten_incl_btw",
        "datum",
        "Gevonden",
        "begindatum",
        "TOE-omschrijving",
        "Project-ID",
    ]
    # Only keep columns that actually exist (defensive)
    final_cols = [c for c in final_cols if c in merged.columns]
    merged = merged[final_cols].copy()

    # Sort by invoice/payment date and then order date if available
    sort_cols = [c for c in ["datum", "begindatum"] if c in merged.columns]
    if sort_cols:
        merged = merged.sort_values(sort_cols)

    return merged


def build_monthly_summaries(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """
    Build several monthly summary tables:

    - per_maand_datum:   per maand op basis van de datum uit het grootboek
    - per_maand_begin:   per maand op basis van de begindatum uit de ERP-lijst
    - kruistabel_maanden: kruistabel (begindatum-maand vs. datum-maand)
    """
    df = df.copy()

    # Helper columns for months
    if "datum" in df.columns:
        df["jaar_datum"] = df["datum"].dt.year
        df["maand_datum"] = df["datum"].dt.month
    if "begindatum" in df.columns:
        df["jaar_begindatum"] = df["begindatum"].dt.year
        df["maand_begindatum"] = df["begindatum"].dt.month

    summaries: dict[str, pd.DataFrame] = {}

    # 1) Grootboek per maand (op basis van datum)
    if {"jaar_datum", "maand_datum"}.issubset(df.columns):
        per_maand_datum = (
            df.dropna(subset=["datum"])
            .groupby(["jaar_datum", "maand_datum"], as_index=False)
            .agg(
                aantal_inkooporders_grootboek=("inkooporder_nr", "nunique"),
                totale_kosten_incl_btw_grootboek=(
                    "totale_kosten_incl_btw",
                    "sum",
                ),
            )
            .sort_values(["jaar_datum", "maand_datum"])
        )
        summaries["per_maand_datum"] = per_maand_datum

    # 2) ERP per maand (op basis van begindatum), kosten vanuit grootboek
    if {"jaar_begindatum", "maand_begindatum"}.issubset(df.columns):
        per_maand_begin = (
            df.dropna(subset=["begindatum"])
            .groupby(["jaar_begindatum", "maand_begindatum"], as_index=False)
            .agg(
                aantal_inkooporders_erp=("inkooporder_nr", "nunique"),
                totale_kosten_incl_btw_op_basis_van_erp_maand=(
                    "totale_kosten_incl_btw",
                    "sum",
                ),
            )
            .sort_values(["jaar_begindatum", "maand_begindatum"])
        )
        summaries["per_maand_begindatum"] = per_maand_begin

    # 3) Kruistabel: begindatum-maand (ERP) vs. datum-maand (grootboek)
    if {
        "jaar_begindatum",
        "maand_begindatum",
        "jaar_datum",
        "maand_datum",
    }.issubset(df.columns):
        kruis = (
            df.dropna(subset=["begindatum", "datum"])
            .groupby(
                [
                    "jaar_begindatum",
                    "maand_begindatum",
                    "jaar_datum",
                    "maand_datum",
                ],
                as_index=False,
            )
            .agg(
                aantal_inkooporders=("inkooporder_nr", "nunique"),
                totale_kosten_incl_btw=("totale_kosten_incl_btw", "sum"),
            )
            .sort_values(
                [
                    "jaar_begindatum",
                    "maand_begindatum",
                    "jaar_datum",
                    "maand_datum",
                ]
            )
        )
        summaries["kruistabel_begindatum_vs_datum"] = kruis

    return summaries


# Secties voor overzichtstabel: (label_prefix, bg_hex, is_sectiekop). Eerste match wint.
OVERVIEW_SECTION_STYLES: list[tuple[str, str, bool]] = [
    ("Opdrachten Tobias365 2026", "E3F2FD", False),
    ("Gefactureerde", "E3F2FD", False),
    ("Gegeven én", "E3F2FD", False),
    ("Gegeven in andere", "E3F2FD", False),
    ("Kosten gefactureerde", "E3F2FD", False),
    ("Herkomst facturen", "1E5F8A", True),
    ("Totaal inkooporders uit 2026", "E8F5E9", False),
    ("Inkooporders uit januari", "E8F5E9", False),
    ("Inkooporders uit februari", "E8F5E9", False),
    ("Inkooporders uit overige maanden 2026", "E8F5E9", False),
    ("Inkooporders uit 2025", "FFF3E0", False),
    ("Inkooporders uit december", "FFF3E0", False),
    ("Inkooporders uit november", "FFF3E0", False),
    ("Inkooporders uit oktober", "FFF3E0", False),
    ("Inkooporders uit september", "FFF3E0", False),
    ("Inkooporders ouder dan 2025", "FFF3E0", False),
    ("Historisch", "37474F", True),
    ("Orders 2025 (totaal)", "F5F5F5", False),
    ("Kosten inkooporders uit 2025", "F5F5F5", False),
    ("Gem. kosten per opdracht (uit 2025)", "F5F5F5", False),
    ("Prognose", "37474F", True),
    ("Prognose orders 2026", "F3E5F5", False),
    ("Afwijking t.o.v. prognose", "F3E5F5", False),
    ("Prognose gem. kosten", "F3E5F5", False),
    ("Werkelijk gem. kosten", "F3E5F5", False),
    ("Prognose kosten 2026", "E0F7FA", False),
    ("Werkelijk kosten 2026", "E0F7FA", False),
    ("Verschil kosten", "E0F7FA", False),
]


def build_year_overview_table(
    df: pd.DataFrame,
    focus_year: int,
    df_erp: pd.DataFrame | None = None,
) -> pd.DataFrame:
    """
    Build a wide table with one column per month (for the given focus year)
    and the following rows:

    1) Opdrachten Tobias365 2026 (ERP-dump) -> begindatum in that month/year
    2) Gefactureerde inkooporders          -> datum in that month/year
    3) Kosten gefactureerde inkooporders   -> costs for (2)
    4) Gegeven & gefactureerd in maand     -> both begindatum and datum in that month/year
    5) Gegeven in andere maanden           -> gefactureerd in maand, maar begindatum in andere maand/jaar
    6) Inkooporders uit 2025               -> gefactureerd in maand, begindatum-jaar 2025
    7) Inkooporders uit december 2025      -> idem, maand 12
    8) Inkooporders uit november 2025      -> idem, maand 11
    9) Inkooporders uit oktober 2025       -> idem, maand 10
    10) Inkooporders uit september 2025    -> idem, maand 9
    """
    df = df.copy()

    if "datum" not in df.columns or "begindatum" not in df.columns:
        return pd.DataFrame()

    df["jaar_datum"] = df["datum"].dt.year
    df["maand_datum"] = df["datum"].dt.month
    df["jaar_begindatum"] = df["begindatum"].dt.year
    df["maand_begindatum"] = df["begindatum"].dt.month

    # Maanden in focus_year: altijd 1..12 zodat 2025-actuals en 2026-prognoses
    # over het hele jaar getoond worden (ontbrekende maanden worden 0 in de data).
    months = list(range(1, 13))

    col_labels = [f"{focus_year}-{str(m).zfill(2)}" for m in months]

    # Volledige maanden (lopende maand en toekomstige maanden zijn niet compleet).
    today = date.today()
    full_months = [
        m for m in months
        if focus_year < today.year or (focus_year == today.year and m < today.month)
    ]

    # Rijvolgorde: 1,2,4,5,3 dan totaal 2026 (boven 11 en 12),
    # dan 11, 12, dan 2025 (6, 7..20) + ouder dan 2025 (21).
    index_labels = [
        "1) Given inkooporders in dump ERP",
        "2) Gefactureerde inkooporders (grootboek)",
        "4) Gegeven én gefactureerd deze maand",
        "5) Gegeven in andere maanden",
        "3) Kosten gefactureerde inkooporders",
        "Totaal inkooporders uit 2026",
        "11) Inkooporders uit januari 2026",
        "12) Inkooporders uit februari 2026",
        "22) Inkooporders uit overige maanden 2026",
        "6) Inkooporders uit 2025",
        "7) Inkooporders uit december 2025",
        "8) Inkooporders uit november 2025",
        "9) Inkooporders uit oktober 2025",
        "10) Inkooporders uit september 2025",
        "13) Inkooporders uit augustus 2025",
        "14) Inkooporders uit juli 2025",
        "15) Inkooporders uit juni 2025",
        "16) Inkooporders uit mei 2025",
        "17) Inkooporders uit april 2025",
        "18) Inkooporders uit maart 2025",
        "19) Inkooporders uit februari 2025",
        "20) Inkooporders uit januari 2025",
        "21) Inkooporders ouder dan 2025",
    ]

    data: dict[str, list] = {label: [] for label in col_labels}

    for m, col_name in zip(months, col_labels):
        # Masks for this column's month
        mask_fact_month = (df["jaar_datum"] == focus_year) & (df["maand_datum"] == m)
        mask_order_month_same = (df["jaar_begindatum"] == focus_year) & (df["maand_begindatum"] == m)

        # Row 1: given inkooporders in dump ERP (begindatum)
        # Gebruik de volledige ERP-dump als die is meegegeven (geen grootboek-filter).
        if df_erp is not None and "begindatum" in df_erp.columns:
            erp_mask = (df_erp["begindatum"].dt.year == focus_year) & (
                df_erp["begindatum"].dt.month == m
            )
            r1 = df_erp.loc[erp_mask, "inkooporder_nr"].nunique()
        else:
            mask_order_month = mask_order_month_same
            r1 = df.loc[mask_order_month, "inkooporder_nr"].nunique()

        # Row 2: gefactureerde inkooporders (grootboek)
        r2 = df.loc[mask_fact_month, "inkooporder_nr"].nunique()

        # Row 3: kosten gefactureerde inkooporders
        r3 = df.loc[mask_fact_month, "totale_kosten_incl_btw"].sum()

        # Row 4: gegeven én gefactureerd deze maand
        mask_both = mask_fact_month & mask_order_month_same
        r4 = df.loc[mask_both, "inkooporder_nr"].nunique()

        # Row 5: given in other months (still gefactureerd this month)
        mask_other_order_month = mask_fact_month & ~mask_order_month_same
        r5 = df.loc[mask_other_order_month, "inkooporder_nr"].nunique()

        # Rows 6-12: count + cost per origin month (store as (count, cost))
        def _count_and_cost_2025(month_2025: int | None) -> tuple[int, float]:
            if month_2025 is None:
                mask = mask_fact_month & (df["jaar_begindatum"] == 2025)
            else:
                mask = (
                    mask_fact_month
                    & (df["jaar_begindatum"] == 2025)
                    & (df["maand_begindatum"] == month_2025)
                )
            n = df.loc[mask, "inkooporder_nr"].nunique()
            cost = df.loc[mask, "totale_kosten_incl_btw"].sum()
            return (n, cost)

        def _count_and_cost_before_2025() -> tuple[int, float]:
            # Inkooporders met begindatum-jaar < 2025 of ontbrekende begindatum (ouder/onbekend)
            mask = mask_fact_month & (
                (df["jaar_begindatum"] < 2025) | df["jaar_begindatum"].isna()
            )
            n = df.loc[mask, "inkooporder_nr"].nunique()
            cost = df.loc[mask, "totale_kosten_incl_btw"].sum()
            return (n, cost)

        def _count_and_cost_2026(month_2026: int) -> tuple[int, float]:
            mask = (
                mask_fact_month
                & (df["jaar_begindatum"] == 2026)
                & (df["maand_begindatum"] == month_2026)
            )
            n = df.loc[mask, "inkooporder_nr"].nunique()
            cost = df.loc[mask, "totale_kosten_incl_btw"].sum()
            return (n, cost)

        def _count_and_cost_2026_other() -> tuple[int, float]:
            # 2026 maar niet januari of februari (nog geen aparte rij per maand)
            mask = (
                mask_fact_month
                & (df["jaar_begindatum"] == 2026)
                & (~df["maand_begindatum"].isin([1, 2]))
            )
            n = df.loc[mask, "inkooporder_nr"].nunique()
            cost = df.loc[mask, "totale_kosten_incl_btw"].sum()
            return (n, cost)

        r6 = _count_and_cost_2025(None)   # 2025 total
        r7 = _count_and_cost_2025(12)
        r8 = _count_and_cost_2025(11)
        r9 = _count_and_cost_2025(10)
        r10 = _count_and_cost_2025(9)
        r13 = _count_and_cost_2025(8)
        r14 = _count_and_cost_2025(7)
        r15 = _count_and_cost_2025(6)
        r16 = _count_and_cost_2025(5)
        r17 = _count_and_cost_2025(4)
        r18 = _count_and_cost_2025(3)
        r19 = _count_and_cost_2025(2)
        r20 = _count_and_cost_2025(1)
        r21 = _count_and_cost_before_2025()
        r11 = _count_and_cost_2026(1)
        r12 = _count_and_cost_2026(2)
        r2026_other = _count_and_cost_2026_other()
        r2026_total = (
            r11[0] + r12[0] + r2026_other[0],
            r11[1] + r12[1] + r2026_other[1],
        )

        # Volgorde: 1,2,3,4,5, 11,12, 2026 other, totaal2026, 6,7,8,9,10,13..20, 21
        data[col_name] = [
            r1, r2, r3, r4, r5,
            r11, r12, r2026_other,
            r2026_total,
            r6, r7, r8, r9, r10,
            r13, r14, r15, r16, r17, r18, r19, r20,
            r21,
        ]

    # DataFrame: kolommen = maanden, index = natuurlijke volgorde van de data
    natural_index = [
        "1) Given inkooporders in dump ERP",
        "2) Gefactureerde inkooporders (grootboek)",
        "3) Kosten gefactureerde inkooporders",
        "4) Gegeven én gefactureerd deze maand",
        "5) Gegeven in andere maanden",
        "11) Inkooporders uit januari 2026",
        "12) Inkooporders uit februari 2026",
        "22) Inkooporders uit overige maanden 2026",
        "Totaal inkooporders uit 2026",
        "6) Inkooporders uit 2025",
        "7) Inkooporders uit december 2025",
        "8) Inkooporders uit november 2025",
        "9) Inkooporders uit oktober 2025",
        "10) Inkooporders uit september 2025",
        "13) Inkooporders uit augustus 2025",
        "14) Inkooporders uit juli 2025",
        "15) Inkooporders uit juni 2025",
        "16) Inkooporders uit mei 2025",
        "17) Inkooporders uit april 2025",
        "18) Inkooporders uit maart 2025",
        "19) Inkooporders uit februari 2025",
        "20) Inkooporders uit januari 2025",
        "21) Inkooporders ouder dan 2025",
    ]
    overview_df = pd.DataFrame(data, index=natural_index).reindex(index_labels)

    # Helper: format currency Dutch style (e.g. 37270.52 -> "37.270,52")
    def _fmt_eur(x: float) -> str:
        s = f"{int(round(x)):,}".replace(",", ".")
        return f"€ {s}"

    # Helper: format "count | € cost" for (count, cost) cells
    def _fmt_count_cost(cell: tuple[int, float]) -> str:
        n, cost = cell
        return f"{n}  |  {_fmt_eur(cost)}"

    # Add Totaal column: sum numeric rows; for (count, cost) rows sum both
    total_col = []
    for lbl in overview_df.index:
        row = overview_df.loc[lbl]
        if lbl == "3) Kosten gefactureerde inkooporders":
            total_col.append(row.sum())
        elif lbl == "Totaal inkooporders uit 2026":
            # Som van rij 11, 12 en 22 (jan, feb, overige 2026)
            row11 = overview_df.loc["11) Inkooporders uit januari 2026"]
            row12 = overview_df.loc["12) Inkooporders uit februari 2026"]
            row22 = overview_df.loc["22) Inkooporders uit overige maanden 2026"]
            total_n = (
                sum(row11[c][0] for c in overview_df.columns)
                + sum(row12[c][0] for c in overview_df.columns)
                + sum(row22[c][0] for c in overview_df.columns)
            )
            total_cost = (
                sum(row11[c][1] for c in overview_df.columns)
                + sum(row12[c][1] for c in overview_df.columns)
                + sum(row22[c][1] for c in overview_df.columns)
            )
            total_col.append((total_n, total_cost))
        elif lbl in (
            "6) Inkooporders uit 2025",
            "7) Inkooporders uit december 2025",
            "8) Inkooporders uit november 2025",
            "9) Inkooporders uit oktober 2025",
            "10) Inkooporders uit september 2025",
            "13) Inkooporders uit augustus 2025",
            "14) Inkooporders uit juli 2025",
            "15) Inkooporders uit juni 2025",
            "16) Inkooporders uit mei 2025",
            "17) Inkooporders uit april 2025",
            "18) Inkooporders uit maart 2025",
            "19) Inkooporders uit februari 2025",
            "20) Inkooporders uit januari 2025",
            "21) Inkooporders ouder dan 2025",
            "11) Inkooporders uit januari 2026",
            "12) Inkooporders uit februari 2026",
            "22) Inkooporders uit overige maanden 2026",
        ):
            # Sum (count, cost) tuples across month columns
            total_n = sum(row[c][0] for c in overview_df.columns)
            total_cost = sum(row[c][1] for c in overview_df.columns)
            total_col.append((total_n, total_cost))
        else:
            # Count rows: sum (they are ints)
            total_col.append(int(row.astype(float).sum()))
    overview_df["Totaal"] = total_col

    # Bewaar kosten en gemiddelden 2025 per maand (uit rij 6) voor extra rijen later
    costs_2025_per_month: list[float] = []
    avg_2025_per_month: list[float] = []
    for col_name in col_labels:
        t = overview_df.at["6) Inkooporders uit 2025", col_name]
        n, cost = (t[0], t[1]) if isinstance(t, tuple) else (0, 0.0)
        costs_2025_per_month.append(float(cost))
        avg_2025_per_month.append(cost / n if n else 0.0)
    total_cost_2025 = sum(costs_2025_per_month)
    total_n_2025 = sum(
        overview_df.at["6) Inkooporders uit 2025", c][0]
        for c in col_labels
        if isinstance(overview_df.at["6) Inkooporders uit 2025", c], tuple)
    )
    avg_2025_totaal = total_cost_2025 / total_n_2025 if total_n_2025 else 0.0

    # Convert to display only rows that need "n | € x"; leave count/cost rows as numbers for Excel
    for lbl in overview_df.index:
        if lbl == "3) Kosten gefactureerde inkooporders":
            # Leave as float for Excel (number); we format as currency when writing HTML
            continue
        elif lbl in (
            "6) Inkooporders uit 2025",
            "7) Inkooporders uit december 2025",
            "8) Inkooporders uit november 2025",
            "9) Inkooporders uit oktober 2025",
            "10) Inkooporders uit september 2025",
            "13) Inkooporders uit augustus 2025",
            "14) Inkooporders uit juli 2025",
            "15) Inkooporders uit juni 2025",
            "16) Inkooporders uit mei 2025",
            "17) Inkooporders uit april 2025",
            "18) Inkooporders uit maart 2025",
            "19) Inkooporders uit februari 2025",
            "20) Inkooporders uit januari 2025",
            "21) Inkooporders ouder dan 2025",
            "11) Inkooporders uit januari 2026",
            "12) Inkooporders uit februari 2026",
            "22) Inkooporders uit overige maanden 2026",
            "Totaal inkooporders uit 2026",
        ):
            for c in list(overview_df.columns):
                val = overview_df.at[lbl, c]
                if isinstance(val, tuple):
                    overview_df.at[lbl, c] = _fmt_count_cost(val)
        elif lbl in (
            "1) Given inkooporders in dump ERP",
            "2) Gefactureerde inkooporders (grootboek)",
            "4) Gegeven én gefactureerd deze maand",
            "5) Gegeven in andere maanden",
        ):
            # Leave as int for Excel
            continue
        # Other rows (Totaal etc.) already set

    # -----------------------------
    # Verwachting / prognose-rijen
    # -----------------------------
    # 1) Vast aantal orders 2025 per maand (screenshot 1)
    orders_2025 = {
        1: 407,
        2: 240,
        3: 309,
        4: 312,
        5: 265,
        6: 195,
        7: 253,
        8: 185,
        9: 232,
        10: 241,
        11: 265,
        12: 247,
    }

    # Kosten 2025 per maand (referentietabel: Amount_2025 / Kosten_2025)
    costs_2025: dict[int, float] = {
        1: 93484.28,
        2: 119453.80,
        3: 153376.10,
        4: 193840.30,
        5: 160943.80,
        6: 94338.23,
        7: 115586.40,
        8: 97846.19,
        9: 104092.80,
        10: 68544.33,
        11: 65433.78,
        12: 22223.64,
    }

    # 2) Prognose orders 2026 per maand (screenshot 2, kolom Avg_Order)
    prognose_2026 = {
        1: 363,
        2: 173,
        3: 262,
        4: 289,
        5: 220,
        6: 179,
        7: 215,
        8: 153,
        9: 203,
        10: 222,
        11: 246,
        12: 223,
    }

    # Gem. kosten per opdracht prognose 2026 (Cost_Per_C uit screenshot 2)
    cost_per_order_prognose_2026: dict[int, float] = {
        1: 188.0224,
        2: 506.8253,
        3: 469.7504,
        4: 736.0586,
        5: 693.4987,
        6: 458.9057,
        7: 498.6065,
        8: 538.8768,
        9: 489.0813,
        10: 264.4456,
        11: 207.4239,
        12: 62.16612,
    }

    def _add_fixed_row(label: str, values_by_month: dict[int, int]) -> None:
        row_vals: list[int | str] = []
        total = 0
        for m, col_name in zip(months, col_labels):
            v = values_by_month.get(m)
            if v is None:
                row_vals.append("")
            else:
                row_vals.append(v)
                total += v
        row_vals.append(total)
        overview_df.loc[label] = row_vals

    # Orders 2025 en prognose 2026 onderaan toevoegen
    _add_fixed_row("Orders 2025 (totaal)", orders_2025)
    _add_fixed_row("Prognose orders 2026", prognose_2026)

    # 3) Afwijking t.o.v. prognose 2026 (werkelijk vs prognose)
    diff_label = "Afwijking t.o.v. prognose 2026"
    diff_vals: list[int | str] = []
    total_diff = 0
    for m, col_name in zip(months, col_labels):
        # Voor lopende/toekomstige (niet-complete) maanden geen afwijking tonen
        if m not in full_months:
            diff_vals.append(0)
            continue
        cell = overview_df.at["1) Given inkooporders in dump ERP", col_name]
        try:
            actual = int(cell) if cell not in ("", None) and pd.notna(cell) else 0
        except (ValueError, TypeError):
            actual = 0
        expected = prognose_2026.get(m, 0)
        d = actual - expected
        diff_vals.append(d)
        total_diff += d
    diff_vals.append(total_diff)
    overview_df.loc[diff_label] = diff_vals

    # --- Kosten en gemiddelden 2025 (uit referentietabel: Orders_2025 + Amount_2025) ---
    row_costs_2025: list[float] = [costs_2025.get(m, 0.0) for m in months]
    total_cost_2025_ref = sum(costs_2025.values())
    row_costs_2025.append(total_cost_2025_ref)
    overview_df.loc["Kosten inkooporders uit 2025"] = row_costs_2025

    row_avg_2025: list[float] = [
        costs_2025.get(m, 0.0) / orders_2025.get(m, 1) if orders_2025.get(m) else 0.0
        for m in months
    ]
    total_n_2025_ref = sum(orders_2025.values())
    avg_2025_totaal = total_cost_2025_ref / total_n_2025_ref if total_n_2025_ref else 0.0
    row_avg_2025.append(avg_2025_totaal)
    overview_df.loc["Gem. kosten per opdracht (uit 2025)"] = row_avg_2025

    # --- Prognose 2026: kosten en gem. per opdracht ---
    # We gebruiken de maandverdeling uit het prognose-model (orders * gem. kosten p/o),
    # maar voor "Prognose kosten 2026" en afgeleide verschillen gebruiken we het
    # werkelijk begrote totaalbedrag (2.169.293) verdeeld volgens die maandpercentages.
    model_prognose_kosten_2026_vals: list[float] = []
    prognose_avg_2026_vals: list[float] = []
    for m, col_name in zip(months, col_labels):
        n = prognose_2026.get(m, 0)
        cpo = cost_per_order_prognose_2026.get(m, 0.0)
        model_prognose_kosten_2026_vals.append(n * cpo)
        prognose_avg_2026_vals.append(cpo)

    total_model_prognose_kosten_2026 = sum(model_prognose_kosten_2026_vals)
    prognose_kosten_2026_percentage_per_month: dict[int, float] = {}
    if total_model_prognose_kosten_2026:
        for i, m in enumerate(months):
            prognose_kosten_2026_percentage_per_month[m] = (
                model_prognose_kosten_2026_vals[i] / total_model_prognose_kosten_2026
            )
    else:
        prognose_kosten_2026_percentage_per_month = {m: 0.0 for m in months}

    totaal_bedrag_begroot_2026 = 2_169_293
    prognose_kosten_2026_vals: list[float] = [
        prognose_kosten_2026_percentage_per_month.get(m, 0.0) * totaal_bedrag_begroot_2026
        for m in months
    ]
    total_prognose_kosten_2026 = sum(prognose_kosten_2026_vals)
    prognose_kosten_2026_vals.append(total_prognose_kosten_2026)
    total_prognose_orders = sum(prognose_2026.get(m, 0) for m in months)
    prognose_avg_2026_vals.append(
        sum(prognose_kosten_2026_vals[:-1]) / total_prognose_orders
        if total_prognose_orders else 0.0
    )
    overview_df.loc["Prognose kosten 2026"] = prognose_kosten_2026_vals
    overview_df.loc["Gem. kosten per opdracht (prognose 2026)"] = prognose_avg_2026_vals

    # --- Bijgestelde prognose kosten 2026 ---
    # Gemiddelde procentuele afwijking alleen op basis van volledige maanden
    # (de lopende maand is nog niet compleet en zou de afwijking vertekenen).
    pct_deltas: list[float] = []
    for i, col_name in enumerate(col_labels):
        m = months[i]
        if m not in full_months:
            continue
        prognose_cost = prognose_kosten_2026_vals[i]
        actual_cost = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        if isinstance(actual_cost, (int, float)) and pd.notna(actual_cost) and prognose_cost:
            if actual_cost != 0:
                pct_deltas.append(actual_cost / prognose_cost - 1.0)
    avg_delta = sum(pct_deltas) / len(pct_deltas) if pct_deltas else 0.0

    bijgesteld_vals: list[float] = []
    for i, col_name in enumerate(col_labels):
        m = months[i]
        prognose_cost = prognose_kosten_2026_vals[i]
        actual_cost = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        # Alleen voor volledige maanden: werkelijk invullen. Lopende maand = aangepaste prognose (niet partial actual).
        if m in full_months and isinstance(actual_cost, (int, float)) and pd.notna(actual_cost) and actual_cost != 0:
            bijgesteld_vals.append(float(actual_cost))
        else:
            bijgesteld_vals.append(prognose_cost * (1.0 + avg_delta))
    bijgesteld_vals.append(sum(bijgesteld_vals))
    overview_df.loc["Bijgestelde prognose kosten 2026"] = bijgesteld_vals

    # --- Werkelijk 2026: gem. kosten per opdracht (rij 3 / rij 2: kosten grootboek / gefactureerd grootboek) ---
    gem_werkelijk_vals: list[float] = []
    for m, col_name in zip(months, col_labels):
        # Alleen volledige maanden meenemen; lopende maand = 0 zodat deze niet als definitief wordt gezien.
        if m not in full_months:
            gem_werkelijk_vals.append(0.0)
            continue
        n = overview_df.at["2) Gefactureerde inkooporders (grootboek)", col_name]
        cost = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        try:
            n_val = int(n) if n not in ("", None) and pd.notna(n) else 0
        except (ValueError, TypeError):
            n_val = 0
        cost_val = float(cost) if isinstance(cost, (int, float)) and pd.notna(cost) else 0.0
        gem_werkelijk_vals.append(cost_val / n_val if n_val else 0.0)

    # Totaal alleen op basis van volledige maanden
    total_actual_cost_full = 0.0
    total_actual_n_full = 0
    for i, col_name in enumerate(col_labels):
        m = months[i]
        if m not in full_months:
            continue
        c = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        n = overview_df.at["2) Gefactureerde inkooporders (grootboek)", col_name]
        c_val = float(c) if isinstance(c, (int, float)) and pd.notna(c) else 0.0
        try:
            n_val = int(n) if n not in ("", None) and pd.notna(n) else 0
        except (ValueError, TypeError):
            n_val = 0
        total_actual_cost_full += c_val
        total_actual_n_full += n_val
    gem_werkelijk_vals.append(
        total_actual_cost_full / total_actual_n_full if total_actual_n_full else 0.0
    )
    overview_df.loc["Gem. kosten per opdracht (werkelijk 2026)"] = gem_werkelijk_vals

    # --- Gem. inkooporders per woning (TOE-omschrijving) 2026 (alleen op basis van begindatum) ---
    if "TOE-omschrijving" in df.columns:
        def _norm_toe(s: pd.Series) -> pd.Series:
            return (
                s.dropna()
                .astype(str)
                .str.strip()
                .str.lower()
                .str.replace(r"\s+", " ", regex=True)
            )

        avg_orders_per_toe_vals: list[float] = []
        for m, col_name in zip(months, col_labels):
            mask_m = (df["jaar_begindatum"] == focus_year) & (df["maand_begindatum"] == m)
            n_orders = df.loc[mask_m, "inkooporder_nr"].nunique()
            n_toe_s = _norm_toe(df.loc[mask_m, "TOE-omschrijving"])
            n_toe = n_toe_s[n_toe_s.ne("")].nunique()
            avg_orders_per_toe_vals.append(n_orders / n_toe if n_toe else 0.0)

        # Totaal over volledige maanden (zelfde logica als andere totalen: alleen volledige maanden)
        total_orders_full = 0
        total_toe_full: set[str] = set()
        for m, col_name in zip(months, col_labels):
            if m not in full_months:
                continue
            mask_m = (df["jaar_begindatum"] == focus_year) & (df["maand_begindatum"] == m)
            total_orders_full += df.loc[mask_m, "inkooporder_nr"].nunique()
            toes = _norm_toe(df.loc[mask_m, "TOE-omschrijving"])
            toes = toes[toes.ne("")]
            total_toe_full.update(toes.tolist())
        avg_orders_per_toe_vals.append(
            total_orders_full / len(total_toe_full) if total_toe_full else 0.0
        )
        overview_df.loc["Gem. inkooporders per woning (TOE) 2026"] = avg_orders_per_toe_vals

    # --- Verschil kosten en verschil gem. kosten (werkelijk - prognose) ---
    verschil_kosten: list[float] = []
    verschil_gem: list[float] = []
    for i, col_name in enumerate(col_labels):
        m = months[i]
        if m not in full_months:
            verschil_kosten.append(0.0)
            verschil_gem.append(0.0)
            continue
        actual_cost = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        actual_cost = float(actual_cost) if isinstance(actual_cost, (int, float)) else 0.0
        prognose_cost = prognose_kosten_2026_vals[i]
        verschil_kosten.append(actual_cost - prognose_cost)
        actual_avg = gem_werkelijk_vals[i]
        prognose_avg = prognose_avg_2026_vals[i]
        verschil_gem.append(actual_avg - prognose_avg)
    verschil_kosten.append(sum(verschil_kosten))

    # Totaal voor gem. kosten verschil: alleen volledige maanden meenemen
    total_actual_cost_full = 0.0
    total_actual_n_full = 0
    for i, col_name in enumerate(col_labels):
        m = months[i]
        if m not in full_months:
            continue
        c = overview_df.at["3) Kosten gefactureerde inkooporders", col_name]
        n = overview_df.at["2) Gefactureerde inkooporders (grootboek)", col_name]
        c_val = float(c) if isinstance(c, (int, float)) and pd.notna(c) else 0.0
        try:
            n_val = int(n) if n not in ("", None) and pd.notna(n) else 0
        except (ValueError, TypeError):
            n_val = 0
        total_actual_cost_full += c_val
        total_actual_n_full += n_val
    verschil_gem.append(
        (total_actual_cost_full / total_actual_n_full - prognose_avg_2026_vals[-1])
        if total_actual_n_full else 0.0
    )
    overview_df.loc["Verschil kosten (werkelijk - prognose 2026)"] = verschil_kosten
    overview_df.loc["Verschil gem. kosten (werkelijk - prognose 2026)"] = verschil_gem

    # --- Verschil prog - werk. gem. kosten p/o 2026 (prognose - werkelijk), alleen volledige maanden ---
    verschil_prog_werk_gem: list[float] = []
    for i, col_name in enumerate(col_labels):
        m = months[i]
        if m not in full_months:
            verschil_prog_werk_gem.append(0.0)
            continue
        actual_avg = gem_werkelijk_vals[i]
        prognose_avg = prognose_avg_2026_vals[i]
        verschil_prog_werk_gem.append(prognose_avg - actual_avg)
    actual_avg_full = (total_actual_cost_full / total_actual_n_full) if total_actual_n_full else 0.0
    verschil_prog_werk_gem.append(prognose_avg_2026_vals[-1] - actual_avg_full)
    overview_df.loc["Verschil prog - werk. gem. kosten p/o 2026"] = verschil_prog_werk_gem

    # --- Volgorde en labels: zonder nummers, met secties ---
    # (out_label, source_key): source_key = key in overview_df om van te kopiëren, of None voor lege rij
    REPARATIE_ROW_ORDER: list[tuple[str, str | None]] = [
        ("Opdrachten Tobias365 2026", "1) Given inkooporders in dump ERP"),
        ("Gefactureerde inkooporders (grootboek)", "2) Gefactureerde inkooporders (grootboek)"),
        ("Gegeven én gefactureerd deze maand", "4) Gegeven én gefactureerd deze maand"),
        ("Gegeven in andere maanden", "5) Gegeven in andere maanden"),
        ("Kosten gefactureerde inkooporders", "3) Kosten gefactureerde inkooporders"),
        ("Gem. inkooporders per woning (TOE) 2026", "Gem. inkooporders per woning (TOE) 2026"),
        ("Herkomst facturen naar maand van opdracht", None),
        ("Totaal inkooporders uit 2026", "Totaal inkooporders uit 2026"),
        ("Inkooporders uit januari 2026", "11) Inkooporders uit januari 2026"),
        ("Inkooporders uit februari 2026", "12) Inkooporders uit februari 2026"),
        ("Inkooporders uit overige maanden 2026", "22) Inkooporders uit overige maanden 2026"),
        ("Inkooporders uit 2025", "6) Inkooporders uit 2025"),
        ("Inkooporders uit december 2025", "7) Inkooporders uit december 2025"),
        ("Inkooporders uit november 2025", "8) Inkooporders uit november 2025"),
        ("Inkooporders uit oktober 2025", "9) Inkooporders uit oktober 2025"),
        ("Inkooporders uit september 2025", "10) Inkooporders uit september 2025"),
        ("Inkooporders uit augustus 2025", "13) Inkooporders uit augustus 2025"),
        ("Inkooporders uit juli 2025", "14) Inkooporders uit juli 2025"),
        ("Inkooporders uit juni 2025", "15) Inkooporders uit juni 2025"),
        ("Inkooporders uit mei 2025", "16) Inkooporders uit mei 2025"),
        ("Inkooporders uit april 2025", "17) Inkooporders uit april 2025"),
        ("Inkooporders uit maart 2025", "18) Inkooporders uit maart 2025"),
        ("Inkooporders uit februari 2025", "19) Inkooporders uit februari 2025"),
        ("Inkooporders uit januari 2025", "20) Inkooporders uit januari 2025"),
        ("Inkooporders ouder dan 2025", "21) Inkooporders ouder dan 2025"),
        ("Historisch", None),
        ("Orders 2025 (totaal)", "Orders 2025 (totaal)"),
        ("Kosten inkooporders uit 2025", "Kosten inkooporders uit 2025"),
        ("Gem. kosten per opdracht (uit 2025)", "Gem. kosten per opdracht (uit 2025)"),
        ("Prognose", None),
        ("Prognose orders 2026", "Prognose orders 2026"),
        ("Opdrachten Tobias365 2026", "1) Given inkooporders in dump ERP"),
        ("Afwijking t.o.v. prognose 2026", "Afwijking t.o.v. prognose 2026"),
        ("Prognose gem. kosten p/o 2026", "Gem. kosten per opdracht (prognose 2026)"),
        ("Werkelijk gem. kosten p/o 2026", "Gem. kosten per opdracht (werkelijk 2026)"),
        ("Verschil prog - werk. gem. kosten p/o 2026", "Verschil prog - werk. gem. kosten p/o 2026"),
        ("Afwijking t.o.v. prognose 2026", "Afwijking t.o.v. prognose 2026"),
        (" ", None),
        ("Prognose kosten 2026", "Prognose kosten 2026"),
        ("Bijgestelde prognose kosten 2026", "Bijgestelde prognose kosten 2026"),
        ("Werkelijk kosten 2026", "3) Kosten gefactureerde inkooporders"),
        ("Verschil kosten (werkelijk - prognose 2026)", "Verschil kosten (werkelijk - prognose 2026)"),
        ("  ", None),
        ("   ", None),
        ("    ", None),
        ("     ", None),
    ]
    cols = overview_df.columns.tolist()

    # Dynamische herkomstrijen (alleen tonen als er ergens een waarde > 0 is).
    # "Inkooporders ouder dan 2025" altijd tonen (ook bij 0) zodat de rij in Power BI blijft.
    DYNAMIC_ORIGIN_ROWS: set[str] = {
        # 2025 per maand
        "7) Inkooporders uit december 2025",
        "8) Inkooporders uit november 2025",
        "9) Inkooporders uit oktober 2025",
        "10) Inkooporders uit september 2025",
        "13) Inkooporders uit augustus 2025",
        "14) Inkooporders uit juli 2025",
        "15) Inkooporders uit juni 2025",
        "16) Inkooporders uit mei 2025",
        "17) Inkooporders uit april 2025",
        "18) Inkooporders uit maart 2025",
        "19) Inkooporders uit februari 2025",
        "20) Inkooporders uit januari 2025",
        # 21) Inkooporders ouder dan 2025: niet in deze set → rij altijd tonen (ook bij 0)
        # 2026 per maand (nu jan/feb; later eenvoudig uit te breiden)
        "11) Inkooporders uit januari 2026",
        "12) Inkooporders uit februari 2026",
    }

    def _row_has_any_value(row: pd.Series) -> bool:
        """Check of een rij ergens een 'echte' waarde heeft (aantal > 0 of numeriek ≠ 0)."""
        for v in row:
            if isinstance(v, (int, float)) and pd.notna(v) and v != 0:
                return True
            s = str(v).strip()
            if not s:
                continue
            if "|" in s:
                left = s.split("|", 1)[0].strip()
                try:
                    n = int(left.replace(".", "").replace(" ", ""))
                except ValueError:
                    # Onverwacht formaat maar wel niet-leeg: beschouw als 'heeft waarde'
                    return True
                if n != 0:
                    return True
        return False

    new_rows: list[pd.Series] = []
    new_index: list[str] = []
    for out_label, src_key in REPARATIE_ROW_ORDER:
        if src_key is None:
            new_index.append(out_label)
            new_rows.append(pd.Series([""] * len(cols), index=cols))
        else:
            # Sommige rijen bestaan alleen voor bepaalde datasets (bv. TOE-rij bij Reparatie).
            # Als de bronrij ontbreekt, slaan we die rustig over.
            if src_key not in overview_df.index:
                continue
            src_row = overview_df.loc[src_key].copy()
            if src_key in DYNAMIC_ORIGIN_ROWS and not _row_has_any_value(src_row):
                # Hele rij leeg (alle aantallen 0): overslaan
                continue
            new_index.append(out_label)
            new_rows.append(src_row)
    overview_df = pd.DataFrame(new_rows, index=new_index, columns=cols)

    return overview_df


def _apply_cell_style(dest_cell: Any, src_cell: Any) -> None:
    """Copy font, fill, alignment, border from src_cell to dest_cell (openpyxl cells)."""
    try:
        if src_cell.font:
            dest_cell.font = copy(src_cell.font)
    except Exception:
        if src_cell.font:
            dest_cell.font = Font(bold=getattr(src_cell.font, "bold", True))
    try:
        if src_cell.fill and getattr(src_cell.fill, "patternType", None):
            dest_cell.fill = copy(src_cell.fill)
    except Exception:
        pass
    try:
        if src_cell.alignment:
            dest_cell.alignment = copy(src_cell.alignment)
    except Exception:
        pass
    try:
        if src_cell.border:
            dest_cell.border = copy(src_cell.border)
    except Exception:
        pass


def _style_overview_sheet(
    ws: Any,
    overview_table: pd.DataFrame,
    base_dir: Path,
) -> None:
    """
    Style the overview sheet like Reparatie.xlsx: header row and first column from template,
    or default styling; borders; column widths; freeze panes.
    """
    nrows = len(overview_table) + 1  # +1 header
    ncols = overview_table.shape[1] + 1  # +1 index column

    # Default styles (used when no template or as fallback)
    header_font = Font(bold=True)
    header_fill = PatternFill(patternType="solid", fgColor="D9E1F2")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    first_col_font = Font(bold=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    template_path = base_dir / "Reparatie.xlsx"
    if template_path.exists():
        try:
            twb = load_workbook(template_path, read_only=False, data_only=False)
            tsheet = twb.active
            if tsheet is not None and tsheet.max_row >= 1 and tsheet.max_column >= 1:
                thdr = tsheet.cell(1, 1)
                tfirst = tsheet.cell(2, 1) if tsheet.max_row >= 2 else thdr
                # Use template header for row 1
                for c in range(1, ncols + 1):
                    dest = ws.cell(1, c)
                    _apply_cell_style(dest, thdr)
                    if not dest.fill or not getattr(dest.fill, "patternType", None):
                        dest.fill = header_fill
                    if not dest.font or not dest.font.bold:
                        dest.font = header_font
                # Use template first column for column A
                for r in range(2, nrows + 1):
                    dest = ws.cell(r, 1)
                    _apply_cell_style(dest, tfirst)
                    if not dest.font or not dest.font.bold:
                        dest.font = first_col_font
                # Column widths from template (if available)
                for c in range(1, min(ncols + 1, tsheet.max_column + 1)):
                    letter = get_column_letter(c)
                    w = tsheet.column_dimensions[letter].width
                    if w and w > 0:
                        ws.column_dimensions[letter].width = w
            twb.close()
        except Exception:
            pass  # fall back to defaults below

    # Ensure header and first column have at least default styling
    for c in range(1, ncols + 1):
        cell = ws.cell(1, c)
        if not getattr(cell.fill, "patternType", None) or cell.fill.patternType is None:
            cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
    for r in range(2, nrows + 1):
        cell = ws.cell(r, 1)
        cell.font = first_col_font

    # Borders on entire table
    for r in range(1, nrows + 1):
        for c in range(1, ncols + 1):
            ws.cell(r, c).border = thin_border

    # Default column widths if not set from template
    if not ws.column_dimensions["A"].width or ws.column_dimensions["A"].width <= 0:
        ws.column_dimensions["A"].width = 45
    for c in range(2, ncols + 1):
        letter = get_column_letter(c)
        if not ws.column_dimensions[letter].width or ws.column_dimensions[letter].width <= 0:
            ws.column_dimensions[letter].width = 14

    # Sectiekoppen eenvoudig markeren: alleen label vet maken (geen felle kleuren)
    for r in range(2, nrows + 1):
        row_label = str(overview_table.index[r - 2]).strip()
        for prefix, _bg_hex, is_header in OVERVIEW_SECTION_STYLES:
            if not is_header:
                continue
            if row_label == prefix or (len(row_label) > len(prefix) and row_label.startswith(prefix)):
                cell = ws.cell(r, 1)
                cell.font = Font(bold=True)
                break

    # Freeze header row and first column
    ws.freeze_panes = ws.cell(2, 2)


def kasstroom_sheet_to_powerbi_long(
    path: Path, sheet_index: int = 0, sheet_name: Optional[str] = None
) -> pd.DataFrame:
    """
    Lees een tab uit het Kasstroomoverzicht Excel en zet om naar hetzelfde
    long-formaat als overzicht_PowerBI: Period, PeriodOrder, RowLabel, RowOrder, Aantal, Kosten, Waarde.
    - Als de sheet al in dit long-formaat staat (kolommen Period/RowLabel/...),
      worden de rijen direct overgenomen en waar nodig types gecorrigeerd.
    - Anders wordt aangenomen dat de eerste kolom RowLabel is en de overige kolommen periodes zijn.
    """
    try:
        if sheet_name:
            df = pd.read_excel(path, sheet_name=sheet_name, header=0)
            print(f"[DEBUG] Kasstroom read by name {sheet_name!r}: shape={df.shape}, columns={list(df.columns)}")
        else:
            df = pd.read_excel(path, sheet_name=sheet_index, header=0)
            print(f"[DEBUG] Kasstroom read by index {sheet_index}: shape={df.shape}, columns={list(df.columns)}")
    except Exception as e:
        print(f"[DEBUG] Kasstroom read_excel failed: {e}")
        return pd.DataFrame()
    if df.empty:
        print("[DEBUG] Kasstroom sheet is empty.")
        return pd.DataFrame()

    # 1) Detecteer of de sheet al in long-formaat staat (Period/RowLabel kolommen aanwezig)
    #    We kijken case-insensitive naar kolomnamen.
    norm_cols: dict[str, Hashable] = {str(c).strip().lower(): c for c in df.columns}
    if "period" in norm_cols and "rowlabel" in norm_cols:
        print("[DEBUG] Kasstroom: long-format detected (Period + RowLabel).")
        # Hernoem naar exacte kolomnamen die we verwachten
        col_map: dict[Hashable, str] = {}
        for name in ("Period", "PeriodOrder", "RowLabel", "RowOrder", "Aantal", "Kosten", "Waarde"):
            src = norm_cols.get(name.lower())
            if src is not None:
                col_map[src] = name
        df2 = df.rename(columns=col_map).copy()

        # Voeg ontbrekende kolommen toe als None, zodat kolomset compleet is
        for name in ("PeriodOrder", "RowOrder", "Aantal", "Kosten", "Waarde"):
            if name not in df2.columns:
                df2[name] = None

        out = df2[["Period", "PeriodOrder", "RowLabel", "RowOrder", "Aantal", "Kosten", "Waarde"]]

        # PeriodOrder herberekenen indien leeg
        ym_pattern = re.compile(r"^(\d{4})-(\d{2})$")
        if out["PeriodOrder"].isna().all():
            period_orders: list[int] = []
            for s in out["Period"].astype(str).str.strip():
                if not s:
                    period_orders.append(999998)
                    continue
                if s.lower() == "totaal":
                    period_orders.append(999999)
                    continue
                m = ym_pattern.match(s)
                if m:
                    y, mo = int(m.group(1)), int(m.group(2))
                    period_orders.append(y * 100 + mo)
                else:
                    period_orders.append(999998)
            out["PeriodOrder"] = period_orders

        # RowOrder invullen indien leeg: behoud invoervolgorde
        if out["RowOrder"].isna().all():
            out["RowOrder"] = pd.Series(range(1, len(out) + 1), index=out.index)

        # Numerieke kolommen naar Int64
        out["PeriodOrder"] = pd.to_numeric(out["PeriodOrder"], errors="coerce")
        out["RowOrder"] = pd.to_numeric(out["RowOrder"], errors="coerce")
        for col in ("Aantal", "Kosten", "Waarde"):
            s_num = pd.to_numeric(out[col], errors="coerce")
            out[col] = pd.Series(s_num, index=out.index, dtype="Int64")
        out["PeriodOrder"] = pd.Series(out["PeriodOrder"], index=out.index, dtype="Int64")
        out["RowOrder"] = pd.Series(out["RowOrder"], index=out.index, dtype="Int64")
        print(f"[DEBUG] Kasstroom long-format: returning {len(out)} rows.")
        return out

    # 2) Oud formaat: brede tabel met periodes als kolommen
    print("[DEBUG] Kasstroom: wide-format (first col = RowLabel, rest = periods).")
    if len(df.columns) < 2:
        return pd.DataFrame()
    # Eerste kolom = RowLabel
    col0 = df.columns[0]
    df = df.rename(columns={col0: "RowLabel"})
    periods = [c for c in df.columns if c != "RowLabel"]
    if not periods:
        return pd.DataFrame()

    ym_pattern = re.compile(r"^(\d{4})-(\d{2})$")
    count_cost_pattern = re.compile(r"^\s*(\d+)\s*\|\s*€\s*([\d.\s]+)\s*$")

    period_order_map: dict[str, int] = {}
    for p in periods:
        s = str(p).strip()
        if not s:
            continue
        if s.lower() == "totaal":
            period_order_map[s] = 999999
        else:
            m = ym_pattern.match(s)
            if m:
                y, mo = int(m.group(1)), int(m.group(2))
                period_order_map[s] = y * 100 + mo
            else:
                period_order_map[s] = 999998

    row_order_offset = 500
    rows_out: list[dict[str, Any]] = []
    for i, row in df.iterrows():
        row_label = str(row["RowLabel"]).strip() if pd.notna(row.get("RowLabel")) else ""
        if not row_label or row_label in (" ", "  ", "   "):
            continue
        row_order = row_order_offset + i
        for period in periods:
            period_s = str(period).strip()
            period_order = period_order_map.get(period_s, 999998)
            val = row.get(period)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue
            rec: dict[str, Any] = {
                "Period": period_s,
                "PeriodOrder": period_order,
                "RowLabel": row_label,
                "RowOrder": row_order_offset + i,
                "Aantal": None,
                "Kosten": None,
                "Waarde": None,
            }
            if isinstance(val, (int, float)):
                rec["Waarde"] = int(round(float(val)))
                rows_out.append(rec)
                continue
            s = str(val).strip()
            m = count_cost_pattern.match(s)
            if m:
                rec["Aantal"] = int(m.group(1))
                cost_str = m.group(2).replace(".", "").replace(" ", "")
                try:
                    rec["Kosten"] = int(cost_str)
                except ValueError:
                    rec["Kosten"] = 0
                rows_out.append(rec)
                continue
            try:
                num = float(str(val).replace(".", "").replace(",", ".").replace(" ", ""))
                rec["Waarde"] = int(round(num))
                rows_out.append(rec)
            except (ValueError, TypeError):
                continue

    if not rows_out:
        print(f"[DEBUG] Kasstroom wide-format: no data rows (row_label or period values missing).")
        return pd.DataFrame()
    out = pd.DataFrame(rows_out)
    out = out.drop_duplicates(subset=["Period", "RowLabel"], keep="first")
    out["PeriodOrder"] = pd.to_numeric(out["PeriodOrder"], errors="coerce")
    out["RowOrder"] = pd.to_numeric(out["RowOrder"], errors="coerce")
    for col in ("Aantal", "Kosten", "Waarde"):
        s_num = pd.to_numeric(out[col], errors="coerce")
        out[col] = pd.Series(s_num, index=out.index, dtype="Int64")
    out["PeriodOrder"] = pd.Series(out["PeriodOrder"], index=out.index, dtype="Int64")
    out["RowOrder"] = pd.Series(out["RowOrder"], index=out.index, dtype="Int64")
    return out


def overview_to_powerbi_long(
    overview_table: pd.DataFrame,
    include_reparatie_extras: bool = True,
) -> pd.DataFrame:
    """
    Zet het overzicht om naar Power BI vriendelijk formaat:
    één rij per Periode + RowLabel, met aparte numerieke kolommen.

    Kolommen: Period, PeriodOrder, RowLabel, RowOrder, Aantal, Kosten, Waarde.
    - Cellen met "n  |  € x" worden opgesplitst naar Aantal en Kosten (zelfde rij).
    - Rijtypes worden naar Aantal/Kosten/Waarde gemapt voor consistente datatypes.
    """
    # Rijen die alleen kosten zijn (geen aantal)
    cost_only_rows = {
        "Kosten gefactureerde inkooporders",
        "Kosten inkooporders uit 2025",
        "Prognose kosten 2026",
        "Bijgestelde prognose kosten 2026",
        "Werkelijk kosten 2026",
        "Verschil kosten (werkelijk - prognose 2026)",
    }
    # Rijen die alleen aantallen zijn (geen kosten)
    count_only_rows = {
        "Opdrachten Tobias365 2026",
        "Gefactureerde inkooporders (grootboek)",
        "Gegeven én gefactureerd deze maand",
        "Gegeven in andere maanden",
        "Orders 2025 (totaal)",
        "Prognose orders 2026",
        "Afwijking t.o.v. prognose 2026",
    }
    # Patroon voor "n  |  € x" (n geheel getal, x met punt als duizendtalscheidingsteken)
    count_cost_pattern = re.compile(r"^\s*(\d+)\s*\|\s*€\s*([\d.\s]+)\s*$")

    # Sorteringskolom voor Power BI: behoud de volgorde uit het overzicht (niet alfabetisch).
    row_order_map: dict[str, int] = {}
    for lbl in overview_table.index:
        s_lbl = str(lbl).strip()
        if not s_lbl or s_lbl in (" ", "  ", "   ", "    ", "     "):
            continue
        if s_lbl not in row_order_map:
            row_order_map[s_lbl] = len(row_order_map) + 1

    # Sorteringskolom voor Period: YYYY-MM chronologisch, "Totaal" onderaan.
    period_order_map: dict[str, int] = {}
    ym_pattern = re.compile(r"^(\d{4})-(\d{2})$")
    for p in overview_table.columns:
        s_p = str(p).strip()
        if not s_p:
            continue
        if s_p.lower() == "totaal":
            period_order_map[s_p] = 999999
            continue
        m = ym_pattern.match(s_p)
        if m:
            y = int(m.group(1))
            mo = int(m.group(2))
            period_order_map[s_p] = y * 100 + mo  # sorteert als 202601, 202602, ...
        else:
            period_order_map[s_p] = 999998

    rows_out: list[dict[str, Any]] = []

    # Volledige maanden voor 2026 (lopende/toekomstige maanden niet tonen voor sommige rijen)
    today = date.today()
    full_months_2026 = {
        m
        for m in range(1, 13)
        if (2026 < today.year) or (2026 == today.year and m < today.month)
    }
    ym_pattern = re.compile(r"^(\d{4})-(\d{2})$")
    _deferred_totals: dict[str, dict[str, Any]] = {}
    _actual_orders_label = "Opdrachten Tobias365 2026"

    for row_label in overview_table.index:
        s_label = str(row_label).strip()
        if not s_label or s_label in (" ", "  ", "   ", "    ", "     "):
            continue
        # 'Prognose kosten 2026' is conceptueel dubbel met 'bedrag begroot per maand 2026';
        # laat deze rij daarom niet terugkomen in overzicht_PowerBI.
        if s_label == "Prognose kosten 2026":
            continue
        row_order = row_order_map.get(s_label, 9999)
        for period in overview_table.columns:
            period_s = str(period).strip()
            period_order = period_order_map.get(period_s, 999998)
            val = overview_table.loc[row_label, period]
            # Bij dubbele index (zelfde label twee keer in overzicht) geeft .loc een Series; neem eerste waarde
            if isinstance(val, pd.Series):
                val = val.iloc[0]
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue

            # Voor 'Opdrachten Tobias365 2026' alleen volledige maanden exporteren (incl. Totaal herberekenen)
            if s_label == _actual_orders_label:
                if period_s.lower() == "totaal":
                    # Total later opbouwen uit de geëxporteerde volledige maanden
                    _deferred_totals[s_label] = {
                        "Period": "Totaal",
                        "PeriodOrder": period_order_map.get("Totaal", 999999),
                        "RowLabel": s_label,
                        "RowOrder": row_order,
                        "Aantal": 0,
                        "Kosten": None,
                        "Waarde": None,
                    }
                    continue
                m_ym = ym_pattern.match(period_s)
                if m_ym:
                    y = int(m_ym.group(1))
                    mo = int(m_ym.group(2))
                    if y == 2026 and mo not in full_months_2026:
                        continue

            rec: dict[str, Any] = {
                "Period": period_s,
                "PeriodOrder": period_order,
                "RowLabel": s_label,
                "RowOrder": row_order,
                "Aantal": None,
                "Kosten": None,
                "Waarde": None,
            }
            if isinstance(val, (int, float)):
                num = float(val)
                if row_label in cost_only_rows:
                    rec["Kosten"] = int(round(num))
                elif row_label in count_only_rows:
                    rec["Aantal"] = int(round(num))
                else:
                    rec["Waarde"] = num
                rows_out.append(rec)
                continue

            s = str(val).strip()
            m = count_cost_pattern.match(s)
            if m:
                n_val = int(m.group(1))
                cost_str = m.group(2).replace(".", "").replace(" ", "")
                try:
                    cost_val = int(cost_str)
                except ValueError:
                    cost_val = 0
                rec["Aantal"] = n_val
                rec["Kosten"] = cost_val
                rows_out.append(rec)
                continue
            try:
                num = float(str(val).replace(".", "").replace(",", ".").replace(" ", ""))
            except (ValueError, TypeError):
                continue
            if row_label in cost_only_rows:
                rec["Kosten"] = int(round(num))
            elif row_label in count_only_rows:
                rec["Aantal"] = int(round(num))
            else:
                rec["Waarde"] = num
            rows_out.append(rec)

    out = pd.DataFrame(rows_out)
    if out.empty:
        return out

    # Voeg deferred total(s) toe (nu dat we alleen volledige maanden hebben geëxporteerd)
    if _actual_orders_label in _deferred_totals:
        base = _deferred_totals[_actual_orders_label]
        total_n = 0
        mask = (out["RowLabel"] == _actual_orders_label) & (out["Period"] != "Totaal")
        if "Aantal" in out.columns and mask.any():
            total_n = int(pd.to_numeric(out.loc[mask, "Aantal"], errors="coerce").fillna(0).sum())
        base["Aantal"] = total_n
        out = pd.concat([out, pd.DataFrame([base])], ignore_index=True)

    # Bij dubbele index/duplicaatlabels in het overzicht kan (Period, RowLabel) dubbel voorkomen
    out = out.drop_duplicates(subset=["Period", "RowLabel"], keep="first")

    # Reparatie-specifieke extra records (begroting/baselines).
    if include_reparatie_extras:
        prognose_2026 = {
            1: 363,
            2: 173,
            3: 262,
            4: 289,
            5: 220,
            6: 179,
            7: 215,
            8: 153,
            9: 203,
            10: 222,
            11: 246,
            12: 223,
        }
        cost_per_order_prognose_2026: dict[int, float] = {
            1: 188.0224,
            2: 506.8253,
            3: 469.7504,
            4: 736.0586,
            5: 693.4987,
            6: 458.9057,
            7: 498.6065,
            8: 538.8768,
            9: 489.0813,
            10: 264.4456,
            11: 207.4239,
            12: 62.16612,
        }
        months = list(range(1, 13))
        prognose_kosten_2026_vals = [
            prognose_2026.get(m, 0) * cost_per_order_prognose_2026.get(m, 0.0)
            for m in months
        ]
        total_prognose_kosten_2026 = sum(prognose_kosten_2026_vals)
    else:
        total_prognose_kosten_2026 = 0.0

    if include_reparatie_extras and total_prognose_kosten_2026:
        label_pct = "Percentage verdeling per maand begroting 2026"
        label_amount = "bedrag begroot per maand 2026"
        label_baseline = "Gem. begrote kosten p/o 2026 (totaal)"
        label_norm_orders = "Norm prognose inkooporders 2026"

        # Zorg dat "bedrag begroot per maand 2026" altijd bovenaan kan worden gesorteerd in Power BI.
        row_order_amount = 1
        row_order_pct = 2
        row_order_baseline = 3
        row_order_norm_orders = 4

        extra_rows_pct: list[dict[str, Any]] = []
        extra_rows_amount: list[dict[str, Any]] = []
        extra_rows_baseline: list[dict[str, Any]] = []
        extra_rows_norm_orders: list[dict[str, Any]] = []

        totaal_bedrag_begroot_2026 = 2_169_293
        totaal_prognose_orders_2026 = sum(prognose_2026.values())
        avg_begroot_per_order_2026 = (
            totaal_bedrag_begroot_2026 / totaal_prognose_orders_2026
            if totaal_prognose_orders_2026
            else 0.0
        )

        # Alleen volledige maanden: voor 2026 betekent dit maanden < huidige maand (als we in 2026 zitten)
        today = date.today()
        full_months_2026 = {
            m
            for m in months
            if (2026 < today.year) or (2026 == today.year and m < today.month)
        }

        for i, m in enumerate(months):
            period = f"2026-{m:02d}"
            # Alleen rijen toevoegen voor periodes die ook in het overzicht bestaan
            if period not in period_order_map:
                continue
            fraction = prognose_kosten_2026_vals[i] / total_prognose_kosten_2026
            period_order = period_order_map.get(period, 202600 + m)

            # Percentage-rij
            extra_rows_pct.append(
                {
                    "Period": period,
                    "PeriodOrder": period_order,
                    "RowLabel": label_pct,
                    "RowOrder": row_order_pct,
                    "Aantal": None,
                    "Kosten": None,
                    "Waarde": fraction,
                }
            )

            # Bedrag begroot per maand op basis van percentage * totaal begroot 2026
            extra_rows_amount.append(
                {
                    "Period": period,
                    "PeriodOrder": period_order,
                    "RowLabel": label_amount,
                    "RowOrder": row_order_amount,
                    "Aantal": None,
                    "Kosten": int(round(fraction * totaal_bedrag_begroot_2026)),
                    "Waarde": None,
                }
            )

            # Baseline: zelfde gemiddelde begrote kosten p/o 2026 voor elke maand
            extra_rows_baseline.append(
                {
                    "Period": period,
                    "PeriodOrder": period_order,
                    "RowLabel": label_baseline,
                    "RowOrder": row_order_baseline,
                    "Aantal": None,
                    "Kosten": None,
                    "Waarde": avg_begroot_per_order_2026,
                }
            )

            # Norm/baseline: prognose aantal inkooporders 2026 per maand (alleen volledige maanden)
            extra_rows_norm_orders.append(
                {
                    "Period": period,
                    "PeriodOrder": period_order,
                    "RowLabel": label_norm_orders,
                    "RowOrder": row_order_norm_orders,
                    "Aantal": int(prognose_2026.get(m, 0)) if m in full_months_2026 else None,
                    "Kosten": None,
                    "Waarde": None,
                }
            )

        # Totaalrijen
        if "Totaal" in period_order_map:
            extra_rows_pct.append(
                {
                    "Period": "Totaal",
                    "PeriodOrder": period_order_map["Totaal"],
                    "RowLabel": label_pct,
                    "RowOrder": row_order_pct,
                    "Aantal": None,
                    "Kosten": None,
                    "Waarde": 1.0,
                }
            )
            extra_rows_amount.append(
                {
                    "Period": "Totaal",
                    "PeriodOrder": period_order_map["Totaal"],
                    "RowLabel": label_amount,
                    "RowOrder": row_order_amount,
                    "Aantal": None,
                    "Kosten": int(totaal_bedrag_begroot_2026),
                    "Waarde": None,
                }
            )
            extra_rows_baseline.append(
                {
                    "Period": "Totaal",
                    "PeriodOrder": period_order_map["Totaal"],
                    "RowLabel": label_baseline,
                    "RowOrder": row_order_baseline,
                    "Aantal": None,
                    "Kosten": None,
                    "Waarde": avg_begroot_per_order_2026,
                }
            )
            extra_rows_norm_orders.append(
                {
                    "Period": "Totaal",
                    "PeriodOrder": period_order_map["Totaal"],
                    "RowLabel": label_norm_orders,
                    "RowOrder": row_order_norm_orders,
                    "Aantal": int(sum(prognose_2026.get(m, 0) for m in full_months_2026))
                    if full_months_2026
                    else None,
                    "Kosten": None,
                    "Waarde": None,
                }
            )

        if extra_rows_pct:
            extra_df_pct = pd.DataFrame(extra_rows_pct)
            out = pd.concat([out, extra_df_pct], ignore_index=True)
        if extra_rows_amount:
            extra_df_amount = pd.DataFrame(extra_rows_amount)
            out = pd.concat([out, extra_df_amount], ignore_index=True)
        if extra_rows_baseline:
            extra_df_baseline = pd.DataFrame(extra_rows_baseline)
            out = pd.concat([out, extra_df_baseline], ignore_index=True)
        if extra_rows_norm_orders:
            extra_df_norm_orders = pd.DataFrame(extra_rows_norm_orders)
            out = pd.concat([out, extra_df_norm_orders], ignore_index=True)

    # Forceer numerieke types zodat Power BI niet als tekst inleest
    out["PeriodOrder"] = pd.to_numeric(out["PeriodOrder"], errors="coerce")
    out["RowOrder"] = pd.to_numeric(out["RowOrder"], errors="coerce")
    # Aantal/Kosten zijn integers; Waarde kan decimaal zijn (percentages, gemiddelden).
    for col in ("Aantal", "Kosten"):
        s_num = pd.to_numeric(out[col], errors="coerce")
        out[col] = pd.Series(s_num, index=out.index, dtype="Int64")
    out["Waarde"] = pd.to_numeric(out["Waarde"], errors="coerce")
    out["PeriodOrder"] = pd.Series(out["PeriodOrder"], index=out.index, dtype="Int64")
    out["RowOrder"] = pd.Series(out["RowOrder"], index=out.index, dtype="Int64")
    return out


def append_planmatig_project_id_rows(
    powerbi_df: pd.DataFrame,
    df_planmatig_merged: pd.DataFrame,
    focus_year: int,
) -> pd.DataFrame:
    """
    Voeg planmatig-rijen per Project-ID toe aan een Power BI long tabel.
    De standaard-overzichtrijen krijgen Project-ID = None.
    """
    if powerbi_df is None or powerbi_df.empty:
        return powerbi_df

    out = powerbi_df.copy()
    if "Project-ID" not in out.columns:
        out["Project-ID"] = None

    needed_cols = {"begindatum", "inkooporder_nr", "totale_kosten_incl_btw", "Project-ID"}
    if df_planmatig_merged is None or not needed_cols.issubset(df_planmatig_merged.columns):
        return out

    d = df_planmatig_merged.copy()
    d = d.dropna(subset=["begindatum"])
    d["Project-ID"] = d["Project-ID"].astype(str).str.strip()
    d = d.loc[d["Project-ID"].ne("")]
    d = d.loc[d["begindatum"].dt.year == focus_year]
    if d.empty:
        return out

    d["jaar_begindatum"] = d["begindatum"].dt.year
    d["maand_begindatum"] = d["begindatum"].dt.month
    grouped = (
        d.groupby(["jaar_begindatum", "maand_begindatum", "Project-ID"], as_index=False)
        .agg(
            Aantal=("inkooporder_nr", "nunique"),
            Kosten=("totale_kosten_incl_btw", "sum"),
        )
    )

    next_row_order = (
        int(pd.to_numeric(out["RowOrder"], errors="coerce").max()) + 1
        if not out.empty else 1
    )
    row_label = "Planmatig - inkooporders per Project-ID"
    rows: list[dict[str, Any]] = []
    for _, r in grouped.iterrows():
        y = int(r["jaar_begindatum"])
        m = int(r["maand_begindatum"])
        rows.append(
            {
                "Period": f"{y}-{m:02d}",
                "PeriodOrder": y * 100 + m,
                "RowLabel": row_label,
                "RowOrder": next_row_order,
                "Aantal": int(r["Aantal"]),
                "Kosten": int(round(float(r["Kosten"]))),
                "Waarde": None,
                "Project-ID": str(r["Project-ID"]),
            }
        )

    # Ook totalen per Project-ID toevoegen zodat kaarten/samenvattingen eenvoudig zijn.
    totals = (
        d.groupby("Project-ID", as_index=False)
        .agg(Aantal=("inkooporder_nr", "nunique"), Kosten=("totale_kosten_incl_btw", "sum"))
    )
    for _, r in totals.iterrows():
        rows.append(
            {
                "Period": "Totaal",
                "PeriodOrder": 999999,
                "RowLabel": row_label,
                "RowOrder": next_row_order,
                "Aantal": int(r["Aantal"]),
                "Kosten": int(round(float(r["Kosten"]))),
                "Waarde": None,
                "Project-ID": str(r["Project-ID"]),
            }
        )

    if not rows:
        return out

    extra_df = pd.DataFrame(rows)
    # Align columns for concat
    for c in out.columns:
        if c not in extra_df.columns:
            extra_df[c] = None
    for c in extra_df.columns:
        if c not in out.columns:
            out[c] = None
    out = pd.concat([out, extra_df[out.columns]], ignore_index=True)
    return out


def _planmatig_sheet_name(base: str) -> str:
    name = f"{base}_planmatig"
    return name[:31]


def _trim_planmatig_overview_table(
    overview_table: pd.DataFrame,
    preferred_rows: tuple[str, ...] | list[str],
) -> pd.DataFrame:
    """
    Planmatig gebruikt een compacte rijset (niet alle Reparatie-specifieke labels).
    """
    if overview_table is None or overview_table.empty:
        return overview_table
    rows = [r for r in preferred_rows if r in overview_table.index]
    if not rows:
        return overview_table
    return overview_table.loc[rows].copy()


def write_report(
    df: pd.DataFrame,
    monthly_summaries: dict[str, pd.DataFrame],
    overview_table: pd.DataFrame,
    df_erp: pd.DataFrame,
    cfg: Config,
    df_planmatig: Optional[pd.DataFrame] = None,
    monthly_summaries_planmatig: Optional[dict[str, pd.DataFrame]] = None,
    overview_table_planmatig: Optional[pd.DataFrame] = None,
) -> Path:
    output_path = cfg.base_dir / cfg.output_rel_path
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Schrijf meerdere tabbladen zodat je in Excel makkelijk grafieken kunt maken
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="per_inkooporder", index=False)
        for sheet_name, summary_df in monthly_summaries.items():
            summary_df.to_excel(writer, sheet_name=sheet_name, index=False)
        if overview_table is not None and not overview_table.empty:
            sheet_name = f"overzicht_{cfg.overview_year}"
            overview_table.to_excel(writer, sheet_name=sheet_name, index=True)
            # Power BI: één rij per Period+RowLabel met numerieke kolommen (Aantal/Kosten/Waarde)
            # Eerst overview-data schrijven; daarna voegen we extra rijen toe (Credadmin + kasstroom).
            try:
                powerbi_df = overview_to_powerbi_long(overview_table)
                print(
                    f"[DEBUG] overzicht_PowerBI from overview: {len(powerbi_df)} rows, columns: {list(powerbi_df.columns)}"
                )

                # Extra rij voor: aantal inkooporders (begindatum) per maand voor Medewerker = Credadmin
                try:
                    if {"begindatum", "Medewerker", "inkooporder_nr"}.issubset(df_erp.columns):
                        dfc = df_erp.copy()
                        dfc["Medewerker"] = dfc["Medewerker"].astype(str).str.strip()
                        cred_mask = dfc["Medewerker"].str.lower() == "credadmin"
                        dfc = dfc.loc[cred_mask].dropna(subset=["begindatum"])
                        if not dfc.empty:
                            dfc["jaar_begindatum"] = dfc["begindatum"].dt.year
                            dfc["maand_begindatum"] = dfc["begindatum"].dt.month
                            focus_year = cfg.overview_year
                            dfc = dfc.loc[dfc["jaar_begindatum"] == focus_year]
                            if not dfc.empty:
                                grp = (
                                    dfc.groupby(["jaar_begindatum", "maand_begindatum"])[
                                        "inkooporder_nr"
                                    ]
                                    .nunique()
                                    .reset_index(name="n_orders")
                                )
                                label = "Aantal inkooporders Credadmin"
                                next_row_order = (
                                    int(powerbi_df["RowOrder"].max()) + 1
                                    if not powerbi_df.empty
                                    else 1
                                )
                                extra_rows: list[dict[str, Any]] = []
                                ym_pattern = re.compile(r"^(\d{4})-(\d{2})$")
                                period_cols = [
                                    str(c).strip()
                                    for c in overview_table.columns
                                    if isinstance(c, str) and ym_pattern.match(str(c).strip())
                                ]
                                for _, r in grp.iterrows():
                                    y = int(r["jaar_begindatum"])
                                    m = int(r["maand_begindatum"])
                                    period = f"{y}-{m:02d}"
                                    if period not in period_cols:
                                        continue
                                    period_order = y * 100 + m
                                    extra_rows.append(
                                        {
                                            "Period": period,
                                            "PeriodOrder": period_order,
                                            "RowLabel": label,
                                            "RowOrder": next_row_order,
                                            "Aantal": int(r["n_orders"]),
                                            "Kosten": None,
                                            "Waarde": None,
                                        }
                                    )
                                # Totaal over het jaar, indien er minimaal één maand is
                                if extra_rows and "Totaal" in overview_table.columns:
                                    total_n = sum(
                                        int(er.get("Aantal") or 0) for er in extra_rows
                                    )
                                    extra_rows.append(
                                        {
                                            "Period": "Totaal",
                                            "PeriodOrder": 999999,
                                            "RowLabel": label,
                                            "RowOrder": next_row_order,
                                            "Aantal": int(total_n),
                                            "Kosten": None,
                                            "Waarde": None,
                                        }
                                    )
                                if extra_rows:
                                    extra_df = pd.DataFrame(extra_rows)
                                    powerbi_df = pd.concat(
                                        [powerbi_df, extra_df], ignore_index=True
                                    )
                                    print(
                                        f"[DEBUG] Added {len(extra_rows)} rows for 'Aantal inkooporders Credadmin' to overzicht_PowerBI."
                                    )
                except Exception as e_cred:
                    print(f"[DEBUG] Failed to add Credadmin rows: {e_cred}")

                if not powerbi_df.empty:
                    powerbi_df.to_excel(
                        writer,
                        sheet_name="overzicht_PowerBI",
                        index=False,
                    )
            except Exception as e:
                print(f"[DEBUG] overzicht_PowerBI write failed: {e}")
                import traceback
                traceback.print_exc()
            # Kostenrij als valuta formatteren (Excel: getal, geen tekst)
            cost_rows_eur = (
                "Kosten gefactureerde inkooporders",
                "Kosten inkooporders uit 2025",
                "Prognose kosten 2026",
                "Bijgestelde prognose kosten 2026",
                "Werkelijk kosten 2026",
                "Verschil kosten (werkelijk - prognose 2026)",
            )
            ws = writer.sheets[sheet_name]
            for cost_label in cost_rows_eur:
                if cost_label not in overview_table.index:
                    continue
                loc = overview_table.index.get_loc(cost_label)
                if isinstance(loc, slice):
                    row_indices = range(len(overview_table))[loc]
                elif isinstance(loc, (int, np.integer)):
                    row_indices = [int(loc)]
                else:
                    row_indices = np.atleast_1d(loc).tolist()
                for ri in row_indices:
                    row_idx = int(ri) + 2
                    for col_idx in range(2, overview_table.shape[1] + 2):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        if isinstance(cell.value, (int, float)) and (
                            cell.value != "" and cell.value is not None
                        ):
                            try:
                                if pd.notna(cell.value):
                                    cell.value = int(round(float(cell.value), 0))
                                    cell.number_format = "€ 0"
                            except Exception:
                                pass
            # Gemiddelde-kostenrijen als geheel getal
            avg_rows = (
                "Gem. kosten per opdracht (uit 2025)",
                "Prognose gem. kosten p/o 2026",
                "Werkelijk gem. kosten p/o 2026",
                "Verschil prog - werk. gem. kosten p/o 2026",
                "Verschil gem. kosten (werkelijk - prognose 2026)",
            )
            for avg_label in avg_rows:
                if avg_label not in overview_table.index:
                    continue
                loc = overview_table.index.get_loc(avg_label)
                if isinstance(loc, slice):
                    row_indices = range(len(overview_table))[loc]
                elif isinstance(loc, (int, np.integer)):
                    row_indices = [int(loc)]
                else:
                    row_indices = np.atleast_1d(loc).tolist()
                for ri in row_indices:
                    row_idx = int(ri) + 2
                    for col_idx in range(2, overview_table.shape[1] + 2):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        if isinstance(cell.value, (int, float)) and (
                            cell.value != "" and cell.value is not None
                        ):
                            try:
                                if pd.notna(cell.value):
                                    cell.value = int(round(float(cell.value), 0))
                                    cell.number_format = "0"
                            except Exception:
                                pass
            _style_overview_sheet(ws, overview_table, cfg.base_dir)

        # -----------------------------
        # Planmatig tabs (apart)
        # -----------------------------
        if df_planmatig is not None and not df_planmatig.empty:
            df_planmatig.to_excel(
                writer,
                sheet_name=_planmatig_sheet_name("per_inkooporder"),
                index=False,
            )
            if monthly_summaries_planmatig:
                for base_name, summary_df in monthly_summaries_planmatig.items():
                    summary_df.to_excel(
                        writer,
                        sheet_name=_planmatig_sheet_name(base_name),
                        index=False,
                    )
            if overview_table_planmatig is not None and not overview_table_planmatig.empty:
                plan_overview_sheet = f"overzicht_planmatig_{cfg.overview_year}"[:31]
                overview_table_planmatig.to_excel(
                    writer,
                    sheet_name=plan_overview_sheet,
                    index=True,
                )
                try:
                    powerbi_plan_df = overview_to_powerbi_long(
                        overview_table_planmatig,
                        include_reparatie_extras=False,
                    )
                    # Project-ID als identifier toevoegen voor matching in Power BI.
                    powerbi_plan_df = append_planmatig_project_id_rows(
                        powerbi_plan_df,
                        df_planmatig,
                        cfg.overview_year,
                    )
                    if "Project-ID" not in powerbi_plan_df.columns:
                        powerbi_plan_df["Project-ID"] = None
                    if not powerbi_plan_df.empty:
                        cols = [
                            "Period", "PeriodOrder", "RowLabel", "RowOrder",
                            "Aantal", "Kosten", "Waarde", "Project-ID",
                        ]
                        for c in cols:
                            if c not in powerbi_plan_df.columns:
                                powerbi_plan_df[c] = None
                        powerbi_plan_df = powerbi_plan_df[cols]
                        powerbi_plan_df.to_excel(
                            writer,
                            sheet_name="overzicht_PowerBI_planmatig",
                            index=False,
                        )
                except Exception as e_plan:
                    print(f"[DEBUG] overzicht_PowerBI_planmatig write failed: {e_plan}")
                    import traceback
                    traceback.print_exc()

    # Copy-paste (last step): append kasstroom rows to overzicht_PowerBI after file is written
    if overview_table is not None and not overview_table.empty and cfg.kasstroom_rel_path is not None:
        kas_path = cfg.base_dir / cfg.kasstroom_rel_path
        print(f"[DEBUG] Kasstroom path: {kas_path}, exists: {kas_path.exists()}")
        if kas_path.exists():
            try:
                kas_df = kasstroom_sheet_to_powerbi_long(
                    kas_path,
                    sheet_index=cfg.kasstroom_sheet_index,
                    sheet_name=cfg.kasstroom_sheet_name,
                )
                print(f"[DEBUG] Kasstroom rows loaded: {len(kas_df)}")
                if kas_df.empty:
                    print("[DEBUG] Kasstroom DataFrame is empty, nothing to append.")
                else:
                    wb = load_workbook(output_path)
                    if "overzicht_PowerBI" not in wb.sheetnames:
                        print("[DEBUG] Sheet overzicht_PowerBI not found in output file, skip append.")
                    else:
                        ws = wb["overzicht_PowerBI"]
                        last_row = ws.max_row
                        cols = ["Period", "PeriodOrder", "RowLabel", "RowOrder", "Aantal", "Kosten", "Waarde"]
                        for col in cols:
                            if col not in kas_df.columns:
                                print(f"[DEBUG] Kasstroom missing column: {col}, columns: {list(kas_df.columns)}")
                                break
                        else:
                            appended = 0
                            for _, row in kas_df.iterrows():
                                last_row += 1
                                for c, col in enumerate(cols, 1):
                                    val = row.get(col)
                                    if pd.isna(val) or (isinstance(val, float) and pd.isna(val)):
                                        cell_val = ""
                                    else:
                                        try:
                                            v = float(val) if not isinstance(val, (int, float)) else val
                                            cell_val = int(v) if v == int(v) else v
                                        except (TypeError, ValueError):
                                            cell_val = val
                                    ws.cell(row=last_row, column=c, value=cell_val)
                                appended += 1
                            wb.save(output_path)
                            print(f"[DEBUG] Appended {appended} kasstroom rows to overzicht_PowerBI. Total data rows now: {last_row} (incl. header row 1).")
            except Exception as e:
                print(f"[DEBUG] Kasstroom append failed: {e}")
                import traceback
                traceback.print_exc()
        else:
            print(f"[DEBUG] Kasstroom file not found: {kas_path}")

    return output_path


def _make_year_month_label(year_col: str, month_col: str, df: pd.DataFrame) -> pd.Series:
    return (
        df[year_col].astype("Int64").astype(str)
        + "-"
        + df[month_col].astype("Int64").astype(str).str.zfill(2)
    )


def _overview_table_for_html(overview_table: pd.DataFrame) -> pd.DataFrame:
    """Format overview table for HTML: numbers as strings, cost rows as €, avg rows as whole numbers."""
    out = overview_table.copy()
    cost_rows_eur = (
        "Kosten gefactureerde inkooporders",
        "Kosten inkooporders uit 2025",
        "Prognose kosten 2026",
        "Bijgestelde prognose kosten 2026",
        "Werkelijk kosten 2026",
        "Verschil kosten (werkelijk - prognose 2026)",
    )
    avg_rows = (
        "Gem. kosten per opdracht (uit 2025)",
        "Prognose gem. kosten p/o 2026",
        "Werkelijk gem. kosten p/o 2026",
        "Verschil prog - werk. gem. kosten p/o 2026",
        "Verschil gem. kosten (werkelijk - prognose 2026)",
    )
    for lbl in out.index:
        for c in out.columns:
            val = out.at[lbl, c]
            if isinstance(val, (int, float)) and pd.notna(val):
                if lbl in cost_rows_eur:
                    s = f"{int(round(val)):,}".replace(",", ".")
                    out.at[lbl, c] = f"€ {s}"
                elif lbl in avg_rows:
                    s = f"{int(round(val)):,}".replace(",", ".")
                    out.at[lbl, c] = s
                else:
                    out.at[lbl, c] = str(int(val))
    return out


def _overview_table_html_with_sections(overview_display: pd.DataFrame) -> str:
    """Build overview table HTML met lichte sectie-achtergronden (zoals in screenshot)."""
    cols = list(overview_display.columns)
    parts: list[str] = []
    parts.append("<table class='overview-table'>")
    parts.append("<thead><tr>")
    parts.append("<th></th>")
    for c in cols:
        parts.append(f"<th>{_escape_html(str(c))}</th>")
    parts.append("</tr></thead><tbody>")
    for idx, label in enumerate(overview_display.index):
        row_label = str(label).strip()
        # Secties: duidelijke blokken met rand bovenaan
        #  0-4   : basis
        #  5-12  : Herkomst / inkooporders naar maand
        #  13-16 : Historisch / 2025 referentie
        #  17-22 : Prognose
        if 5 <= idx <= 12:
            row_class = "sec-flow"
            if idx == 5:
                row_class += " sec-flow-start"
        elif 13 <= idx <= 16:
            row_class = "sec-hist"
            if idx == 13:
                row_class += " sec-hist-start"
        elif 17 <= idx <= 22:
            row_class = "sec-prog"
            if idx == 17:
                row_class += " sec-prog-start"
        else:
            row_class = ""
        class_attr = f" class='{row_class}'" if row_class else ""
        parts.append(f"<tr{class_attr}>")
        parts.append(f"<td>{_escape_html(row_label)}</td>")
        row = overview_display.iloc[idx]
        for c in cols:
            val = row[c]
            parts.append(f"<td>{_escape_html(str(val))}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table>")
    return "\n".join(parts)


def _escape_html(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def write_html_dashboard(
    df: pd.DataFrame,
    monthly_summaries: dict[str, pd.DataFrame],
    overview_table: pd.DataFrame,
    cfg: Config,
) -> Path:
    html_path = cfg.base_dir / cfg.output_html_rel_path
    html_path.parent.mkdir(parents=True, exist_ok=True)

    parts: list[str] = []
    parts.append("<!DOCTYPE html>")
    parts.append("<html lang='nl'>")
    parts.append("<head>")
    parts.append("<meta charset='utf-8'/>")
    parts.append("<meta name='viewport' content='width=device-width, initial-scale=1'/>")
    parts.append("<title>Inkooporders onderhoud - rapport</title>")
    parts.append("<style>")
    parts.append(":root{--bg-page:#f0f2f5;--bg-card:#fff;--accent:#1e5f8a;--accent-light:#2d7ab5;--header-bg:#1e5f8a;--header-fg:#fff;--row-label-bg:#f8f9fa;--border:#dee2e6;--text:#212529;--totaal-bg:#e8f4fc;--striped:#f8fafc;--font-sans:'Segoe UI',system-ui,sans-serif;--radius:8px;--shadow:0 2px 8px rgba(0,0,0,.06);}")
    parts.append("*{box-sizing:border-box;} body{font-family:var(--font-sans);background:var(--bg-page);color:var(--text);line-height:1.5;margin:0;padding:2rem 1rem 3rem;} .dashboard-container{max-width:1200px;margin:0 auto;} h1{font-size:1.75rem;font-weight:700;color:var(--accent);margin:0 0 .5rem;} h2{font-size:1.25rem;font-weight:600;margin:2.5rem 0 1rem;padding-bottom:.35rem;border-bottom:2px solid var(--accent);} h2:first-of-type{margin-top:1.5rem;} hr{border:none;border-top:1px solid var(--border);margin:2rem 0;} .table-wrapper{overflow-x:auto;margin:1rem 0 2rem;border-radius:var(--radius);box-shadow:var(--shadow);background:var(--bg-card);} table.overview-table{width:100%;border-collapse:collapse;font-size:.9rem;min-width:520px;} table.overview-table th,table.overview-table td{padding:.6rem .85rem;text-align:right;border-bottom:1px solid var(--border);} table.overview-table th:first-child,table.overview-table td:first-child{text-align:left;font-weight:600;background:var(--row-label-bg);position:sticky;left:0;z-index:1;min-width:280px;} table.overview-table thead th{background:var(--header-bg);color:var(--header-fg);font-weight:600;} table.overview-table thead th:first-child{border-radius:var(--radius) 0 0 0;} table.overview-table tbody tr:hover{background:var(--striped);} table.overview-table tbody tr:hover td:first-child{background:#eef1f4;} table.overview-table tbody tr:nth-child(even) td{background:rgba(248,250,252,.6);} table.overview-table tbody tr:nth-child(even) td:first-child{background:#eef1f4;} table.overview-table td:last-child{background:var(--totaal-bg);font-weight:600;} table.overview-table tbody tr:nth-child(even) td:last-child{background:#dceef9;} table.overview-table thead th:last-child{background:var(--accent-light);border-radius:0 var(--radius) 0 0;} table.overview-table tbody tr:last-child td:first-child{border-radius:0 0 0 var(--radius);} table.overview-table tbody tr:last-child td:last-child{border-radius:0 0 var(--radius) 0;} table.overview-table tbody tr.sec-flow td{background:#e2e8f0;} table.overview-table tbody tr.sec-flow td:first-child{background:#d4dce8;} table.overview-table tbody tr.sec-flow-start td{border-top:3px solid #1e5f8a;} table.overview-table tbody tr.sec-hist td{background:#e0e0e0;} table.overview-table tbody tr.sec-hist td:first-child{background:#d0d0d0;} table.overview-table tbody tr.sec-hist-start td{border-top:3px solid #546e7a;} table.overview-table tbody tr.sec-prog td{background:#bbdefb;} table.overview-table tbody tr.sec-prog td:first-child{background:#90caf9;} table.overview-table tbody tr.sec-prog-start td{border-top:3px solid #1565c0;} .section-overview{margin-bottom:2rem;} .plotly-graph-div{margin:1rem 0;border-radius:var(--radius);}")
    parts.append("</style>")
    parts.append("</head>")
    parts.append("<body>")
    parts.append("<div class='dashboard-container'>")
    parts.append("<h1>Inkooporders onderhoud – maandrapport</h1>")
    if overview_table is not None and not overview_table.empty:
        parts.append(f"<section class='section-overview'><h2 id='overzicht'>Samenvattende tabel voor {cfg.overview_year}</h2>")
        overview_display = _overview_table_for_html(overview_table)
        parts.append("<div class='table-wrapper'>")
        parts.append(_overview_table_html_with_sections(overview_display))
        parts.append("</div></section>")
        parts.append("<hr/>")

    # 1) Grootboek per maand (datum)
    per_maand_datum = monthly_summaries.get("per_maand_datum")
    if per_maand_datum is not None and not per_maand_datum.empty:
        df_m = per_maand_datum.copy()
        df_m["jaar_maand"] = _make_year_month_label("jaar_datum", "maand_datum", df_m)

        fig1 = px.bar(
            df_m,
            x="jaar_maand",
            y="aantal_inkooporders_grootboek",
            title="Aantal inkooporders per maand (grootboek datum)",
            labels={"jaar_maand": "Jaar-maand", "aantal_inkooporders_grootboek": "Aantal inkooporders"},
        )
        fig2 = px.bar(
            df_m,
            x="jaar_maand",
            y="totale_kosten_incl_btw_grootboek",
            title="Totale kosten incl. BTW per maand (grootboek datum)",
            labels={
                "jaar_maand": "Jaar-maand",
                "totale_kosten_incl_btw_grootboek": "Kosten incl. BTW",
            },
        )

        parts.append("<h2>Per maand volgens grootboek (datum)</h2>")
        parts.append(fig1.to_html(full_html=False, include_plotlyjs="cdn"))
        parts.append(fig2.to_html(full_html=False, include_plotlyjs=False))

    # 2) ERP per maand (begindatum)
    per_maand_begindatum = monthly_summaries.get("per_maand_begindatum")
    if per_maand_begindatum is not None and not per_maand_begindatum.empty:
        df_b = per_maand_begindatum.copy()
        df_b["jaar_maand"] = _make_year_month_label("jaar_begindatum", "maand_begindatum", df_b)

        fig3 = px.bar(
            df_b,
            x="jaar_maand",
            y="aantal_inkooporders_erp",
            title="Aantal inkooporders per maand (ERP begindatum)",
            labels={"jaar_maand": "Jaar-maand", "aantal_inkooporders_erp": "Aantal inkooporders"},
        )
        fig4 = px.bar(
            df_b,
            x="jaar_maand",
            y="totale_kosten_incl_btw_op_basis_van_erp_maand",
            title="Totale kosten incl. BTW per maand (op basis van ERP begindatum)",
            labels={
                "jaar_maand": "Jaar-maand",
                "totale_kosten_incl_btw_op_basis_van_erp_maand": "Kosten incl. BTW",
            },
        )

        parts.append("<h2>Per maand volgens ERP (begindatum)</h2>")
        parts.append(fig3.to_html(full_html=False, include_plotlyjs=False))
        parts.append(fig4.to_html(full_html=False, include_plotlyjs=False))

    # 3) Kruistabel: wanneer gegeven vs wanneer betaald
    kruis = monthly_summaries.get("kruistabel_begindatum_vs_datum")
    if kruis is not None and not kruis.empty:
        df_k = kruis.copy()
        df_k["maand_gegeven"] = _make_year_month_label("jaar_begindatum", "maand_begindatum", df_k)
        df_k["maand_betaald"] = _make_year_month_label("jaar_datum", "maand_datum", df_k)

        heat = px.density_heatmap(
            df_k,
            x="maand_betaald",
            y="maand_gegeven",
            z="totale_kosten_incl_btw",
            title="Kostenmatrix: maand gegeven (ERP) vs maand geboekt (grootboek)",
            labels={
                "maand_betaald": "Maand geboekt (grootboek)",
                "maand_gegeven": "Maand gegeven (ERP begindatum)",
                "totale_kosten_incl_btw": "Kosten incl. BTW",
            },
            color_continuous_scale="Blues",
        )

        parts.append("<h2>Relatie tussen ordermaand en betaalmaand</h2>")
        parts.append(heat.to_html(full_html=False, include_plotlyjs=False))

    parts.append("</div>")
    parts.append("</body>")
    parts.append("</html>")

    html_path.write_text("\n".join(parts), encoding="utf-8")
    return html_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Koppel reparatie-grootboek (inkooporders) aan ERP inkooporders "
            "en maak een overzicht per inkooporder met kosten incl. BTW."
        )
    )
    parser.add_argument(
        "--reparatie",
        type=str,
        help=(
            "Optioneel: pad naar het reparatie grootboek Excel-bestand. "
            "Standaard is het pad uit de configuratie."
        ),
    )
    parser.add_argument(
        "--inkooporders",
        type=str,
        help=(
            "Optioneel: pad naar de inkooporders (ERP) Excel-dump. "
            "Standaard is het pad uit de configuratie."
        ),
    )
    parser.add_argument(
        "--output",
        type=str,
        help=(
            "Optioneel: pad voor het output Excel-rapport. "
            "Standaard is het pad uit de configuratie."
        ),
    )
    parser.add_argument(
        "--planmatig-grootboek",
        type=str,
        help=(
            "Optioneel: pad naar het planmatig grootboek Excel-bestand. "
            "Standaard is het pad uit de configuratie."
        ),
    )
    parser.add_argument(
        "--planmatig-inkooporders",
        type=str,
        help=(
            "Optioneel: pad naar het planmatig inkooporders Excel-bestand. "
            "Standaard is het pad uit de configuratie."
        ),
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    cfg = Config()

    if args.reparatie:
        cfg.reparatie_rel_path = Path(args.reparatie)
    if args.inkooporders:
        cfg.erp_rel_path = Path(args.inkooporders)
    if args.output:
        cfg.output_rel_path = Path(args.output)
    if args.planmatig_grootboek:
        cfg.planmatig_grootboek_rel_path = Path(args.planmatig_grootboek)
    if args.planmatig_inkooporders:
        cfg.planmatig_inkooporders_rel_path = Path(args.planmatig_inkooporders)

    print("Lees reparatie grootboek...")
    df_rep = load_reparatie_grootboek(cfg)
    print(f"Aantal unieke inkooporders in reparatie-bestand: {len(df_rep)}")

    print("Lees ERP inkooporders-dump...")
    df_erp = load_erp_inkooporders(cfg)
    print(f"Aantal rijen in ERP-dump (Reparatie+Garantie): {len(df_erp)}")
    print(f"Unieke inkooporder_nr in ERP-dump: {df_erp['inkooporder_nr'].nunique()}")
    if df_erp["inkooporder_nr"].isna().any():
        print(f"  (Rijen met ongeldige/onbekende inkooporder: {df_erp['inkooporder_nr'].isna().sum()})")

    print("Koppel reparatie-inkooporders aan ERP-dump...")
    df_final = merge_reparatie_with_erp(df_rep, df_erp)

    monthly_summaries = build_monthly_summaries(df_final)
    overview_table = build_year_overview_table(
        df_final, cfg.overview_year, df_erp=df_erp
    )

    # Planmatig (parallelle flow; reparatie blijft leidend voor bestaande tabs/HTML)
    print("Lees planmatig grootboek...")
    df_planmatig_rep = load_planmatig_grootboek(cfg)
    print(f"Aantal unieke inkooporders in planmatig grootboek: {len(df_planmatig_rep)}")

    print("Lees planmatig inkooporders-lijst...")
    df_planmatig_erp = load_planmatig_inkooporders(cfg)
    print(f"Aantal rijen in planmatig inkooporders: {len(df_planmatig_erp)}")
    print(
        f"Unieke inkooporder_nr in planmatig inkooporders: "
        f"{df_planmatig_erp['inkooporder_nr'].nunique()}"
    )

    print("Koppel planmatig-inkooporders aan planmatig lijst...")
    df_planmatig_final = merge_reparatie_with_erp(df_planmatig_rep, df_planmatig_erp)
    monthly_summaries_planmatig = build_monthly_summaries(df_planmatig_final)
    overview_table_planmatig = build_year_overview_table(
        df_planmatig_final, cfg.overview_year, df_erp=df_planmatig_erp
    )
    overview_table_planmatig = _trim_planmatig_overview_table(
        overview_table_planmatig,
        cfg.planmatig_overview_rows,
    )

    print("Schrijf rapport naar Excel...")
    output_path = write_report(
        df_final,
        monthly_summaries,
        overview_table,
        df_erp,
        cfg,
        df_planmatig=df_planmatig_final,
        monthly_summaries_planmatig=monthly_summaries_planmatig,
        overview_table_planmatig=overview_table_planmatig,
    )
    print(f"Rapport geschreven naar: {output_path}")

    print("Schrijf HTML-dashboard...")
    html_path = write_html_dashboard(df_final, monthly_summaries, overview_table, cfg)
    print(f"HTML-dashboard geschreven naar: {html_path}")


if __name__ == "__main__":
    main()

