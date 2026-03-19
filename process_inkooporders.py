from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Optional, Any, Hashable

import pandas as pd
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
    planmatig_termijnen_rel_path: Path = Path(
        "data/Plamatig/Inkoopordertermijnen.xlsx"
    )
    planmatig_termijnen_sheet_name: Optional[str | int] = 0

    # Column letters for Planmatig
    planmatig_col_letter_inkoop_text: str = "H"
    planmatig_col_letter_datum: str = "C"
    planmatig_col_letter_bedrag: str = "J"
    planmatig_col_letter_inkoop_nr: str = "A"
    planmatig_col_letter_begindatum: str = "R"
    planmatig_col_letter_project_id: str = "N"
    planmatig_col_letter_inkoop_omschrijving: str = "Q"

    # Kolommen in Inkoopordertermijnen.xlsx (aanvullende bron)
    planmatig_termijnen_col_letter_project_id: str = "B"
    planmatig_termijnen_col_letter_project_id2: str = "D"
    planmatig_termijnen_col_letter_project_naam: str = "C"
    planmatig_termijnen_col_letter_inkoop_nr: str = "G"
    planmatig_termijnen_col_letter_leveranciernaam: str = "N"
    # user gaf M; in de praktijk kan header "Totaal inkooporder" op O staan.
    planmatig_termijnen_col_letter_totaal_inkooporder: str = "M"
    planmatig_termijnen_col_letter_datum_termijn: str = "R"
    planmatig_termijnen_col_letter_termijn_bedrag_excl_btw: str = "U"
    planmatig_termijnen_col_letter_btw_hoog: str = "Z"
    planmatig_termijnen_col_letter_btw_laag: str = "AA"
    planmatig_termijnen_col_letter_totaal_gefactureerd_bedrag: str = "AC"
    planmatig_termijnen_col_letter_termijn_id: str = "AD"
    planmatig_project_names_rel_path: Path = Path(
        "data/Plamatig/planmatig_project_names.json"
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


def _normalize_project_id(project_id: str) -> str:
    return re.sub(r"\s+", " ", str(project_id).strip().upper())


def _normalize_inkooporder(raw: Any) -> Optional[str]:
    s = str(raw).strip().upper()
    if s in {"", "NAN", "NONE"}:
        return None
    m = re.search(r"(ION\s*\d+)", s)
    if m:
        return re.sub(r"\s+", "", m.group(1))
    m = re.search(r"(\d+)", s)
    if m:
        return f"ION{int(m.group(1)):06d}"
    return None


def load_planmatig_project_meta_map(cfg: Config) -> dict[str, dict[str, str]]:
    """Load Project-ID -> metadata mapping from JSON."""
    path = cfg.base_dir / cfg.planmatig_project_names_rel_path
    if not path.exists():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception as e:
        print(f"[DEBUG] Failed to read planmatig project names JSON: {e}")
        return {}
    out: dict[str, dict[str, str]] = {}

    if isinstance(payload, dict):
        # Backward compatible formats:
        # 1) {"PROJECT-ID": "Project Naam", ...}
        # 2) {"PROJECT-ID": {"Project_naam": "...", ...}, ...}
        for k, v in payload.items():
            key = _normalize_project_id(str(k))
            if isinstance(v, dict):
                val = (
                    str(v.get("Project_naam", "")).strip()
                    or str(v.get("Project -Naam", "")).strip()
                    or str(v.get("project_naam", "")).strip()
                    or str(v.get("project_name", "")).strip()
                )
                group_val = (
                    str(v.get("Projectgroep", "")).strip()
                    or str(v.get("projectgroep", "")).strip()
                    or str(v.get("Project-groep", "")).strip()
                )
                owner_val = (
                    str(v.get("Budgethouder", "")).strip()
                    or str(v.get("budgethouder", "")).strip()
                    or str(v.get("Budget_houder", "")).strip()
                )
            else:
                val = str(v).strip()
                group_val = ""
                owner_val = ""
            if key and val:
                out[key] = {
                    "Project_naam": val,
                    "Projectgroep": group_val,
                    "Budgethouder": owner_val,
                }
        return out

    if isinstance(payload, list):
        # Alternate format:
        # [{"Project-ID": "...", "Project_naam": "...", ...}, ...]
        for row in payload:
            if not isinstance(row, dict):
                continue
            raw_key = row.get("Project-ID", row.get("project_id", ""))
            key = _normalize_project_id(str(raw_key))
            val = (
                str(row.get("Project_naam", "")).strip()
                or str(row.get("Project -Naam", "")).strip()
                or str(row.get("project_naam", "")).strip()
                or str(row.get("project_name", "")).strip()
            )
            group_val = (
                str(row.get("Projectgroep", "")).strip()
                or str(row.get("projectgroep", "")).strip()
                or str(row.get("Project-groep", "")).strip()
            )
            owner_val = (
                str(row.get("Budgethouder", "")).strip()
                or str(row.get("budgethouder", "")).strip()
                or str(row.get("Budget_houder", "")).strip()
            )
            if key and val:
                out[key] = {
                    "Project_naam": val,
                    "Projectgroep": group_val,
                    "Budgethouder": owner_val,
                }
        return out

    print("[DEBUG] planmatig project names JSON must be object or list.")
    return out


def load_planmatig_project_name_map(cfg: Config) -> dict[str, str]:
    """Load Project-ID -> Project -Naam mapping from JSON."""
    meta = load_planmatig_project_meta_map(cfg)
    return {
        project_id: data.get("Project_naam", "")
        for project_id, data in meta.items()
        if str(data.get("Project_naam", "")).strip()
    }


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
    idx_inkoop_omschrijving = excel_col_letter_to_index(
        cfg.planmatig_col_letter_inkoop_omschrijving
    )

    inkoop_col_name = df.columns[idx_inkoop]
    begindatum_col_name = df.columns[idx_begindatum]
    project_id_col_name = df.columns[idx_project_id]
    inkoop_omschrijving_col_name = df.columns[idx_inkoop_omschrijving]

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
    df["Inkooporder omschrijving"] = (
        df[inkoop_omschrijving_col_name].astype(str).str.strip()
    )
    df.loc[
        df["Inkooporder omschrijving"].isin(["", "nan", "None"]),
        "Inkooporder omschrijving",
    ] = None

    return df[
        [
            "inkooporder_nr",
            "begindatum",
            "Project-ID",
            "Inkooporder omschrijving",
        ]
    ].copy()


def load_planmatig_inkoopordertermijnen(cfg: Config) -> pd.DataFrame:
    """
    Lees de aanvullende termijnenbron volledig in en voeg gestandaardiseerde
    sleutelkolommen toe voor koppeling met grootboek/inkooporders.
    """
    path = cfg.base_dir / cfg.planmatig_termijnen_rel_path
    if not path.exists():
        raise FileNotFoundError(
            f"Planmatig inkoopordertermijnen bestand niet gevonden: {path}"
        )

    try:
        df = pd.read_excel(path, sheet_name=cfg.planmatig_termijnen_sheet_name)
    except PermissionError:
        raise PermissionError(
            f"Geen toegang tot bestand: {path}\n"
            "Sluit het bestand in Excel (en andere programma’s) en probeer opnieuw."
        ) from None

    # Alle bronkolommen behouden (zoals gevraagd)
    df.columns = [str(c).strip() for c in df.columns]

    def _col_at(letter: str) -> Optional[str]:
        idx = excel_col_letter_to_index(letter)
        return df.columns[idx] if 0 <= idx < len(df.columns) else None

    def _col_by_contains(*parts: str) -> Optional[str]:
        lowered = {str(c).strip().lower(): str(c) for c in df.columns}
        for key, original in lowered.items():
            if all(p in key for p in parts):
                return original
        return None

    col_project_id = _col_at(cfg.planmatig_termijnen_col_letter_project_id) or _col_by_contains("project-id")
    col_project_id2 = _col_at(cfg.planmatig_termijnen_col_letter_project_id2) or _col_by_contains("project-id2")
    col_project_naam = _col_at(cfg.planmatig_termijnen_col_letter_project_naam) or _col_by_contains("projectnaam")
    col_inkooporder = _col_at(cfg.planmatig_termijnen_col_letter_inkoop_nr) or _col_by_contains("inkooporder")
    col_leveranciernaam = _col_at(cfg.planmatig_termijnen_col_letter_leveranciernaam) or _col_by_contains("leveranciernaam")
    col_totaal_inkooporder = (
        _col_by_contains("totaal", "inkooporder")
        or _col_at(cfg.planmatig_termijnen_col_letter_totaal_inkooporder)
    )
    col_datum_termijn = _col_at(cfg.planmatig_termijnen_col_letter_datum_termijn) or _col_by_contains("datum", "termijn")
    col_termijnbedrag = _col_at(cfg.planmatig_termijnen_col_letter_termijn_bedrag_excl_btw) or _col_by_contains("termijn", "bedrag")
    col_btw_hoog = _col_at(cfg.planmatig_termijnen_col_letter_btw_hoog) or _col_by_contains("btw", "hoog")
    col_btw_laag = _col_at(cfg.planmatig_termijnen_col_letter_btw_laag) or _col_by_contains("btw", "laag")
    col_totaal_gefact = _col_at(cfg.planmatig_termijnen_col_letter_totaal_gefactureerd_bedrag) or _col_by_contains("totaal", "gefactureerd")
    col_termijn_id = _col_at(cfg.planmatig_termijnen_col_letter_termijn_id) or _col_by_contains("inkoopordertermijnid")

    if col_inkooporder is None:
        raise KeyError("Inkoopordertermijnen: kolom Inkooporder niet gevonden.")
    if col_project_id is None:
        raise KeyError("Inkoopordertermijnen: kolom Project-ID niet gevonden.")

    df["inkooporder_nr"] = df[col_inkooporder].apply(_normalize_inkooporder)
    df["Project-ID"] = df[col_project_id].astype(str).str.strip()
    df.loc[df["Project-ID"].isin(["", "nan", "None"]), "Project-ID"] = None
    if col_project_id2 is not None:
        df["Project-ID2"] = df[col_project_id2].astype(str).str.strip()
        df.loc[df["Project-ID2"].isin(["", "nan", "None"]), "Project-ID2"] = None
    else:
        df["Project-ID2"] = None

    df["Projectnaam (termijnen)"] = (
        df[col_project_naam].astype(str).str.strip() if col_project_naam is not None else None
    )
    if col_datum_termijn is not None:
        df["Datum termijn"] = pd.to_datetime(df[col_datum_termijn], errors="coerce")
    else:
        df["Datum termijn"] = pd.NaT
    if col_leveranciernaam is not None:
        df["Leveranciernaam"] = df[col_leveranciernaam].astype(str).str.strip()
        df.loc[df["Leveranciernaam"].isin(["", "nan", "None"]), "Leveranciernaam"] = None
    else:
        df["Leveranciernaam"] = None

    df["Totaal inkooporder"] = (
        pd.to_numeric(df[col_totaal_inkooporder], errors="coerce")
        if col_totaal_inkooporder is not None
        else pd.Series([None] * len(df))
    )
    df["Termijn bedrag excl. btw"] = (
        pd.to_numeric(df[col_termijnbedrag], errors="coerce")
        if col_termijnbedrag is not None
        else pd.Series([None] * len(df))
    )
    df["Btw Hoog"] = (
        pd.to_numeric(df[col_btw_hoog], errors="coerce")
        if col_btw_hoog is not None
        else pd.Series([None] * len(df))
    )
    df["Btw Laag"] = (
        pd.to_numeric(df[col_btw_laag], errors="coerce")
        if col_btw_laag is not None
        else pd.Series([None] * len(df))
    )
    df["Termijn bedrag incl. btw"] = (
        df["Termijn bedrag excl. btw"].fillna(0)
        + df["Btw Hoog"].fillna(0)
        + df["Btw Laag"].fillna(0)
    )
    all_na_termijn = (
        df["Termijn bedrag excl. btw"].isna()
        & df["Btw Hoog"].isna()
        & df["Btw Laag"].isna()
    )
    df.loc[all_na_termijn, "Termijn bedrag incl. btw"] = pd.NA
    df["Totaal gefactureerd bedrag"] = (
        pd.to_numeric(df[col_totaal_gefact], errors="coerce")
        if col_totaal_gefact is not None
        else pd.Series([None] * len(df))
    )

    if col_termijn_id is not None:
        df["InkooporderTermijnID"] = df[col_termijn_id].astype(str).str.strip()
        df.loc[df["InkooporderTermijnID"].isin(["", "nan", "None"]), "InkooporderTermijnID"] = None
    else:
        df["InkooporderTermijnID"] = None

    return df


def merge_planmatig_with_termijnen(
    df_planmatig_base: pd.DataFrame,
    df_termijnen: pd.DataFrame,
) -> pd.DataFrame:
    """
    Verrijk planmatig records met termijneninformatie per inkooporder.
    Projecten die alleen in termijnen voorkomen (nog niet gefactureerd in het
    grootboek) worden als nieuwe rijen toegevoegd zodat ze in de output verschijnen.
    """
    base_valid = df_planmatig_base is not None and not df_planmatig_base.empty
    term_valid = df_termijnen is not None and not df_termijnen.empty

    if not term_valid:
        return df_planmatig_base if base_valid else pd.DataFrame()

    d = df_termijnen.copy()
    d = d[d["inkooporder_nr"].notna()].copy()
    if d.empty:
        return df_planmatig_base if base_valid else pd.DataFrame()

    def _join_unique_text(s: pd.Series) -> str | None:
        vals = s.dropna().astype(str).str.strip()
        vals = vals[vals.ne("")]
        uniq = sorted(set(vals.tolist()))
        return " | ".join(uniq) if uniq else None

    d["Project-ID_norm"] = d["Project-ID"].apply(
        lambda x: _normalize_project_id(x) if pd.notna(x) else None
    )
    d["Project-ID2_norm"] = d["Project-ID2"].apply(
        lambda x: _normalize_project_id(x) if pd.notna(x) else None
    )
    d["Project-ID_koppel"] = d.apply(
        lambda r: [k for k in [r.get("Project-ID_norm"), r.get("Project-ID2_norm")] if pd.notna(k) and str(k).strip()],
        axis=1,
    )
    d = d.explode("Project-ID_koppel")
    d = d[d["Project-ID_koppel"].notna()].copy()

    agg_by_order = (
        d.groupby("inkooporder_nr", as_index=False)
        .agg(
            Project_ID_termijnen=("Project-ID", _join_unique_text),
            Projectnaam_termijnen=("Projectnaam (termijnen)", _join_unique_text),
            Leveranciernaam=("Leveranciernaam", _join_unique_text),
            Totaal_inkooporder=("Totaal inkooporder", "max"),
            Termijnbedrag_excl_btw=("Termijn bedrag excl. btw", lambda s: s.sum(min_count=1)),
            Totaal_gefactureerd_bedrag=("Totaal gefactureerd bedrag", "max"),
            Eerste_datum_termijn=("Datum termijn", "min"),
            Laatste_datum_termijn=("Datum termijn", "max"),
            Aantal_termijnen=("inkooporder_nr", "size"),
        )
    )

    # -- Stap 1: verrijk bestaande base-rijen via LEFT join op ordernr ----------
    if base_valid:
        merged = df_planmatig_base.merge(agg_by_order, on="inkooporder_nr", how="left")
        if "Project-ID" in merged.columns:
            merged["Project-ID_norm"] = merged["Project-ID"].apply(
                lambda x: _normalize_project_id(x) if pd.notna(x) else None
            )
        else:
            merged["Project-ID_norm"] = None

        agg_by_project = (
            d.groupby("Project-ID_koppel", as_index=False)
            .agg(
                Leveranciernaam_project=("Leveranciernaam", _join_unique_text),
                Totaal_inkooporder_project=("Totaal inkooporder", "max"),
                Termijnbedrag_excl_btw_project=("Termijn bedrag excl. btw", lambda s: s.sum(min_count=1)),
                Totaal_gefactureerd_bedrag_project=("Totaal gefactureerd bedrag", "max"),
                Aantal_termijnen_project=("inkooporder_nr", "size"),
            )
        )
        merged = merged.merge(agg_by_project, left_on="Project-ID_norm", right_on="Project-ID_koppel", how="left")

        for primary, fallback in [
            ("Leveranciernaam", "Leveranciernaam_project"),
            ("Totaal_inkooporder", "Totaal_inkooporder_project"),
            ("Termijnbedrag_excl_btw", "Termijnbedrag_excl_btw_project"),
            ("Totaal_gefactureerd_bedrag", "Totaal_gefactureerd_bedrag_project"),
            ("Aantal_termijnen", "Aantal_termijnen_project"),
        ]:
            if primary not in merged.columns:
                merged[primary] = pd.NA
            if fallback in merged.columns:
                merged[primary] = merged[primary].combine_first(merged[fallback])

        if "Project-ID" in merged.columns and "Project_ID_termijnen" in merged.columns:
            merged["Project-ID"] = merged["Project-ID"].fillna(merged["Project_ID_termijnen"])

        drop_cols = [
            "Project-ID_norm", "Project-ID_koppel",
            "Leveranciernaam_project", "Totaal_inkooporder_project",
            "Termijnbedrag_excl_btw_project", "Totaal_gefactureerd_bedrag_project",
            "Aantal_termijnen_project",
        ]
        merged = merged.drop(columns=[c for c in drop_cols if c in merged.columns], errors="ignore")
        base_project_ids = set(
            merged["Project-ID"]
            .dropna().astype(str).str.strip()
            .apply(_normalize_project_id).dropna().unique()
        )
    else:
        merged = pd.DataFrame()
        base_project_ids = set()

    # -- Stap 2: individuele termijnen toevoegen voor projecten NIET in base -----
    #    Elke termijn wordt een eigen rij (eigen datum + bedrag) zodat de
    #    tijdsverdeling in Power BI zichtbaar is.
    d["_proj_norm_for_match"] = d["Project-ID_koppel"]
    unmatched_mask = ~d["_proj_norm_for_match"].isin(base_project_ids)
    unmatched = d.loc[unmatched_mask].copy()
    unmatched = unmatched.drop(columns=["_proj_norm_for_match"], errors="ignore")
    d = d.drop(columns=["_proj_norm_for_match"], errors="ignore")

    if not unmatched.empty:
        # Per inkooporder het totaal aantal termijnen meegeven voor context
        termijn_counts = unmatched.groupby("inkooporder_nr")["inkooporder_nr"].transform("size")

        new_rows_data: dict[str, Any] = {
            "inkooporder_nr": unmatched["inkooporder_nr"].values,
            "totale_kosten_incl_btw": 0,
            "datum": unmatched["Datum termijn"].values,
            "begindatum": unmatched["Datum termijn"].values,
            "Gevonden": "",
            "TOE-omschrijving": None,
            "Project-ID": unmatched["Project-ID"].values,
            "Inkooporder omschrijving": unmatched["Projectnaam (termijnen)"].values,
            "Leveranciernaam": unmatched["Leveranciernaam"].values,
            "Totaal_inkooporder": unmatched["Totaal inkooporder"].values,
            "Termijnbedrag_excl_btw": unmatched["Termijn bedrag excl. btw"].values,
            "Totaal_gefactureerd_bedrag": unmatched["Totaal gefactureerd bedrag"].values,
            "Aantal_termijnen": termijn_counts.values,
        }
        if "InkooporderTermijnID" in unmatched.columns:
            new_rows_data["InkooporderTermijnID"] = unmatched["InkooporderTermijnID"].values
        new_rows = pd.DataFrame(new_rows_data)

        if not merged.empty:
            for col in merged.columns:
                if col not in new_rows.columns:
                    new_rows[col] = pd.NA
            for col in new_rows.columns:
                if col not in merged.columns:
                    merged[col] = pd.NA
            all_cols = list(merged.columns)
            merged = pd.concat([merged[all_cols], new_rows[all_cols]], ignore_index=True)
        else:
            merged = new_rows

        print(f"[DEBUG] {len(new_rows)} individuele termijn-rijen toegevoegd "
              f"(projecten niet in grootboek)")

    return merged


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
        "Inkooporder omschrijving",
    ]
    # Only keep columns that actually exist (defensive)
    final_cols = [c for c in final_cols if c in merged.columns]
    merged = merged[final_cols].copy()

    # Sort by invoice/payment date and then order date if available
    sort_cols = [c for c in ["datum", "begindatum"] if c in merged.columns]
    if sort_cols:
        merged = merged.sort_values(sort_cols)

    return merged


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

    # Voeg deferred total(s) toe voordat we de DataFrame bouwen.
    if _actual_orders_label in _deferred_totals:
        base = _deferred_totals[_actual_orders_label]
        total_n = 0
        for rec in rows_out:
            if rec.get("RowLabel") != _actual_orders_label or rec.get("Period") == "Totaal":
                continue
            n_val = pd.to_numeric(rec.get("Aantal"), errors="coerce")
            if pd.notna(n_val):
                total_n += int(n_val)
        base["Aantal"] = total_n
        rows_out.append(base)

    out = pd.DataFrame(rows_out)
    if out.empty:
        return out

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

        all_extra_rows: list[dict[str, Any]] = []
        all_extra_rows.extend(extra_rows_pct)
        all_extra_rows.extend(extra_rows_amount)
        all_extra_rows.extend(extra_rows_baseline)
        all_extra_rows.extend(extra_rows_norm_orders)
        if all_extra_rows:
            extra_df_all = pd.DataFrame(all_extra_rows)
            for _, extra_row in extra_df_all.iterrows():
                out.loc[len(out)] = extra_row.to_dict()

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
    powerbi_df: Optional[pd.DataFrame],
    df_planmatig_merged: pd.DataFrame,
    focus_year: int,
    project_name_by_id: Optional[dict[str, str]] = None,
    project_group_by_id: Optional[dict[str, str]] = None,
    budgethouder_by_id: Optional[dict[str, str]] = None,
) -> pd.DataFrame:
    """
    Voeg planmatig-rijen per Project-ID toe aan een Power BI long tabel.
    De standaard-overzichtrijen krijgen Project-ID = None.
    """
    out = powerbi_df.copy() if powerbi_df is not None else pd.DataFrame()
    if "Project-ID" not in out.columns:
        out["Project-ID"] = None

    needed_cols = {
        "begindatum",
        "inkooporder_nr",
        "totale_kosten_incl_btw",
        "Project-ID",
    }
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
    if "Inkooporder omschrijving" not in d.columns:
        d["Inkooporder omschrijving"] = None
    if "Leveranciernaam" not in d.columns:
        d["Leveranciernaam"] = None
    for num_col in ("Totaal_inkooporder", "Termijnbedrag_excl_btw", "Totaal_gefactureerd_bedrag"):
        if num_col not in d.columns:
            d[num_col] = pd.NA

    def _join_unique_text(s: pd.Series) -> str:
        vals = (
            s.dropna().astype(str).str.strip()
        )
        vals = vals[vals.ne("")]
        uniq = sorted(set(vals.tolist()))
        return " | ".join(uniq)

    def _po_soort(project_id: str) -> str | None:
        s = str(project_id).strip().upper()
        if not s:
            return None
        return s[:2]

    def _project_name(project_id: str) -> str | None:
        mapping = project_name_by_id or {}
        return mapping.get(_normalize_project_id(project_id))

    def _project_group(project_id: str) -> str | None:
        mapping = project_group_by_id or {}
        val = mapping.get(_normalize_project_id(project_id))
        return str(val).strip() if val is not None and str(val).strip() else None

    def _budgethouder(project_id: str) -> str | None:
        mapping = budgethouder_by_id or {}
        val = mapping.get(_normalize_project_id(project_id))
        return str(val).strip() if val is not None and str(val).strip() else None

    # ---- A) Project-ID summary per month ----
    grouped = (
        d.groupby(["jaar_begindatum", "maand_begindatum", "Project-ID"], as_index=False)
        .agg(
            Aantal=("inkooporder_nr", "nunique"),
            Kosten=("totale_kosten_incl_btw", "sum"),
            Inkooporder_omschrijving=("Inkooporder omschrijving", _join_unique_text),
            Leveranciernaam=("Leveranciernaam", _join_unique_text),
            Termijnbedrag_excl_btw=("Termijnbedrag_excl_btw", lambda s: s.sum(min_count=1)),
        )
    )

    next_row_order = (
        int(pd.to_numeric(out["RowOrder"], errors="coerce").max()) + 1
        if not out.empty else 1
    )
    project_ids = sorted(
        set(d["Project-ID"].astype(str).str.strip().tolist())
    )
    row_order_by_project: dict[str, int] = {
        pid: (next_row_order + i) for i, pid in enumerate(project_ids)
    }
    rows: list[dict[str, Any]] = []
    for _, r in grouped.iterrows():
        y = int(r["jaar_begindatum"])
        m = int(r["maand_begindatum"])
        project_id = str(r["Project-ID"]).strip()
        row_label = f"Project-ID: {project_id}"
        rows.append(
            {
                "Period": f"{y}-{m:02d}",
                "PeriodOrder": y * 100 + m,
                "RowLabel": row_label,
                "RowOrder": row_order_by_project.get(project_id, next_row_order),
                "RowType": "Project samenvatting",
                "Aantal": int(r["Aantal"]),
                "Kosten": int(round(float(r["Kosten"]))),
                "Waarde": None,
                "Project-ID": project_id,
                "Inkooporder": None,
                "Inkooporder omschrijving": str(r["Inkooporder_omschrijving"]).strip() or None,
                "Leveranciernaam": str(r["Leveranciernaam"]).strip() or None,
                "PO soort": _po_soort(project_id),
                "Project -Naam": _project_name(project_id),
                "Projectgroep": _project_group(project_id),
                "Budgethouder": _budgethouder(project_id),
                "Inkooporder opdrachtbedrag": None,
                "Termijnbedrag excl. btw": (
                    float(r["Termijnbedrag_excl_btw"])
                    if pd.notna(r["Termijnbedrag_excl_btw"])
                    else None
                ),
                "Totaal gefactureerd bedrag (termijnen)": None,
                "Aantal termijnen": None,
            }
        )

    # ---- B) Project-ID totals ----
    totals = (
        d.groupby("Project-ID", as_index=False)
        .agg(
            Aantal=("inkooporder_nr", "nunique"),
            Kosten=("totale_kosten_incl_btw", "sum"),
            Inkooporder_omschrijving=("Inkooporder omschrijving", _join_unique_text),
            Leveranciernaam=("Leveranciernaam", _join_unique_text),
            Totaal_inkooporder=("Totaal_inkooporder", "max"),
            Termijnbedrag_excl_btw=("Termijnbedrag_excl_btw", lambda s: s.sum(min_count=1)),
            Totaal_gefactureerd_bedrag=("Totaal_gefactureerd_bedrag", "max"),
            Aantal_termijnen=("Aantal_termijnen", "max"),
        )
    )
    for _, r in totals.iterrows():
        project_id = str(r["Project-ID"]).strip()
        row_label = f"Project-ID: {project_id}"
        rows.append(
            {
                "Period": "Totaal",
                "PeriodOrder": 999999,
                "RowLabel": row_label,
                "RowOrder": row_order_by_project.get(project_id, next_row_order),
                "RowType": "Project totaal",
                "Aantal": int(r["Aantal"]),
                "Kosten": int(round(float(r["Kosten"]))),
                "Waarde": None,
                "Project-ID": project_id,
                "Inkooporder": None,
                "Inkooporder omschrijving": str(r["Inkooporder_omschrijving"]).strip() or None,
                "Leveranciernaam": str(r["Leveranciernaam"]).strip() or None,
                "PO soort": _po_soort(project_id),
                "Project -Naam": _project_name(project_id),
                "Projectgroep": _project_group(project_id),
                "Budgethouder": _budgethouder(project_id),
                "Inkooporder opdrachtbedrag": (
                    float(r["Totaal_inkooporder"])
                    if pd.notna(r["Totaal_inkooporder"])
                    else None
                ),
                "Termijnbedrag excl. btw": (
                    float(r["Termijnbedrag_excl_btw"])
                    if pd.notna(r["Termijnbedrag_excl_btw"])
                    else None
                ),
                "Totaal gefactureerd bedrag (termijnen)": (
                    float(r["Totaal_gefactureerd_bedrag"])
                    if pd.notna(r["Totaal_gefactureerd_bedrag"])
                    else None
                ),
                "Aantal termijnen": (
                    int(r["Aantal_termijnen"])
                    if pd.notna(r["Aantal_termijnen"])
                    else None
                ),
            }
        )

    # ---- C) Individual termijn detail rows ----
    has_termijn_id = "InkooporderTermijnID" in d.columns
    term_row_order_base = next_row_order + len(project_ids) + 100
    for idx, (_, r) in enumerate(d.iterrows()):
        project_id = str(r["Project-ID"]).strip()
        ion = str(r["inkooporder_nr"]).strip() if pd.notna(r["inkooporder_nr"]) else ""
        y = int(r["jaar_begindatum"])
        m = int(r["maand_begindatum"])
        termijn_bedrag = (
            float(r["Termijnbedrag_excl_btw"])
            if pd.notna(r.get("Termijnbedrag_excl_btw"))
            else None
        )
        omschrijving = (
            str(r["Inkooporder omschrijving"]).strip()
            if pd.notna(r.get("Inkooporder omschrijving"))
            else None
        )
        leverancier = (
            str(r["Leveranciernaam"]).strip()
            if pd.notna(r.get("Leveranciernaam"))
            else None
        )
        termijn_id = (
            str(r["InkooporderTermijnID"]).strip()
            if has_termijn_id and pd.notna(r.get("InkooporderTermijnID"))
            else None
        )
        rows.append(
            {
                "Period": f"{y}-{m:02d}",
                "PeriodOrder": y * 100 + m,
                "RowLabel": f"Termijn: {ion}" if ion else f"Termijn: {project_id}",
                "RowOrder": term_row_order_base + idx,
                "RowType": "Termijn detail",
                "Aantal": 1,
                "Kosten": int(round(float(r["totale_kosten_incl_btw"]))) if pd.notna(r["totale_kosten_incl_btw"]) else 0,
                "Waarde": None,
                "Project-ID": project_id,
                "Inkooporder": ion or None,
                "InkooporderTermijnID": termijn_id,
                "Inkooporder omschrijving": omschrijving or None,
                "Leveranciernaam": leverancier or None,
                "PO soort": _po_soort(project_id),
                "Project -Naam": _project_name(project_id),
                "Projectgroep": _project_group(project_id),
                "Budgethouder": _budgethouder(project_id),
                "Inkooporder opdrachtbedrag": (
                    float(r["Totaal_inkooporder"])
                    if pd.notna(r.get("Totaal_inkooporder"))
                    else None
                ),
                "Termijnbedrag excl. btw": termijn_bedrag,
                "Totaal gefactureerd bedrag (termijnen)": (
                    float(r["Totaal_gefactureerd_bedrag"])
                    if pd.notna(r.get("Totaal_gefactureerd_bedrag"))
                    else None
                ),
                "Aantal termijnen": (
                    int(r["Aantal_termijnen"])
                    if pd.notna(r.get("Aantal_termijnen"))
                    else None
                ),
            }
        )

    # ---- D) Period totals for termijnen ----
    d_with_termijn = d[d["Termijnbedrag_excl_btw"].notna()].copy()
    if not d_with_termijn.empty:
        # Opdrachtbedrag is per inkooporder constant — eerst dedupliceren
        # om dubbeltelling te voorkomen, dan per periode sommeren.
        order_amounts = (
            d_with_termijn
            .groupby(["jaar_begindatum", "maand_begindatum", "inkooporder_nr"], as_index=False)
            .agg(Totaal_inkooporder=("Totaal_inkooporder", "max"),
                 Totaal_gefactureerd_bedrag=("Totaal_gefactureerd_bedrag", "max"))
        )
        order_sums_by_period = (
            order_amounts
            .groupby(["jaar_begindatum", "maand_begindatum"], as_index=False)
            .agg(Totaal_inkooporder=("Totaal_inkooporder", lambda s: s.sum(min_count=1)),
                 Totaal_gefactureerd_bedrag=("Totaal_gefactureerd_bedrag", lambda s: s.sum(min_count=1)))
        )

        period_totals = (
            d_with_termijn
            .groupby(["jaar_begindatum", "maand_begindatum"], as_index=False)
            .agg(
                Termijnbedrag_excl_btw=("Termijnbedrag_excl_btw", "sum"),
                Kosten=("totale_kosten_incl_btw", "sum"),
                Aantal=("inkooporder_nr", "nunique"),
            )
        )
        period_totals = period_totals.merge(
            order_sums_by_period, on=["jaar_begindatum", "maand_begindatum"], how="left"
        )

        period_total_order = term_row_order_base + len(d) + 100
        for _, r in period_totals.iterrows():
            y = int(r["jaar_begindatum"])
            m = int(r["maand_begindatum"])
            rows.append(
                {
                    "Period": f"{y}-{m:02d}",
                    "PeriodOrder": y * 100 + m,
                    "RowLabel": "Totaal termijnen",
                    "RowOrder": period_total_order,
                    "RowType": "Periode totaal termijnen",
                    "Aantal": int(r["Aantal"]),
                    "Kosten": int(round(float(r["Kosten"]))),
                    "Waarde": None,
                    "Project-ID": None,
                    "Inkooporder": None,
                    "Inkooporder omschrijving": None,
                    "Leveranciernaam": None,
                    "PO soort": None,
                    "Project -Naam": None,
                    "Projectgroep": None,
                    "Budgethouder": None,
                    "Inkooporder opdrachtbedrag": (
                        float(r["Totaal_inkooporder"])
                        if pd.notna(r["Totaal_inkooporder"])
                        else None
                    ),
                    "Termijnbedrag excl. btw": float(r["Termijnbedrag_excl_btw"]),
                    "Totaal gefactureerd bedrag (termijnen)": (
                        float(r["Totaal_gefactureerd_bedrag"])
                        if pd.notna(r["Totaal_gefactureerd_bedrag"])
                        else None
                    ),
                    "Aantal termijnen": None,
                }
            )

        # Grand total
        grand_order_amounts = (
            d_with_termijn
            .groupby("inkooporder_nr", as_index=False)
            .agg(Totaal_inkooporder=("Totaal_inkooporder", "max"),
                 Totaal_gefactureerd_bedrag=("Totaal_gefactureerd_bedrag", "max"))
        )
        grand_opdrachtbedrag = grand_order_amounts["Totaal_inkooporder"].sum(min_count=1)
        grand_gefactureerd = grand_order_amounts["Totaal_gefactureerd_bedrag"].sum(min_count=1)
        grand_termijn_total = d_with_termijn["Termijnbedrag_excl_btw"].sum()
        grand_kosten = d_with_termijn["totale_kosten_incl_btw"].sum()
        grand_aantal = d_with_termijn["inkooporder_nr"].nunique()
        rows.append(
            {
                "Period": "Totaal",
                "PeriodOrder": 999999,
                "RowLabel": "Totaal termijnen",
                "RowOrder": period_total_order,
                "RowType": "Periode totaal termijnen",
                "Aantal": int(grand_aantal),
                "Kosten": int(round(float(grand_kosten))),
                "Waarde": None,
                "Project-ID": None,
                "Inkooporder": None,
                "Inkooporder omschrijving": None,
                "Leveranciernaam": None,
                "PO soort": None,
                "Project -Naam": None,
                "Projectgroep": None,
                "Budgethouder": None,
                "Inkooporder opdrachtbedrag": (
                    float(grand_opdrachtbedrag)
                    if pd.notna(grand_opdrachtbedrag)
                    else None
                ),
                "Termijnbedrag excl. btw": float(grand_termijn_total),
                "Totaal gefactureerd bedrag (termijnen)": (
                    float(grand_gefactureerd)
                    if pd.notna(grand_gefactureerd)
                    else None
                ),
                "Aantal termijnen": None,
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
    if out.empty:
        out = extra_df.copy()
    else:
        aligned = extra_df.reindex(columns=out.columns)
        for _, extra_row in aligned.iterrows():
            out.loc[len(out)] = extra_row.to_dict()
    return out


def build_planmatig_termijnen_powerbi_rows(
    df_planmatig_termijnen: Optional[pd.DataFrame],
    focus_year: int,
    project_name_by_id: Optional[dict[str, str]] = None,
    project_group_by_id: Optional[dict[str, str]] = None,
    budgethouder_by_id: Optional[dict[str, str]] = None,
) -> pd.DataFrame:
    """
    Build termijnen-tab rows directly from Inkoopordertermijnen source.
    Includes every termijn whose Project-ID (or Project-ID2) exists in the dict.
    """
    cols = [
        "Period", "PeriodOrder", "RowLabel", "RowOrder", "RowType",
        "Aantal", "Kosten", "Waarde",
        "Project-ID", "Inkooporder", "InkooporderTermijnID", "PO soort",
        "Project -Naam", "Projectgroep", "Budgethouder",
        "Inkooporder omschrijving", "Leveranciernaam",
        "Inkooporder opdrachtbedrag", "Termijnbedrag excl. btw",
        "Btw Hoog", "Btw Laag", "Termijnbedrag incl. btw",
        "Totaal gefactureerd bedrag (termijnen)", "Aantal termijnen",
    ]
    if df_planmatig_termijnen is None or df_planmatig_termijnen.empty:
        return pd.DataFrame(columns=cols)

    d = df_planmatig_termijnen.copy()
    if "Datum termijn" not in d.columns:
        return pd.DataFrame(columns=cols)
    d = d.dropna(subset=["Datum termijn"]).copy()
    d["Datum termijn"] = pd.to_datetime(d["Datum termijn"], errors="coerce")
    d = d.dropna(subset=["Datum termijn"]).copy()
    d = d[d["Datum termijn"].dt.year == focus_year].copy()
    if d.empty:
        return pd.DataFrame(columns=cols)

    known_ids = set((project_name_by_id or {}).keys())
    if not known_ids:
        return pd.DataFrame(columns=cols)

    d["Project-ID_norm"] = d["Project-ID"].apply(
        lambda x: _normalize_project_id(x) if pd.notna(x) else None
    )
    if "Project-ID2" in d.columns:
        d["Project-ID2_norm"] = d["Project-ID2"].apply(
            lambda x: _normalize_project_id(x) if pd.notna(x) else None
        )
    else:
        d["Project-ID2_norm"] = None

    # Keep termijnen where either Project-ID or Project-ID2 exists in dict.
    d = d[
        d["Project-ID_norm"].isin(known_ids)
        | d["Project-ID2_norm"].isin(known_ids)
    ].copy()
    if d.empty:
        return pd.DataFrame(columns=cols)

    # Prefer Project-ID if mapped, otherwise fallback to Project-ID2.
    d["Project-ID_koppeling"] = d.apply(
        lambda r: (
            r["Project-ID_norm"]
            if pd.notna(r["Project-ID_norm"]) and r["Project-ID_norm"] in known_ids
            else r["Project-ID2_norm"]
        ),
        axis=1,
    )
    d = d[d["Project-ID_koppeling"].notna()].copy()

    d["inkooporder_nr"] = d.get("inkooporder_nr")
    d["Termijn bedrag excl. btw"] = pd.to_numeric(
        d.get("Termijn bedrag excl. btw"), errors="coerce"
    )
    d["Btw Hoog"] = pd.to_numeric(d.get("Btw Hoog"), errors="coerce")
    d["Btw Laag"] = pd.to_numeric(d.get("Btw Laag"), errors="coerce")
    d["Termijn bedrag incl. btw"] = pd.to_numeric(
        d.get("Termijn bedrag incl. btw"), errors="coerce"
    )
    d["Totaal inkooporder"] = pd.to_numeric(d.get("Totaal inkooporder"), errors="coerce")
    d["Totaal gefactureerd bedrag"] = pd.to_numeric(
        d.get("Totaal gefactureerd bedrag"), errors="coerce"
    )
    d["jaar"] = d["Datum termijn"].dt.year
    d["maand"] = d["Datum termijn"].dt.month

    count_by_order = d.groupby("inkooporder_nr")["inkooporder_nr"].transform("size")

    rows: list[dict[str, Any]] = []
    row_order_base = 10000
    for idx, (_, r) in enumerate(d.iterrows()):
        project_id = str(r["Project-ID_koppeling"]).strip()
        ion = str(r["inkooporder_nr"]).strip() if pd.notna(r["inkooporder_nr"]) else None
        termijn_id = (
            str(r["InkooporderTermijnID"]).strip()
            if "InkooporderTermijnID" in d.columns and pd.notna(r.get("InkooporderTermijnID"))
            else None
        )
        project_name = (project_name_by_id or {}).get(project_id)
        project_group = (project_group_by_id or {}).get(project_id)
        budgethouder = (budgethouder_by_id or {}).get(project_id)
        rows.append(
            {
                "Period": f"{int(r['jaar'])}-{int(r['maand']):02d}",
                "PeriodOrder": int(r["jaar"]) * 100 + int(r["maand"]),
                "RowLabel": f"Termijn: {ion}" if ion else f"Termijn: {project_id}",
                "RowOrder": row_order_base + idx,
                "RowType": "Termijn detail",
                "Aantal": 1,
                "Kosten": 0,
                "Waarde": None,
                "Project-ID": project_id,
                "Inkooporder": ion,
                "InkooporderTermijnID": termijn_id,
                "PO soort": project_id[:2].upper() if project_id else None,
                "Project -Naam": project_name,
                "Projectgroep": project_group,
                "Budgethouder": budgethouder,
                "Inkooporder omschrijving": (
                    str(r["Projectnaam (termijnen)"]).strip()
                    if pd.notna(r.get("Projectnaam (termijnen)"))
                    else None
                ),
                "Leveranciernaam": (
                    str(r["Leveranciernaam"]).strip()
                    if pd.notna(r.get("Leveranciernaam"))
                    else None
                ),
                "Inkooporder opdrachtbedrag": (
                    float(r["Totaal inkooporder"]) if pd.notna(r["Totaal inkooporder"]) else None
                ),
                "Termijnbedrag excl. btw": (
                    float(r["Termijn bedrag excl. btw"]) if pd.notna(r["Termijn bedrag excl. btw"]) else None
                ),
                "Btw Hoog": (
                    float(r["Btw Hoog"]) if pd.notna(r["Btw Hoog"]) else None
                ),
                "Btw Laag": (
                    float(r["Btw Laag"]) if pd.notna(r["Btw Laag"]) else None
                ),
                "Termijnbedrag incl. btw": (
                    float(r["Termijn bedrag incl. btw"]) if pd.notna(r["Termijn bedrag incl. btw"]) else None
                ),
                "Totaal gefactureerd bedrag (termijnen)": (
                    float(r["Totaal gefactureerd bedrag"]) if pd.notna(r["Totaal gefactureerd bedrag"]) else None
                ),
                "Aantal termijnen": int(count_by_order.iloc[idx]) if pd.notna(count_by_order.iloc[idx]) else None,
            }
        )

    # Period totals across all selected termijnen.
    period_totals = (
        d.groupby(["jaar", "maand"], as_index=False)
        .agg(
            Termijnbedrag_excl_btw=("Termijn bedrag excl. btw", lambda s: s.sum(min_count=1)),
            Btw_Hoog=("Btw Hoog", lambda s: s.sum(min_count=1)),
            Btw_Laag=("Btw Laag", lambda s: s.sum(min_count=1)),
            Termijnbedrag_incl_btw=("Termijn bedrag incl. btw", lambda s: s.sum(min_count=1)),
            Kosten=("Termijn bedrag excl. btw", lambda s: 0),
            Aantal=("inkooporder_nr", "nunique"),
        )
    )
    order_amounts = (
        d.groupby(["jaar", "maand", "inkooporder_nr"], as_index=False)
        .agg(
            Totaal_inkooporder=("Totaal inkooporder", "max"),
            Totaal_gefactureerd_bedrag=("Totaal gefactureerd bedrag", "max"),
        )
    )
    order_sums_by_period = (
        order_amounts.groupby(["jaar", "maand"], as_index=False)
        .agg(
            Totaal_inkooporder=("Totaal_inkooporder", lambda s: s.sum(min_count=1)),
            Totaal_gefactureerd_bedrag=("Totaal_gefactureerd_bedrag", lambda s: s.sum(min_count=1)),
        )
    )
    period_totals = period_totals.merge(order_sums_by_period, on=["jaar", "maand"], how="left")

    totals_row_order = row_order_base + len(d) + 100
    for _, r in period_totals.iterrows():
        y = int(r["jaar"])
        m = int(r["maand"])
        rows.append(
            {
                "Period": f"{y}-{m:02d}",
                "PeriodOrder": y * 100 + m,
                "RowLabel": "Totaal termijnen",
                "RowOrder": totals_row_order,
                "RowType": "Periode totaal termijnen",
                "Aantal": int(r["Aantal"]),
                "Kosten": 0,
                "Waarde": None,
                "Project-ID": None,
                "Inkooporder": None,
                "InkooporderTermijnID": None,
                "PO soort": None,
                "Project -Naam": None,
                "Projectgroep": None,
                "Budgethouder": None,
                "Inkooporder omschrijving": None,
                "Leveranciernaam": None,
                "Inkooporder opdrachtbedrag": (
                    float(r["Totaal_inkooporder"]) if pd.notna(r["Totaal_inkooporder"]) else None
                ),
                "Termijnbedrag excl. btw": (
                    float(r["Termijnbedrag_excl_btw"]) if pd.notna(r["Termijnbedrag_excl_btw"]) else None
                ),
                "Btw Hoog": (
                    float(r["Btw_Hoog"]) if pd.notna(r["Btw_Hoog"]) else None
                ),
                "Btw Laag": (
                    float(r["Btw_Laag"]) if pd.notna(r["Btw_Laag"]) else None
                ),
                "Termijnbedrag incl. btw": (
                    float(r["Termijnbedrag_incl_btw"]) if pd.notna(r["Termijnbedrag_incl_btw"]) else None
                ),
                "Totaal gefactureerd bedrag (termijnen)": (
                    float(r["Totaal_gefactureerd_bedrag"]) if pd.notna(r["Totaal_gefactureerd_bedrag"]) else None
                ),
                "Aantal termijnen": None,
            }
        )

    return pd.DataFrame(rows, columns=cols)


def write_report(
    overview_table: pd.DataFrame,
    df_erp: pd.DataFrame,
    cfg: Config,
    df_planmatig: Optional[pd.DataFrame] = None,
    df_planmatig_termijnen: Optional[pd.DataFrame] = None,
) -> Path:
    output_path = cfg.base_dir / cfg.output_rel_path
    output_path.parent.mkdir(parents=True, exist_ok=True)
    planmatig_project_meta_by_id = load_planmatig_project_meta_map(cfg)
    planmatig_project_name_by_id = {
        k: v.get("Project_naam", "")
        for k, v in planmatig_project_meta_by_id.items()
    }
    planmatig_project_group_by_id = {
        k: v.get("Projectgroep", "")
        for k, v in planmatig_project_meta_by_id.items()
    }
    planmatig_budgethouder_by_id = {
        k: v.get("Budgethouder", "")
        for k, v in planmatig_project_meta_by_id.items()
    }

    # Schrijf alleen de twee Power BI tabs
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Power BI: één rij per Period+RowLabel met numerieke kolommen (Aantal/Kosten/Waarde)
        try:
            if overview_table is not None and not overview_table.empty:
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
                                    if powerbi_df.empty:
                                        powerbi_df = extra_df.copy()
                                    else:
                                        # Align and append without concat to avoid FutureWarning.
                                        for c in powerbi_df.columns:
                                            if c not in extra_df.columns:
                                                extra_df[c] = None
                                        aligned = extra_df.reindex(columns=powerbi_df.columns)
                                        for _, extra_row in aligned.iterrows():
                                            powerbi_df.loc[len(powerbi_df)] = extra_row.to_dict()
                except Exception as e_cred:
                    print(f"[DEBUG] Failed to add Credadmin rows: {e_cred}")
            else:
                powerbi_df = pd.DataFrame()

            if powerbi_df is None or powerbi_df.empty:
                powerbi_df = pd.DataFrame(
                    columns=["Period", "PeriodOrder", "RowLabel", "RowOrder", "Aantal", "Kosten", "Waarde"]
                )
            powerbi_df.to_excel(writer, sheet_name="overzicht_PowerBI", index=False)
        except Exception as e:
            print(f"[DEBUG] overzicht_PowerBI write failed: {e}")
            import traceback
            traceback.print_exc()

        # -----------------------------
        # Planmatig tab: alleen Project-ID gedreven rijen
        # -----------------------------
        try:
            if df_planmatig is not None and not df_planmatig.empty:
                powerbi_plan_df = append_planmatig_project_id_rows(
                    pd.DataFrame(),
                    df_planmatig,
                    cfg.overview_year,
                    project_name_by_id=planmatig_project_name_by_id,
                    project_group_by_id=planmatig_project_group_by_id,
                    budgethouder_by_id=planmatig_budgethouder_by_id,
                )
            else:
                powerbi_plan_df = pd.DataFrame()

            cols = [
                "Period", "PeriodOrder", "RowLabel", "RowOrder", "RowType",
                "Aantal", "Kosten", "Waarde",
                "Project-ID", "Inkooporder", "InkooporderTermijnID", "PO soort",
                "Project -Naam", "Projectgroep", "Budgethouder",
                "Inkooporder omschrijving", "Leveranciernaam",
                "Inkooporder opdrachtbedrag", "Termijnbedrag excl. btw",
                "Btw Hoog", "Btw Laag", "Termijnbedrag incl. btw",
                "Totaal gefactureerd bedrag (termijnen)", "Aantal termijnen",
            ]
            for c in cols:
                if c not in powerbi_plan_df.columns:
                    powerbi_plan_df[c] = None
            powerbi_plan_df = powerbi_plan_df[cols]

            # Split Planmatig output by grain:
            # - project tab: project summary + project total
            # - termijnen tab: termijn details + period totals for termijnen
            project_rowtypes = {"Project samenvatting", "Project totaal"}
            termijnen_rowtypes = {"Termijn detail", "Periode totaal termijnen"}

            if "RowType" in powerbi_plan_df.columns:
                powerbi_plan_project_df = powerbi_plan_df[
                    powerbi_plan_df["RowType"].isin(project_rowtypes)
                ].copy()
                powerbi_plan_termijnen_df = powerbi_plan_df[
                    powerbi_plan_df["RowType"].isin(termijnen_rowtypes)
                ].copy()
            else:
                powerbi_plan_project_df = powerbi_plan_df.copy()
                powerbi_plan_termijnen_df = pd.DataFrame(columns=cols)

            # Build termijnen tab directly from termijnen source and dictionary
            # so every mapped Project-ID termijn is included, regardless of
            # whether the inkooporder matched in the grootboek flow.
            powerbi_plan_termijnen_df = build_planmatig_termijnen_powerbi_rows(
                df_planmatig_termijnen,
                cfg.overview_year,
                project_name_by_id=planmatig_project_name_by_id,
                project_group_by_id=planmatig_project_group_by_id,
                budgethouder_by_id=planmatig_budgethouder_by_id,
            )

            # Enrich project tab with termijnen-source project coverage:
            # include all dict projects with termijnen data, even without
            # grootboek inkooporder matches.
            if (
                df_planmatig_termijnen is not None
                and not df_planmatig_termijnen.empty
                and "RowType" in powerbi_plan_project_df.columns
            ):
                known_ids = set(planmatig_project_name_by_id.keys())
                dsrc = df_planmatig_termijnen.copy()
                if "Datum termijn" in dsrc.columns:
                    dsrc["Datum termijn"] = pd.to_datetime(
                        dsrc["Datum termijn"], errors="coerce"
                    )
                    dsrc = dsrc.dropna(subset=["Datum termijn"]).copy()
                    dsrc = dsrc[dsrc["Datum termijn"].dt.year == cfg.overview_year].copy()
                else:
                    dsrc = pd.DataFrame()

                if not dsrc.empty and known_ids:
                    dsrc["Project-ID_norm"] = dsrc["Project-ID"].apply(
                        lambda x: _normalize_project_id(x) if pd.notna(x) else None
                    )
                    if "Project-ID2" in dsrc.columns:
                        dsrc["Project-ID2_norm"] = dsrc["Project-ID2"].apply(
                            lambda x: _normalize_project_id(x) if pd.notna(x) else None
                        )
                    else:
                        dsrc["Project-ID2_norm"] = None

                    dsrc = dsrc[
                        dsrc["Project-ID_norm"].isin(known_ids)
                        | dsrc["Project-ID2_norm"].isin(known_ids)
                    ].copy()

                    if not dsrc.empty:
                        dsrc["Project-ID_koppeling"] = dsrc.apply(
                            lambda r: (
                                r["Project-ID_norm"]
                                if pd.notna(r["Project-ID_norm"])
                                and r["Project-ID_norm"] in known_ids
                                else r["Project-ID2_norm"]
                            ),
                            axis=1,
                        )
                        dsrc = dsrc[dsrc["Project-ID_koppeling"].notna()].copy()
                        if "inkooporder_nr" not in dsrc.columns and "Inkooporder" in dsrc.columns:
                            dsrc["inkooporder_nr"] = dsrc["Inkooporder"].apply(_normalize_inkooporder)
                        dsrc["inkooporder_nr"] = dsrc["inkooporder_nr"].astype(str).str.strip()
                        dsrc.loc[dsrc["inkooporder_nr"].isin(["", "nan", "None"]), "inkooporder_nr"] = None
                        dsrc["jaar"] = dsrc["Datum termijn"].dt.year
                        dsrc["maand"] = dsrc["Datum termijn"].dt.month
                        dsrc["Termijn bedrag excl. btw"] = pd.to_numeric(
                            dsrc.get("Termijn bedrag excl. btw"), errors="coerce"
                        )
                        dsrc["Totaal inkooporder"] = pd.to_numeric(
                            dsrc.get("Totaal inkooporder"), errors="coerce"
                        )

                        monthly = (
                            dsrc.groupby(["Project-ID_koppeling", "jaar", "maand"], as_index=False)
                            .agg(
                                Termijnbedrag_excl_btw=("Termijn bedrag excl. btw", lambda s: s.sum(min_count=1)),
                                Aantal=("inkooporder_nr", "nunique"),
                            )
                        )
                        order_proj = (
                            dsrc.dropna(subset=["inkooporder_nr"])
                            .groupby(["Project-ID_koppeling", "inkooporder_nr"], as_index=False)
                            .agg(Totaal_inkooporder=("Totaal inkooporder", "max"))
                        )
                        project_amounts = (
                            order_proj.groupby("Project-ID_koppeling", as_index=False)
                            .agg(
                                Inkooporder_opdrachtbedrag=("Totaal_inkooporder", lambda s: s.sum(min_count=1)),
                                Aantal_orders=("inkooporder_nr", "nunique"),
                            )
                        )
                        monthly_totals = (
                            monthly.groupby("Project-ID_koppeling", as_index=False)
                            .agg(Termijnbedrag_totaal=("Termijnbedrag_excl_btw", lambda s: s.sum(min_count=1)))
                        )
                        project_amounts = project_amounts.merge(
                            monthly_totals, on="Project-ID_koppeling", how="outer"
                        )

                        # Existing project monthly rows
                        summary_mask = powerbi_plan_project_df["RowType"].eq("Project samenvatting")
                        existing_summary = powerbi_plan_project_df.loc[summary_mask, ["Project-ID", "Period"]].copy()
                        existing_keys = set(
                            zip(
                                existing_summary["Project-ID"].astype(str).str.strip(),
                                existing_summary["Period"].astype(str).str.strip(),
                            )
                        )

                        # RowOrder per project (reuse existing, else append)
                        roworder_map: dict[str, int] = {}
                        for _, rr in powerbi_plan_project_df.loc[:, ["Project-ID", "RowOrder"]].dropna(
                            subset=["Project-ID"]
                        ).iterrows():
                            pid = str(rr["Project-ID"]).strip()
                            if pid and pid not in roworder_map:
                                try:
                                    roworder_map[pid] = int(rr["RowOrder"])
                                except Exception:
                                    continue
                        max_row_order = pd.to_numeric(
                            powerbi_plan_project_df["RowOrder"], errors="coerce"
                        ).max()
                        next_row_order = int(max_row_order) + 1 if pd.notna(max_row_order) else 1

                        # Add missing monthly project rows (termijnen-only projects)
                        add_rows: list[dict[str, Any]] = []
                        for _, r in monthly.iterrows():
                            pid = str(r["Project-ID_koppeling"]).strip()
                            period = f"{int(r['jaar'])}-{int(r['maand']):02d}"
                            if (pid, period) in existing_keys:
                                continue
                            if pid not in roworder_map:
                                roworder_map[pid] = next_row_order
                                next_row_order += 1
                            add_rows.append(
                                {
                                    "Period": period,
                                    "PeriodOrder": int(r["jaar"]) * 100 + int(r["maand"]),
                                    "RowLabel": f"Project-ID: {pid}",
                                    "RowOrder": roworder_map[pid],
                                    "RowType": "Project samenvatting",
                                    "Aantal": int(r["Aantal"]) if pd.notna(r["Aantal"]) else 0,
                                    "Kosten": 0,
                                    "Waarde": None,
                                    "Project-ID": pid,
                                    "Inkooporder": None,
                                    "InkooporderTermijnID": None,
                                    "PO soort": pid[:2].upper() if pid else None,
                                    "Project -Naam": planmatig_project_name_by_id.get(pid),
                                    "Projectgroep": planmatig_project_group_by_id.get(pid),
                                    "Budgethouder": planmatig_budgethouder_by_id.get(pid),
                                    "Inkooporder omschrijving": None,
                                    "Leveranciernaam": None,
                                    "Inkooporder opdrachtbedrag": None,
                                    "Termijnbedrag excl. btw": (
                                        float(r["Termijnbedrag_excl_btw"])
                                        if pd.notna(r["Termijnbedrag_excl_btw"])
                                        else None
                                    ),
                                    "Totaal gefactureerd bedrag (termijnen)": None,
                                    "Aantal termijnen": None,
                                }
                            )
                        if add_rows:
                            powerbi_plan_project_df = pd.concat(
                                [powerbi_plan_project_df, pd.DataFrame(add_rows)],
                                ignore_index=True,
                            )

                        # Ensure totals row exists per project from termijnen source.
                        existing_total_projects = set(
                            powerbi_plan_project_df.loc[
                                powerbi_plan_project_df["RowType"].eq("Project totaal"),
                                "Project-ID",
                            ]
                            .dropna()
                            .astype(str)
                            .str.strip()
                            .tolist()
                        )
                        add_total_rows: list[dict[str, Any]] = []
                        for _, r in project_amounts.iterrows():
                            pid = str(r["Project-ID_koppeling"]).strip()
                            if not pid or pid in existing_total_projects:
                                continue
                            if pid not in roworder_map:
                                roworder_map[pid] = next_row_order
                                next_row_order += 1
                            add_total_rows.append(
                                {
                                    "Period": "Totaal",
                                    "PeriodOrder": 999999,
                                    "RowLabel": f"Project-ID: {pid}",
                                    "RowOrder": roworder_map[pid],
                                    "RowType": "Project totaal",
                                    "Aantal": int(r["Aantal_orders"]) if pd.notna(r["Aantal_orders"]) else 0,
                                    "Kosten": 0,
                                    "Waarde": None,
                                    "Project-ID": pid,
                                    "Inkooporder": None,
                                    "InkooporderTermijnID": None,
                                    "PO soort": pid[:2].upper() if pid else None,
                                    "Project -Naam": planmatig_project_name_by_id.get(pid),
                                    "Projectgroep": planmatig_project_group_by_id.get(pid),
                                    "Budgethouder": planmatig_budgethouder_by_id.get(pid),
                                    "Inkooporder omschrijving": None,
                                    "Leveranciernaam": None,
                                    "Inkooporder opdrachtbedrag": (
                                        float(r["Inkooporder_opdrachtbedrag"])
                                        if pd.notna(r["Inkooporder_opdrachtbedrag"])
                                        else None
                                    ),
                                    "Termijnbedrag excl. btw": (
                                        float(r["Termijnbedrag_totaal"])
                                        if pd.notna(r["Termijnbedrag_totaal"])
                                        else None
                                    ),
                                    "Totaal gefactureerd bedrag (termijnen)": None,
                                    "Aantal termijnen": None,
                                }
                            )
                        if add_total_rows:
                            powerbi_plan_project_df = pd.concat(
                                [powerbi_plan_project_df, pd.DataFrame(add_total_rows)],
                                ignore_index=True,
                            )

                        # Show opdrachtbedrag only on Project totaal rows.
                        amount_by_project = {
                            str(r["Project-ID_koppeling"]).strip(): r["Inkooporder_opdrachtbedrag"]
                            for _, r in project_amounts.iterrows()
                        }
                        term_total_by_project = {
                            str(r["Project-ID_koppeling"]).strip(): r["Termijnbedrag_totaal"]
                            for _, r in project_amounts.iterrows()
                        }
                        powerbi_plan_project_df["Project-ID"] = (
                            powerbi_plan_project_df["Project-ID"].astype(str).str.strip()
                        )
                        summary_rows_mask = powerbi_plan_project_df["RowType"].eq("Project samenvatting")
                        total_rows_mask = powerbi_plan_project_df["RowType"].eq("Project totaal")
                        powerbi_plan_project_df.loc[summary_rows_mask, "Inkooporder opdrachtbedrag"] = None
                        powerbi_plan_project_df.loc[total_rows_mask, "Inkooporder opdrachtbedrag"] = (
                            powerbi_plan_project_df.loc[total_rows_mask, "Project-ID"]
                            .map(lambda pid: amount_by_project.get(str(pid).strip()))
                        )
                        powerbi_plan_project_df.loc[total_rows_mask, "Inkooporder opdrachtbedrag"] = pd.to_numeric(
                            powerbi_plan_project_df.loc[total_rows_mask, "Inkooporder opdrachtbedrag"],
                            errors="coerce",
                        )

                        # Make monthly termijn amount source-driven per project+period.
                        monthly_map = {
                            (str(r["Project-ID_koppeling"]).strip(), f"{int(r['jaar'])}-{int(r['maand']):02d}"): r["Termijnbedrag_excl_btw"]
                            for _, r in monthly.iterrows()
                        }
                        powerbi_plan_project_df.loc[summary_rows_mask, "Termijnbedrag excl. btw"] = (
                            powerbi_plan_project_df.loc[summary_rows_mask]
                            .apply(
                                lambda r: (
                                    float(monthly_map.get((str(r["Project-ID"]).strip(), str(r["Period"]).strip())))
                                    if pd.notna(monthly_map.get((str(r["Project-ID"]).strip(), str(r["Period"]).strip())))
                                    else r.get("Termijnbedrag excl. btw")
                                ),
                                axis=1,
                            )
                        )
                        powerbi_plan_project_df.loc[total_rows_mask, "Termijnbedrag excl. btw"] = (
                            powerbi_plan_project_df.loc[total_rows_mask, "Project-ID"]
                            .map(lambda pid: term_total_by_project.get(str(pid).strip()))
                        )
                        powerbi_plan_project_df.loc[total_rows_mask, "Termijnbedrag excl. btw"] = (
                            pd.to_numeric(
                                powerbi_plan_project_df.loc[total_rows_mask, "Termijnbedrag excl. btw"],
                                errors="coerce",
                            )
                        )

            # User request: keep these two columns out of project-level tab.
            project_cols = [
                c for c in cols
                if c not in {
                    "Aantal",
                    "Btw Hoog",
                    "Btw Laag",
                    "Termijnbedrag incl. btw",
                    "Totaal gefactureerd bedrag (termijnen)",
                    "Aantal termijnen",
                }
            ]
            termijnen_cols = [
                c for c in cols
                if c not in {"Aantal termijnen"}
            ]
            powerbi_plan_project_df = powerbi_plan_project_df.reindex(columns=project_cols)
            powerbi_plan_termijnen_df = powerbi_plan_termijnen_df.reindex(columns=termijnen_cols)

            powerbi_plan_project_df.to_excel(
                writer,
                sheet_name="overzicht_PowerBI_planmatig",
                index=False,
            )
            powerbi_plan_termijnen_df.to_excel(
                writer,
                sheet_name="overzicht_PowerBI_termijnen",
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
    parser.add_argument(
        "--planmatig-termijnen",
        type=str,
        help=(
            "Optioneel: pad naar het planmatig inkoopordertermijnen Excel-bestand. "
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
    if args.planmatig_termijnen:
        cfg.planmatig_termijnen_rel_path = Path(args.planmatig_termijnen)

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

    print("Lees planmatig inkoopordertermijnen...")
    df_planmatig_termijnen = load_planmatig_inkoopordertermijnen(cfg)
    print(f"Aantal rijen in planmatig inkoopordertermijnen: {len(df_planmatig_termijnen)}")
    print(
        f"Unieke inkooporder_nr in planmatig inkoopordertermijnen: "
        f"{df_planmatig_termijnen['inkooporder_nr'].nunique()}"
    )

    print("Verrijk planmatig met termijneninformatie...")
    df_planmatig_final = merge_planmatig_with_termijnen(
        df_planmatig_final,
        df_planmatig_termijnen,
    )

    print("Schrijf rapport naar Excel...")
    output_path = write_report(
        overview_table,
        df_erp,
        cfg,
        df_planmatig=df_planmatig_final,
        df_planmatig_termijnen=df_planmatig_termijnen,
    )
    print(f"Rapport geschreven naar: {output_path}")


if __name__ == "__main__":
    main()

