"""
Load and clean the materials database from an Excel workbook.

    from src.data import load_database
    db = load_database("data/materials_database.xlsx")
    db["Materials"]          # clean DataFrame
    db.blend_components      # blend composition, long format
    db.properties            # characterization rows + entity labels
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from .schema import (
    BLEND_COMPONENTS, COLUMN_ALIASES, COLUMN_LISTS, MATERIAL_NUMERIC,
    PROPERTY_CATALOG, PROPERTY_CATALOG_COLUMNS, QUALITY_SCALES, SHEETS, VALUE_ALIASES,
)

_ID_COLS = {c for spec in SHEETS.values() for c in spec["columns"] if c.endswith("_ID")}
_NUMERIC_SUFFIXES = ("_C", "_mm", "_pct", "_g", "_min", "_s", "_n", "_h", "_kg", "_um",
                     "_rpm", "_g_cm3", "_g_10min", "_Pa_s", "_1_5")
_NUMERIC_EXTRA = {"Value", "Std_dev", "Recycling_cycles", *QUALITY_SCALES, *MATERIAL_NUMERIC}
_CATEGORICAL = {col for (_, col) in COLUMN_LISTS}


def is_numeric_col(col: str) -> bool:
    return col not in _ID_COLS and (col in _NUMERIC_EXTRA or col.endswith(_NUMERIC_SUFFIXES))


_num_re = re.compile(r"[-+]?\d+(?:[.,]\d+)?")


def to_number(value) -> float:
    """'3mm ' -> 3.0 ; '4,4' -> 4.4 ; 'N/A' -> NaN ; formulas -> NaN."""
    if value is None or value is pd.NA or (isinstance(value, float) and pd.isna(value)):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if not s or s.startswith("=") or s.upper() in {"N/A", "NA", "-", "ND", "N.D."}:
        return float("nan")
    m = _num_re.search(s)
    return float(m.group().replace(",", ".")) if m else float("nan")


def _clean_text(value):
    if value is None or value is pd.NA or (isinstance(value, float) and pd.isna(value)):
        return pd.NA
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    s = re.sub(r"\s+", " ", str(value)).strip()
    if not s or s.upper() in {"N/A", "NA"} or s.startswith("="):
        return pd.NA
    return s


def _normalize_id(value):
    """1 -> '1', 1.0 -> '1', ' B001 ' -> 'B001'."""
    if value is None or value is pd.NA or (isinstance(value, float) and pd.isna(value)):
        return pd.NA
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = str(value).strip()
    return s if s else pd.NA


@dataclass
class Database:
    path: str
    sheets: dict[str, pd.DataFrame]
    blend_components: pd.DataFrame = field(default_factory=pd.DataFrame)
    properties: pd.DataFrame = field(default_factory=pd.DataFrame)
    catalog: pd.DataFrame = field(default_factory=pd.DataFrame)

    def __getitem__(self, name: str) -> pd.DataFrame:
        return self.sheets[name]

    def counts(self) -> dict[str, int]:
        return {k: len(v) for k, v in self.sheets.items()}

    def material_label(self, material_id) -> str:
        m = self.sheets["Materials"]
        hit = m.loc[m["Material_ID"] == material_id, "Material_name"]
        return str(hit.iloc[0]) if len(hit) and pd.notna(hit.iloc[0]) else str(material_id)


def _read_sheet(xls: pd.ExcelFile, name: str) -> pd.DataFrame:
    spec = SHEETS[name]
    if name not in xls.sheet_names:
        return pd.DataFrame({c: pd.Series(dtype="object") for c in spec["columns"]})
    df = pd.read_excel(xls, sheet_name=name, dtype=object)
    cols = []
    for c in df.columns:
        c = str(c)
        cols.append(COLUMN_ALIASES.get(c, COLUMN_ALIASES.get(c.strip(), c.strip())))
    df.columns = cols
    df = df.loc[:, ~df.columns.duplicated()]
    for col in spec["columns"]:
        if col not in df.columns:
            df[col] = pd.NA
    # Extra columns added by the user are kept at the end
    extra = [c for c in df.columns if c not in spec["columns"] and not c.startswith("Unnamed")]
    df = df[spec["columns"] + extra].copy()

    for col in df.columns:
        if col in _ID_COLS:
            df[col] = df[col].map(_normalize_id).astype("string")
        elif is_numeric_col(col):
            df[col] = pd.to_numeric(df[col].map(to_number), errors="coerce")
        else:
            s = df[col].map(_clean_text)
            if col in _CATEGORICAL:
                s = s.map(lambda v: VALUE_ALIASES.get(str(v).lower(), v) if pd.notna(v) else v)
            df[col] = s.astype("string")

    # Drop empty rows (e.g. rows that only contain the Total_wt_pct formula)
    content_cols = [c for c in df.columns if c not in {"Total_wt_pct", "Yield_pct", "Blend_name"}]
    return df.dropna(how="all", subset=content_cols).reset_index(drop=True)


def _assign_missing_ids(df: pd.DataFrame, pk: str, prefix: str) -> pd.DataFrame:
    """Rows without a primary key get a provisional one (e.g. 'M?001')."""
    missing = df[pk].isna()
    if missing.any():
        df.loc[missing, pk] = [f"{prefix}?{i + 1:03d}" for i in df.index[missing]]
    return df


def load_database(path: str | Path) -> Database:
    path = str(path)
    with pd.ExcelFile(path, engine="openpyxl") as xls:
        sheets = {name: _read_sheet(xls, name) for name in SHEETS}
        if "Properties" in xls.sheet_names:
            catalog = pd.read_excel(xls, "Properties")
        else:
            catalog = pd.DataFrame(PROPERTY_CATALOG, columns=PROPERTY_CATALOG_COLUMNS)

    for name, spec in SHEETS.items():
        sheets[name] = _assign_missing_ids(sheets[name], spec["pk"], spec["prefix"])

    mats = sheets["Materials"]
    id_to_name = {i: n for i, n in zip(mats["Material_ID"], mats["Material_name"]) if pd.notna(n)}
    name_to_id = {str(n).lower(): i for i, n in id_to_name.items()}
    known_ids = set(mats["Material_ID"].dropna())

    def resolve(ref):
        """Blends may reference materials by ID or by name (v1 used names)."""
        if pd.isna(ref) or ref in known_ids:
            return ref
        return name_to_id.get(str(ref).strip().lower(), ref)

    def label(ref):
        return pd.NA if pd.isna(ref) else id_to_name.get(ref, ref)

    blends = sheets["Blends"]
    for id_col, _, _ in BLEND_COMPONENTS:
        blends[id_col] = blends[id_col].map(resolve).astype("string")
    sheets["Characterization"]["Material_ID"] = (
        sheets["Characterization"]["Material_ID"].map(resolve).astype("string"))

    # Totals and automatic names
    pct_cols = [p for _, p, _ in BLEND_COMPONENTS]
    blends["Total_wt_pct"] = blends[pct_cols].sum(axis=1, min_count=1)
    auto = []
    for _, row in blends.iterrows():
        main = [(label(row[i]), row[p]) for i, p, t in BLEND_COMPONENTS if t == "Material" and pd.notna(row[i])]
        name = "/".join(str(n) for n, _ in main)
        if main and all(pd.notna(p) for _, p in main):
            name += " " + "/".join(f"{p:g}" for _, p in main)
        for i, p, t in BLEND_COMPONENTS:
            if t != "Material" and pd.notna(row[i]):
                name += f" + {row[p]:g}% {label(row[i])}" if pd.notna(row[p]) else f" + {label(row[i])}"
        auto.append(name.strip() or row["Blend_ID"])
    blends["Blend_name"] = blends["Blend_name"].fillna(pd.Series(auto, dtype="string", index=blends.index))
    sheets["Blends"] = blends

    # Blend composition, long format
    rows = []
    for _, row in blends.iterrows():
        for id_col, pct_col, kind in BLEND_COMPONENTS:
            if pd.notna(row[id_col]):
                rows.append({"Blend_ID": row["Blend_ID"], "Blend_name": row["Blend_name"],
                             "Component_ID": row[id_col], "Component": label(row[id_col]),
                             "Type": kind, "wt_pct": row[pct_col]})
    comp = pd.DataFrame(rows, columns=["Blend_ID", "Blend_name", "Component_ID",
                                       "Component", "Type", "wt_pct"])

    # Characterization + which entity (material or blend) each value belongs to
    ch = sheets["Characterization"].copy()
    blend_name = dict(zip(blends["Blend_ID"], blends["Blend_name"]))
    ch["Entity_type"] = ch["Blend_ID"].notna().map({True: "Blend", False: "Material"})
    ch["Entity_ID"] = ch["Blend_ID"].fillna(ch["Material_ID"])
    ch["Entity"] = [blend_name.get(b, b) if pd.notna(b) else label(m)
                    for b, m in zip(ch["Blend_ID"], ch["Material_ID"])]
    ch = ch[ch["Property"].notna() & ch["Value"].notna()].reset_index(drop=True)

    return Database(path=path, sheets=sheets, blend_components=comp,
                    properties=ch, catalog=catalog)


def completeness(df: pd.DataFrame) -> pd.Series:
    """% of filled cells per column (to track how complete the database is)."""
    if df.empty:
        return pd.Series(0.0, index=df.columns)
    return df.notna().mean().mul(100).round(0)
