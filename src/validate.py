"""
Data-quality checks. Returns a DataFrame of issues (Level, Sheet, Row_ID, Column, Message).

Run from the command line:  python -m src.validate data/materials_database.xlsx
Exit code is 1 if there are errors (useful in GitHub Actions).
"""
from __future__ import annotations

import sys

import pandas as pd

from .data import Database, load_database
from .schema import FOREIGN_KEYS, QUALITY_SCALES, SHEETS

TOLERANCE_WT = 0.5  # allowed deviation from 100 wt.%


def validate(db: Database) -> pd.DataFrame:
    issues: list[dict] = []

    def add(level, sheet, row_id, column, msg):
        issues.append({"Level": level, "Sheet": sheet, "Row_ID": row_id, "Column": column, "Message": msg})

    # Primary keys
    for name, spec in SHEETS.items():
        df, pk = db[name], spec["pk"]
        for rid in df.loc[df[pk].str.contains(r"\?", na=False), pk]:
            add("warning", name, rid, pk, "Missing ID - a provisional ID was assigned.")
        for rid in df.loc[df[pk].duplicated(keep=False), pk].unique():
            add("error", name, rid, pk, "Duplicated ID.")

    # Foreign keys
    for (sheet, col), ref_sheet in FOREIGN_KEYS.items():
        df = db[sheet]
        valid = set(db[ref_sheet][SHEETS[ref_sheet]["pk"]].dropna())
        pk = SHEETS[sheet]["pk"]
        bad = df[df[col].notna() & ~df[col].isin(valid)]
        for _, r in bad.iterrows():
            add("error" if ref_sheet != "Materials" else "warning", sheet, r[pk], col,
                f"'{r[col]}' does not exist in {ref_sheet}.")

    # Blends add up to 100 wt.%
    for _, r in db["Blends"].iterrows():
        t = r["Total_wt_pct"]
        if pd.isna(t):
            add("warning", "Blends", r["Blend_ID"], "Total_wt_pct", "No percentages entered.")
        elif abs(t - 100) > TOLERANCE_WT:
            add("error", "Blends", r["Blend_ID"], "Total_wt_pct", f"Composition adds up to {t:g} wt.% (expected 100).")

    # Characterization rows must point to a material or a blend
    ch = db["Characterization"]
    for _, r in ch[ch["Material_ID"].isna() & ch["Blend_ID"].isna()].iterrows():
        add("error", "Characterization", r["Characterization_ID"], "Material_ID/Blend_ID",
            "Row is not linked to any material or blend.")
    for _, r in ch[ch["Property"].notna() & ch["Value"].isna()].iterrows():
        add("warning", "Characterization", r["Characterization_ID"], "Value", "Property without a numeric value.")

    # Property names and units match the catalog
    cat = db.catalog.set_index("Property")["Unit"].to_dict() if not db.catalog.empty else {}
    for _, r in ch[ch["Property"].notna()].iterrows():
        p = r["Property"]
        if p not in cat:
            add("warning", "Characterization", r["Characterization_ID"], "Property",
                f"'{p}' is not in the Properties catalog (check spelling or add it).")
        elif pd.notna(r["Unit"]) and str(r["Unit"]) != str(cat[p]):
            add("warning", "Characterization", r["Characterization_ID"], "Unit",
                f"Unit '{r['Unit']}' differs from catalog unit '{cat[p]}'.")

    # Quality scales 1-5
    q = db["Print_Quality"]
    for col in QUALITY_SCALES + ["Overall_score_1_5"]:
        for _, r in q[q[col].notna() & ~q[col].between(1, 5)].iterrows():
            add("error", "Print_Quality", r["Quality_ID"], col, f"Value {r[col]:g} outside the 1-5 scale.")

    return pd.DataFrame(issues, columns=["Level", "Sheet", "Row_ID", "Column", "Message"])


def main(argv: list[str]) -> int:
    path = argv[1] if len(argv) > 1 else "data/materials_database.xlsx"
    db = load_database(path)
    issues = validate(db)
    print(f"File: {path}")
    print("Rows per sheet:", db.counts())
    if issues.empty:
        print("OK - no issues found.")
        return 0
    with pd.option_context("display.max_rows", 500, "display.width", 200, "display.max_colwidth", 80):
        print(issues.to_string(index=False))
    n_err = (issues["Level"] == "error").sum()
    print(f"\n{n_err} error(s), {len(issues) - n_err} warning(s).")
    return 1 if n_err else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
