"""
Export the Excel workbook to a relational SQLite database (with primary and
foreign keys). This is the first step to move from Excel to a real database
(SQLite -> PostgreSQL/Supabase later; the same schema applies).

    python scripts/export_sqlite.py data/materials_database.xlsx data/materials.db
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.data import is_numeric_col, load_database  # noqa: E402
from src.schema import FOREIGN_KEYS, SHEETS  # noqa: E402


def create_schema_sql() -> str:
    stmts = []
    for name, spec in SHEETS.items():
        cols = []
        for c in spec["columns"]:
            typ = "REAL" if is_numeric_col(c) else "TEXT"
            cols.append(f'  "{c}" {typ}' + (" PRIMARY KEY" if c == spec["pk"] else ""))
        for (sheet, col), ref in FOREIGN_KEYS.items():
            if sheet == name:
                cols.append(f'  FOREIGN KEY ("{col}") REFERENCES "{ref}"("{SHEETS[ref]["pk"]}")')
        stmts.append(f'CREATE TABLE "{name}" (\n' + ",\n".join(cols) + "\n);")
    stmts.append('CREATE TABLE "Properties" ("Property" TEXT PRIMARY KEY, "Unit" TEXT, '
                 '"Suggested_standard" TEXT, "Category" TEXT, "Higher_is_better" TEXT);')
    stmts.append("""CREATE VIEW v_blend_properties AS
SELECT c.*, b.Blend_name FROM Characterization c LEFT JOIN Blends b USING (Blend_ID);""")
    return "\n\n".join(stmts) + "\n"


def export(xlsx: str, db_path: str) -> None:
    db = load_database(xlsx)
    Path(db_path).unlink(missing_ok=True)
    con = sqlite3.connect(db_path)
    con.executescript(create_schema_sql())
    for name, spec in SHEETS.items():
        df = db[name][spec["columns"]]
        df = df.astype(object).where(df.notna(), None)
        ph = ",".join("?" * len(df.columns))
        con.executemany(f'INSERT INTO "{name}" VALUES ({ph})', df.itertuples(index=False, name=None))
    cat = db.catalog.astype(object).where(db.catalog.notna(), None)
    con.executemany('INSERT INTO "Properties" VALUES (?,?,?,?,?)', cat.iloc[:, :5].itertuples(index=False, name=None))
    con.commit()
    con.close()
    print(f"SQLite database written to {db_path}  ({db.counts()})")


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else "data/materials_database.xlsx"
    dst = sys.argv[2] if len(sys.argv) > 2 else "data/materials.db"
    if len(sys.argv) > 1 and sys.argv[1] == "--schema":
        print(create_schema_sql())
    else:
        export(src, dst)
