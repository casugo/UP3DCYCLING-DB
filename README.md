# 3D Printing Materials & Blends Dashboard

Interactive dashboard to explore and compare **recycled polymers, blends, processing
conditions, printing parameters and print quality** for pellet-based 3D printing.

The data lives in an Excel workbook (`data/materials_database.xlsx`) that is designed
as a **relational database**: every sheet is a table with a unique ID and sheets
reference each other by ID. That makes the jump to SQLite / PostgreSQL trivial
later (`scripts/export_sqlite.py` already does it).

Built with [Shiny for Python](https://shiny.posit.co/py/) + Plotly (no `shinywidgets`, to avoid Windows long-path install errors), ready to run in
[Positron](https://positron.posit.co/).

---

## Dashboard pages

| Page | What you can do |
|---|---|
| **Overview** | Counts, blend composition (wt.%), how complete each sheet is, automatic data-quality checks |
| **Materials** | Compare any material property (density, MFI, Tg, Tm…) and plot one property against another |
| **Property comparison** | Bar chart (mean ± std dev) of any measured property for blends and pure materials; comparison matrix across properties; effect of the wt.% of a component on a property |
| **Printing & quality** | Overall quality score per blend, print success rate, 1–5 quality profile (radar), process window (printing parameter vs. quality) |
| **Data explorer** | Filterable tables for every sheet + CSV download |
| **Data dictionary** | The columns of every sheet |

Sidebar: choose **My data**, **Demo (synthetic)** or **upload** any workbook with the
same structure; filter by polymer family or compatibilized blends.

> ⚠️ `data/demo/demo_database.xlsx` contains **synthetic data** generated to show what
> the dashboard looks like once the database is filled. It is not real measurements.

---

## Run it in Positron

1. **Clone** the repository (or *File → Open Folder* on the downloaded folder).
   ```bash
   git clone https://github.com/<your-user>/<your-repo>.git
   ```
2. **Create a Python environment**: in Positron open the interpreter picker (top-right)
   → *New Interpreter Session* → *Python* → *Create Venv* (or in a terminal):
   ```bash
   python -m venv .venv
   ```
   ```bash
   source .venv/bin/activate        # Windows: .venv\Scripts\activate
   ```
   ```bash
   pip install -r requirements-dev.txt
   ```
3. **Open `app.py`** and click the **▶ Run Shiny App** button at the top of the editor.
   The dashboard opens in Positron's Viewer pane. With `--reload`, edits to the code
   refresh the app automatically.

   From a terminal instead:
   ```bash
   shiny run --reload --launch-browser app.py
   ```

There is also a *Run and Debug* configuration (`.vscode/launch.json`) called
**Shiny: run dashboard**.

---

## Daily workflow

1. Open `data/materials_database.xlsx` in Excel / LibreOffice and add rows
   (read the `README` sheet in the workbook first — drop-down lists and comments guide you).
2. Save, then press **Reload data** in the dashboard.
3. Check the **Data-quality checks** table on the Overview page (or run the validator):
   ```bash
   python -m src.validate data/materials_database.xlsx
   ```
4. Commit and push. GitHub Actions validates the workbook, runs the tests and builds
   a SQLite copy of the database (downloadable as a workflow artifact).

---

## Project structure

```
├── app.py                        # Shiny dashboard
├── src/
│   ├── schema.py                 # single source of truth: sheets, columns, keys, lists
│   ├── data.py                   # load + clean the Excel workbook
│   └── validate.py               # data-quality checks (CLI + used by the app)
├── scripts/
│   ├── build_template.py         # regenerates the Excel template and the demo data
│   └── export_sqlite.py          # Excel -> SQLite with primary/foreign keys
├── data/
│   ├── materials_database.xlsx   # YOUR data (v2 template)
│   ├── template_empty.xlsx       # empty v2 template
│   └── demo/demo_database.xlsx   # synthetic demo data
├── docs/
│   ├── EXCEL_RECOMMENDATIONS.md  # what changed from v1 and ideas for the workbook
│   ├── schema.sql                # SQL schema generated from src/schema.py
│   └── Base_datos_original_v1.xlsx
├── tests/                        # pytest
└── .github/workflows/validate.yml
```

## Adding a column or a property

* **New column**: add it to `SHEETS` in `src/schema.py`, then run
  `python scripts/build_template.py` to regenerate the template — or just add the
  column at the end of the sheet: unknown columns are kept and shown in the explorer.
* **New measured property** (e.g. *HDT*): add it to the `Properties` sheet of the
  workbook and use exactly that name in `Characterization`. It appears in the
  comparison pages automatically.

> `scripts/build_template.py` **overwrites** `data/materials_database.xlsx` with the
> rows written in the script. Once you are entering data in Excel, use it only to
> regenerate `template_empty.xlsx` / the demo, or edit the script first.

## Towards a real database

```bash
python scripts/export_sqlite.py data/materials_database.xlsx data/materials.db
```

The resulting SQLite file has the same tables, primary keys and foreign keys
(see `docs/schema.sql`). The next steps, when the group outgrows Excel, are
described in `docs/EXCEL_RECOMMENDATIONS.md`.
