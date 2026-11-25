# Excel workbook: changes from v1 and recommendations

## What changed in the v2 template (`data/materials_database.xlsx`)

| Area | v1 | v2 | Why |
|---|---|---|---|
| Language | Mixed Spanish / English column names | All English, unit in the name (`_C`, `_mm`, `_pct`) | Consistent, code-friendly, international collaboration |
| IDs | `Material_ID` empty, `Blend_ID` = 1, 2, 3 | `M001`, `B001`, `PR001`, `P001`, `C0001`, `Q0001` | Without IDs sheets cannot be linked; prefixes avoid mixing tables |
| References | Blends used names (`rPET`) | Blends use IDs (`M001`) | Names change or get misspelled (`rPET ` with a space); IDs don't |
| Compatibilizers | Free text in Blends (`SEBS G1650`) | Registered as materials with `Role = Compatibilizer` | Their properties can be stored and compared too |
| Numbers | `'3mm '` (text) | `3` in `Particle_size_mm` | Text cannot be plotted or filtered |
| `Origin` | Mixed origin and waste type (`Cristalline bottle`) | `Origin` (recycled/virgin) + `Waste_source` (bottle, cap…) | Two different questions, two columns |
| Characterization | Only linked to blends | `Material_ID` **or** `Blend_ID` | Compare blends against their pure components |
| Property names | Free text | `Properties` sheet (catalog with unit and standard) | `Tensile strength` vs `tensile str.` vs `Resistencia tracción` would be three different properties |
| Drop-down lists | None | `Lists` sheet + data validation | Fewer typos (`Baja`/`baja`/`Low`) |
| New fields | – | `MFI_load_kg`, `Crystallinity_pct`, `Moisture_pct`, `Screw_speed_rpm`, `Yield_pct` (auto), `Date` in Characterization | MFI is meaningless without load; moisture matters a lot for rPET; yield tracks material losses |
| Typos | `Tecnology`, `Cristalline`, `Polystyren`, `Pot yaourt` | Fixed | – |
| Totals | `=SUM(...)` on 200 empty rows | Formula stays blank until a % is entered; validator checks = 100 | Cleaner, and errors are reported |

The loader still reads the v1 workbook (`docs/Base_datos_original_v1.xlsx`): old column
names are mapped automatically (`src/schema.py → COLUMN_ALIASES`).

## Recommendations for data entry

1. **One property per row in `Characterization`** (long format) — never add a column
   per property. Adding a new test then requires no structural change.
2. **Always report `Std_dev` and `Replicates_n`.** Comparisons without dispersion are
   misleading; the dashboard draws error bars from these columns.
3. **Record test conditions** (`Test_temp_C`, `Relative_humidity_pct`, `Test_standard`)
   and, for printed specimens, link the `Print_ID`: properties of printed parts depend on
   orientation, infill and layer height.
4. **Keep the raw files.** Put the path or link to the raw curve (DSC, tensile, rheology)
   in `Data_file`; store files in a shared folder or a `raw/` directory (Git LFS if large).
5. **Never delete or reuse an ID.** If a record is wrong, correct it or mark it in `Notes`.
6. **Quality scales 1–5 always mean 5 = best** (for defects: 5 = no defect), so that
   radar charts and averages are comparable.
7. **Run the validator before committing**: `python -m src.validate data/materials_database.xlsx`.

## Ideas for the future

* **Supplier datasheet vs. measured values**: add `Value_source` (`Datasheet` / `Measured` /
  `Literature`) to `Characterization` to separate reference values from your own data.
* **Recycling / reprocessing cycles** as an experimental variable: one `Processing` row per
  cycle, with `Recycling_cycles` → plot property degradation vs. number of cycles.
* **Rheology & DSC curves**: a `Curves` table (`Characterization_ID`, `x`, `y`) to overlay
  full curves in the dashboard, not just single values.
* **Images**: column `Image_file` in `Print_Quality` (photo of the part, SEM of the
  fracture surface) shown in the dashboard.
* **Cost & sustainability**: `Cost_eur_kg`, `CO2_kg_kg` in `Materials` → cost/CO₂ of each
  blend computed from the composition.
* **Machine-learning ready**: the `Printing` + `Print_Quality` join is already a feature
  table (parameters → quality). With ~100+ prints, a simple model can suggest process windows.
* **Moving off Excel** (when several people enter data at the same time):
  1. `scripts/export_sqlite.py` → SQLite file (works today).
  2. PostgreSQL (e.g. Supabase, free tier) with the same schema (`docs/schema.sql`);
     the dashboard only needs `load_database()` changed to read from SQL.
  3. Data-entry forms (a Shiny "Add record" page, or Google Forms → sheet) so nobody edits
     the tables directly.
