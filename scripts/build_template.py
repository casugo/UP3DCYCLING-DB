"""
Builds the Excel workbooks used by the dashboard:

  data/materials_database.xlsx      -> v2 template with your real data migrated from v1
  data/demo/demo_database.xlsx      -> SYNTHETIC demo data (for trying the dashboard only)
  data/template_empty.xlsx          -> empty v2 template

    python scripts/build_template.py
"""
from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.schema import (  # noqa: E402
    COLUMN_LISTS, LISTS, PROPERTY_CATALOG, PROPERTY_CATALOG_COLUMNS, SCHEMA_VERSION, SHEETS,
)

N_TEMPLATE_ROWS = 300
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
KEY_FILL = PatternFill("solid", fgColor="2E6DA4")
HEADER_FONT = Font(bold=True, color="FFFFFF")

COLUMN_HELP = {
    "Material_ID": "Unique ID, e.g. M001. Never reuse an ID.",
    "Role": "Matrix, Compatibilizer, Additive or Filler.",
    "Origin": "Recycled (post-consumer / post-industrial), virgin or bio-based.",
    "Waste_source": "What the waste was, e.g. 'Crystalline bottle', 'Yogurt cup'.",
    "Particle_size_mm": "Number only, in mm (write 3, not '3mm').",
    "MFI_load_kg": "Load used for MFI (e.g. 2.16 kg). Needed to compare MFI values.",
    "Material_1_ID": "Use the Material_ID from the Materials sheet (e.g. M001).",
    "Compatibilizer_ID": "Register compatibilizers in Materials too, then use their ID.",
    "Total_wt_pct": "Automatic. Must be 100.",
    "Material_ID": "Fill Material_ID for a pure material OR Blend_ID for a blend.",
    "Property": "Use a name from the Properties sheet so values can be compared.",
    "Value": "Mean value (number only).",
    "Std_dev": "Standard deviation of the replicates.",
    "Overall_score_1_5": "1 = very poor, 5 = excellent.",
}
# The same column name can appear in several sheets; per-sheet help wins.
SHEET_COLUMN_HELP = {
    ("Characterization", "Material_ID"): "Fill Material_ID for a pure material OR Blend_ID for a blend.",
    ("Materials", "Material_ID"): "Unique ID, e.g. M001. Never reuse an ID.",
}


def _style_header(ws, sheet: str, columns: list[str], pk: str | None):
    for j, col in enumerate(columns, start=1):
        c = ws.cell(row=1, column=j, value=col)
        c.fill = KEY_FILL if col == pk or col.endswith("_ID") else HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        help_text = SHEET_COLUMN_HELP.get((sheet, col), COLUMN_HELP.get(col))
        if help_text:
            c.comment = Comment(help_text, "template")
        ws.column_dimensions[get_column_letter(j)].width = max(12, min(28, len(col) + 3))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"


def build_workbook(path: Path, data: dict[str, list[dict]], title_note: str = ""):
    wb = Workbook()

    # README
    ws = wb.active
    ws.title = "README"
    ws["A1"] = f"3D Printing Materials & Blends Database  (schema v{SCHEMA_VERSION})"
    ws["A1"].font = Font(bold=True, size=14)
    if title_note:
        ws["A2"] = title_note
        ws["A2"].font = Font(bold=True, color="C00000")
    ws.append([])
    ws.append(["Sheet", "Primary key", "What to record"])
    for c in ws[ws.max_row]:
        c.font, c.fill = HEADER_FONT, HEADER_FILL
    for name, spec in SHEETS.items():
        ws.append([name, spec["pk"], spec["description"]])
    ws.append(["Properties", "Property", "Catalog of properties and units. Use these names in Characterization."])
    ws.append(["Lists", "-", "Values for the drop-down menus. You can add values at the end of each column."])
    ws.append([])
    rules = [
        "RULES",
        "1. One row = one record. Do not merge cells or leave blank rows in between.",
        "2. IDs are unique and never change: M001 (material), B001 (blend), PR001 (processing), P001 (print), C0001, Q0001.",
        "3. Reference other sheets by ID (e.g. Blends.Material_1_ID = M001), not by name.",
        "4. Numbers only in numeric columns; the unit is in the column name (_C, _mm, _pct...).",
        "5. Compatibilizers and additives are also materials: register them in Materials.",
        "6. Characterization is long format: one row per property and sample. Link it to a Material_ID OR a Blend_ID.",
        "7. Run 'python -m src.validate <file>' before committing to check the data.",
    ]
    for r in rules:
        ws.append([r])
    ws[f"A{ws.max_row - len(rules) + 1}"].font = Font(bold=True)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 95

    # Lists sheet (named ranges for drop-downs)
    wl = wb.create_sheet("Lists")
    for j, (lname, values) in enumerate(LISTS.items(), start=1):
        wl.cell(row=1, column=j, value=lname).font = Font(bold=True)
        for i, v in enumerate(values, start=2):
            wl.cell(row=i, column=j, value=v)
        wl.column_dimensions[get_column_letter(j)].width = 26
    list_ranges = {lname: f"Lists!${get_column_letter(j)}$2:${get_column_letter(j)}$30"
                   for j, lname in enumerate(LISTS, start=1)}

    # Data sheets
    for name, spec in SHEETS.items():
        ws = wb.create_sheet(name)
        cols = spec["columns"]
        _style_header(ws, name, cols, spec["pk"])
        rows = data.get(name, [])
        for i, rec in enumerate(rows, start=2):
            for j, col in enumerate(cols, start=1):
                v = rec.get(col)
                if v is not None:
                    ws.cell(row=i, column=j, value=v)
        # Drop-downs
        for (sheet, col), lname in COLUMN_LISTS.items():
            if sheet == name and col in cols:
                letter = get_column_letter(cols.index(col) + 1)
                dv = DataValidation(type="list", formula1=list_ranges[lname], allow_blank=True,
                                    showErrorMessage=False)
                dv.add(f"{letter}2:{letter}{N_TEMPLATE_ROWS}")
                ws.add_data_validation(dv)
        # Automatic total in Blends
        if name == "Blends":
            idx = {c: get_column_letter(cols.index(c) + 1) for c in cols}
            pcts = ["Material_1_wt_pct", "Material_2_wt_pct", "Material_3_wt_pct",
                    "Additive_wt_pct", "Compatibilizer_wt_pct"]
            for r in range(2, N_TEMPLATE_ROWS + 1):
                ws[f"{idx['Total_wt_pct']}{r}"] = (
                    f'=IF(COUNT({",".join(idx[p] + str(r) for p in pcts)})=0,"",'
                    f'SUM({",".join(idx[p] + str(r) for p in pcts)}))')
        if name == "Processing":
            idx = {c: get_column_letter(cols.index(c) + 1) for c in cols}
            for r in range(2, N_TEMPLATE_ROWS + 1):
                mi, mo = f"{idx['Mass_in_g']}{r}", f"{idx['Mass_out_g']}{r}"
                ws[f"{idx['Yield_pct']}{r}"] = f'=IF(AND(ISNUMBER({mi}),{mi}>0,ISNUMBER({mo})),ROUND({mo}/{mi}*100,1),"")'

    # Properties catalog
    wp = wb.create_sheet("Properties")
    _style_header(wp, "Properties", PROPERTY_CATALOG_COLUMNS, "Property")
    for row in PROPERTY_CATALOG:
        wp.append(list(row))
    wp.column_dimensions["A"].width = 28
    wp.column_dimensions["C"].width = 28

    # Glossary
    wg = wb.create_sheet("Glossary")
    _style_header(wg, "Glossary", ["Term", "Description"], None)
    for t, d in [
        ("wt.%", "Mass percentage."), ("MFI / MFR", "Melt flow index / rate (report temperature and load)."),
        ("Tg", "Glass transition temperature."), ("Tm", "Melting temperature."),
        ("Tc", "Crystallization temperature."), ("T1/T2/T3", "Barrel zone temperatures; adapt to your equipment."),
        ("FGF", "Fused granular fabrication (pellet-based 3D printing)."),
        ("Printability", "Ability to produce a stable, complete part."),
        ("Warping", "Deformation or lifting of the part during printing (5 = none)."),
        ("Delamination", "Separation between printed layers (5 = none)."),
        ("Blend_ID", "Unique ID of a formulation, independent of processing conditions."),
    ]:
        wg.append([t, d])
    wg.column_dimensions["A"].width = 16
    wg.column_dimensions["B"].width = 80

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    print("written", path.relative_to(ROOT))


# ---------------------------------------------------------------------------
# Real data migrated from the v1 workbook
# ---------------------------------------------------------------------------
REAL = {
    "Materials": [
        dict(Material_ID="M001", Material_name="rPET", Role="Matrix", Polymer="Polyethylene terephthalate",
             Polymer_family="PET", Origin="Post-consumer recycled", Waste_source="Crystalline bottle",
             State="Flakes", Supplier="Receptacles", Color="White", Initial_form="Bottle",
             Particle_size_mm=3, Recycling_cycles=1),
        dict(Material_ID="M002", Material_name="rHDPE", Role="Matrix", Polymer="High-density polyethylene",
             Polymer_family="PE", Origin="Post-consumer recycled", Waste_source="Crystalline cap",
             State="Flakes", Supplier="Receptacles", Color="White", Initial_form="Cap",
             Particle_size_mm=3, Recycling_cycles=1),
        dict(Material_ID="M003", Material_name="rPS", Role="Matrix", Polymer="Polystyrene",
             Polymer_family="PS", Origin="Post-consumer recycled", Waste_source="Yogurt cup",
             State="Flakes", Supplier="Receptacles (Crous)", Color="White and transparent",
             Initial_form="Yogurt cup", Particle_size_mm=3, MFI_g_10min=4.4, MFI_temp_C=230,
             Recycling_cycles=1),
        dict(Material_ID="M004", Material_name="SEBS G1650", Role="Compatibilizer",
             Polymer="Styrene-ethylene/butylene-styrene", Polymer_family="SEBS", Origin="Virgin", State="Pellets"),
        dict(Material_ID="M005", Material_name="SEBS G1652", Role="Compatibilizer",
             Polymer="Styrene-ethylene/butylene-styrene", Polymer_family="SEBS", Origin="Virgin", State="Pellets"),
        dict(Material_ID="M006", Material_name="SEBS C1010", Role="Compatibilizer",
             Polymer="Styrene-ethylene/butylene-styrene", Polymer_family="SEBS", Origin="Virgin", State="Pellets"),
    ],
    "Blends": [
        dict(Blend_ID="B001", Material_1_ID="M001", Material_1_wt_pct=90, Material_2_ID="M002", Material_2_wt_pct=10,
             Estimated_compatibility="Low", Phase_separation="High"),
        dict(Blend_ID="B002", Material_1_ID="M001", Material_1_wt_pct=81, Material_2_ID="M002", Material_2_wt_pct=9,
             Compatibilizer_ID="M004", Compatibilizer_wt_pct=10, Estimated_compatibility="Low", Phase_separation="High"),
        dict(Blend_ID="B003", Material_1_ID="M001", Material_1_wt_pct=81, Material_2_ID="M002", Material_2_wt_pct=9,
             Compatibilizer_ID="M005", Compatibilizer_wt_pct=10, Estimated_compatibility="Low", Phase_separation="Medium"),
        dict(Blend_ID="B004", Material_1_ID="M001", Material_1_wt_pct=81, Material_2_ID="M002", Material_2_wt_pct=9,
             Compatibilizer_ID="M006", Compatibilizer_wt_pct=10, Estimated_compatibility="Low", Phase_separation="Medium"),
    ],
}


# ---------------------------------------------------------------------------
# SYNTHETIC demo data (plausible trends, NOT measurements)
# ---------------------------------------------------------------------------
def demo_data(seed: int = 7) -> dict[str, list[dict]]:
    rng = np.random.default_rng(seed)
    r = lambda x, s=0.05, d=1: round(float(x * (1 + rng.normal(0, s))), d)  # noqa: E731

    mats = [
        # id, name, role, polymer, family, origin, density, MFI, MFI_T, Tg, Tm, Tc, crys, props(TS, E, elong, impact)
        ("M001", "rPET", "Matrix", "Polyethylene terephthalate", "PET", "Post-consumer recycled", 1.37, 28, 260, 76, 248, 195, 30, (52, 2400, 6, 3.0)),
        ("M002", "rHDPE", "Matrix", "High-density polyethylene", "PE", "Post-consumer recycled", 0.955, 6, 190, -110, 131, 116, 62, (24, 1000, 350, 6.0)),
        ("M003", "rPS", "Matrix", "Polystyrene", "PS", "Post-consumer recycled", 1.05, 4.4, 230, 98, None, None, 0, (38, 3000, 2.5, 1.6)),
        ("M004", "rPP", "Matrix", "Polypropylene", "PP", "Post-consumer recycled", 0.905, 14, 230, -10, 163, 118, 45, (28, 1350, 120, 4.0)),
        ("M005", "PLA", "Matrix", "Poly(lactic acid)", "PLA", "Virgin", 1.24, 9, 210, 60, 168, 105, 25, (60, 3400, 5, 2.5)),
        ("M006", "SEBS G1650", "Compatibilizer", "SEBS", "SEBS", "Virgin", 0.91, 1, 230, -55, None, None, 0, (35, 5, 500, 60)),
        ("M007", "SEBS G1652", "Compatibilizer", "SEBS", "SEBS", "Virgin", 0.91, 5, 230, -55, None, None, 0, (31, 4, 500, 55)),
        ("M008", "SEBS C1010", "Compatibilizer", "SEBS", "SEBS", "Virgin", 0.92, 3, 230, -50, None, None, 0, (25, 4, 450, 50)),
    ]
    base = {m[0]: m for m in mats}
    materials = []
    for (mid, name, role, poly, fam, orig, dens, mfi, mfit, tg, tm, tc, crys, _) in mats:
        materials.append(dict(
            Material_ID=mid, Material_name=name, Role=role, Polymer=poly, Polymer_family=fam, Origin=orig,
            Waste_source={"rPET": "Bottle", "rHDPE": "Bottle cap", "rPS": "Yogurt cup", "rPP": "Food tray"}.get(name),
            State="Flakes" if orig.startswith("Post") else "Pellets", Supplier="Demo supplier",
            Particle_size_mm=3 if orig.startswith("Post") else 4, Density_g_cm3=dens, MFI_g_10min=mfi,
            MFI_temp_C=mfit, MFI_load_kg=2.16, Tg_C=tg, Tm_C=tm, Tc_C=tc, Crystallinity_pct=crys,
            Moisture_pct=r(0.25 if fam in ("PET", "PLA") else 0.03, 0.2, 2),
            Drying_temp_C=120 if fam == "PET" else 60 if fam == "PLA" else 70,
            Drying_time_h=4 if fam in ("PET", "PLA") else 2,
            Recycling_cycles=1 if orig.startswith("Post") else 0,
            Notes="SYNTHETIC DEMO DATA"))

    # (blend id, [(material, wt%)...], compat (id, wt%) or None, compatibility, phase separation)
    blends_def = [
        ("B001", [("M001", 90), ("M002", 10)], None, "Low", "High"),
        ("B002", [("M001", 81), ("M002", 9)], ("M006", 10), "Medium", "Medium"),
        ("B003", [("M001", 81), ("M002", 9)], ("M007", 10), "Medium", "Low"),
        ("B004", [("M001", 81), ("M002", 9)], ("M008", 10), "Medium", "Medium"),
        ("B005", [("M001", 70), ("M002", 30)], None, "Low", "High"),
        ("B006", [("M001", 63), ("M002", 27)], ("M007", 10), "Medium", "Medium"),
        ("B007", [("M003", 80), ("M002", 20)], None, "Low", "High"),
        ("B008", [("M003", 72), ("M002", 18)], ("M006", 10), "High", "Low"),
        ("B009", [("M004", 50), ("M002", 50)], None, "Medium", "Medium"),
        ("B010", [("M004", 45), ("M002", 45)], ("M007", 10), "High", "Low"),
        ("B011", [("M005", 80), ("M001", 20)], None, "Low", "High"),
        ("B012", [("M001", 48), ("M004", 29), ("M002", 18)], ("M006", 5), "Low", "Medium"),
    ]
    comp_gain = {"M006": 1.25, "M007": 1.35, "M008": 1.15}
    blends, processing, printing, charac, quality = [], [], [], [], []
    cid = qid = pid = prid = 0
    for bid, mains, compat, compat_lvl, phase in blends_def:
        rec = dict(Blend_ID=bid, Estimated_compatibility=compat_lvl, Phase_separation=phase,
                   Interfacial_adhesion={"High": "Low", "Medium": "Medium", "Low": "High"}[phase],
                   Premixing_method="Dry tumble mixing", Notes="SYNTHETIC DEMO DATA")
        for k, (m, w) in enumerate(mains, start=1):
            rec[f"Material_{k}_ID"], rec[f"Material_{k}_wt_pct"] = m, w
        if compat:
            rec["Compatibilizer_ID"], rec["Compatibilizer_wt_pct"] = compat
        blends.append(rec)

        # Rule of mixtures + immiscibility penalty + compatibilizer gain
        tot = sum(w for _, w in mains)
        frac = [(m, w / tot) for m, w in mains]
        mix = lambda idx: sum(f * base[m][13][idx] for m, f in frac)  # noqa: E731
        penalty = {"High": 0.72, "Medium": 0.86, "Low": 0.95}[phase]
        gain = comp_gain.get(compat[0], 1.0) if compat else 1.0
        cfrac = compat[1] / 100 if compat else 0
        ts = mix(0) * penalty * (1 - 0.6 * cfrac)
        E = mix(1) * (1 - 1.5 * cfrac)
        el = min(mix(2), 25) * penalty * gain ** 3
        imp = mix(3) * penalty * gain ** 2
        dens = sum(f * base[m][6] for m, f in frac)
        mfi = np.exp(sum(f * np.log(base[m][7]) for m, f in frac))
        main_family = base[mains[0][0]][4]
        t_proc = {"PET": 265, "PS": 220, "PP": 210, "PLA": 200}.get(main_family, 240)

        for run in range(1 + (bid in ("B002", "B003", "B006"))):
            prid += 1
            proc_id = f"PR{prid:03d}"
            m_in = 1000
            processing.append(dict(
                Processing_ID=proc_id, Blend_ID=bid, Date=f"2026-0{3 + run}-{10 + prid:02d}", Operator="Demo",
                Method="Twin-screw extrusion", Equipment="Demo extruder 16 mm",
                T1_C=t_proc - 20, T2_C=t_proc - 5, T3_C=t_proc, T_nozzle_C=t_proc - 5,
                Screw_speed_rpm=150 + 50 * run, Process_time_min=r(25, 0.1),
                Nozzle_diameter_mm=3, Mass_in_g=m_in, Mass_out_g=round(m_in * rng.uniform(0.85, 0.95)),
                Pellet_size_mm=3, Pellet_homogeneity=["Low", "Medium", "High"][min(2, int(gain > 1) + (phase == "Low"))],
                Notes="SYNTHETIC DEMO DATA"))

            for k, dT in enumerate((-10, 0, 10)):
                pid += 1
                print_id = f"P{pid:03d}"
                nozzle_T = t_proc + dT
                ok = phase != "High" or dT > 0
                printing.append(dict(
                    Print_ID=print_id, Blend_ID=bid, Processing_ID=proc_id, Date=f"2026-05-{pid % 28 + 1:02d}",
                    Printer="Demo FGF printer", Technology="FGF (pellets)", Feeding="Screw",
                    Nozzle_diameter_mm=0.8, Nozzle_temp_C=nozzle_T, Bed_temp_C=80 if main_family == "PET" else 60,
                    Speed_mm_s=30, Layer_height_mm=0.4, Infill_pct=100, Infill_pattern="Rectilinear",
                    Perimeters_n=2, Orientation="XY", Part_geometry="ISO 527-2 1A",
                    Feed_rate_g_min=r(8, 0.1), Part_mass_g=r(11, 0.05), Print_time_min=r(14, 0.08),
                    Clogging_n=int(rng.poisson(1.5 if phase == "High" else 0.4)),
                    Irregular_flow_n=int(rng.poisson(2 if phase == "High" else 0.6)),
                    Print_completed="Yes" if ok else "No", Notes="SYNTHETIC DEMO DATA"))

                qid += 1
                q_base = {"High": 2.2, "Medium": 3.2, "Low": 4.0}[phase] + (0.4 if gain > 1.2 else 0) + 0.3 * (dT == 0)
                sc = lambda off=0: int(np.clip(round(q_base + off + rng.normal(0, 0.5)), 1, 5))  # noqa: E731
                vals = dict(Printability=sc(0.3), Warping=sc(-0.3 if main_family in ("PP", "PE") else 0.2),
                            Stringing=sc(0.2), Delamination=sc(), Layer_adhesion=sc(),
                            Surface_quality=sc(-0.2), Clogging_severity=sc(0.3), Flow_stability=sc())
                overall = round(float(np.mean(list(vals.values()))), 1)
                quality.append(dict(
                    Quality_ID=f"Q{qid:04d}", Print_ID=print_id, Blend_ID=bid, **vals,
                    Dimensional_error_pct=r(max(0.5, 5 - overall), 0.15), Roughness_Ra_um=r(30 - 4 * overall, 0.1),
                    Porosity_pct=r(max(1, 9 - 1.6 * overall), 0.15), Overall_score_1_5=overall,
                    Repeatability=["Low", "Medium", "High"][min(2, int(overall) // 2)],
                    Part_acceptable="Yes" if overall >= 3 else "No", Notes="SYNTHETIC DEMO DATA"))

                if dT == 0:  # mechanical tests on the nominal print
                    for prop, unit, std, val, sd in [
                        ("Tensile strength", "MPa", "ISO 527", ts, 0.06),
                        ("Young's modulus", "MPa", "ISO 527", E, 0.07),
                        ("Elongation at break", "%", "ISO 527", el, 0.15),
                        ("Charpy impact strength", "kJ/m²", "ISO 179", imp, 0.12),
                    ]:
                        cid += 1
                        v = r(val, sd * 0.5, 2)
                        charac.append(dict(
                            Characterization_ID=f"C{cid:04d}", Blend_ID=bid, Processing_ID=proc_id,
                            Print_ID=print_id, Sample_type="Printed specimen", Property=prop,
                            Test_standard=std, Value=v, Unit=unit, Test_temp_C=23, Relative_humidity_pct=50,
                            Replicates_n=5, Std_dev=round(abs(v) * sd, 2), Equipment="Demo UTM",
                            Notes="SYNTHETIC DEMO DATA"))
            # pellet-level tests per processing run
            for prop, unit, std, val, sd in [("Density", "g/cm³", "ISO 1183", dens, 0.01),
                                             ("MFI", "g/10 min", "ISO 1133", mfi, 0.08)]:
                cid += 1
                v = r(val, sd * 0.5, 3)
                charac.append(dict(
                    Characterization_ID=f"C{cid:04d}", Blend_ID=bid, Processing_ID=proc_id,
                    Sample_type="Pellet", Property=prop, Test_standard=std, Value=v, Unit=unit,
                    Test_temp_C=23 if prop == "Density" else base[mains[0][0]][8], Replicates_n=3,
                    Std_dev=round(abs(v) * sd, 3), Notes="SYNTHETIC DEMO DATA"))

    # Pure-material reference values (so materials and blends can be compared)
    for (mid, name, role, *_rest) in mats:
        if role != "Matrix":
            continue
        props = base[mid][13]
        for prop, unit, std, val, sd in [
            ("Tensile strength", "MPa", "ISO 527", props[0], 0.05),
            ("Young's modulus", "MPa", "ISO 527", props[1], 0.06),
            ("Elongation at break", "%", "ISO 527", min(props[2], 30), 0.15),
            ("Charpy impact strength", "kJ/m²", "ISO 179", props[3], 0.1),
            ("Density", "g/cm³", "ISO 1183", base[mid][6], 0.01),
            ("MFI", "g/10 min", "ISO 1133", base[mid][7], 0.08),
        ]:
            cid += 1
            v = r(val, sd * 0.5, 3 if unit == "g/cm³" else 2)
            charac.append(dict(
                Characterization_ID=f"C{cid:04d}", Material_ID=mid, Sample_type="Printed specimen"
                if unit in ("MPa", "%", "kJ/m²") else "Raw material", Property=prop, Test_standard=std,
                Value=v, Unit=unit, Replicates_n=5, Std_dev=round(abs(v) * sd, 3), Notes="SYNTHETIC DEMO DATA"))

    return dict(Materials=materials, Blends=blends, Processing=processing, Printing=printing,
                Characterization=charac, Print_Quality=quality)


if __name__ == "__main__":
    build_workbook(ROOT / "data" / "materials_database.xlsx", REAL)
    build_workbook(ROOT / "data" / "template_empty.xlsx", {})
    build_workbook(ROOT / "data" / "demo" / "demo_database.xlsx", demo_data(),
                   title_note="SYNTHETIC DEMO DATA - generated to test the dashboard. Not real measurements.")
