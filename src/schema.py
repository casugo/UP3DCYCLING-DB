"""
Database schema (version 2).

This is the SINGLE source of truth for sheets, columns and relationships.
It is used by the Excel template builder, the loader, the validator,
the SQLite export and the dashboard. To add a column, add it here.
"""

SCHEMA_VERSION = "2.0"

# ---------------------------------------------------------------------------
# Data sheets: name -> primary key, ID prefix, ordered columns
# ---------------------------------------------------------------------------
SHEETS: dict[str, dict] = {
    "Materials": {
        "pk": "Material_ID",
        "prefix": "M",
        "description": "One row per individual material (polymer, compatibilizer, additive).",
        "columns": [
            "Material_ID", "Material_name", "Role", "Polymer", "Polymer_family", "Origin",
            "Waste_source", "State", "Supplier", "Batch", "Color", "Initial_form",
            "Particle_size_mm", "Density_g_cm3", "MFI_g_10min", "MFI_temp_C", "MFI_load_kg",
            "Tg_C", "Tm_C", "Tc_C", "Crystallinity_pct", "Moisture_pct",
            "Viscosity_Pa_s", "Shear_rate_1_s", "Drying_temp_C", "Drying_time_h",
            "Recycling_cycles", "Notes",
        ],
    },
    "Blends": {
        "pk": "Blend_ID",
        "prefix": "B",
        "description": "One row per formulation. Percentages in wt.% must add up to 100.",
        "columns": [
            "Blend_ID", "Blend_name", "Material_1_ID", "Material_1_wt_pct",
            "Material_2_ID", "Material_2_wt_pct", "Material_3_ID", "Material_3_wt_pct",
            "Additive_ID", "Additive_wt_pct", "Compatibilizer_ID", "Compatibilizer_wt_pct",
            "Total_wt_pct", "Estimated_compatibility", "Phase_separation",
            "Interfacial_adhesion", "Premixing_method", "Notes",
        ],
    },
    "Processing": {
        "pk": "Processing_ID",
        "prefix": "PR",
        "description": "One row per compounding / extrusion / pelletizing run.",
        "columns": [
            "Processing_ID", "Blend_ID", "Date", "Operator", "Method", "Equipment",
            "T1_C", "T2_C", "T3_C", "T_nozzle_C", "Screw_speed_rpm", "Process_time_min",
            "Nozzle_diameter_mm", "Mass_in_g", "Mass_out_g", "Yield_pct",
            "Pellet_size_mm", "Pellet_homogeneity", "Notes",
        ],
    },
    "Printing": {
        "pk": "Print_ID",
        "prefix": "P",
        "description": "One row per print job.",
        "columns": [
            "Print_ID", "Blend_ID", "Processing_ID", "Date", "Printer", "Technology",
            "Feeding", "Nozzle_diameter_mm", "Nozzle_temp_C", "Bed_temp_C", "Speed_mm_s",
            "Layer_height_mm", "Infill_pct", "Infill_pattern", "Perimeters_n", "Orientation",
            "Part_geometry", "Feed_rate_g_min", "Part_mass_g", "Print_time_min",
            "Clogging_n", "Irregular_flow_n", "Print_completed", "Notes",
        ],
    },
    "Characterization": {
        "pk": "Characterization_ID",
        "prefix": "C",
        "description": "Long format: one row per measured property. Link to a Material OR a Blend.",
        "columns": [
            "Characterization_ID", "Material_ID", "Blend_ID", "Processing_ID", "Print_ID",
            "Sample_type", "Property", "Test_standard", "Value", "Unit", "Test_temp_C",
            "Relative_humidity_pct", "Replicates_n", "Std_dev", "Equipment", "Date",
            "Data_file", "Notes",
        ],
    },
    "Print_Quality": {
        "pk": "Quality_ID",
        "prefix": "Q",
        "description": "Evaluation of the printed part. Scales 1-5 (5 = best / no defect).",
        "columns": [
            "Quality_ID", "Print_ID", "Blend_ID", "Printability", "Warping", "Stringing",
            "Delamination", "Layer_adhesion", "Surface_quality", "Dimensional_error_pct",
            "Roughness_Ra_um", "Porosity_pct", "Clogging_severity", "Flow_stability",
            "Overall_score_1_5", "Repeatability", "Part_acceptable", "Notes",
        ],
    },
}

# Foreign keys: (sheet, column) -> referenced sheet
FOREIGN_KEYS: dict[tuple[str, str], str] = {
    ("Blends", "Material_1_ID"): "Materials",
    ("Blends", "Material_2_ID"): "Materials",
    ("Blends", "Material_3_ID"): "Materials",
    ("Blends", "Additive_ID"): "Materials",
    ("Blends", "Compatibilizer_ID"): "Materials",
    ("Processing", "Blend_ID"): "Blends",
    ("Printing", "Blend_ID"): "Blends",
    ("Printing", "Processing_ID"): "Processing",
    ("Characterization", "Material_ID"): "Materials",
    ("Characterization", "Blend_ID"): "Blends",
    ("Characterization", "Processing_ID"): "Processing",
    ("Characterization", "Print_ID"): "Printing",
    ("Print_Quality", "Print_ID"): "Printing",
    ("Print_Quality", "Blend_ID"): "Blends",
}

# Blend components: (id column, wt.% column, component type)
BLEND_COMPONENTS = [
    ("Material_1_ID", "Material_1_wt_pct", "Material"),
    ("Material_2_ID", "Material_2_wt_pct", "Material"),
    ("Material_3_ID", "Material_3_wt_pct", "Material"),
    ("Additive_ID", "Additive_wt_pct", "Additive"),
    ("Compatibilizer_ID", "Compatibilizer_wt_pct", "Compatibilizer"),
]

# 1-5 quality scales (5 = best; for defects 5 = no defect)
QUALITY_SCALES = [
    "Printability", "Warping", "Stringing", "Delamination", "Layer_adhesion",
    "Surface_quality", "Clogging_severity", "Flow_stability",
]

# Numeric Materials columns that can be compared
MATERIAL_NUMERIC = [
    "Particle_size_mm", "Density_g_cm3", "MFI_g_10min", "MFI_temp_C", "MFI_load_kg",
    "Tg_C", "Tm_C", "Tc_C", "Crystallinity_pct", "Moisture_pct", "Viscosity_Pa_s",
    "Shear_rate_1_s", "Drying_temp_C", "Drying_time_h", "Recycling_cycles",
]

# Old column names (v1 template, Spanish/typos) -> v2 names
COLUMN_ALIASES = {
    # Materials
    "Name_material": "Material_name", "Origin ": "Origin", "Source_Supplier": "Supplier",
    "Lote": "Batch", "Forma_inicial": "Initial_form", "Tamaño_partícula_mm": "Particle_size_mm",
    "Densidad_g_cm3": "Density_g_cm3", "MFI_MFR_g_10min": "MFI_g_10min",
    "Temp_ensayo_MFI_C": "MFI_temp_C", "Viscosidad_Pa_s": "Viscosity_Pa_s",
    "Temp_secado_C": "Drying_temp_C", "Tiempo_secado_h": "Drying_time_h",
    "N_ciclos_reciclaje": "Recycling_cycles", "Observaciones": "Notes",
    # Blends
    "Nombre_mezcla": "Blend_name", "Aditivo_1": "Additive_ID", "Aditivo_1_wt_pct": "Additive_wt_pct",
    "Compatibilizante": "Compatibilizer_ID", "Compatibilizante_wt_pct": "Compatibilizer_wt_pct",
    "Compatibilidad_estimada": "Estimated_compatibility",
    "Separación_fases_observada": "Phase_separation",
    "Adhesión_entre_fases": "Interfacial_adhesion", "Método_premezcla": "Premixing_method",
    # Processing
    "Fecha": "Date", "Operador": "Operator", "Método": "Method", "Equipo": "Equipment",
    "Tiempo_proceso_min": "Process_time_min", "Diámetro_nozzle_mm": "Nozzle_diameter_mm",
    "Masa_entrada_g": "Mass_in_g", "Masa_salida_g": "Mass_out_g",
    "Tamaño_pellet_mm": "Pellet_size_mm", "Homogeneidad_pellet": "Pellet_homogeneity",
    # Printing
    "Tecnology": "Technology", "Temp_nozzle_C": "Nozzle_temp_C", "Temp_cama_C": "Bed_temp_C",
    "Velocidad_mm_s": "Speed_mm_s", "Patrón_infill": "Infill_pattern",
    "N_perímetros": "Perimeters_n", "Orientación": "Orientation",
    "Geometría_pieza": "Part_geometry", "Masa_pieza_g": "Part_mass_g",
    "Tiempo_impresión_min": "Print_time_min", "Flujo_irregular_n": "Irregular_flow_n",
    "Impresión_completada": "Print_completed",
    # Characterization
    "Tipo_muestra": "Sample_type", "Propiedad": "Property", "Método_norma": "Test_standard",
    "Valor": "Value", "Unidad": "Unit", "Temperatura_ensayo_C": "Test_temp_C",
    "Humedad_relativa_pct": "Relative_humidity_pct", "N_replicas": "Replicates_n",
    "Desviación_estándar": "Std_dev", "Archivo_datos": "Data_file",
    # Print_Quality
    "Score_global_1_5": "Overall_score_1_5", "Repetibilidad": "Repeatability",
    "Pieza_aceptable": "Part_acceptable",
}

# Old cell values -> v2 values (applied to categorical columns)
VALUE_ALIASES = {
    "baja": "Low", "media": "Medium", "alta": "High",
    "sí": "Yes", "si": "Yes", "no": "No",
}

# Drop-down lists (sheet "Lists" in the template): list name -> values
LISTS: dict[str, list[str]] = {
    "Role": ["Matrix", "Compatibilizer", "Additive", "Filler"],
    "Origin": ["Post-consumer recycled", "Post-industrial recycled", "Virgin", "Bio-based"],
    "State": ["Flakes", "Pellets", "Powder", "Filament", "Regrind"],
    "Level": ["Low", "Medium", "High"],
    "Yes_No": ["Yes", "No"],
    "Technology": ["FGF (pellets)", "FFF (filament)", "DIW", "Other"],
    "Feeding": ["Screw", "Piston", "Filament", "Gravity"],
    "Method": ["Single-screw extrusion", "Twin-screw extrusion", "Internal mixer", "Dry blending"],
    "Sample_type": ["Raw material", "Pellet", "Filament", "Printed specimen", "Injection-molded specimen"],
    "Scale_1_5": ["1", "2", "3", "4", "5"],
}

# Which list validates which column (used by the template builder)
COLUMN_LISTS = {
    ("Materials", "Role"): "Role",
    ("Materials", "Origin"): "Origin",
    ("Materials", "State"): "State",
    ("Blends", "Estimated_compatibility"): "Level",
    ("Blends", "Phase_separation"): "Level",
    ("Blends", "Interfacial_adhesion"): "Level",
    ("Processing", "Method"): "Method",
    ("Processing", "Pellet_homogeneity"): "Level",
    ("Printing", "Technology"): "Technology",
    ("Printing", "Feeding"): "Feeding",
    ("Printing", "Print_completed"): "Yes_No",
    ("Characterization", "Sample_type"): "Sample_type",
    ("Print_Quality", "Repeatability"): "Level",
    ("Print_Quality", "Part_acceptable"): "Yes_No",
    **{("Print_Quality", c): "Scale_1_5" for c in QUALITY_SCALES + ["Overall_score_1_5"]},
}

# Property catalog (sheet "Properties"): avoids writing the same property 5 ways.
# Higher_is_better: 1 = yes, 0 = no, "" = not applicable
PROPERTY_CATALOG_COLUMNS = ["Property", "Unit", "Suggested_standard", "Category", "Higher_is_better"]
PROPERTY_CATALOG = [
    ("Tensile strength", "MPa", "ISO 527 / ASTM D638", "Mechanical", 1),
    ("Young's modulus", "MPa", "ISO 527 / ASTM D638", "Mechanical", 1),
    ("Elongation at break", "%", "ISO 527 / ASTM D638", "Mechanical", 1),
    ("Flexural strength", "MPa", "ISO 178 / ASTM D790", "Mechanical", 1),
    ("Flexural modulus", "MPa", "ISO 178 / ASTM D790", "Mechanical", 1),
    ("Charpy impact strength", "kJ/m²", "ISO 179", "Mechanical", 1),
    ("Shore D hardness", "Shore D", "ISO 868", "Mechanical", ""),
    ("Density", "g/cm³", "ISO 1183", "Physical", ""),
    ("MFI", "g/10 min", "ISO 1133", "Rheological", ""),
    ("Complex viscosity", "Pa·s", "Oscillatory rheometry", "Rheological", ""),
    ("Tg", "°C", "DSC ISO 11357", "Thermal", ""),
    ("Tm", "°C", "DSC ISO 11357", "Thermal", ""),
    ("Tc", "°C", "DSC ISO 11357", "Thermal", ""),
    ("Crystallinity", "%", "DSC ISO 11357", "Thermal", ""),
    ("Degradation onset", "°C", "TGA ISO 11358", "Thermal", 1),
    ("HDT", "°C", "ISO 75", "Thermal", 1),
    ("Water absorption", "%", "ISO 62", "Physical", 0),
    ("Porosity", "%", "Micro-CT / Archimedes", "Physical", 0),
]
