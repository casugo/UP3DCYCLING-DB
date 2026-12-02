"""
3D Printing Materials & Blends Dashboard  (Shiny for Python)

Run in Positron: open this file and click the "Run Shiny App" button (▶),
or from a terminal:   shiny run --reload app.py
"""
from __future__ import annotations

import functools
import io
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from shiny import App, reactive, render, ui
from plotly.offline import get_plotlyjs

from src.data import completeness, load_database
from src.schema import MATERIAL_NUMERIC, QUALITY_SCALES, SHEETS
from src.validate import validate

ROOT = Path(__file__).parent
SOURCES = {
    "real": ("My data", ROOT / "data" / "materials_database.xlsx"),
    "demo": ("Demo (synthetic)", ROOT / "data" / "demo" / "demo_database.xlsx"),
}

# Validated categorical palette (fixed order, never cycled) + text tokens
PALETTE = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
SEQ = ["#cce3fd", "#84b9f3", "#338ced", "#2370cd", "#0f4a96"]
TEXT, MUTED, GRID = "#191919", "#666666", "#e6e6e6"
ENTITY_COLORS = {"Blend": PALETTE[0], "Material": PALETTE[1]}

px.defaults.color_discrete_sequence = PALETTE

PLOTLY_CONFIG = {"responsive": True, "displaylogo": False,
                 "modeBarButtonsToRemove": ["lasso2d", "select2d"]}


def output_widget(id: str):
    """Placeholder for a Plotly chart (plain HTML output, no extra packages)."""
    return ui.output_ui(id)


def render_plotly(fn):
    """Render a Plotly figure as HTML. plotly.js is embedded once in the page header,
    so the app works offline and does not need the `shinywidgets` package."""
    @functools.wraps(fn)
    def wrapper():
        fig = fn()
        return ui.HTML(fig.to_html(full_html=False, include_plotlyjs=False,
                                   config=PLOTLY_CONFIG, default_width="100%"))
    return render.ui(wrapper)


def style(fig: go.Figure, height: int = 380, legend: bool = True) -> go.Figure:
    fig.update_layout(
        template="plotly_white", height=height, margin=dict(l=10, r=10, t=30, b=10),
        font=dict(family="Inter, system-ui, sans-serif", size=12, color=TEXT),
        hoverlabel=dict(bgcolor="white", font_size=12), showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, title_text=""),
        bargap=0.35, colorway=PALETTE,
    )
    fig.update_xaxes(gridcolor=GRID, zeroline=False, linecolor=GRID, title_font_color=MUTED)
    fig.update_yaxes(gridcolor=GRID, zeroline=False, linecolor=GRID, title_font_color=MUTED)
    return fig


def empty_fig(msg: str, height: int = 320) -> go.Figure:
    fig = go.Figure()
    fig.add_annotation(text=msg, showarrow=False, font=dict(color=MUTED, size=14), x=0.5, y=0.5,
                       xref="paper", yref="paper")
    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    return style(fig, height, legend=False)


def short(name: str, n: int = 38) -> str:
    name = str(name)
    return name if len(name) <= n else name[: n - 1] + "…"


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------
CSS = """
:root { --bs-body-font-family: Inter, system-ui, sans-serif; }
.bslib-value-box .value-box-value { font-size: 1.9rem; }
.demo-banner { background:#fff4e5; border:1px solid #f2a600; color:#6b4a00; padding:.5rem .8rem;
               border-radius:.5rem; font-size:.85rem; margin-bottom:.5rem; }
.hint { color:#666; font-size:.82rem; }
.card-header { font-weight:600; }
"""

sidebar = ui.sidebar(
    ui.input_radio_buttons("source", "Data source",
                           {k: v[0] for k, v in SOURCES.items()} | {"upload": "Upload a file"},
                           selected="demo"),
    ui.panel_conditional("input.source === 'upload'",
                         ui.input_file("upload", "Excel workbook (.xlsx)", accept=[".xlsx"])),
    ui.output_ui("source_info"),
    ui.hr(),
    ui.input_selectize("family", "Polymer family in blend", choices=[], multiple=True,
                       options={"placeholder": "All"}),
    ui.input_checkbox("only_compat", "Only compatibilized blends", False),
    ui.input_action_button("reload", "Reload data", class_="btn-sm btn-outline-secondary"),
    ui.p("Edit the Excel file, save it, then press Reload.", class_="hint"),
    width=280,
)

tab_overview = ui.nav_panel(
    "Overview",
    ui.output_ui("demo_banner"),
    ui.layout_column_wrap(
        ui.value_box("Materials", ui.output_text("n_materials")),
        ui.value_box("Blends", ui.output_text("n_blends")),
        ui.value_box("Print jobs", ui.output_text("n_prints")),
        ui.value_box("Measurements", ui.output_text("n_meas")),
        ui.value_box("Mean quality score (1-5)", ui.output_text("mean_score")),
        width=1 / 5, fill=False,
    ),
    ui.layout_columns(
        ui.card(ui.card_header("Blend composition (wt.%)"), output_widget("composition"), full_screen=True),
        ui.card(ui.card_header("Database completeness"),
                ui.input_select("comp_sheet", None, choices=list(SHEETS), width="220px"),
                output_widget("completeness_plot"),
                ui.p("Share of filled cells per column. Use it to see which data is still missing.", class_="hint"),
                full_screen=True),
        col_widths=[7, 5],
    ),
    ui.card(ui.card_header("Data-quality checks"), ui.output_data_frame("issues")),
)

tab_materials = ui.nav_panel(
    "Materials",
    ui.layout_columns(
        ui.card(ui.card_header("Compare a property across materials"),
                ui.input_select("mat_prop", None, choices=MATERIAL_NUMERIC, selected="Density_g_cm3", width="260px"),
                output_widget("mat_bar"), full_screen=True),
        ui.card(ui.card_header("Property map"),
                ui.layout_columns(ui.input_select("mat_x", "X", choices=MATERIAL_NUMERIC, selected="Tg_C"),
                                  ui.input_select("mat_y", "Y", choices=MATERIAL_NUMERIC, selected="MFI_g_10min")),
                output_widget("mat_scatter"), full_screen=True),
    ),
    ui.card(ui.card_header("Materials"), ui.output_data_frame("mat_table")),
)

tab_compare = ui.nav_panel(
    "Property comparison",
    ui.layout_columns(
        ui.input_select("prop", "Property", choices=[]),
        ui.input_checkbox("include_materials", "Include pure materials (reference)", True),
        ui.input_select("sort", "Sort by", {"value": "Value", "name": "Name"}),
        col_widths=[4, 4, 4],
    ),
    ui.card(ui.card_header(ui.output_text("prop_title", inline=True)), output_widget("prop_bar"), full_screen=True),
    ui.layout_columns(
        ui.card(ui.card_header("Comparison matrix"),
                ui.input_selectize("matrix_entities", "Blends / materials to compare", choices=[], multiple=True),
                output_widget("matrix"),
                ui.p("Colour = % of the best value in each property (100 = best among the selection). "
                     "For properties where lower is better (catalog), the scale is inverted. Hover for raw values.",
                     class_="hint"),
                full_screen=True),
        ui.card(ui.card_header("Effect of composition"),
                ui.input_select("comp_component", "Component", choices=[]),
                output_widget("effect"),
                ui.p("Each point is a blend; x = wt.% of the component in the blend.", class_="hint"),
                full_screen=True),
        col_widths=[7, 5],
    ),
)

tab_print = ui.nav_panel(
    "Printing & quality",
    ui.layout_columns(
        ui.card(ui.card_header("Overall quality score by blend"), output_widget("score_strip"), full_screen=True),
        ui.card(ui.card_header("Print success rate"), output_widget("success"), full_screen=True),
        col_widths=[7, 5],
    ),
    ui.layout_columns(
        ui.card(ui.card_header("Quality profile (up to 3 blends)"),
                ui.input_selectize("radar_blends", None, choices=[], multiple=True, options={"maxItems": 3}),
                output_widget("radar"), full_screen=True),
        ui.card(ui.card_header("Process window"),
                ui.input_select("pw_x", "Printing parameter",
                                ["Nozzle_temp_C", "Bed_temp_C", "Speed_mm_s", "Layer_height_mm", "Feed_rate_g_min"]),
                output_widget("process_window"), full_screen=True),
    ),
)

tab_data = ui.nav_panel(
    "Data explorer",
    ui.layout_columns(
        ui.input_select("table_sheet", "Sheet", choices=list(SHEETS) + ["Blend components (long)"]),
        ui.div(ui.download_button("download_csv", "Download CSV", class_="btn-sm mt-4")),
        col_widths=[4, 8],
    ),
    ui.output_data_frame("raw_table"),
)

tab_about = ui.nav_panel(
    "Data dictionary",
    ui.markdown("""
**How the database is organised** — every sheet is a table with a unique ID; sheets reference each other by ID.

`Materials` → `Blends` → `Processing` → `Printing` → `Print_Quality`, and `Characterization` stores
every measured property (long format) linked to a **material or a blend**.
"""),
    ui.output_ui("dictionary"),
)

app_ui = ui.page_navbar(
    tab_overview, tab_materials, tab_compare, tab_print, tab_data, tab_about,
    title="3D Printing Materials DB",
    sidebar=sidebar,
    header=ui.TagList(ui.tags.style(CSS), ui.tags.script(ui.HTML(get_plotlyjs()))),
    fillable=False,
)


# ---------------------------------------------------------------------------
# Server
# ---------------------------------------------------------------------------
def server(input, output, session):

    @reactive.calc
    def db():
        input.reload()
        if input.source() == "upload":
            f = input.upload()
            path = f[0]["datapath"] if f else SOURCES["real"][1]
        else:
            path = SOURCES[input.source()][1]
        return load_database(path)

    @reactive.calc
    def families_per_blend() -> dict[str, set]:
        d = db()
        fam = dict(zip(d["Materials"]["Material_ID"], d["Materials"]["Polymer_family"]))
        out: dict[str, set] = {}
        for _, r in d.blend_components.iterrows():
            if r["Type"] == "Material":
                out.setdefault(r["Blend_ID"], set()).add(fam.get(r["Component_ID"], r["Component"]))
        return out

    @reactive.calc
    def blend_ids() -> list[str]:
        """Blends that pass the sidebar filters."""
        d = db()
        b = d["Blends"]
        keep = list(b["Blend_ID"])
        fams = set(input.family() or [])
        if fams:
            fpb = families_per_blend()
            keep = [x for x in keep if fpb.get(x, set()) & fams]
        if input.only_compat():
            has = set(b.loc[b["Compatibilizer_ID"].notna(), "Blend_ID"])
            keep = [x for x in keep if x in has]
        return keep

    @reactive.calc
    def blend_names() -> dict[str, str]:
        b = db()["Blends"]
        return dict(zip(b["Blend_ID"], b["Blend_name"]))

    # ---- update choices when data changes ----
    @reactive.effect
    def _update_choices():
        d = db()
        fams = sorted({f for s in families_per_blend().values() for f in s if pd.notna(f)})
        ui.update_selectize("family", choices=fams, selected=[])
        props = sorted(d.properties["Property"].dropna().unique())
        ui.update_select("prop", choices=props, selected=props[0] if props else None)
        comps = (d.blend_components.drop_duplicates("Component_ID")
                 .set_index("Component_ID")["Component"].astype(str).to_dict())
        ui.update_select("comp_component", choices=comps)

    @reactive.effect
    def _update_blend_choices():
        names = {i: short(n, 60) for i, n in blend_names().items() if i in blend_ids()}
        q = db()["Print_Quality"]
        with_q = [i for i in names if i in set(q["Blend_ID"])]
        ui.update_selectize("radar_blends", choices=names, selected=with_q[:2])
        ents = entity_options()
        ui.update_selectize("matrix_entities", choices=ents, selected=list(ents)[:8])

    @reactive.calc
    def entity_options() -> dict[str, str]:
        p = filtered_props()
        e = p.drop_duplicates("Entity_ID").sort_values(["Entity_type", "Entity_ID"])
        return {r.Entity_ID: f"{short(r.Entity, 50)}" + (" (material)" if r.Entity_type == "Material" else "")
                for r in e.itertuples()}

    @reactive.calc
    def filtered_props() -> pd.DataFrame:
        p = db().properties
        keep = set(blend_ids())
        is_blend = p["Entity_type"] == "Blend"
        mask = (is_blend & p["Blend_ID"].isin(keep)) | (~is_blend)
        return p[mask]

    # ---- sidebar info ----
    @render.ui
    def source_info():
        d = db()
        return ui.p(f"File: {Path(d.path).name}", class_="hint")

    @render.ui
    def demo_banner():
        if input.source() == "demo":
            return ui.div("You are viewing SYNTHETIC demo data generated to show the dashboard. "
                          "Switch to “My data” in the sidebar to see your own records.", class_="demo-banner")
        return None

    # ---- overview ----
    @render.text
    def n_materials():
        return str(len(db()["Materials"]))

    @render.text
    def n_blends():
        return f"{len(blend_ids())} / {len(db()['Blends'])}" if input.family() or input.only_compat() \
            else str(len(db()["Blends"]))

    @render.text
    def n_prints():
        return str(len(db()["Printing"]))

    @render.text
    def n_meas():
        return str(len(db().properties))

    @render.text
    def mean_score():
        s = db()["Print_Quality"]["Overall_score_1_5"].dropna()
        return f"{s.mean():.1f}" if len(s) else "–"

    @render_plotly
    def composition():
        c = db().blend_components
        c = c[c["Blend_ID"].isin(blend_ids())].copy()
        if c.empty:
            return empty_fig("No blends yet")
        c["Blend"] = c["Blend_ID"] + "  " + c["Blend_name"].map(lambda s: short(s, 34))
        order = list(dict.fromkeys(c.sort_values("Blend_ID")["Blend"]))[::-1]
        # Colour follows the component, in a fixed order (never by rank)
        comps = list(dict.fromkeys(db().blend_components.sort_values("Component_ID")["Component"]))
        cmap = {k: PALETTE[i] if i < len(PALETTE) else "#9c9c9c" for i, k in enumerate(comps)}
        fig = px.bar(c, x="wt_pct", y="Blend", color="Component", orientation="h",
                     category_orders={"Blend": order, "Component": comps}, color_discrete_map=cmap,
                     hover_data={"Type": True, "wt_pct": ":.1f", "Blend": False},
                     labels={"wt_pct": "wt.%", "Blend": ""})
        fig.update_traces(marker_line_color="white", marker_line_width=2)
        fig.update_xaxes(range=[0, 100.5], ticksuffix="%")
        return style(fig, height=max(300, 34 * len(order) + 90))

    @render_plotly
    def completeness_plot():
        df = db()[input.comp_sheet()]
        comp = completeness(df).sort_values()
        fig = go.Figure(go.Bar(
            x=comp.values, y=comp.index, orientation="h", marker_color=PALETTE[0],
            hovertemplate="%{y}: %{x:.0f}% filled<extra></extra>"))
        fig.update_xaxes(range=[0, 100], ticksuffix="%", title=f"{len(df)} rows")
        return style(fig, height=max(320, 18 * len(comp) + 80), legend=False)

    @render.data_frame
    def issues():
        iss = validate(db())
        if iss.empty:
            iss = pd.DataFrame([{"Level": "ok", "Sheet": "-", "Row_ID": "-", "Column": "-",
                                 "Message": "No issues found"}])
        return render.DataGrid(iss, filters=True, height="260px", width="100%")

    # ---- materials ----
    @render_plotly
    def mat_bar():
        m = db()["Materials"]
        col = input.mat_prop()
        m = m[m[col].notna()].sort_values(col)
        if m.empty:
            return empty_fig(f"No values for {col} yet")
        fig = go.Figure(go.Bar(
            x=m[col], y=m["Material_name"], orientation="h", marker_color=PALETTE[1],
            customdata=np.stack([m["Material_ID"], m["Polymer"].fillna("")], axis=-1),
            hovertemplate="%{y} (%{customdata[0]})<br>%{customdata[1]}<br>" + col + ": %{x}<extra></extra>",
            text=m[col].map(lambda v: f"{v:g}"), textposition="outside", cliponaxis=False))
        fig.update_xaxes(title=col)
        return style(fig, height=max(280, 40 * len(m) + 80), legend=False)

    @render_plotly
    def mat_scatter():
        m = db()["Materials"]
        x, y = input.mat_x(), input.mat_y()
        m = m[m[x].notna() & m[y].notna()]
        if m.empty:
            return empty_fig(f"Need materials with both {x} and {y}")
        fig = px.scatter(m, x=x, y=y, text="Material_name", color="Role",
                         hover_data=["Material_ID", "Polymer", "Origin"])
        fig.update_traces(marker=dict(size=12, line=dict(color="white", width=2)), textposition="top center")
        return style(fig)

    @render.data_frame
    def mat_table():
        return render.DataGrid(db()["Materials"].astype(object), filters=True, height="320px", width="100%")

    # ---- property comparison ----
    @render.text
    def prop_title():
        p = input.prop()
        if not p:
            return "No characterization data yet"
        units = filtered_props().loc[lambda d: d["Property"] == p, "Unit"].dropna().unique()
        return f"{p}" + (f" ({', '.join(units)})" if len(units) else "") + " — mean ± std dev"

    @render_plotly
    def prop_bar():
        p = filtered_props()
        prop = input.prop()
        if not prop or p.empty:
            return empty_fig("Add rows to the Characterization sheet to compare properties")
        p = p[p["Property"] == prop]
        if not input.include_materials():
            p = p[p["Entity_type"] == "Blend"]
        if p.empty:
            return empty_fig("No data for this selection")
        # Aggregate several rows of the same entity (e.g. several processing runs)
        g = p.groupby(["Entity_ID", "Entity", "Entity_type"], as_index=False).agg(
            Value=("Value", "mean"), Std=("Std_dev", lambda s: float(np.sqrt(np.nanmean(s ** 2))) if s.notna().any() else 0.0),
            N=("Value", "size"))
        g = g.sort_values("Value" if input.sort() == "value" else "Entity")
        g["Label"] = g["Entity_ID"] + "  " + g["Entity"].map(lambda s: short(s, 40))
        fig = go.Figure()
        for kind in ["Material", "Blend"]:
            s = g[g["Entity_type"] == kind]
            if s.empty:
                continue
            fig.add_bar(x=s["Value"], y=s["Label"], orientation="h", name="Pure material" if kind == "Material" else "Blend",
                        marker_color=ENTITY_COLORS[kind],
                        error_x=dict(type="data", array=s["Std"], color=MUTED, thickness=1.2, width=3),
                        customdata=np.stack([s["N"], s["Std"]], axis=-1),
                        hovertemplate="%{y}<br>%{x:.3g} ± %{customdata[1]:.2g}  (n rows = %{customdata[0]})<extra></extra>")
        fig.update_yaxes(categoryorder="array", categoryarray=list(g["Label"]))
        fig.update_xaxes(title=prop)
        return style(fig, height=max(320, 30 * len(g) + 100))

    @render_plotly
    def matrix():
        p = filtered_props()
        sel = list(input.matrix_entities() or [])
        if p.empty or not sel:
            return empty_fig("Select blends or materials to compare")
        p = p[p["Entity_ID"].isin(sel)]
        piv = p.pivot_table(index="Entity_ID", columns="Property", values="Value", aggfunc="mean")
        if piv.empty:
            return empty_fig("No shared properties")
        cat = db().catalog
        lower_better = set(cat.loc[cat["Higher_is_better"].astype(str).isin(["0", "0.0"]), "Property"]) if not cat.empty else set()
        norm = piv.copy()
        for c in norm.columns:
            col = norm[c]
            if c in lower_better:
                norm[c] = col.min() / col * 100
            else:
                norm[c] = col / col.max() * 100
        labels = {k: short(v, 34) for k, v in entity_options().items()}
        y = [f"{i}  {labels.get(i, i)}" for i in norm.index]
        raw = piv.map(lambda v: "–" if pd.isna(v) else f"{v:.3g}").values
        fig = go.Figure(go.Heatmap(
            z=norm.values, x=list(norm.columns), y=y, colorscale=[[i / 4, c] for i, c in enumerate(SEQ)],
            zmin=0, zmax=100, xgap=2, ygap=2, customdata=raw, colorbar=dict(title="% of best", thickness=10),
            hovertemplate="%{y}<br>%{x}: %{customdata}  (%{z:.0f}% of best)<extra></extra>"))
        fig.update_yaxes(autorange="reversed")
        return style(fig, height=max(320, 32 * len(y) + 140), legend=False)

    @render_plotly
    def effect():
        prop, comp_id = input.prop(), input.comp_component()
        if not prop or not comp_id:
            return empty_fig("Need blends and characterization data")
        d = db()
        c = d.blend_components
        wt = c[c["Component_ID"] == comp_id].groupby("Blend_ID")["wt_pct"].sum()
        p = filtered_props()
        p = p[(p["Property"] == prop) & (p["Entity_type"] == "Blend")]
        g = p.groupby(["Blend_ID", "Entity"], as_index=False)["Value"].mean()
        g["wt_pct"] = g["Blend_ID"].map(wt).fillna(0)
        # pure material as the 100 % reference point
        pm = d.properties
        pm = pm[(pm["Property"] == prop) & (pm["Material_ID"] == comp_id) & (pm["Entity_type"] == "Material")]
        if g.empty:
            return empty_fig("No data for this property")
        fig = go.Figure()
        fig.add_scatter(x=g["wt_pct"], y=g["Value"], mode="markers", name="Blend",
                        marker=dict(size=11, color=PALETTE[0], line=dict(color="white", width=2)),
                        text=g["Entity"], hovertemplate="%{text}<br>%{x:g} wt.% → %{y:.3g}<extra></extra>")
        if not pm.empty:
            fig.add_scatter(x=[100], y=[pm["Value"].mean()], mode="markers", name="Pure material",
                            marker=dict(size=12, color=PALETTE[1], symbol="diamond", line=dict(color="white", width=2)),
                            hovertemplate="Pure material: %{y:.3g}<extra></extra>")
        fig.update_xaxes(title=f"wt.% {d.material_label(comp_id)}", range=[-3, 103])
        fig.update_yaxes(title=prop)
        return style(fig)

    # ---- printing & quality ----
    @reactive.calc
    def quality() -> pd.DataFrame:
        q = db()["Print_Quality"]
        q = q[q["Blend_ID"].isin(blend_ids())].copy()
        q["Blend"] = q["Blend_ID"] + "  " + q["Blend_ID"].map(blend_names()).fillna("").map(lambda s: short(s, 34))
        return q

    @render_plotly
    def score_strip():
        q = quality().dropna(subset=["Overall_score_1_5"])
        if q.empty:
            return empty_fig("Add rows to Print_Quality to see scores")
        order = q.groupby("Blend")["Overall_score_1_5"].mean().sort_values().index.tolist()
        mean = q.groupby("Blend", as_index=False)["Overall_score_1_5"].mean()
        fig = go.Figure()
        fig.add_bar(x=mean["Overall_score_1_5"], y=mean["Blend"], orientation="h", name="Mean",
                    marker_color=SEQ[1], hovertemplate="%{y}<br>mean %{x:.2f}<extra></extra>")
        fig.add_scatter(x=q["Overall_score_1_5"], y=q["Blend"], mode="markers", name="Each print",
                        marker=dict(size=8, color=PALETTE[0], line=dict(color="white", width=1.5)),
                        customdata=q["Print_ID"], hovertemplate="%{customdata}: %{x}<extra></extra>")
        fig.update_yaxes(categoryorder="array", categoryarray=order)
        fig.update_xaxes(range=[0, 5.2], title="Overall score (1-5)")
        return style(fig, height=max(320, 30 * len(order) + 100))

    @render_plotly
    def success():
        pr = db()["Printing"]
        pr = pr[pr["Blend_ID"].isin(blend_ids()) & pr["Print_completed"].notna()]
        if pr.empty:
            return empty_fig("Add rows to Printing to see success rates")
        g = (pr.assign(ok=pr["Print_completed"].eq("Yes"))
             .groupby("Blend_ID", as_index=False).agg(rate=("ok", "mean"), n=("ok", "size")))
        g["Blend"] = g["Blend_ID"] + "  " + g["Blend_ID"].map(blend_names()).map(lambda s: short(s, 26))
        g = g.sort_values("rate")
        fig = go.Figure(go.Bar(x=g["rate"] * 100, y=g["Blend"], orientation="h", marker_color=PALETTE[2],
                               customdata=g["n"], text=(g["rate"] * 100).map(lambda v: f"{v:.0f}%"),
                               textposition="outside", cliponaxis=False,
                               hovertemplate="%{y}<br>%{x:.0f}% completed (n = %{customdata})<extra></extra>"))
        fig.update_xaxes(range=[0, 115], ticksuffix="%")
        return style(fig, height=max(320, 30 * len(g) + 100), legend=False)

    @render_plotly
    def radar():
        q = quality()
        sel = list(input.radar_blends() or [])
        if q.empty or not sel:
            return empty_fig("Select up to 3 blends with quality data")
        fig = go.Figure()
        cats = [c.replace("_", " ") for c in QUALITY_SCALES]
        for i, b in enumerate(sel):
            s = q[q["Blend_ID"] == b][QUALITY_SCALES].mean()
            if s.isna().all():
                continue
            fig.add_scatterpolar(r=list(s.values) + [s.values[0]], theta=cats + [cats[0]], name=short(blend_names().get(b, b), 40),
                                 line=dict(color=PALETTE[i], width=2), fill="toself", opacity=0.55,
                                 hovertemplate="%{theta}: %{r:.1f}<extra>" + b + "</extra>")
        fig.update_layout(polar=dict(radialaxis=dict(range=[0, 5], tickvals=[1, 2, 3, 4, 5], gridcolor=GRID),
                                     angularaxis=dict(gridcolor=GRID)))
        f = style(fig, height=440)
        f.update_layout(legend=dict(orientation="h", yanchor="top", y=-0.12, x=0.5, xanchor="center"),
                        margin=dict(t=40, b=60))
        f.add_annotation(text="5 = best / no defect", x=0, y=1.08, xref="paper", yref="paper",
                         showarrow=False, font=dict(color=MUTED, size=11))
        return f

    @render_plotly
    def process_window():
        d = db()
        pr = d["Printing"][["Print_ID", "Blend_ID", input.pw_x()]]
        q = d["Print_Quality"][["Print_ID", "Overall_score_1_5"]]
        m = pr.merge(q, on="Print_ID").dropna()
        m = m[m["Blend_ID"].isin(blend_ids())]
        if m.empty:
            return empty_fig("Need prints linked to quality evaluations")
        # Colour by main polymer family (few groups) rather than one hue per blend
        fpb = families_per_blend()
        m["Family"] = m["Blend_ID"].map(lambda b: "/".join(sorted(fpb.get(b, {"?"}), key=str)))
        fams = sorted(m["Family"].unique())
        fig = px.scatter(m, x=input.pw_x(), y="Overall_score_1_5", color="Family",
                         category_orders={"Family": fams}, hover_data=["Print_ID", "Blend_ID"])
        fig.update_traces(marker=dict(size=10, opacity=0.85, line=dict(color="white", width=1.5)))
        fig.update_yaxes(range=[0.5, 5.5], title="Overall score (1-5)")
        return style(fig)

    # ---- data explorer ----
    @reactive.calc
    def table_df() -> pd.DataFrame:
        s = input.table_sheet()
        return db().blend_components if s.startswith("Blend components") else db()[s]

    @render.data_frame
    def raw_table():
        return render.DataGrid(table_df().astype(object), filters=True, height="560px", width="100%")

    @render.download_button(filename=lambda: f"{input.table_sheet().split(' ')[0]}.csv")
    def download_csv():
        buf = io.StringIO()
        table_df().to_csv(buf, index=False)
        yield buf.getvalue()

    @render.ui
    def dictionary():
        blocks = []
        for name, spec in SHEETS.items():
            blocks.append(ui.card(
                ui.card_header(f"{name}  ·  key: {spec['pk']}"),
                ui.p(spec["description"], class_="hint"),
                ui.p(", ".join(spec["columns"]), style="font-family:monospace;font-size:.8rem"),
            ))
        return ui.layout_column_wrap(*blocks, width=1 / 2)


app = App(app_ui, server)
