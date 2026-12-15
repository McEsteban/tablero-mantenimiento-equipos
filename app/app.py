"""
Equipment Maintenance Dashboard
------------------------------------------------
How to use it:
1. Put the most recent Excel file (.xls or .xlsx) in ../data/
2. Install dependencies:
       pip install streamlit pandas plotly openpyxl xlrd
3. Run the app:
       streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from datetime import datetime

# ---------- CONFIGURATION ----------
CARPETA_DATOS = Path(__file__).parent.parent / "data"
REFRESH_MINUTOS = 15

ESTADOS_EJECUTADOS = [
    "Approved",
    "Approved (executed off schedule)",
    "Executed, not approved",
    "Executed, not approved (executed off schedule)",
]

COLS_ORDEN = [
    "Code", "Equipment", "Asset type", "Work centers", "Process", "Owner",
    "Maintenance name", "Maintenance type", "Scheduled start",
    "Scheduled end", "Status", "Actual start", "Actual end",
    "Downtime (days)", "Downtime (hours)", "Cost", "Received by",
    "Reception date", "Generated waste", "Approved", "Maintenance milestone",
    "Waste management owner",
]

# Exports from the original (Spanish-language) system are renamed to the English column names on load
SPANISH_HEADERS = {
    'Código': 'Code',
    'Equipo': 'Equipment',
    'Tipo': 'Asset type',
    'Centros de trabajo': 'Work centers',
    'Proceso': 'Process',
    'Propietario': 'Owner',
    'Nombre del mantenimiento': 'Maintenance name',
    'Tipo de Mantenimiento': 'Maintenance type',
    'Fecha programada de inicio': 'Scheduled start',
    'Fecha programada de fin': 'Scheduled end',
    'Estado': 'Status',
    'Fecha real de inicio': 'Actual start',
    'Fecha real de fin': 'Actual end',
    'Tiempo de parada en días': 'Downtime (days)',
    'Tiempo de parada en horas': 'Downtime (hours)',
    'Costo': 'Cost',
    'Recibido por': 'Received by',
    'Fecha de Recepción': 'Reception date',
    'Generó Residuos': 'Generated waste',
    'Aprobado': 'Approved',
    'Hito Mantenimiento': 'Maintenance milestone',
    'Responsable de gestión de residuos': 'Waste management owner',
    'Actividad': 'Activity',
    'Responsable': 'Assignee',
    'Resultado': 'Result',
    'Otros resultados': 'Other results',
}

# ...and their status / maintenance type values are translated too, so the filters and KPIs keep working
SPANISH_VALUES = {
    'Status': {
        'Aprobado': 'Approved',
        'Aprobado (Ejecutado fuera de la programación)': 'Approved (executed off schedule)',
        'Ejecutado sin aprobar': 'Executed, not approved',
        'Ejecutado sin aprobar (Ejecutado fuera de la programación)': 'Executed, not approved (executed off schedule)',
        'Vencido': 'Overdue',
        'Programado': 'Scheduled',
    },
    'Maintenance type': {
        'Mantenimiento Preventivo Planificado': 'Planned preventive maintenance',
        'Mantenimiento Correctivo Electromecanico': 'Electromechanical corrective maintenance',
        'Mantenimiento Instalación': 'Installation maintenance',
        'Verificación': 'Verification',
        'Mantenimiento Preventivo Paleativo': 'Palliative preventive maintenance',
        'Mantenimiento Correctivo Operativo': 'Operational corrective maintenance',
        'Mantenimiento Correctivo Suministro': 'Supply corrective maintenance',
        'Reparación Temporal': 'Temporary repair',
        'Calibración': 'Calibration',
    },
}

st.set_page_config(page_title="Equipment Maintenance Dashboard", layout="wide", page_icon="🔧")


# ---------- DATA LOADING ----------
@st.cache_data(ttl=REFRESH_MINUTOS * 60)
def cargar_datos():
    archivos = list(CARPETA_DATOS.glob("*.xls")) + list(CARPETA_DATOS.glob("*.xlsx"))
    if not archivos:
        return pd.DataFrame(), None

    archivo_mas_nuevo = max(archivos, key=lambda f: f.stat().st_mtime)
    df = pd.read_excel(archivo_mas_nuevo, header=2)
    df = df.rename(columns=SPANISH_HEADERS)
    df = df.replace({c: m for c, m in SPANISH_VALUES.items() if c in df.columns})

    cols_presentes = [c for c in COLS_ORDEN if c in df.columns]

    df["id_orden"] = df["Code"].notna().cumsum()
    df[cols_presentes] = df[cols_presentes].ffill()

    ordenes = df.drop_duplicates(subset=["id_orden"], keep="first").copy()
    ordenes = ordenes[cols_presentes].reset_index(drop=True)

    # Dates
    for col in ["Scheduled start", "Scheduled end",
                "Actual start", "Actual end", "Reception date"]:
        if col in ordenes.columns:
            ordenes[col] = pd.to_datetime(ordenes[col], errors="coerce", format="mixed")

    # Numeric columns
    for col in ["Downtime (days)", "Downtime (hours)", "Cost"]:
        if col in ordenes.columns:
            ordenes[col] = pd.to_numeric(ordenes[col], errors="coerce")

    ANIO_MIN, ANIO_MAX = 2020, 2035

    def fecha_valida(serie):
        return serie.where(serie.dt.year.between(ANIO_MIN, ANIO_MAX))

    if {"Scheduled start", "Scheduled end"}.issubset(ordenes.columns):
        fpi = fecha_valida(ordenes["Scheduled start"])
        fpf = fecha_valida(ordenes["Scheduled end"])
        ordenes["Scheduled duration (days)"] = (fpf - fpi).dt.days
        ordenes["Planned downtime (hours)"] = ordenes["Scheduled duration (days)"] * 24

    if {"Actual start", "Actual end"}.issubset(ordenes.columns):
        fri = fecha_valida(ordenes["Actual start"])
        frf = fecha_valida(ordenes["Actual end"])
        duracion_real = (frf - fri).dt.days
        ordenes["Actual duration (days)"] = duracion_real.where(duracion_real >= 0)

    if {"Scheduled start", "Actual start"}.issubset(ordenes.columns):
        ordenes["Start deviation (days)"] = (fri - fpi).dt.days
    if {"Scheduled end", "Actual end"}.issubset(ordenes.columns):
        ordenes["End deviation (days)"] = (frf - fpf).dt.days

    if "Status" in ordenes.columns:
        ordenes["Executed"] = ordenes["Status"].isin(ESTADOS_EJECUTADOS)

    if "Scheduled start" in ordenes.columns:
        ordenes["Year-Month"] = ordenes["Scheduled start"].dt.to_period("M").astype(str)

    return ordenes, archivo_mas_nuevo.name


df, nombre_archivo = cargar_datos()

# ---------- HEADER ----------
st.title("🔧 Equipment Maintenance Dashboard")

col_info, col_btn = st.columns([4, 1])
with col_info:
    if nombre_archivo:
        st.caption(
            f"Current file: **{nombre_archivo}** · "
            f"Last loaded: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
            f"(refreshes every {REFRESH_MINUTOS} min)"
        )
with col_btn:
    if st.button("🔄 Refresh now"):
        st.cache_data.clear()
        st.rerun()

if df.empty:
    st.warning(f"No Excel file was found in `{CARPETA_DATOS}`. Put one there and reload.")
    st.stop()

st.info(
    "ℹ️ **About 'Actual start':** the source file almost always has a value, "
    "even for Overdue or Scheduled orders. That is why downtime and costs in "
    "this panel are computed only on orders with an **executed** status (Approved or "
    "Executed, not approved), unless you turn on the option to include all of them.",
    icon="ℹ️",
)

# ---------- FILTERS (sidebar) ----------
st.sidebar.header("Filters")

def filtro_multiselect(col_nombre, etiqueta):
    if col_nombre in df.columns:
        valores = sorted(df[col_nombre].dropna().unique().tolist())
        seleccion = st.sidebar.multiselect(etiqueta, valores, default=valores)
        return seleccion
    return None

f_centro = filtro_multiselect("Work centers", "Work center")
f_tipo = filtro_multiselect("Asset type", "Asset type")
f_tipo_mant = filtro_multiselect("Maintenance type", "Maintenance type")
f_estado = filtro_multiselect("Status", "Status")

# Friendly date filter with presets
rango = None
if "Scheduled start" in df.columns and not df["Scheduled start"].dropna().empty:
    st.sidebar.markdown("---")
    st.sidebar.subheader("📅 Scheduled period")
    
    fecha_min = df["Scheduled start"].min().date()
    fecha_max = df["Scheduled start"].max().date()
    
    opcion_fecha = st.sidebar.radio(
        "Select range:",
        ["Full history", "Last 3 months", "Last 6 months", "Year 2026", "Year 2025", "Custom"],
        index=0
    )
    
    hoy = fecha_max
    if opcion_fecha == "Last 3 months":
        rango = (hoy - pd.DateOffset(months=3)).date(), hoy
    elif opcion_fecha == "Last 6 months":
        rango = (hoy - pd.DateOffset(months=6)).date(), hoy
    elif opcion_fecha == "Year 2026":
        rango = pd.to_datetime("2026-01-01").date(), pd.to_datetime("2026-12-31").date()
    elif opcion_fecha == "Year 2025":
        rango = pd.to_datetime("2025-01-01").date(), pd.to_datetime("2025-12-31").date()
    elif opcion_fecha == "Custom":
        rango = st.sidebar.date_input(
            "Exact range",
            value=(fecha_min, fecha_max),
            min_value=fecha_min,
            max_value=fecha_max
        )
    else:
        rango = (fecha_min, fecha_max)

df_f = df.copy()
if f_centro:
    df_f = df_f[df_f["Work centers"].isin(f_centro)]
if f_tipo:
    df_f = df_f[df_f["Asset type"].isin(f_tipo)]
if f_tipo_mant:
    df_f = df_f[df_f["Maintenance type"].isin(f_tipo_mant)]
if f_estado:
    df_f = df_f[df_f["Status"].isin(f_estado)]
if rango is not None and isinstance(rango, (list, tuple)) and len(rango) == 2:
    df_f = df_f[
        (df_f["Scheduled start"].dt.date >= rango[0]) &
        (df_f["Scheduled start"].dt.date <= rango[1])
    ]

st.sidebar.markdown(f"**{len(df_f):,}** filtered orders (out of {len(df):,} total)")

# ---------- TABS ----------
tab_resumen, tab_paradas, tab_tipo, tab_equipo, tab_fallos, tab_datos = st.tabs(
    ["📊 Overview", "⏱️💰 Downtime and costs", "🛠️ By maintenance type",
     "⚙️ By equipment", "🚨 Failure frequency", "🗂️ Data"]
)

# ===== TAB 1: OVERVIEW =====
with tab_resumen:
    total = len(df_f)
    aprobadas = df_f["Status"].isin(["Approved", "Approved (executed off schedule)"]).sum()
    vencidas = (df_f["Status"] == "Overdue").sum()
    sin_aprobar = df_f["Status"].isin(
        ["Executed, not approved", "Executed, not approved (executed off schedule)"]
    ).sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total orders", f"{total:,}")
    c2.metric("Approved", f"{aprobadas:,}", f"{aprobadas/total*100:.0f}%" if total else None)
    c3.metric("Executed, not approved", f"{sin_aprobar:,}")
    c4.metric("Overdue", f"{vencidas:,}")

    col1, col2 = st.columns(2)
    with col1:
        conteo = df_f["Status"].value_counts().reset_index()
        conteo.columns = ["Status", "Orders"]
        fig = px.bar(conteo, x="Orders", y="Status", orientation="h", title="Orders by status", text="Orders")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")
    with col2:
        conteo = df_f["Maintenance type"].value_counts().reset_index()
        conteo.columns = ["Maintenance type", "Orders"]
        fig = px.bar(conteo, x="Orders", y="Maintenance type", orientation="h",
                     title="Orders by maintenance type", text="Orders")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

    MESES_ES = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
                7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec"}
    if df_f["Scheduled start"].notna().any():
        max_periodo = df_f["Scheduled start"].max().to_period("M")
        ventana_12m = pd.period_range(end=max_periodo, periods=12, freq="M")
        conteo_periodo = (
            df_f[df_f["Scheduled start"].dt.to_period("M").isin(ventana_12m)]
            .groupby(df_f["Scheduled start"].dt.to_period("M")).size()
            .reindex(ventana_12m, fill_value=0)
        )
        tendencia = pd.DataFrame({
            "Month": [f"{MESES_ES[p.month]} {p.year}" for p in ventana_12m],
            "Orders": conteo_periodo.values,
        })
        fig = px.line(tendencia, x="Month", y="Orders", markers=True,
                     title="Scheduled orders per month (last 12 months)")
        st.plotly_chart(fig, width="stretch")

    col3, col4 = st.columns(2)
    with col3:
        conteo = df_f["Work centers"].value_counts().reset_index()
        conteo.columns = ["Work center", "Orders"]
        fig = px.bar(conteo, x="Work center", y="Orders", title="Orders by work center", text="Orders")
        st.plotly_chart(fig, width="stretch")
    with col4:
        conteo = df_f["Asset type"].value_counts().reset_index()
        conteo.columns = ["Asset type", "Orders"]
        fig = px.pie(conteo, names="Asset type", values="Orders", hole=0.4, title="Orders by asset type")
        st.plotly_chart(fig, width="stretch")

# ===== TAB 2: DOWNTIME AND COSTS =====
with tab_paradas:
    st.subheader("⏱️ Downtime and 💰 costs")

    solo_ejecutados = st.checkbox(
        "Compute only with orders that were actually executed (recommended)", value=True,
        help="Excludes Overdue and Scheduled orders, where 'Actual start' does not reflect a real execution.",
    )
    base = df_f[df_f["Executed"]] if solo_ejecutados else df_f

    tiene_costo = (base["Cost"].fillna(0) > 0).sum()
    st.caption(
        f"Of {len(base):,} orders in this view, only **{tiene_costo:,}** have a recorded cost "
        "above 0 — most orders have no cost captured in the system."
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Average downtime (hours)", f"{base['Downtime (hours)'].mean():.1f}"
              if base["Downtime (hours)"].notna().any() else "N/A")
    c2.metric("Average downtime (days)", f"{base['Downtime (days)'].mean():.1f}"
              if base["Downtime (days)"].notna().any() else "N/A")
    c3.metric("Total recorded cost", f"${base['Cost'].sum():,.2f}")
    c4.metric("Average cost (only cost > 0)",
              f"${base.loc[base['Cost'] > 0, 'Cost'].mean():,.2f}" if tiene_costo else "N/A")

    col1, col2 = st.columns(2)
    with col1:
        datos_horas = base[base["Downtime (hours)"] > 0]
        if not datos_horas.empty:
            fig = px.histogram(datos_horas, x="Downtime (hours)", nbins=30,
                                title="Downtime distribution (hours, > 0)")
            st.plotly_chart(fig, width="stretch")
        else:
            st.info("No downtime above 0 with the current filters.")
    with col2:
        prom = base.groupby("Maintenance type")["Downtime (hours)"].mean().reset_index()
        prom = prom.dropna().sort_values("Downtime (hours)", ascending=False)
        if not prom.empty:
            fig = px.bar(prom, x="Downtime (hours)", y="Maintenance type", orientation="h",
                         title="Average downtime hours by maintenance type")
            st.plotly_chart(fig, width="stretch")

    st.subheader("Top 10 equipment by accumulated downtime (hours)")
    top_parada = (
        base.groupby("Equipment")["Downtime (hours)"].sum()
        .sort_values(ascending=False).head(10).reset_index()
    )
    if not top_parada.empty and top_parada["Downtime (hours)"].sum() > 0:
        fig = px.bar(top_parada, x="Downtime (hours)", y="Equipment", orientation="h", text="Downtime (hours)")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")
    else:
        st.info("Not enough downtime data for this ranking.")

    st.divider()
    
    st.subheader("📅 Time distribution by maintenance stage")
    st.caption("Order frequency grouped by day ranges, along with the overall average.")

    datos_duracion = base.dropna(subset=["Actual duration (days)", "Scheduled start"]).copy()

    if datos_duracion.empty:
        st.info("Not enough valid date data for this comparison with the current filters.")
    else:
        def clasificar_rangos_dias(dias):
            if pd.isna(dias) or dias < 0:
                return "No data"
            elif dias == 0:
                return "Same day (0d)"
            elif dias <= 3:
                return "1 to 3 days"
            elif dias <= 7:
                return "4 to 7 days"
            elif dias <= 15:
                return "8 to 15 days"
            else:
                return "More than 15 days"

        orden_rangos = ["Same day (0d)", "1 to 3 days", "4 to 7 days", "8 to 15 days", "More than 15 days", "No data"]
        datos_duracion["Duration range"] = datos_duracion["Actual duration (days)"].apply(clasificar_rangos_dias)

        prom_duracion_dias = datos_duracion["Actual duration (days)"].mean()
        prom_duracion_str = f"{prom_duracion_dias:.1f}" if pd.notna(prom_duracion_dias) else "N/A"

        m1, m2 = st.columns([1, 2])
        with m1:
            st.metric("Actual average execution time", f"{prom_duracion_str} days")
            st.caption("Average days elapsed from the actual start date to the end of the order.")
            
        with m2:
            distrib_dias = datos_duracion["Duration range"].value_counts().reindex(orden_rangos).dropna().reset_index()
            distrib_dias.columns = ["Range", "Orders"]
            
            fig_dist = px.bar(
                distrib_dias, x="Range", y="Orders", text="Orders",
                title=f"Orders by execution days (average: {prom_duracion_str} days)",
                color="Range"
            )
            fig_dist.update_traces(textposition="outside")
            fig_dist.update_layout(showlegend=False, margin=dict(t=40))
            st.plotly_chart(fig_dist, width="stretch")

        datos_duracion["Month_period"] = datos_duracion["Scheduled start"].dt.to_period("M")
        tendencia_duracion = (
            datos_duracion.groupby("Month_period")
            .agg(**{"Average actual duration (days)": ("Actual duration (days)", "mean"),
                     "Orders": ("Actual duration (days)", "count")})
            .reset_index()
        )
        tendencia_duracion["Month"] = tendencia_duracion["Month_period"].astype(str)
        tendencia_duracion = tendencia_duracion.sort_values("Month_period")

        fig = px.line(
            tendencia_duracion, x="Month", y="Average actual duration (days)", markers=True,
            hover_data=["Orders"],
            title="Average execution days by scheduled month",
        )
        st.plotly_chart(fig, width="stretch")

        # BAR CHART COMPARISON
        stats_duracion = (
            datos_duracion.groupby("Maintenance type")["Actual duration (days)"]
            .agg(Mean="mean", Median="median", Count="count")
            .reset_index()
        )
        
        stats_duracion_largo = stats_duracion.melt(
            id_vars=["Maintenance type", "Count"],
            value_vars=["Mean", "Median"],
            var_name="Metric",
            value_name="Days"
        )

        fig_bar_duracion = px.bar(
            stats_duracion_largo,
            x="Maintenance type",
            y="Days",
            color="Metric",
            barmode="group",
            hover_data=["Count"],
            title="Actual duration: mean vs. median (days)",
            text_auto=".1f"
        )
        fig_bar_duracion.update_layout(
            xaxis_tickangle=-45,
            xaxis_title=None,
            legend_title_text=None
        )
        st.plotly_chart(fig_bar_duracion, width="stretch")

        casos_extremos = datos_duracion[datos_duracion["Actual duration (days)"] > 30]
        if not casos_extremos.empty:
            with st.expander(f"⚠️ {len(casos_extremos)} orders with an unusually long duration (more than 30 days)"):
                cols_extremos = [c for c in ["Code", "Equipment", "Maintenance type",
                                             "Scheduled start", "Actual duration (days)"]
                                  if c in casos_extremos.columns]
                st.dataframe(
                    casos_extremos[cols_extremos].sort_values("Actual duration (days)", ascending=False),
                    width="stretch",
                )

        comparacion = (
            datos_duracion.dropna(subset=["Scheduled duration (days)"])
            .groupby("Maintenance type")[["Scheduled duration (days)", "Actual duration (days)"]]
            .mean().reset_index()
        )
        if not comparacion.empty:
            comparacion_largo = comparacion.melt(
                id_vars="Maintenance type", var_name="Metric", value_name="Average days"
            )
            fig = px.bar(
                comparacion_largo, x="Maintenance type", y="Average days", color="Metric",
                barmode="group", title="Scheduled vs. actual duration (average days, by type)",
            )
            fig.update_layout(xaxis_tickangle=-45)
            st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("🅰️ Actual downtime vs. planned downtime")
    st.caption(
        "'Actual' is the recorded downtime. 'Planned' is the duration planned from the "
        "scheduled start and end dates (in hours)."
    )

    datos_paro = base.dropna(subset=["Downtime (hours)", "Planned downtime (hours)"])
    if datos_paro.empty:
        st.info("Not enough data to compare actual against planned downtime.")
    else:
        comp_paro = (
            datos_paro.groupby("Maintenance type")[
                ["Downtime (hours)", "Planned downtime (hours)"]
            ].mean().reset_index()
        )
        comp_paro = comp_paro.rename(columns={
            "Downtime (hours)": "Actual downtime (hours)",
            "Planned downtime (hours)": "Planned downtime (hours)",
        })
        comp_paro_largo = comp_paro.melt(
            id_vars="Maintenance type", var_name="Metric", value_name="Average hours"
        )
        fig = px.bar(
            comp_paro_largo, x="Maintenance type", y="Average hours", color="Metric",
            barmode="group", title="Actual vs. planned downtime (average hours, by type)",
        )
        fig.update_layout(xaxis_tickangle=-45)
        st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("📆 Schedule compliance: was the planned date met?")

    datos_desv = base.dropna(subset=["Start deviation (days)"])
    if datos_desv.empty:
        st.info("Not enough valid date data to compute compliance.")
    else:
        a_tiempo = (datos_desv["Start deviation (days)"] <= 0).sum()
        atrasadas = (datos_desv["Start deviation (days)"] > 0).sum()

        c1, c2 = st.columns(2)
        c1.metric("Started on time or early", f"{a_tiempo:,}", f"{a_tiempo/len(datos_desv)*100:.0f}%")
        c2.metric("Started late", f"{atrasadas:,}", f"{atrasadas/len(datos_desv)*100:.0f}%")

        fig = px.histogram(
            datos_desv, x="Start deviation (days)", nbins=40,
            title="Start deviation distribution (days late or early)",
        )
        fig.add_vline(x=0, line_dash="dash", line_color="red",
                       annotation_text="On time", annotation_position="top")
        st.plotly_chart(fig, width="stretch")

        prom_desv_tipo = (
            datos_desv.groupby("Maintenance type")["Start deviation (days)"]
            .mean().sort_values(ascending=False).reset_index()
        )
        fig = px.bar(
            prom_desv_tipo, x="Start deviation (days)", y="Maintenance type", orientation="h",
            title="Average start deviation by maintenance type (days)",
        )
        fig.add_vline(x=0, line_dash="dash", line_color="red")
        st.plotly_chart(fig, width="stretch")

        st.subheader("Detail: scheduled (start → end) vs. actual (start → end)")
        cols_detalle = [c for c in [
            "Code", "Equipment", "Maintenance type",
            "Scheduled start", "Scheduled end",
            "Actual start", "Actual end",
            "Start deviation (days)", "End deviation (days)",
        ] if c in datos_desv.columns]
        st.dataframe(
            datos_desv[cols_detalle].sort_values("Start deviation (days)", ascending=False),
            width="stretch",
        )

    if tiene_costo:
        st.subheader("Orders with a recorded cost (> 0)")
        cols_costo = [c for c in ["Code", "Equipment", "Maintenance type", "Status",
                                   "Scheduled start", "Cost"] if c in base.columns]
        st.dataframe(
            base.loc[base["Cost"] > 0, cols_costo].sort_values("Cost", ascending=False),
            width="stretch",
        )

# ===== TAB 3: BY MAINTENANCE TYPE =====
with tab_tipo:
    st.subheader("🛠️ Look up by maintenance type")

    tipos_disponibles = sorted(df["Maintenance type"].dropna().unique().tolist())
    tipo_sel = st.selectbox("Select a maintenance type", tipos_disponibles)

    datos_tipo = df_f[df_f["Maintenance type"] == tipo_sel]
    ejecutadas_tipo = datos_tipo[datos_tipo["Executed"]]

    c1, c2, c3 = st.columns(3)
    c1.metric("Total orders", f"{len(datos_tipo):,}")
    c2.metric("Average downtime (hours)",
              f"{ejecutadas_tipo['Downtime (hours)'].mean():.1f}"
              if ejecutadas_tipo["Downtime (hours)"].notna().any() else "N/A")
    c3.metric("Total recorded cost", f"${ejecutadas_tipo['Cost'].sum():,.2f}")

    if not datos_tipo.empty:
        col1, col2 = st.columns(2)
        with col1:
            conteo = datos_tipo["Status"].value_counts().reset_index()
            conteo.columns = ["Status", "Orders"]
            fig = px.bar(conteo, x="Orders", y="Status", orientation="h", title=f"Statuses — {tipo_sel}")
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")
        with col2:
            conteo = datos_tipo["Equipment"].value_counts().head(10).reset_index()
            conteo.columns = ["Equipment", "Orders"]
            fig = px.bar(conteo, x="Orders", y="Equipment", orientation="h", title=f"Top 10 equipment — {tipo_sel}")
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")
    else:
        st.info("No orders recorded for this type with the current global filters.")

# ===== TAB 4: BY EQUIPMENT =====
with tab_equipo:
    st.subheader("⚙️ History by equipment")

    # Shows every piece of equipment regardless of the sidebar filters
    equipos_todos = sorted(df["Equipment"].dropna().unique().tolist())
    equipo_sel = st.selectbox("Select equipment", equipos_todos)

    datos_eq = df_f[df_f["Equipment"] == equipo_sel]
    ejecutadas_eq = datos_eq[datos_eq["Executed"]]

    c1, c2, c3 = st.columns(3)
    c1.metric("Total orders (filtered)", f"{len(datos_eq):,}")
    c2.metric("Average downtime (hours)",
              f"{ejecutadas_eq['Downtime (hours)'].mean():.1f}"
              if ejecutadas_eq["Downtime (hours)"].notna().any() else "N/A")
    c3.metric("Total recorded cost", f"${ejecutadas_eq['Cost'].sum():,.2f}")

    if not datos_eq.empty:
        conteo = datos_eq["Maintenance type"].value_counts().reset_index()
        conteo.columns = ["Maintenance type", "Orders"]
        fig = px.bar(conteo, x="Orders", y="Maintenance type", orientation="h",
                     title=f"Maintenance types — {equipo_sel}")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

        st.subheader("Order history")
        cols_hist = [c for c in ["Code", "Maintenance name", "Maintenance type", "Status",
                                  "Scheduled start", "Actual start",
                                  "Downtime (hours)", "Cost"] if c in datos_eq.columns]
        st.dataframe(
            datos_eq[cols_hist].sort_values("Scheduled start", ascending=False),
            width="stretch",
        )
    else:
        st.info("There are no orders for this equipment in the selected filter range.")

# ===== TAB 5: FAILURE FREQUENCY =====
with tab_fallos:
    st.subheader("🚨 Failure frequency by equipment")
    st.caption(
        "Corrective maintenance orders and temporary repairs are counted as 'failures'. "
        "Frequency is computed from the reported or scheduled date."
    )

    TIPOS_FALLA = [
        "Electromechanical corrective maintenance",
        "Operational corrective maintenance",
        "Supply corrective maintenance",
        "Temporary repair",
    ]
    tipos_falla_presentes = [t for t in TIPOS_FALLA if t in df_f["Maintenance type"].unique()]

    fallos = df_f[df_f["Maintenance type"].isin(tipos_falla_presentes)].copy()

    if fallos.empty:
        st.info("No corrective/repair orders with the current filters.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Total reported failures", f"{len(fallos):,}")
        c2.metric("Distinct equipment with failures", f"{fallos['Equipment'].nunique():,}")
        c3.metric("Average failures per equipment", f"{len(fallos)/fallos['Equipment'].nunique():.1f}")

        st.subheader("Equipment with the most reported failures")
        top_fallas_equipo = fallos["Equipment"].value_counts().head(10).reset_index()
        top_fallas_equipo.columns = ["Equipment", "Failures"]
        fig = px.bar(top_fallas_equipo, x="Failures", y="Equipment", orientation="h", text="Failures",
                     title="Top 10 equipment by recorded failures")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

        def dias_entre_fallas(grupo):
            fechas = grupo["Scheduled start"].dropna().sort_values()
            if len(fechas) < 2:
                return pd.Series({"mean": pd.NA, "max": pd.NA, "min": pd.NA})
            diffs = fechas.diff().dropna().dt.days
            return pd.Series({"mean": diffs.mean(), "max": diffs.max(), "min": diffs.min()})

        conteo_por_equipo = fallos["Equipment"].value_counts()
        equipos_recurrentes = conteo_por_equipo[conteo_por_equipo >= 3].index

        frecuencia = (
            fallos[fallos["Equipment"].isin(equipos_recurrentes)]
            .groupby("Equipment").apply(dias_entre_fallas)
            .dropna().sort_values("mean")
        )

        if frecuencia.empty:
            st.info("Not enough equipment with 3 or more failures to compute a reliable frequency.")
        else:
            st.subheader("How often does each piece of equipment fail? (3+ failures)")

            tabla_frecuencia = frecuencia.reset_index()
            tabla_frecuencia.columns = ["Equipment", "Average days between failures",
                                         "Max days between failures", "Min days between failures"]
            tabla_frecuencia["Total failures"] = tabla_frecuencia["Equipment"].map(conteo_por_equipo)
            tabla_frecuencia["Average days between failures"] = tabla_frecuencia["Average days between failures"].round(1)

            fig = px.bar(
                tabla_frecuencia.head(10), x="Average days between failures", y="Equipment", orientation="h",
                text="Average days between failures",
                title="Top 10 equipment that fail most often (fewest days between failures)",
            )
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")

            st.dataframe(tabla_frecuencia, width="stretch")

    # -------------------------------------------------------------
    # DETAILED LOOKUP BY EQUIPMENT (sub-tabs)
    # -------------------------------------------------------------
    st.divider()
    st.subheader("🔍 Individual history by equipment")

    subtab_corr, subtab_prev = st.tabs([
        "🚨 Corrective maintenance and failures", 
        "📅 Preventive maintenance and control"
    ])

    # 1. Corrective lookup
    with subtab_corr:
        df_corr_global = df[df["Maintenance type"].isin(TIPOS_FALLA)].copy()
        df_corr_filtrado = df_f[df_f["Maintenance type"].isin(TIPOS_FALLA)].copy()

        equipos_corr_todos = sorted(df_corr_global["Equipment"].dropna().unique().tolist())
        equipo_corr_sel = st.selectbox(
            "Select equipment to analyze its recorded failures:",
            equipos_corr_todos,
            key="sel_corr_eq"
        )

        datos_corr_eq = df_corr_filtrado[df_corr_filtrado["Equipment"] == equipo_corr_sel]
        ejecutadas_corr_eq = datos_corr_eq[datos_corr_eq["Executed"]]

        fechas_corr = datos_corr_eq["Scheduled start"].dropna().sort_values()
        if len(fechas_corr) >= 2:
            dias_entre = fechas_corr.diff().dropna().dt.days.mean()
            dias_str = f"{dias_entre:.1f} days"
        else:
            dias_str = "Not enough data (<2 failures)"

        q1, q2, q3, q4 = st.columns(4)
        q1.metric("Number of failures", f"{len(datos_corr_eq):,}")
        q2.metric("Downtime hours from failures", f"{ejecutadas_corr_eq['Downtime (hours)'].sum():,.1f} hrs")
        q3.metric("Accumulated cost", f"${ejecutadas_corr_eq['Cost'].sum():,.2f}")
        q4.metric("Average days between failures", dias_str)

        if not datos_corr_eq.empty:
            col_c1, col_c2 = st.columns([1, 1])
            with col_c1:
                conteo_corr_tipo = datos_corr_eq["Maintenance type"].value_counts().reset_index()
                conteo_corr_tipo.columns = ["Corrective type", "Count"]
                fig_pie_corr = px.pie(
                    conteo_corr_tipo, names="Corrective type", values="Count", hole=0.4,
                    title=f"Failure types for: {equipo_corr_sel}"
                )
                st.plotly_chart(fig_pie_corr, width="stretch")

            with col_c2:
                st.markdown(f"**Failure detail for {equipo_corr_sel}**")
                cols_corr_eq = [c for c in ["Code", "Maintenance name", "Maintenance type", "Status",
                                            "Scheduled start", "Downtime (hours)", "Cost"]
                                if c in datos_corr_eq.columns]
                st.dataframe(
                    datos_corr_eq[cols_corr_eq].sort_values("Scheduled start", ascending=False),
                    width="stretch",
                    height=250
                )
        else:
            st.info(f"ℹ️ **{equipo_corr_sel}** has no corrective failures in the selected filter range.")

    # 2. Preventive lookup (HTST pasteurizers show up here)
    with subtab_prev:
        TIPOS_PREVENTIVOS = [
            "Planned preventive maintenance",
            "Verification",
            "Palliative preventive maintenance",
            "Calibration",
            "Installation maintenance",
        ]

        df_prev_global = df[df["Maintenance type"].isin(TIPOS_PREVENTIVOS)].copy()
        df_prev_filtrado = df_f[df_f["Maintenance type"].isin(TIPOS_PREVENTIVOS)].copy()

        equipos_prev_todos = sorted(df_prev_global["Equipment"].dropna().unique().tolist())
        equipo_prev_sel = st.selectbox(
            "Select equipment to analyze its preventive orders/verifications:",
            equipos_prev_todos,
            key="sel_prev_eq"
        )

        datos_prev_eq = df_prev_filtrado[df_prev_filtrado["Equipment"] == equipo_prev_sel]
        ejecutadas_prev_eq = datos_prev_eq[datos_prev_eq["Executed"]]

        p1, p2, p3 = st.columns(3)
        p1.metric("Scheduled orders", f"{len(datos_prev_eq):,}")
        p2.metric("Planned/actual downtime hours", f"{ejecutadas_prev_eq['Downtime (hours)'].sum():,.1f} hrs")
        p3.metric("Preventive maintenance cost", f"${ejecutadas_prev_eq['Cost'].sum():,.2f}")

        if not datos_prev_eq.empty:
            col_p1, col_p2 = st.columns([1, 1])
            with col_p1:
                conteo_prev_tipo = datos_prev_eq["Maintenance type"].value_counts().reset_index()
                conteo_prev_tipo.columns = ["Maintenance type", "Count"]
                fig_pie_prev = px.pie(
                    conteo_prev_tipo, names="Maintenance type", values="Count", hole=0.4,
                    title=f"Preventive maintenance for: {equipo_prev_sel}"
                )
                st.plotly_chart(fig_pie_prev, width="stretch")

            with col_p2:
                st.markdown(f"**Preventive history for {equipo_prev_sel}**")
                cols_prev_eq = [c for c in ["Code", "Maintenance name", "Maintenance type", "Status",
                                            "Scheduled start", "Actual start", "Cost"]
                                if c in datos_prev_eq.columns]
                st.dataframe(
                    datos_prev_eq[cols_prev_eq].sort_values("Scheduled start", ascending=False),
                    width="stretch",
                    height=250
                )
        else:
            st.info(f"ℹ️ **{equipo_prev_sel}** has no preventive orders in the selected range.")

# ===== TAB 6: DATA =====
with tab_datos:
    st.subheader("Filtered data (order level)")
    st.dataframe(df_f, width="stretch")
    st.download_button(
        "⬇️ Download filtered data (CSV)",
        df_f.to_csv(index=False).encode("utf-8-sig"),
        file_name="maintenance_filtered.csv",
        mime="text/csv",
    )