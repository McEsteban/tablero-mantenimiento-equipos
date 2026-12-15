"""
Tablero de Mantenimiento de Equipos
------------------------------------------------
Cómo usarlo:
1. Coloca el archivo Excel (.xls o .xlsx) más reciente en ../data/
2. Instala dependencias:
       pip install streamlit pandas plotly openpyxl xlrd
3. Corre la app:
       streamlit run app.py
"""

import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path
from datetime import datetime

# ---------- CONFIGURACIÓN ----------
CARPETA_DATOS = Path(__file__).parent.parent / "data"
REFRESH_MINUTOS = 15

ESTADOS_EJECUTADOS = [
    "Aprobado",
    "Aprobado (Ejecutado fuera de la programación)",
    "Ejecutado sin aprobar",
    "Ejecutado sin aprobar (Ejecutado fuera de la programación)",
]

COLS_ORDEN = [
    "Código", "Equipo", "Tipo", "Centros de trabajo", "Proceso", "Propietario",
    "Nombre del mantenimiento", "Tipo de Mantenimiento", "Fecha programada de inicio",
    "Fecha programada de fin", "Estado", "Fecha real de inicio", "Fecha real de fin",
    "Tiempo de parada en días", "Tiempo de parada en horas", "Costo", "Recibido por",
    "Fecha de Recepción", "Generó Residuos", "Aprobado", "Hito Mantenimiento",
    "Responsable de gestión de residuos",
]

st.set_page_config(page_title="Tablero de Mantenimiento de Equipos", layout="wide", page_icon="🔧")


# ---------- CARGA DE DATOS ----------
@st.cache_data(ttl=REFRESH_MINUTOS * 60)
def cargar_datos():
    archivos = list(CARPETA_DATOS.glob("*.xls")) + list(CARPETA_DATOS.glob("*.xlsx"))
    if not archivos:
        return pd.DataFrame(), None

    archivo_mas_nuevo = max(archivos, key=lambda f: f.stat().st_mtime)
    df = pd.read_excel(archivo_mas_nuevo, header=2)

    cols_presentes = [c for c in COLS_ORDEN if c in df.columns]

    df["id_orden"] = df["Código"].notna().cumsum()
    df[cols_presentes] = df[cols_presentes].ffill()

    ordenes = df.drop_duplicates(subset=["id_orden"], keep="first").copy()
    ordenes = ordenes[cols_presentes].reset_index(drop=True)

    # Fechas
    for col in ["Fecha programada de inicio", "Fecha programada de fin",
                "Fecha real de inicio", "Fecha real de fin", "Fecha de Recepción"]:
        if col in ordenes.columns:
            ordenes[col] = pd.to_datetime(ordenes[col], errors="coerce", format="mixed")

    # Numéricos
    for col in ["Tiempo de parada en días", "Tiempo de parada en horas", "Costo"]:
        if col in ordenes.columns:
            ordenes[col] = pd.to_numeric(ordenes[col], errors="coerce")

    ANIO_MIN, ANIO_MAX = 2020, 2035

    def fecha_valida(serie):
        return serie.where(serie.dt.year.between(ANIO_MIN, ANIO_MAX))

    if {"Fecha programada de inicio", "Fecha programada de fin"}.issubset(ordenes.columns):
        fpi = fecha_valida(ordenes["Fecha programada de inicio"])
        fpf = fecha_valida(ordenes["Fecha programada de fin"])
        ordenes["Duración programada (días)"] = (fpf - fpi).dt.days
        ordenes["Duración teórica de paro (horas)"] = ordenes["Duración programada (días)"] * 24

    if {"Fecha real de inicio", "Fecha real de fin"}.issubset(ordenes.columns):
        fri = fecha_valida(ordenes["Fecha real de inicio"])
        frf = fecha_valida(ordenes["Fecha real de fin"])
        duracion_real = (frf - fri).dt.days
        ordenes["Duración real (días)"] = duracion_real.where(duracion_real >= 0)

    if {"Fecha programada de inicio", "Fecha real de inicio"}.issubset(ordenes.columns):
        ordenes["Desviación inicio (días)"] = (fri - fpi).dt.days
    if {"Fecha programada de fin", "Fecha real de fin"}.issubset(ordenes.columns):
        ordenes["Desviación fin (días)"] = (frf - fpf).dt.days

    if "Estado" in ordenes.columns:
        ordenes["Ejecutado"] = ordenes["Estado"].isin(ESTADOS_EJECUTADOS)

    if "Fecha programada de inicio" in ordenes.columns:
        ordenes["Año-Mes"] = ordenes["Fecha programada de inicio"].dt.to_period("M").astype(str)

    return ordenes, archivo_mas_nuevo.name


df, nombre_archivo = cargar_datos()

# ---------- ENCABEZADO ----------
st.title("🔧 Tablero de Mantenimiento de Equipos")

col_info, col_btn = st.columns([4, 1])
with col_info:
    if nombre_archivo:
        st.caption(
            f"Archivo actual: **{nombre_archivo}** · "
            f"Última carga: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
            f"(se refresca cada {REFRESH_MINUTOS} min)"
        )
with col_btn:
    if st.button("🔄 Actualizar ahora"):
        st.cache_data.clear()
        st.rerun()

if df.empty:
    st.warning(f"No se encontró ningún archivo Excel en `{CARPETA_DATOS}`. Coloca uno ahí y recarga.")
    st.stop()

st.info(
    "ℹ️ **Sobre 'Fecha real de inicio':** en el archivo fuente casi siempre trae un valor, "
    "incluso en órdenes Vencidas o Programadas. Por eso los tiempos de parada y costos de "
    "este panel se calculan solo sobre órdenes con estado **ejecutado** (Aprobado o "
    "Ejecutado sin aprobar), salvo que actives la opción de incluir todas.",
    icon="ℹ️",
)

# ---------- FILTROS (barra lateral) ----------
st.sidebar.header("Filtros")

def filtro_multiselect(col_nombre, etiqueta):
    if col_nombre in df.columns:
        valores = sorted(df[col_nombre].dropna().unique().tolist())
        seleccion = st.sidebar.multiselect(etiqueta, valores, default=valores)
        return seleccion
    return None

f_centro = filtro_multiselect("Centros de trabajo", "Centro de trabajo")
f_tipo = filtro_multiselect("Tipo", "Tipo de activo")
f_tipo_mant = filtro_multiselect("Tipo de Mantenimiento", "Tipo de Mantenimiento")
f_estado = filtro_multiselect("Estado", "Estado")

# Filtro de fechas amigable mediante Presets
rango = None
if "Fecha programada de inicio" in df.columns and not df["Fecha programada de inicio"].dropna().empty:
    st.sidebar.markdown("---")
    st.sidebar.subheader("📅 Período Programado")
    
    fecha_min = df["Fecha programada de inicio"].min().date()
    fecha_max = df["Fecha programada de inicio"].max().date()
    
    opcion_fecha = st.sidebar.radio(
        "Seleccionar rango:",
        ["Todo el historial", "Últimos 3 meses", "Últimos 6 meses", "Año 2026", "Año 2025", "Personalizado"],
        index=0
    )
    
    hoy = fecha_max
    if opcion_fecha == "Últimos 3 meses":
        rango = (hoy - pd.DateOffset(months=3)).date(), hoy
    elif opcion_fecha == "Últimos 6 meses":
        rango = (hoy - pd.DateOffset(months=6)).date(), hoy
    elif opcion_fecha == "Año 2026":
        rango = pd.to_datetime("2026-01-01").date(), pd.to_datetime("2026-12-31").date()
    elif opcion_fecha == "Año 2025":
        rango = pd.to_datetime("2025-01-01").date(), pd.to_datetime("2025-12-31").date()
    elif opcion_fecha == "Personalizado":
        rango = st.sidebar.date_input(
            "Rango exacto",
            value=(fecha_min, fecha_max),
            min_value=fecha_min,
            max_value=fecha_max
        )
    else:
        rango = (fecha_min, fecha_max)

df_f = df.copy()
if f_centro:
    df_f = df_f[df_f["Centros de trabajo"].isin(f_centro)]
if f_tipo:
    df_f = df_f[df_f["Tipo"].isin(f_tipo)]
if f_tipo_mant:
    df_f = df_f[df_f["Tipo de Mantenimiento"].isin(f_tipo_mant)]
if f_estado:
    df_f = df_f[df_f["Estado"].isin(f_estado)]
if rango is not None and isinstance(rango, (list, tuple)) and len(rango) == 2:
    df_f = df_f[
        (df_f["Fecha programada de inicio"].dt.date >= rango[0]) &
        (df_f["Fecha programada de inicio"].dt.date <= rango[1])
    ]

st.sidebar.markdown(f"**{len(df_f):,}** órdenes filtradas (de {len(df):,} totales)")

# ---------- PESTAÑAS ----------
tab_resumen, tab_paradas, tab_tipo, tab_equipo, tab_fallos, tab_datos = st.tabs(
    ["📊 Resumen general", "⏱️💰 Paradas y costos", "🛠️ Por Tipo de Mantenimiento",
     "⚙️ Por Equipo", "🚨 Frecuencia de Fallos", "🗂️ Datos"]
)

# ===== TAB 1: RESUMEN GENERAL =====
with tab_resumen:
    total = len(df_f)
    aprobadas = df_f["Estado"].isin(["Aprobado", "Aprobado (Ejecutado fuera de la programación)"]).sum()
    vencidas = (df_f["Estado"] == "Vencido").sum()
    sin_aprobar = df_f["Estado"].isin(
        ["Ejecutado sin aprobar", "Ejecutado sin aprobar (Ejecutado fuera de la programación)"]
    ).sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total de órdenes", f"{total:,}")
    c2.metric("Aprobadas", f"{aprobadas:,}", f"{aprobadas/total*100:.0f}%" if total else None)
    c3.metric("Ejecutadas sin aprobar", f"{sin_aprobar:,}")
    c4.metric("Vencidas", f"{vencidas:,}")

    col1, col2 = st.columns(2)
    with col1:
        conteo = df_f["Estado"].value_counts().reset_index()
        conteo.columns = ["Estado", "Órdenes"]
        fig = px.bar(conteo, x="Órdenes", y="Estado", orientation="h", title="Órdenes por Estado", text="Órdenes")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")
    with col2:
        conteo = df_f["Tipo de Mantenimiento"].value_counts().reset_index()
        conteo.columns = ["Tipo de Mantenimiento", "Órdenes"]
        fig = px.bar(conteo, x="Órdenes", y="Tipo de Mantenimiento", orientation="h",
                     title="Órdenes por Tipo de Mantenimiento", text="Órdenes")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

    MESES_ES = {1: "Ene", 2: "Feb", 3: "Mar", 4: "Abr", 5: "May", 6: "Jun",
                7: "Jul", 8: "Ago", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dic"}
    if df_f["Fecha programada de inicio"].notna().any():
        max_periodo = df_f["Fecha programada de inicio"].max().to_period("M")
        ventana_12m = pd.period_range(end=max_periodo, periods=12, freq="M")
        conteo_periodo = (
            df_f[df_f["Fecha programada de inicio"].dt.to_period("M").isin(ventana_12m)]
            .groupby(df_f["Fecha programada de inicio"].dt.to_period("M")).size()
            .reindex(ventana_12m, fill_value=0)
        )
        tendencia = pd.DataFrame({
            "Mes": [f"{MESES_ES[p.month]} {p.year}" for p in ventana_12m],
            "Órdenes": conteo_periodo.values,
        })
        fig = px.line(tendencia, x="Mes", y="Órdenes", markers=True,
                     title="Órdenes programadas por mes (últimos 12 meses)")
        st.plotly_chart(fig, width="stretch")

    col3, col4 = st.columns(2)
    with col3:
        conteo = df_f["Centros de trabajo"].value_counts().reset_index()
        conteo.columns = ["Centro de trabajo", "Órdenes"]
        fig = px.bar(conteo, x="Centro de trabajo", y="Órdenes", title="Órdenes por Centro de trabajo", text="Órdenes")
        st.plotly_chart(fig, width="stretch")
    with col4:
        conteo = df_f["Tipo"].value_counts().reset_index()
        conteo.columns = ["Tipo de activo", "Órdenes"]
        fig = px.pie(conteo, names="Tipo de activo", values="Órdenes", hole=0.4, title="Órdenes por Tipo de activo")
        st.plotly_chart(fig, width="stretch")

# ===== TAB 2: PARADAS Y COSTOS =====
with tab_paradas:
    st.subheader("⏱️ Tiempos de parada y 💰 costos")

    solo_ejecutados = st.checkbox(
        "Calcular solo con órdenes realmente ejecutadas (recomendado)", value=True,
        help="Excluye Vencidas y Programadas, donde 'Fecha real de inicio' no refleja una ejecución real.",
    )
    base = df_f[df_f["Ejecutado"]] if solo_ejecutados else df_f

    tiene_costo = (base["Costo"].fillna(0) > 0).sum()
    st.caption(
        f"De {len(base):,} órdenes en esta vista, solo **{tiene_costo:,}** tienen un costo mayor a 0 "
        "registrado — la mayoría de las órdenes no traen costo capturado en el sistema."
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Promedio parada (horas)", f"{base['Tiempo de parada en horas'].mean():.1f}"
              if base["Tiempo de parada en horas"].notna().any() else "N/D")
    c2.metric("Promedio parada (días)", f"{base['Tiempo de parada en días'].mean():.1f}"
              if base["Tiempo de parada en días"].notna().any() else "N/D")
    c3.metric("Costo total registrado", f"${base['Costo'].sum():,.2f}")
    c4.metric("Costo promedio (solo con costo > 0)",
              f"${base.loc[base['Costo'] > 0, 'Costo'].mean():,.2f}" if tiene_costo else "N/D")

    col1, col2 = st.columns(2)
    with col1:
        datos_horas = base[base["Tiempo de parada en horas"] > 0]
        if not datos_horas.empty:
            fig = px.histogram(datos_horas, x="Tiempo de parada en horas", nbins=30,
                                title="Distribución del tiempo de parada (horas, > 0)")
            st.plotly_chart(fig, width="stretch")
        else:
            st.info("No hay tiempos de parada mayores a 0 con los filtros actuales.")
    with col2:
        prom = base.groupby("Tipo de Mantenimiento")["Tiempo de parada en horas"].mean().reset_index()
        prom = prom.dropna().sort_values("Tiempo de parada en horas", ascending=False)
        if not prom.empty:
            fig = px.bar(prom, x="Tiempo de parada en horas", y="Tipo de Mantenimiento", orientation="h",
                         title="Promedio de horas de parada por Tipo de Mantenimiento")
            st.plotly_chart(fig, width="stretch")

    st.subheader("Top 10 equipos con más tiempo de parada acumulado (horas)")
    top_parada = (
        base.groupby("Equipo")["Tiempo de parada en horas"].sum()
        .sort_values(ascending=False).head(10).reset_index()
    )
    if not top_parada.empty and top_parada["Tiempo de parada en horas"].sum() > 0:
        fig = px.bar(top_parada, x="Tiempo de parada en horas", y="Equipo", orientation="h", text="Tiempo de parada en horas")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")
    else:
        st.info("No hay suficientes datos de tiempo de parada para este ranking.")

    st.divider()
    
    st.subheader("📅 Distribución de Tiempos por Etapas del Mantenimiento")
    st.caption("Frecuencia de órdenes agrupadas por rangos de días, junto a su promedio global.")

    datos_duracion = base.dropna(subset=["Duración real (días)", "Fecha programada de inicio"]).copy()

    if datos_duracion.empty:
        st.info("No hay suficientes datos válidos de fechas para esta comparación con los filtros actuales.")
    else:
        def clasificar_rangos_dias(dias):
            if pd.isna(dias) or dias < 0:
                return "Sin dato"
            elif dias == 0:
                return "Mismo día (0d)"
            elif dias <= 3:
                return "1 a 3 días"
            elif dias <= 7:
                return "4 a 7 días"
            elif dias <= 15:
                return "8 a 15 días"
            else:
                return "Más de 15 días"

        orden_rangos = ["Mismo día (0d)", "1 a 3 días", "4 a 7 días", "8 a 15 días", "Más de 15 días", "Sin dato"]
        datos_duracion["Rango Duración"] = datos_duracion["Duración real (días)"].apply(clasificar_rangos_dias)

        prom_duracion_dias = datos_duracion["Duración real (días)"].mean()
        prom_duracion_str = f"{prom_duracion_dias:.1f}" if pd.notna(prom_duracion_dias) else "N/A"

        m1, m2 = st.columns([1, 2])
        with m1:
            st.metric("Promedio Real de Ejecución", f"{prom_duracion_str} días")
            st.caption("Días transcurridos promedio desde la fecha real de inicio hasta el fin de la orden.")
            
        with m2:
            distrib_dias = datos_duracion["Rango Duración"].value_counts().reindex(orden_rangos).dropna().reset_index()
            distrib_dias.columns = ["Rango", "Órdenes"]
            
            fig_dist = px.bar(
                distrib_dias, x="Rango", y="Órdenes", text="Órdenes",
                title=f"Distribución de Órdenes por Días de Ejecución (Promedio: {prom_duracion_str} días)",
                color="Rango"
            )
            fig_dist.update_traces(textposition="outside")
            fig_dist.update_layout(showlegend=False, margin=dict(t=40))
            st.plotly_chart(fig_dist, width="stretch")

        datos_duracion["Mes_periodo"] = datos_duracion["Fecha programada de inicio"].dt.to_period("M")
        tendencia_duracion = (
            datos_duracion.groupby("Mes_periodo")
            .agg(**{"Duración real promedio (días)": ("Duración real (días)", "mean"),
                     "Órdenes": ("Duración real (días)", "count")})
            .reset_index()
        )
        tendencia_duracion["Mes"] = tendencia_duracion["Mes_periodo"].astype(str)
        tendencia_duracion = tendencia_duracion.sort_values("Mes_periodo")

        fig = px.line(
            tendencia_duracion, x="Mes", y="Duración real promedio (días)", markers=True,
            hover_data=["Órdenes"],
            title="Promedio de días de ejecución por mes programado",
        )
        st.plotly_chart(fig, width="stretch")

        # COMPARATIVA EN BARRAS
        stats_duracion = (
            datos_duracion.groupby("Tipo de Mantenimiento")["Duración real (días)"]
            .agg(Promedio="mean", Mediana="median", Cantidad="count")
            .reset_index()
        )
        
        stats_duracion_largo = stats_duracion.melt(
            id_vars=["Tipo de Mantenimiento", "Cantidad"],
            value_vars=["Promedio", "Mediana"],
            var_name="Métrica",
            value_name="Días"
        )

        fig_bar_duracion = px.bar(
            stats_duracion_largo,
            x="Tipo de Mantenimiento",
            y="Días",
            color="Métrica",
            barmode="group",
            hover_data=["Cantidad"],
            title="Comparativa de Duración Real: Promedio vs. Mediana (en Días)",
            text_auto=".1f"
        )
        fig_bar_duracion.update_layout(
            xaxis_tickangle=-45,
            xaxis_title=None,
            legend_title_text=None
        )
        st.plotly_chart(fig_bar_duracion, width="stretch")

        casos_extremos = datos_duracion[datos_duracion["Duración real (días)"] > 30]
        if not casos_extremos.empty:
            with st.expander(f"⚠️ {len(casos_extremos)} órdenes con duración inusualmente alta (más de 30 días)"):
                cols_extremos = [c for c in ["Código", "Equipo", "Tipo de Mantenimiento",
                                             "Fecha programada de inicio", "Duración real (días)"]
                                  if c in casos_extremos.columns]
                st.dataframe(
                    casos_extremos[cols_extremos].sort_values("Duración real (días)", ascending=False),
                    width="stretch",
                )

        comparacion = (
            datos_duracion.dropna(subset=["Duración programada (días)"])
            .groupby("Tipo de Mantenimiento")[["Duración programada (días)", "Duración real (días)"]]
            .mean().reset_index()
        )
        if not comparacion.empty:
            comparacion_largo = comparacion.melt(
                id_vars="Tipo de Mantenimiento", var_name="Métrica", value_name="Días promedio"
            )
            fig = px.bar(
                comparacion_largo, x="Tipo de Mantenimiento", y="Días promedio", color="Métrica",
                barmode="group", title="Duración programada vs. duración real (promedio en días, por tipo)",
            )
            fig.update_layout(xaxis_tickangle=-45)
            st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("🅰️ Tiempo real de paro vs. tiempo teórico de paro")
    st.caption(
        "'Real' es el tiempo de parada registrado. 'Teórico' es la duración planeada según "
        "fechas programadas de inicio y fin (en horas)."
    )

    datos_paro = base.dropna(subset=["Tiempo de parada en horas", "Duración teórica de paro (horas)"])
    if datos_paro.empty:
        st.info("No hay suficientes datos para comparar el paro real contra el teórico.")
    else:
        comp_paro = (
            datos_paro.groupby("Tipo de Mantenimiento")[
                ["Tiempo de parada en horas", "Duración teórica de paro (horas)"]
            ].mean().reset_index()
        )
        comp_paro = comp_paro.rename(columns={
            "Tiempo de parada en horas": "Paro real (horas)",
            "Duración teórica de paro (horas)": "Paro teórico (horas)",
        })
        comp_paro_largo = comp_paro.melt(
            id_vars="Tipo de Mantenimiento", var_name="Métrica", value_name="Horas promedio"
        )
        fig = px.bar(
            comp_paro_largo, x="Tipo de Mantenimiento", y="Horas promedio", color="Métrica",
            barmode="group", title="Paro real vs. paro teórico (promedio en horas, por tipo)",
        )
        fig.update_layout(xaxis_tickangle=-45)
        st.plotly_chart(fig, width="stretch")

    st.divider()
    st.subheader("📆 Cumplimiento del programa: ¿se respetó la fecha planeada?")

    datos_desv = base.dropna(subset=["Desviación inicio (días)"])
    if datos_desv.empty:
        st.info("No hay suficientes datos válidos de fechas para calcular el cumplimiento.")
    else:
        a_tiempo = (datos_desv["Desviación inicio (días)"] <= 0).sum()
        atrasadas = (datos_desv["Desviación inicio (días)"] > 0).sum()

        c1, c2 = st.columns(2)
        c1.metric("Iniciaron a tiempo o antes", f"{a_tiempo:,}", f"{a_tiempo/len(datos_desv)*100:.0f}%")
        c2.metric("Iniciaron con atraso", f"{atrasadas:,}", f"{atrasadas/len(datos_desv)*100:.0f}%")

        fig = px.histogram(
            datos_desv, x="Desviación inicio (días)", nbins=40,
            title="Distribución de la desviación de inicio (días de atraso o adelanto)",
        )
        fig.add_vline(x=0, line_dash="dash", line_color="red",
                       annotation_text="A tiempo", annotation_position="top")
        st.plotly_chart(fig, width="stretch")

        prom_desv_tipo = (
            datos_desv.groupby("Tipo de Mantenimiento")["Desviación inicio (días)"]
            .mean().sort_values(ascending=False).reset_index()
        )
        fig = px.bar(
            prom_desv_tipo, x="Desviación inicio (días)", y="Tipo de Mantenimiento", orientation="h",
            title="Desviación promedio de inicio por Tipo de Mantenimiento (días)",
        )
        fig.add_vline(x=0, line_dash="dash", line_color="red")
        st.plotly_chart(fig, width="stretch")

        st.subheader("Detalle: programado (inicio → fin) vs. real (inicio → fin)")
        cols_detalle = [c for c in [
            "Código", "Equipo", "Tipo de Mantenimiento",
            "Fecha programada de inicio", "Fecha programada de fin",
            "Fecha real de inicio", "Fecha real de fin",
            "Desviación inicio (días)", "Desviación fin (días)",
        ] if c in datos_desv.columns]
        st.dataframe(
            datos_desv[cols_detalle].sort_values("Desviación inicio (días)", ascending=False),
            width="stretch",
        )

    if tiene_costo:
        st.subheader("Órdenes con costo registrado (> 0)")
        cols_costo = [c for c in ["Código", "Equipo", "Tipo de Mantenimiento", "Estado",
                                   "Fecha programada de inicio", "Costo"] if c in base.columns]
        st.dataframe(
            base.loc[base["Costo"] > 0, cols_costo].sort_values("Costo", ascending=False),
            width="stretch",
        )

# ===== TAB 3: POR TIPO DE MANTENIMIENTO =====
with tab_tipo:
    st.subheader("🛠️ Consulta por Tipo de Mantenimiento")

    tipos_disponibles = sorted(df["Tipo de Mantenimiento"].dropna().unique().tolist())
    tipo_sel = st.selectbox("Selecciona un tipo de mantenimiento", tipos_disponibles)

    datos_tipo = df_f[df_f["Tipo de Mantenimiento"] == tipo_sel]
    ejecutadas_tipo = datos_tipo[datos_tipo["Ejecutado"]]

    c1, c2, c3 = st.columns(3)
    c1.metric("Total de órdenes", f"{len(datos_tipo):,}")
    c2.metric("Promedio parada (horas)",
              f"{ejecutadas_tipo['Tiempo de parada en horas'].mean():.1f}"
              if ejecutadas_tipo["Tiempo de parada en horas"].notna().any() else "N/D")
    c3.metric("Costo total registrado", f"${ejecutadas_tipo['Costo'].sum():,.2f}")

    if not datos_tipo.empty:
        col1, col2 = st.columns(2)
        with col1:
            conteo = datos_tipo["Estado"].value_counts().reset_index()
            conteo.columns = ["Estado", "Órdenes"]
            fig = px.bar(conteo, x="Órdenes", y="Estado", orientation="h", title=f"Estados — {tipo_sel}")
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")
        with col2:
            conteo = datos_tipo["Equipo"].value_counts().head(10).reset_index()
            conteo.columns = ["Equipo", "Órdenes"]
            fig = px.bar(conteo, x="Órdenes", y="Equipo", orientation="h", title=f"Top 10 equipos — {tipo_sel}")
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")
    else:
        st.info("No hay órdenes registradas para este tipo con los filtros globales actuales.")

# ===== TAB 4: POR EQUIPO =====
with tab_equipo:
    st.subheader("⚙️ Historial por Equipo")

    # Muestra los 299 equipos sin importar los filtros de la barra lateral
    equipos_todos = sorted(df["Equipo"].dropna().unique().tolist())
    equipo_sel = st.selectbox("Selecciona un equipo", equipos_todos)

    datos_eq = df_f[df_f["Equipo"] == equipo_sel]
    ejecutadas_eq = datos_eq[datos_eq["Ejecutado"]]

    c1, c2, c3 = st.columns(3)
    c1.metric("Total de órdenes (con filtros)", f"{len(datos_eq):,}")
    c2.metric("Promedio parada (horas)",
              f"{ejecutadas_eq['Tiempo de parada en horas'].mean():.1f}"
              if ejecutadas_eq["Tiempo de parada en horas"].notna().any() else "N/D")
    c3.metric("Costo total registrado", f"${ejecutadas_eq['Costo'].sum():,.2f}")

    if not datos_eq.empty:
        conteo = datos_eq["Tipo de Mantenimiento"].value_counts().reset_index()
        conteo.columns = ["Tipo de Mantenimiento", "Órdenes"]
        fig = px.bar(conteo, x="Órdenes", y="Tipo de Mantenimiento", orientation="h",
                     title=f"Tipos de mantenimiento — {equipo_sel}")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

        st.subheader("Historial de órdenes")
        cols_hist = [c for c in ["Código", "Nombre del mantenimiento", "Tipo de Mantenimiento", "Estado",
                                  "Fecha programada de inicio", "Fecha real de inicio",
                                  "Tiempo de parada en horas", "Costo"] if c in datos_eq.columns]
        st.dataframe(
            datos_eq[cols_hist].sort_values("Fecha programada de inicio", ascending=False),
            width="stretch",
        )
    else:
        st.info("No existen órdenes asociadas a este equipo para el rango de filtros seleccionado.")

# ===== TAB 5: FRECUENCIA DE FALLOS =====
with tab_fallos:
    st.subheader("🚨 Frecuencia de fallos por equipo")
    st.caption(
        "Se consideran 'fallas' las órdenes de mantenimiento correctivo y reparaciones "
        "temporales. La frecuencia se calcula con la fecha reportada o programada."
    )

    TIPOS_FALLA = [
        "Mantenimiento Correctivo Electromecanico",
        "Mantenimiento Correctivo Operativo",
        "Mantenimiento Correctivo Suministro",
        "Reparación Temporal",
    ]
    tipos_falla_presentes = [t for t in TIPOS_FALLA if t in df_f["Tipo de Mantenimiento"].unique()]

    fallos = df_f[df_f["Tipo de Mantenimiento"].isin(tipos_falla_presentes)].copy()

    if fallos.empty:
        st.info("No hay órdenes de tipo correctivo/reparación con los filtros actuales.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Total de fallas reportadas", f"{len(fallos):,}")
        c2.metric("Equipos distintos con fallas", f"{fallos['Equipo'].nunique():,}")
        c3.metric("Promedio de fallas por equipo", f"{len(fallos)/fallos['Equipo'].nunique():.1f}")

        st.subheader("Equipos con más fallas reportadas")
        top_fallas_equipo = fallos["Equipo"].value_counts().head(10).reset_index()
        top_fallas_equipo.columns = ["Equipo", "Fallas"]
        fig = px.bar(top_fallas_equipo, x="Fallas", y="Equipo", orientation="h", text="Fallas",
                     title="Top 10 equipos con más fallas registradas")
        fig.update_yaxes(categoryorder="total ascending")
        st.plotly_chart(fig, width="stretch")

        def dias_entre_fallas(grupo):
            fechas = grupo["Fecha programada de inicio"].dropna().sort_values()
            if len(fechas) < 2:
                return pd.Series({"promedio": pd.NA, "maximo": pd.NA, "minimo": pd.NA})
            diffs = fechas.diff().dropna().dt.days
            return pd.Series({"promedio": diffs.mean(), "maximo": diffs.max(), "minimo": diffs.min()})

        conteo_por_equipo = fallos["Equipo"].value_counts()
        equipos_recurrentes = conteo_por_equipo[conteo_por_equipo >= 3].index

        frecuencia = (
            fallos[fallos["Equipo"].isin(equipos_recurrentes)]
            .groupby("Equipo").apply(dias_entre_fallas)
            .dropna().sort_values("promedio")
        )

        if frecuencia.empty:
            st.info("No hay suficientes equipos con 3 o más fallas para calcular una frecuencia confiable.")
        else:
            st.subheader("¿Cada cuánto falla cada equipo? (equipos con 3+ fallas)")

            tabla_frecuencia = frecuencia.reset_index()
            tabla_frecuencia.columns = ["Equipo", "Días promedio entre fallas",
                                         "Máximo de días entre fallas", "Mínimo de días entre fallas"]
            tabla_frecuencia["Total de fallas"] = tabla_frecuencia["Equipo"].map(conteo_por_equipo)
            tabla_frecuencia["Días promedio entre fallas"] = tabla_frecuencia["Días promedio entre fallas"].round(1)

            fig = px.bar(
                tabla_frecuencia.head(10), x="Días promedio entre fallas", y="Equipo", orientation="h",
                text="Días promedio entre fallas",
                title="Top 10 equipos que fallan con más frecuencia (menos días entre fallas)",
            )
            fig.update_yaxes(categoryorder="total ascending")
            st.plotly_chart(fig, width="stretch")

            st.dataframe(tabla_frecuencia, width="stretch")

    # -------------------------------------------------------------
    # SECCIÓN DETALLADA DE BÚSQUEDA POR EQUIPO (Sub-pestañas)
    # -------------------------------------------------------------
    st.divider()
    st.subheader("🔍 Consultar Historial Individual por Equipo")

    subtab_corr, subtab_prev = st.tabs([
        "🚨 Mantenimiento Correctivo y Fallas", 
        "📅 Mantenimiento Preventivo y Control"
    ])

    # 1. Búsqueda de Correctivos
    with subtab_corr:
        df_corr_global = df[df["Tipo de Mantenimiento"].isin(TIPOS_FALLA)].copy()
        df_corr_filtrado = df_f[df_f["Tipo de Mantenimiento"].isin(TIPOS_FALLA)].copy()

        equipos_corr_todos = sorted(df_corr_global["Equipo"].dropna().unique().tolist())
        equipo_corr_sel = st.selectbox(
            "Selecciona un equipo para analizar sus fallas registradas:",
            equipos_corr_todos,
            key="sel_corr_eq"
        )

        datos_corr_eq = df_corr_filtrado[df_corr_filtrado["Equipo"] == equipo_corr_sel]
        ejecutadas_corr_eq = datos_corr_eq[datos_corr_eq["Ejecutado"]]

        fechas_corr = datos_corr_eq["Fecha programada de inicio"].dropna().sort_values()
        if len(fechas_corr) >= 2:
            dias_entre = fechas_corr.diff().dropna().dt.days.mean()
            dias_str = f"{dias_entre:.1f} días"
        else:
            dias_str = "Insuficientes datos (<2 fallas)"

        q1, q2, q3, q4 = st.columns(4)
        q1.metric("Cantidad de Fallas", f"{len(datos_corr_eq):,}")
        q2.metric("Horas Paro por Fallas", f"{ejecutadas_corr_eq['Tiempo de parada en horas'].sum():,.1f} hrs")
        q3.metric("Costo Acumulado", f"${ejecutadas_corr_eq['Costo'].sum():,.2f}")
        q4.metric("Días Promedio entre Fallas", dias_str)

        if not datos_corr_eq.empty:
            col_c1, col_c2 = st.columns([1, 1])
            with col_c1:
                conteo_corr_tipo = datos_corr_eq["Tipo de Mantenimiento"].value_counts().reset_index()
                conteo_corr_tipo.columns = ["Tipo de Correctivo", "Cantidad"]
                fig_pie_corr = px.pie(
                    conteo_corr_tipo, names="Tipo de Correctivo", values="Cantidad", hole=0.4,
                    title=f"Tipos de fallas en: {equipo_corr_sel}"
                )
                st.plotly_chart(fig_pie_corr, width="stretch")

            with col_c2:
                st.markdown(f"**Detalle de Fallas de {equipo_corr_sel}**")
                cols_corr_eq = [c for c in ["Código", "Nombre del mantenimiento", "Tipo de Mantenimiento", "Estado",
                                            "Fecha programada de inicio", "Tiempo de parada en horas", "Costo"]
                                if c in datos_corr_eq.columns]
                st.dataframe(
                    datos_corr_eq[cols_corr_eq].sort_values("Fecha programada de inicio", ascending=False),
                    width="stretch",
                    height=250
                )
        else:
            st.info(f"ℹ️ El equipo **{equipo_corr_sel}** no registra fallas correctivas en el rango de filtros seleccionado.")

    # 2. Búsqueda de Preventivos (Aquí aparecen los HTST)
    with subtab_prev:
        TIPOS_PREVENTIVOS = [
            "Mantenimiento Preventivo Planificado",
            "Verificación",
            "Mantenimiento Preventivo Paleativo",
            "Calibración",
            "Mantenimiento Instalación",
        ]

        df_prev_global = df[df["Tipo de Mantenimiento"].isin(TIPOS_PREVENTIVOS)].copy()
        df_prev_filtrado = df_f[df_f["Tipo de Mantenimiento"].isin(TIPOS_PREVENTIVOS)].copy()

        equipos_prev_todos = sorted(df_prev_global["Equipo"].dropna().unique().tolist())
        equipo_prev_sel = st.selectbox(
            "Selecciona un equipo para analizar sus preventivos/verificaciones:",
            equipos_prev_todos,
            key="sel_prev_eq"
        )

        datos_prev_eq = df_prev_filtrado[df_prev_filtrado["Equipo"] == equipo_prev_sel]
        ejecutadas_prev_eq = datos_prev_eq[datos_prev_eq["Ejecutado"]]

        p1, p2, p3 = st.columns(3)
        p1.metric("Órdenes Programadas", f"{len(datos_prev_eq):,}")
        p2.metric("Horas Paro Planificadas/Reales", f"{ejecutadas_prev_eq['Tiempo de parada en horas'].sum():,.1f} hrs")
        p3.metric("Costo de Mantenimiento Prev.", f"${ejecutadas_prev_eq['Costo'].sum():,.2f}")

        if not datos_prev_eq.empty:
            col_p1, col_p2 = st.columns([1, 1])
            with col_p1:
                conteo_prev_tipo = datos_prev_eq["Tipo de Mantenimiento"].value_counts().reset_index()
                conteo_prev_tipo.columns = ["Tipo de Mantenimiento", "Cantidad"]
                fig_pie_prev = px.pie(
                    conteo_prev_tipo, names="Tipo de Mantenimiento", values="Cantidad", hole=0.4,
                    title=f"Mantenimiento preventivo en: {equipo_prev_sel}"
                )
                st.plotly_chart(fig_pie_prev, width="stretch")

            with col_p2:
                st.markdown(f"**Historial de Preventivos de {equipo_prev_sel}**")
                cols_prev_eq = [c for c in ["Código", "Nombre del mantenimiento", "Tipo de Mantenimiento", "Estado",
                                            "Fecha programada de inicio", "Fecha real de inicio", "Costo"]
                                if c in datos_prev_eq.columns]
                st.dataframe(
                    datos_prev_eq[cols_prev_eq].sort_values("Fecha programada de inicio", ascending=False),
                    width="stretch",
                    height=250
                )
        else:
            st.info(f"ℹ️ El equipo **{equipo_prev_sel}** no registra órdenes preventivas en el rango seleccionado.")

# ===== TAB 6: DATOS =====
with tab_datos:
    st.subheader("Datos filtrados (a nivel de orden)")
    st.dataframe(df_f, width="stretch")
    st.download_button(
        "⬇️ Descargar datos filtrados (CSV)",
        df_f.to_csv(index=False).encode("utf-8-sig"),
        file_name="mantenimiento_filtrado.csv",
        mime="text/csv",
    )