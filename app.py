# ==============================================================================
# DASHBOARD DE PAROS MECÁNICOS – ÁREA DE CONFECCIÓN
# Dirección de Mantenimiento / Área de Confiabilidad
# ==============================================================================
#
# LIBRERÍAS NECESARIAS:
#   pip install streamlit pandas plotly openpyxl
#
# EJECUCIÓN LOCAL:
#   streamlit run app.py
#
# DESPLIEGUE EN STREAMLIT COMMUNITY CLOUD:
#   1. Subir este archivo + requirements.txt a un repositorio de GitHub.
#   2. Ir a https://share.streamlit.io y conectar tu cuenta de GitHub.
#   3. Seleccionar el repositorio, la rama (main) y el archivo (app.py).
#   4. Hacer clic en "Deploy". En unos minutos tendrás un link público.
#   5. Cualquier usuario con el link puede acceder desde un navegador.
#
# ==============================================================================

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import numpy as np

# ==============================================================================
# CONFIGURACIÓN DE LA PÁGINA
# ==============================================================================
st.set_page_config(
    page_title="Paros Mecánicos – Confección",
    page_icon="⚙️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# ESTILOS CSS – Ejecutivo, formal, colores sobrios
# ==============================================================================
st.markdown("""
<style>
    .stApp { background-color: #f8f9fa; }
    .kpi-card {
        background: linear-gradient(135deg, #1a365d 0%, #2d4a7a 100%);
        border-radius: 12px; padding: 18px; text-align: center;
        color: white; box-shadow: 0 4px 12px rgba(0,0,0,0.15); margin-bottom: 8px;
    }
    .kpi-card h2 { font-size: 1.9rem; margin: 0; font-weight: 700; color: #fff; }
    .kpi-card p { font-size: 0.82rem; margin: 5px 0 0; opacity: 0.85; color: #d0d8e8; }
    .kpi-card-alt {
        background: linear-gradient(135deg, #2d4a7a 0%, #4a6fa5 100%);
        border-radius: 12px; padding: 18px; text-align: center;
        color: white; box-shadow: 0 4px 12px rgba(0,0,0,0.12); margin-bottom: 8px;
    }
    .kpi-card-alt h2 { font-size: 1.9rem; margin: 0; font-weight: 700; color: #fff; }
    .kpi-card-alt p { font-size: 0.82rem; margin: 5px 0 0; opacity: 0.85; color: #d0d8e8; }
    .main-header {
        background: linear-gradient(135deg, #0d1b2a 0%, #1b2838 100%);
        border-radius: 12px; padding: 28px; margin-bottom: 22px;
        color: white; text-align: center; box-shadow: 0 6px 20px rgba(0,0,0,0.2);
    }
    .main-header h1 { font-size: 1.7rem; margin: 0; color: #fff; font-weight: 700; }
    .main-header h3 { font-size: 0.95rem; margin: 8px 0 0; color: #8fa8c8; font-weight: 400; }
    .main-header p { font-size: 0.78rem; margin: 12px 0 0; color: #6b8ab0; }
    .section-header { border-left: 4px solid #1a365d; padding-left: 15px; margin: 28px 0 12px; }
    .section-header h2 { color: #1a365d; font-size: 1.25rem; margin: 0; }
    section[data-testid="stSidebar"] { background-color: #f0f2f6; }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# RUTA DEL ARCHIVO EXCEL
# ==============================================================================
# Busca data.xlsx en el mismo directorio de app.py (funciona local y en Cloud).
# Si no lo encuentra, intenta la ruta local completa como fallback.
import os

_DIR = os.path.dirname(os.path.abspath(__file__))
_CANDIDATES = [
    os.path.join(_DIR, "data.xlsx"),
    r"C:\Users\davidan\OneDrive - PERMODA LTDA\Documents\Claude\Ejemplos capacitacion\Consulta Paros Mecanicos Confeccion.xlsx",
]
LOCAL_EXCEL = next((p for p in _CANDIDATES if os.path.isfile(p)), None)
ARCHIVO_LOCAL_EXISTE = LOCAL_EXCEL is not None

# ==============================================================================
# CONFIGURACIÓN DE COLUMNAS – Ajustar si el Excel tiene nombres distintos
# ==============================================================================
COL = {
    "hoja": "Registro Base",
    "hora_paro": "Hora Paro",
    "hora_inicio": "Hora Inicio",
    "hora_fin": "Hora Fin",
    "fecha": "Fecha",
    "fecha_real": "Fecha Real",
    "t_paro": "T. Paro",           # Duración en MINUTOS
    "maquina": "Maquina",           # Nombre máquina
    "activo_fijo": "Activo Fijo",
    "familia": "Familia",           # Familia/tipo de máquina
    "ubicacion": "Ubicacion",       # Área principal
    "seccion": "Seccion",
    "ubi_app": "Ubi APP",
    "planta": "Planta1",
    "averia": "Averia",             # Categoría de avería
    "razon_paro": "Razon Paro",
    "tipo_paro": "Tipo de Paro",
    "estado": "Estado Paro",
    "turno": "Turno A",
    "personas": "Personas Afectadas",
    "tecnico": "Nombre Tecnico Que Cierra",
    "supervisor": "Supervisor que Abre",
    "descripcion": "Descripcion Sintoma",
    "presintoma": "PreSintoma",
    "semana": "Semana",
}

# Paleta de colores corporativa
COLORES_SEQ = ["#1a365d", "#2d4a7a", "#4a6fa5", "#6b8ab0",
               "#8fa8c8", "#a3b8d0", "#b8c8d8", "#ccd6e0", "#dde3ea", "#eef1f5"]

PLOTLY_BASE = dict(
    font=dict(family="Segoe UI, Arial, sans-serif", color="#1a365d"),
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
    margin=dict(l=40, r=20, t=50, b=40),
)


# ==============================================================================
# FUNCIONES DE CARGA Y PREPARACIÓN
# ==============================================================================
def _serial_a_datetime(serie, solo_fecha=False):
    """Convierte seriales de Excel a datetime."""
    if serie is None or serie.empty:
        return serie
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie
    num = pd.to_numeric(serie, errors="coerce")
    base = pd.Timestamp("1899-12-30")
    return base + pd.to_timedelta(num, unit="D")


@st.cache_data(ttl=300, show_spinner="Cargando y procesando datos...")
def cargar_datos(archivo, hoja=None):
    """Carga Excel desde file_uploader o URL y devuelve (df, hojas)."""
    hoja = hoja or COL["hoja"]
    try:
        xls = pd.ExcelFile(archivo, engine="openpyxl")
        hojas = xls.sheet_names
        df = pd.read_excel(xls, sheet_name=hoja)
    except Exception as e:
        st.error(f"Error al leer el Excel: {e}")
        return None, []

    if df.empty:
        return None, hojas

    # --- Convertir fechas seriales ---
    for c in [COL["hora_paro"], COL["hora_inicio"], COL["hora_fin"]]:
        if c in df.columns:
            df[c] = _serial_a_datetime(df[c])
    for c in [COL["fecha"], COL["fecha_real"]]:
        if c in df.columns:
            df[c] = _serial_a_datetime(df[c], solo_fecha=True)

    # --- Datetime principal ---
    if COL["hora_paro"] in df.columns:
        df["_dt"] = df[COL["hora_paro"]]
    elif COL["fecha"] in df.columns:
        df["_dt"] = df[COL["fecha"]]

    # --- Duración ---
    if COL["t_paro"] in df.columns:
        df["_min"] = pd.to_numeric(df[COL["t_paro"]], errors="coerce")
        df["_outlier"] = (df["_min"] < 0) | (df["_min"] > 10_000)
        df["_hrs"] = df["_min"] / 60.0
    else:
        df["_min"] = 0; df["_hrs"] = 0; df["_outlier"] = False

    # --- Componentes de tiempo ---
    if "_dt" in df.columns and pd.api.types.is_datetime64_any_dtype(df["_dt"]):
        df["_hora"] = df["_dt"].dt.hour
        df["_dow"] = df["_dt"].dt.dayofweek
        df["_mes"] = df["_dt"].dt.to_period("M").astype(str)
        df["_fecha"] = df["_dt"].dt.date

    return df, hojas


# ==============================================================================
# FUNCIONES DE ANÁLISIS
# ==============================================================================
def equipos_criticos(df, top_n=10):
    c = COL["maquina"]
    if c not in df.columns:
        return pd.DataFrame(), pd.DataFrame()
    g = df.groupby(c, dropna=False).agg(
        horas=("_hrs", "sum"), paros=("_hrs", "count"), mttr=("_min", "mean"),
    ).reset_index()
    total = g["horas"].sum()
    g["pct"] = (g["horas"] / total * 100) if total > 0 else 0
    g = g.sort_values("horas", ascending=False).reset_index(drop=True)
    g.index += 1
    return g.head(top_n), g


def tendencia_mensual(df):
    if "_mes" not in df.columns:
        return pd.DataFrame()
    t = df.groupby("_mes").agg(
        horas=("_hrs", "sum"), paros=("_hrs", "count"), mttr=("_min", "mean"),
    ).reset_index().sort_values("_mes")
    return t


def paros_por_hora(df):
    if "_hora" not in df.columns:
        return pd.DataFrame()
    return df.groupby("_hora").agg(
        paros=("_hrs", "count"), horas=("_hrs", "sum"),
    ).reset_index().sort_values("_hora")


def heatmap_hora_dia(df):
    if "_hora" not in df.columns or "_dow" not in df.columns:
        return pd.DataFrame()
    h = df.groupby(["_dow", "_hora"]).size().reset_index(name="paros")
    p = h.pivot_table(index="_dow", columns="_hora", values="paros", fill_value=0)
    dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
    p.index = [dias[i] if i < len(dias) else str(i) for i in p.index]
    return p


def kpis_globales(df):
    total_hrs = df["_hrs"].sum()
    total_paros = len(df)
    mttr = df["_min"].mean() if total_paros > 0 else 0
    c = COL["maquina"]
    if c in df.columns:
        by_eq = df.groupby(c)["_hrs"].sum().sort_values(ascending=False)
        hrs_top3 = by_eq.head(3).sum()
        hrs_top10 = by_eq.head(10).sum()
        pct10 = (hrs_top10 / total_hrs * 100) if total_hrs > 0 else 0
    else:
        hrs_top3 = pct10 = 0
    # MTBF aproximado
    if "_dt" in df.columns and total_paros > 0:
        rango = (df["_dt"].max() - df["_dt"].min()).days * 24
        mtbf = (rango - total_hrs) / total_paros if rango > 0 else 0
    else:
        mtbf = 0
    return dict(hrs=total_hrs, paros=total_paros, mttr=mttr,
                hrs_top3=hrs_top3, pct10=pct10, mtbf=mtbf)


def por_averia(df):
    c = COL["averia"]
    if c not in df.columns:
        return pd.DataFrame()
    return df.groupby(c).agg(
        horas=("_hrs", "sum"), paros=("_hrs", "count"),
    ).reset_index().sort_values("horas", ascending=False)


def por_planta(df):
    c = COL["planta"]
    if c not in df.columns:
        return pd.DataFrame()
    return df.groupby(c).agg(
        horas=("_hrs", "sum"), paros=("_hrs", "count"),
    ).reset_index().sort_values("horas", ascending=False)


# ==============================================================================
# FUNCIONES DE GRÁFICOS
# ==============================================================================
def fig_top_equipos(df_top, n=10):
    d = df_top.head(n).sort_values("horas", ascending=True)
    fig = go.Figure(go.Bar(
        y=d[COL["maquina"]], x=d["horas"], orientation="h",
        marker=dict(color=d["horas"], colorscale=[[0, "#8fa8c8"], [1, "#1a365d"]]),
        text=d["horas"].apply(lambda x: f"{x:,.1f} hrs"), textposition="outside",
        hovertemplate="<b>%{y}</b><br>Horas: %{x:,.1f}<extra></extra>",
    ))
    fig.update_layout(title=f"TOP {n} Equipos Más Críticos (Horas de Paro)",
                      xaxis_title="Horas acumuladas", yaxis_title="",
                      height=max(400, n * 45), **PLOTLY_BASE)
    fig.update_xaxes(showgrid=True, gridcolor="#e8e8e8")
    fig.update_yaxes(showgrid=False)
    return fig


def fig_tendencia(t):
    fig = go.Figure()
    fig.add_trace(go.Bar(x=t["_mes"], y=t["horas"], name="Horas paro",
                         marker_color="#1a365d", opacity=0.7))
    fig.add_trace(go.Scatter(x=t["_mes"], y=t["paros"], name="# Paros",
                             mode="lines+markers", line=dict(color="#e63946", width=2.5),
                             marker=dict(size=8), yaxis="y2"))
    fig.update_layout(
        title="Tendencia Mensual de Paros Mecánicos", xaxis_title="Mes",
        yaxis=dict(title="Horas paro", showgrid=True, gridcolor="#e8e8e8"),
        yaxis2=dict(title="# Paros", side="right", overlaying="y", showgrid=False),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420, **PLOTLY_BASE)
    return fig


def fig_horas_dia(ph):
    fig = go.Figure(go.Bar(x=ph["_hora"], y=ph["paros"], marker_color="#2d4a7a"))
    fig.update_layout(title="Distribución de Paros por Hora del Día",
                      xaxis_title="Hora (0–23)", yaxis_title="# Paros",
                      height=380, xaxis=dict(dtick=1), **PLOTLY_BASE)
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(showgrid=True, gridcolor="#e8e8e8")
    return fig


def fig_heatmap(hm):
    fig = go.Figure(go.Heatmap(
        z=hm.values, x=[f"{h}:00" for h in hm.columns], y=hm.index,
        colorscale=[[0, "#f0f2f6"], [0.5, "#4a6fa5"], [1, "#0d1b2a"]],
        hovertemplate="<b>%{y}, %{x}</b><br>Paros: %{z}<extra></extra>",
    ))
    fig.update_layout(title="Mapa de Calor: Paros por Hora y Día",
                      xaxis_title="Hora", yaxis_title="", height=350, **PLOTLY_BASE)
    return fig


def fig_pareto_averia(av):
    av = av.copy()
    total = av["horas"].sum()
    av["pct"] = av["horas"] / total * 100 if total > 0 else 0
    av["pct_acum"] = av["pct"].cumsum()
    fig = go.Figure()
    fig.add_trace(go.Bar(x=av[COL["averia"]], y=av["horas"], name="Horas paro",
                         marker_color="#1a365d"))
    fig.add_trace(go.Scatter(x=av[COL["averia"]], y=av["pct_acum"], name="% Acumulado",
                             mode="lines+markers", line=dict(color="#e63946", width=2),
                             yaxis="y2"))
    fig.update_layout(
        title="Pareto por Tipo de Avería", xaxis_title="Avería",
        yaxis=dict(title="Horas paro", showgrid=True, gridcolor="#e8e8e8"),
        yaxis2=dict(title="% Acumulado", side="right", overlaying="y",
                    range=[0, 105], showgrid=False),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=420, **PLOTLY_BASE)
    return fig


# ==============================================================================
# DASHBOARD PRINCIPAL
# ==============================================================================
def main():
    # ---- SIDEBAR: fuente de datos ----
    with st.sidebar:
        if ARCHIVO_LOCAL_EXISTE:
            # Carga automática desde ruta local
            st.markdown("### ⚙️ Fuente de datos")
            st.success("Archivo local detectado", icon="✅")
            st.caption(os.path.basename(LOCAL_EXCEL))
            archivo = LOCAL_EXCEL
        else:
            # Fallback: file uploader (para Streamlit Cloud u otros equipos)
            st.markdown("### ⚙️ Fuente de datos")
            archivo = st.file_uploader("Cargar Excel (.xlsx)", type=["xlsx", "xls"])

        st.divider()
        if st.button("🔄 Actualizar datos", use_container_width=True):
            st.cache_data.clear()
            st.rerun()

    # ---- Sin datos: pantalla de bienvenida ----
    if archivo is None:
        st.markdown("""
        <div class="main-header">
            <h1>Análisis de Paros Mecánicos – Área de Confección</h1>
            <h3>Dirección de Mantenimiento / Área de Confiabilidad</h3>
        </div>""", unsafe_allow_html=True)
        st.info("**Sube el archivo Excel** desde la barra lateral para generar el dashboard.")
        return

    # ---- Cargar datos ----
    df, hojas = cargar_datos(archivo)
    if df is None or df.empty:
        st.error("No se pudieron cargar datos. Revisa el archivo.")
        return

    # ---- Filtrar outliers ----
    n_total = len(df)
    df_clean = df[~df["_outlier"]].copy()
    n_outliers = n_total - len(df_clean)

    # ---- SIDEBAR: filtros globales ----
    with st.sidebar:
        st.markdown("### 📊 Filtros")

        if "_fecha" in df_clean.columns:
            fmin, fmax = df_clean["_fecha"].min(), df_clean["_fecha"].max()
            rango = st.date_input("Rango de fechas:", value=(fmin, fmax),
                                  min_value=fmin, max_value=fmax)
        else:
            rango = None

        if COL["planta"] in df_clean.columns:
            plantas = sorted(df_clean[COL["planta"]].dropna().unique())
            sel_planta = st.multiselect("Planta:", plantas, default=plantas)
        else:
            sel_planta = None

        if COL["ubicacion"] in df_clean.columns:
            ubis = sorted(df_clean[COL["ubicacion"]].dropna().unique())
            sel_ubi = st.multiselect("Área / Ubicación:", ubis, default=[])
        else:
            sel_ubi = None

        if COL["maquina"] in df_clean.columns:
            mqs = sorted(df_clean[COL["maquina"]].dropna().unique())
            sel_mq = st.multiselect("Equipo:", mqs, default=[],
                                    help="Vacío = todos")
        else:
            sel_mq = None

        if COL["averia"] in df_clean.columns:
            avs = sorted(df_clean[COL["averia"]].dropna().unique())
            sel_av = st.multiselect("Tipo avería:", avs, default=[])
        else:
            sel_av = None

        st.divider()
        st.caption(f"Registros: **{n_total:,}** | Outliers filtrados: {n_outliers:,}")
        st.caption(f"Hojas: {', '.join(hojas)}")

    # ---- Aplicar filtros ----
    dff = df_clean.copy()
    if rango and len(rango) == 2 and "_fecha" in dff.columns:
        dff = dff[(dff["_fecha"] >= rango[0]) & (dff["_fecha"] <= rango[1])]
    if sel_planta:
        dff = dff[dff[COL["planta"]].isin(sel_planta)]
    if sel_ubi:
        dff = dff[dff[COL["ubicacion"]].isin(sel_ubi)]
    if sel_mq:
        dff = dff[dff[COL["maquina"]].isin(sel_mq)]
    if sel_av:
        dff = dff[dff[COL["averia"]].isin(sel_av)]

    if dff.empty:
        st.warning("Sin datos para los filtros seleccionados.")
        return

    # ---- Cálculos ----
    k = kpis_globales(dff)
    top, todos = equipos_criticos(dff)
    tend = tendencia_mensual(dff)
    ph = paros_por_hora(dff)
    hm = heatmap_hora_dia(dff)
    av = por_averia(dff)
    pl = por_planta(dff)

    # ==== ENCABEZADO ====
    f1 = dff["_fecha"].min().strftime("%d/%m/%Y") if "_fecha" in dff.columns else "N/D"
    f2 = dff["_fecha"].max().strftime("%d/%m/%Y") if "_fecha" in dff.columns else "N/D"
    st.markdown(f"""
    <div class="main-header">
        <h1>Análisis de Paros Mecánicos – Área de Confección</h1>
        <h3>Dirección de Mantenimiento / Área de Confiabilidad</h3>
        <p>Período: {f1} – {f2} &nbsp;|&nbsp; Registros: {len(dff):,} &nbsp;|&nbsp; Actualización: {f2}</p>
    </div>""", unsafe_allow_html=True)

    # ==== KPI CARDS ====
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    cards = [
        (c1, "kpi-card", f"{k['hrs']:,.1f}", "Horas totales de paro"),
        (c2, "kpi-card-alt", f"{k['paros']:,}", "Número total de paros"),
        (c3, "kpi-card", f"{k['mttr']:,.1f}", "MTTR (min promedio)"),
        (c4, "kpi-card-alt", f"{k['hrs_top3']:,.1f}", "Horas TOP 3 equipos"),
        (c5, "kpi-card", f"{k['pct10']:,.1f}%", "% Horas TOP 10"),
        (c6, "kpi-card-alt", f"{k['mtbf']:,.1f}", "MTBF aprox. (hrs)"),
    ]
    for col_c, cls, val, label in cards:
        with col_c:
            st.markdown(f'<div class="{cls}"><h2>{val}</h2><p>{label}</p></div>',
                        unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # ==== EQUIPOS CRÍTICOS ====
    st.markdown('<div class="section-header"><h2>Equipos Más Críticos</h2></div>',
                unsafe_allow_html=True)
    left, right = st.columns([1, 1.5])
    with left:
        if not top.empty:
            t_show = top.rename(columns={
                COL["maquina"]: "Equipo", "horas": "Horas paro",
                "paros": "# Paros", "pct": "% Total", "mttr": "MTTR (min)"})
            st.dataframe(
                t_show[["Equipo", "Horas paro", "# Paros", "% Total", "MTTR (min)"]].style.format(
                    {"Horas paro": "{:,.1f}", "% Total": "{:,.2f}%", "MTTR (min)": "{:,.1f}"}),
                use_container_width=True, height=420)
    with right:
        if not top.empty:
            st.plotly_chart(fig_top_equipos(top), use_container_width=True)

    # ==== TENDENCIA MENSUAL ====
    st.markdown('<div class="section-header"><h2>Tendencia Mensual</h2></div>',
                unsafe_allow_html=True)
    if not tend.empty:
        st.plotly_chart(fig_tendencia(tend), use_container_width=True)
        with st.expander("Ver datos mensuales"):
            st.dataframe(tend.rename(columns={"_mes": "Mes", "horas": "Horas paro",
                         "paros": "# Paros", "mttr": "MTTR (min)"}).style.format(
                         {"Horas paro": "{:,.1f}", "MTTR (min)": "{:,.1f}"}),
                         use_container_width=True)

    # ==== DISTRIBUCIÓN HORARIA ====
    st.markdown('<div class="section-header"><h2>Distribución Horaria</h2></div>',
                unsafe_allow_html=True)
    h1, h2 = st.columns(2)
    with h1:
        if not ph.empty:
            st.plotly_chart(fig_horas_dia(ph), use_container_width=True)
            pico = ph.loc[ph["paros"].idxmax()]
            st.caption(f"Hora pico: **{int(pico['_hora']):02d}:00** con **{int(pico['paros']):,}** paros.")
    with h2:
        if not hm.empty:
            st.plotly_chart(fig_heatmap(hm), use_container_width=True)

    # ==== PARETO AVERÍAS ====
    st.markdown('<div class="section-header"><h2>Análisis por Tipo de Avería</h2></div>',
                unsafe_allow_html=True)
    a1, a2 = st.columns([1.5, 1])
    with a1:
        if not av.empty:
            st.plotly_chart(fig_pareto_averia(av), use_container_width=True)
    with a2:
        if not av.empty:
            st.dataframe(av.rename(columns={COL["averia"]: "Avería", "horas": "Horas",
                         "paros": "# Paros"}).style.format({"Horas": "{:,.1f}"}),
                         use_container_width=True)

    # ==== POR PLANTA ====
    if not pl.empty:
        st.markdown('<div class="section-header"><h2>Distribución por Planta</h2></div>',
                    unsafe_allow_html=True)
        p1, p2 = st.columns(2)
        with p1:
            fig = px.pie(pl, values="horas", names=COL["planta"],
                         title="Horas de Paro por Planta",
                         color_discrete_sequence=COLORES_SEQ, hole=0.4)
            fig.update_layout(height=380, **PLOTLY_BASE)
            st.plotly_chart(fig, use_container_width=True)
        with p2:
            fig2 = px.bar(pl, x=COL["planta"], y="paros",
                          title="# Paros por Planta", color=COL["planta"],
                          color_discrete_sequence=COLORES_SEQ)
            fig2.update_layout(height=380, showlegend=False, **PLOTLY_BASE)
            st.plotly_chart(fig2, use_container_width=True)

    # ==== DATOS CRUDOS ====
    with st.expander("Explorar datos crudos"):
        st.dataframe(dff.head(200), use_container_width=True)
        dtypes = pd.DataFrame({"Columna": dff.dtypes.index, "Tipo": dff.dtypes.astype(str).values,
                                "% Lleno": (dff.notna().mean() * 100).round(1).values})
        st.dataframe(dtypes, use_container_width=True)

    st.markdown("---")
    st.caption("Dashboard – Dirección de Mantenimiento / Área de Confiabilidad. "
               "Fuente: Registro de Paros Mecánicos, Confección.")


if __name__ == "__main__":
    main()
