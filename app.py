# ==============================================================================
# DASHBOARD DE PAROS MECÁNICOS – ÁREA DE CONFECCIÓN
# Dirección de Mantenimiento / Área de Confiabilidad
# ==============================================================================
# pip install streamlit pandas plotly openpyxl numpy
# streamlit run app.py
# ==============================================================================

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import numpy as np
import os

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA
# ==============================================================================
st.set_page_config(
    page_title="Paros Mecánicos – Confección",
    page_icon="⚙️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# SISTEMA DE DISEÑO – CSS corporativo minimalista
# ==============================================================================
# Mejora de diseño: se reemplazó el CSS anterior (tarjetas oscuras, gradientes
# pesados) por un sistema limpio con tarjetas blancas, bordes de acento superior,
# tipografía jerárquica y fondo neutro. Más legible y profesional.
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    /* --- Base --- */
    .stApp { background-color: #f5f6f8; }
    html, body, [class*="css"] { font-family: 'Inter', 'Segoe UI', sans-serif; }

    /* --- Sidebar limpio --- */
    section[data-testid="stSidebar"] {
        background-color: #ffffff;
        border-right: 1px solid #e2e5ea;
    }
    section[data-testid="stSidebar"] .stMarkdown h3 {
        font-size: 0.7rem; text-transform: uppercase; letter-spacing: 0.08em;
        color: #8892a0; font-weight: 600; margin-bottom: 4px;
    }

    /* --- Header corporativo --- */
    .corp-header {
        background: linear-gradient(135deg, #0f2744 0%, #1a3a5c 100%);
        border-radius: 10px;
        padding: 32px 40px;
        margin-bottom: 28px;
        position: relative;
        overflow: hidden;
    }
    .corp-header::after {
        content: '';
        position: absolute;
        top: 0; right: 0;
        width: 220px; height: 100%;
        background: linear-gradient(135deg, transparent 0%, rgba(255,255,255,0.03) 100%);
        border-radius: 0 10px 10px 0;
    }
    .corp-header h1 {
        color: #ffffff; font-size: 1.5rem; font-weight: 700;
        margin: 0; letter-spacing: -0.01em;
    }
    .corp-header .subtitle {
        color: #8ba7c4; font-size: 0.82rem; font-weight: 400;
        margin: 6px 0 0; letter-spacing: 0.02em;
    }
    .corp-header .meta {
        color: #5d7d9a; font-size: 0.72rem; margin: 14px 0 0;
        display: flex; gap: 18px; flex-wrap: wrap;
    }
    .corp-header .meta span {
        background: rgba(255,255,255,0.08);
        padding: 3px 10px; border-radius: 4px;
    }

    /* --- KPI cards: fondo blanco, borde acento superior --- */
    .kpi-row { display: flex; gap: 14px; margin-bottom: 28px; flex-wrap: wrap; }
    .kpi {
        flex: 1; min-width: 140px;
        background: #ffffff;
        border-radius: 8px;
        border-top: 3px solid #1a3a5c;
        padding: 18px 16px 14px;
        box-shadow: 0 1px 4px rgba(0,0,0,0.06);
    }
    .kpi .value {
        font-size: 1.65rem; font-weight: 700; color: #0f2744;
        margin: 0; line-height: 1.15;
    }
    .kpi .label {
        font-size: 0.7rem; color: #8892a0; margin: 6px 0 0;
        text-transform: uppercase; letter-spacing: 0.04em; font-weight: 500;
    }
    /* Variante de acento para KPIs secundarios */
    .kpi.accent { border-top-color: #3b82a0; }

    /* --- Sección con título --- */
    .sec-title {
        font-size: 1.05rem; font-weight: 700; color: #0f2744;
        margin: 0 0 4px; letter-spacing: -0.01em;
    }
    .sec-desc {
        font-size: 0.78rem; color: #8892a0; margin: 0 0 16px;
    }

    /* --- Panel blanco para contener gráficos --- */
    .panel {
        background: #ffffff;
        border-radius: 8px;
        padding: 24px;
        box-shadow: 0 1px 4px rgba(0,0,0,0.05);
        margin-bottom: 20px;
    }

    /* --- Píe de página --- */
    .footer {
        text-align: center; color: #a0a8b4; font-size: 0.68rem;
        padding: 20px 0 10px; border-top: 1px solid #e2e5ea;
        margin-top: 40px;
    }

    /* --- Ocultar branding de Streamlit para look más limpio --- */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] { background: transparent; }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# RUTA DEL ARCHIVO EXCEL
# ==============================================================================
_DIR = os.path.dirname(os.path.abspath(__file__))
_CANDIDATES = [
    os.path.join(_DIR, "data.xlsx"),
    r"C:\Users\davidan\OneDrive - PERMODA LTDA\Documents\Claude\Ejemplos capacitacion\Consulta Paros Mecanicos Confeccion.xlsx",
]
LOCAL_EXCEL = next((p for p in _CANDIDATES if os.path.isfile(p)), None)
ARCHIVO_LOCAL_EXISTE = LOCAL_EXCEL is not None

# ==============================================================================
# CONFIGURACIÓN DE COLUMNAS
# ==============================================================================
COL = {
    "hoja": "Registro Base",
    "hora_paro": "Hora Paro", "hora_inicio": "Hora Inicio", "hora_fin": "Hora Fin",
    "fecha": "Fecha", "fecha_real": "Fecha Real",
    "t_paro": "T. Paro", "maquina": "Maquina", "activo_fijo": "Activo Fijo",
    "familia": "Familia", "ubicacion": "Ubicacion", "seccion": "Seccion",
    "ubi_app": "Ubi APP", "planta": "Planta1", "averia": "Averia",
    "razon_paro": "Razon Paro", "tipo_paro": "Tipo de Paro",
    "estado": "Estado Paro", "turno": "Turno A",
    "personas": "Personas Afectadas",
    "tecnico": "Nombre Tecnico Que Cierra",
    "supervisor": "Supervisor que Abre",
    "descripcion": "Descripcion Sintoma",
    "presintoma": "PreSintoma", "semana": "Semana",
}

# Mejora de diseño: paleta corporativa reducida y consistente
PAL = {
    "dark": "#0f2744",
    "primary": "#1a3a5c",
    "mid": "#3b82a0",
    "light": "#8ba7c4",
    "muted": "#8892a0",
    "bg": "#f5f6f8",
    "white": "#ffffff",
    "red": "#c0392b",
    "grid": "#eef0f3",
    "seq": ["#0f2744", "#1a3a5c", "#2a5f7f", "#3b82a0", "#5d9cb8",
            "#8ba7c4", "#aec3d4", "#cfd9e2", "#e8ecf0", "#f5f6f8"],
}

# Mejora de diseño: layout base de Plotly más refinado con template blanco,
# fuente Inter, márgenes generosos y sin fondo visible
PLOTLY_THEME = dict(
    font=dict(family="Inter, Segoe UI, sans-serif", color=PAL["dark"], size=12),
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="rgba(0,0,0,0)",
    margin=dict(l=0, r=16, t=36, b=8),
    title_font=dict(size=14, color=PAL["dark"]),
    title_x=0, title_xanchor="left",
    legend=dict(
        orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1,
        font=dict(size=11), bgcolor="rgba(0,0,0,0)",
    ),
)


# ==============================================================================
# CARGA Y PREPARACIÓN DE DATOS (sin cambios de lógica)
# ==============================================================================
def _serial_a_datetime(serie, solo_fecha=False):
    if serie is None or serie.empty:
        return serie
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie
    num = pd.to_numeric(serie, errors="coerce")
    return pd.Timestamp("1899-12-30") + pd.to_timedelta(num, unit="D")


@st.cache_data(ttl=300, show_spinner="Cargando datos...")
def cargar_datos(archivo, hoja=None):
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

    for c in [COL["hora_paro"], COL["hora_inicio"], COL["hora_fin"]]:
        if c in df.columns:
            df[c] = _serial_a_datetime(df[c])
    for c in [COL["fecha"], COL["fecha_real"]]:
        if c in df.columns:
            df[c] = _serial_a_datetime(df[c], solo_fecha=True)

    if COL["hora_paro"] in df.columns:
        df["_dt"] = df[COL["hora_paro"]]
    elif COL["fecha"] in df.columns:
        df["_dt"] = df[COL["fecha"]]

    if COL["t_paro"] in df.columns:
        df["_min"] = pd.to_numeric(df[COL["t_paro"]], errors="coerce")
        df["_outlier"] = (df["_min"] < 0) | (df["_min"] > 10_000)
        df["_hrs"] = df["_min"] / 60.0
    else:
        df["_min"] = 0; df["_hrs"] = 0; df["_outlier"] = False

    if "_dt" in df.columns and pd.api.types.is_datetime64_any_dtype(df["_dt"]):
        df["_hora"] = df["_dt"].dt.hour
        df["_dow"] = df["_dt"].dt.dayofweek
        df["_mes"] = df["_dt"].dt.to_period("M").astype(str)
        df["_fecha"] = df["_dt"].dt.date

    return df, hojas


# ==============================================================================
# FUNCIONES DE ANÁLISIS (sin cambios de lógica)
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
    return df.groupby("_mes").agg(
        horas=("_hrs", "sum"), paros=("_hrs", "count"), mttr=("_min", "mean"),
    ).reset_index().sort_values("_mes")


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
    dias = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
    p.index = [dias[i] if i < len(dias) else str(i) for i in p.index]
    return p


def kpis_globales(df):
    total_hrs = df["_hrs"].sum()
    total_paros = len(df)
    mttr = df["_min"].mean() if total_paros > 0 else 0
    c = COL["maquina"]
    hrs_top3 = pct10 = 0
    if c in df.columns:
        by_eq = df.groupby(c)["_hrs"].sum().sort_values(ascending=False)
        hrs_top3 = by_eq.head(3).sum()
        hrs_top10 = by_eq.head(10).sum()
        pct10 = (hrs_top10 / total_hrs * 100) if total_hrs > 0 else 0
    mtbf = 0
    if "_dt" in df.columns and total_paros > 0:
        rango = (df["_dt"].max() - df["_dt"].min()).days * 24
        mtbf = (rango - total_hrs) / total_paros if rango > 0 else 0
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
# FUNCIONES DE GRÁFICOS – Rediseñados
# ==============================================================================
# Mejora de diseño: todos los gráficos usan PLOTLY_THEME, sin títulos internos
# (el título va como HTML en Streamlit para jerarquía tipográfica consistente),
# barras con bordes suaves, hover informativo, ejes limpios.

def _apply_axes(fig, xgrid=False, ygrid=True):
    """Aplica estilo consistente a los ejes."""
    fig.update_xaxes(showgrid=xgrid, gridcolor=PAL["grid"], zeroline=False,
                     linecolor=PAL["grid"], tickfont=dict(size=11))
    fig.update_yaxes(showgrid=ygrid, gridcolor=PAL["grid"], zeroline=False,
                     linecolor=PAL["grid"], tickfont=dict(size=11))
    return fig


def fig_top_equipos(df_top, n=10):
    d = df_top.head(n).sort_values("horas", ascending=True)
    fig = go.Figure(go.Bar(
        y=d[COL["maquina"]], x=d["horas"], orientation="h",
        marker=dict(color=PAL["primary"], line=dict(width=0)),
        text=d["horas"].apply(lambda x: f"{x:,.0f} h"),
        textposition="outside", textfont=dict(size=11, color=PAL["dark"]),
        hovertemplate="<b>%{y}</b><br>Horas: %{x:,.1f}<br><extra></extra>",
    ))
    fig.update_layout(height=max(380, n * 42), **PLOTLY_THEME, title="")
    fig.update_layout(margin=dict(l=0, r=60, t=8, b=8))
    return _apply_axes(fig, xgrid=True, ygrid=False)


def fig_tendencia(t):
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=t["_mes"], y=t["horas"], name="Horas de paro",
        marker=dict(color=PAL["primary"], opacity=0.8, line=dict(width=0)),
        hovertemplate="%{x}<br>Horas: %{y:,.0f}<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=t["_mes"], y=t["paros"], name="Eventos",
        mode="lines+markers",
        line=dict(color=PAL["red"], width=2.5),
        marker=dict(size=7, color=PAL["red"]),
        yaxis="y2",
        hovertemplate="%{x}<br>Paros: %{y:,}<extra></extra>",
    ))
    fig.update_layout(
        **PLOTLY_THEME, title="",
        yaxis=dict(title="Horas", showgrid=True, gridcolor=PAL["grid"]),
        yaxis2=dict(title="Eventos", side="right", overlaying="y", showgrid=False),
        height=400,
    )
    return _apply_axes(fig, ygrid=True)


def fig_horas_dia(ph):
    fig = go.Figure(go.Bar(
        x=ph["_hora"], y=ph["paros"],
        marker=dict(color=PAL["mid"], line=dict(width=0)),
        hovertemplate="Hora %{x}:00<br>Paros: %{y:,}<extra></extra>",
    ))
    fig.update_layout(**PLOTLY_THEME, title="", height=360,
                      xaxis=dict(dtick=1, title="Hora del día"))
    fig.update_layout(yaxis=dict(title="Eventos"))
    return _apply_axes(fig, xgrid=False, ygrid=True)


def fig_heatmap(hm):
    fig = go.Figure(go.Heatmap(
        z=hm.values,
        x=[f"{h}:00" for h in hm.columns],
        y=hm.index,
        colorscale=[[0, "#f5f6f8"], [0.3, "#8ba7c4"], [0.7, "#1a3a5c"], [1, "#0f2744"]],
        hovertemplate="<b>%{y} %{x}</b><br>Paros: %{z}<extra></extra>",
        colorbar=dict(thickness=12, len=0.6, tickfont=dict(size=10)),
    ))
    fig.update_layout(**PLOTLY_THEME, title="", height=320)
    fig.update_layout(margin=dict(l=0, r=0, t=8, b=8))
    fig.update_xaxes(side="top", tickfont=dict(size=10))
    fig.update_yaxes(tickfont=dict(size=11))
    return fig


def fig_pareto_averia(av):
    av = av.copy()
    total = av["horas"].sum()
    av["pct"] = av["horas"] / total * 100 if total > 0 else 0
    av["pct_acum"] = av["pct"].cumsum()
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=av[COL["averia"]], y=av["horas"], name="Horas",
        marker=dict(color=PAL["primary"], line=dict(width=0)),
        hovertemplate="<b>%{x}</b><br>Horas: %{y:,.0f}<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=av[COL["averia"]], y=av["pct_acum"], name="% Acumulado",
        mode="lines+markers", line=dict(color=PAL["red"], width=2),
        marker=dict(size=6), yaxis="y2",
        hovertemplate="%{y:.1f}%<extra></extra>",
    ))
    fig.update_layout(
        **PLOTLY_THEME, title="",
        yaxis=dict(title="Horas", showgrid=True, gridcolor=PAL["grid"]),
        yaxis2=dict(title="% Acum.", side="right", overlaying="y",
                    range=[0, 105], showgrid=False),
        height=400,
    )
    return _apply_axes(fig, ygrid=True)


def fig_planta_donut(pl):
    fig = go.Figure(go.Pie(
        labels=pl[COL["planta"]], values=pl["horas"],
        hole=0.55,
        marker=dict(colors=PAL["seq"][:len(pl)]),
        textinfo="percent+label",
        textfont=dict(size=11),
        hovertemplate="<b>%{label}</b><br>Horas: %{value:,.0f}<br>%{percent}<extra></extra>",
    ))
    fig.update_layout(**PLOTLY_THEME, title="", height=360, showlegend=False)
    fig.update_layout(margin=dict(l=0, r=0, t=8, b=8))
    return fig


# ==============================================================================
# COMPONENTES DE UI REUTILIZABLES
# ==============================================================================
def render_header(f1, f2, n_registros):
    """Mejora de diseño: header corporativo con tipografía jerárquica."""
    st.markdown(f"""
    <div class="corp-header">
        <h1>Paros Mecánicos &mdash; Confección</h1>
        <div class="subtitle">Dirección de Mantenimiento &middot; Área de Confiabilidad</div>
        <div class="meta">
            <span>Período: {f1} – {f2}</span>
            <span>Registros: {n_registros:,}</span>
            <span>Actualización: {f2}</span>
        </div>
    </div>""", unsafe_allow_html=True)


def render_kpis(k):
    """Mejora de diseño: KPIs en tarjetas blancas con borde de acento superior.
    Más legible que texto blanco sobre fondo oscuro."""
    kpis = [
        (f"{k['hrs']:,.0f}", "Horas de paro", ""),
        (f"{k['paros']:,}", "Eventos totales", "accent"),
        (f"{k['mttr']:,.0f} min", "MTTR promedio", ""),
        (f"{k['hrs_top3']:,.0f}", "Horas TOP 3", "accent"),
        (f"{k['pct10']:,.1f}%", "Concentración TOP 10", ""),
        (f"{k['mtbf']:,.1f} h", "MTBF aprox.", "accent"),
    ]
    html = '<div class="kpi-row">'
    for val, label, extra_cls in kpis:
        html += f'<div class="kpi {extra_cls}"><div class="value">{val}</div><div class="label">{label}</div></div>'
    html += '</div>'
    st.markdown(html, unsafe_allow_html=True)


def section(title, description=""):
    """Mejora de diseño: títulos de sección consistentes vía HTML."""
    st.markdown(f'<div class="sec-title">{title}</div>', unsafe_allow_html=True)
    if description:
        st.markdown(f'<div class="sec-desc">{description}</div>', unsafe_allow_html=True)


# ==============================================================================
# VISTAS DEL DASHBOARD
# ==============================================================================
# Mejora de diseño: navegación por vistas en lugar de scroll largo.
# Cada vista es una función independiente, permite agregar/quitar sin impactar otras.

def vista_resumen(dff, k, top, tend, ph):
    """Vista de resumen ejecutivo: KPIs + mini-gráficos de contexto."""
    render_kpis(k)

    # Fila 1: tendencia + top 5 equipos lado a lado
    col1, col2 = st.columns([1.3, 1])

    with col1:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("Tendencia mensual", "Evolución de horas de paro y eventos por mes")
        if not tend.empty:
            st.plotly_chart(fig_tendencia(tend), use_container_width=True, key="res_tend")
        st.markdown('</div>', unsafe_allow_html=True)

    with col2:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("TOP 5 equipos críticos", "Por horas acumuladas de paro")
        if not top.empty:
            st.plotly_chart(fig_top_equipos(top, n=5), use_container_width=True, key="res_top5")
        st.markdown('</div>', unsafe_allow_html=True)

    # Fila 2: distribución horaria + horas pico
    col3, col4 = st.columns(2)
    with col3:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("Distribución horaria", "Cantidad de paros por hora del día")
        if not ph.empty:
            st.plotly_chart(fig_horas_dia(ph), use_container_width=True, key="res_hora")
            pico = ph.loc[ph["paros"].idxmax()]
            st.markdown(
                f'<div class="sec-desc">Hora pico: <strong>{int(pico["_hora"]):02d}:00</strong> '
                f'con <strong>{int(pico["paros"]):,}</strong> eventos</div>',
                unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with col4:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("Distribución por planta", "Proporción de horas de paro")
        pl = por_planta(dff)
        if not pl.empty:
            st.plotly_chart(fig_planta_donut(pl), use_container_width=True, key="res_planta")
        st.markdown('</div>', unsafe_allow_html=True)


def vista_equipos(dff, top, todos):
    """Vista detallada de equipos críticos."""
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    section("TOP 10 equipos más críticos", "Ordenados por horas acumuladas de paro")

    col1, col2 = st.columns([1, 1.4])
    with col1:
        if not top.empty:
            t_show = top.rename(columns={
                COL["maquina"]: "Equipo", "horas": "Horas paro",
                "paros": "# Paros", "pct": "% Total", "mttr": "MTTR (min)"})
            st.dataframe(
                t_show[["Equipo", "Horas paro", "# Paros", "% Total", "MTTR (min)"]].style.format(
                    {"Horas paro": "{:,.1f}", "% Total": "{:,.1f}%", "MTTR (min)": "{:,.0f}"}),
                use_container_width=True, height=440)
    with col2:
        if not top.empty:
            st.plotly_chart(fig_top_equipos(top, n=10), use_container_width=True, key="eq_top10")
    st.markdown('</div>', unsafe_allow_html=True)

    # Tabla completa expandible
    with st.expander("Ver todos los equipos"):
        if not todos.empty:
            t_all = todos.rename(columns={
                COL["maquina"]: "Equipo", "horas": "Horas paro",
                "paros": "# Paros", "pct": "% Total", "mttr": "MTTR (min)"})
            st.dataframe(
                t_all[["Equipo", "Horas paro", "# Paros", "% Total", "MTTR (min)"]].style.format(
                    {"Horas paro": "{:,.1f}", "% Total": "{:,.2f}%", "MTTR (min)": "{:,.0f}"}),
                use_container_width=True, height=500)


def vista_tendencia(dff, tend):
    """Vista de tendencia temporal."""
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    section("Tendencia mensual de paros", "Horas acumuladas (barras) y cantidad de eventos (línea roja)")
    if not tend.empty:
        st.plotly_chart(fig_tendencia(tend), use_container_width=True, key="tend_main")

        # Tabla de datos mensuales
        st.markdown("---")
        t_disp = tend.rename(columns={
            "_mes": "Mes", "horas": "Horas paro",
            "paros": "Eventos", "mttr": "MTTR prom. (min)"})
        st.dataframe(
            t_disp.style.format({"Horas paro": "{:,.0f}", "MTTR prom. (min)": "{:,.0f}"}),
            use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)


def vista_horaria(dff, ph, hm):
    """Vista de distribución horaria y heatmap."""
    col1, col2 = st.columns(2)

    with col1:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("Paros por hora del día", "Distribución de eventos en 24 horas")
        if not ph.empty:
            st.plotly_chart(fig_horas_dia(ph), use_container_width=True, key="hr_bar")
            pico = ph.loc[ph["paros"].idxmax()]
            st.markdown(
                f'<div class="sec-desc">Hora con mayor actividad: '
                f'<strong>{int(pico["_hora"]):02d}:00</strong> '
                f'({int(pico["paros"]):,} eventos)</div>',
                unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with col2:
        st.markdown('<div class="panel">', unsafe_allow_html=True)
        section("Mapa de calor", "Concentración de paros por hora y día de la semana")
        if not hm.empty:
            st.plotly_chart(fig_heatmap(hm), use_container_width=True, key="hr_hm")
        st.markdown('</div>', unsafe_allow_html=True)


def vista_averias(dff, av):
    """Vista de análisis por tipo de avería."""
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    section("Análisis Pareto por tipo de avería",
            "Identifica las categorías que concentran la mayor proporción de horas de paro")

    col1, col2 = st.columns([1.5, 1])
    with col1:
        if not av.empty:
            st.plotly_chart(fig_pareto_averia(av), use_container_width=True, key="av_pareto")
    with col2:
        if not av.empty:
            a_disp = av.copy()
            total = a_disp["horas"].sum()
            a_disp["pct"] = a_disp["horas"] / total * 100 if total > 0 else 0
            a_disp = a_disp.rename(columns={
                COL["averia"]: "Tipo de avería", "horas": "Horas",
                "paros": "Eventos", "pct": "% Total"})
            st.dataframe(
                a_disp[["Tipo de avería", "Horas", "Eventos", "% Total"]].style.format(
                    {"Horas": "{:,.0f}", "% Total": "{:,.1f}%"}),
                use_container_width=True, height=400)
    st.markdown('</div>', unsafe_allow_html=True)


def vista_datos(dff):
    """Vista de exploración de datos crudos."""
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    section("Exploración de datos", f"Mostrando las primeras 200 filas de {len(dff):,} registros filtrados")
    st.dataframe(dff.head(200), use_container_width=True, height=500)
    st.markdown('</div>', unsafe_allow_html=True)


# ==============================================================================
# MAIN
# ==============================================================================
def main():
    # ---- SIDEBAR ----
    with st.sidebar:
        # Mejora de diseño: sidebar limpio con secciones tipográficas claras
        st.markdown("### DATOS")
        if ARCHIVO_LOCAL_EXISTE:
            st.markdown(
                f'<div style="background:#eef7ed;padding:8px 12px;border-radius:6px;'
                f'font-size:0.78rem;color:#2d6a2e;margin-bottom:12px;">'
                f'Conectado: {os.path.basename(LOCAL_EXCEL)}</div>',
                unsafe_allow_html=True)
            archivo = LOCAL_EXCEL
        else:
            archivo = st.file_uploader("Cargar Excel", type=["xlsx", "xls"])

        if st.button("Actualizar", use_container_width=True, type="secondary"):
            st.cache_data.clear()
            st.rerun()

    # Sin datos
    if archivo is None:
        render_header("—", "—", 0)
        st.info("Sube el archivo Excel desde la barra lateral para comenzar.")
        return

    # Cargar
    df, hojas = cargar_datos(archivo)
    if df is None or df.empty:
        st.error("No se pudieron cargar datos.")
        return

    n_total = len(df)
    df_clean = df[~df["_outlier"]].copy()

    # ---- SIDEBAR: navegación y filtros ----
    with st.sidebar:
        st.markdown("---")
        st.markdown("### NAVEGACIÓN")
        # Mejora de diseño: navegación por radio en sidebar, más limpia que scroll infinito
        vista = st.radio(
            "Sección:",
            ["Resumen ejecutivo", "Equipos críticos", "Tendencia mensual",
             "Distribución horaria", "Análisis de averías", "Datos"],
            label_visibility="collapsed",
        )

        st.markdown("---")
        st.markdown("### FILTROS")

        rango = None
        if "_fecha" in df_clean.columns:
            fmin, fmax = df_clean["_fecha"].min(), df_clean["_fecha"].max()
            rango = st.date_input("Período", value=(fmin, fmax),
                                  min_value=fmin, max_value=fmax)

        sel_planta = None
        if COL["planta"] in df_clean.columns:
            plantas = sorted(df_clean[COL["planta"]].dropna().unique())
            sel_planta = st.multiselect("Planta", plantas, default=plantas)

        sel_ubi = None
        if COL["ubicacion"] in df_clean.columns:
            ubis = sorted(df_clean[COL["ubicacion"]].dropna().unique())
            sel_ubi = st.multiselect("Área", ubis, default=[])

        sel_mq = None
        if COL["maquina"] in df_clean.columns:
            sel_mq = st.multiselect("Equipo", sorted(df_clean[COL["maquina"]].dropna().unique()),
                                    default=[], help="Vacío = todos")

        sel_av = None
        if COL["averia"] in df_clean.columns:
            sel_av = st.multiselect("Avería", sorted(df_clean[COL["averia"]].dropna().unique()),
                                    default=[])

        st.markdown("---")
        st.markdown(
            f'<div style="font-size:0.68rem;color:#a0a8b4;">'
            f'Registros: {n_total:,}<br>Hojas: {", ".join(hojas)}</div>',
            unsafe_allow_html=True)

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

    # ---- Header ----
    f1 = dff["_fecha"].min().strftime("%d/%m/%Y") if "_fecha" in dff.columns else "—"
    f2 = dff["_fecha"].max().strftime("%d/%m/%Y") if "_fecha" in dff.columns else "—"
    render_header(f1, f2, len(dff))

    # ---- Renderizar vista seleccionada ----
    if vista == "Resumen ejecutivo":
        vista_resumen(dff, k, top, tend, ph)
    elif vista == "Equipos críticos":
        render_kpis(k)
        vista_equipos(dff, top, todos)
    elif vista == "Tendencia mensual":
        render_kpis(k)
        vista_tendencia(dff, tend)
    elif vista == "Distribución horaria":
        render_kpis(k)
        vista_horaria(dff, ph, hm)
    elif vista == "Análisis de averías":
        render_kpis(k)
        vista_averias(dff, av)
    elif vista == "Datos":
        vista_datos(dff)

    # ---- Footer ----
    st.markdown(
        '<div class="footer">Dirección de Mantenimiento · Área de Confiabilidad · '
        'Fuente: Registro de Paros Mecánicos, Confección</div>',
        unsafe_allow_html=True)


if __name__ == "__main__":
    main()
