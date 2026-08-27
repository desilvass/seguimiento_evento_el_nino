"""
Dashboard de Seguimiento — Plan de Contingencia Evento El Niño (MDEP)
------------------------------------------------------------------------
Ejecutar con:
    pip install -r requirements.txt
    streamlit run dashboard_gird.py

Trabaja únicamente con estos 14 campos de la matriz:
    CODIGO ACTIVIDAD
    PROCESO GIRD
    ACCIÓN ESPECÍFICA
    DEPENDENCIA NUEVA ESTRUCTURA VICEMINISTERIO
    INSTITUCIÓN RESPONSABLE
    FECHA DE INCIO DE ACTIVIDAD
    FECHA DE FIN ACTIVIDAD
    PRESUPUESTO TOTAL($)
    PORCENTAJE DE AVANCE DE LA ACTIVIDAD (%)
    ANTICIPO ($)
    COMPROMETIDO A LA FECHA ($)
    DEVENGADO A LA FECHA ($)
    ESTADO ACTUAL
    Observaciones del estado actual

Al iniciar, carga automáticamente "matriz_original.xlsx" (si está en la
misma carpeta que este script). Desde la barra lateral se puede subir una
nueva versión de la matriz en cualquier momento, siempre que mantenga los
mismos encabezados de columna.

Cada vez que se carga una matriz nueva, se compara actividad por actividad
(por CODIGO ACTIVIDAD) contra la versión anterior. El historial de cuándo
cambió cada actividad se guarda en "historial_actividades.json", junto a
este script, y persiste entre reinicios de la aplicación.
"""

import hashlib
import io
import json
import re
import unicodedata
from pathlib import Path
from datetime import datetime

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# --------------------------------------------------------------------------
# Configuración general
# --------------------------------------------------------------------------

st.set_page_config(
    page_title="Seguimiento GIRD — Plan de Contingencia Evento El Niño",
    page_icon="🌾",
    layout="wide",
)

APP_DIR = Path(__file__).parent
DEFAULT_FILE = APP_DIR / "matriz_original.xlsx"
HISTORY_FILE = APP_DIR / "historial_actividades.json"

# Campos que se comparan para decidir si una actividad "cambió" entre cargas.
# (todos menos el código, que es el identificador)
TRACKED_FIELDS = [
    "proceso_gird", "accion_especifica", "dependencia_nueva", "dependencia_antigua",
    "institucion_responsable", "fecha_inicio", "fecha_fin", "presupuesto_total",
    "porcentaje_avance", "anticipo", "comprometido", "devengado", "estado_actual", "obs_estado_actual",
]

GIRD_ORDER = ["Prevención", "Mitigación", "Preparación", "Respuesta", "Recuperación"]
GIRD_COLORS = {
    "Prevención": "#2D6E7E",
    "Mitigación": "#3F7D4F",
    "Preparación": "#B9821E",
    "Respuesta": "#B23A2E",
    "Recuperación": "#6B5B95",
}
ESTADO_COLORS = {
    "En ejecución": "#3F7D4F",
    "Planificado": "#B9821E",
    "Preparación": "#8A4A9C",
    "Finalizado": "#1C2321",
    "Cerrado": "#8B928E",
}

# 15 campos de trabajo (los 14 originales + Dependencia antigua estructura MAGP,
# necesaria para relacionar la nueva estructura con la anterior). Cada regla
# recibe el encabezado normalizado (minúsculas, sin tildes, sin saltos de línea)
# y devuelve True si coincide.
HEADER_RULES = [
    ("codigo", lambda h: "codigo" in h and "actividad" in h),
    ("proceso_gird", lambda h: "proceso" in h and "gird" in h),
    ("accion_especifica", lambda h: "accion" in h and "especifica" in h),
    ("dependencia_nueva", lambda h: "dependencia" in h and "nueva" in h),
    ("dependencia_antigua", lambda h: "dependencia" in h and "antigua" in h),
    ("institucion_responsable", lambda h: "institucion" in h and "responsable" in h),
    ("fecha_inicio", lambda h: "fecha" in h and ("inicio" in h or "incio" in h)),
    ("fecha_fin", lambda h: "fecha" in h and "fin" in h),
    ("presupuesto_total", lambda h: "presupuesto" in h and "total" in h),
    ("porcentaje_avance", lambda h: "porcentaje" in h and "avance" in h),
    ("anticipo", lambda h: "anticipo" in h),
    ("comprometido", lambda h: "comprometido" in h),
    ("devengado", lambda h: "devengado" in h),
    ("obs_estado_actual", lambda h: "observaciones" in h and "actual" in h),
    ("estado_actual", lambda h: "estado" in h and "actual" in h and "observaciones" not in h),
]

REQUIRED_KEYS = ["codigo", "proceso_gird", "accion_especifica"]
NUMERIC_COLS = ["presupuesto_total", "porcentaje_avance", "anticipo", "comprometido", "devengado"]
DATE_COLS = ["fecha_inicio", "fecha_fin"]
TEXT_COLS = ["proceso_gird", "accion_especifica", "dependencia_nueva", "dependencia_antigua",
             "institucion_responsable", "estado_actual", "obs_estado_actual"]

COLUMN_LABELS = {
    "codigo": "Código actividad",
    "proceso_gird": "Proceso GIRD",
    "accion_especifica": "Acción específica",
    "dependencia_nueva": "Dependencia (nueva estructura)",
    "dependencia_antigua": "Dependencia (antigua estructura MAGP)",
    "institucion_responsable": "Institución responsable",
    "fecha_inicio": "Fecha de inicio",
    "fecha_fin": "Fecha de fin",
    "presupuesto_total": "Presupuesto total ($)",
    "porcentaje_avance": "Avance (%)",
    "anticipo": "Anticipo ($)",
    "comprometido": "Comprometido a la fecha ($)",
    "devengado": "Devengado a la fecha ($)",
    "estado_actual": "Estado actual",
    "obs_estado_actual": "Observaciones del estado actual",
    "ultima_actualizacion": "Última actualización",
    "primera_vez_registrada": "Registrada desde",
}


def normalize_header(h) -> str:
    """minúsculas, sin tildes, sin saltos de línea, espacios colapsados."""
    if h is None:
        return ""
    h = str(h).lower()
    h = unicodedata.normalize("NFD", h)
    h = "".join(c for c in h if unicodedata.category(c) != "Mn")
    h = re.sub(r"[\n\r]", " ", h)
    h = re.sub(r"\s+", " ", h).strip()
    return h


def map_headers(raw_headers) -> dict:
    """Devuelve {clave_interna: nombre_columna_original} para las columnas reconocidas."""
    mapping = {}
    for raw in raw_headers:
        norm = normalize_header(raw)
        if not norm:
            continue
        for key, rule in HEADER_RULES:
            if key in mapping:
                continue
            if rule(norm):
                mapping[key] = raw
                break
    return mapping


@st.cache_data(show_spinner=False)
def load_matrix(file_bytes: bytes) -> pd.DataFrame:
    """Lee la primera hoja de un .xlsx y devuelve un DataFrame con las columnas de trabajo.

    Una fila se considera una actividad real si tiene ACCIÓN ESPECÍFICA (esto
    excluye correctamente filas de fórmulas/totales al pie de la matriz, que no
    tienen acción pero sí arrastran sumas de presupuesto). El CODIGO ACTIVIDAD
    no siempre está diligenciado en la matriz; cuando falta, se genera un
    código de respaldo estable ("SIN-COD-F<fila>") basado en la fila física del
    Excel, para no perder esas actividades y poder seguir dándoles seguimiento.
    """
    raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=0)
    header_map = map_headers(raw.columns)

    missing_required = [k for k in REQUIRED_KEYS if k not in header_map]
    if missing_required:
        raise ValueError(
            "No se reconocieron columnas obligatorias de la matriz "
            f"({', '.join(missing_required)}). Verifique que el archivo mantenga "
            "los mismos encabezados originales."
        )

    df = pd.DataFrame({key: raw[col] for key, col in header_map.items()})
    df["_fila_excel"] = raw.index + 2  # +2: encabezado en fila 1, datos desde fila 2

    df["accion_especifica"] = df["accion_especifica"].fillna("").astype(str).str.strip()
    df = df[df["accion_especifica"] != ""].copy()

    df["codigo"] = df["codigo"].fillna("").astype(str).str.strip()
    sin_codigo = df["codigo"] == ""
    df.loc[sin_codigo, "codigo"] = "SIN-COD-F" + df.loc[sin_codigo, "_fila_excel"].astype(str)
    df = df.drop(columns=["_fila_excel"])

    for col in NUMERIC_COLS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    for col in DATE_COLS:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    for col in TEXT_COLS:
        if col in df.columns and col != "accion_especifica":
            df[col] = df[col].fillna("").astype(str).str.strip()

    return df.reset_index(drop=True)


def fmt_money(v) -> str:
    if v is None or pd.isna(v):
        return "—"
    return f"${v:,.0f}"


def fmt_pct(v) -> str:
    if v is None or pd.isna(v):
        return "—"
    return f"{v*100:.0f}%"


def fmt_date(v) -> str:
    if v is None or pd.isna(v):
        return "—"
    return v.strftime("%d/%m/%Y")


def fmt_datetime(v) -> str:
    if v is None or pd.isna(v):
        return "—"
    return v.strftime("%d/%m/%Y %H:%M")


# --------------------------------------------------------------------------
# Control de cambios entre cargas de la matriz
# --------------------------------------------------------------------------

def row_fingerprint(row) -> str:
    """Huella de los campos relevantes de una actividad, para detectar cambios."""
    parts = []
    for f in TRACKED_FIELDS:
        v = row.get(f)
        if f in DATE_COLS:
            parts.append(v.isoformat() if pd.notna(v) else "")
        elif f in NUMERIC_COLS:
            parts.append("" if pd.isna(v) else f"{float(v):.4f}")
        else:
            parts.append(str(v) if v not in (None, "nan") else "")
    return hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()


def load_history() -> dict:
    if HISTORY_FILE.exists():
        try:
            return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"_meta": {"last_processed_hash": None}, "actividades": {}, "cargas": []}


def save_history(history: dict) -> None:
    try:
        HISTORY_FILE.write_text(json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass  # si el disco no es escribible, la app sigue funcionando sin persistir historial


def apply_change_tracking(df: pd.DataFrame, file_hash: str, file_label: str):
    """Compara `df` contra el historial guardado, actualiza el historial si el
    archivo es nuevo, y devuelve (df_con_columnas_de_historial, historial_actualizado)."""
    history = load_history()
    now_iso = datetime.now().isoformat(timespec="seconds")

    if history.get("_meta", {}).get("last_processed_hash") != file_hash:
        actividades = history.setdefault("actividades", {})
        vistos = set()
        nuevas = modificadas = sin_cambios = 0
        for _, row in df.iterrows():
            codigo = str(row["codigo"])
            vistos.add(codigo)
            fp = row_fingerprint(row)
            prev = actividades.get(codigo)
            if prev is None:
                actividades[codigo] = {"fingerprint": fp, "first_seen": now_iso, "last_updated": now_iso}
                nuevas += 1
            elif prev.get("fingerprint") != fp:
                prev["fingerprint"] = fp
                prev["last_updated"] = now_iso
                modificadas += 1
            else:
                sin_cambios += 1
        ausentes = [c for c in actividades if c not in vistos]
        history.setdefault("cargas", []).append({
            "fecha": now_iso, "archivo": file_label, "total": len(df),
            "nuevas": nuevas, "modificadas": modificadas,
            "sin_cambios": sin_cambios, "ausentes": len(ausentes),
        })
        history["_meta"] = {"last_processed_hash": file_hash}
        save_history(history)

    actividades = history.get("actividades", {})
    df = df.copy()
    df["ultima_actualizacion"] = pd.to_datetime(
        df["codigo"].astype(str).map(lambda c: actividades.get(c, {}).get("last_updated")),
        errors="coerce",
    )
    df["primera_vez_registrada"] = pd.to_datetime(
        df["codigo"].astype(str).map(lambda c: actividades.get(c, {}).get("first_seen")),
        errors="coerce",
    )
    return df, history


# --------------------------------------------------------------------------
# Estilos
# --------------------------------------------------------------------------

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Source+Serif+4:wght@600;700&family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');

    html, body, [class*="css"]  { font-family: 'IBM Plex Sans', sans-serif; }
    h1, h2, h3 { font-family: 'Source Serif 4', serif !important; }
    .eyebrow {
        font-family: 'IBM Plex Mono', monospace; font-size: 11px; letter-spacing: .12em;
        text-transform: uppercase; color: #5B6360; margin-bottom: 2px;
    }
    .subtitle { color: #5B6360; font-size: 14px; }
    div[data-testid="stMetric"] {
        background: #FFFFFF; border: 1px solid #DCDCD2; border-radius: 10px;
        padding: 12px 16px; box-shadow: 0 1px 2px rgba(28,35,33,.06);
    }
    div[data-testid="stMetricValue"] { font-family: 'Source Serif 4', serif; }
    .gird-card {
        border-radius: 10px; padding: 14px 14px 12px; color: white; min-height: 128px;
    }
    .gird-num {
        display:inline-flex; align-items:center; justify-content:center; width:20px; height:20px;
        border-radius:50%; background:rgba(255,255,255,.28); font-size:11px; font-weight:600;
        margin-bottom: 6px; font-family:'IBM Plex Mono', monospace;
    }
    .gird-name { font-weight:600; font-size:13px; margin-bottom:6px; }
    .gird-count { font-family:'Source Serif 4', serif; font-size:22px; font-weight:700; line-height:1; }
    .gird-count-label { font-size:10px; opacity:.85; margin-top:2px;}
    .gird-budget { font-size:11px; opacity:.9; margin-top:8px; font-family:'IBM Plex Mono', monospace;}
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------
# Barra lateral — carga de datos
# --------------------------------------------------------------------------

st.sidebar.markdown("### Actualizar matriz")
uploaded = st.sidebar.file_uploader(
    "Subir nueva versión (.xlsx)",
    type=["xlsx"],
    help="Debe mantener los mismos encabezados de columna que la matriz original.",
    key="matrix_uploader",
)

if "file_bytes" not in st.session_state:
    if DEFAULT_FILE.exists():
        st.session_state.file_bytes = DEFAULT_FILE.read_bytes()
        st.session_state.file_name = "Matriz original"
        st.session_state.updated_at = None
    else:
        st.session_state.file_bytes = None
        st.session_state.file_name = None
        st.session_state.updated_at = None

if uploaded is not None:
    st.session_state.file_bytes = uploaded.getvalue()
    st.session_state.file_name = uploaded.name
    st.session_state.updated_at = datetime.now()
    st.cache_data.clear()

if st.sidebar.button("Restablecer matriz original", use_container_width=True, key="reset_button"):
    if DEFAULT_FILE.exists():
        st.session_state.file_bytes = DEFAULT_FILE.read_bytes()
        st.session_state.file_name = "Matriz original"
        st.session_state.updated_at = None
        st.cache_data.clear()
        st.rerun()

if st.session_state.file_bytes is None:
    st.warning(
        "No hay una matriz cargada. Sube el archivo .xlsx desde la barra lateral para "
        "comenzar."
    )
    st.stop()

try:
    df = load_matrix(st.session_state.file_bytes)
except Exception as e:
    st.error(f"Error al leer el archivo: {e}")
    st.stop()

file_hash = hashlib.sha1(st.session_state.file_bytes).hexdigest()
df, history = apply_change_tracking(df, file_hash, st.session_state.file_name)
ultima_carga = history["cargas"][-1] if history.get("cargas") else None

st.sidebar.caption(f"Fuente: {st.session_state.file_name}")
if st.session_state.updated_at:
    st.sidebar.caption(f"Actualizado: {st.session_state.updated_at.strftime('%d/%m/%Y %H:%M')}")
st.sidebar.caption(f"{len(df)} actividades cargadas")

if ultima_carga:
    with st.sidebar.expander("Historial de cargas", expanded=False):
        for carga in reversed(history["cargas"][-10:]):
            fecha = datetime.fromisoformat(carga["fecha"]).strftime("%d/%m/%Y %H:%M")
            st.markdown(
                f"**{fecha}** — {carga['archivo']}  \n"
                f"{carga['nuevas']} nuevas · {carga['modificadas']} modificadas · "
                f"{carga['sin_cambios']} sin cambios"
                + (f" · {carga['ausentes']} ausentes" if carga.get("ausentes") else "")
            )
            st.markdown("---")

# --------------------------------------------------------------------------
# Encabezado
# --------------------------------------------------------------------------

st.markdown('<div class="eyebrow">MDEP · Dirección de Riesgos y Aseguramiento Agropecuario</div>', unsafe_allow_html=True)
st.markdown("# Seguimiento — Plan de Contingencia Fenómeno El Niño")
st.markdown(
    '<div class="subtitle">Actividades planificadas por proceso GIRD, dependencia responsable '
    'y avance de ejecución presupuestaria.</div>',
    unsafe_allow_html=True,
)
if ultima_carga:
    fecha_carga = datetime.fromisoformat(ultima_carga["fecha"]).strftime("%d/%m/%Y %H:%M")
    st.caption(
        f"Última carga: **{fecha_carga}** ({ultima_carga['archivo']}) — "
        f"{ultima_carga['nuevas']} actividades nuevas, {ultima_carga['modificadas']} modificadas, "
        f"{ultima_carga['sin_cambios']} sin cambios."
    )
st.write("")

# --------------------------------------------------------------------------
# Filtros
# --------------------------------------------------------------------------

st.markdown("### Filtros")
f1, f2, f3, f4 = st.columns(4)

procesos = sorted([p for p in df["proceso_gird"].unique() if p]) if "proceso_gird" in df else []
instituciones = sorted([p for p in df["institucion_responsable"].unique() if p]) if "institucion_responsable" in df else []
estados = sorted([p for p in df["estado_actual"].unique() if p]) if "estado_actual" in df else []

sel_proceso = f1.multiselect("Proceso GIRD", procesos, placeholder="Todos", key="filter_proceso")
sel_institucion = f2.multiselect("Institución responsable", instituciones, placeholder="Todas", key="filter_institucion")

# Las opciones de Dependencia dependen de la(s) Institución(es) elegida(s), ya que
# cada dependencia pertenece a una sola institución responsable.
if sel_institucion and "institucion_responsable" in df.columns:
    dependencias_base = df[df["institucion_responsable"].isin(sel_institucion)]
else:
    dependencias_base = df
dependencias = sorted([p for p in dependencias_base["dependencia_nueva"].unique() if p]) if "dependencia_nueva" in df else []
if "filter_dependencia" in st.session_state:
    st.session_state.filter_dependencia = [
        d for d in st.session_state.filter_dependencia if d in dependencias
    ]
sel_dependencia = f3.multiselect("Dependencia", dependencias, placeholder="Todas", key="filter_dependencia")

sel_estado = f4.multiselect("Estado actual", estados, placeholder="Todos", key="filter_estado")

search = st.text_input("Buscar por código, acción o dependencia", key="filter_search")

filtered = df.copy()
if sel_proceso:
    filtered = filtered[filtered["proceso_gird"].isin(sel_proceso)]
if sel_institucion:
    filtered = filtered[filtered["institucion_responsable"].isin(sel_institucion)]
if sel_dependencia:
    filtered = filtered[filtered["dependencia_nueva"].isin(sel_dependencia)]
if sel_estado:
    filtered = filtered[filtered["estado_actual"].isin(sel_estado)]
if search:
    s = search.lower()
    haystack = (
        filtered.get("codigo", "").astype(str)
        + " " + filtered.get("accion_especifica", "").astype(str)
        + " " + filtered.get("dependencia_nueva", "").astype(str)
    ).str.lower()
    filtered = filtered[haystack.str.contains(re.escape(s), na=False)]

hay_filtros_activos = bool(sel_proceso or sel_institucion or sel_dependencia or sel_estado or search)
st.caption(f"{len(filtered)} de {len(df)} actividades")

st.write("")

# --------------------------------------------------------------------------
# KPIs
# --------------------------------------------------------------------------
# Reflejan los filtros elegidos arriba (si no hay filtros activos, equivalen al total).

total_actividades = len(filtered)
presupuesto_total = filtered["presupuesto_total"].sum(skipna=True) if "presupuesto_total" in filtered else 0
avance_promedio = filtered["porcentaje_avance"].mean(skipna=True) if "porcentaje_avance" in filtered else float("nan")
devengado_total = filtered["devengado"].sum(skipna=True) if "devengado" in filtered else 0
en_ejecucion = (filtered["estado_actual"] == "En ejecución").sum() if "estado_actual" in filtered else 0
finalizadas = filtered["estado_actual"].isin(["Finalizado", "Cerrado"]).sum() if "estado_actual" in filtered else 0

kpi_titulo = "### Resumen (filtrado)" if hay_filtros_activos else "### Resumen"
st.markdown(kpi_titulo)

c1, c2, c3, c4 = st.columns(4)
c1.metric("Actividades totales", total_actividades, f"{en_ejecucion} en ejecución · {finalizadas} finalizadas/cerradas")
c2.metric("Presupuesto total planificado", fmt_money(presupuesto_total))
c3.metric("Avance promedio", fmt_pct(avance_promedio))
c4.metric(
    "Devengado a la fecha",
    fmt_money(devengado_total),
    f"{devengado_total/presupuesto_total*100:.0f}% del presupuesto total" if presupuesto_total else None,
)

st.write("")

# --------------------------------------------------------------------------
# Pipeline GIRD
# --------------------------------------------------------------------------
# También refleja los filtros elegidos arriba.

st.markdown("### Proceso GIRD")
st.caption("Ciclo de gestión integral de riesgos — cantidad de actividades y presupuesto por etapa (según filtros).")

gird_cols = st.columns(5)
for i, name in enumerate(GIRD_ORDER):
    subset = filtered[filtered["proceso_gird"] == name] if "proceso_gird" in filtered else filtered.iloc[0:0]
    count = len(subset)
    budget = subset["presupuesto_total"].sum(skipna=True) if "presupuesto_total" in subset else 0
    color = GIRD_COLORS[name]
    with gird_cols[i]:
        st.markdown(
            f"""
            <div class="gird-card" style="background:{color};">
                <div class="gird-num">{i+1}</div>
                <div class="gird-name">{name}</div>
                <div class="gird-count">{count}</div>
                <div class="gird-count-label">actividades</div>
                <div class="gird-budget">{fmt_money(budget)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.write("")

# --------------------------------------------------------------------------
# Gráficos
# --------------------------------------------------------------------------

g1, g2 = st.columns([1.1, 1])

with g1:
    st.markdown("##### Presupuesto total vs. devengado por proceso GIRD")
    if "proceso_gird" in filtered.columns and not filtered.empty:
        by_proceso = (
            filtered.groupby("proceso_gird")[["presupuesto_total", "devengado"]]
            .sum()
            .reindex([g for g in GIRD_ORDER if g in filtered["proceso_gird"].unique()])
        )
    else:
        by_proceso = pd.DataFrame(columns=["presupuesto_total", "devengado"])

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=by_proceso.index, y=by_proceso["presupuesto_total"] if "presupuesto_total" in by_proceso else [],
        name="Presupuesto total", marker_color="#DCDCD2",
    ))
    fig.add_trace(go.Bar(
        x=by_proceso.index, y=by_proceso["devengado"] if "devengado" in by_proceso else [],
        name="Devengado", marker_color="#2D6E7E",
    ))
    fig.update_layout(
        barmode="overlay", margin=dict(l=0, r=10, t=10, b=10), height=280,
        xaxis_title=None, yaxis_title=None,
        plot_bgcolor="white", paper_bgcolor="white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
    )
    fig.update_yaxes(tickprefix="$", separatethousands=True, gridcolor="#EAEAE2")
    if by_proceso.empty:
        fig.add_annotation(text="Sin datos para graficar", showarrow=False, font=dict(color="#8B928E", size=13))
    st.plotly_chart(fig, use_container_width=True, key="chart_proceso_budget")

with g2:
    st.markdown("##### Actividades por estado actual")
    if "estado_actual" in filtered.columns and not filtered.empty:
        by_estado = filtered["estado_actual"].replace("", "Sin definir").value_counts()
    else:
        by_estado = pd.Series(dtype=int)

    colors = [ESTADO_COLORS.get(k, "#8B928E") for k in by_estado.index]
    fig2 = go.Figure(go.Pie(
        labels=by_estado.index, values=by_estado.values, hole=0.62,
        marker=dict(colors=colors, line=dict(color="white", width=2)),
    ))
    fig2.update_layout(margin=dict(l=0, r=0, t=10, b=10), height=280)
    if by_estado.empty:
        fig2.add_annotation(text="Sin datos para graficar", showarrow=False, font=dict(color="#8B928E", size=13))
    st.plotly_chart(fig2, use_container_width=True, key="chart_estado")

st.write("")

# --------------------------------------------------------------------------
# Dependencias: proceso GIRD y avance
# --------------------------------------------------------------------------

st.markdown("##### Actividades por dependencia y proceso GIRD")
st.caption(
    "Cada barra es una dependencia (nueva estructura Viceministerio); el color indica el "
    "proceso GIRD de sus actividades. Pasa el cursor para ver la dependencia antigua "
    "(estructura MAGP) equivalente. Se ajusta a los filtros elegidos arriba."
)

work = filtered.copy()
if "dependencia_nueva" in work.columns:
    work["dependencia_nueva"] = work["dependencia_nueva"].replace("", "Sin especificar")

dep_antigua_map = {}
if "dependencia_nueva" in work.columns and "dependencia_antigua" in work.columns and not work.empty:
    dep_antigua_map = (
        work.groupby("dependencia_nueva")["dependencia_antigua"]
        .agg(lambda s: ", ".join(sorted({v for v in s if v})) or "—")
        .to_dict()
    )

fig4 = go.Figure()
if "proceso_gird" in work.columns and "dependencia_nueva" in work.columns and not work.empty:
    dep_gird = work.groupby(["dependencia_nueva", "proceso_gird"]).size().unstack(fill_value=0)
    dep_order = dep_gird.sum(axis=1).sort_values(ascending=True).index
    dep_gird = dep_gird.reindex(dep_order)
    for gird in GIRD_ORDER:
        if gird not in dep_gird.columns:
            continue
        custom = [dep_antigua_map.get(d, "—") for d in dep_gird.index]
        fig4.add_trace(go.Bar(
            y=dep_gird.index, x=dep_gird[gird], name=gird, orientation="h",
            marker_color=GIRD_COLORS[gird], customdata=custom,
            hovertemplate=f"<b>%{{y}}</b><br>Antigua: %{{customdata}}<br>{gird}: %{{x}} actividades<extra></extra>",
        ))
    chart_height = max(280, 34 * len(dep_gird.index) + 90)
else:
    chart_height = 280

fig4.update_layout(
    barmode="stack", margin=dict(l=0, r=10, t=10, b=10), height=chart_height,
    xaxis_title=None, yaxis_title=None,
    plot_bgcolor="white", paper_bgcolor="white",
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
)
fig4.update_xaxes(gridcolor="#EAEAE2", dtick=1)
if not fig4.data:
    fig4.add_annotation(text="Sin datos para graficar", showarrow=False, font=dict(color="#8B928E", size=13))
st.plotly_chart(fig4, use_container_width=True, key="chart_dep_gird")

st.write("")

st.markdown("##### Avance promedio por dependencia")
st.caption("Promedio del % de avance de las actividades de cada dependencia (nueva estructura).")

if "porcentaje_avance" in work.columns and "dependencia_nueva" in work.columns and not work.empty:
    dep_avance = work.groupby("dependencia_nueva")["porcentaje_avance"].mean().dropna().sort_values()
else:
    dep_avance = pd.Series(dtype=float)

custom2 = [dep_antigua_map.get(d, "—") for d in dep_avance.index]
fig5 = go.Figure(go.Bar(
    x=(dep_avance.values * 100), y=dep_avance.index, orientation="h",
    marker_color="#2D6E7E", customdata=custom2,
    hovertemplate="<b>%{y}</b><br>Antigua: %{customdata}<br>Avance promedio: %{x:.0f}%<extra></extra>",
))
fig5.update_layout(
    margin=dict(l=0, r=10, t=10, b=10), height=max(280, 34 * len(dep_avance) + 90),
    xaxis_title=None, yaxis_title=None,
    plot_bgcolor="white", paper_bgcolor="white",
)
fig5.update_xaxes(ticksuffix="%", range=[0, 100], gridcolor="#EAEAE2")
if dep_avance.empty:
    fig5.add_annotation(text="Sin datos para graficar", showarrow=False, font=dict(color="#8B928E", size=13))
st.plotly_chart(fig5, use_container_width=True, key="chart_dep_avance")

st.write("")

# --------------------------------------------------------------------------
# Tabla + detalle
# --------------------------------------------------------------------------

st.markdown("### Actividades")

table_keys = ["codigo", "proceso_gird", "accion_especifica", "dependencia_nueva",
              "dependencia_antigua", "institucion_responsable", "estado_actual",
              "porcentaje_avance", "presupuesto_total", "ultima_actualizacion"]
available_cols = [c for c in table_keys if c in filtered.columns]
table_df = filtered[available_cols].rename(columns=COLUMN_LABELS).copy()
if "Avance (%)" in table_df:
    table_df["Avance (%)"] = table_df["Avance (%)"].apply(fmt_pct)
if "Última actualización" in table_df:
    table_df["Última actualización"] = table_df["Última actualización"].apply(fmt_datetime)

st.dataframe(
    table_df,
    use_container_width=True,
    hide_index=True,
    key="activities_table",
    column_config={
        "Presupuesto total ($)": st.column_config.NumberColumn(format="$%,.0f"),
    },
)

st.write("")
st.caption(
    "Dashboard generado a partir de la matriz de seguimiento del Plan de Contingencia El Niño. "
    "Sube una nueva versión desde la barra lateral (misma estructura de columnas) para actualizar los datos."
)


