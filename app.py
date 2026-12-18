import base64
import html
import io
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from supabase import Client, create_client

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL, BRANDING SERGEM Y HORA COLOMBIA (UTC-5)
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent


def _resolver_archivo(nombre: str) -> Path | None:
    for cand in [BASE_DIR / nombre, BASE_DIR / "assets" / nombre]:
        if cand.exists() and cand.is_file():
            return cand
    return None


def _img_a_data_uri(ruta: Path | None) -> str:
    if ruta is None or not ruta.exists():
        return ""
    ext = ruta.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    return f"data:{mime};base64,{base64.b64encode(ruta.read_bytes()).decode('utf-8')}"


RUTA_ICO = _resolver_archivo("sergem.ico")
RUTA_LOGO = _resolver_archivo("sergemLogo.png")

st.set_page_config(
    page_title="SERGEM | Control Operativo, Mallas y Liquidación",
    page_icon=str(RUTA_ICO) if RUTA_ICO else "🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

try:
    TZ_CO = ZoneInfo("America/Bogota")
except Exception:
    TZ_CO = timezone(timedelta(hours=-5))

FESTIVOS_CO = {
    "2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03",
    "2026-05-01", "2026-05-18", "2026-06-08", "2026-06-15", "2026-06-29",
    "2026-07-20", "2026-08-07", "2026-08-17", "2026-10-12", "2026-11-02",
    "2026-11-16", "2026-12-08", "2026-12-25",
    "2027-01-01", "2027-01-11", "2027-03-22", "2027-03-25", "2027-03-26",
    "2027-05-01", "2027-05-10", "2027-05-31", "2027-06-07", "2027-07-05",
    "2027-07-20", "2027-08-07", "2027-08-16", "2027-10-18", "2027-11-01",
    "2027-11-15", "2027-12-08", "2027-12-25",
}

DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
DIAS_ABR = ["L", "M", "X", "J", "V", "S", "D"]
TIPOS_NOVEDAD = ["TURNO", "APOYO", "DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO"]
ESTADOS_AUDITORIA = ["Pendiente", "Con Observación", "Ajustado", "Autorizado"]
ROLES_SISTEMA = ["admin_sergem", "jefe_zona", "encargado_punto", "auditor_cliente"]


def ahora_co() -> datetime:
    return datetime.now(TZ_CO)


def hoy_co() -> date:
    return ahora_co().date()


def _limpiar_txt(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


def _es_media_jornada(obs: str) -> bool:
    return "MEDIA JORNADA" in str(obs or "").upper()


def obtener_quincena_label(fecha_str: str) -> str:
    dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d")
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    rango = "01-15" if dt.day <= 15 else "16-31"
    return f"{rango} {meses[dt.month - 1]} {dt.year}"


# ==============================================================================
# 2. ESTILOS CORPORATIVOS SERGEM + MATRIZ VISUAL CON COLUMNAS FIJAS IZQ / DER
# ==============================================================================
st.markdown(
    """
    <style>
    #MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"],
    [data-testid="stStatusWidget"], .stDeployButton, div[data-testid="stAppDeployButton"] {
        display: none !important; visibility: hidden !important;
    }
    :root { color-scheme: light only; }
    .stApp { background-color: #F4F7FA !important; color: #1A202C !important; }
    .block-container {
        padding-top: 0.75rem !important;
        padding-bottom: 1rem !important;
        padding-left: 1.2rem !important;
        padding-right: 1.2rem !important;
        max-width: 100% !important;
    }
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] * { color: #1A202C !important; }
    h1, h2, h3, h4, p, label, .stMarkdown, .stCaption { color: #1A202C !important; }

    .sergem-header {
        background: #FFFFFF; border: 1px solid #DCE4EC; border-radius: 12px;
        overflow: hidden; margin-bottom: 0.75rem;
        box-shadow: 0 3px 10px rgba(15, 41, 66, 0.08);
    }
    .sergem-header-top {
        display: flex; align-items: center; justify-content: space-between;
        padding: 0.55rem 1.4rem; border-bottom: 3px solid #D32F2F; flex-wrap: wrap; gap: 0.75rem;
    }
    .sergem-header-top img { max-height: 48px; width: auto; object-fit: contain; }
    .sergem-header-title { flex: 1; text-align: center; min-width: 240px; }
    .sergem-header-title h2 { margin: 0 !important; color: #0F2942 !important; font-size: 1.18rem !important; font-weight: 800 !important; }
    .sergem-tag {
        display: inline-block; background: #F1F5F9; color: #0F2942 !important;
        font-size: 0.68rem; font-weight: 700; text-transform: uppercase;
        letter-spacing: 0.05em; padding: 2px 10px; border-radius: 999px;
        border: 1px solid #CBD5E1; margin-bottom: 2px;
    }
    .sergem-header-sub {
        background: linear-gradient(135deg, #0F2942 0%, #1E4E79 100%);
        padding: 0.45rem 1.4rem; display: flex; justify-content: space-between;
        align-items: center; flex-wrap: wrap; gap: 0.5rem;
    }
    .sergem-header-sub p { margin: 0 !important; color: #E2E8F0 !important; font-size: 0.82rem !important; }
    .badge-pill {
        display: inline-block; background: rgba(255,255,255,0.16);
        border: 1px solid rgba(255,255,255,0.35); color: #FFFFFF !important;
        padding: 2px 9px; border-radius: 20px; font-size: 0.72rem; font-weight: 600; margin-left: 5px;
    }
    .role-strip {
        background-color: #EBF8FF; border-left: 4px solid #1E4E79;
        padding: 0.5rem 0.9rem; border-radius: 8px; margin-bottom: 0.65rem;
        color: #1A365D !important; font-size: 0.86rem;
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF !important; border: 1px solid #E2E8F0 !important;
        border-left: 4px solid #1E4E79 !important; padding: 0.7rem 0.9rem !important;
        border-radius: 10px !important; box-shadow: 0 2px 6px rgba(0,0,0,0.04) !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] * { color: #0F2942 !important; font-weight: 700 !important; font-size: 1.3rem !important; }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px; background: #E2E8F0 !important; padding: 5px; border-radius: 10px; flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] { border-radius: 8px; padding: 6px 13px; font-weight: 600; font-size: 0.88rem; }
    .stTabs [aria-selected="true"] { background: #0F2942 !important; }
    .stTabs [aria-selected="true"] p { color: #FFFFFF !important; }
    button[kind="primary"], div[data-testid="stFormSubmitButton"] button, div[data-testid="stDownloadButton"] button {
        background-color: #0F2942 !important; border: 1px solid #0F2942 !important; color: #FFFFFF !important;
    }
    button[kind="primary"] *, div[data-testid="stFormSubmitButton"] button *, div[data-testid="stDownloadButton"] button * {
        color: #FFFFFF !important; font-weight: 600 !important;
    }

    /* ================= MATRIZ DE TURNOS CON PANELES FIJOS ================= */
    .malla-legend {
        display: flex; flex-wrap: wrap; gap: 8px; align-items: center;
        background: #FFFFFF; border: 1px solid #DCE4EC; border-radius: 10px;
        padding: 7px 12px; margin-bottom: 8px; font-size: 0.78rem;
    }
    .leg-item {
        display: inline-flex; align-items: center; gap: 5px; font-weight: 600; color: #1E293B;
    }
    .leg-dot {
        width: 12px; height: 12px; border-radius: 3px; display: inline-block; border: 1px solid rgba(0,0,0,0.12);
    }
    .malla-scroll-box {
        width: 100%;
        max-height: 68vh;
        min-height: 460px;
        overflow: auto;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        background: #FFFFFF;
        box-shadow: 0 3px 10px rgba(15, 41, 66, 0.07);
    }
    .malla-scroll-box.malla-tall {
        max-height: 78vh;
        min-height: 560px;
    }
    table.malla-tbl {
        border-collapse: separate;
        border-spacing: 0;
        width: max-content;
        min-width: 100%;
        font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
        font-size: 12px;
        color: #1A202C;
    }
    table.malla-tbl th, table.malla-tbl td {
        box-sizing: border-box;
        border-right: 1px solid #E2E8F0;
        border-bottom: 1px solid #E2E8F0;
        padding: 5px 6px;
        white-space: nowrap;
        vertical-align: middle;
    }
    table.malla-tbl thead th {
        position: sticky;
        top: 0;
        z-index: 20;
        background-color: #0F2942;
        color: #FFFFFF !important;
        font-weight: 700;
        text-align: center;
        font-size: 11.5px;
        height: 40px;
    }
    table.malla-tbl thead th.th-df {
        background-color: #991B1B !important;
        border-bottom: 2px solid #F87171;
    }
    table.malla-tbl thead th.th-tot {
        background-color: #1E4E79 !important;
    }
    table.malla-tbl tfoot td {
        position: sticky;
        bottom: 0;
        z-index: 20;
        background-color: #E2E8F0 !important;
        color: #0F2942 !important;
        font-weight: 700;
        text-align: center;
        border-top: 2px solid #0F2942;
    }

    /* Filas tipo cebra (blanco / gris) */
    table.malla-tbl tbody tr.r-odd td { background-color: #FFFFFF; }
    table.malla-tbl tbody tr.r-even td { background-color: #EEF2F6; }
    table.malla-tbl tbody tr:hover td { background-color: #E0F2FE !important; }

    /* Columnas fijas a la IZQUIERDA (Colaborador, Cédula, Ciudad) */
    .st-l1 {
        position: sticky; left: 0px; z-index: 12;
        width: 215px; min-width: 215px; max-width: 215px;
        overflow: hidden; text-overflow: ellipsis; text-align: left; font-weight: 600; color: #0F2942;
    }
    .st-l2 {
        position: sticky; left: 215px; z-index: 12;
        width: 96px; min-width: 96px; max-width: 96px;
        text-align: center; color: #334155; font-variant-numeric: tabular-nums;
    }
    .st-l3 {
        position: sticky; left: 311px; z-index: 12;
        width: 118px; min-width: 118px; max-width: 118px;
        overflow: hidden; text-overflow: ellipsis; text-align: left; color: #475569; font-size: 11px;
        box-shadow: 3px 0 6px -2px rgba(15, 41, 66, 0.20);
        border-right: 2px solid #94A3B8 !important;
    }
    table.malla-tbl thead th.st-l1,
    table.malla-tbl thead th.st-l2,
    table.malla-tbl thead th.st-l3,
    table.malla-tbl tfoot td.st-l1,
    table.malla-tbl tfoot td.st-l2,
    table.malla-tbl tfoot td.st-l3 { z-index: 30; }

    /* Columnas fijas a la DERECHA (Hrs, Ext, Noct, Dom/F, Desc) */
    .st-r1 {
        position: sticky; right: 230px; z-index: 12;
        width: 64px; min-width: 64px; max-width: 64px;
        text-align: center; font-weight: 700; color: #0F2942;
        box-shadow: -3px 0 6px -2px rgba(15, 41, 66, 0.20);
        border-left: 2px solid #94A3B8 !important;
    }
    .st-r2 {
        position: sticky; right: 172px; z-index: 12;
        width: 58px; min-width: 58px; max-width: 58px;
        text-align: center; font-weight: 600; color: #B45309;
    }
    .st-r3 {
        position: sticky; right: 114px; z-index: 12;
        width: 58px; min-width: 58px; max-width: 58px;
        text-align: center; font-weight: 600; color: #4338CA;
    }
    .st-r4 {
        position: sticky; right: 54px; z-index: 12;
        width: 60px; min-width: 60px; max-width: 60px;
        text-align: center; font-weight: 600; color: #991B1B;
    }
    .st-r5 {
        position: sticky; right: 0px; z-index: 12;
        width: 54px; min-width: 54px; max-width: 54px;
        text-align: center; font-weight: 700;
    }
    table.malla-tbl thead th.st-r1,
    table.malla-tbl thead th.st-r2,
    table.malla-tbl thead th.st-r3,
    table.malla-tbl thead th.st-r4,
    table.malla-tbl thead th.st-r5,
    table.malla-tbl tfoot td.st-r1,
    table.malla-tbl tfoot td.st-r2,
    table.malla-tbl tfoot td.st-r3,
    table.malla-tbl tfoot td.st-r4,
    table.malla-tbl tfoot td.st-r5 { z-index: 30; }

    /* Celdas de días y píldoras de color */
    td.day-cell {
        width: 98px; min-width: 98px; max-width: 112px;
        text-align: center; padding: 4px 4px !important;
    }
    .pill {
        display: block; padding: 3px 5px; border-radius: 6px;
        font-weight: 700; font-size: 11px; line-height: 1.25;
        border: 1px solid transparent; text-align: center;
    }
    .pill-sub {
        display: block; font-weight: 500; font-size: 9.5px; opacity: 0.85;
        overflow: hidden; text-overflow: ellipsis; max-width: 94px;
    }
    .p-am   { background: #DBEAFE; color: #1E40AF; border-color: #93C5FD; }
    .p-mid  { background: #D1FAE5; color: #065F46; border-color: #6EE7B7; }
    .p-pm   { background: #FEF3C7; color: #92400E; border-color: #FCD34D; }
    .p-apoyo{ background: #EDE9FE; color: #5B21B6; border-color: #C4B5FD; }
    .p-desc { background: #E2E8F0; color: #334155; border-color: #CBD5E1; }
    .p-vac  { background: #CFFAFE; color: #155E75; border-color: #67E8F9; }
    .p-inc  { background: #FEE2E2; color: #991B1B; border-color: #FCA5A5; }
    .p-perm { background: #FCE7F3; color: #9D174D; border-color: #F9A8D4; }
    .desc-alert { background: #FEE2E2 !important; color: #991B1B !important; }
    .desc-ok    { color: #166534 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)


def render_header(mostrar_badges: bool = True):
    uri_logo = _img_a_data_uri(RUTA_LOGO)
    logo_html = (
        f'<img src="{uri_logo}" alt="SERGEM Mensajería S.A.S.">'
        if uri_logo
        else '<span style="font-weight:800;color:#D32F2F;font-size:1.3rem;">SERGEM S.A.S.</span>'
    )
    badges_html = ""
    if mostrar_badges:
        badges_html = (
            '<div>'
            '<span class="badge-pill">🗄️ PostgreSQL / Supabase</span>'
            '<span class="badge-pill">⏱️ Jornada 7h / 3.5h</span>'
            '<span class="badge-pill">🌙 Nocturnas 7pm-6am</span>'
            '</div>'
        )
    html_hdr = (
        '<div class="sergem-header">'
        '<div class="sergem-header-top">'
        f'<div>{logo_html}</div>'
        '<div class="sergem-header-title">'
        '<div class="sergem-tag">Plataforma Nacional &bull; Operaciones y Automatización</div>'
        '<h2>Control de Mallas, Asistencia, Nómina y Facturación</h2>'
        '</div>'
        '<div style="width:90px;"></div>'
        '</div>'
        '<div class="sergem-header-sub">'
        '<p>Gestión unificada para Coordinadores de Zona, Encargados de Punto, Mensajeros, Auditoría y Dirección.</p>'
        f'{badges_html}'
        '</div>'
        '</div>'
    )
    st.markdown(html_hdr, unsafe_allow_html=True)


# ==============================================================================
# 3. CONEXIÓN A SUPABASE
# ==============================================================================
@st.cache_resource
def obtener_sb() -> Client | None:
    url = st.secrets.get("SUPABASE_URL", "").strip()
    key = st.secrets.get("SUPABASE_KEY", "").strip()
    if not url or not key:
        return None
    return create_client(url, key)


def leer_sb(tabla: str) -> tuple[bool, pd.DataFrame, str]:
    sb = obtener_sb()
    if sb is None:
        return False, pd.DataFrame(), "Faltan SUPABASE_URL y SUPABASE_KEY en Secrets."
    try:
        all_rows = []
        offset = 0
        page_size = 1000
        while True:
            res = sb.table(tabla).select("*").range(offset, offset + page_size - 1).execute()
            batch = res.data or []
            all_rows.extend(batch)
            if len(batch) < page_size:
                break
            offset += page_size
        return True, pd.DataFrame(all_rows), "OK"
    except Exception as exc:
        return False, pd.DataFrame(), str(exc)


def insertar_sb(tabla: str, fila: dict) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table(tabla).insert(fila).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def upsert_sb(tabla: str, filas: list[dict], on_conflict: str) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table(tabla).upsert(filas, on_conflict=on_conflict).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def actualizar_registro_sb(id_reg: str, campos: dict) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("registros_diarios").update(campos).eq("id_reg", id_reg).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def cargar_todo(mostrar_toast: bool = False):
    errores = []
    for k, tabla in [
        ("df_personal", "personal"),
        ("df_cencos", "cencos_tarifas"),
        ("df_malla", "malla_programacion"),
        ("df_registros", "registros_diarios"),
        ("df_usuarios", "usuarios_sistema"),
    ]:
        ok, df, err = leer_sb(tabla)
        if ok:
            st.session_state[k] = df
        else:
            st.session_state.setdefault(k, pd.DataFrame())
            errores.append(f"{tabla}: {err}")

    ok_g, df_g, _ = leer_sb("prefactura_glosas")
    st.session_state["df_glosas"] = df_g if ok_g else pd.DataFrame()
    st.session_state["tabla_glosas_ok"] = ok_g

    st.session_state.db_conectada = len(errores) == 0
    st.session_state.db_error = " | ".join(errores)
    st.session_state.ultima_sincro = ahora_co().strftime("%I:%M:%S %p")
    st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
    if mostrar_toast and st.session_state.db_conectada:
        st.toast("Datos sincronizados con Supabase.", icon="☁️")


if "auth" not in st.session_state:
    st.session_state.auth = {
        "autenticado": False, "rol": None, "nombre": None,
        "cedula": None, "ciudad": "Todas", "cenco": "Todos",
    }
if "jornada_base" not in st.session_state:
    st.session_state.jornada_base = 7.0
if "modo_compacto" not in st.session_state:
    st.session_state.modo_compacto = False
if "db_conectada" not in st.session_state:
    cargar_todo(False)


# ==============================================================================
# 4. MOTOR DE CÁLCULO (LÓGICA DE JORNADA, PREFACTURA Y NÓMINA)
# ==============================================================================
def _solap_min(i1: datetime, f1: datetime, i2: datetime, f2: datetime) -> float:
    return max(0.0, (min(f1, f2) - max(i1, i2)).total_seconds() / 60.0)


def calcular_jornada(
    fecha_op: date,
    h_ing: time,
    h_sa: time | None,
    h_ra: time | None,
    h_sal: time,
    jornada_base: float = 7.0,
    sin_almuerzo: bool = False,
    media_jornada: bool = False,
) -> dict:
    dt_ing = datetime.combine(fecha_op, h_ing)
    dt_sal = datetime.combine(fecha_op, h_sal)
    if dt_sal < dt_ing:
        dt_sal += timedelta(days=1)

    es_derecho = sin_almuerzo or media_jornada or (h_sa is None) or (h_ra is None) or (h_sa == h_ra)
    base_ef = round(jornada_base / 2.0, 2) if media_jornada else float(jornada_base)

    if es_derecho:
        min_alm = 0.0
        tramos = [(dt_ing, dt_sal)]
    else:
        dt_sa = datetime.combine(fecha_op, h_sa)
        dt_ra = datetime.combine(fecha_op, h_ra)
        if dt_sa < dt_ing:
            dt_sa += timedelta(days=1)
        if dt_ra < dt_sa:
            dt_ra += timedelta(days=1)
        min_alm = max(0.0, (dt_ra - dt_sa).total_seconds() / 60.0)
        tramos = [(dt_ing, dt_sa), (dt_ra, dt_sal)]

    min_brutos = max(0.0, (dt_sal - dt_ing).total_seconds() / 60.0)
    h_netas = round(max(0.0, (min_brutos - min_alm) / 60.0), 2)

    f_str = fecha_op.strftime("%Y-%m-%d")
    dia_sem = DIAS_ES[fecha_op.weekday()]
    es_df = (fecha_op.weekday() == 6) or (f_str in FESTIVOS_CO)
    tipo_dia = "Domingo / Festivo" if es_df else "Ordinario"

    if es_df:
        h_ext = round(max(0.0, h_netas - base_ef), 2)
        h_df = h_netas
    else:
        h_ext = round(h_netas - base_ef, 2)
        h_df = 0.0

    ventanas_noc = [
        (datetime.combine(fecha_op - timedelta(days=1), time(19, 0)), datetime.combine(fecha_op, time(6, 0))),
        (datetime.combine(fecha_op, time(19, 0)), datetime.combine(fecha_op + timedelta(days=1), time(6, 0))),
    ]
    min_noc = sum(_solap_min(ti, tf, ni, nf) for ti, tf in tramos if tf > ti for ni, nf in ventanas_noc)

    return {
        "dia_semana": dia_sem,
        "tipo_dia": tipo_dia,
        "es_dom_fest": es_df,
        "base_efectiva": base_ef,
        "min_almuerzo": int(round(min_alm)),
        "horas_netas": h_netas,
        "horas_extras": h_ext,
        "horas_dom_fest": h_df,
        "horas_nocturnas": round(min_noc / 60.0, 2),
    }


def _calcular_horas_prog(fecha_str: str, h_ini, h_fin, tipo_nov: str) -> dict:
    if str(tipo_nov).upper() not in ("TURNO", "APOYO") or not h_ini or not h_fin:
        return {"hrs": 0.0, "ext": 0.0, "noc": 0.0, "df": 0.0}
    try:
        f_dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d").date()
        t_i = datetime.strptime(str(h_ini)[:5], "%H:%M").time()
        t_f = datetime.strptime(str(h_fin)[:5], "%H:%M").time()
        calc = calcular_jornada(f_dt, t_i, None, None, t_f, st.session_state.jornada_base, sin_almuerzo=True)
        return {
            "hrs": calc["horas_netas"],
            "ext": max(0.0, calc["horas_extras"]),
            "noc": calc["horas_nocturnas"],
            "df": calc["horas_dom_fest"],
        }
    except Exception:
        return {"hrs": 0.0, "ext": 0.0, "noc": 0.0, "df": 0.0}


def _clase_color_turno(nov: str, hi: str) -> str:
    nov_u = str(nov or "").upper()
    if nov_u == "DESCANSO":
        return "p-desc"
    if nov_u == "VACACIONES":
        return "p-vac"
    if nov_u == "INCAPACIDAD":
        return "p-inc"
    if nov_u == "PERMISO":
        return "p-perm"
    if nov_u == "APOYO":
        return "p-apoyo"
    try:
        hora = int(str(hi)[:2])
        if hora < 10:
            return "p-am"
        if hora < 12:
            return "p-mid"
        return "p-pm"
    except Exception:
        return "p-am"


def construir_prefactura_desde_aprobados(df_reg: pd.DataFrame, df_cencos: pd.DataFrame, df_glosas: pd.DataFrame) -> pd.DataFrame:
    if df_reg.empty:
        return pd.DataFrame()
    aprob = df_reg[df_reg["validacion"] == "Aprobado"].copy()
    if aprob.empty:
        return pd.DataFrame()

    aprob["fecha"] = aprob["fecha"].astype(str).str[:10]
    aprob["quincena"] = aprob["fecha"].apply(obtener_quincena_label)
    j_base = float(st.session_state.get("jornada_base", 7.0))

    filas = []
    for (q, emp, cc, pv, ciu, ced, mens, veh), g in aprob.groupby(
        ["quincena", "empresa_cliente", "cenco", "punto_venta", "ciudad", "cedula", "mensajero", "vehiculo"]
    ):
        cant_dias = 0.0
        for _, gf in g.groupby("fecha"):
            pesos = gf["observacion_soporte"].apply(lambda o: 0.5 if _es_media_jornada(o) else 1.0)
            cant_dias += min(1.0, float(pesos.sum()))
        cant_dias = round(cant_dias, 2)

        dias_lista = ",".join(str(d) for d in sorted(g["dia"].unique().tolist()))
        g_ord = g[g["tipo_dia"] != "Domingo / Festivo"]
        g_df = g[g["tipo_dia"] == "Domingo / Festivo"]

        dias_df = int(g_df["fecha"].nunique())
        horas_df = round(float(g_df["horas_netas"].sum()), 2)

        bal_ord = 0.0
        if not g_ord.empty:
            bases = g_ord["observacion_soporte"].apply(lambda o: round(j_base / 2.0, 2) if _es_media_jornada(o) else j_base)
            bal_ord = round(float((g_ord["horas_netas"] - bases).sum()), 2)
        he_pagar = max(0.0, bal_ord)

        t_dia = t_he = t_df_fija = t_df_h = t_h_base = 0.0
        if not df_cencos.empty:
            mt = df_cencos[df_cencos["cenco"].astype(str).str.strip() == str(cc).strip()]
            if not mt.empty:
                t_dia = float(mt.iloc[0].get("tarifa_dia") or 0)
                t_he = float(mt.iloc[0].get("valor_hora_extra") or 0)
                t_df_fija = float(mt.iloc[0].get("tarifa_fija_dom_fest") or 0)
                t_df_h = float(mt.iloc[0].get("valor_hora_recargo_df") or 0)
                t_h_base = float(mt.iloc[0].get("valor_hora_base") or 0)

        if t_dia == 0 and t_h_base > 0:
            val_liq = int(round(float(g["horas_netas"].sum()) * t_h_base))
        else:
            val_liq = int(round(cant_dias * t_dia + he_pagar * t_he + dias_df * t_df_fija + horas_df * t_df_h))

        obs_cli, resp_sg, est_aud = "", "Liquidado desde marcaciones aprobadas.", "Pendiente"
        if not df_glosas.empty:
            mg = df_glosas[
                (df_glosas["quincena"].astype(str) == str(q))
                & (df_glosas["cenco"].astype(str) == str(cc))
                & (df_glosas["cedula"].astype(str) == str(ced))
            ]
            if not mg.empty:
                obs_cli = str(mg.iloc[0].get("obs_cliente") or "")
                resp_sg = str(mg.iloc[0].get("resp_sergem") or resp_sg)
                est_aud = str(mg.iloc[0].get("estado_auditoria") or "Pendiente")

        filas.append({
            "Quincena": q, "Cliente": emp, "CENCO": cc, "Punto de Venta": pv,
            "Ciudad": ciu, "Cédula": ced, "Mensajero": mens, "Vehículo": veh,
            "Días": dias_lista, "Cant. Días": cant_dias, "Horas Extras": he_pagar,
            "Días Dom/Fest": dias_df, "Horas Dom/Fest": horas_df,
            "Valor Liquidado ($)": val_liq,
            "Observación Cliente": obs_cli, "Respuesta SERGEM": resp_sg,
            "Estado Auditoría": est_aud,
        })
    return pd.DataFrame(filas)


def generar_excel_estilizado(hojas: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for nombre, df_h in hojas.items():
            if df_h is not None and not df_h.empty:
                df_h.to_excel(writer, index=False, sheet_name=nombre[:31], startrow=1)
        wb = writer.book
        navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
        thin = Border(
            left=Side(style="thin", color="CBD5E0"), right=Side(style="thin", color="CBD5E0"),
            top=Side(style="thin", color="CBD5E0"), bottom=Side(style="thin", color="CBD5E0"),
        )
        for ws in wb.worksheets:
            for c_i in range(1, ws.max_column + 1):
                cell = ws.cell(row=2, column=c_i)
                cell.fill = navy
                cell.font = Font(color="FFFFFF", bold=True, size=10)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = thin
                ws.column_dimensions[get_column_letter(c_i)].width = 18
            ws.freeze_panes = "A3"
    return buf.getvalue()


# ==============================================================================
# 5. PANTALLA DE LOGIN
# ==============================================================================
def render_login():
    render_header(mostrar_badges=False)
    if not st.session_state.get("db_conectada", False):
        st.error(f"⚠️ Sin conexión a Supabase: {st.session_state.get('db_error', '')}")
        return

    _, col_m, _ = st.columns([1, 1.35, 1])
    with col_m:
        st.markdown("### 🔐 Iniciar Sesión")
        perfil = st.selectbox(
            "Tipo de acceso:",
            [
                "👷 Mensajero (Marcación y Programación)",
                "📋 Gestión / Jefe de Zona / Encargado de Punto / Auditor",
            ],
        )
        if perfil.startswith("👷"):
            with st.form("f_login_m"):
                ced_in = st.text_input("Cédula (sin puntos):")
                pin_in = st.text_input("PIN personal (4 dígitos):", type="password")
                if st.form_submit_button("Ingresar a mi Portal", type="primary", use_container_width=True):
                    ced_c, pin_c = _limpiar_txt(ced_in), _limpiar_txt(pin_in)
                    df_p = st.session_state.get("df_personal", pd.DataFrame())
                    m = (
                        df_p[(df_p["cedula"].astype(str).str.strip() == ced_c) & (df_p["pin"].astype(str).str.strip() == pin_c)]
                        if not df_p.empty else pd.DataFrame()
                    )
                    if m.empty:
                        st.error("Cédula o PIN incorrectos.")
                    elif str(m.iloc[0].get("estado", "Activo")) != "Activo":
                        st.warning("El colaborador no está Activo.")
                    else:
                        r = m.iloc[0]
                        st.session_state.auth = {
                            "autenticado": True, "rol": "mensajero", "nombre": r["nombre_completo"],
                            "cedula": _limpiar_txt(r["cedula"]), "ciudad": r.get("ciudad", ""), "cenco": r.get("cenco_base", ""),
                        }
                        st.rerun()
        else:
            with st.form("f_login_adm"):
                u_in = st.text_input("Usuario:", placeholder="Ej. yesenia.beltran, julieth.hernandez, medellin")
                p_in = st.text_input("Contraseña:", type="password")
                if st.form_submit_button("Ingresar al Panel", type="primary", use_container_width=True):
                    df_u = st.session_state.get("df_usuarios", pd.DataFrame())
                    m = (
                        df_u[
                            (df_u["usuario"].astype(str).str.strip().str.lower() == u_in.strip().lower())
                            & (df_u["clave"].astype(str).str.strip() == p_in.strip())
                            & (df_u["estado"].astype(str).str.strip() == "Activo")
                        ]
                        if not df_u.empty else pd.DataFrame()
                    )
                    if m.empty:
                        st.error("Usuario o contraseña inválidos.")
                    else:
                        r = m.iloc[0]
                        st.session_state.auth = {
                            "autenticado": True, "rol": r["rol"], "nombre": r["nombre_mostrar"],
                            "cedula": None, "ciudad": r.get("ciudad_asignada", "Todas"), "cenco": r.get("cenco_asignado", "Todos"),
                        }
                        st.rerun()


# ==============================================================================
# 6. VISTA MENSAJERO: MARCACIÓN + RESUMEN DE SU PROGRAMACIÓN EN CALENDARIO
# ==============================================================================
def render_vista_mensajero():
    auth = st.session_state.auth
    ced = _limpiar_txt(auth["cedula"])
    st.markdown(
        f'<div class="role-strip">👷 <b>{html.escape(auth["nombre"])}</b> | Cédula: <b>{ced}</b> | Ciudad base: <b>{html.escape(str(auth["ciudad"]))}</b></div>',
        unsafe_allow_html=True,
    )

    tab_marc, tab_prog = st.tabs(["⏱️ 1. Registrar Turno del Día", "📅 2. Mi Programación y Mis Turnos"])

    with tab_marc:
        fecha_op = st.date_input("Fecha del turno:", value=hoy_co(), max_value=hoy_co(), key="m_fecha_op")
        f_str = fecha_op.strftime("%Y-%m-%d")

        df_malla = st.session_state.get("df_malla", pd.DataFrame())
        malla_hoy = (
            df_malla[
                (df_malla["cedula"].astype(str).str.strip() == ced)
                & (df_malla["fecha"].astype(str).str[:10] == f_str)
            ].copy()
            if not df_malla.empty else pd.DataFrame()
        )

        if malla_hoy.empty:
            st.warning(f"🔒 No tienes turno programado en la malla para el **{f_str}**. Consulta tu programación en la pestaña 2.")
        else:
            novs = malla_hoy["tipo_novedad"].astype(str).str.upper().tolist()
            if all(n in ("DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO") for n in novs):
                st.info(f"📅 Hoy figuras programado como **{', '.join(novs)}**. No aplica marcación.")
            else:
                b_turno = malla_hoy[malla_hoy["tipo_novedad"].astype(str).str.upper().isin(["TURNO", "APOYO"])]
                opciones = {
                    f"Bloque {r['bloque']} | {r['empresa_cliente']} - {r['punto_venta']} (CENCO {r['cenco']}) [{r['tipo_novedad']}]": r
                    for _, r in b_turno.iterrows()
                }
                b_sel = opciones[st.selectbox("Asignación programada:", list(opciones.keys()))]

                modalidad = st.selectbox(
                    "⏱️ Modalidad de jornada:",
                    [
                        "Jornada Completa (con almuerzo)",
                        "Jornada Completa — Turno derecho (sin almuerzo)",
                        "Media Jornada AM (0.5 día — sin almuerzo)",
                        "Media Jornada PM (0.5 día — sin almuerzo)",
                    ],
                )
                es_mj_am = modalidad.startswith("Media Jornada AM")
                es_mj_pm = modalidad.startswith("Media Jornada PM")
                es_mj = es_mj_am or es_mj_pm
                turno_der = es_mj or ("Turno derecho" in modalidad)

                def_in = time(8, 0) if es_mj_am else (time(14, 0) if es_mj_pm else time(7, 0))
                def_out = time(11, 30) if es_mj_am else (time(17, 30) if es_mj_pm else time(16, 30))

                if turno_der:
                    c1, c2 = st.columns(2)
                    h_ing = c1.time_input("Hora Ingreso:", value=def_in)
                    h_sal = c2.time_input("Salida Turno:", value=def_out)
                    h_sa, h_ra = None, None
                else:
                    c1, c2, c3, c4 = st.columns(4)
                    h_ing = c1.time_input("Ingreso:", value=def_in)
                    h_sa = c2.time_input("Salida Almuerzo:", value=time(12, 0))
                    h_ra = c3.time_input("Regreso Almuerzo:", value=time(13, 0))
                    h_sal = c4.time_input("Salida Turno:", value=def_out)

                calc = calcular_jornada(
                    fecha_op, h_ing, h_sa, h_ra, h_sal,
                    st.session_state.jornada_base, sin_almuerzo=turno_der, media_jornada=es_mj,
                )
                st.info(
                    f"📅 **{calc['dia_semana']} ({calc['tipo_dia']})** | Netas: **{calc['horas_netas']:.2f} h** | "
                    f"Extras/Balance (base {calc['base_efectiva']:.1f}h): **{calc['horas_extras']:.2f} h** | "
                    f"Nocturnas (7pm-6am): **{calc['horas_nocturnas']:.2f} h**"
                )
                obs = st.text_input("Observación / Soporte:", placeholder="Ej. Sin novedad o apoyo en ruta")

                if st.button("✅ Registrar Marcación", type="primary"):
                    df_pers = st.session_state.get("df_personal", pd.DataFrame())
                    mp = df_pers[df_pers["cedula"].astype(str).str.strip() == ced] if not df_pers.empty else pd.DataFrame()
                    veh = str(mp.iloc[0].get("vehiculo", "Moto")) if not mp.empty else "Moto"
                    df_reg = st.session_state.get("df_registros", pd.DataFrame())
                    id_reg = f"REG-{ahora_co().strftime('%Y%m%d')}-{(len(df_reg) + 1):04d}"

                    pref = "[MEDIA JORNADA AM] " if es_mj_am else ("[MEDIA JORNADA PM] " if es_mj_pm else "")
                    fila = {
                        "id_reg": id_reg, "fecha": f_str, "dia": fecha_op.day,
                        "dia_semana": calc["dia_semana"], "tipo_dia": calc["tipo_dia"],
                        "empresa_cliente": str(b_sel["empresa_cliente"]), "cenco": str(b_sel["cenco"]),
                        "punto_venta": str(b_sel["punto_venta"]), "ciudad": str(b_sel["ciudad"]),
                        "cedula": ced, "mensajero": auth["nombre"], "vehiculo": veh,
                        "ingreso": h_ing.strftime("%H:%M:%S"),
                        "salida_almuerzo": "00:00:00" if turno_der else h_sa.strftime("%H:%M:%S"),
                        "regreso_almuerzo": "00:00:00" if turno_der else h_ra.strftime("%H:%M:%S"),
                        "salida_turno": h_sal.strftime("%H:%M:%S"),
                        "horas_netas": calc["horas_netas"], "horas_extras": calc["horas_extras"],
                        "horas_dom_fest": calc["horas_dom_fest"], "horas_nocturnas": calc["horas_nocturnas"],
                        "es_cambio_malla": False, "validacion": "Pendiente Aprobación",
                        "observacion_soporte": (pref + (obs.strip() or "Sin novedad")).strip(),
                    }
                    ok, err = insertar_sb("registros_diarios", fila)
                    if ok:
                        cargar_todo(False)
                        st.success(f"✅ Marcación {id_reg} guardada correctamente.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err}")

    with tab_prog:
        st.subheader("📅 Mi Resumen de Programación")
        hoy = hoy_co()
        lunes_sem = hoy - timedelta(days=hoy.weekday())
        cf1, cf2 = st.columns(2)
        m_ini = cf1.date_input("Desde:", value=lunes_sem, key="mp_ini")
        m_fin = cf2.date_input("Hasta:", value=lunes_sem + timedelta(days=13), key="mp_fin")

        df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
        if not df_m.empty:
            df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
            mi_malla = df_m[
                (df_m["cedula"].astype(str).str.strip() == ced)
                & (df_m["fecha"] >= m_ini.strftime("%Y-%m-%d"))
                & (df_m["fecha"] <= m_fin.strftime("%Y-%m-%d"))
            ].sort_values(by="fecha")

            if mi_malla.empty:
                st.info("No tienes turnos programados en el rango de fechas seleccionado.")
            else:
                turnos_n = int(mi_malla["tipo_novedad"].isin(["TURNO", "APOYO"]).sum())
                desc_n = int((mi_malla["tipo_novedad"] == "DESCANSO").sum())
                hrs_p = sum(
                    _calcular_horas_prog(r["fecha"], r.get("hora_prog_inicio"), r.get("hora_prog_fin"), r.get("tipo_novedad"))["hrs"]
                    for _, r in mi_malla.iterrows()
                )
                km1, km2, km3 = st.columns(3)
                km1.metric("📅 Turnos Programados", f"{turnos_n}")
                km2.metric("🛌 Descansos", f"{desc_n}")
                km3.metric("⏱️ Carga Horaria Prog.", f"{hrs_p:.1f} h")

                mi_malla["Día"] = mi_malla["fecha"].apply(lambda x: DIAS_ES[datetime.strptime(x, "%Y-%m-%d").weekday()])
                cols_m = ["fecha", "Día", "tipo_novedad", "punto_venta", "empresa_cliente", "hora_prog_inicio", "hora_prog_fin", "observacion_malla"]
                st.dataframe(mi_malla[cols_m], use_container_width=True, hide_index=True)

        st.markdown("### 📋 Mis Marcaciones Registradas")
        df_r = st.session_state.get("df_registros", pd.DataFrame())
        if not df_r.empty:
            mis_r = df_r[df_r["cedula"].astype(str).str.strip() == ced].sort_values(by="fecha", ascending=False)
            if not mis_r.empty:
                st.dataframe(
                    mis_r[["fecha", "dia_semana", "punto_venta", "ingreso", "salida_turno", "horas_netas", "horas_extras", "validacion", "observacion_soporte"]],
                    use_container_width=True, hide_index=True,
                )
            else:
                st.info("Aún no has registrado marcaciones.")


# ==============================================================================
# 7. MATRIZ DE PROGRAMACIÓN VISUAL (COLORIZADA + PANELES FIJOS IZQ / DER)
# ==============================================================================
def _render_matriz_html(df_rango: pd.DataFrame, fechas_rango: list[str], alto_expandido: bool = False):
    legend_html = (
        '<div class="malla-legend">'
        '<span class="leg-item"><span class="leg-dot" style="background:#DBEAFE;border-color:#93C5FD;"></span>Mañana (&lt;10h)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#D1FAE5;border-color:#6EE7B7;"></span>Intermedio (10h-11h)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#FEF3C7;border-color:#FCD34D;"></span>Tarde (&ge;12h)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#EDE9FE;border-color:#C4B5FD;"></span>Apoyo</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#E2E8F0;border-color:#CBD5E1;"></span>Descanso (DESC)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#CFFAFE;border-color:#67E8F9;"></span>Vacaciones (VAC)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#FEE2E2;border-color:#FCA5A5;"></span>Incapacidad (INC)</span>'
        '<span class="leg-item"><span class="leg-dot" style="background:#FCE7F3;border-color:#F9A8D4;"></span>Permiso (PERM)</span>'
        '<span style="margin-left:auto;color:#475569;font-size:0.75rem;">💡 Pasa el cursor sobre un turno para ver sede y observación completa</span>'
        '</div>'
    )

    th_days = []
    for fs in fechas_rango:
        dt_d = datetime.strptime(fs, "%Y-%m-%d").date()
        es_df = (dt_d.weekday() == 6) or (fs in FESTIVOS_CO)
        cls_df = " th-df" if es_df else ""
        th_days.append(
            f'<th class="day-cell{cls_df}">{DIAS_ABR[dt_d.weekday()]} {dt_d.day:02d}'
            f'<br><span style="font-weight:400;font-size:10px;opacity:0.85;">{fs[5:7]}/{fs[8:10]}</span></th>'
        )

    thead = (
        '<thead><tr>'
        '<th class="st-l1">Colaborador</th>'
        '<th class="st-l2">Cédula</th>'
        '<th class="st-l3">Ciudad</th>'
        + "".join(th_days)
        + '<th class="th-tot st-r1">Hrs Prog</th>'
        '<th class="th-tot st-r2">Ext</th>'
        '<th class="th-tot st-r3">Noct</th>'
        '<th class="th-tot st-r4">Dom/F</th>'
        '<th class="th-tot st-r5">Desc</th>'
        '</tr></thead>'
    )

    cobertura_dia = {fs: 0 for fs in fechas_rango}
    rows_html = []
    grupos = list(df_rango.groupby(["ciudad", "mensajero", "cedula"]))

    for idx_row, ((ciu, nom, ced), g) in enumerate(grupos):
        cls_zebra = "r-odd" if idx_row % 2 == 0 else "r-even"
        tot_hrs = tot_ext = tot_noc = tot_df = 0.0
        cnt_desc = 0
        cnt_turnos = 0

        mapa_dia = {r["fecha"]: r for _, r in g.iterrows()}
        day_tds = []
        for fs in fechas_rango:
            if fs in mapa_dia:
                r = mapa_dia[fs]
                nov = str(r.get("tipo_novedad", "")).upper()
                hi = str(r.get("hora_prog_inicio") or "")[:5]
                hf = str(r.get("hora_prog_fin") or "")[:5]
                pv = str(r.get("punto_venta") or "").strip()
                obs_m = str(r.get("observacion_malla") or "").strip()
                tooltip = html.escape(f"{nom} | {fs} | {nov} | {pv} | {hi}-{hf} | {obs_m}")
                cls_pill = _clase_color_turno(nov, hi)

                if nov in ("TURNO", "APOYO"):
                    cobertura_dia[fs] += 1
                    cnt_turnos += 1
                    etq = f"{hi}-{hf}" if (hi and hf) else nov
                    pv_corto = html.escape(pv[:14]) if pv else ""
                    sub_html = f'<span class="pill-sub">{pv_corto}</span>' if pv_corto else ""
                    day_tds.append(f'<td class="day-cell" title="{tooltip}"><span class="pill {cls_pill}">{html.escape(etq)}{sub_html}</span></td>')
                    c_h = _calcular_horas_prog(fs, hi, hf, nov)
                    tot_hrs += c_h["hrs"]
                    tot_ext += c_h["ext"]
                    tot_noc += c_h["noc"]
                    tot_df += c_h["df"]
                else:
                    cod = "DESC" if nov == "DESCANSO" else ("VAC" if nov == "VACACIONES" else ("INC" if nov == "INCAPACIDAD" else nov[:4]))
                    if nov == "DESCANSO":
                        cnt_desc += 1
                    day_tds.append(f'<td class="day-cell" title="{tooltip}"><span class="pill {cls_pill}">{cod}</span></td>')
            else:
                day_tds.append('<td class="day-cell"></td>')

        cls_desc = " desc-alert" if (cnt_turnos >= 6 and cnt_desc == 0) else " desc-ok"
        rows_html.append(
            f'<tr class="{cls_zebra}">'
            f'<td class="st-l1" title="{html.escape(str(nom))}">{html.escape(str(nom))}</td>'
            f'<td class="st-l2">{html.escape(str(ced))}</td>'
            f'<td class="st-l3" title="{html.escape(str(ciu))}">{html.escape(str(ciu))}</td>'
            + "".join(day_tds)
            + f'<td class="st-r1">{tot_hrs:.1f}</td>'
            f'<td class="st-r2">{tot_ext:.1f}</td>'
            f'<td class="st-r3">{tot_noc:.1f}</td>'
            f'<td class="st-r4">{tot_df:.1f}</td>'
            f'<td class="st-r5{cls_desc}">{cnt_desc}</td>'
            '</tr>'
        )

    tfoot_days = "".join(f'<td class="day-cell">{cobertura_dia[fs]}</td>' for fs in fechas_rango)
    tfoot = (
        '<tfoot><tr>'
        f'<td class="st-l1">COBERTURA ACTIVA ({len(grupos)} pers.)</td>'
        '<td class="st-l2">—</td>'
        '<td class="st-l3">En turno / día</td>'
        + tfoot_days
        + '<td class="st-r1">—</td><td class="st-r2">—</td><td class="st-r3">—</td><td class="st-r4">—</td><td class="st-r5">—</td>'
        '</tr></tfoot>'
    )

    cls_box = "malla-scroll-box malla-tall" if alto_expandido else "malla-scroll-box"
    st.markdown(legend_html + f'<div class="{cls_box}"><table class="malla-tbl">{thead}<tbody>{"".join(rows_html)}</tbody>{tfoot}</table></div>', unsafe_allow_html=True)


def render_tab_malla():
    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    if df_m.empty:
        st.info("Aún no hay programación cargada en `malla_programacion`.")
        return

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    ciudad_usr = st.session_state.auth.get("ciudad", "Todas")
    hoy = hoy_co()
    lunes_actual = hoy - timedelta(days=hoy.weekday())

    c_p, c_fi, c_ff, c_exp = st.columns([1.4, 1.0, 1.0, 1.1])
    atajo = c_p.selectbox(
        "⚡ Atajo de periodo:",
        ["Personalizado (usar calendario)", "Semana Ant. + Actual (14 días)", "Mes Diciembre 2026", "Quincena 16-31 Dic 2026"],
        index=1,
    )
    if atajo.startswith("Semana Ant."):
        def_ini, def_fin = lunes_actual - timedelta(days=7), lunes_actual + timedelta(days=6)
    elif atajo.startswith("Mes Diciembre"):
        def_ini, def_fin = date(2026, 12, 1), date(2026, 12, 31)
    elif atajo.startswith("Quincena 16-31"):
        def_ini, def_fin = date(2026, 12, 16), date(2026, 12, 31)
    else:
        def_ini, def_fin = lunes_actual - timedelta(days=7), lunes_actual + timedelta(days=13)

    f_ini = c_fi.date_input("📅 Fecha Inicio:", value=def_ini, key=f"malla_fi_{atajo}")
    f_fin = c_ff.date_input("📅 Fecha Fin:", value=def_fin, min_value=f_ini, key=f"malla_ff_{atajo}")
    with c_exp:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        st.session_state.modo_compacto = st.toggle("🖥️ Expandir vista", value=st.session_state.modo_compacto)

    cf1, cf2, cf3 = st.columns([1.1, 1.1, 1.8])
    ciudades = sorted(df_m["ciudad"].dropna().astype(str).unique().tolist())
    idx_c = (ciudades.index(ciudad_usr) + 1) if ciudad_usr in ciudades else 0
    f_ciu = cf1.selectbox("📍 Ciudad:", ["Todas"] + ciudades, index=idx_c)
    clientes = sorted(df_m["empresa_cliente"].dropna().astype(str).unique().tolist())
    f_cli = cf2.selectbox("🏢 Cliente:", ["Todos"] + clientes)
    f_busq = cf3.text_input("🔎 Buscar Colaborador / Cédula / Punto:").strip().lower()

    df_f = df_m.copy()
    if f_ciu != "Todas":
        df_f = df_f[df_f["ciudad"] == f_ciu]
    if f_cli != "Todos":
        df_f = df_f[df_f["empresa_cliente"] == f_cli]
    if f_busq:
        df_f = df_f[
            df_f["mensajero"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_f["cedula"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_f["punto_venta"].astype(str).str.lower().str.contains(f_busq, na=False)
        ]

    dias_tot = (f_fin - f_ini).days + 1
    if dias_tot > 45:
        st.warning("⚠️ El rango máximo visual recomendado es de 45 días. Ajusta Fecha Fin para mejor rendimiento.")
        f_fin = f_ini + timedelta(days=44)

    fechas_rango = [(f_ini + timedelta(days=i)).strftime("%Y-%m-%d") for i in range((f_fin - f_ini).days + 1)]
    df_rango = df_f[df_f["fecha"].isin(fechas_rango)].copy()

    sub_mat, sub_res, sub_ed = st.tabs([
        "📊 Tablero Visual de Turnos",
        "🏢 Resumen por Cliente / Ciudad",
        "✏️ Editar / Cargar Programación",
    ])

    with sub_mat:
        if df_rango.empty:
            st.warning("No hay programación en el rango de fechas y filtros seleccionados.")
        else:
            _render_matriz_html(df_rango, fechas_rango, alto_expandido=st.session_state.modo_compacto)

    with sub_res:
        if df_rango.empty:
            st.info("Sin datos en este rango.")
        else:
            res_cc = (
                df_rango.groupby(["empresa_cliente", "ciudad"], as_index=False)
                .agg(
                    colaboradores=("cedula", "nunique"),
                    turnos=("tipo_novedad", lambda s: int(s.isin(["TURNO", "APOYO"]).sum())),
                    descansos=("tipo_novedad", lambda s: int((s == "DESCANSO").sum())),
                    vacaciones=("tipo_novedad", lambda s: int((s == "VACACIONES").sum())),
                    incapacidades=("tipo_novedad", lambda s: int((s == "INCAPACIDAD").sum())),
                )
            )
            st.dataframe(res_cc, use_container_width=True, hide_index=True)

    with sub_ed:
        cols_ed = [
            "fecha", "cedula", "mensajero", "empresa_cliente", "cenco",
            "punto_venta", "ciudad", "bloque", "hora_prog_inicio",
            "hora_prog_fin", "tipo_novedad", "observacion_malla",
        ]
        for c in cols_ed:
            if c not in df_f.columns:
                df_f[c] = ""
        ed_ver = st.session_state.get("ed_ver", 0)
        edit_m = st.data_editor(
            df_f[cols_ed].sort_values(by=["fecha", "mensajero"], ascending=[False, True]),
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "tipo_novedad": st.column_config.SelectboxColumn("tipo_novedad", options=TIPOS_NOVEDAD, required=True),
                "bloque": st.column_config.NumberColumn("bloque", min_value=1, max_value=4, step=1),
            },
            key=f"editor_malla_grid_{ed_ver}",
        )
        if st.button("💾 Guardar Cambios de Malla en Supabase", type="primary"):
            filas_upd = []
            for _, r in edit_m.iterrows():
                if not _limpiar_txt(r.get("cedula")) or not _limpiar_txt(r.get("fecha")):
                    continue
                filas_upd.append({
                    "fecha": str(r["fecha"])[:10],
                    "cedula": _limpiar_txt(r["cedula"]),
                    "mensajero": str(r["mensajero"]).strip(),
                    "empresa_cliente": str(r["empresa_cliente"] or "Grupo Éxito").strip(),
                    "cenco": _limpiar_txt(r["cenco"]),
                    "punto_venta": str(r["punto_venta"] or "Principal").strip(),
                    "ciudad": str(r["ciudad"] or "NACIONAL").strip().upper(),
                    "bloque": int(r["bloque"]) if pd.notna(r["bloque"]) else 1,
                    "hora_prog_inicio": str(r["hora_prog_inicio"]).strip() if pd.notna(r["hora_prog_inicio"]) and str(r["hora_prog_inicio"]).strip() else None,
                    "hora_prog_fin": str(r["hora_prog_fin"]).strip() if pd.notna(r["hora_prog_fin"]) and str(r["hora_prog_fin"]).strip() else None,
                    "tipo_novedad": str(r["tipo_novedad"] or "TURNO").strip(),
                    "jefe_zona_carga": st.session_state.auth["nombre"],
                    "observacion_malla": str(r.get("observacion_malla") or "").strip(),
                })
            if filas_upd:
                ok, err = upsert_sb("malla_programacion", filas_upd, on_conflict="fecha,cedula,bloque")
                if ok:
                    cargar_todo(False)
                    st.success(f"✅ {len(filas_upd)} registro(s) guardados en Supabase.")
                    st.rerun()
                else:
                    st.error(f"Error al guardar malla: {err}")


# ==============================================================================
# 8. PREFACTURA Y GLOSAS (ADMIN Y AUDITOR CLIENTE)
# ==============================================================================
def render_kpis_gerenciales(df_pref: pd.DataFrame):
    tot_p = int(df_pref["Valor Liquidado ($)"].sum()) if not df_pref.empty else 0
    tot_a = int(df_pref[df_pref["Estado Auditoría"] == "Autorizado"]["Valor Liquidado ($)"].sum()) if not df_pref.empty else 0
    tot_rev = tot_p - tot_a
    pct = (tot_a / tot_p * 100) if tot_p > 0 else 0.0
    df_p = st.session_state.get("df_personal", pd.DataFrame())
    activos = int((df_p["estado"] == "Activo").sum()) if not df_p.empty else 0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("💰 Total Prefactura", f"${tot_p:,.0f}")
    k2.metric("✅ Autorizado Facturar", f"${tot_a:,.0f}", f"{pct:.1f}% aprobado")
    k3.metric("🔍 En Revisión / Glosas", f"${tot_rev:,.0f}")
    k4.metric("👥 Personal Activo", f"{activos} colaboradores", "Base en línea")


def render_tab_prefactura(modo_auditor: bool = False):
    df_r = st.session_state.get("df_registros", pd.DataFrame()).copy()
    df_c = st.session_state.get("df_cencos", pd.DataFrame()).copy()
    df_g = st.session_state.get("df_glosas", pd.DataFrame()).copy()

    cenco_usr = st.session_state.auth.get("cenco", "Todos")
    ciudad_usr = st.session_state.auth.get("ciudad", "Todas")
    if modo_auditor:
        if cenco_usr and cenco_usr != "Todos":
            df_r = df_r[df_r["cenco"].astype(str) == str(cenco_usr)]
        elif ciudad_usr and ciudad_usr != "Todas":
            df_r = df_r[df_r["ciudad"].astype(str).str.upper() == str(ciudad_usr).upper()]

    df_pref = construir_prefactura_desde_aprobados(df_r, df_c, df_g)
    if df_pref.empty:
        st.info("Aún no hay marcaciones en estado **Aprobado** para generar la prefactura.")
        return

    c1, c2, c3, c4 = st.columns(4)
    f_q = c1.selectbox("📆 Quincena:", ["Todas"] + sorted(df_pref["Quincena"].unique().tolist(), reverse=True), key=f"pf_q_{modo_auditor}")
    f_cli = c2.selectbox("🏢 Cliente:", ["Todos"] + sorted(df_pref["Cliente"].unique().tolist()), key=f"pf_cli_{modo_auditor}")
    f_ciu = c3.selectbox("📍 Ciudad:", ["Todas"] + sorted(df_pref["Ciudad"].unique().tolist()), key=f"pf_ciu_{modo_auditor}")
    f_est = c4.selectbox("🔍 Estado:", ["Todos"] + ESTADOS_AUDITORIA, key=f"pf_est_{modo_auditor}")

    df_v = df_pref.copy()
    if f_q != "Todas":
        df_v = df_v[df_v["Quincena"] == f_q]
    if f_cli != "Todos":
        df_v = df_v[df_v["Cliente"] == f_cli]
    if f_ciu != "Todas":
        df_v = df_v[df_v["Ciudad"] == f_ciu]
    if f_est != "Todos":
        df_v = df_v[df_v["Estado Auditoría"] == f_est]

    dis_cols = [
        "Quincena", "Cliente", "CENCO", "Punto de Venta", "Ciudad", "Cédula",
        "Mensajero", "Vehículo", "Días", "Cant. Días", "Horas Extras",
        "Días Dom/Fest", "Horas Dom/Fest", "Valor Liquidado ($)",
    ]
    dis_cols.append("Respuesta SERGEM" if modo_auditor else "Observación Cliente")

    ed_ver = st.session_state.get("ed_ver", 0)
    ed_pf = st.data_editor(
        df_v,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Valor Liquidado ($)": st.column_config.NumberColumn(format="$ %d"),
            "Estado Auditoría": st.column_config.SelectboxColumn("Estado Auditoría", options=ESTADOS_AUDITORIA, required=True),
        },
        disabled=dis_cols,
        key=f"ed_pf_glosas_{modo_auditor}_{ed_ver}",
    )

    cs1, cs2 = st.columns([1.2, 1.4])
    with cs1:
        if st.button("💾 Guardar Glosas / Auditoría", type="primary", use_container_width=True, key=f"btn_sv_gl_{modo_auditor}"):
            if not st.session_state.get("tabla_glosas_ok", False):
                st.warning("Crea primero la tabla `prefactura_glosas` en Supabase (SQL Editor) para guardar glosas en línea.")
            else:
                filas_g = [
                    {
                        "quincena": str(r["Quincena"]), "cenco": str(r["CENCO"]), "cedula": str(r["Cédula"]),
                        "obs_cliente": str(r["Observación Cliente"] or ""),
                        "resp_sergem": str(r["Respuesta SERGEM"] or ""),
                        "estado_auditoria": str(r["Estado Auditoría"]),
                        "actualizado_por": st.session_state.auth["nombre"],
                    }
                    for _, r in ed_pf.iterrows()
                ]
                ok, err = upsert_sb("prefactura_glosas", filas_g, on_conflict="quincena,cenco,cedula")
                if ok:
                    cargar_todo(False)
                    st.success("✅ Glosas y estados de auditoría guardados.")
                    st.rerun()
                else:
                    st.error(f"Error: {err}")
    with cs2:
        df_resp = df_r[df_r["validacion"] == "Aprobado"].copy()
        if modo_auditor and "horas_nocturnas" in df_resp.columns:
            df_resp = df_resp.drop(columns=["horas_nocturnas"])
        xlsx = generar_excel_estilizado({"Prefactura_Resumen": df_v, "Respaldo_Diario": df_resp})
        st.download_button(
            "📥 Descargar Excel Prefactura (.xlsx)",
            data=xlsx,
            file_name=f"PREFACTURA_SERGEM_{hoy_co().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_pf_{modo_auditor}",
        )


# ==============================================================================
# 9. MARCACIONES DIARIAS (ENCARGADO DE PUNTO / JEFE DE ZONA / ADMIN)
# ==============================================================================
def render_tab_marcaciones(solo_mi_zona: bool = False):
    df_r = st.session_state.get("df_registros", pd.DataFrame()).copy()
    if df_r.empty:
        st.info("Aún no hay marcaciones registradas en `registros_diarios`.")
        return

    ciudad_usr = st.session_state.auth.get("ciudad", "Todas")
    cenco_usr = st.session_state.auth.get("cenco", "Todos")
    if solo_mi_zona:
        if cenco_usr and cenco_usr != "Todos":
            df_r = df_r[df_r["cenco"].astype(str) == str(cenco_usr)]
        elif ciudad_usr and ciudad_usr != "Todas":
            df_r = df_r[df_r["ciudad"].astype(str).str.upper() == str(ciudad_usr).upper()]

    f1, f2, f3 = st.columns([1.1, 1.1, 1.6])
    ciu_opts = sorted(df_r["ciudad"].dropna().astype(str).unique().tolist())
    f_ciu = f1.selectbox("📍 Ciudad:", ["Todas"] + ciu_opts, key="val_f_ciu")
    f_est = f2.selectbox("✅ Validación:", ["Todos", "Pendiente Aprobación", "Aprobado", "Rechazado"], key="val_f_est")
    f_busq = f3.text_input("🔎 Buscar Mensajero / Cédula:", key="val_f_busq").strip().lower()

    df_v = df_r.copy()
    if f_ciu != "Todas":
        df_v = df_v[df_v["ciudad"] == f_ciu]
    if f_est != "Todos":
        df_v = df_v[df_v["validacion"] == f_est]
    if f_busq:
        df_v = df_v[
            df_v["mensajero"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_v["cedula"].astype(str).str.lower().str.contains(f_busq, na=False)
        ]

    pend = df_v[df_v["validacion"] == "Pendiente Aprobación"]
    aprob = df_v[df_v["validacion"] == "Aprobado"]
    he_pos = float(df_v[df_v["horas_extras"] > 0]["horas_extras"].sum()) if not df_v.empty else 0.0
    falt = float(abs(df_v[df_v["horas_extras"] < 0]["horas_extras"].sum())) if not df_v.empty else 0.0
    noct = float(aprob["horas_nocturnas"].sum()) if not aprob.empty else 0.0

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("⏳ Pendientes", f"{len(pend)}")
    m2.metric("✅ Aprobados", f"{len(aprob)}")
    m3.metric("⚡ Extras Reales", f"{he_pos:.2f} h")
    m4.metric("⚖️ Faltantes (<7h)", f"{falt:.2f} h")
    m5.metric("🌙 Nocturnas (Nómina)", f"{noct:.2f} h")

    cols_val = [
        "id_reg", "fecha", "dia_semana", "tipo_dia", "empresa_cliente", "cenco",
        "punto_venta", "ciudad", "cedula", "mensajero", "vehiculo", "ingreso",
        "salida_almuerzo", "regreso_almuerzo", "salida_turno", "horas_netas",
        "horas_extras", "horas_nocturnas", "validacion", "observacion_soporte",
    ]
    ed_ver = st.session_state.get("ed_ver", 0)
    ed_v = st.data_editor(
        df_v[cols_val].sort_values(by=["fecha", "id_reg"], ascending=[False, False]),
        use_container_width=True,
        hide_index=True,
        column_config={
            "validacion": st.column_config.SelectboxColumn("validacion", options=["Pendiente Aprobación", "Aprobado", "Rechazado"], required=True),
        },
        disabled=[c for c in cols_val if c not in ("validacion", "observacion_soporte", "vehiculo")],
        key=f"ed_bandeja_val_{ed_ver}",
    )

    if st.button("💾 Confirmar Validaciones en Supabase", type="primary"):
        cambios = 0
        mapa_orig = df_v.set_index("id_reg").to_dict(orient="index")
        for _, r in ed_v.iterrows():
            id_r = str(r["id_reg"])
            orig = mapa_orig.get(id_r, {})
            if (
                str(r["validacion"]) != str(orig.get("validacion"))
                or str(r["observacion_soporte"]) != str(orig.get("observacion_soporte"))
                or str(r["vehiculo"]) != str(orig.get("vehiculo"))
            ):
                ok, _ = actualizar_registro_sb(id_r, {
                    "validacion": str(r["validacion"]),
                    "validado_por": st.session_state.auth["nombre"],
                    "observacion_soporte": str(r["observacion_soporte"] or ""),
                    "vehiculo": str(r["vehiculo"]),
                })
                if ok:
                    cambios += 1
        if cambios:
            cargar_todo(False)
            st.success(f"✅ {cambios} marcación(es) actualizadas.")
            st.rerun()
        else:
            st.info("No se detectaron cambios nuevos.")


# ==============================================================================
# 10. DIGITACIÓN RÁPIDA (CONTINGENCIA / PLANILLAS FÍSICAS)
# ==============================================================================
def render_tab_digitacion_rapida():
    st.subheader("⚡ Digitación Rápida (Contingencia / Planillas Físicas)")
    df_p = st.session_state.get("df_personal", pd.DataFrame())
    df_c = st.session_state.get("df_cencos", pd.DataFrame())
    if df_p.empty:
        st.warning("No hay personal cargado.")
        return

    ops_p = {f"{r['nombre_completo']} ({r['cedula']} - {r['ciudad']})": r for _, r in df_p[df_p["estado"] == "Activo"].iterrows()}
    ops_c = {f"{r['cenco']} | {r['empresa_cliente']} - {r['punto_venta']} ({r['ciudad']})": r for _, r in df_c.iterrows()} if not df_c.empty else {}

    modalidad = st.selectbox(
        "⏱️ Modalidad de jornada:",
        [
            "Jornada Completa (con almuerzo)",
            "Jornada Completa — Turno derecho (sin almuerzo)",
            "Media Jornada AM (0.5 día — sin almuerzo)",
            "Media Jornada PM (0.5 día — sin almuerzo)",
        ],
        key="dig_mod",
    )
    es_mj_am = modalidad.startswith("Media Jornada AM")
    es_mj_pm = modalidad.startswith("Media Jornada PM")
    es_mj = es_mj_am or es_mj_pm
    turno_der = es_mj or ("Turno derecho" in modalidad)

    with st.form("f_dig_rapida"):
        c1, c2 = st.columns(2)
        p_sel = ops_p[c1.selectbox("Colaborador:", list(ops_p.keys()))]
        c_sel = ops_c[c2.selectbox("CENCO / Cliente:", list(ops_c.keys()))] if ops_c else None

        if turno_der:
            d1, d2, d3 = st.columns(3)
            f_t = d1.date_input("Fecha:", value=hoy_co())
            h_in = d2.time_input("Ingreso:", value=time(8, 0) if es_mj_am else time(14, 0))
            h_out = d3.time_input("Salida:", value=time(11, 30) if es_mj_am else time(17, 30))
            h_sa, h_ra = None, None
        else:
            d1, d2, d3, d4, d5 = st.columns(5)
            f_t = d1.date_input("Fecha:", value=hoy_co())
            h_in = d2.time_input("Ingreso:", value=time(7, 0))
            h_sa = d3.time_input("Sal. Alm:", value=time(12, 0))
            h_ra = d4.time_input("Reg. Alm:", value=time(13, 0))
            h_out = d5.time_input("Salida:", value=time(16, 30))

        e1, e2 = st.columns([2, 1])
        obs_d = e1.text_input("Observación / Planilla:", placeholder="Ej. Cargado desde planilla física")
        est_d = e2.selectbox("Estado inicial:", ["Aprobado", "Pendiente Aprobación"])

        if st.form_submit_button("💾 Guardar Turno", type="primary", use_container_width=True):
            calc = calcular_jornada(f_t, h_in, h_sa, h_ra, h_out, st.session_state.jornada_base, sin_almuerzo=turno_der, media_jornada=es_mj)
            df_reg = st.session_state.get("df_registros", pd.DataFrame())
            id_reg = f"REG-{ahora_co().strftime('%Y%m%d')}-{(len(df_reg) + 1):04d}"
            pref = "[MEDIA JORNADA AM] " if es_mj_am else ("[MEDIA JORNADA PM] " if es_mj_pm else "")
            fila = {
                "id_reg": id_reg, "fecha": f_t.strftime("%Y-%m-%d"), "dia": f_t.day,
                "dia_semana": calc["dia_semana"], "tipo_dia": calc["tipo_dia"],
                "empresa_cliente": str(c_sel["empresa_cliente"]) if c_sel is not None else "SERGEM",
                "cenco": str(c_sel["cenco"]) if c_sel is not None else str(p_sel.get("cenco_base", "")),
                "punto_venta": str(c_sel["punto_venta"]) if c_sel is not None else str(p_sel.get("ciudad", "")),
                "ciudad": str(c_sel["ciudad"]) if c_sel is not None else str(p_sel.get("ciudad", "")),
                "cedula": _limpiar_txt(p_sel["cedula"]), "mensajero": str(p_sel["nombre_completo"]),
                "vehiculo": str(p_sel.get("vehiculo", "Moto")),
                "ingreso": h_in.strftime("%H:%M:%S"),
                "salida_almuerzo": "00:00:00" if turno_der else h_sa.strftime("%H:%M:%S"),
                "regreso_almuerzo": "00:00:00" if turno_der else h_ra.strftime("%H:%M:%S"),
                "salida_turno": h_out.strftime("%H:%M:%S"),
                "horas_netas": calc["horas_netas"], "horas_extras": calc["horas_extras"],
                "horas_dom_fest": calc["horas_dom_fest"], "horas_nocturnas": calc["horas_nocturnas"],
                "es_cambio_malla": False, "validacion": est_d,
                "validado_por": st.session_state.auth["nombre"] if est_d == "Aprobado" else None,
                "observacion_soporte": (pref + (obs_d.strip() or "Cargado por Gestión")).strip(),
            }
            ok, err = insertar_sb("registros_diarios", fila)
            if ok:
                cargar_todo(False)
                st.success(f"✅ Turno {id_reg} guardado correctamente.")
                st.rerun()
            else:
                st.error(f"Error: {err}")


# ==============================================================================
# 11. NÓMINA INTERNA (TOTAL + DETALLE) Y ESTADÍSTICA (SOLO ADMIN)
# ==============================================================================
def render_tab_nomina_estadistica():
    st.subheader("💼 Nómina Interna SERGEM (Totalizado + Al Detalle) y Estadística")
    df_r = st.session_state.get("df_registros", pd.DataFrame()).copy()
    aprob = df_r[df_r["validacion"] == "Aprobado"].copy() if not df_r.empty else pd.DataFrame()
    if aprob.empty:
        st.info("Aún no hay marcaciones aprobadas para liquidar nómina.")
        return

    nom_tot = aprob.groupby(["cedula", "mensajero"], as_index=False).agg(
        dias_laborados=("fecha", "nunique"),
        turnos=("id_reg", "count"),
        horas_netas=("horas_netas", "sum"),
        he_ordinarias_netas=("horas_extras", lambda s: round(max(0.0, float(s.sum())), 2)),
        faltantes_ord=("horas_extras", lambda s: round(abs(min(0.0, float(s.sum()))), 2)),
        horas_dom_fest=("horas_dom_fest", "sum"),
        recargo_nocturno_7pm_6am=("horas_nocturnas", "sum"),
    )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("👥 Colaboradores", f"{len(nom_tot)}")
    k2.metric("⏱️ Total Horas Netas", f"{nom_tot['horas_netas'].sum():,.2f} h")
    k3.metric("⚡ HE Ord. Netas", f"{nom_tot['he_ordinarias_netas'].sum():,.2f} h")
    k4.metric("🌙 Nocturnas 7pm-6am", f"{nom_tot['recargo_nocturno_7pm_6am'].sum():,.2f} h")

    xlsx_nom = generar_excel_estilizado({"Nomina_Totalizada": nom_tot, "Nomina_Detalle_Diario": aprob})
    st.download_button(
        "📥 Descargar Excel de Nómina Interna (.xlsx)",
        data=xlsx_nom,
        file_name=f"NOMINA_SERGEM_{hoy_co().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.markdown("### 📋 1. Nómina Totalizada por Colaborador")
    st.dataframe(nom_tot, use_container_width=True, hide_index=True)

    st.markdown("### 🔎 2. Nómina Al Detalle (Día por Día)")
    sel_m = st.selectbox("Filtrar colaborador:", ["Todos"] + sorted(aprob["mensajero"].unique().tolist()))
    det_v = aprob if sel_m == "Todos" else aprob[aprob["mensajero"] == sel_m]
    st.dataframe(det_v.sort_values(by=["mensajero", "fecha"]), use_container_width=True, hide_index=True)


# ==============================================================================
# 12. PERSONAL, USUARIOS Y TARIFAS (EXCLUSIVO ADMIN)
# ==============================================================================
def render_tab_personal_y_usuarios():
    st.subheader("👥 Personal Operativo y Usuarios del Sistema")

    with st.expander("🔑 Usuarios del Sistema (`usuarios_sistema`: Admin, Jefes de Zona, Encargados de Punto, Auditores)", expanded=True):
        df_u = st.session_state.get("df_usuarios", pd.DataFrame())
        ed_ver = st.session_state.get("ed_ver", 0)
        cols_u = ["rol", "usuario", "clave", "nombre_mostrar", "ciudad_asignada", "cenco_asignado", "estado"]
        edit_u = st.data_editor(
            df_u[cols_u] if not df_u.empty else pd.DataFrame(columns=cols_u),
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "rol": st.column_config.SelectboxColumn("rol", options=ROLES_SISTEMA, required=True),
                "estado": st.column_config.SelectboxColumn("estado", options=["Activo", "Inactivo"], required=True),
            },
            key=f"ed_usr_sis_{ed_ver}",
        )
        if st.button("💾 Guardar Usuarios del Sistema", type="primary"):
            filas_u = []
            for _, r in edit_u.iterrows():
                if not str(r.get("usuario", "")).strip():
                    continue
                filas_u.append({
                    "rol": str(r["rol"]).strip(),
                    "usuario": str(r["usuario"]).strip().lower(),
                    "clave": str(r["clave"]).strip(),
                    "nombre_mostrar": str(r["nombre_mostrar"]).strip(),
                    "ciudad_asignada": str(r.get("ciudad_asignada") or "Todas").strip(),
                    "cenco_asignado": str(r.get("cenco_asignado") or "Todos").strip(),
                    "estado": str(r.get("estado") or "Activo").strip(),
                })
            ok, err = upsert_sb("usuarios_sistema", filas_u, on_conflict="usuario")
            if ok:
                cargar_todo(False)
                st.success("✅ Usuarios actualizados en Supabase.")
                st.rerun()
            else:
                st.error(f"Error: {err}")

    st.markdown("### 👷 Base Maestra de Personal (`personal`)")
    st.dataframe(st.session_state.get("df_personal", pd.DataFrame()), use_container_width=True, hide_index=True)


def render_tab_tarifas():
    st.subheader("💲 Matriz de Centros de Costo, Tarifas y Jornada Base")
    st.session_state.jornada_base = st.number_input(
        "Jornada Productiva Base (horas/día):", min_value=4.0, max_value=12.0,
        value=float(st.session_state.jornada_base), step=0.5,
    )
    df_c = st.session_state.get("df_cencos", pd.DataFrame())
    ed_ver = st.session_state.get("ed_ver", 0)
    cols_c = ["empresa_cliente", "cenco", "punto_venta", "ciudad", "vehiculo", "tarifa_dia", "valor_hora_extra", "tarifa_fija_dom_fest", "valor_hora_recargo_df", "valor_hora_base", "estado"]
    ed_c = st.data_editor(
        df_c[cols_c] if not df_c.empty else pd.DataFrame(columns=cols_c),
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={"estado": st.column_config.SelectboxColumn("estado", options=["Activo", "Inactivo"], required=True)},
        key=f"ed_cencos_tar_{ed_ver}",
    )
    if st.button("💾 Guardar Tarifas y CENCOs", type="primary"):
        filas_c = []
        for _, r in ed_c.iterrows():
            if not _limpiar_txt(r.get("cenco")):
                continue
            filas_c.append({
                "empresa_cliente": str(r["empresa_cliente"]).strip(),
                "cenco": _limpiar_txt(r["cenco"]),
                "punto_venta": str(r["punto_venta"]).strip(),
                "ciudad": str(r["ciudad"]).strip().upper(),
                "vehiculo": str(r.get("vehiculo") or "Moto").strip(),
                "tarifa_dia": float(r.get("tarifa_dia") or 0),
                "valor_hora_extra": float(r.get("valor_hora_extra") or 0),
                "tarifa_fija_dom_fest": float(r.get("tarifa_fija_dom_fest") or 0),
                "valor_hora_recargo_df": float(r.get("valor_hora_recargo_df") or 0),
                "valor_hora_base": float(r.get("valor_hora_base") or 0),
                "estado": str(r.get("estado") or "Activo").strip(),
            })
        ok, err = upsert_sb("cencos_tarifas", filas_c, on_conflict="cenco")
        if ok:
            cargar_todo(False)
            st.success("✅ Tarifas y CENCOs guardados en Supabase.")
            st.rerun()
        else:
            st.error(f"Error: {err}")


# ==============================================================================
# 13. CONTROLADOR PRINCIPAL CON ARQUITECTURA DE ROLES COMPLETA
# ==============================================================================
if not st.session_state.auth["autenticado"]:
    render_login()
else:
    rol_actual = str(st.session_state.auth.get("rol", "")).strip().lower()

    with st.sidebar:
        if RUTA_LOGO:
            st.image(str(RUTA_LOGO), use_container_width=True)
        st.markdown(f"### 👤 {st.session_state.auth['nombre']}")
        st.caption(f"Rol: `{rol_actual}` | Sync: {st.session_state.get('ultima_sincro', '-')} (CO)")
        if st.button("🔄 Sincronizar Supabase", use_container_width=True):
            cargar_todo(True)
            st.rerun()
        if st.button("🚪 Cerrar Sesión", use_container_width=True):
            st.session_state.auth = {
                "autenticado": False, "rol": None, "nombre": None,
                "cedula": None, "ciudad": "Todas", "cenco": "Todos",
            }
            st.session_state.modo_compacto = False
            st.rerun()
        st.divider()
        st.info("⏱️ **Reglas:** Jornada base **7.0h** (**3.5h** media jornada), turno derecho y recargo nocturno **7pm–6am**.")
        st.caption("Desarrollado por **Gestión Logik** para SERGEM Mensajería S.A.S.")

    if not st.session_state.modo_compacto:
        render_header(mostrar_badges=True)

    if rol_actual == "mensajero":
        render_vista_mensajero()

    elif rol_actual == "encargado_punto":
        st.markdown(
            f'<div class="role-strip">📋 <b>Panel Encargado de Punto ({html.escape(st.session_state.auth["nombre"])})</b> — Valida las marcaciones diarias de tu punto asignado.</div>',
            unsafe_allow_html=True,
        )
        render_tab_marcaciones(solo_mi_zona=True)

    elif rol_actual == "auditor_cliente":
        st.markdown(
            f'<div class="role-strip">👨‍💼 <b>Auditoría Cliente ({html.escape(st.session_state.auth["nombre"])})</b> — Revisión de prefactura, glosas y respaldo horario.</div>',
            unsafe_allow_html=True,
        )
        df_pf_aud = construir_prefactura_desde_aprobados(
            st.session_state.get("df_registros", pd.DataFrame()),
            st.session_state.get("df_cencos", pd.DataFrame()),
            st.session_state.get("df_glosas", pd.DataFrame()),
        )
        render_kpis_gerenciales(df_pf_aud)
        ta1, ta2 = st.tabs(["📊 1. Revisión de Prefactura y Autorización", "📋 2. Respaldo de Marcaciones (Solo Lectura)"])
        with ta1:
            render_tab_prefactura(modo_auditor=True)
        with ta2:
            df_bit = st.session_state.get("df_registros", pd.DataFrame()).copy()
            if "horas_nocturnas" in df_bit.columns:
                df_bit = df_bit.drop(columns=["horas_nocturnas"])
            st.dataframe(df_bit.sort_values(by="fecha", ascending=False) if not df_bit.empty else df_bit, use_container_width=True, hide_index=True)

    elif rol_actual == "jefe_zona":
        t1, t2, t3 = st.tabs([
            "🗓️ 1. Matriz de Turnos",
            "✅ 2. Marcaciones Diarias",
            "⚡ 3. Digitación Rápida",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_marcaciones(solo_mi_zona=True)
        with t3:
            render_tab_digitacion_rapida()

    else:
        if not st.session_state.modo_compacto:
            df_pf_adm = construir_prefactura_desde_aprobados(
                st.session_state.get("df_registros", pd.DataFrame()),
                st.session_state.get("df_cencos", pd.DataFrame()),
                st.session_state.get("df_glosas", pd.DataFrame()),
            )
            render_kpis_gerenciales(df_pf_adm)

        t1, t2, t3, t4, t5, t6, t7 = st.tabs([
            "🗓️ 1. Matriz de Turnos",
            "📊 2. Prefactura y Glosas",
            "✅ 3. Marcaciones Diarias",
            "⚡ 4. Digitación Rápida",
            "💼 5. Nómina y Estadística",
            "👥 6. Personal y Usuarios",
            "💲 7. Tarifas y Jornada",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_prefactura(modo_auditor=False)
        with t3:
            render_tab_marcaciones(solo_mi_zona=False)
        with t4:
            render_tab_digitacion_rapida()
        with t5:
            render_tab_nomina_estadistica()
        with t6:
            render_tab_personal_y_usuarios()
        with t7:
            render_tab_tarifas()
