import base64
import html
import io
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from urllib.parse import urlencode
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

PLANTILLAS_TURNO = {
    "07:00 - 16:00 (Mañana 9h)": (time(7, 0), time(16, 0)),
    "07:30 - 16:30 (Mañana 9h)": (time(7, 30), time(16, 30)),
    "08:00 - 16:00 (Mañana 8h)": (time(8, 0), time(16, 0)),
    "08:00 - 17:00 (Mañana 9h)": (time(8, 0), time(17, 0)),
    "09:00 - 17:00 (Mañana 8h)": (time(9, 0), time(17, 0)),
    "10:00 - 18:00 (Intermedio 8h)": (time(10, 0), time(18, 0)),
    "10:00 - 19:00 (Intermedio 9h)": (time(10, 0), time(19, 0)),
    "11:00 - 20:00 (Intermedio 9h)": (time(11, 0), time(20, 0)),
    "12:00 - 21:00 (Tarde 9h)": (time(12, 0), time(21, 0)),
    "13:00 - 21:00 (Tarde 8h)": (time(13, 0), time(21, 0)),
    "08:00 - 12:00 (Media Jornada AM)": (time(8, 0), time(12, 0)),
    "14:00 - 18:00 (Media Jornada PM)": (time(14, 0), time(18, 0)),
    "Personalizado": None,
}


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


def _parse_time_safe(val, default: time) -> time:
    if not val or (isinstance(val, float) and pd.isna(val)):
        return default
    try:
        return datetime.strptime(str(val).strip()[:5], "%H:%M").time()
    except Exception:
        return default


def obtener_cortes_congelados_set() -> set[str]:
    df_cc = st.session_state.get("df_cortes", pd.DataFrame())
    if df_cc.empty or "quincena" not in df_cc.columns:
        return set()
    return set(df_cc["quincena"].dropna().astype(str).str.strip().tolist())


def es_fecha_congelada(fecha_str: str) -> bool:
    try:
        q = obtener_quincena_label(fecha_str)
        return q in obtener_cortes_congelados_set()
    except Exception:
        return False


# ==============================================================================
# 2. ESTILOS CORPORATIVOS SERGEM + MATRIZ INTERACTIVA CON PANELES FIJOS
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
        padding-top: 0.7rem !important;
        padding-bottom: 1rem !important;
        padding-left: 1.15rem !important;
        padding-right: 1.15rem !important;
        max-width: 100% !important;
    }
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] * { color: #1A202C !important; }
    h1, h2, h3, h4, p, label, .stMarkdown, .stCaption { color: #1A202C !important; }

    .sergem-header {
        background: #FFFFFF; border: 1px solid #DCE4EC; border-radius: 12px;
        overflow: hidden; margin-bottom: 0.7rem;
        box-shadow: 0 3px 10px rgba(15, 41, 66, 0.08);
    }
    .sergem-header-top {
        display: flex; align-items: center; justify-content: space-between;
        padding: 0.5rem 1.35rem; border-bottom: 3px solid #D32F2F; flex-wrap: wrap; gap: 0.75rem;
    }
    .sergem-header-top img { max-height: 46px; width: auto; object-fit: contain; }
    .sergem-header-title { flex: 1; text-align: center; min-width: 240px; }
    .sergem-header-title h2 { margin: 0 !important; color: #0F2942 !important; font-size: 1.15rem !important; font-weight: 800 !important; }
    .sergem-tag {
        display: inline-block; background: #F1F5F9; color: #0F2942 !important;
        font-size: 0.67rem; font-weight: 700; text-transform: uppercase;
        letter-spacing: 0.05em; padding: 2px 10px; border-radius: 999px;
        border: 1px solid #CBD5E1; margin-bottom: 2px;
    }
    .sergem-header-sub {
        background: linear-gradient(135deg, #0F2942 0%, #1E4E79 100%);
        padding: 0.42rem 1.35rem; display: flex; justify-content: space-between;
        align-items: center; flex-wrap: wrap; gap: 0.5rem;
    }
    .sergem-header-sub p { margin: 0 !important; color: #E2E8F0 !important; font-size: 0.81rem !important; }
    .badge-pill {
        display: inline-block; background: rgba(255,255,255,0.16);
        border: 1px solid rgba(255,255,255,0.35); color: #FFFFFF !important;
        padding: 2px 9px; border-radius: 20px; font-size: 0.71rem; font-weight: 600; margin-left: 5px;
    }
    .role-strip {
        background-color: #EBF8FF; border-left: 4px solid #1E4E79;
        padding: 0.48rem 0.9rem; border-radius: 8px; margin-bottom: 0.6rem;
        color: #1A365D !important; font-size: 0.85rem;
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF !important; border: 1px solid #E2E8F0 !important;
        border-left: 4px solid #1E4E79 !important; padding: 0.65rem 0.85rem !important;
        border-radius: 10px !important; box-shadow: 0 2px 6px rgba(0,0,0,0.04) !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] * { color: #0F2942 !important; font-weight: 700 !important; font-size: 1.25rem !important; }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px; background: #E2E8F0 !important; padding: 5px; border-radius: 10px; flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] { border-radius: 8px; padding: 6px 12px; font-weight: 600; font-size: 0.86rem; }
    .stTabs [aria-selected="true"] { background: #0F2942 !important; }
    .stTabs [aria-selected="true"] p { color: #FFFFFF !important; }
    button[kind="primary"], div[data-testid="stFormSubmitButton"] button, div[data-testid="stDownloadButton"] button {
        background-color: #0F2942 !important; border: 1px solid #0F2942 !important; color: #FFFFFF !important;
    }
    button[kind="primary"] *, div[data-testid="stFormSubmitButton"] button *, div[data-testid="stDownloadButton"] button * {
        color: #FFFFFF !important; font-weight: 600 !important;
    }

    /* ================= MATRIZ INTERACTIVA CON PANELES FIJOS ================= */
    .malla-legend {
        display: flex; flex-wrap: wrap; gap: 8px; align-items: center;
        background: #FFFFFF; border: 1px solid #DCE4EC; border-radius: 10px;
        padding: 7px 12px; margin-bottom: 8px; font-size: 0.77rem;
    }
    .leg-item { display: inline-flex; align-items: center; gap: 5px; font-weight: 600; color: #1E293B; }
    .leg-dot { width: 12px; height: 12px; border-radius: 3px; display: inline-block; border: 1px solid rgba(0,0,0,0.12); }

    .malla-scroll-box {
        width: 100%;
        max-height: 67vh;
        min-height: 460px;
        overflow: auto;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        background: #FFFFFF;
        box-shadow: 0 3px 10px rgba(15, 41, 66, 0.07);
    }
    .malla-scroll-box.malla-tall { max-height: 78vh; min-height: 560px; }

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
        padding: 4px 6px;
        white-space: nowrap;
        vertical-align: middle;
    }
    table.malla-tbl thead th {
        position: sticky; top: 0; z-index: 20;
        background-color: #0F2942; color: #FFFFFF !important;
        font-weight: 700; text-align: center; font-size: 11.5px; height: 40px;
    }
    table.malla-tbl thead th.th-df { background-color: #991B1B !important; border-bottom: 2px solid #F87171; }
    table.malla-tbl thead th.th-tot { background-color: #1E4E79 !important; }
    table.malla-tbl tfoot td {
        position: sticky; bottom: 0; z-index: 20;
        background-color: #E2E8F0 !important; color: #0F2942 !important;
        font-weight: 700; text-align: center; border-top: 2px solid #0F2942;
    }

    /* Filas tipo cebra */
    table.malla-tbl tbody tr.r-odd td { background-color: #FFFFFF; }
    table.malla-tbl tbody tr.r-even td { background-color: #EEF2F6; }
    table.malla-tbl tbody tr:hover td { background-color: #E0F2FE !important; }

    /* Panel fijo IZQUIERDO */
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
    table.malla-tbl thead th.st-l1, table.malla-tbl thead th.st-l2, table.malla-tbl thead th.st-l3,
    table.malla-tbl tfoot td.st-l1, table.malla-tbl tfoot td.st-l2, table.malla-tbl tfoot td.st-l3 { z-index: 30; }

    /* Panel fijo DERECHO */
    .st-r1 {
        position: sticky; right: 230px; z-index: 12;
        width: 64px; min-width: 64px; max-width: 64px;
        text-align: center; font-weight: 700; color: #0F2942;
        box-shadow: -3px 0 6px -2px rgba(15, 41, 66, 0.20);
        border-left: 2px solid #94A3B8 !important;
    }
    .st-r2 { position: sticky; right: 172px; z-index: 12; width: 58px; min-width: 58px; max-width: 58px; text-align: center; font-weight: 600; color: #B45309; }
    .st-r3 { position: sticky; right: 114px; z-index: 12; width: 58px; min-width: 58px; max-width: 58px; text-align: center; font-weight: 600; color: #4338CA; }
    .st-r4 { position: sticky; right: 54px; z-index: 12; width: 60px; min-width: 60px; max-width: 60px; text-align: center; font-weight: 600; color: #991B1B; }
    .st-r5 { position: sticky; right: 0px; z-index: 12; width: 54px; min-width: 54px; max-width: 54px; text-align: center; font-weight: 700; }
    table.malla-tbl thead th.st-r1, table.malla-tbl thead th.st-r2, table.malla-tbl thead th.st-r3,
    table.malla-tbl thead th.st-r4, table.malla-tbl thead th.st-r5,
    table.malla-tbl tfoot td.st-r1, table.malla-tbl tfoot td.st-r2, table.malla-tbl tfoot td.st-r3,
    table.malla-tbl tfoot td.st-r4, table.malla-tbl tfoot td.st-r5 { z-index: 30; }

    /* Celdas interactivas de días */
    td.day-cell {
        width: 102px; min-width: 102px; max-width: 114px;
        text-align: center; padding: 3px 3px !important;
    }
    a.cell-link {
        display: block; width: 100%; min-height: 30px;
        text-decoration: none !important; color: inherit !important;
        border-radius: 6px; transition: transform 0.08s ease, box-shadow 0.08s ease;
    }
    a.cell-link:hover {
        box-shadow: inset 0 0 0 2px #0F2942;
        cursor: pointer;
    }
    .cell-empty-hint {
        display: flex; align-items: center; justify-content: center;
        height: 30px; color: transparent; font-size: 13px; font-weight: 700;
    }
    a.cell-link:hover .cell-empty-hint { color: #1E4E79; }

    .pill {
        display: block; padding: 3px 4px; border-radius: 6px;
        font-weight: 700; font-size: 11px; line-height: 1.25;
        border: 1px solid transparent; text-align: center;
    }
    .pill-sub {
        display: block; font-weight: 500; font-size: 9.5px; opacity: 0.86;
        overflow: hidden; text-overflow: ellipsis; max-width: 96px;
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
    .hrs-over   { background: #FEF3C7 !important; color: #92400E !important; }

    /* Semáforo de cobertura */
    .sem-red   { background: #FEE2E2 !important; color: #991B1B !important; font-weight: 700; }
    .sem-yel   { background: #FEF3C7 !important; color: #92400E !important; font-weight: 700; }
    .sem-grn   { background: #DCFCE7 !important; color: #166534 !important; font-weight: 700; }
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
# 3. CONEXIÓN A SUPABASE Y PERSISTENCIA DE SESIÓN EN URL (PARA CLIC EN CELDAS)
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


def eliminar_malla_rango_sb(cedula: str, fechas: list[str], bloque: int = 1) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("malla_programacion").delete().eq("cedula", cedula).eq("bloque", bloque).in_("fecha", fechas).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def eliminar_corte_sb(quincena: str) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("cortes_cerrados").delete().eq("quincena", quincena).execute()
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

    ok_cc, df_cc, _ = leer_sb("cortes_cerrados")
    st.session_state["df_cortes"] = df_cc if ok_cc else pd.DataFrame()
    st.session_state["tabla_cortes_ok"] = ok_cc

    st.session_state.db_conectada = len(errores) == 0
    st.session_state.db_error = " | ".join(errores)
    st.session_state.ultima_sincro = ahora_co().strftime("%I:%M:%S %p")
    st.session_state.ed_ver = st.session_state.get("ed_ver", 0) + 1
    if mostrar_toast and st.session_state.db_conectada:
        st.toast("Datos sincronizados con Supabase.", icon="☁️")


def guardar_sesion_url(auth_dict: dict):
    try:
        if auth_dict.get("autenticado"):
            rol = auth_dict.get("rol", "")
            ident = auth_dict.get("cedula") or auth_dict.get("usuario") or ""
            st.query_params["sid"] = f"{rol}:{ident}"
        else:
            for k in ("sid", "ed_c", "ed_f", "p_fi", "p_ff", "p_ciu", "p_cli", "p_cmp"):
                if k in st.query_params:
                    del st.query_params[k]
    except Exception:
        pass


def restaurar_sesion_y_params_url():
    if not st.session_state.auth.get("autenticado"):
        try:
            sid = st.query_params.get("sid", "")
        except Exception:
            sid = ""
        if sid and ":" in sid:
            rol, ident = sid.split(":", 1)
            if rol == "mensajero":
                df_p = st.session_state.get("df_personal", pd.DataFrame())
                if not df_p.empty:
                    m = df_p[(df_p["cedula"].astype(str).str.strip() == ident) & (df_p["estado"] == "Activo")]
                    if not m.empty:
                        r = m.iloc[0]
                        st.session_state.auth = {
                            "autenticado": True, "rol": "mensajero", "nombre": r["nombre_completo"],
                            "cedula": _limpiar_txt(r["cedula"]), "usuario": None,
                            "ciudad": r.get("ciudad", ""), "cenco": r.get("cenco_base", ""),
                        }
            else:
                df_u = st.session_state.get("df_usuarios", pd.DataFrame())
                if not df_u.empty:
                    m = df_u[
                        (df_u["rol"].astype(str) == rol)
                        & (df_u["usuario"].astype(str).str.lower() == ident.lower())
                        & (df_u["estado"].astype(str) == "Activo")
                    ]
                    if not m.empty:
                        r = m.iloc[0]
                        st.session_state.auth = {
                            "autenticado": True, "rol": r["rol"], "nombre": r["nombre_mostrar"],
                            "cedula": None, "usuario": r["usuario"],
                            "ciudad": r.get("ciudad_asignada", "Todas"), "cenco": r.get("cenco_asignado", "Todos"),
                        }

    try:
        ed_c = st.query_params.get("ed_c", "")
        ed_f = st.query_params.get("ed_f", "")
        if ed_c and ed_f:
            st.session_state["celda_click_pendiente"] = (str(ed_c).strip(), str(ed_f).strip()[:10])
            for k in ("p_fi", "p_ff", "p_ciu", "p_cli", "p_cmp"):
                val = st.query_params.get(k, "")
                if val:
                    st.session_state[f"url_{k}"] = val
            if st.query_params.get("p_cmp") == "1":
                st.session_state.modo_compacto = True
            del st.query_params["ed_c"]
            del st.query_params["ed_f"]
    except Exception:
        pass


def mostrar_flash():
    aviso = st.session_state.pop("flash_msg", None)
    if aviso:
        lvl, msg = aviso
        if lvl == "success":
            st.success(msg)
        elif lvl == "warning":
            st.warning(msg)
        else:
            st.error(msg)


if "auth" not in st.session_state:
    st.session_state.auth = {
        "autenticado": False, "rol": None, "nombre": None,
        "cedula": None, "usuario": None, "ciudad": "Todas", "cenco": "Todos",
    }
if "jornada_base" not in st.session_state:
    st.session_state.jornada_base = 7.0
if "modo_compacto" not in st.session_state:
    st.session_state.modo_compacto = False
if "db_conectada" not in st.session_state:
    cargar_todo(False)

restaurar_sesion_y_params_url()


# ==============================================================================
# 4. MOTOR DE CÁLCULO (JORNADA, PREFACTURA, EXCEL COLORIZADO, PROGRAMADO VS REAL)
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


def generar_excel_matriz_colorizada(df_rango: pd.DataFrame, fechas_rango: list[str], titulo_filtro: str) -> bytes:
    """Exporta la Matriz de Turnos con el mismo código de colores, totales y fila de cobertura."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Matriz_Turnos"
    ws.views.sheetView[0].showGridLines = True

    paleta = {
        "p-am":    ("DBEAFE", "1E40AF"),
        "p-mid":   ("D1FAE5", "065F46"),
        "p-pm":    ("FEF3C7", "92400E"),
        "p-apoyo": ("EDE9FE", "5B21B6"),
        "p-desc":  ("E2E8F0", "334155"),
        "p-vac":   ("CFFAFE", "155E75"),
        "p-inc":   ("FEE2E2", "991B1B"),
        "p-perm":  ("FCE7F3", "9D174D"),
    }

    thin = Border(
        left=Side(style="thin", color="CBD5E0"), right=Side(style="thin", color="CBD5E0"),
        top=Side(style="thin", color="CBD5E0"), bottom=Side(style="thin", color="CBD5E0"),
    )
    fill_navy = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    fill_df = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
    fill_tot = PatternFill(start_color="1E4E79", end_color="1E4E79", fill_type="solid")
    fill_zebra = PatternFill(start_color="EEF2F6", end_color="EEF2F6", fill_type="solid")
    fill_foot = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    total_cols = 3 + len(fechas_rango) + 5
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws.cell(
        row=1, column=1,
        value=f"SERGEM MENSAJERÍA S.A.S. — MATRIZ DE PROGRAMACIÓN ({titulo_filtro}) | Generado: {ahora_co().strftime('%d/%m/%Y %I:%M %p')}",
    ).font = Font(name="Calibri", size=12, bold=True, color="0F2942")
    ws.row_dimensions[1].height = 24

    headers = ["Colaborador", "Cédula", "Ciudad"]
    for fs in fechas_rango:
        dt_d = datetime.strptime(fs, "%Y-%m-%d").date()
        headers.append(f"{DIAS_ABR[dt_d.weekday()]} {dt_d.day:02d}/{fs[5:7]}")
    headers.extend(["Hrs Prog", "Ext", "Noct", "Dom/F", "Desc"])

    ws.row_dimensions[2].height = 26
    for c_i, h_txt in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c_i, value=h_txt)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin
        if 4 <= c_i < 4 + len(fechas_rango):
            fs_c = fechas_rango[c_i - 4]
            dt_c = datetime.strptime(fs_c, "%Y-%m-%d").date()
            cell.fill = fill_df if (dt_c.weekday() == 6 or fs_c in FESTIVOS_CO) else fill_navy
        elif c_i >= 4 + len(fechas_rango):
            cell.fill = fill_tot
        else:
            cell.fill = fill_navy

    cobertura_dia = {fs: 0 for fs in fechas_rango}
    grupos = list(df_rango.groupby(["ciudad", "mensajero", "cedula"]))
    row_curr = 3

    for idx_r, ((ciu, nom, ced), g) in enumerate(grupos):
        ws.row_dimensions[row_curr].height = 24
        es_par = (idx_r % 2 == 1)
        ws.cell(row=row_curr, column=1, value=str(nom)).alignment = Alignment(horizontal="left", vertical="center")
        c_ced = ws.cell(row=row_curr, column=2, value=str(ced))
        c_ced.alignment = Alignment(horizontal="center", vertical="center")
        c_ced.number_format = "@"
        ws.cell(row=row_curr, column=3, value=str(ciu)).alignment = Alignment(horizontal="left", vertical="center")

        for ci_l in (1, 2, 3):
            cl = ws.cell(row=row_curr, column=ci_l)
            cl.font = Font(name="Calibri", size=9.5, bold=(ci_l == 1), color="0F2942" if ci_l == 1 else "1A202C")
            cl.border = thin
            if es_par:
                cl.fill = fill_zebra

        tot_hrs = tot_ext = tot_noc = tot_df = 0.0
        cnt_desc = cnt_turnos = 0
        mapa_dia = {r["fecha"]: r for _, r in g.iterrows()}

        for d_i, fs in enumerate(fechas_rango):
            col_idx = 4 + d_i
            cell = ws.cell(row=row_curr, column=col_idx)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            if fs in mapa_dia:
                r = mapa_dia[fs]
                nov = str(r.get("tipo_novedad", "")).upper()
                hi = str(r.get("hora_prog_inicio") or "")[:5]
                hf = str(r.get("hora_prog_fin") or "")[:5]
                pv = str(r.get("punto_venta") or "").strip()
                cls_p = _clase_color_turno(nov, hi)
                bg_hex, fg_hex = paleta.get(cls_p, ("FFFFFF", "1A202C"))
                cell.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                cell.font = Font(name="Calibri", size=9, bold=True, color=fg_hex)
                if nov in ("TURNO", "APOYO"):
                    cobertura_dia[fs] += 1
                    cnt_turnos += 1
                    cell.value = f"{hi}-{hf}\n{pv[:14]}" if (hi and hf) else nov
                    ch = _calcular_horas_prog(fs, hi, hf, nov)
                    tot_hrs += ch["hrs"]
                    tot_ext += ch["ext"]
                    tot_noc += ch["noc"]
                    tot_df += ch["df"]
                else:
                    cod = "DESC" if nov == "DESCANSO" else ("VAC" if nov == "VACACIONES" else ("INC" if nov == "INCAPACIDAD" else nov[:4]))
                    if nov == "DESCANSO":
                        cnt_desc += 1
                    cell.value = cod
            elif es_par:
                cell.fill = fill_zebra

        t_base = 4 + len(fechas_rango)
        vals_t = [round(tot_hrs, 1), round(tot_ext, 1), round(tot_noc, 1), round(tot_df, 1), cnt_desc]
        for off, val_t in enumerate(vals_t):
            ct = ws.cell(row=row_curr, column=t_base + off, value=val_t)
            ct.alignment = Alignment(horizontal="center", vertical="center")
            ct.border = thin
            ct.font = Font(name="Calibri", size=9.5, bold=(off in (0, 4)), color="0F2942")
            if off == 4 and cnt_turnos >= 6 and cnt_desc == 0:
                ct.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                ct.font = Font(name="Calibri", size=9.5, bold=True, color="991B1B")
            elif es_par:
                ct.fill = fill_zebra

        row_curr += 1

    ws.row_dimensions[row_curr].height = 24
    ws.cell(row=row_curr, column=1, value=f"COBERTURA ACTIVA ({len(grupos)} pers.)")
    ws.cell(row=row_curr, column=2, value="—")
    ws.cell(row=row_curr, column=3, value="En turno / día")
    for d_i, fs in enumerate(fechas_rango):
        ws.cell(row=row_curr, column=4 + d_i, value=cobertura_dia[fs])
    for c_i in range(1, total_cols + 1):
        cf = ws.cell(row=row_curr, column=c_i)
        cf.fill = fill_foot
        cf.font = Font(name="Calibri", size=10, bold=True, color="0F2942")
        cf.alignment = Alignment(horizontal="center" if c_i > 1 else "left", vertical="center")
        cf.border = thin

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 16
    for c_i in range(4, 4 + len(fechas_rango)):
        ws.column_dimensions[get_column_letter(c_i)].width = 14
    for c_i in range(4 + len(fechas_rango), total_cols + 1):
        ws.column_dimensions[get_column_letter(c_i)].width = 10
    ws.freeze_panes = "D3"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def construir_comparativo_prog_vs_real(df_malla: pd.DataFrame, df_reg: pd.DataFrame, f_ini: str, f_fin: str, f_ciu: str) -> pd.DataFrame:
    if df_malla.empty:
        return pd.DataFrame()
    dm = df_malla.copy()
    dm["fecha"] = dm["fecha"].astype(str).str[:10]
    dm = dm[(dm["fecha"] >= f_ini) & (dm["fecha"] <= f_fin) & (dm["tipo_novedad"].isin(["TURNO", "APOYO"]))]
    if f_ciu != "Todas":
        dm = dm[dm["ciudad"] == f_ciu]
    if dm.empty:
        return pd.DataFrame()

    dr = df_reg.copy() if not df_reg.empty else pd.DataFrame()
    if not dr.empty:
        dr["fecha"] = dr["fecha"].astype(str).str[:10]
        dr = dr[dr["validacion"] != "Rechazado"]

    filas = []
    for _, rm in dm.iterrows():
        f_s = rm["fecha"]
        ced = _limpiar_txt(rm["cedula"])
        hi_prog = str(rm.get("hora_prog_inicio") or "")[:5]
        hf_prog = str(rm.get("hora_prog_fin") or "")[:5]

        match_r = pd.DataFrame()
        if not dr.empty:
            match_r = dr[(dr["fecha"] == f_s) & (dr["cedula"].astype(str).str.strip() == ced)]

        if match_r.empty:
            estado = "🚨 Sin marcación (Ausente / Pendiente)"
            hi_real, hf_real, h_net, min_ret, val_est = "—", "—", 0.0, 0, "Sin registro"
        else:
            rr = match_r.iloc[0]
            hi_real = str(rr.get("ingreso") or "")[:5]
            hf_real = str(rr.get("salida_turno") or "")[:5]
            h_net = float(rr.get("horas_netas") or 0)
            val_est = str(rr.get("validacion") or "")
            min_ret = 0
            if hi_prog and hi_real:
                try:
                    t_p = datetime.strptime(hi_prog, "%H:%M")
                    t_r = datetime.strptime(hi_real, "%H:%M")
                    min_ret = int((t_r - t_p).total_seconds() // 60)
                except Exception:
                    min_ret = 0
            if min_ret > 10:
                estado = f"⚠️ Llegada tarde (+{min_ret} min)"
            elif str(rr.get("punto_venta", "")).strip().upper() != str(rm.get("punto_venta", "")).strip().upper():
                estado = "🔄 Cumplió en otro punto"
            else:
                estado = "✅ Cumplió a tiempo"

        filas.append({
            "Fecha": f_s,
            "Ciudad": rm["ciudad"],
            "Cédula": ced,
            "Colaborador": rm["mensajero"],
            "Punto Programado": rm["punto_venta"],
            "Prog. Inicio": hi_prog,
            "Prog. Fin": hf_prog,
            "Real Ingreso": hi_real,
            "Real Salida": hf_real,
            "Hrs Netas": h_net,
            "Retraso (min)": max(0, min_ret),
            "Estado Cumplimiento": estado,
            "Validación": val_est,
        })
    return pd.DataFrame(filas).sort_values(by=["Fecha", "Estado Cumplimiento", "Colaborador"], ascending=[False, True, True])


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
# 5. MODALES INTERACTIVOS DE LA MATRIZ (EDICIÓN EN CELDA, CLONAR, PERMUTA)
# ==============================================================================
@st.dialog("✏️ Programar / Editar Novedad en Matriz", width="large")
def dialogo_editar_celda(cedula_ini: str | None = None, fecha_ini_str: str | None = None):
    df_p = st.session_state.get("df_personal", pd.DataFrame())
    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    df_c = st.session_state.get("df_cencos", pd.DataFrame())

    if df_p.empty:
        st.error("No hay colaboradores cargados en `personal`.")
        return

    df_act = df_p[df_p["estado"] == "Activo"].sort_values(by="nombre_completo")
    ops_pers = {f"{r['nombre_completo']} ({_limpiar_txt(r['cedula'])} - {r['ciudad']})": r for _, r in df_act.iterrows()}
    lista_lbls = list(ops_pers.keys())

    idx_p = 0
    if cedula_ini:
        for i, lbl in enumerate(lista_lbls):
            if f"({cedula_ini} -" in lbl:
                idx_p = i
                break

    sel_p_lbl = st.selectbox("👷 Colaborador:", lista_lbls, index=idx_p)
    r_pers = ops_pers[sel_p_lbl]
    ced_sel = _limpiar_txt(r_pers["cedula"])
    nom_sel = str(r_pers["nombre_completo"])
    ciu_pers = str(r_pers.get("ciudad") or "NACIONAL").upper()
    cc_pers = _limpiar_txt(r_pers.get("cenco_base") or "")

    f_base = datetime.strptime(fecha_ini_str, "%Y-%m-%d").date() if fecha_ini_str else hoy_co()

    reg_actual = None
    if not df_m.empty:
        df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
        match_m = df_m[(df_m["cedula"].astype(str).str.strip() == ced_sel) & (df_m["fecha"] == f_base.strftime("%Y-%m-%d"))]
        if not match_m.empty:
            reg_actual = match_m.iloc[0]

    nov_def = str(reg_actual.get("tipo_novedad", "TURNO")).upper() if reg_actual is not None else "TURNO"
    if nov_def not in TIPOS_NOVEDAD:
        nov_def = "TURNO"
    pv_def = str(reg_actual.get("punto_venta", "")) if reg_actual is not None else ""
    emp_def = str(reg_actual.get("empresa_cliente", "Grupo Éxito")) if reg_actual is not None else "Grupo Éxito"
    cc_def = _limpiar_txt(reg_actual.get("cenco")) if reg_actual is not None else cc_pers
    obs_def = str(reg_actual.get("observacion_malla", "")) if reg_actual is not None else ""
    hi_def = _parse_time_safe(reg_actual.get("hora_prog_inicio") if reg_actual is not None else None, time(8, 0))
    hf_def = _parse_time_safe(reg_actual.get("hora_prog_fin") if reg_actual is not None else None, time(17, 0))

    c1, c2 = st.columns(2)
    tipo_nov = c1.selectbox("📌 Concepto / Novedad:", TIPOS_NOVEDAD, index=TIPOS_NOVEDAD.index(nov_def))

    if tipo_nov in ("TURNO", "APOYO"):
        preset = c2.selectbox("⚡ Turno rápido (Plantilla):", list(PLANTILLAS_TURNO.keys()), index=len(PLANTILLAS_TURNO) - 1)
        if PLANTILLAS_TURNO[preset] is not None:
            hi_def, hf_def = PLANTILLAS_TURNO[preset]

        ch1, ch2 = st.columns(2)
        h_ini_sel = ch1.time_input("Hora Inicio:", value=hi_def, key=f"dlg_hi_{preset}_{ced_sel}_{f_base}")
        h_fin_sel = ch2.time_input("Hora Fin:", value=hf_def, key=f"dlg_hf_{preset}_{ced_sel}_{f_base}")

        ops_cc = {"(Mantener actual / Escribir manual)": None}
        if not df_c.empty:
            for _, rc in df_c.sort_values(by=["ciudad", "punto_venta"]).iterrows():
                ops_cc[f"{rc['cenco']} | {rc['empresa_cliente']} - {rc['punto_venta']} ({rc['ciudad']})"] = rc
        sel_cc_lbl = st.selectbox("🏢 Seleccionar CENCO del catálogo (opcional):", list(ops_cc.keys()))
        rc_sel = ops_cc[sel_cc_lbl]

        cp1, cp2, cp3 = st.columns([1.2, 1.5, 0.8])
        emp_in = cp1.text_input(
            "Cliente:",
            value=str(rc_sel["empresa_cliente"]) if rc_sel is not None else emp_def,
            key=f"dlg_emp_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
        pv_in = cp2.text_input(
            "Punto de Venta / Sede:",
            value=str(rc_sel["punto_venta"]) if rc_sel is not None else (pv_def or f"OPERACIÓN {ciu_pers}"),
            key=f"dlg_pv_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
        cc_in = cp3.text_input(
            "CENCO:",
            value=_limpiar_txt(rc_sel["cenco"]) if rc_sel is not None else cc_def,
            key=f"dlg_cc_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
    else:
        c2.info(f"Se aplicará novedad **{tipo_nov}** (sin horario laboral).")
        h_ini_sel, h_fin_sel = None, None
        emp_in, pv_in, cc_in = emp_def, (pv_def or ciu_pers), cc_def

    st.markdown("---")
    st.markdown("**📅 Rango de aplicación (Desde cuándo hasta cuándo aplicar esta programación):**")
    cr1, cr2, cr3 = st.columns([1, 1, 1.2])
    f_desde = cr1.date_input("Aplicar DESDE:", value=f_base)
    f_hasta = cr2.date_input("Aplicar HASTA:", value=f_base, min_value=f_desde)
    excluir_dom = cr3.checkbox("Omitir domingos en el rango", value=False)

    obs_in = st.text_input("📝 Observación / Nota:", value=obs_def, placeholder="Ej. Cobertura incapacidad, apoyo ruta o descanso compensatorio")

    fechas_aplicar = []
    cur = f_desde
    while cur <= f_hasta:
        if not (excluir_dom and cur.weekday() == 6):
            fechas_aplicar.append(cur.strftime("%Y-%m-%d"))
        cur += timedelta(days=1)

    st.caption(f"Se aplicará sobre **{len(fechas_aplicar)} día(s)** para **{nom_sel}**.")

    b1, b2 = st.columns([1.4, 1])
    if b1.button("💾 Aplicar Programación", type="primary", use_container_width=True):
        if not fechas_aplicar:
            st.warning("No hay días válidos en el rango.")
        else:
            congeladas = [fs for fs in fechas_aplicar if es_fecha_congelada(fs)]
            if congeladas:
                st.error(f"🔒 No se puede modificar: la fecha `{congeladas[0]}` pertenece a una quincena congelada.")
            else:
                filas = []
                for fs in fechas_aplicar:
                    filas.append({
                        "fecha": fs,
                        "cedula": ced_sel,
                        "mensajero": nom_sel,
                        "empresa_cliente": emp_in.strip() or "Grupo Éxito",
                        "cenco": _limpiar_txt(cc_in) or cc_pers,
                        "punto_venta": pv_in.strip() or ciu_pers,
                        "ciudad": ciu_pers,
                        "bloque": 1,
                        "hora_prog_inicio": h_ini_sel.strftime("%H:%M:%S") if h_ini_sel else None,
                        "hora_prog_fin": h_fin_sel.strftime("%H:%M:%S") if h_fin_sel else None,
                        "tipo_novedad": tipo_nov,
                        "jefe_zona_carga": st.session_state.auth["nombre"],
                        "observacion_malla": obs_in.strip(),
                    })
                ok, err = upsert_sb("malla_programacion", filas, on_conflict="fecha,cedula,bloque")
                if ok:
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("success", f"✅ Programación aplicada ({tipo_nov}) para {nom_sel} en {len(filas)} día(s).")
                    st.rerun()
                else:
                    st.error(f"Error al guardar: {err}")

    if b2.button("🗑️ Limpiar / Borrar Rango", use_container_width=True):
        if not fechas_aplicar:
            st.warning("Selecciona al menos 1 día.")
        else:
            ok, err = eliminar_malla_rango_sb(ced_sel, fechas_aplicar, bloque=1)
            if ok:
                cargar_todo(False)
                st.session_state["flash_msg"] = ("warning", f"🗑️ Se eliminó la programación de {nom_sel} en {len(fechas_aplicar)} día(s).")
                st.rerun()
            else:
                st.error(f"Error al borrar: {err}")


@st.dialog("📋 Clonar Semana Anterior", width="medium")
def dialogo_clonar_semana(ciudad_default: str):
    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    if df_m.empty:
        st.info("No hay datos de malla para clonar.")
        return

    hoy = hoy_co()
    lunes_act = hoy - timedelta(days=hoy.weekday())
    lunes_ant = lunes_act - timedelta(days=7)

    c1, c2 = st.columns(2)
    f_orig = c1.date_input("Lunes semana ORIGEN:", value=lunes_ant)
    f_dest = c2.date_input("Lunes semana DESTINO:", value=lunes_act)

    ciudades = ["Todas"] + sorted(df_m["ciudad"].dropna().astype(str).unique().tolist())
    idx_c = ciudades.index(ciudad_default) if ciudad_default in ciudades else 0
    ciu_clon = st.selectbox("Filtrar Ciudad a clonar:", ciudades, index=idx_c)
    solo_turnos = st.checkbox("Clonar solo turnos, apoyos y descansos (omitir incapacidades/permisos)", value=True)

    st.caption(
        f"Se copiarán los 7 días del **{f_orig.strftime('%Y-%m-%d')} al {(f_orig + timedelta(days=6)).strftime('%Y-%m-%d')}** "
        f"hacia el **{f_dest.strftime('%Y-%m-%d')} al {(f_dest + timedelta(days=6)).strftime('%Y-%m-%d')}**."
    )

    if st.button("🚀 Ejecutar Clonación de Semana", type="primary", use_container_width=True):
        df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
        fechas_orig = [(f_orig + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(7)]
        sub = df_m[df_m["fecha"].isin(fechas_orig)].copy()
        if ciu_clon != "Todas":
            sub = sub[sub["ciudad"] == ciu_clon]
        if solo_turnos:
            sub = sub[sub["tipo_novedad"].isin(["TURNO", "APOYO", "DESCANSO"])]

        if sub.empty:
            st.warning("No se encontraron registros en la semana origen con esos filtros.")
            return

        delta_dias = (f_dest - f_orig).days
        filas_new = []
        for _, r in sub.iterrows():
            dt_o = datetime.strptime(r["fecha"], "%Y-%m-%d").date()
            f_nueva = (dt_o + timedelta(days=delta_dias)).strftime("%Y-%m-%d")
            if es_fecha_congelada(f_nueva):
                continue
            filas_new.append({
                "fecha": f_nueva,
                "cedula": _limpiar_txt(r["cedula"]),
                "mensajero": str(r["mensajero"]),
                "empresa_cliente": str(r["empresa_cliente"]),
                "cenco": _limpiar_txt(r["cenco"]),
                "punto_venta": str(r["punto_venta"]),
                "ciudad": str(r["ciudad"]),
                "bloque": int(r.get("bloque") or 1),
                "hora_prog_inicio": r.get("hora_prog_inicio") if pd.notna(r.get("hora_prog_inicio")) else None,
                "hora_prog_fin": r.get("hora_prog_fin") if pd.notna(r.get("hora_prog_fin")) else None,
                "tipo_novedad": str(r["tipo_novedad"]),
                "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": f"Clonado desde {r['fecha']}",
            })

        if not filas_new:
            st.warning("No hubo filas válidas para clonar (revisa si la quincena destino está congelada).")
            return

        ok, err = upsert_sb("malla_programacion", filas_new, on_conflict="fecha,cedula,bloque")
        if ok:
            cargar_todo(False)
            st.session_state["flash_msg"] = ("success", f"✅ Semana clonada: {len(filas_new)} turnos/descansos generados.")
            st.rerun()
        else:
            st.error(f"Error al clonar: {err}")


@st.dialog("🔄 Intercambiar Turno (Permuta entre Colaboradores)", width="medium")
def dialogo_permuta():
    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    if df_m.empty:
        st.info("No hay turnos cargados para permutar.")
        return

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    f_perm = st.date_input("📅 Fecha de la permuta:", value=hoy_co())
    f_str = f_perm.strftime("%Y-%m-%d")

    sub = df_m[df_m["fecha"] == f_str].sort_values(by="mensajero")
    if len(sub) < 2:
        st.warning(f"Se necesitan al menos 2 colaboradores programados el {f_str} para intercambiar turnos.")
        return

    ops = {
        f"{r['mensajero']} ({r['ciudad']} | {r['tipo_novedad']} {str(r.get('hora_prog_inicio') or '')[:5]}-{str(r.get('hora_prog_fin') or '')[:5]} {r['punto_venta']})": r
        for _, r in sub.iterrows()
    }
    lbls = list(ops.keys())
    p1 = ops[st.selectbox("👷 Colaborador A:", lbls, index=0)]
    p2 = ops[st.selectbox("👷 Colaborador B:", lbls, index=min(1, len(lbls) - 1))]

    if st.button("🔄 Confirmar Intercambio de Turno", type="primary", use_container_width=True):
        if _limpiar_txt(p1["cedula"]) == _limpiar_txt(p2["cedula"]):
            st.error("Selecciona dos colaboradores distintos.")
            return
        if es_fecha_congelada(f_str):
            st.error("🔒 Esta fecha pertenece a una quincena congelada.")
            return

        nota = f"Permuta {p1['mensajero']} <-> {p2['mensajero']}"
        filas_sw = [
            {
                "fecha": f_str, "cedula": _limpiar_txt(p1["cedula"]), "mensajero": str(p1["mensajero"]),
                "empresa_cliente": str(p2["empresa_cliente"]), "cenco": _limpiar_txt(p2["cenco"]),
                "punto_venta": str(p2["punto_venta"]), "ciudad": str(p2["ciudad"]), "bloque": 1,
                "hora_prog_inicio": p2.get("hora_prog_inicio") if pd.notna(p2.get("hora_prog_inicio")) else None,
                "hora_prog_fin": p2.get("hora_prog_fin") if pd.notna(p2.get("hora_prog_fin")) else None,
                "tipo_novedad": str(p2["tipo_novedad"]), "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": nota,
            },
            {
                "fecha": f_str, "cedula": _limpiar_txt(p2["cedula"]), "mensajero": str(p2["mensajero"]),
                "empresa_cliente": str(p1["empresa_cliente"]), "cenco": _limpiar_txt(p1["cenco"]),
                "punto_venta": str(p1["punto_venta"]), "ciudad": str(p1["ciudad"]), "bloque": 1,
                "hora_prog_inicio": p1.get("hora_prog_inicio") if pd.notna(p1.get("hora_prog_inicio")) else None,
                "hora_prog_fin": p1.get("hora_prog_fin") if pd.notna(p1.get("hora_prog_fin")) else None,
                "tipo_novedad": str(p1["tipo_novedad"]), "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": nota,
            },
        ]
        ok, err = upsert_sb("malla_programacion", filas_sw, on_conflict="fecha,cedula,bloque")
        if ok:
            cargar_todo(False)
            st.session_state["flash_msg"] = ("success", f"🔄 Permuta aplicada exitosamente para el {f_str}.")
            st.rerun()
        else:
            st.error(f"Error: {err}")


# ==============================================================================
# 6. PANTALLA DE LOGIN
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
                            "cedula": _limpiar_txt(r["cedula"]), "usuario": None,
                            "ciudad": r.get("ciudad", ""), "cenco": r.get("cenco_base", ""),
                        }
                        guardar_sesion_url(st.session_state.auth)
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
                            "cedula": None, "usuario": r["usuario"],
                            "ciudad": r.get("ciudad_asignada", "Todas"), "cenco": r.get("cenco_asignado", "Todos"),
                        }
                        guardar_sesion_url(st.session_state.auth)
                        st.rerun()


# ==============================================================================
# 7. VISTA MENSAJERO: MARCACIÓN + MI PROGRAMACIÓN EN CALENDARIO
# ==============================================================================
def render_vista_mensajero():
    auth = st.session_state.auth
    ced = _limpiar_txt(auth["cedula"])
    mostrar_flash()
    st.markdown(
        f'<div class="role-strip">👷 <b>{html.escape(auth["nombre"])}</b> | Cédula: <b>{ced}</b> | Ciudad base: <b>{html.escape(str(auth["ciudad"]))}</b></div>',
        unsafe_allow_html=True,
    )

    tab_marc, tab_prog = st.tabs(["⏱️ 1. Registrar Turno del Día", "📅 2. Mi Programación y Mis Turnos"])

    with tab_marc:
        fecha_op = st.date_input("Fecha del turno:", value=hoy_co(), max_value=hoy_co(), key="m_fecha_op")
        f_str = fecha_op.strftime("%Y-%m-%d")

        if es_fecha_congelada(f_str):
            st.error(f"🔒 La quincena del **{f_str}** se encuentra congelada y no permite nuevas marcaciones.")
            return

        df_malla = st.session_state.get("df_malla", pd.DataFrame())
        malla_hoy = (
            df_malla[
                (df_malla["cedula"].astype(str).str.strip() == ced)
                & (df_malla["fecha"].astype(str).str[:10] == f_str)
            ].copy()
            if not df_malla.empty else pd.DataFrame()
        )

        if malla_hoy.empty:
            st.warning(f"🔒 No tienes turno programado en la malla para el **{f_str}**. Revisa tu calendario en la pestaña 2.")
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
                        st.session_state["flash_msg"] = ("success", f"✅ Marcación {id_reg} guardada correctamente.")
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
# 8. MATRIZ VISUAL INTERACTIVA + SEMÁFORO DE COBERTURA + PROGRAMADO VS REAL
# ==============================================================================
def _render_matriz_html(
    df_rango: pd.DataFrame,
    fechas_rango: list[str],
    alto_expandido: bool,
    url_base_params: dict,
):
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
        '<span style="margin-left:auto;color:#0F2942;font-weight:700;font-size:0.76rem;">🖱️ Haz clic en cualquier casilla para editar o aplicar novedad por rango de fechas</span>'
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
    umbral_hrs_alerta = round(len(fechas_rango) / 7.0 * 48.0, 1)

    for idx_row, ((ciu, nom, ced), g) in enumerate(grupos):
        cls_zebra = "r-odd" if idx_row % 2 == 0 else "r-even"
        tot_hrs = tot_ext = tot_noc = tot_df = 0.0
        cnt_desc = cnt_turnos = 0

        mapa_dia = {r["fecha"]: r for _, r in g.iterrows()}
        day_tds = []
        for fs in fechas_rango:
            q_link = dict(url_base_params)
            q_link["ed_c"] = str(ced)
            q_link["ed_f"] = fs
            href = "?" + urlencode(q_link)

            if fs in mapa_dia:
                r = mapa_dia[fs]
                nov = str(r.get("tipo_novedad", "")).upper()
                hi = str(r.get("hora_prog_inicio") or "")[:5]
                hf = str(r.get("hora_prog_fin") or "")[:5]
                pv = str(r.get("punto_venta") or "").strip()
                obs_m = str(r.get("observacion_malla") or "").strip()
                tooltip = html.escape(f"Clic para editar | {nom} | {fs} | {nov} | {pv} | {hi}-{hf} | {obs_m}")
                cls_pill = _clase_color_turno(nov, hi)

                if nov in ("TURNO", "APOYO"):
                    cobertura_dia[fs] += 1
                    cnt_turnos += 1
                    etq = f"{hi}-{hf}" if (hi and hf) else nov
                    pv_corto = html.escape(pv[:14]) if pv else ""
                    sub_html = f'<span class="pill-sub">{pv_corto}</span>' if pv_corto else ""
                    inner = f'<span class="pill {cls_pill}">{html.escape(etq)}{sub_html}</span>'
                    c_h = _calcular_horas_prog(fs, hi, hf, nov)
                    tot_hrs += c_h["hrs"]
                    tot_ext += c_h["ext"]
                    tot_noc += c_h["noc"]
                    tot_df += c_h["df"]
                else:
                    cod = "DESC" if nov == "DESCANSO" else ("VAC" if nov == "VACACIONES" else ("INC" if nov == "INCAPACIDAD" else nov[:4]))
                    if nov == "DESCANSO":
                        cnt_desc += 1
                    inner = f'<span class="pill {cls_pill}">{cod}</span>'
                day_tds.append(f'<td class="day-cell"><a class="cell-link" href="{href}" target="_self" title="{tooltip}">{inner}</a></td>')
            else:
                tip_e = html.escape(f"Clic para asignar turno o novedad a {nom} el {fs}")
                day_tds.append(f'<td class="day-cell"><a class="cell-link" href="{href}" target="_self" title="{tip_e}"><span class="cell-empty-hint">+</span></a></td>')

        cls_desc = " desc-alert" if (cnt_turnos >= 6 and cnt_desc == 0) else " desc-ok"
        cls_hrs = " hrs-over" if tot_hrs > umbral_hrs_alerta else ""
        rows_html.append(
            f'<tr class="{cls_zebra}">'
            f'<td class="st-l1" title="{html.escape(str(nom))}">{html.escape(str(nom))}</td>'
            f'<td class="st-l2">{html.escape(str(ced))}</td>'
            f'<td class="st-l3" title="{html.escape(str(ciu))}">{html.escape(str(ciu))}</td>'
            + "".join(day_tds)
            + f'<td class="st-r1{cls_hrs}" title="Carga horaria programada">{tot_hrs:.1f}</td>'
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


def _render_semaforo_cobertura(df_rango: pd.DataFrame, fechas_rango: list[str], min_requerido: int):
    sub_t = df_rango[df_rango["tipo_novedad"].isin(["TURNO", "APOYO"])].copy()
    if sub_t.empty:
        st.info("No hay turnos activos en el rango para evaluar cobertura.")
        return

    piv = sub_t.pivot_table(index=["ciudad", "punto_venta"], columns="fecha", values="cedula", aggfunc="nunique", fill_value=0)
    for fs in fechas_rango:
        if fs not in piv.columns:
            piv[fs] = 0
    piv = piv[fechas_rango].reset_index().sort_values(by=["ciudad", "punto_venta"])

    th_d = "".join(f'<th class="day-cell">{DIAS_ABR[datetime.strptime(fs, "%Y-%m-%d").weekday()]} {fs[8:10]}/{fs[5:7]}</th>' for fs in fechas_rango)
    thead = f'<thead><tr><th class="st-l1">Punto de Venta / Sede</th><th class="st-l2">Ciudad</th><th class="st-l3">Mín. Req.</th>{th_d}</tr></thead>'

    body = []
    for idx_r, (_, r) in enumerate(piv.iterrows()):
        cls_z = "r-odd" if idx_r % 2 == 0 else "r-even"
        tds = []
        for fs in fechas_rango:
            val = int(r[fs])
            cls_s = "sem-red" if val == 0 else ("sem-yel" if val < min_requerido else "sem-grn")
            tds.append(f'<td class="day-cell {cls_s}">{val}</td>')
        body.append(
            f'<tr class="{cls_z}"><td class="st-l1">{html.escape(str(r["punto_venta"]))}</td>'
            f'<td class="st-l2">{html.escape(str(r["ciudad"]))}</td><td class="st-l3">{min_requerido} pers.</td>'
            + "".join(tds) + '</tr>'
        )
    st.markdown(f'<div class="malla-scroll-box" style="min-height:320px;"><table class="malla-tbl">{thead}<tbody>{"".join(body)}</tbody></table></div>', unsafe_allow_html=True)


def render_tab_malla():
    mostrar_flash()
    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    df_p = st.session_state.get("df_personal", pd.DataFrame()).copy()
    df_r = st.session_state.get("df_registros", pd.DataFrame()).copy()

    celda_pend = st.session_state.pop("celda_click_pendiente", None)
    if celda_pend:
        dialogo_editar_celda(cedula_ini=celda_pend[0], fecha_ini_str=celda_pend[1])

    if df_m.empty:
        st.info("Aún no hay programación cargada en `malla_programacion`. Usa el botón de abajo para asignar el primer turno.")
        if st.button("➕ Asignar Primer Turno", type="primary"):
            dialogo_editar_celda()
        return

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    ciudad_usr = st.session_state.auth.get("ciudad", "Todas")
    hoy = hoy_co()
    lunes_actual = hoy - timedelta(days=hoy.weekday())

    url_fi = st.session_state.pop("url_p_fi", None)
    url_ff = st.session_state.pop("url_p_ff", None)
    url_ciu = st.session_state.pop("url_p_ciu", None)
    url_cli = st.session_state.pop("url_p_cli", None)

    c_p, c_fi, c_ff, c_exp = st.columns([1.35, 1.0, 1.0, 1.05])
    atajo_opts = ["Personalizado (usar calendario)", "Semana Ant. + Actual (14 días)", "Mes Diciembre 2026", "Quincena 16-31 Dic 2026"]
    atajo = c_p.selectbox("⚡ Atajo de periodo:", atajo_opts, index=0 if url_fi else 1)

    if url_fi and url_ff:
        def_ini = datetime.strptime(url_fi, "%Y-%m-%d").date()
        def_fin = datetime.strptime(url_ff, "%Y-%m-%d").date()
    elif atajo.startswith("Semana Ant."):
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
    ciu_pref = url_ciu if url_ciu in ciudades else (ciudad_usr if ciudad_usr in ciudades else "Todas")
    idx_c = (ciudades.index(ciu_pref) + 1) if ciu_pref in ciudades else 0
    f_ciu = cf1.selectbox("📍 Ciudad:", ["Todas"] + ciudades, index=idx_c)

    clientes = sorted(df_m["empresa_cliente"].dropna().astype(str).unique().tolist())
    idx_cli = (clientes.index(url_cli) + 1) if url_cli in clientes else 0
    f_cli = cf2.selectbox("🏢 Cliente:", ["Todos"] + clientes, index=idx_cli)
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

    if (f_fin - f_ini).days + 1 > 45:
        st.warning("⚠️ El rango visual máximo recomendado es de 45 días.")
        f_fin = f_ini + timedelta(days=44)

    fechas_rango = [(f_ini + timedelta(days=i)).strftime("%Y-%m-%d") for i in range((f_fin - f_ini).days + 1)]
    df_rango = df_f[df_f["fecha"].isin(fechas_rango)].copy()

    # Barra de acciones operativas (reemplaza la pestaña Editar/Cargar)
    ba1, ba2, ba3, ba4 = st.columns([1.2, 1.15, 1.15, 1.35])
    if ba1.button("➕ Asignar / Editar Turno", type="primary", use_container_width=True):
        dialogo_editar_celda()
    if ba2.button("📋 Clonar Semana Anterior", use_container_width=True):
        dialogo_clonar_semana(f_ciu)
    if ba3.button("🔄 Permuta (Intercambiar)", use_container_width=True):
        dialogo_permuta()
    with ba4:
        if not df_rango.empty:
            xls_mat = generar_excel_matriz_colorizada(df_rango, fechas_rango, f"{f_ciu} | {f_ini} a {f_fin}")
            st.download_button(
                "📥 Exportar Matriz Color (.xlsx)",
                data=xls_mat,
                file_name=f"MATRIZ_SERGEM_{f_ciu}_{f_ini.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.button("📥 Exportar Matriz Color (.xlsx)", disabled=True, use_container_width=True)

    sub_mat, sub_sem, sub_cmp, sub_disp = st.tabs([
        "📊 Tablero Visual de Turnos",
        "🚦 Semáforo de Cobertura por Sede",
        "⏱️ Programado vs. Ejecutado (Ausentismo)",
        "🟢 Personal Disponible / Resumen",
    ])

    with sub_mat:
        if df_rango.empty:
            st.warning("No hay programación en el rango de fechas seleccionado. Usa **➕ Asignar / Editar Turno** o **📋 Clonar Semana Anterior**.")
        else:
            sid_val = f"{st.session_state.auth.get('rol')}:{st.session_state.auth.get('usuario') or st.session_state.auth.get('cedula') or ''}"
            url_params = {
                "sid": sid_val,
                "p_fi": f_ini.strftime("%Y-%m-%d"),
                "p_ff": f_fin.strftime("%Y-%m-%d"),
                "p_ciu": f_ciu,
                "p_cli": f_cli,
                "p_cmp": "1" if st.session_state.modo_compacto else "0",
            }
            _render_matriz_html(df_rango, fechas_rango, st.session_state.modo_compacto, url_params)

    with sub_sem:
        sc1, sc2 = st.columns([1, 2.5])
        min_req = sc1.number_input("Mínimo de colaboradores por sede/día:", min_value=1, max_value=20, value=1, step=1)
        sc2.caption("🔴 `0` = Sin cobertura | 🟡 `< mínimo` = Cobertura incompleta | 🟢 `>= mínimo` = Cubierto.")
        if not df_rango.empty:
            _render_semaforo_cobertura(df_rango, fechas_rango, int(min_req))
        else:
            st.info("Sin datos en el rango.")

    with sub_cmp:
        st.caption("Compara automáticamente los turnos programados en `malla_programacion` contra las marcaciones reales en `registros_diarios`.")
        df_comp = construir_comparativo_prog_vs_real(df_m, df_r, f_ini.strftime("%Y-%m-%d"), f_fin.strftime("%Y-%m-%d"), f_ciu)
        if df_comp.empty:
            st.info("No hay turnos programados en el rango para comparar.")
        else:
            tot_p = len(df_comp)
            cumpl = int(df_comp["Estado Cumplimiento"].str.startswith("✅").sum())
            tardes = int(df_comp["Estado Cumplimiento"].str.startswith("⚠️").sum())
            aus = int(df_comp["Estado Cumplimiento"].str.startswith("🚨").sum())
            kc1, kc2, kc3, kc4 = st.columns(4)
            kc1.metric("📅 Turnos Programados", f"{tot_p}")
            kc2.metric("✅ A Tiempo", f"{cumpl}")
            kc3.metric("⚠️ Llegadas Tarde", f"{tardes}")
            kc4.metric("🚨 Sin Marcación", f"{aus}")
            st.dataframe(df_comp, use_container_width=True, hide_index=True)

    with sub_disp:
        c_d1, c_d2 = st.columns([1.2, 2.2])
        f_check = c_d1.date_input("🔎 Consultar personal disponible el día:", value=hoy)
        f_chk_s = f_check.strftime("%Y-%m-%d")
        if not df_p.empty:
            act_p = df_p[df_p["estado"] == "Activo"].copy()
            if f_ciu != "Todas":
                act_p = act_p[act_p["ciudad"] == f_ciu]
            prog_dia = set(df_m[df_m["fecha"] == f_chk_s]["cedula"].astype(str).str.strip().tolist())
            libres = act_p[~act_p["cedula"].astype(str).str.strip().isin(prog_dia)]
            c_d2.info(f"🟢 Hay **{len(libres)} colaborador(es) activos sin programación** el **{f_chk_s}** (filtro: {f_ciu}).")
            st.dataframe(libres[["cedula", "nombre_completo", "ciudad", "celular", "placa", "vehiculo", "cenco_base"]], use_container_width=True, hide_index=True)

        if not df_rango.empty:
            st.markdown("**Resumen por Cliente y Ciudad (en el rango seleccionado)**")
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


# ==============================================================================
# 9. PREFACTURA Y GLOSAS (ADMIN Y AUDITOR CLIENTE) + CONGELAMIENTO DE CORTES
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
    mostrar_flash()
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
    quincenas_disp = sorted(df_pref["Quincena"].unique().tolist(), reverse=True)
    f_q = c1.selectbox("📆 Quincena:", ["Todas"] + quincenas_disp, key=f"pf_q_{modo_auditor}")
    f_cli = c2.selectbox("🏢 Cliente:", ["Todos"] + sorted(df_pref["Cliente"].unique().tolist()), key=f"pf_cli_{modo_auditor}")
    f_ciu = c3.selectbox("📍 Ciudad:", ["Todas"] + sorted(df_pref["Ciudad"].unique().tolist()), key=f"pf_ciu_{modo_auditor}")
    f_est = c4.selectbox("🔍 Estado:", ["Todos"] + ESTADOS_AUDITORIA, key=f"pf_est_{modo_auditor}")

    df_v = df_pref.copy()
    if f_q != "Todas":
        df_v = df_v[df_v["Quincena"] == f_q]
    if f_cli != "Todos":
        df_v = df_v[df_v["Cliente"] == f_cli]
    if f_ciu != "Todos":
        df_v = df_v[df_v["Ciudad"] == f_ciu]
    if f_est != "Todos":
        df_v = df_v[df_v["Estado Auditoría"] == f_est]

    cortes_cong = obtener_cortes_congelados_set()
    if f_q != "Todas" and f_q in cortes_cong:
        st.warning(f"🔒 El corte **{f_q}** está congelado (solo lectura).")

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
                st.warning("Ejecuta el SQL de `prefactura_glosas` en Supabase para habilitar el guardado en línea.")
            else:
                filas_g = []
                for _, r in ed_pf.iterrows():
                    if str(r["Quincena"]) in cortes_cong:
                        continue
                    filas_g.append({
                        "quincena": str(r["Quincena"]), "cenco": str(r["CENCO"]), "cedula": str(r["Cédula"]),
                        "obs_cliente": str(r["Observación Cliente"] or ""),
                        "resp_sergem": str(r["Respuesta SERGEM"] or ""),
                        "estado_auditoria": str(r["Estado Auditoría"]),
                        "actualizado_por": st.session_state.auth["nombre"],
                    })
                if not filas_g:
                    st.warning("Todas las filas mostradas pertenecen a cortes congelados.")
                else:
                    ok, err = upsert_sb("prefactura_glosas", filas_g, on_conflict="quincena,cenco,cedula")
                    if ok:
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", "✅ Glosas y estados de auditoría guardados.")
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

    if not modo_auditor and st.session_state.auth.get("rol") == "admin_sergem":
        with st.expander("🔒 Congelamiento de Cortes Quincenales (Protección de Históricos Facturados)", expanded=False):
            if not st.session_state.get("tabla_cortes_ok", False):
                st.info("Ejecuta el SQL de `cortes_cerrados` en Supabase para activar el congelamiento de quincenas.")
            else:
                cc1, cc2, cc3 = st.columns([1.3, 1, 1])
                q_sel = cc1.selectbox("Selecciona Quincena:", quincenas_disp, key="sel_q_cong")
                if cc2.button("🔒 Congelar Corte", use_container_width=True):
                    ok, err = upsert_sb("cortes_cerrados", [{"quincena": q_sel, "cerrado_por": st.session_state.auth["nombre"]}], on_conflict="quincena")
                    if ok:
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", f"🔒 Corte {q_sel} congelado.")
                        st.rerun()
                    else:
                        st.error(err)
                if cc3.button("🔓 Reabrir Corte", use_container_width=True):
                    ok, err = eliminar_corte_sb(q_sel)
                    if ok:
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("warning", f"🔓 Corte {q_sel} reabierto.")
                        st.rerun()
                    else:
                        st.error(err)


# ==============================================================================
# 10. MARCACIONES DIARIAS, DIGITACIÓN RÁPIDA, NÓMINA, USUARIOS Y TARIFAS
# ==============================================================================
def render_tab_marcaciones(solo_mi_zona: bool = False):
    mostrar_flash()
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
        cambios, bloqueados = 0, 0
        mapa_orig = df_v.set_index("id_reg").to_dict(orient="index")
        for _, r in ed_v.iterrows():
            id_r = str(r["id_reg"])
            orig = mapa_orig.get(id_r, {})
            if (
                str(r["validacion"]) != str(orig.get("validacion"))
                or str(r["observacion_soporte"]) != str(orig.get("observacion_soporte"))
                or str(r["vehiculo"]) != str(orig.get("vehiculo"))
            ):
                if es_fecha_congelada(str(r["fecha"])):
                    bloqueados += 1
                    continue
                ok, _ = actualizar_registro_sb(id_r, {
                    "validacion": str(r["validacion"]),
                    "validado_por": st.session_state.auth["nombre"],
                    "observacion_soporte": str(r["observacion_soporte"] or ""),
                    "vehiculo": str(r["vehiculo"]),
                })
                if ok:
                    cambios += 1
        if bloqueados:
            st.warning(f"🔒 {bloqueados} registro(s) omitidos porque pertenecen a una quincena congelada.")
        if cambios:
            cargar_todo(False)
            st.session_state["flash_msg"] = ("success", f"✅ {cambios} marcación(es) actualizadas.")
            st.rerun()
        elif not bloqueados:
            st.info("No se detectaron cambios nuevos.")


def render_tab_digitacion_rapida():
    mostrar_flash()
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
            f_str = f_t.strftime("%Y-%m-%d")
            if es_fecha_congelada(f_str):
                st.error(f"🔒 La quincena de {f_str} está congelada.")
                return
            calc = calcular_jornada(f_t, h_in, h_sa, h_ra, h_out, st.session_state.jornada_base, sin_almuerzo=turno_der, media_jornada=es_mj)
            df_reg = st.session_state.get("df_registros", pd.DataFrame())
            id_reg = f"REG-{ahora_co().strftime('%Y%m%d')}-{(len(df_reg) + 1):04d}"
            pref = "[MEDIA JORNADA AM] " if es_mj_am else ("[MEDIA JORNADA PM] " if es_mj_pm else "")
            fila = {
                "id_reg": id_reg, "fecha": f_str, "dia": f_t.day,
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
                st.session_state["flash_msg"] = ("success", f"✅ Turno {id_reg} guardado correctamente.")
                st.rerun()
            else:
                st.error(f"Error: {err}")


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


def render_tab_personal_y_usuarios():
    mostrar_flash()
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
                st.session_state["flash_msg"] = ("success", "✅ Usuarios actualizados en Supabase.")
                st.rerun()
            else:
                st.error(f"Error: {err}")

    st.markdown("### 👷 Base Maestra de Personal (`personal`)")
    st.dataframe(st.session_state.get("df_personal", pd.DataFrame()), use_container_width=True, hide_index=True)


def render_tab_tarifas():
    mostrar_flash()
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
            st.session_state["flash_msg"] = ("success", "✅ Tarifas y CENCOs guardados en Supabase.")
            st.rerun()
        else:
            st.error(f"Error: {err}")


# ==============================================================================
# 11. CONTROLADOR PRINCIPAL CON ARQUITECTURA DE ROLES COMPLETA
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
                "cedula": None, "usuario": None, "ciudad": "Todas", "cenco": "Todos",
            }
            st.session_state.modo_compacto = False
            guardar_sesion_url(st.session_state.auth)
            st.rerun()
        st.divider()
        st.info("⏱️ **Reglas:** Jornada base **7.0h** (**3.5h** media jornada), turno derecho y recargo nocturno **7pm–6am**.")
        cortes_c = sorted(obtener_cortes_congelados_set())
        if cortes_c:
            st.caption(f"🔒 **Cortes congelados:** {', '.join(cortes_c)}")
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
