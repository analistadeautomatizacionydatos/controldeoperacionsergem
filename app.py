import base64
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
TIPOS_NOVEDAD = ["TURNO", "APOYO", "DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO"]


def ahora_co() -> datetime:
    return datetime.now(TZ_CO)


def hoy_co() -> date:
    return ahora_co().date()


def _limpiar_txt(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


# ==============================================================================
# 2. ESTILOS CORPORATIVOS SERGEM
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
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important; border-right: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] * { color: #1A202C !important; }
    h1, h2, h3, h4, p, label, .stMarkdown, .stCaption { color: #1A202C !important; }

    .sergem-header {
        background: #FFFFFF; border: 1px solid #DCE4EC; border-radius: 14px;
        overflow: hidden; margin-bottom: 1.1rem;
        box-shadow: 0 4px 14px rgba(15, 41, 66, 0.08);
    }
    .sergem-header-top {
        display: flex; align-items: center; justify-content: space-between;
        padding: 0.9rem 1.6rem; border-bottom: 3px solid #D32F2F; flex-wrap: wrap; gap: 1rem;
    }
    .sergem-header-top img { max-height: 58px; width: auto; object-fit: contain; }
    .sergem-header-title { flex: 1; text-align: center; min-width: 240px; }
    .sergem-header-title h2 { margin: 0 !important; color: #0F2942 !important; font-size: 1.28rem !important; font-weight: 800 !important; }
    .sergem-tag {
        display: inline-block; background: #F1F5F9; color: #0F2942 !important;
        font-size: 0.72rem; font-weight: 700; text-transform: uppercase;
        letter-spacing: 0.05em; padding: 3px 10px; border-radius: 999px;
        border: 1px solid #CBD5E1; margin-bottom: 4px;
    }
    .sergem-header-sub {
        background: linear-gradient(135deg, #0F2942 0%, #1E4E79 100%);
        padding: 0.65rem 1.6rem; display: flex; justify-content: space-between;
        align-items: center; flex-wrap: wrap; gap: 0.5rem;
    }
    .sergem-header-sub p { margin: 0 !important; color: #E2E8F0 !important; font-size: 0.86rem !important; }
    .badge-pill {
        display: inline-block; background: rgba(255,255,255,0.16);
        border: 1px solid rgba(255,255,255,0.35); color: #FFFFFF !important;
        padding: 2px 10px; border-radius: 20px; font-size: 0.74rem; font-weight: 600; margin-left: 6px;
    }
    div[data-testid="stMetric"] {
        background: #FFFFFF !important; border: 1px solid #E2E8F0 !important;
        border-left: 4px solid #1E4E79 !important; padding: 0.85rem 1rem !important;
        border-radius: 10px !important; box-shadow: 0 2px 6px rgba(0,0,0,0.04) !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] * { color: #0F2942 !important; font-weight: 700 !important; }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px; background: #E2E8F0 !important; padding: 5px; border-radius: 10px; flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] { border-radius: 8px; padding: 7px 14px; font-weight: 600; }
    .stTabs [aria-selected="true"] { background: #0F2942 !important; }
    .stTabs [aria-selected="true"] p { color: #FFFFFF !important; }
    button[kind="primary"], div[data-testid="stFormSubmitButton"] button, div[data-testid="stDownloadButton"] button {
        background-color: #0F2942 !important; border: 1px solid #0F2942 !important; color: #FFFFFF !important;
    }
    button[kind="primary"] *, div[data-testid="stFormSubmitButton"] button *, div[data-testid="stDownloadButton"] button * {
        color: #FFFFFF !important; font-weight: 600 !important;
    }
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
    html = (
        '<div class="sergem-header">'
        '<div class="sergem-header-top">'
        f'<div>{logo_html}</div>'
        '<div class="sergem-header-title">'
        '<div class="sergem-tag">Plataforma Nacional &bull; Operaciones y Automatización</div>'
        '<h2>Control de Mallas, Asistencia, Nómina y Facturación</h2>'
        '</div>'
        '<div style="width:120px;"></div>'
        '</div>'
        '<div class="sergem-header-sub">'
        '<p>Gestión unificada para Coordinadores de Zona, Mensajeros, Dirección Administrativa y Gerencia.</p>'
        f'{badges_html}'
        '</div>'
        '</div>'
    )
    st.markdown(html, unsafe_allow_html=True)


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


def actualizar_validacion_sb(id_reg: str, validacion: str, validado_por: str, obs: str) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("registros_diarios").update({
            "validacion": validacion,
            "validado_por": validado_por,
            "observacion_soporte": obs,
        }).eq("id_reg", id_reg).execute()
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
if "db_conectada" not in st.session_state:
    cargar_todo(False)


# ==============================================================================
# 4. MOTOR DE CÁLCULO (HEREDADO DE appsergemcanaveral.py)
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
    """Calcula horas programadas, extras proyectadas, nocturnas (19h-06h) y dom/fest para la vista Freeway."""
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


def generar_excel_consolidado(df_nom_tot: pd.DataFrame, df_nom_det: pd.DataFrame, df_fac: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        if not df_fac.empty:
            df_fac.to_excel(writer, index=False, sheet_name="Facturacion_Clientes", startrow=1)
        if not df_nom_tot.empty:
            df_nom_tot.to_excel(writer, index=False, sheet_name="Nomina_Totalizada", startrow=1)
        if not df_nom_det.empty:
            df_nom_det.to_excel(writer, index=False, sheet_name="Nomina_Detalle_Diario", startrow=1)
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
# 5. LOGIN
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
                "👷 Mensajero (Marcación de Turno)",
                "📋 Gestión / Jefe de Zona / Encargado de Punto",
            ],
        )
        if perfil.startswith("👷"):
            with st.form("f_login_m"):
                ced_in = st.text_input("Cédula (sin puntos):")
                pin_in = st.text_input("PIN personal (4 dígitos):", type="password")
                if st.form_submit_button("Ingresar a Marcación", type="primary", use_container_width=True):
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
                u_in = st.text_input("Usuario:", placeholder="Ej. yesenia, julieth, medellin, admin")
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
# 6. VISTA MENSAJERO (CON MODALIDADES DE CAÑAVERAL)
# ==============================================================================
def render_vista_mensajero():
    auth = st.session_state.auth
    ced = _limpiar_txt(auth["cedula"])
    fecha_op = st.date_input("Fecha del turno:", value=hoy_co(), max_value=hoy_co())
    f_str = fecha_op.strftime("%Y-%m-%d")

    df_malla = st.session_state.get("df_malla", pd.DataFrame())
    malla_hoy = (
        df_malla[
            (df_malla["cedula"].astype(str).str.strip() == ced)
            & (df_malla["fecha"].astype(str).str.strip() == f_str)
        ].copy()
        if not df_malla.empty else pd.DataFrame()
    )

    st.subheader(f"👷 Marcación de Turno — {auth['nombre']} ({ced})")
    if malla_hoy.empty:
        st.warning(f"🔒 No tienes turno programado en `malla_programacion` para el **{f_str}**.")
        return

    novs = malla_hoy["tipo_novedad"].astype(str).str.upper().tolist()
    if all(n in ("DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO") for n in novs):
        st.info(f"📅 Hoy figuras como **{', '.join(novs)}**. No aplica marcación.")
        return

    b_turno = malla_hoy[malla_hoy["tipo_novedad"].astype(str).str.upper().isin(["TURNO", "APOYO"])]
    opciones = {
        f"Bloque {r['bloque']} | {r['empresa_cliente']} - {r['punto_venta']} (CENCO {r['cenco']}) [{r['tipo_novedad']}]": r
        for _, r in b_turno.iterrows()
    }
    sel_lbl = st.selectbox("Asignación programada:", list(opciones.keys()))
    b_sel = opciones[sel_lbl]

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


# ==============================================================================
# 7. PESTAÑA MALLA — VISTA MATRIZ (ESTILO FREEWAY) + RESUMEN + EDITOR
# ==============================================================================
def render_tab_malla():
    st.subheader("🗓️ Programación de Malla — Vista Matriz (Estilo Freeway)")

    df_m = st.session_state.get("df_malla", pd.DataFrame()).copy()
    if df_m.empty:
        st.info("Aún no hay programación cargada en `malla_programacion`.")
        return

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    ciudad_usr = st.session_state.auth.get("ciudad", "Todas")

    # 1. Controles de Vista y Filtros
    c1, c2, c3, c4 = st.columns([1.2, 1.1, 1.1, 1.4])
    modo_vista = c1.selectbox(
        "📅 Horizonte de fechas:",
        ["Semana Ant. + Actual (14 días)", "Mes completo (Diciembre 2026)", "Últimos 21 días"],
    )
    ciudades = sorted(df_m["ciudad"].dropna().astype(str).unique().tolist())
    idx_c = (ciudades.index(ciudad_usr) + 1) if ciudad_usr in ciudades else 0
    f_ciu = c2.selectbox("📍 Ciudad:", ["Todas"] + ciudades, index=idx_c)

    clientes = sorted(df_m["empresa_cliente"].dropna().astype(str).unique().tolist())
    f_cli = c3.selectbox("🏢 Cliente:", ["Todos"] + clientes)
    f_busq = c4.text_input("🔎 Buscar Colaborador / Cédula:").strip().lower()

    df_f = df_m.copy()
    if f_ciu != "Todas":
        df_f = df_f[df_f["ciudad"] == f_ciu]
    if f_cli != "Todos":
        df_f = df_f[df_f["empresa_cliente"] == f_cli]
    if f_busq:
        df_f = df_f[
            df_f["mensajero"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_f["cedula"].astype(str).str.lower().str.contains(f_busq, na=False)
        ]

    # Definir rango de columnas (días)
    hoy = hoy_co()
    if modo_vista.startswith("Semana Ant."):
        lunes_actual = hoy - timedelta(days=hoy.weekday())
        f_ini = lunes_actual - timedelta(days=7)
        f_fin = lunes_actual + timedelta(days=6)
    elif modo_vista.startswith("Últimos 21"):
        f_ini = hoy - timedelta(days=14)
        f_fin = hoy + timedelta(days=6)
    else:
        f_ini = date(2026, 12, 1)
        f_fin = date(2026, 12, 31)

    fechas_rango = [(f_ini + timedelta(days=i)).strftime("%Y-%m-%d") for i in range((f_fin - f_ini).days + 1)]
    df_rango = df_f[df_f["fecha"].isin(fechas_rango)].copy()

    # Sub-pestañas: Matriz Freeway | Resumen Cliente/Ciudad | Editor Tabla
    sub_fw, sub_res, sub_ed = st.tabs([
        "📊 Vista Matriz Freeway (con Totales)",
        "🏢 Resumen Simplificado (Cliente / Ciudad)",
        "✏️ Editar / Cargar Turnos",
    ])

    with sub_fw:
        if df_rango.empty:
            st.warning("No hay turnos programados en el rango de fechas y filtros seleccionados.")
        else:
            dias_abr = ["L", "M", "X", "J", "V", "S", "D"]
            col_labels = {}
            for fs in fechas_rango:
                dt_d = datetime.strptime(fs, "%Y-%m-%d").date()
                col_labels[fs] = f"{dias_abr[dt_d.weekday()]} {dt_d.day:02d}"

            filas_matriz = []
            for (ced, nom, ciu), g in df_rango.groupby(["cedula", "mensajero", "ciudad"]):
                fila = {"Colaborador": nom, "Cédula": ced, "Ciudad": ciu}
                tot_hrs = tot_ext = tot_noc = tot_df = 0.0
                cnt_desc = 0

                mapa_dia = {r["fecha"]: r for _, r in g.iterrows()}
                for fs in fechas_rango:
                    lbl = col_labels[fs]
                    if fs in mapa_dia:
                        r = mapa_dia[fs]
                        nov = str(r.get("tipo_novedad", "")).upper()
                        if nov in ("TURNO", "APOYO"):
                            hi = str(r.get("hora_prog_inicio") or "")[:5]
                            hf = str(r.get("hora_prog_fin") or "")[:5]
                            fila[lbl] = f"{hi}-{hf}" if (hi and hf) else nov
                            c_h = _calcular_horas_prog(fs, hi, hf, nov)
                            tot_hrs += c_h["hrs"]
                            tot_ext += c_h["ext"]
                            tot_noc += c_h["noc"]
                            tot_df += c_h["df"]
                        elif nov == "DESCANSO":
                            fila[lbl] = "DESC"
                            cnt_desc += 1
                        elif nov == "VACACIONES":
                            fila[lbl] = "VAC"
                        elif nov == "INCAPACIDAD":
                            fila[lbl] = "INC"
                        else:
                            fila[lbl] = nov[:4]
                    else:
                        fila[lbl] = ""

                fila["Hrs Prog"] = round(tot_hrs, 1)
                fila["Extras Proy"] = round(tot_ext, 1)
                fila["Nocturnas"] = round(tot_noc, 1)
                fila["Dom/Fest"] = round(tot_df, 1)
                fila["Desc"] = cnt_desc
                filas_matriz.append(fila)

            df_fw = pd.DataFrame(filas_matriz).sort_values(by=["Ciudad", "Colaborador"])
            st.caption(
                "💡 **Convenciones:** `DESC` = Descanso | `VAC` = Vacaciones | `INC` = Incapacidad | "
                "`HH:MM-HH:MM` = Turno programado. Los totales a la derecha se calculan automáticamente."
            )
            st.dataframe(df_fw, use_container_width=True, hide_index=True, height=460)

    with sub_res:
        if df_rango.empty:
            st.info("Sin datos para resumir en este rango.")
        else:
            st.markdown("**Resumen por Cliente y Ciudad**")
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
                    st.success(f"✅ {len(filas_upd)} fila(s) actualizadas en Supabase.")
                    st.rerun()
                else:
                    st.error(f"Error al guardar malla: {err}")


# ==============================================================================
# 8. VALIDACIÓN, NÓMINA INTERNA Y FACTURACIÓN CLIENTES
# ==============================================================================
def render_tab_validacion_y_facturacion():
    st.subheader("✅ Validación Diaria, Cobro a Clientes y Nómina Interna")
    df_r = st.session_state.get("df_registros", pd.DataFrame())
    df_c = st.session_state.get("df_cencos", pd.DataFrame())

    if df_r.empty:
        st.info("Aún no hay marcaciones registradas en `registros_diarios`.")
        return

    st.dataframe(df_r.sort_values(by=["fecha", "registrado_en"], ascending=[False, False]), use_container_width=True, hide_index=True)

    pend = df_r[df_r["validacion"] == "Pendiente Aprobación"]
    if not pend.empty:
        st.markdown("### Aprobación de Marcaciones Pendientes")
        ops = {f"{r['id_reg']} | {r['fecha']} | {r['mensajero']} ({r['punto_venta']}) [{r['horas_netas']}h]": r for _, r in pend.iterrows()}
        sel_r = ops[st.selectbox("Selecciona marcación:", list(ops.keys()))]
        c1, c2 = st.columns([1, 2])
        dec = c1.selectbox("Estado:", ["Aprobado", "Rechazado"])
        obs_v = c2.text_input("Nota de validación:", value=str(sel_r.get("observacion_soporte") or ""))
        if st.button("💾 Confirmar Validación", type="primary"):
            ok, err = actualizar_validacion_sb(sel_r["id_reg"], dec, st.session_state.auth["nombre"], obs_v)
            if ok:
                cargar_todo(False)
                st.success(f"✅ {sel_r['id_reg']} marcado como {dec}.")
                st.rerun()
            else:
                st.error(f"Error: {err}")

    aprob = df_r[df_r["validacion"] == "Aprobado"].copy()
    if aprob.empty:
        return

    nom_tot = aprob.groupby(["cedula", "mensajero"], as_index=False).agg(
        dias_laborados=("fecha", "nunique"),
        turnos=("id_reg", "count"),
        horas_netas=("horas_netas", "sum"),
        horas_extras=("horas_extras", "sum"),
        horas_dom_fest=("horas_dom_fest", "sum"),
        horas_nocturnas_7pm_6am=("horas_nocturnas", "sum"),
    )

    fac_grp = aprob.groupby(["empresa_cliente", "cenco", "punto_venta", "ciudad", "cedula", "mensajero", "vehiculo"], as_index=False).agg(
        cant_dias=("fecha", "nunique"),
        horas_extras=("horas_extras", lambda s: round(max(0.0, float(s.sum())), 2)),
        horas_dom_fest=("horas_dom_fest", "sum"),
    )
    if not df_c.empty:
        fac_grp = fac_grp.merge(df_c[["cenco", "tarifa_dia", "valor_hora_extra"]], on="cenco", how="left")
        fac_grp["tarifa_dia"] = pd.to_numeric(fac_grp["tarifa_dia"], errors="coerce").fillna(0.0)
        fac_grp["valor_hora_extra"] = pd.to_numeric(fac_grp["valor_hora_extra"], errors="coerce").fillna(0.0)
        fac_grp["valor_total_cobro"] = (fac_grp["cant_dias"] * fac_grp["tarifa_dia"] + fac_grp["horas_extras"] * fac_grp["valor_hora_extra"]).round(0)
    else:
        fac_grp["valor_total_cobro"] = 0.0

    m1, m2, m3 = st.columns(3)
    m1.metric("💰 Total Cobro Clientes", f"${fac_grp['valor_total_cobro'].sum():,.0f}")
    m2.metric("⏱️ Total Horas Netas", f"{nom_tot['horas_netas'].sum():,.2f} h")
    m3.metric("🌙 Nocturnas (Nómina)", f"{nom_tot['horas_nocturnas_7pm_6am'].sum():,.2f} h")

    st.markdown("### 💼 Nómina Interna Totalizada (Pago Trabajadores)")
    st.dataframe(nom_tot, use_container_width=True, hide_index=True)

    st.markdown("### 🧾 Prefacturación por Cliente y CENCO (Cobro Clientes)")
    st.dataframe(fac_grp, use_container_width=True, hide_index=True)

    xlsx = generar_excel_consolidado(nom_tot, aprob, fac_grp)
    st.download_button(
        "📥 Descargar Excel Consolidado (Facturación + Nómina)",
        data=xlsx,
        file_name=f"CONSOLIDADO_SERGEM_{hoy_co().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


# ==============================================================================
# 9. GESTIÓN DE USUARIOS ADMIN, PERSONAL Y CENCOS (SOLO ADMIN)
# ==============================================================================
def render_tab_usuarios_y_maestros():
    st.subheader("👥 Gestión de Personal, CENCOs y Usuarios Administrativos")

    with st.expander("🔑 Usuarios Administrativos (`usuarios_sistema`) — Crear o editar aquí mismo", expanded=True):
        df_u = st.session_state.get("df_usuarios", pd.DataFrame())
        ed_ver = st.session_state.get("ed_ver", 0)
        cols_u = ["rol", "usuario", "clave", "nombre_mostrar", "ciudad_asignada", "cenco_asignado", "estado"]
        edit_u = st.data_editor(
            df_u[cols_u] if not df_u.empty else pd.DataFrame(columns=cols_u),
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "rol": st.column_config.SelectboxColumn("rol", options=["admin_sergem", "jefe_zona", "encargado_punto", "auditor_cliente"], required=True),
                "estado": st.column_config.SelectboxColumn("estado", options=["Activo", "Inactivo"], required=True),
            },
            key=f"ed_usr_sis_{ed_ver}",
        )
        if st.button("💾 Guardar Usuarios Administrativos", type="primary"):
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
                st.success("✅ Usuarios administrativos actualizados en Supabase.")
                st.rerun()
            else:
                st.error(f"Error: {err}")

    st.markdown("### 👷 Personal Activo en Supabase")
    st.dataframe(st.session_state.get("df_personal", pd.DataFrame()), use_container_width=True, hide_index=True)

    st.markdown("### 🏢 Centros de Costo y Tarifas (`cencos_tarifas`)")
    st.dataframe(st.session_state.get("df_cencos", pd.DataFrame()), use_container_width=True, hide_index=True)


# ==============================================================================
# 10. CONTROLADOR PRINCIPAL CON RESTRICCIÓN POR ROL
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
            st.rerun()
        st.divider()
        st.caption("Desarrollado por **Gestión Logik** para SERGEM Mensajería S.A.S.")

    render_header(mostrar_badges=True)

    if rol_actual == "mensajero":
        render_vista_mensajero()
    elif rol_actual == "admin_sergem":
        t1, t2, t3 = st.tabs([
            "🗓️ 1. Malla de Turnos (Freeway)",
            "✅ 2. Validación, Nómina y Cobro Clientes",
            "👥 3. Usuarios Admin, Personal y CENCOs",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_validacion_y_facturacion()
        with t3:
            render_tab_usuarios_y_maestros()
    else:
        # Jefes de zona, encargados de punto y auditores: SIN acceso a pestaña 3
        t1, t2 = st.tabs([
            "🗓️ 1. Malla de Turnos (Freeway)",
            "✅ 2. Validación, Nómina y Cobro Clientes",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_validacion_y_facturacion()
