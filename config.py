import base64
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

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
VEHICULOS_CATALOGO = ["Moto", "Carry", "Van", "Shopper", "Moto Carguero"]
ESTADOS_RETIRO = ["Liquidado / Retirado", "Inactivo"]

# Regionales oficiales por Jefe de Zona
ZONAS_JEFE_ZONA = {
    "John Pulido": {
        "ARMENIA", "CALARCA", "TEBAIDA", "LA TEBAIDA", "CIRCASIA", "MANIZALES", "PEREIRA",
        "DOSQUEBRADAS", "CHINCHINA", "VILLAMARIA",
        "CALI", "SANTIAGO DE CALI", "PALMIRA", "JAMUNDI", "TULUA", "BUGA", "ZARZAL",
        "ROLDANILLO", "CARTAGO", "CAICEDONIA", "YUMBO", "CERRITO", "EL CERRITO",
        "POPAYAN", "CAUCA",
    },
    "Julieth Hernández": {
        "BOGOTA", "BOGOTA D.C.", "CHIA", "SOACHA",
        "BUCARAMANGA", "VILLAVICENCIO", "CUCUTA", "PAMPLONA", "BARRANCABERMEJA",
        "NEIVA", "PASTO", "SAN JUAN DE PASTO", "NARINO",
        "GIRARDOT", "RICAUTER", "RICAURTE",
        "BARRANQUILLA", "CARTAGENA", "CARTAGENA DE INDIAS", "SANTA MARTA", "COSTA",
    },
    "Jahn Lukas": {
        "MEDELLIN", "RIONEGRO", "ITAGUI", "BELLO", "LA CEJA", "ANTIOQUIA",
        "SABANETA", "ENVIGADO", "AMAGA", "PUERTO BERRIO", "SAN PEDRO DE LOS MILAGROS",
    },
}

JEFES_ZONA_LISTA = list(ZONAS_JEFE_ZONA.keys())

SUBZONAS_ALIAS = {
    "ejecafetero": {"ARMENIA", "CALARCA", "TEBAIDA", "LA TEBAIDA", "CIRCASIA", "MANIZALES", "PEREIRA", "DOSQUEBRADAS", "CHINCHINA", "VILLAMARIA"},
    "cali": {"CALI", "SANTIAGO DE CALI", "PALMIRA", "JAMUNDI", "TULUA", "BUGA", "ZARZAL", "ROLDANILLO", "CARTAGO", "CAICEDONIA", "YUMBO", "CERRITO", "EL CERRITO", "POPAYAN"},
}

CIUDADES_CANONICAS_ZONA = {
    "John Pulido": [
        "ARMENIA", "BUGA", "CAICEDONIA", "CALARCA", "CARTAGO", "CERRITO", "CHINCHINA",
        "CIRCASIA", "DOSQUEBRADAS", "JAMUNDI", "LA TEBAIDA", "MANIZALES",
        "PALMIRA", "PEREIRA", "POPAYAN", "ROLDANILLO", "SANTIAGO DE CALI",
        "TULUA", "VILLAMARIA", "YUMBO", "ZARZAL",
    ],
    "Julieth Hernández": [
        "BARRANCABERMEJA", "BARRANQUILLA", "BOGOTA", "BUCARAMANGA",
        "CARTAGENA DE INDIAS", "CHIA", "CUCUTA", "GIRARDOT", "NEIVA",
        "PAMPLONA", "SAN JUAN DE PASTO", "SANTA MARTA", "SOACHA", "VILLAVICENCIO",
    ],
    "Jahn Lukas": [
        "AMAGA", "BELLO", "ENVIGADO", "ITAGUI", "LA CEJA", "MEDELLIN",
        "PUERTO BERRIO", "RIONEGRO", "SABANETA", "SAN PEDRO DE LOS MILAGROS",
    ],
}

PLANTILLAS_TURNO = {
    "7 A 3 | 07:00 - 15:00 (7h + 1h almuerzo)": (time(7, 0), time(15, 0)),
    "8 A 4 | 08:00 - 16:00 (7h + 1h almuerzo)": (time(8, 0), time(16, 0)),
    "9 A 5 | 09:00 - 17:00 (7h + 1h almuerzo)": (time(9, 0), time(17, 0)),
    "10 A 6 | 10:00 - 18:00 (7h + 1h almuerzo)": (time(10, 0), time(18, 0)),
    "11 A 7 | 11:00 - 19:00 (7h + 1h almuerzo)": (time(11, 0), time(19, 0)),
    "12 A 8 | 12:00 - 20:00 (7h + 1h almuerzo)": (time(12, 0), time(20, 0)),
    "07:00 - 16:00 (8h + 1h almuerzo)": (time(7, 0), time(16, 0)),
    "07:30 - 16:30 (8h + 1h almuerzo)": (time(7, 30), time(16, 30)),
    "08:00 - 17:00 (8h + 1h almuerzo)": (time(8, 0), time(17, 0)),
    "10:00 - 19:00 (8h + 1h almuerzo)": (time(10, 0), time(19, 0)),
    "11:00 - 20:00 (8h + 1h almuerzo)": (time(11, 0), time(20, 0)),
    "12:00 - 21:00 (8h + 1h almuerzo)": (time(12, 0), time(21, 0)),
    "13:00 - 21:00 (7h + 1h almuerzo)": (time(13, 0), time(21, 0)),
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
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    s = str(val).strip()
    if s.lower() in ("none", "nan", "nat"):
        return ""
    return s[:-2] if s.endswith(".0") else s


def _limpiar_float(val, default: float = 0.0) -> float:
    if val is None:
        return default
    try:
        if pd.isna(val):
            return default
        return float(val)
    except Exception:
        return default


def _limpiar_time_sql(val) -> str | None:
    s = _limpiar_txt(val)
    if not s:
        return None
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(s[:8] if fmt == "%H:%M:%S" else s[:5], fmt).strftime("%H:%M:%S")
        except Exception:
            continue
    return None


def _a_fecha_str_segura(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    if isinstance(val, (date, datetime)):
        return val.strftime("%Y-%m-%d")
    s = _limpiar_txt(val)
    if not s or len(s) < 10:
        return ""
    return s[:10]


def _a_date_obj_seguro(val) -> date | None:
    s = _a_fecha_str_segura(val)
    if not s:
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except Exception:
        return None


def _construir_meta_personal_map(df_p: pd.DataFrame | None) -> dict[str, dict]:
    """Construye en O(N) un mapa {cedula: {estado, fecha_corte, ciudad, nombre}} para filtros Freeway."""
    if df_p is None or df_p.empty or "cedula" not in df_p.columns:
        return {}
    n = len(df_p)
    ceds = df_p["cedula"].tolist()
    ests = df_p["estado"].tolist() if "estado" in df_p.columns else ["Activo"] * n
    cius = df_p["ciudad"].tolist() if "ciudad" in df_p.columns else [""] * n
    noms = df_p["nombre_completo"].tolist() if "nombre_completo" in df_p.columns else [""] * n
    f_ret_col = df_p["fecha_retiro"].tolist() if "fecha_retiro" in df_p.columns else [None] * n
    f_cor_col = df_p["fecha_corte"].tolist() if "fecha_corte" in df_p.columns else [None] * n

    meta: dict[str, dict] = {}
    for ced_v, est_v, ciu_v, nom_v, fr_v, fc_v in zip(ceds, ests, cius, noms, f_ret_col, f_cor_col):
        ck = _limpiar_txt(ced_v)
        if not ck:
            continue
        fc = _a_fecha_str_segura(fr_v) or _a_fecha_str_segura(fc_v)
        meta[ck] = {
            "estado": _limpiar_txt(est_v) or "Activo",
            "fecha_corte": fc,
            "ciudad": _limpiar_txt(ciu_v).upper() or "NACIONAL",
            "nombre": _limpiar_txt(nom_v),
        }
    return meta


def _oculto_por_corte_retiro(ced: str, f_ini_str: str, meta_pers: dict[str, dict]) -> bool:
    """Regla Freeway: si el colaborador está retirado/inactivo y su fecha_corte < f_ini_str, no mostrarlo."""
    if not f_ini_str or not meta_pers:
        return False
    m = meta_pers.get(_limpiar_txt(ced))
    if not m or m["estado"] == "Activo":
        return False
    fc = m["fecha_corte"]
    return bool(fc and f_ini_str > fc)


def _normalizar_ciudad(val) -> str:
    txt = _limpiar_txt(val).upper()
    for t, s in (("Á", "A"), ("É", "E"), ("Í", "I"), ("Ó", "O"), ("Ú", "U"), ("Ñ", "N")):
        txt = txt.replace(t, s)
    return " ".join(txt.split())




def _es_media_jornada(obs: str) -> bool:
    return "MEDIA JORNADA" in _limpiar_txt(obs).upper()


def obtener_quincena_label(fecha_str: str) -> str:
    dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d")
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    rango = "01-15" if dt.day <= 15 else "16-31"
    return f"{rango} {meses[dt.month - 1]} {dt.year}"


def _parse_time_safe(val, default: time) -> time:
    s = _limpiar_txt(val)
    if not s:
        return default
    try:
        return datetime.strptime(s[:5], "%H:%M").time()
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


def generar_siguiente_id_reg(df_reg: pd.DataFrame) -> str:
    prefijo = f"REG-{ahora_co().strftime('%Y%m%d')}-"
    max_seq = 0
    if df_reg is not None and not df_reg.empty and "id_reg" in df_reg.columns:
        for val in df_reg["id_reg"].dropna().astype(str):
            if val.startswith(prefijo):
                try:
                    n = int(val[len(prefijo):])
                    if n > max_seq:
                        max_seq = n
                except ValueError:
                    pass
    return f"{prefijo}{max_seq + 1:04d}"


def _normalizar_df_cargado(clave: str, df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.copy()
    if clave == "df_registros":
        for col in ("horas_netas", "horas_extras", "horas_dom_fest", "horas_nocturnas"):
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0).round(2)
            else:
                df[col] = 0.0
        if "dia" in df.columns:
            df["dia"] = pd.to_numeric(df["dia"], errors="coerce").fillna(1).astype(int)
        if "fecha" in df.columns:
            df["fecha"] = df["fecha"].astype(str).str[:10]
        if "cedula" in df.columns:
            df["cedula"] = df["cedula"].apply(_limpiar_txt)
        if "observacion_soporte" in df.columns:
            df["observacion_soporte"] = df["observacion_soporte"].apply(_limpiar_txt)
    elif clave == "df_cencos":
        for col in ("tarifa_dia", "valor_hora_extra", "tarifa_fija_dom_fest", "valor_hora_recargo_df", "valor_hora_base"):
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
            else:
                df[col] = 0.0
        if "cenco" in df.columns:
            df["cenco"] = df["cenco"].apply(_limpiar_txt)
    elif clave == "df_malla":
        if "fecha" in df.columns:
            df["fecha"] = df["fecha"].astype(str).str[:10]
        if "cedula" in df.columns:
            df["cedula"] = df["cedula"].apply(_limpiar_txt)
        if "bloque" in df.columns:
            df["bloque"] = pd.to_numeric(df["bloque"], errors="coerce").fillna(1).astype(int)
    elif clave == "df_personal":
        if "cedula" in df.columns:
            df["cedula"] = df["cedula"].apply(_limpiar_txt)
        if "pin" in df.columns:
            df["pin"] = df["pin"].apply(lambda x: _limpiar_txt(x).zfill(4) if _limpiar_txt(x) else "")
        if "jefe_zona" in df.columns:
            df["jefe_zona"] = df["jefe_zona"].apply(_limpiar_txt)
        if "dia_descanso" in df.columns:
            df["dia_descanso"] = df["dia_descanso"].apply(_limpiar_txt)
        for col_fp in ("fecha_ingreso", "fecha_corte", "fecha_retiro"):
            if col_fp in df.columns:
                df[col_fp] = df[col_fp].apply(_a_fecha_str_segura)
    elif clave == "df_zonas_ciudades":
        for col_z in ("ciudad_norm", "ciudad_nombre", "jefe_zona", "actualizado_por"):
            if col_z in df.columns:
                df[col_z] = df[col_z].apply(_limpiar_txt)
        if "ciudad_norm" in df.columns:
            df["ciudad_norm"] = df["ciudad_norm"].apply(_normalizar_ciudad)
        if "ciudad_nombre" in df.columns:
            df["ciudad_nombre"] = df["ciudad_nombre"].apply(_normalizar_ciudad)
    elif clave == "df_pend_malla":
        if "id" in df.columns:
            df["id"] = pd.to_numeric(df["id"], errors="coerce").fillna(0).astype(int)
        if "turnos_pendientes" in df.columns:
            df["turnos_pendientes"] = pd.to_numeric(df["turnos_pendientes"], errors="coerce").fillna(0).astype(int)
        for col_t in (
            "jefe_zona", "tipo_pendiente", "cedula_excel", "nombre_excel",
            "ciudad_sugerida", "ciudades_malla", "empresa_cliente_sugerida",
            "cenco_sugerido", "punto_venta_sugerido", "rango_fechas",
            "observacion_sistema", "estado", "cedula_resuelta",
            "nombre_resuelto", "resuelto_por", "observacion_resolucion",
        ):
            if col_t in df.columns:
                df[col_t] = df[col_t].apply(_limpiar_txt)
        if "ciudad_sugerida" in df.columns:
            df["ciudad_sugerida"] = df["ciudad_sugerida"].apply(lambda x: _limpiar_txt(x).upper() or "NACIONAL")
        if "estado" in df.columns:
            df["estado"] = df["estado"].apply(lambda x: _limpiar_txt(x).upper() or "PENDIENTE")
    return df




def aplicar_estilos():
    st.markdown(
        """
        <style>
        #MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"],
        [data-testid="stStatusWidget"], .stDeployButton, div[data-testid="stAppDeployButton"] {
            display: none !important; visibility: hidden !important;
        }
        :root { color-scheme: light only; }
        header[data-testid="stHeader"] {
            background: transparent !important;
            background-color: transparent !important;
            border-bottom: none !important;
            pointer-events: none !important;
            height: 2.2rem !important;
        }
        header[data-testid="stHeader"] * {
            pointer-events: auto !important;
        }
        [data-testid="stSidebarCollapsedControl"],
        [data-testid="stSidebarCollapsedControl"] button,
        [data-testid="stExpandSidebarButton"],
        button[data-testid="stSidebarCollapseButton"] {
            visibility: visible !important;
            display: flex !important;
            opacity: 1 !important;
            z-index: 1000001 !important;
            pointer-events: auto !important;
        }
        .stApp { background-color: #F4F7FA !important; color: #1A202C !important; }
        .block-container {
            padding-top: 2.4rem !important;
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
            padding: 0.75rem 1.45rem; border-bottom: 3px solid #D32F2F; flex-wrap: wrap; gap: 0.75rem;
        }
        .sergem-header-top img { max-height: 54px; width: auto; object-fit: contain; }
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
    
        .malla-nav-bar {
            display: flex; align-items: center; justify-content: space-between;
            gap: 8px; flex-wrap: wrap;
            background: #F8FAFC; border: 1px solid #CBD5E1; border-bottom: none;
            border-radius: 10px 10px 0 0; padding: 6px 10px;
        }
        .malla-nav-group { display: inline-flex; align-items: center; gap: 5px; flex-wrap: wrap; }
        .malla-nav-btn {
            background: #FFFFFF; color: #0F2942; border: 1px solid #CBD5E1;
            border-radius: 6px; padding: 3px 10px; font-size: 12px; font-weight: 700;
            cursor: pointer; line-height: 1.3; transition: all 0.12s ease;
            user-select: none;
        }
        .malla-nav-btn:hover { background: #0F2942; color: #FFFFFF; border-color: #0F2942; }
        .malla-nav-hint { font-size: 11.5px; color: #475569; font-weight: 600; }
        .malla-top-scroll {
            width: 100%; overflow-x: auto; overflow-y: hidden;
            height: 14px; background: #F1F5F9;
            border-left: 1px solid #CBD5E1; border-right: 1px solid #CBD5E1;
        }
        .malla-top-scroll-inner { height: 1px; }
        .malla-scroll-box {
            width: 100%;
            max-height: 67vh;
            min-height: 460px;
            overflow: auto;
            border: 1px solid #CBD5E1;
            border-radius: 0 0 10px 10px;
            background: #FFFFFF;
            box-shadow: 0 3px 10px rgba(15, 41, 66, 0.07);
            outline: none;
        }
        .malla-scroll-box:focus {
            box-shadow: 0 0 0 2px #1E4E79;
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
    
        table.malla-tbl tbody tr.r-odd td { background-color: #FFFFFF; }
        table.malla-tbl tbody tr.r-even td { background-color: #EEF2F6; }
        table.malla-tbl tbody tr:hover td { background-color: #E0F2FE !important; }
    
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
    
        td.day-cell {
            width: 102px; min-width: 102px; max-width: 114px;
            text-align: center; padding: 3px 3px !important;
        }
        a.cell-link {
            display: block; width: 100%; min-height: 30px;
            text-decoration: none !important; color: inherit !important;
            border-radius: 6px; transition: transform 0.08s ease, box-shadow 0.08s ease;
        }
        a.cell-link:hover { box-shadow: inset 0 0 0 2px #0F2942; cursor: pointer; }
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
        .p-ret  { background: #F1F5F9; color: #94A3B8; border: 1px dashed #CBD5E1; font-weight: 600; font-size: 10px; }
        .ret-badge {
            display: inline-block; font-size: 9px; font-weight: 700;
            color: #991B1B; background: #FEE2E2; border: 1px solid #FCA5A5;
            border-radius: 4px; padding: 0 4px; margin-left: 4px; vertical-align: middle;
        }
        .desc-alert { background: #FEE2E2 !important; color: #991B1B !important; }
        .desc-ok    { color: #166534 !important; }
        .hrs-over   { background: #FEF3C7 !important; color: #92400E !important; }
    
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

