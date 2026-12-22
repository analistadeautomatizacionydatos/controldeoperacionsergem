import base64
import html
import io
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from urllib.parse import urlencode
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from supabase import Client, create_client

from trazabilidad import (
    construir_evento_trazabilidad,
    insertar_trazabilidad_lote,
    render_tab_trazabilidad,
)

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL, BRANDING SERGEM, HORA COLOMBIA Y MAPA DE ZONAS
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


def _es_alias_jefe_base(usr_l: str, nom_norm: str) -> str | None:
    """Agrupa variantes conocidas de los 3 jefes base (con o sin tilde / alias de ciudad)."""
    if nom_norm == "JOHN PULIDO" or ("john" in usr_l and "pulido" in usr_l):
        return "John Pulido"
    if nom_norm == "JULIETH HERNANDEZ" or ("julieth" in usr_l and "hernandez" in usr_l):
        return "Julieth Hernández"
    if nom_norm in ("JAHN LUKAS", "MEDELLIN", "ANTIOQUIA") or ("jahn" in usr_l and "lukas" in usr_l) or usr_l in ("medellin", "antioquia"):
        return "Jahn Lukas"
    return None


def _resolver_nombre_jefe_rapido(val, canon_map: dict[str, str]) -> str:
    txt = " ".join(_limpiar_txt(val).split())
    if not txt:
        return ""
    norm = _normalizar_ciudad(txt)
    if norm == "SIN ASIGNAR":
        return "Sin asignar"
    if norm in canon_map:
        return canon_map[norm]
    alias = _es_alias_jefe_base("", norm)
    if alias:
        return alias
    return txt


def _construir_indice_zonas() -> dict:
    """
    Construye una sola vez por recarga/estado un índice O(1) en memoria para:
      - lista de jefes de zona
      - mapa {jefe_canon: set(ciudad_norm)}
      - mapa {ciudad_norm: jefe_canon}
      - mapa {cedula: jefe_canon} (overrides explícitos de personal.jefe_zona)
    Evita escaneos repetidos O(N*M) dentro de df.apply() y mantiene Streamlit ágil.
    """
    df_u = st.session_state.get("df_usuarios")
    df_zc = st.session_state.get("df_zonas_ciudades")
    df_p = st.session_state.get("df_personal")
    tabla_z_ok = bool(st.session_state.get("tabla_zonas_ok", False))
    ed_ver = st.session_state.get("ed_ver", 0)

    cache_key = (
        ed_ver,
        tabla_z_ok,
        id(df_u), 0 if df_u is None else len(df_u),
        id(df_zc), 0 if df_zc is None else len(df_zc),
        id(df_p), 0 if df_p is None else len(df_p),
    )
    cached = st.session_state.get("_zonas_idx_cache")
    if cached is not None and cached.get("key") == cache_key:
        return cached

    canon_map: dict[str, str] = {_normalizar_ciudad(j): j for j in ZONAS_JEFE_ZONA.keys()}

    # 1) Usuarios activos con rol jefe_zona
    if df_u is not None and not df_u.empty and "rol" in df_u.columns and "nombre_mostrar" in df_u.columns:
        roles_l = df_u["rol"].tolist()
        noms_l = df_u["nombre_mostrar"].tolist()
        usrs_l = df_u["usuario"].tolist() if "usuario" in df_u.columns else [""] * len(df_u)
        ests_l = df_u["estado"].tolist() if "estado" in df_u.columns else ["Activo"] * len(df_u)
        for rol_v, nom_v, usr_v, est_v in zip(roles_l, noms_l, usrs_l, ests_l):
            if _limpiar_txt(rol_v).lower() != "jefe_zona":
                continue
            if _limpiar_txt(est_v).lower() != "activo":
                continue
            usr_l = _normalizar_ciudad(usr_v).lower()
            if any(k in usr_l for k in SUBZONAS_ALIAS.keys()):
                continue
            nom_raw = " ".join(_limpiar_txt(nom_v).split())
            nom_norm = _normalizar_ciudad(nom_raw)
            if not nom_norm:
                continue
            alias = _es_alias_jefe_base(usr_l, nom_norm)
            if alias:
                canon_map.setdefault(_normalizar_ciudad(alias), alias)
                continue
            if nom_norm != "SIN ASIGNAR" and nom_norm not in canon_map:
                canon_map[nom_norm] = nom_raw

    # 2) Pre-registrar nombres de zonas_ciudades y personal.jefe_zona (una sola pasada)
    zc_pares: list[tuple[str, str]] = []
    if tabla_z_ok and df_zc is not None and not df_zc.empty and "jefe_zona" in df_zc.columns:
        col_cn = df_zc["ciudad_norm"] if "ciudad_norm" in df_zc.columns else df_zc.get("ciudad_nombre", pd.Series([""] * len(df_zc)))
        for cn_v, j_v in zip(col_cn.tolist(), df_zc["jefe_zona"].tolist()):
            cn = _normalizar_ciudad(cn_v)
            jc = _resolver_nombre_jefe_rapido(j_v, canon_map)
            if not jc or jc == "Sin asignar":
                continue
            jn = _normalizar_ciudad(jc)
            if jn not in canon_map:
                canon_map[jn] = jc
            jc = canon_map[jn]
            if cn:
                zc_pares.append((cn, jc))

    override_cedula: dict[str, str] = {}
    if df_p is not None and not df_p.empty and "jefe_zona" in df_p.columns and "cedula" in df_p.columns:
        for ced_v, j_v in zip(df_p["cedula"].tolist(), df_p["jefe_zona"].tolist()):
            jc = _resolver_nombre_jefe_rapido(j_v, canon_map)
            if not jc or jc == "Sin asignar":
                continue
            jn = _normalizar_ciudad(jc)
            if jn not in canon_map:
                canon_map[jn] = jc
            jc = canon_map[jn]
            ck = _limpiar_txt(ced_v)
            if ck:
                override_cedula[ck] = jc

    # 3) Construir mapa zonas_dict y diccionario inverso ciudad_norm -> jefe_canon (O(1))
    jefes_lista = list(canon_map.values())
    zonas_dict: dict[str, set[str]] = {j: set() for j in jefes_lista}
    ciudad_a_jefe: dict[str, str] = {}

    if tabla_z_ok and df_zc is not None and not df_zc.empty:
        for cn, jc in zc_pares:
            zonas_dict.setdefault(jc, set()).add(cn)
            if cn not in ciudad_a_jefe:
                ciudad_a_jefe[cn] = jc
    else:
        for j, cs in ZONAS_JEFE_ZONA.items():
            for c in cs:
                cn = _normalizar_ciudad(c)
                zonas_dict.setdefault(j, set()).add(cn)
                if cn not in ciudad_a_jefe:
                    ciudad_a_jefe[cn] = j

    idx_obj = {
        "key": cache_key,
        "canon_map": canon_map,
        "jefes_lista": jefes_lista,
        "zonas_dict": zonas_dict,
        "ciudad_a_jefe": ciudad_a_jefe,
        "override_cedula": override_cedula,
    }
    st.session_state["_zonas_idx_cache"] = idx_obj
    return idx_obj


def _canonizar_jefe_zona(val) -> str:
    idx = _construir_indice_zonas()
    return _resolver_nombre_jefe_rapido(val, idx["canon_map"])


def obtener_lista_jefes_zona() -> list[str]:
    """Lista dinámica de Jefes de Zona (cacheadas en memoria O(1))."""
    return list(_construir_indice_zonas()["jefes_lista"])


def obtener_zonas_dict() -> dict[str, set[str]]:
    """Mapa dinámico {jefe_zona: {ciudades_normalizadas}} (cacheado en memoria O(1))."""
    return _construir_indice_zonas()["zonas_dict"]


def _obtener_mapa_override_jefe_personal() -> dict[str, str]:
    """Devuelve {cedula: jefe_zona_canon} para colaboradores con override directo (cacheado O(1))."""
    return _construir_indice_zonas()["override_cedula"]


def resolver_jefe_zona_por_ciudad(ciudad_val) -> str:
    c_norm = _normalizar_ciudad(ciudad_val)
    if not c_norm:
        return "Sin asignar"
    return _construir_indice_zonas()["ciudad_a_jefe"].get(c_norm, "Sin asignar")


def resolver_jefe_colaborador(ciudad_val, jefe_override=None, cedula: str | None = None) -> str:
    """Resolución O(1): prioriza override explícito en personal.jefe_zona; si no, usa zonas_ciudades."""
    idx = _construir_indice_zonas()
    if jefe_override is not None:
        ov = _resolver_nombre_jefe_rapido(jefe_override, idx["canon_map"])
        if ov and ov != "Sin asignar":
            return ov
    if cedula is not None:
        ck = _limpiar_txt(cedula)
        if ck:
            ov_ced = idx["override_cedula"].get(ck)
            if ov_ced:
                return ov_ced
    c_norm = _normalizar_ciudad(ciudad_val)
    if not c_norm:
        return "Sin asignar"
    return idx["ciudad_a_jefe"].get(c_norm, "Sin asignar")


def _serie_jefe_df(df: pd.DataFrame, col_ciudad: str = "ciudad", usar_col_override: bool = False) -> pd.Series:
    """Calcula rápidamente la columna jefe_zona para todo un DataFrame en una sola pasada O(N)."""
    if df is None or df.empty:
        return pd.Series([], dtype=str, index=df.index if df is not None else None)
    idx = _construir_indice_zonas()
    c_map = idx["ciudad_a_jefe"]
    ov_map = idx["override_cedula"]
    canon_map = idx["canon_map"]

    ciudades_l = df[col_ciudad].tolist() if col_ciudad in df.columns else [""] * len(df)
    ceds_l = df["cedula"].tolist() if "cedula" in df.columns else None
    ovs_l = df["jefe_zona"].tolist() if (usar_col_override and "jefe_zona" in df.columns) else None

    out_vals = []
    for i, ciu_v in enumerate(ciudades_l):
        res = ""
        if ovs_l is not None:
            cand = _resolver_nombre_jefe_rapido(ovs_l[i], canon_map)
            if cand and cand != "Sin asignar":
                res = cand
        if not res and ceds_l is not None:
            ck = _limpiar_txt(ceds_l[i])
            if ck and ck in ov_map:
                res = ov_map[ck]
        if not res:
            cn = _normalizar_ciudad(ciu_v)
            res = c_map.get(cn, "Sin asignar") if cn else "Sin asignar"
        out_vals.append(res)
    return pd.Series(out_vals, index=df.index, dtype=object)


def resolver_jefe_usuario_actual() -> str | None:
    """Retorna el nombre canónico del Jefe de Zona autenticado (None para otros roles o subzonas)."""
    auth = st.session_state.get("auth", {})
    rol = _limpiar_txt(auth.get("rol")).lower()
    if rol != "jefe_zona":
        return None
    nombre_raw = " ".join(_limpiar_txt(auth.get("nombre")).split())
    nombre_norm = _normalizar_ciudad(nombre_raw)
    usr_l = _normalizar_ciudad(auth.get("usuario")).lower()
    ciu_asig_norm = _normalizar_ciudad(auth.get("ciudad")).lower()

    if any(k in usr_l for k in SUBZONAS_ALIAS.keys()):
        return None
    alias = _es_alias_jefe_base(usr_l, nombre_norm)
    if alias:
        return alias
    if "john" in ciu_asig_norm and "pulido" in ciu_asig_norm:
        return "John Pulido"
    if "julieth" in ciu_asig_norm or "hernandez" in ciu_asig_norm:
        return "Julieth Hernández"
    if ciu_asig_norm in ("medellin", "antioquia", "jahn lukas"):
        return "Jahn Lukas"

    canon_map = _construir_indice_zonas()["canon_map"]
    if nombre_norm and nombre_norm in canon_map:
        return canon_map[nombre_norm]
    if usr_l:
        usr_norm = _normalizar_ciudad(usr_l.replace(".", " "))
        if usr_norm in canon_map:
            return canon_map[usr_norm]
    return nombre_raw or None


def obtener_ciudades_permitidas_usuario() -> set[str] | None:
    """
    Retorna None si el usuario tiene visibilidad nacional (admin_sergem o auditor con Todas).
    Para jefe_zona / encargado_punto retorna el set normalizado de ciudades de su operación.
    """
    auth = st.session_state.get("auth", {})
    rol = _limpiar_txt(auth.get("rol")).lower()
    if rol == "admin_sergem":
        return None

    usuario = _normalizar_ciudad(auth.get("usuario")).lower()
    ciu_asig_raw = _limpiar_txt(auth.get("ciudad"))
    ciu_asig_norm = _normalizar_ciudad(ciu_asig_raw).lower()
    zonas_dyn = obtener_zonas_dict()

    if rol == "jefe_zona":
        for alias_k, ciudades_sub in SUBZONAS_ALIAS.items():
            if alias_k in usuario:
                return set(ciudades_sub)
        jefe_canon = resolver_jefe_usuario_actual()
        if jefe_canon and jefe_canon in zonas_dyn:
            cs_dyn = set(zonas_dyn[jefe_canon])
            if cs_dyn or st.session_state.get("tabla_zonas_ok", False):
                return cs_dyn
        if ciu_asig_raw and ciu_asig_norm != "todas":
            for jefe, ciudades in zonas_dyn.items():
                if _normalizar_ciudad(jefe).lower() == ciu_asig_norm:
                    return set(ciudades)
            return {_normalizar_ciudad(x) for x in ciu_asig_raw.split(",") if _limpiar_txt(x)}
        return set()

    if ciu_asig_raw and ciu_asig_norm != "todas":
        for jefe, ciudades in zonas_dyn.items():
            if _normalizar_ciudad(jefe).lower() == ciu_asig_norm:
                return set(ciudades)
        return {_normalizar_ciudad(x) for x in ciu_asig_raw.split(",") if _limpiar_txt(x)}

    if rol == "auditor_cliente":
        return None
    return set()


def filtrar_df_por_alcance_usuario(df: pd.DataFrame, col_ciudad: str = "ciudad", col_cenco: str | None = "cenco") -> pd.DataFrame:
    """Aplica el aislamiento estricto por Jefe de Zona / Ciudad / CENCO según el rol autenticado (O(N) rápido)."""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df.copy()

    auth = st.session_state.get("auth", {})
    rol = _limpiar_txt(auth.get("rol")).lower()
    if rol == "admin_sergem":
        return df.copy()

    cenco_usr = _limpiar_txt(auth.get("cenco"))
    if col_cenco and col_cenco in df.columns and cenco_usr and cenco_usr.lower() != "todos":
        cencos_perm = {_limpiar_txt(x) for x in cenco_usr.split(",") if _limpiar_txt(x)}
        mask = [_limpiar_txt(v) in cencos_perm for v in df[col_cenco].tolist()]
        return df[mask].copy()

    ciudades_perm = obtener_ciudades_permitidas_usuario()
    if ciudades_perm is not None:
        jefe_canon = resolver_jefe_usuario_actual()
        ov_map = _construir_indice_zonas()["override_cedula"] if (jefe_canon and "cedula" in df.columns) else {}
        if jefe_canon and ov_map and "cedula" in df.columns:
            jefe_canon_norm = _normalizar_ciudad(jefe_canon)
            ceds_l = df["cedula"].tolist()
            cius_l = df[col_ciudad].tolist() if col_ciudad in df.columns else [""] * len(df)
            mask = []
            for ced_v, ciu_v in zip(ceds_l, cius_l):
                ck = _limpiar_txt(ced_v)
                if ck in ov_map:
                    mask.append(_normalizar_ciudad(ov_map[ck]) == jefe_canon_norm)
                else:
                    mask.append(_normalizar_ciudad(ciu_v) in ciudades_perm)
            return df[mask].copy()
        if col_ciudad in df.columns:
            mask = [_normalizar_ciudad(v) in ciudades_perm for v in df[col_ciudad].tolist()]
            return df[mask].copy()

    return df.copy()


def filtrar_df_por_jefe_sel(df: pd.DataFrame, f_jefe: str, col_ciudad: str = "ciudad") -> pd.DataFrame:
    if df is None or df.empty or not f_jefe or f_jefe == "Todos":
        return pd.DataFrame() if df is None else df.copy()
    target_norm = _normalizar_ciudad(f_jefe)
    series_j = _serie_jefe_df(df, col_ciudad=col_ciudad, usar_col_override=False)
    mask = [_normalizar_ciudad(j) == target_norm for j in series_j.tolist()]
    return df[mask].copy()


def _obtener_todas_ciudades_catalogo() -> list[str]:
    ciudades_set = set()
    for lst in CIUDADES_CANONICAS_ZONA.values():
        ciudades_set.update(_normalizar_ciudad(c) for c in lst if _limpiar_txt(c))
    for cs in obtener_zonas_dict().values():
        ciudades_set.update(_normalizar_ciudad(c) for c in cs if _limpiar_txt(c))
    ciudades_set.add("IBAGUE")
    for k_df in ("df_personal", "df_cencos", "df_malla"):
        df_tmp = st.session_state.get(k_df)
        if df_tmp is not None and not df_tmp.empty and "ciudad" in df_tmp.columns:
            ciudades_set.update(_normalizar_ciudad(c) for c in df_tmp["ciudad"].dropna().unique().tolist() if _limpiar_txt(c))
    return sorted(c for c in ciudades_set if c)


def obtener_ciudades_formulario() -> list[str]:
    """Devuelve lista limpia y ordenada de ciudades permitidas para formularios de alta/reingreso."""
    ciudades_perm = obtener_ciudades_permitidas_usuario()
    todas_canonicas = _obtener_todas_ciudades_catalogo()
    if ciudades_perm is None:
        return todas_canonicas
    filtradas = [c for c in todas_canonicas if _normalizar_ciudad(c) in ciudades_perm]
    if filtradas:
        return filtradas
    return sorted(ciudades_perm) if ciudades_perm else todas_canonicas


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


# ==============================================================================
# 3. CONEXIÓN A SUPABASE, TRAZABILIDAD Y PERSISTENCIA DE SESIÓN EN URL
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


def actualizar_personal_sb(cedula: str, campos: dict) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("personal").update(campos).eq("cedula", cedula).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def actualizar_cenco_sb(cenco: str, campos: dict) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("cencos_tarifas").update(campos).eq("cenco", cenco).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def eliminar_malla_rango_sb(cedula: str, fechas: list[str], bloque: int | None = 1) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        q = sb.table("malla_programacion").delete().eq("cedula", cedula).in_("fecha", fechas)
        if bloque is not None:
            q = q.eq("bloque", bloque)
        q.execute()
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


def leer_turnos_pendientes_sb(pendiente_id: int) -> tuple[bool, list[dict], str]:
    sb = obtener_sb()
    if sb is None:
        return False, [], "Sin conexión a Supabase."
    try:
        all_rows = []
        offset = 0
        page_size = 500
        while True:
            res = (
                sb.table("malla_turnos_pendientes")
                .select("*")
                .eq("pendiente_id", int(pendiente_id))
                .range(offset, offset + page_size - 1)
                .execute()
            )
            batch = res.data or []
            all_rows.extend(batch)
            if len(batch) < page_size:
                break
            offset += page_size
        return True, all_rows, "OK"
    except Exception as exc:
        return False, [], str(exc)


def actualizar_pendiente_malla_sb(pendiente_id: int, campos: dict) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("malla_pendientes_personal").update(campos).eq("id", int(pendiente_id)).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def upsert_zonas_ciudades_sb(filas: list[dict]) -> tuple[bool, str]:
    if not filas:
        return True, "OK"
    return upsert_sb("zonas_ciudades", filas, on_conflict="ciudad_norm")


def eliminar_ciudad_zona_sb(ciudad_norm: str) -> tuple[bool, str]:
    sb = obtener_sb()
    if sb is None:
        return False, "Sin conexión a Supabase."
    try:
        sb.table("zonas_ciudades").delete().eq("ciudad_norm", ciudad_norm).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def log_traza(
    modulo: str,
    accion: str,
    descripcion: str,
    tabla_afectada: str | None = None,
    registro_id: str | None = None,
    ciudad: str | None = None,
    jefe_zona: str | None = None,
    detalle_anterior=None,
    detalle_nuevo=None,
    auth_override: dict | None = None,
):
    """Registra un evento individual en trazabilidad_operacion sin interrumpir el flujo."""
    ev = construir_evento_trazabilidad(
        auth=auth_override or st.session_state.get("auth", {}),
        ahora_dt=ahora_co(),
        resolver_jefe_fn=resolver_jefe_zona_por_ciudad,
        modulo=modulo,
        accion=accion,
        descripcion=descripcion,
        tabla_afectada=tabla_afectada,
        registro_id=registro_id,
        ciudad=ciudad,
        jefe_zona=jefe_zona,
        detalle_anterior=detalle_anterior,
        detalle_nuevo=detalle_nuevo,
    )
    insertar_trazabilidad_lote(obtener_sb(), [ev])


def log_traza_lote(eventos_params: list[dict]):
    """Registra varios eventos en un solo INSERT batch a Supabase."""
    if not eventos_params:
        return
    auth_act = st.session_state.get("auth", {})
    ahora_act = ahora_co()
    filas_ev = [
        construir_evento_trazabilidad(
            auth=auth_act,
            ahora_dt=ahora_act,
            resolver_jefe_fn=resolver_jefe_zona_por_ciudad,
            **ep,
        )
        for ep in eventos_params
    ]
    insertar_trazabilidad_lote(obtener_sb(), filas_ev)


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
            st.session_state[k] = _normalizar_df_cargado(k, df)
        else:
            st.session_state.setdefault(k, pd.DataFrame())
            errores.append(f"{tabla}: {err}")

    ok_g, df_g, _ = leer_sb("prefactura_glosas")
    st.session_state["df_glosas"] = df_g if ok_g else pd.DataFrame()
    st.session_state["tabla_glosas_ok"] = ok_g

    ok_cc, df_cc, _ = leer_sb("cortes_cerrados")
    st.session_state["df_cortes"] = df_cc if ok_cc else pd.DataFrame()
    st.session_state["tabla_cortes_ok"] = ok_cc

    ok_pm, df_pm, _ = leer_sb("malla_pendientes_personal")
    st.session_state["df_pend_malla"] = _normalizar_df_cargado("df_pend_malla", df_pm) if ok_pm else pd.DataFrame()
    st.session_state["tabla_pend_malla_ok"] = ok_pm

    ok_zc, df_zc, _ = leer_sb("zonas_ciudades")
    st.session_state["df_zonas_ciudades"] = _normalizar_df_cargado("df_zonas_ciudades", df_zc) if ok_zc else pd.DataFrame()
    st.session_state["tabla_zonas_ok"] = ok_zc
    df_p_loaded = st.session_state.get("df_personal", pd.DataFrame())
    st.session_state["col_jefe_pers_ok"] = ("jefe_zona" in df_p_loaded.columns) if not df_p_loaded.empty else False
    st.session_state["col_descanso_pers_ok"] = ("dia_descanso" in df_p_loaded.columns) if not df_p_loaded.empty else False

    st.session_state.db_conectada = len(errores) == 0
    st.session_state.db_error = " | ".join(errores)
    st.session_state.ultima_sincro = ahora_co().strftime("%I:%M:%S %p")
    st.session_state.pop("_zonas_idx_cache", None)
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
            for k in ("sid", "ed_c", "ed_f", "p_fi", "p_ff", "p_jefe", "p_ciu", "p_cli", "p_cmp"):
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
            for k in ("p_fi", "p_ff", "p_jefe", "p_ciu", "p_cli", "p_cmp"):
                val = st.query_params.get(k, "")
                if val:
                    st.session_state[f"url_{k}"] = val
            if st.query_params.get("p_cmp") == "1":
                st.session_state.modo_compacto = True
            for k_del in ("ed_c", "ed_f", "p_fi", "p_ff", "p_jefe", "p_ciu", "p_cli", "p_cmp"):
                if k_del in st.query_params:
                    del st.query_params[k_del]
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


def _calcular_horas_prog(fecha_str: str, h_ini, h_fin, tipo_nov: str, obs_malla: str = "") -> dict:
    if _limpiar_txt(tipo_nov).upper() not in ("TURNO", "APOYO") or not _limpiar_txt(h_ini) or not _limpiar_txt(h_fin):
        return {"hrs": 0.0, "ext": 0.0, "noc": 0.0, "df": 0.0}
    try:
        f_dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d").date()
        t_i = datetime.strptime(_limpiar_txt(h_ini)[:5], "%H:%M").time()
        t_f = datetime.strptime(_limpiar_txt(h_fin)[:5], "%H:%M").time()

        dt_i = datetime.combine(f_dt, t_i)
        dt_f = datetime.combine(f_dt, t_f)
        if dt_f < dt_i:
            dt_f += timedelta(days=1)
        horas_brutas = (dt_f - dt_i).total_seconds() / 3600.0

        obs_u = _limpiar_txt(obs_malla).upper()
        sin_alm = ("SIN ALMUERZO" in obs_u) or ("TURNO DERECHO" in obs_u) or (horas_brutas < 6.0)
        if sin_alm:
            h_sa, h_ra = None, None
        else:
            # Descuenta 1 hora de almuerzo incluida en el horario (ubicada en la mitad del turno)
            dt_mid = dt_i + (dt_f - dt_i) / 2
            h_sa = (dt_mid - timedelta(minutes=30)).time()
            h_ra = (dt_mid + timedelta(minutes=30)).time()

        calc = calcular_jornada(
            f_dt, t_i, h_sa, h_ra, t_f,
            st.session_state.jornada_base,
            sin_almuerzo=sin_alm,
        )
        return {
            "hrs": calc["horas_netas"],
            "ext": max(0.0, calc["horas_extras"]),
            "noc": calc["horas_nocturnas"],
            "df": calc["horas_dom_fest"],
        }
    except Exception:
        return {"hrs": 0.0, "ext": 0.0, "noc": 0.0, "df": 0.0}


def _clase_color_turno(nov: str, hi: str) -> str:
    nov_u = _limpiar_txt(nov).upper()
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
        hora = int(_limpiar_txt(hi)[:2])
        if hora < 10:
            return "p-am"
        if hora < 12:
            return "p-mid"
        return "p-pm"
    except Exception:
        return "p-am"


def _construir_filas_base_matriz(
    df_rango: pd.DataFrame,
    df_p: pd.DataFrame,
    f_jefe: str,
    f_ciu: str,
    f_busq: str,
    incluir_sin_turno: bool,
    f_ini_str: str = "",
) -> list[tuple[str, str, str]]:
    """Devuelve lista ordenada de (ciudad, nombre, cedula) respetando filtros y corte de retiro (estilo Freeway)."""
    personas_set = {}
    if not df_rango.empty:
        for (ciu, nom, ced), _ in df_rango.groupby(["ciudad", "mensajero", "cedula"]):
            personas_set[_limpiar_txt(ced)] = (str(ciu), str(nom), _limpiar_txt(ced))

    if incluir_sin_turno and not df_p.empty:
        cand = filtrar_df_por_jefe_sel(df_p, f_jefe, col_ciudad="ciudad")
        if f_ciu != "Todas":
            cand = cand[cand["ciudad"] == f_ciu]
        if f_busq:
            cand = cand[
                cand["nombre_completo"].astype(str).str.lower().str.contains(f_busq, na=False)
                | cand["cedula"].astype(str).str.lower().str.contains(f_busq, na=False)
            ]
        meta_cand = _construir_meta_personal_map(cand)
        for ced_k, m in meta_cand.items():
            if ced_k in personas_set:
                continue
            es_activo = (m["estado"] == "Activo")
            fc = m["fecha_corte"]
            # Estilo Freeway: retirado/inactivo con fecha_corte se muestra si f_ini <= fecha_corte;
            # si no tiene fecha_corte, solo aparece cuando tiene turnos reales en df_rango.
            if es_activo or (fc and f_ini_str and f_ini_str <= fc):
                personas_set[ced_k] = (m["ciudad"], m["nombre"], ced_k)

    return sorted(personas_set.values(), key=lambda x: (x[0], x[1]))


def generar_excel_matriz_colorizada(df_rango: pd.DataFrame, fechas_rango: list[str], titulo_filtro: str) -> bytes:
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
                nov = _limpiar_txt(r.get("tipo_novedad")).upper()
                hi = _limpiar_txt(r.get("hora_prog_inicio"))[:5]
                hf = _limpiar_txt(r.get("hora_prog_fin"))[:5]
                pv = _limpiar_txt(r.get("punto_venta"))
                cls_p = _clase_color_turno(nov, hi)
                bg_hex, fg_hex = paleta.get(cls_p, ("FFFFFF", "1A202C"))
                cell.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                cell.font = Font(name="Calibri", size=9, bold=True, color=fg_hex)
                if nov in ("TURNO", "APOYO"):
                    cobertura_dia[fs] += 1
                    cnt_turnos += 1
                    cell.value = f"{hi}-{hf}\n{pv[:14]}" if (hi and hf) else nov
                    ch = _calcular_horas_prog(fs, hi, hf, nov, r.get("observacion_malla", ""))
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


def construir_comparativo_prog_vs_real(
    df_malla: pd.DataFrame,
    df_reg: pd.DataFrame,
    f_ini: str,
    f_fin: str,
    f_jefe: str,
    f_ciu: str,
) -> pd.DataFrame:
    if df_malla.empty:
        return pd.DataFrame()
    dm = df_malla.copy()
    dm["fecha"] = dm["fecha"].astype(str).str[:10]
    dm = dm[(dm["fecha"] >= f_ini) & (dm["fecha"] <= f_fin) & (dm["tipo_novedad"].isin(["TURNO", "APOYO"]))]
    dm = filtrar_df_por_jefe_sel(dm, f_jefe, col_ciudad="ciudad")
    if f_ciu != "Todas":
        dm = dm[dm["ciudad"] == f_ciu]
    if dm.empty:
        return pd.DataFrame()

    mapa_reg = {}
    if not df_reg.empty:
        dr = df_reg[df_reg["validacion"] != "Rechazado"].copy()
        for _, rr in dr.iterrows():
            k = (str(rr["fecha"])[:10], _limpiar_txt(rr["cedula"]))
            mapa_reg.setdefault(k, rr)

    _idx_z_cmp = _construir_indice_zonas()
    _ov_cmp, _cm_cmp = _idx_z_cmp["override_cedula"], _idx_z_cmp["ciudad_a_jefe"]
    filas = []
    for _, rm in dm.iterrows():
        f_s = rm["fecha"]
        ced = _limpiar_txt(rm["cedula"])
        hi_prog = _limpiar_txt(rm.get("hora_prog_inicio"))[:5]
        hf_prog = _limpiar_txt(rm.get("hora_prog_fin"))[:5]

        rr = mapa_reg.get((f_s, ced))
        if rr is None:
            estado = "🚨 Sin marcación (Ausente / Pendiente)"
            hi_real, hf_real, h_net, min_ret, val_est = "—", "—", 0.0, 0, "Sin registro"
        else:
            hi_real = _limpiar_txt(rr.get("ingreso"))[:5]
            hf_real = _limpiar_txt(rr.get("salida_turno"))[:5]
            h_net = _limpiar_float(rr.get("horas_netas"), 0.0)
            val_est = _limpiar_txt(rr.get("validacion"))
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
            elif _limpiar_txt(rr.get("punto_venta")).upper() != _limpiar_txt(rm.get("punto_venta")).upper():
                estado = "🔄 Cumplió en otro punto"
            else:
                estado = "✅ Cumplió a tiempo"

        filas.append({
            "Fecha": f_s,
            "Jefe de Zona": _ov_cmp.get(ced) or _cm_cmp.get(_normalizar_ciudad(rm["ciudad"]), "Sin asignar"),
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

    mapa_cencos = {}
    if not df_cencos.empty:
        for _, rc in df_cencos.iterrows():
            mapa_cencos[_limpiar_txt(rc["cenco"])] = rc

    mapa_glosas = {}
    if not df_glosas.empty:
        for _, rg in df_glosas.iterrows():
            mapa_glosas[(_limpiar_txt(rg["quincena"]), _limpiar_txt(rg["cenco"]), _limpiar_txt(rg["cedula"]))] = rg

    filas = []
    for (q, emp, cc, pv, ciu, ced, mens, veh), g in aprob.groupby(
        ["quincena", "empresa_cliente", "cenco", "punto_venta", "ciudad", "cedula", "mensajero", "vehiculo"]
    ):
        cant_dias = 0.0
        for _, gf in g.groupby("fecha"):
            pesos = gf["observacion_soporte"].apply(lambda o: 0.5 if _es_media_jornada(o) else 1.0)
            cant_dias += min(1.0, float(pesos.sum()))
        cant_dias = round(cant_dias, 2)

        dias_lista = ",".join(str(int(d)) for d in sorted(g["dia"].unique().tolist()))
        g_ord = g[g["tipo_dia"] != "Domingo / Festivo"]
        g_df = g[g["tipo_dia"] == "Domingo / Festivo"]

        dias_df = int(g_df["fecha"].nunique())
        horas_df = round(float(g_df["horas_netas"].sum()), 2)

        bal_ord = 0.0
        if not g_ord.empty:
            bases = g_ord["observacion_soporte"].apply(lambda o: round(j_base / 2.0, 2) if _es_media_jornada(o) else j_base)
            bal_ord = round(float((g_ord["horas_netas"] - bases).sum()), 2)

        he_df_exceso = 0.0
        if not g_df.empty:
            bases_df = g_df["observacion_soporte"].apply(lambda o: round(j_base / 2.0, 2) if _es_media_jornada(o) else j_base)
            he_df_exceso = round(float((g_df["horas_netas"] - bases_df).clip(lower=0.0).sum()), 2)

        rc = mapa_cencos.get(_limpiar_txt(cc))
        t_dia = _limpiar_float(rc.get("tarifa_dia")) if rc is not None else 0.0
        t_he = _limpiar_float(rc.get("valor_hora_extra")) if rc is not None else 0.0
        t_df_fija = _limpiar_float(rc.get("tarifa_fija_dom_fest")) if rc is not None else 0.0
        t_df_h = _limpiar_float(rc.get("valor_hora_recargo_df")) if rc is not None else 0.0
        t_h_base = _limpiar_float(rc.get("valor_hora_base")) if rc is not None else 0.0

        if t_dia == 0 and t_h_base > 0:
            he_pagar = 0.0
            val_liq = int(round(float(g["horas_netas"].sum()) * t_h_base))
        elif t_df_fija == 0 and t_df_h == 0:
            he_pagar = max(0.0, round(bal_ord + he_df_exceso, 2))
            val_liq = int(round(cant_dias * t_dia + he_pagar * t_he))
        else:
            he_pagar = max(0.0, bal_ord)
            val_liq = int(round(cant_dias * t_dia + he_pagar * t_he + dias_df * t_df_fija + horas_df * t_df_h))

        obs_cli, resp_sg, est_aud = "", "Liquidado desde marcaciones aprobadas.", "Pendiente"
        rg = mapa_glosas.get((_limpiar_txt(q), _limpiar_txt(cc), _limpiar_txt(ced)))
        if rg is not None:
            obs_cli = _limpiar_txt(rg.get("obs_cliente"))
            resp_sg = _limpiar_txt(rg.get("resp_sergem")) or resp_sg
            est_aud = _limpiar_txt(rg.get("estado_auditoria")) or "Pendiente"

        filas.append({
            "Quincena": q, "Jefe de Zona": resolver_jefe_colaborador(ciu, cedula=ced),
            "Cliente": emp, "CENCO": cc, "Punto de Venta": pv,
            "Ciudad": ciu, "Cédula": ced, "Mensajero": mens, "Vehículo": veh,
            "Días": dias_lista, "Cant. Días": cant_dias, "Horas Extras": he_pagar,
            "Días Dom/Fest": dias_df, "Horas Dom/Fest": horas_df,
            "Valor Liquidado ($)": val_liq,
            "Observación Cliente": obs_cli, "Respuesta SERGEM": resp_sg,
            "Estado Auditoría": est_aud,
        })
    return pd.DataFrame(filas)


def generar_excel_estilizado(hojas: dict[str, pd.DataFrame]) -> bytes:
    hojas_validas = {n: df_h for n, df_h in hojas.items() if df_h is not None and not df_h.empty}
    if not hojas_validas:
        hojas_validas = {"Sin_Datos": pd.DataFrame([{"Aviso": "Sin registros para exportar"}])}

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for nombre, df_h in hojas_validas.items():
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
# 5. MODALES INTERACTIVOS (AISLADOS POR ZONA PARA JEFES DE ZONA)
# ==============================================================================
@st.dialog("✏️ Programar / Editar Novedad en Matriz", width="large")
def dialogo_editar_celda(cedula_ini: str | None = None, fecha_ini_str: str | None = None):
    df_p = filtrar_df_por_alcance_usuario(st.session_state.get("df_personal", pd.DataFrame()), col_ciudad="ciudad", col_cenco=None)
    df_m = filtrar_df_por_alcance_usuario(st.session_state.get("df_malla", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    df_c = filtrar_df_por_alcance_usuario(st.session_state.get("df_cencos", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")

    if df_p.empty:
        st.error("No hay colaboradores disponibles dentro de tu zona asignada.")
        return

    if cedula_ini:
        ced_ini_c = _limpiar_txt(cedula_ini)
        m_ret = df_p[df_p["cedula"].apply(_limpiar_txt) == ced_ini_c]
        if not m_ret.empty and _limpiar_txt(m_ret.iloc[0].get("estado")) != "Activo":
            rr = m_ret.iloc[0]
            est_rr = _limpiar_txt(rr.get("estado"))
            fc_rr = _a_fecha_str_segura(rr.get("fecha_retiro")) or _a_fecha_str_segura(rr.get("fecha_corte"))
            nom_rr = _limpiar_txt(rr.get("nombre_completo"))
            txt_corte = f" (último día laborado: **{fc_rr}**)" if fc_rr else " (sin fecha de corte registrada)"
            st.warning(
                f"🔒 **{nom_rr}** (`{ced_ini_c}`) figura como **{est_rr}**{txt_corte}. "
                "Esta vista es histórica de **solo lectura**. Si regresó a laborar, reactívalo primero en "
                "**🔄 Retirar / Reactivar Trabajador**."
            )
            if fecha_ini_str and not df_m.empty:
                df_m_h = df_m[
                    (df_m["cedula"].astype(str).str.strip() == ced_ini_c)
                    & (df_m["fecha"].astype(str).str[:10] == fecha_ini_str[:10])
                ]
                if not df_m_h.empty:
                    cols_h = [c for c in ["fecha", "tipo_novedad", "punto_venta", "empresa_cliente", "hora_prog_inicio", "hora_prog_fin", "observacion_malla"] if c in df_m_h.columns]
                    st.dataframe(df_m_h[cols_h], use_container_width=True, hide_index=True)
                else:
                    st.info(f"No hay programación registrada para el **{fecha_ini_str[:10]}**.")
            return

    df_act = df_p[df_p["estado"] == "Activo"].sort_values(by="nombre_completo")
    if df_act.empty:
        st.error("No hay colaboradores activos en tu zona.")
        return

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

    nov_def = _limpiar_txt(reg_actual.get("tipo_novedad")).upper() if reg_actual is not None else "TURNO"
    if nov_def not in TIPOS_NOVEDAD:
        nov_def = "TURNO"
    pv_def = _limpiar_txt(reg_actual.get("punto_venta")) if reg_actual is not None else ""
    emp_def = _limpiar_txt(reg_actual.get("empresa_cliente")) if reg_actual is not None else "Grupo Éxito"
    cc_def = _limpiar_txt(reg_actual.get("cenco")) if reg_actual is not None else cc_pers
    ciu_def = _limpiar_txt(reg_actual.get("ciudad")).upper() if reg_actual is not None else ciu_pers
    obs_def = _limpiar_txt(reg_actual.get("observacion_malla")) if reg_actual is not None else ""
    hi_def = _parse_time_safe(reg_actual.get("hora_prog_inicio") if reg_actual is not None else None, time(8, 0))
    hf_def = _parse_time_safe(reg_actual.get("hora_prog_fin") if reg_actual is not None else None, time(16, 0))

    c1, c2, c3 = st.columns([1.1, 1.6, 0.65])
    tipo_nov = c1.selectbox("📌 Concepto / Novedad:", TIPOS_NOVEDAD, index=TIPOS_NOVEDAD.index(nov_def))
    bloque_sel = c3.number_input("Bloque:", min_value=1, max_value=2, value=1, step=1, help="Usa 1 para turno normal o 2 si es turno partido")

    if tipo_nov in ("TURNO", "APOYO"):
        preset_keys = list(PLANTILLAS_TURNO.keys())
        idx_preset = len(preset_keys) - 1
        for i_pr, k_pr in enumerate(preset_keys):
            if PLANTILLAS_TURNO[k_pr] == (hi_def, hf_def):
                idx_preset = i_pr
                break
        preset = c2.selectbox("⚡ Turno rápido (Plantilla):", preset_keys, index=idx_preset)
        if PLANTILLAS_TURNO[preset] is not None:
            hi_def, hf_def = PLANTILLAS_TURNO[preset]

        ch1, ch2 = st.columns(2)
        h_ini_sel = ch1.time_input("Hora Inicio:", value=hi_def, key=f"dlg_hi_{preset}_{ced_sel}_{f_base}")
        h_fin_sel = ch2.time_input("Hora Fin:", value=hf_def, key=f"dlg_hf_{preset}_{ced_sel}_{f_base}")
        st.caption("⏱️ Los horarios de 6 horas o más incluyen 1 hora de almuerzo (ej. 7 A 3, 8 A 4, 9 A 5, 10 A 6, 11 A 7, 12 A 8 = **7.0h laboradas**).")

        ver_otras_ciu = st.checkbox(
            f"🌐 Mostrar también CENCOs de otras ciudades de mi regional (apoyos fuera de {ciu_pers})",
            value=False,
            key=f"dlg_ver_otras_ciu_{ced_sel}_{f_base}",
        )
        df_c_filtrado = df_c.copy()
        if not df_c_filtrado.empty and not ver_otras_ciu and ciu_pers and ciu_pers != "NACIONAL":
            ciu_pers_norm = _normalizar_ciudad(ciu_pers)
            df_c_filtrado = df_c_filtrado[df_c_filtrado["ciudad"].apply(_normalizar_ciudad) == ciu_pers_norm]

        ops_cc = {"(Mantener actual / Escribir manual)": None}
        if not df_c_filtrado.empty:
            for _, rc in df_c_filtrado.sort_values(by=["ciudad", "empresa_cliente", "punto_venta"]).iterrows():
                ops_cc[f"{rc['cenco']} | {rc['empresa_cliente']} - {rc['punto_venta']} ({rc['ciudad']})"] = rc
        elif not ver_otras_ciu:
            st.caption(
                f"ℹ️ No hay CENCOs registrados aún para **{ciu_pers}**. Puedes crearlos en **➕ 4. Mi Personal y Clientes**, "
                "escribir los datos abajo manualmente o marcar la casilla superior para ver otras ciudades de tu regional."
            )
        sel_cc_lbl = st.selectbox(
            f"🏢 Seleccionar CENCO de {ciu_pers} (opcional):" if not ver_otras_ciu else "🏢 Seleccionar CENCO de mi regional (opcional):",
            list(ops_cc.keys()),
            key=f"dlg_sel_cc_{ced_sel}_{f_base}_{ver_otras_ciu}",
        )
        rc_sel = ops_cc[sel_cc_lbl]

        cp1, cp2, cp3, cp4 = st.columns([1.1, 1.4, 0.7, 0.9])
        emp_in = cp1.text_input(
            "Cliente:",
            value=_limpiar_txt(rc_sel["empresa_cliente"]) if rc_sel is not None else (emp_def or "Grupo Éxito"),
            key=f"dlg_emp_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
        pv_in = cp2.text_input(
            "Punto de Venta / Sede:",
            value=_limpiar_txt(rc_sel["punto_venta"]) if rc_sel is not None else (pv_def or f"OPERACIÓN {ciu_pers}"),
            key=f"dlg_pv_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
        cc_in = cp3.text_input(
            "CENCO:",
            value=_limpiar_txt(rc_sel["cenco"]) if rc_sel is not None else cc_def,
            key=f"dlg_cc_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
        ciu_in = cp4.text_input(
            "Ciudad:",
            value=_limpiar_txt(rc_sel["ciudad"]).upper() if rc_sel is not None else (ciu_def or ciu_pers),
            key=f"dlg_ciu_{sel_cc_lbl}_{ced_sel}_{f_base}",
        )
    else:
        c2.info(f"Se aplicará novedad **{tipo_nov}** (sin horario laboral).")
        h_ini_sel, h_fin_sel = None, None
        emp_in, pv_in, cc_in, ciu_in = (emp_def or "Grupo Éxito"), (pv_def or ciu_pers), cc_def, (ciu_def or ciu_pers)

    st.markdown("---")
    st.markdown("**📅 Rango de aplicación y día(s) de descanso:**")
    cr1, cr2, cr3 = st.columns([1, 1, 1.5])

    key_fd = f"dlg_fdesde_{ced_sel}_{f_base}"
    key_fh = f"dlg_fhasta_{ced_sel}_{f_base}"
    if key_fd not in st.session_state:
        st.session_state[key_fd] = f_base
    f_desde = cr1.date_input("Aplicar DESDE:", key=key_fd)

    if key_fh not in st.session_state or st.session_state[key_fh] < f_desde:
        st.session_state[key_fh] = f_desde
    f_hasta = cr2.date_input("Aplicar HASTA:", min_value=f_desde, key=key_fh)

    if tipo_nov in ("TURNO", "APOYO"):
        desc_pact_raw = _limpiar_txt(r_pers.get("dia_descanso"))
        desc_pact_def = [d for d in [x.strip() for x in desc_pact_raw.split(",")] if d in DIAS_ES] if desc_pact_raw else []
        dias_descanso_sel = cr3.multiselect(
            "🛌 Día(s) de descanso en el rango:",
            options=DIAS_ES,
            default=desc_pact_def,
            placeholder="Ninguno (programar todos los días)",
            help="Se precarga el día de descanso pactado (si está definido), pero puedes cambiarlo o quitarlo libremente según la operación.",
            key=f"dlg_desc_{ced_sel}_{f_base}",
        )
        if desc_pact_def:
            cr3.caption(f"ℹ️ Descanso pactado precargado: **{', '.join(desc_pact_def)}** (editable).")
    else:
        dias_descanso_sel = []
        cr3.caption("Se aplicará la novedad seleccionada en todos los días del rango.")

    obs_in = st.text_input("📝 Observación / Nota:", value=obs_def, placeholder="Ej. Cobertura incapacidad, apoyo ruta o descanso compensatorio")

    fechas_dt = []
    cur = f_desde
    while cur <= f_hasta:
        fechas_dt.append(cur)
        cur += timedelta(days=1)
    fechas_aplicar = [d.strftime("%Y-%m-%d") for d in fechas_dt]

    dias_desc_set = set(dias_descanso_sel)
    cnt_desc_rango = sum(1 for d in fechas_dt if tipo_nov in ("TURNO", "APOYO") and DIAS_ES[d.weekday()] in dias_desc_set)
    cnt_turno_rango = len(fechas_dt) - cnt_desc_rango

    # Detectar si en el rango seleccionado el colaborador ya tiene programación en este bloque
    existentes_map = {}
    if not df_m.empty and fechas_aplicar:
        df_m_chk = df_m[
            (df_m["cedula"].astype(str).str.strip() == ced_sel)
            & (df_m["bloque"].astype(int) == int(bloque_sel))
            & (df_m["fecha"].astype(str).str[:10].isin(fechas_aplicar))
        ].sort_values(by="fecha")
        for _, rex in df_m_chk.iterrows():
            fs_ex = str(rex["fecha"])[:10]
            nov_ex = _limpiar_txt(rex.get("tipo_novedad")).upper()
            hi_ex = _limpiar_txt(rex.get("hora_prog_inicio"))[:5]
            hf_ex = _limpiar_txt(rex.get("hora_prog_fin"))[:5]
            pv_ex = _limpiar_txt(rex.get("punto_venta"))
            desc_ex = f"{nov_ex} ({hi_ex}-{hf_ex} | {pv_ex})" if (hi_ex and hf_ex) else f"{nov_ex} ({pv_ex})"
            existentes_map[fs_ex] = desc_ex

    solo_vacios = False
    if existentes_map:
        muestra_ex = [f"• **{f_k}**: {v_k}" for f_k, v_k in list(existentes_map.items())[:8]]
        extra_ex = f"\n• ... y **{len(existentes_map) - 8} día(s) más**." if len(existentes_map) > 8 else ""
        st.warning(
            f"⚠️ **{nom_sel}** ya tiene programación asignada en **{len(existentes_map)} de los {len(fechas_aplicar)} día(s)** "
            f"del rango (Bloque {int(bloque_sel)}):\n\n" + "\n".join(muestra_ex) + extra_ex
        )
        modo_conflicto = st.radio(
            "¿Qué deseas hacer con los días que ya tienen programación?",
            [
                "✏️ Sobrescribir los días existentes y actualizar todo el rango",
                "🛡️ Respetar lo ya programado (aplicar solo en los días vacíos)",
            ],
            index=0 if len(fechas_aplicar) == 1 else 1,
            key=f"dlg_conflicto_{ced_sel}_{f_base}_{len(fechas_aplicar)}_{int(bloque_sel)}",
        )
        solo_vacios = modo_conflicto.startswith("🛡️")

    fechas_dt_ef = [d for d in fechas_dt if (not solo_vacios) or (d.strftime("%Y-%m-%d") not in existentes_map)]
    fechas_ef = [d.strftime("%Y-%m-%d") for d in fechas_dt_ef]
    cnt_desc_ef = sum(1 for d in fechas_dt_ef if tipo_nov in ("TURNO", "APOYO") and DIAS_ES[d.weekday()] in dias_desc_set)
    cnt_turno_ef = len(fechas_dt_ef) - cnt_desc_ef

    if not fechas_dt_ef:
        st.info("ℹ️ Todos los días del rango ya tienen programación y elegiste respetarlos. Cambia a **Sobrescribir** o amplía el rango.")
    elif cnt_desc_ef > 0:
        st.caption(
            f"Se aplicará sobre **{len(fechas_ef)} día(s)** para **{nom_sel}**: "
            f"**{cnt_turno_ef} día(s) de {tipo_nov}** y **{cnt_desc_ef} día(s) de DESCANSO** ({', '.join(dias_descanso_sel)})."
        )
    else:
        st.caption(f"Se aplicará sobre **{len(fechas_ef)} día(s)** para **{nom_sel}**.")

    b1, b2 = st.columns([1.4, 1])
    if b1.button("💾 Aplicar Programación", type="primary", use_container_width=True):
        if not fechas_ef:
            st.warning("No hay días pendientes por actualizar con la opción seleccionada.")
        else:
            congeladas = [fs for fs in fechas_ef if es_fecha_congelada(fs)]
            if congeladas:
                st.error(f"🔒 No se puede modificar: la fecha `{congeladas[0]}` pertenece a una quincena congelada.")
            else:
                filas = []
                for dt_cur in fechas_dt_ef:
                    fs = dt_cur.strftime("%Y-%m-%d")
                    es_dia_desc = (tipo_nov in ("TURNO", "APOYO")) and (DIAS_ES[dt_cur.weekday()] in dias_desc_set)
                    nov_fila = "DESCANSO" if es_dia_desc else tipo_nov
                    filas.append({
                        "fecha": fs,
                        "cedula": ced_sel,
                        "mensajero": nom_sel,
                        "empresa_cliente": _limpiar_txt(emp_in) or "Grupo Éxito",
                        "cenco": _limpiar_txt(cc_in) or cc_pers,
                        "punto_venta": _limpiar_txt(pv_in) or ciu_pers,
                        "ciudad": _limpiar_txt(ciu_in).upper() or ciu_pers,
                        "bloque": int(bloque_sel),
                        "hora_prog_inicio": None if es_dia_desc else (h_ini_sel.strftime("%H:%M:%S") if h_ini_sel else None),
                        "hora_prog_fin": None if es_dia_desc else (h_fin_sel.strftime("%H:%M:%S") if h_fin_sel else None),
                        "tipo_novedad": nov_fila,
                        "jefe_zona_carga": st.session_state.auth["nombre"],
                        "observacion_malla": (_limpiar_txt(obs_in) or "Descanso programado") if es_dia_desc else _limpiar_txt(obs_in),
                    })
                ok, err = upsert_sb("malla_programacion", filas, on_conflict="fecha,cedula,bloque")
                if ok:
                    ciu_log = _limpiar_txt(ciu_in).upper() or ciu_pers
                    pv_log = _limpiar_txt(pv_in) or ciu_pers
                    resumen_desc = f" | Descanso: {', '.join(dias_descanso_sel)} ({cnt_desc_ef}d)" if cnt_desc_ef > 0 else ""
                    sobrescritos_ef = {f_k: v_k for f_k, v_k in existentes_map.items() if f_k in set(fechas_ef)}
                    log_traza(
                        modulo="Malla de Turnos",
                        accion="PROGRAMAR_MALLA",
                        tabla_afectada="malla_programacion",
                        registro_id=ced_sel,
                        ciudad=ciu_log,
                        descripcion=(
                            f"Programó {tipo_nov} para {nom_sel} ({ced_sel}) en {len(filas)} día(s) "
                            f"({fechas_ef[0]} a {fechas_ef[-1]}){resumen_desc} | Sede: {pv_log}"
                        ),
                        detalle_anterior=sobrescritos_ef if sobrescritos_ef else None,
                        detalle_nuevo={
                            "cedula": ced_sel,
                            "mensajero": nom_sel,
                            "tipo_novedad": tipo_nov,
                            "bloque": int(bloque_sel),
                            "fechas": fechas_ef,
                            "dias_descanso": dias_descanso_sel,
                            "dias_turno_total": cnt_turno_ef,
                            "dias_descanso_total": cnt_desc_ef,
                            "respeto_existentes": solo_vacios,
                            "hora_inicio": h_ini_sel.strftime("%H:%M") if h_ini_sel else None,
                            "hora_fin": h_fin_sel.strftime("%H:%M") if h_fin_sel else None,
                            "empresa_cliente": _limpiar_txt(emp_in) or "Grupo Éxito",
                            "cenco": _limpiar_txt(cc_in) or cc_pers,
                            "punto_venta": pv_log,
                            "ciudad": ciu_log,
                            "observacion": _limpiar_txt(obs_in),
                        },
                    )
                    cargar_todo(False)
                    msg_flash = (
                        f"✅ Programación aplicada para {nom_sel}: {cnt_turno_ef} día(s) de {tipo_nov} y {cnt_desc_ef} día(s) de DESCANSO."
                        if cnt_desc_ef > 0
                        else f"✅ Programación aplicada ({tipo_nov}) para {nom_sel} en {len(filas)} día(s)."
                    )
                    st.session_state["flash_msg"] = ("success", msg_flash)
                    st.rerun()
                else:
                    st.error(f"Error al guardar: {err}")

    if b2.button("🗑️ Limpiar / Borrar Rango", use_container_width=True):
        if not fechas_aplicar:
            st.warning("Selecciona al menos 1 día.")
        else:
            congeladas = [fs for fs in fechas_aplicar if es_fecha_congelada(fs)]
            if congeladas:
                st.error(f"🔒 No se puede borrar: la fecha `{congeladas[0]}` pertenece a una quincena congelada.")
            else:
                ok, err = eliminar_malla_rango_sb(ced_sel, fechas_aplicar, bloque=int(bloque_sel))
                if ok:
                    log_traza(
                        modulo="Malla de Turnos",
                        accion="ELIMINAR_MALLA",
                        tabla_afectada="malla_programacion",
                        registro_id=ced_sel,
                        ciudad=ciu_pers,
                        descripcion=(
                            f"Eliminó programación (bloque {int(bloque_sel)}) de {nom_sel} ({ced_sel}) "
                            f"en {len(fechas_aplicar)} día(s) ({fechas_aplicar[0]} a {fechas_aplicar[-1]})"
                        ),
                        detalle_anterior={
                            "cedula": ced_sel,
                            "mensajero": nom_sel,
                            "bloque": int(bloque_sel),
                            "fechas_eliminadas": fechas_aplicar,
                        },
                    )
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("warning", f"🗑️ Se eliminó la programación de {nom_sel} en {len(fechas_aplicar)} día(s).")
                    st.rerun()
                else:
                    st.error(f"Error al borrar: {err}")


@st.dialog("📋 Clonar Semana Anterior", width="medium")
def dialogo_clonar_semana(ciudad_default: str, jefe_default: str = "Todos"):
    df_m = filtrar_df_por_alcance_usuario(st.session_state.get("df_malla", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    if df_m.empty:
        st.info("No hay datos de malla en tu zona para clonar.")
        return

    hoy = hoy_co()
    lunes_act = hoy - timedelta(days=hoy.weekday())
    lunes_ant = lunes_act - timedelta(days=7)

    c1, c2 = st.columns(2)
    f_orig = c1.date_input("Lunes semana ORIGEN:", value=lunes_ant)
    f_dest = c2.date_input("Lunes semana DESTINO:", value=lunes_act)

    rol_act = _limpiar_txt(st.session_state.auth.get("rol")).lower()
    jefe_clon = "Todos"
    if rol_act == "admin_sergem":
        j_opts = ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"]
        idx_j = j_opts.index(jefe_default) if jefe_default in j_opts else 0
        jefe_clon = st.selectbox("👔 Jefe de Zona a clonar:", j_opts, index=idx_j)
        df_m = filtrar_df_por_jefe_sel(df_m, jefe_clon, col_ciudad="ciudad")

    ciudades = ["Todas"] + sorted(df_m["ciudad"].dropna().astype(str).unique().tolist())
    idx_c = ciudades.index(ciudad_default) if ciudad_default in ciudades else 0
    ciu_clon = st.selectbox("📍 Filtrar Ciudad a clonar:", ciudades, index=idx_c)
    solo_turnos = st.checkbox("Clonar solo turnos, apoyos y descansos (omitir incapacidades/permisos)", value=True)
    sobrescribir_dest = st.checkbox(
        "Sobrescribir días que ya tengan programación en la semana destino",
        value=False,
        help="Si se deja desmarcado, la clonación respetará los turnos o novedades que ya estén cargados en la semana destino.",
    )

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    fechas_orig_prev = [(f_orig + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(7)]
    fechas_dest_prev = [(f_dest + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(7)]
    dest_existentes_keys = set()
    df_dest_ex = df_m[df_m["fecha"].isin(fechas_dest_prev)]
    if ciu_clon != "Todas":
        df_dest_ex = df_dest_ex[df_dest_ex["ciudad"] == ciu_clon]
    for _, rd_ex in df_dest_ex.iterrows():
        dest_existentes_keys.add((str(rd_ex["fecha"])[:10], _limpiar_txt(rd_ex["cedula"]), int(_limpiar_float(rd_ex.get("bloque"), 1))))

    if dest_existentes_keys:
        st.warning(
            f"⚠️ La semana destino ({fechas_dest_prev[0]} al {fechas_dest_prev[-1]}) ya tiene **{len(dest_existentes_keys)} turno(s)/novedad(es)** registrados. "
            + ("Se sobrescribirán las coincidencias." if sobrescribir_dest else "Se respetarán y solo se llenarán los días vacíos.")
        )

    st.caption(
        f"Se copiarán los 7 días del **{f_orig.strftime('%Y-%m-%d')} al {(f_orig + timedelta(days=6)).strftime('%Y-%m-%d')}** "
        f"hacia el **{f_dest.strftime('%Y-%m-%d')} al {(f_dest + timedelta(days=6)).strftime('%Y-%m-%d')}**."
    )

    if st.button("🚀 Ejecutar Clonación de Semana", type="primary", use_container_width=True):
        sub = df_m[df_m["fecha"].isin(fechas_orig_prev)].copy()
        if ciu_clon != "Todas":
            sub = sub[sub["ciudad"] == ciu_clon]
        if solo_turnos:
            sub = sub[sub["tipo_novedad"].isin(["TURNO", "APOYO", "DESCANSO"])]

        if sub.empty:
            st.warning("No se encontraron registros en la semana origen con esos filtros.")
            return

        meta_clon = _construir_meta_personal_map(st.session_state.get("df_personal", pd.DataFrame()))
        delta_dias = (f_dest - f_orig).days
        filas_new = []
        omitidos_ex = 0
        omitidos_ret = 0
        for _, r in sub.iterrows():
            dt_o = datetime.strptime(r["fecha"], "%Y-%m-%d").date()
            f_nueva = (dt_o + timedelta(days=delta_dias)).strftime("%Y-%m-%d")
            if es_fecha_congelada(f_nueva):
                continue
            ced_k = _limpiar_txt(r["cedula"])
            mp_k = meta_clon.get(ced_k)
            if mp_k and mp_k["estado"] != "Activo":
                if (not mp_k["fecha_corte"]) or (f_nueva > mp_k["fecha_corte"]):
                    omitidos_ret += 1
                    continue
            blq_k = int(_limpiar_float(r.get("bloque"), 1))
            if (not sobrescribir_dest) and ((f_nueva, ced_k, blq_k) in dest_existentes_keys):
                omitidos_ex += 1
                continue
            filas_new.append({
                "fecha": f_nueva,
                "cedula": _limpiar_txt(r["cedula"]),
                "mensajero": _limpiar_txt(r["mensajero"]),
                "empresa_cliente": _limpiar_txt(r["empresa_cliente"]) or "Grupo Éxito",
                "cenco": _limpiar_txt(r["cenco"]),
                "punto_venta": _limpiar_txt(r["punto_venta"]),
                "ciudad": _limpiar_txt(r["ciudad"]).upper(),
                "bloque": int(_limpiar_float(r.get("bloque"), 1)),
                "hora_prog_inicio": _limpiar_time_sql(r.get("hora_prog_inicio")),
                "hora_prog_fin": _limpiar_time_sql(r.get("hora_prog_fin")),
                "tipo_novedad": _limpiar_txt(r["tipo_novedad"]) or "TURNO",
                "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": f"Clonado desde {r['fecha']}",
            })

        if not filas_new:
            st.warning(
                f"No hubo filas nuevas para clonar ({omitidos_ex} coincidencias respetadas en semana destino; "
                "marca 'Sobrescribir' si deseas reemplazarlas o revisa si la quincena está congelada)."
            )
            return

        ok, err = upsert_sb("malla_programacion", filas_new, on_conflict="fecha,cedula,bloque")
        if ok:
            log_traza(
                modulo="Malla de Turnos",
                accion="CLONAR_SEMANA",
                tabla_afectada="malla_programacion",
                registro_id=f"{f_orig}->{f_dest}",
                ciudad=ciu_clon if ciu_clon != "Todas" else None,
                jefe_zona=jefe_clon if jefe_clon != "Todos" else None,
                descripcion=f"Clonó {len(filas_new)} registro(s) de semana {f_orig} hacia {f_dest} (Ciudad: {ciu_clon})",
                detalle_nuevo={
                    "origen": str(f_orig),
                    "destino": str(f_dest),
                    "jefe_zona_filtro": jefe_clon,
                    "ciudad": ciu_clon,
                    "solo_turnos": solo_turnos,
                    "cantidad_filas": len(filas_new),
                },
            )
            cargar_todo(False)
            notas_om = []
            if omitidos_ex > 0:
                notas_om.append(f"{omitidos_ex} día(s) ya programado(s) respetado(s)")
            if omitidos_ret > 0:
                notas_om.append(f"{omitidos_ret} turno(s) de personal retirado omitido(s)")
            extra_om = f" ({'; '.join(notas_om)})." if notas_om else "."
            st.session_state["flash_msg"] = ("success", f"✅ Semana clonada: {len(filas_new)} turnos/descansos generados{extra_om}")
            st.rerun()
        else:
            st.error(f"Error al clonar: {err}")


@st.dialog("🔄 Intercambiar Turno (Permuta entre Colaboradores)", width="medium")
def dialogo_permuta():
    df_m = filtrar_df_por_alcance_usuario(st.session_state.get("df_malla", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    if df_m.empty:
        st.info("No hay turnos cargados en tu zona para permutar.")
        return

    df_m["fecha"] = df_m["fecha"].astype(str).str[:10]
    f_perm = st.date_input("📅 Fecha de la permuta:", value=hoy_co())
    f_str = f_perm.strftime("%Y-%m-%d")

    sub = df_m[(df_m["fecha"] == f_str) & (df_m["bloque"] == 1)].sort_values(by="mensajero")
    if len(sub) < 2:
        st.warning(f"Se necesitan al menos 2 colaboradores programados en tu zona el {f_str} para intercambiar turnos.")
        return

    ops = {
        f"{r['mensajero']} ({r['ciudad']} | {r['tipo_novedad']} {_limpiar_txt(r.get('hora_prog_inicio'))[:5]}-{_limpiar_txt(r.get('hora_prog_fin'))[:5]} {r['punto_venta']})": r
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
                "fecha": f_str, "cedula": _limpiar_txt(p1["cedula"]), "mensajero": _limpiar_txt(p1["mensajero"]),
                "empresa_cliente": _limpiar_txt(p2["empresa_cliente"]), "cenco": _limpiar_txt(p2["cenco"]),
                "punto_venta": _limpiar_txt(p2["punto_venta"]), "ciudad": _limpiar_txt(p2["ciudad"]).upper(), "bloque": 1,
                "hora_prog_inicio": _limpiar_time_sql(p2.get("hora_prog_inicio")),
                "hora_prog_fin": _limpiar_time_sql(p2.get("hora_prog_fin")),
                "tipo_novedad": _limpiar_txt(p2["tipo_novedad"]), "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": nota,
            },
            {
                "fecha": f_str, "cedula": _limpiar_txt(p2["cedula"]), "mensajero": _limpiar_txt(p2["mensajero"]),
                "empresa_cliente": _limpiar_txt(p1["empresa_cliente"]), "cenco": _limpiar_txt(p1["cenco"]),
                "punto_venta": _limpiar_txt(p1["punto_venta"]), "ciudad": _limpiar_txt(p1["ciudad"]).upper(), "bloque": 1,
                "hora_prog_inicio": _limpiar_time_sql(p1.get("hora_prog_inicio")),
                "hora_prog_fin": _limpiar_time_sql(p1.get("hora_prog_fin")),
                "tipo_novedad": _limpiar_txt(p1["tipo_novedad"]), "jefe_zona_carga": st.session_state.auth["nombre"],
                "observacion_malla": nota,
            },
        ]
        ok, err = upsert_sb("malla_programacion", filas_sw, on_conflict="fecha,cedula,bloque")
        if ok:
            log_traza(
                modulo="Malla de Turnos",
                accion="PERMUTA",
                tabla_afectada="malla_programacion",
                registro_id=f"{f_str}:{_limpiar_txt(p1['cedula'])}<->{_limpiar_txt(p2['cedula'])}",
                ciudad=_limpiar_txt(p1["ciudad"]).upper(),
                descripcion=f"Intercambió turno el {f_str}: {p1['mensajero']} <-> {p2['mensajero']}",
                detalle_anterior={
                    "colaborador_a": {
                        "cedula": _limpiar_txt(p1["cedula"]),
                        "mensajero": _limpiar_txt(p1["mensajero"]),
                        "punto_venta": _limpiar_txt(p1["punto_venta"]),
                        "inicio": _limpiar_txt(p1.get("hora_prog_inicio")),
                        "fin": _limpiar_txt(p1.get("hora_prog_fin")),
                        "novedad": _limpiar_txt(p1.get("tipo_novedad")),
                    },
                    "colaborador_b": {
                        "cedula": _limpiar_txt(p2["cedula"]),
                        "mensajero": _limpiar_txt(p2["mensajero"]),
                        "punto_venta": _limpiar_txt(p2["punto_venta"]),
                        "inicio": _limpiar_txt(p2.get("hora_prog_inicio")),
                        "fin": _limpiar_txt(p2.get("hora_prog_fin")),
                        "novedad": _limpiar_txt(p2.get("tipo_novedad")),
                    },
                },
                detalle_nuevo={"fecha": f_str, "nota": nota},
            )
            cargar_todo(False)
            st.session_state["flash_msg"] = ("success", f"🔄 Permuta aplicada exitosamente para el {f_str}.")
            st.rerun()
        else:
            st.error(f"Error: {err}")


@st.dialog("👤 Registrar Nuevo Trabajador", width="medium")
def dialogo_nuevo_trabajador():
    st.caption("Crea un colaborador nuevo en tu regional. Al guardar, quedará disponible de inmediato en la matriz de turnos.")
    ciudades_disp = obtener_ciudades_formulario()
    df_c_zona = filtrar_df_por_alcance_usuario(st.session_state.get("df_cencos", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    df_p_all = st.session_state.get("df_personal", pd.DataFrame())

    ops_lugar = {"(Sin CENCO base fijo / Supernumerario)": ("", "")}
    if not df_c_zona.empty:
        for _, rc in df_c_zona.sort_values(by=["ciudad", "empresa_cliente", "punto_venta"]).iterrows():
            cc_val = _limpiar_txt(rc["cenco"])
            lbl = f"{cc_val} | {rc['empresa_cliente']} - {rc['punto_venta']} ({rc['ciudad']})"
            ops_lugar[lbl] = (cc_val, _limpiar_txt(rc["ciudad"]).upper())

    with st.form("f_modal_nuevo_trabajador"):
        c1, c2 = st.columns([1.4, 1])
        nom_in = c1.text_input("Nombre Completo *:", placeholder="Ej. CARLOS ANDRES GOMEZ PEREZ")
        ced_in = c2.text_input("Cédula (sin puntos) *:", placeholder="Ej. 1015444888")

        c3, c4 = st.columns(2)
        ciu_in = c3.selectbox("Ciudad / Regional *:", ciudades_disp)
        veh_in = c4.selectbox("Vehículo *:", VEHICULOS_CATALOGO)

        lugar_sel = st.selectbox("📍 Lugar donde va a trabajar (Cliente / CENCO):", list(ops_lugar.keys()))

        c5, c6, c7 = st.columns(3)
        cel_in = c5.text_input("Celular:", placeholder="Ej. 3001234567")
        pla_in = c6.text_input("Placa:", placeholder="Ej. ABC12D")
        vinc_in = c7.selectbox("Vinculación:", ["Fijo / Planta", "Prestación de Servicios"])

        rol_nt = _limpiar_txt(st.session_state.auth.get("rol")).lower()
        jef_nt = "(Según ciudad)"
        c_desc, c_pin = st.columns([1.0, 1.35])
        desc_nt = c_desc.selectbox(
            "🛌 Día de descanso pactado:",
            options=["Sin definir / Rotativo"] + DIAS_ES,
            index=0,
            help="Día habitual de descanso acordado al ingreso. Al programar en la Matriz se precargará automáticamente, pero podrá cambiarse si la operación lo requiere.",
        )
        pin_in = c_pin.text_input("PIN de acceso (opcional — últimos 4 dígitos de la cédula si se deja vacío):", max_chars=6)
        if rol_nt == "admin_sergem" and st.session_state.get("col_jefe_pers_ok", False):
            jef_nt = st.selectbox("👔 Jefe de Zona (opcional — si eliges 'Según ciudad' se asigna automático):", ["(Según ciudad)"] + obtener_lista_jefes_zona())

        if st.form_submit_button("💾 Guardar Nuevo Trabajador", type="primary", use_container_width=True):
            ced_ok = "".join(ch for ch in _limpiar_txt(ced_in) if ch.isdigit())
            nom_ok = " ".join(_limpiar_txt(nom_in).upper().split())
            if not ced_ok or len(ced_ok) < 5 or not nom_ok:
                st.error("Ingresa un Nombre Completo válido y una Cédula numérica (sin puntos ni letras).")
            elif not df_p_all.empty and ced_ok in set(df_p_all["cedula"].apply(_limpiar_txt).tolist()):
                match_ex = df_p_all[df_p_all["cedula"].apply(_limpiar_txt) == ced_ok].iloc[0]
                est_ex = _limpiar_txt(match_ex.get("estado"))
                if est_ex != "Activo":
                    st.warning(
                        f"⚠️ La cédula **{ced_ok}** ({match_ex['nombre_completo']}) ya existe como **{est_ex}**. "
                        "Usa el botón **🔄 Retirar / Reactivar Trabajador** para reactivarlo por reingreso sin perder su historial."
                    )
                else:
                    st.error(
                        f"⚠️ Ya existe un colaborador activo con la cédula **{ced_ok}** ({match_ex['nombre_completo']} — {match_ex.get('ciudad', '')})."
                    )
            else:
                cc_sel, _ = ops_lugar[lugar_sel]
                pin_ok = ("".join(ch for ch in _limpiar_txt(pin_in) if ch.isdigit()) or ced_ok[-4:]).zfill(4)
                cel_ok = "".join(ch for ch in _limpiar_txt(cel_in) if ch.isdigit())
                pla_ok = "".join(ch for ch in _limpiar_txt(pla_in).upper() if ch.isalnum())

                fila_p = {
                    "cedula": ced_ok,
                    "pin": pin_ok,
                    "nombre_completo": nom_ok,
                    "celular": cel_ok or None,
                    "placa": pla_ok or None,
                    "vehiculo": veh_in,
                    "vinculacion": vinc_in,
                    "ciudad": ciu_in,
                    "cenco_base": cc_sel or None,
                    "estado": "Activo",
                    "fecha_ingreso": hoy_co().strftime("%Y-%m-%d"),
                }
                if st.session_state.get("col_descanso_pers_ok", False) and desc_nt != "Sin definir / Rotativo":
                    fila_p["dia_descanso"] = desc_nt
                if rol_nt == "admin_sergem" and st.session_state.get("col_jefe_pers_ok", False) and jef_nt != "(Según ciudad)":
                    fila_p["jefe_zona"] = jef_nt
                ok, err = insertar_sb("personal", fila_p)
                if ok:
                    log_traza(
                        modulo="Personal",
                        accion="CREAR_PERSONAL",
                        tabla_afectada="personal",
                        registro_id=ced_ok,
                        ciudad=ciu_in,
                        descripcion=f"Creó colaborador {nom_ok} ({ced_ok}) en {ciu_in} | Vehículo: {veh_in} | CENCO: {cc_sel or 'Supernumerario'}",
                        detalle_nuevo={k: v for k, v in fila_p.items() if k != "pin"},
                    )
                    cargar_todo(False)
                    st.session_state["flash_msg"] = (
                        "success",
                        f"✅ Trabajador **{nom_ok}** creado en **{ciu_in}** (PIN: `{pin_ok}`). Ya aparece listo en la matriz para programarle turno.",
                    )
                    st.rerun()
                else:
                    st.error(f"Error al crear trabajador: {err}")


@st.dialog("🔄 Retirar / Inactivar o Reactivar Trabajador", width="medium")
def dialogo_gestion_estado_trabajador():
    st.caption(
        "Retira un colaborador conservando intactos sus históricos, o reactívalo si regresa a trabajar a SERGEM."
    )
    df_p_all = st.session_state.get("df_personal", pd.DataFrame())
    df_p_zona = filtrar_df_por_alcance_usuario(df_p_all, col_ciudad="ciudad", col_cenco=None)
    df_c_zona = filtrar_df_por_alcance_usuario(st.session_state.get("df_cencos", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    df_m_all = st.session_state.get("df_malla", pd.DataFrame())

    if df_p_all.empty:
        st.info("No hay personal cargado en la base maestra.")
        return

    cols_pers_db = set(df_p_all.columns.tolist())

    modo_est = st.radio(
        "Selecciona la operación:",
        ["🚪 Retirar / Inactivar Trabajador", "✅ Reactivar Trabajador (Reingreso)"],
        horizontal=True,
        key="rad_gest_estado_trab",
    )

    if modo_est.startswith("🚪"):
        activos = df_p_zona[df_p_zona["estado"] == "Activo"].sort_values(by="nombre_completo") if not df_p_zona.empty else pd.DataFrame()
        if activos.empty:
            st.info("No hay colaboradores activos disponibles en tu regional para retirar.")
            return

        ops_act = {
            f"{r['nombre_completo']} ({_limpiar_txt(r['cedula'])} — {r.get('ciudad', '')})": r
            for _, r in activos.iterrows()
        }
        sel_ret_lbl = st.selectbox("👷 Colaborador activo a retirar / inactivar:", list(ops_act.keys()), key="sel_trab_ret")
        r_ret = ops_act[sel_ret_lbl]
        ced_ret = _limpiar_txt(r_ret["cedula"])
        nom_ret = _limpiar_txt(r_ret["nombre_completo"])

        c1, c2 = st.columns(2)
        nuevo_estado = c1.selectbox("Estado final:", ESTADOS_RETIRO, key="sel_est_ret")
        fecha_corte = c2.date_input(
            "Último día laborado (Fecha de corte):",
            value=hoy_co(),
            help="En la Matriz de Turnos seguirá visible si el periodo consultado inicia igual o antes de esta fecha; desde el día siguiente dejará de aparecer.",
            key="dt_corte_ret",
        )
        limpiar_malla_futura = st.checkbox(
            "🧹 Eliminar turnos posteriores al último día laborado (protege ese día, históricos y cortes congelados)",
            value=True,
            key="chk_limpiar_malla_ret",
        )

        dia_sig = (fecha_corte + timedelta(days=1)).strftime("%Y-%m-%d")
        st.info(
            f"🔒 Al confirmar, **{nom_ret}** (`{ced_ret}`) pasará a estado **{nuevo_estado}** con último día laborado el "
            f"**{fecha_corte.strftime('%Y-%m-%d')}**. Seguirá visible en la Matriz al consultar fechas ≤ **{fecha_corte.strftime('%Y-%m-%d')}**, "
            f"dejará de aparecer desde el **{dia_sig}**, y sus marcaciones y liquidaciones quedan protegidas."
        )

        if st.button("🔒 Confirmar Retiro / Inactivación", type="primary", use_container_width=True, key="btn_conf_ret_trab"):
            campos_upd = {"estado": nuevo_estado}
            if "fecha_retiro" in cols_pers_db:
                campos_upd["fecha_retiro"] = fecha_corte.strftime("%Y-%m-%d")
            elif "fecha_corte" in cols_pers_db:
                campos_upd["fecha_corte"] = fecha_corte.strftime("%Y-%m-%d")

            ok, err = actualizar_personal_sb(ced_ret, campos_upd)
            if ok:
                msg_extra = ""
                fechas_del = []
                if limpiar_malla_futura and not df_m_all.empty:
                    f_cut_str = fecha_corte.strftime("%Y-%m-%d")
                    df_mf = df_m_all[
                        (df_m_all["cedula"].astype(str).str.strip() == ced_ret)
                        & (df_m_all["fecha"].astype(str).str[:10] > f_cut_str)
                    ]
                    fechas_del = sorted({
                        str(fs)[:10]
                        for fs in df_mf["fecha"].tolist()
                        if not es_fecha_congelada(str(fs)[:10])
                    })
                    if fechas_del:
                        ok_d, _ = eliminar_malla_rango_sb(ced_ret, fechas_del, bloque=None)
                        if ok_d:
                            msg_extra = f" Se limpiaron {len(fechas_del)} día(s) futuro(s) de la malla."

                log_traza(
                    modulo="Personal",
                    accion="RETIRAR_PERSONAL",
                    tabla_afectada="personal",
                    registro_id=ced_ret,
                    ciudad=_limpiar_txt(r_ret.get("ciudad")).upper(),
                    descripcion=f"Marcó a {nom_ret} ({ced_ret}) como {nuevo_estado} con corte al {fecha_corte.strftime('%Y-%m-%d')}.{msg_extra}",
                    detalle_anterior={"estado": _limpiar_txt(r_ret.get("estado"))},
                    detalle_nuevo={**campos_upd, "dias_malla_limpiados": len(fechas_del)},
                )
                cargar_todo(False)
                st.session_state["flash_msg"] = (
                    "warning",
                    f"🔒 **{nom_ret}** marcado como **{nuevo_estado}** con corte al **{fecha_corte.strftime('%Y-%m-%d')}**.{msg_extra}",
                )
                st.rerun()
            else:
                st.error(f"Error al actualizar estado: {err}")

    else:
        inactivos = df_p_all[df_p_all["estado"] != "Activo"].sort_values(by="nombre_completo")
        if inactivos.empty:
            st.info("No hay colaboradores retirados o inactivos para reactivar en este momento.")
            return

        ops_inact = {
            f"{r['nombre_completo']} ({_limpiar_txt(r['cedula'])} — {r.get('ciudad', '')} | {r.get('estado', '')})": r
            for _, r in inactivos.iterrows()
        }
        sel_re_lbl = st.selectbox("👷 Selecciona el colaborador a reactivar:", list(ops_inact.keys()), key="sel_trab_reing")
        r_re = ops_inact[sel_re_lbl]
        ced_re = _limpiar_txt(r_re["cedula"])
        nom_re = _limpiar_txt(r_re["nombre_completo"])

        ciudades_disp = obtener_ciudades_formulario()
        ciu_prev = _limpiar_txt(r_re.get("ciudad")).upper()
        idx_ciu = ciudades_disp.index(ciu_prev) if ciu_prev in ciudades_disp else 0

        veh_prev = _limpiar_txt(r_re.get("vehiculo"))
        idx_veh = VEHICULOS_CATALOGO.index(veh_prev) if veh_prev in VEHICULOS_CATALOGO else 0

        vinc_opts = ["Fijo / Planta", "Prestación de Servicios"]
        vinc_prev = _limpiar_txt(r_re.get("vinculacion"))
        idx_vinc = vinc_opts.index(vinc_prev) if vinc_prev in vinc_opts else 0

        ops_lugar = {"(Sin CENCO base fijo / Supernumerario)": ""}
        if not df_c_zona.empty:
            for _, rc in df_c_zona.sort_values(by=["ciudad", "empresa_cliente", "punto_venta"]).iterrows():
                cc_val = _limpiar_txt(rc["cenco"])
                ops_lugar[f"{cc_val} | {rc['empresa_cliente']} - {rc['punto_venta']} ({rc['ciudad']})"] = cc_val

        cc_prev = _limpiar_txt(r_re.get("cenco_base"))
        lugar_lbls = list(ops_lugar.keys())
        idx_lug = 0
        if cc_prev:
            for i, lbl in enumerate(lugar_lbls):
                if ops_lugar[lbl] == cc_prev:
                    idx_lug = i
                    break

        with st.form("f_modal_reactivar_trabajador"):
            r1, r2 = st.columns(2)
            ciu_re = r1.selectbox("Ciudad / Regional de reingreso *:", ciudades_disp, index=idx_ciu)
            veh_re = r2.selectbox("Vehículo *:", VEHICULOS_CATALOGO, index=idx_veh)

            lugar_re = st.selectbox("📍 Lugar donde va a trabajar (Cliente / CENCO):", lugar_lbls, index=idx_lug)

            r3, r4, r5 = st.columns(3)
            cel_re = r3.text_input("Celular:", value=_limpiar_txt(r_re.get("celular")))
            pla_re = r4.text_input("Placa:", value=_limpiar_txt(r_re.get("placa")))
            vinc_re = r5.selectbox("Vinculación:", vinc_opts, index=idx_vinc)

            desc_opts_re = ["Sin definir / Rotativo"] + DIAS_ES
            desc_prev_re = _limpiar_txt(r_re.get("dia_descanso"))
            idx_desc_re = desc_opts_re.index(desc_prev_re) if desc_prev_re in desc_opts_re else 0
            r6, r7, r8 = st.columns(3)
            f_reingreso = r6.date_input("Fecha de reingreso:", value=hoy_co())
            desc_re = r7.selectbox("Día descanso pactado:", desc_opts_re, index=idx_desc_re)
            pin_re = r8.text_input("PIN de acceso:", value=_limpiar_txt(r_re.get("pin")) or ced_re[-4:].zfill(4), max_chars=6)

            if st.form_submit_button("✅ Confirmar Reactivación (Reingreso)", type="primary", use_container_width=True):
                pin_ok = ("".join(ch for ch in _limpiar_txt(pin_re) if ch.isdigit()) or ced_re[-4:]).zfill(4)
                cel_ok = "".join(ch for ch in _limpiar_txt(cel_re) if ch.isdigit())
                pla_ok = "".join(ch for ch in _limpiar_txt(pla_re).upper() if ch.isalnum())

                campos_re = {
                    "estado": "Activo",
                    "ciudad": ciu_re,
                    "vehiculo": veh_re,
                    "vinculacion": vinc_re,
                    "cenco_base": ops_lugar[lugar_re] or None,
                    "celular": cel_ok or None,
                    "placa": pla_ok or None,
                    "pin": pin_ok,
                }
                if "fecha_ingreso" in cols_pers_db:
                    campos_re["fecha_ingreso"] = f_reingreso.strftime("%Y-%m-%d")
                if "fecha_retiro" in cols_pers_db:
                    campos_re["fecha_retiro"] = None
                if "fecha_corte" in cols_pers_db:
                    campos_re["fecha_corte"] = None
                if "dia_descanso" in cols_pers_db:
                    campos_re["dia_descanso"] = None if desc_re == "Sin definir / Rotativo" else desc_re

                ok, err = actualizar_personal_sb(ced_re, campos_re)
                if ok:
                    log_traza(
                        modulo="Personal",
                        accion="REACTIVAR_PERSONAL",
                        tabla_afectada="personal",
                        registro_id=ced_re,
                        ciudad=ciu_re,
                        descripcion=f"Reactivó por reingreso a {nom_re} ({ced_re}) en {ciu_re} | Vehículo: {veh_re}",
                        detalle_anterior={
                            "estado": _limpiar_txt(r_re.get("estado")),
                            "ciudad": _limpiar_txt(r_re.get("ciudad")),
                            "cenco_base": _limpiar_txt(r_re.get("cenco_base")),
                        },
                        detalle_nuevo={k: v for k, v in campos_re.items() if k != "pin"},
                    )
                    cargar_todo(False)
                    st.session_state["flash_msg"] = (
                        "success",
                        f"✅ **{nom_re}** reactivado exitosamente en **{ciu_re}** (PIN: `{pin_ok}`). Ya puede volver a programarse en la matriz.",
                    )
                    st.rerun()
                else:
                    st.error(f"Error al reactivar colaborador: {err}")


@st.dialog("🏢 Registrar Nuevo Cliente / Punto de Venta (CENCO)", width="medium")
def dialogo_nuevo_cliente():
    st.caption("Crea un nuevo cliente o punto de venta (CENCO) en tu regional para asignarlo en la malla de turnos.")
    ciudades_disp = obtener_ciudades_formulario()
    df_c_all = st.session_state.get("df_cencos", pd.DataFrame())
    rol_act = _limpiar_txt(st.session_state.auth.get("rol")).lower()

    with st.form("f_modal_nuevo_cliente"):
        emp_in = st.text_input("Nombre Completo del Cliente / Empresa *:", placeholder="Ej. Almacenes Éxito, Constructora Bolívar, BIOS...")
        c1, c2 = st.columns([1, 1.5])
        cc_in = c1.text_input("Código CENCO *:", placeholder="Ej. 4305 o BOL-MED")
        pv_in = c2.text_input("Punto de Venta / Sede / Obra *:", placeholder="Ej. Éxito Chapinero o Edificio Norte")

        c3, c4 = st.columns(2)
        ciu_in = c3.selectbox("Ciudad / Municipio *:", ciudades_disp)
        veh_in = c4.selectbox("Vehículo principal *:", VEHICULOS_CATALOGO)

        if rol_act != "admin_sergem":
            st.caption("ℹ️ Las tarifas comerciales del nuevo CENCO quedarán en `$0` para que Dirección Administrativa las configure luego en su módulo.")

        if st.form_submit_button("💾 Guardar Cliente / CENCO", type="primary", use_container_width=True):
            emp_ok = " ".join(_limpiar_txt(emp_in).split())
            cc_ok = _limpiar_txt(cc_in).upper()
            pv_ok = " ".join(_limpiar_txt(pv_in).split()).upper()
            if not emp_ok or not cc_ok or not pv_ok:
                st.error("Completa Nombre del Cliente, Código CENCO y Punto de Venta / Sede.")
            elif not df_c_all.empty and cc_ok in set(df_c_all["cenco"].apply(lambda x: _limpiar_txt(x).upper()).tolist()):
                st.error(f"⚠️ El código CENCO **{cc_ok}** ya existe en la base maestra. Verifica el código o consulta con Administración.")
            else:
                fila_c = {
                    "empresa_cliente": emp_ok,
                    "cenco": cc_ok,
                    "punto_venta": pv_ok,
                    "ciudad": ciu_in,
                    "vehiculo": veh_in,
                    "tarifa_dia": 0.0,
                    "valor_hora_extra": 0.0,
                    "tarifa_fija_dom_fest": 0.0,
                    "valor_hora_recargo_df": 0.0,
                    "valor_hora_base": 0.0,
                    "estado": "Activo",
                }
                ok, err = insertar_sb("cencos_tarifas", fila_c)
                if ok:
                    log_traza(
                        modulo="Clientes y Tarifas",
                        accion="CREAR_CENCO",
                        tabla_afectada="cencos_tarifas",
                        registro_id=cc_ok,
                        ciudad=ciu_in,
                        descripcion=f"Creó cliente/CENCO {cc_ok} — {emp_ok} / {pv_ok} ({ciu_in})",
                        detalle_nuevo=fila_c,
                    )
                    cargar_todo(False)
                    st.session_state["flash_msg"] = (
                        "success",
                        f"✅ Cliente **{emp_ok}** — **{pv_ok}** (CENCO `{cc_ok}`, {ciu_in}) creado y habilitado para programación.",
                    )
                    st.rerun()
                else:
                    st.error(f"Error al crear cliente/CENCO: {err}")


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
                    ced_c, pin_c = _limpiar_txt(ced_in.replace(".", "")), _limpiar_txt(pin_in)
                    df_p = st.session_state.get("df_personal", pd.DataFrame())
                    m = (
                        df_p[(df_p["cedula"].astype(str).str.strip() == ced_c) & (df_p["pin"].astype(str).str.strip() == pin_c)]
                        if not df_p.empty else pd.DataFrame()
                    )
                    if m.empty:
                        st.error("Cédula o PIN incorrectos.")
                    elif str(m.iloc[0].get("estado", "Activo")) != "Activo":
                        st.warning("El colaborador figura como Liquidado / Inactivo y no puede registrar turnos.")
                    else:
                        r = m.iloc[0]
                        st.session_state.auth = {
                            "autenticado": True, "rol": "mensajero", "nombre": r["nombre_completo"],
                            "cedula": _limpiar_txt(r["cedula"]), "usuario": None,
                            "ciudad": r.get("ciudad", ""), "cenco": r.get("cenco_base", ""),
                        }
                        guardar_sesion_url(st.session_state.auth)
                        log_traza(
                            modulo="Sesión",
                            accion="LOGIN",
                            tabla_afectada="sesion",
                            registro_id=st.session_state.auth["cedula"],
                            ciudad=st.session_state.auth["ciudad"],
                            descripcion=f"Inicio de sesión (mensajero) — {st.session_state.auth['nombre']}",
                        )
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
                        log_traza(
                            modulo="Sesión",
                            accion="LOGIN",
                            tabla_afectada="sesion",
                            registro_id=st.session_state.auth["usuario"],
                            ciudad=st.session_state.auth["ciudad"],
                            descripcion=f"Inicio de sesión ({st.session_state.auth['rol']}) — {st.session_state.auth['nombre']}",
                        )
                        st.rerun()


# ==============================================================================
# 7. VISTA MENSAJERO: MARCACIÓN (CON ANTI-DUPLICADOS) + MI PROGRAMACIÓN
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
        else:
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

                    df_reg_chk = st.session_state.get("df_registros", pd.DataFrame())
                    ya_marcado = False
                    if not df_reg_chk.empty:
                        m_dup = df_reg_chk[
                            (df_reg_chk["cedula"].astype(str).str.strip() == ced)
                            & (df_reg_chk["fecha"].astype(str).str[:10] == f_str)
                            & (df_reg_chk["cenco"].astype(str).str.strip() == _limpiar_txt(b_sel["cenco"]))
                            & (df_reg_chk["validacion"].astype(str) != "Rechazado")
                        ]
                        ya_marcado = not m_dup.empty

                    if ya_marcado:
                        st.warning(f"🔒 Ya registraste una marcación activa para el **{f_str}** en **{b_sel['punto_venta']}**.")
                    else:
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
                            if calc["horas_netas"] <= 0:
                                st.error("Verifica las horas: el total de horas netas debe ser mayor a 0.")
                            else:
                                df_pers = st.session_state.get("df_personal", pd.DataFrame())
                                mp = df_pers[df_pers["cedula"].astype(str).str.strip() == ced] if not df_pers.empty else pd.DataFrame()
                                veh = _limpiar_txt(mp.iloc[0].get("vehiculo")) if not mp.empty else "Moto"
                                id_reg = generar_siguiente_id_reg(df_reg_chk)

                                pref = "[MEDIA JORNADA AM] " if es_mj_am else ("[MEDIA JORNADA PM] " if es_mj_pm else "")
                                fila = {
                                    "id_reg": id_reg, "fecha": f_str, "dia": fecha_op.day,
                                    "dia_semana": calc["dia_semana"], "tipo_dia": calc["tipo_dia"],
                                    "empresa_cliente": _limpiar_txt(b_sel["empresa_cliente"]), "cenco": _limpiar_txt(b_sel["cenco"]),
                                    "punto_venta": _limpiar_txt(b_sel["punto_venta"]), "ciudad": _limpiar_txt(b_sel["ciudad"]),
                                    "cedula": ced, "mensajero": auth["nombre"], "vehiculo": veh or "Moto",
                                    "ingreso": h_ing.strftime("%H:%M:%S"),
                                    "salida_almuerzo": "00:00:00" if turno_der else h_sa.strftime("%H:%M:%S"),
                                    "regreso_almuerzo": "00:00:00" if turno_der else h_ra.strftime("%H:%M:%S"),
                                    "salida_turno": h_sal.strftime("%H:%M:%S"),
                                    "horas_netas": calc["horas_netas"], "horas_extras": calc["horas_extras"],
                                    "horas_dom_fest": calc["horas_dom_fest"], "horas_nocturnas": calc["horas_nocturnas"],
                                    "es_cambio_malla": False, "validacion": "Pendiente Aprobación",
                                    "observacion_soporte": (pref + (_limpiar_txt(obs) or "Sin novedad")).strip(),
                                }
                                ok, err = insertar_sb("registros_diarios", fila)
                                if ok:
                                    log_traza(
                                        modulo="Marcaciones",
                                        accion="CREAR_MARCACION",
                                        tabla_afectada="registros_diarios",
                                        registro_id=id_reg,
                                        ciudad=_limpiar_txt(b_sel["ciudad"]),
                                        descripcion=f"Mensajero registró marcación {id_reg} el {f_str} en {b_sel['punto_venta']} ({calc['horas_netas']:.2f}h netas)",
                                        detalle_nuevo=fila,
                                    )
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
        if "mp_ini" not in st.session_state:
            st.session_state["mp_ini"] = lunes_sem
        m_ini = cf1.date_input("Desde:", key="mp_ini")
        if "mp_fin" not in st.session_state or st.session_state["mp_fin"] < m_ini:
            st.session_state["mp_fin"] = m_ini + timedelta(days=13)
        m_fin = cf2.date_input("Hasta:", min_value=m_ini, key="mp_fin")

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
                    _calcular_horas_prog(r["fecha"], r.get("hora_prog_inicio"), r.get("hora_prog_fin"), r.get("tipo_novedad"), r.get("observacion_malla", ""))["hrs"]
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
    personas_lista: list[tuple[str, str, str]],
    fechas_rango: list[str],
    alto_expandido: bool,
    url_base_params: dict,
    meta_pers: dict[str, dict] | None = None,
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
        '<span class="leg-item"><span class="leg-dot" style="background:#F1F5F9;border:1px dashed #CBD5E1;"></span>Retirado (post-corte)</span>'
        '<span style="margin-left:auto;color:#0F2942;font-weight:700;font-size:0.76rem;">🖱️ Haz clic en cualquier casilla (o en +) para programar por rango de fechas</span>'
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

    mapa_turnos = {}
    if not df_rango.empty:
        for _, rm in df_rango.sort_values(by="bloque").iterrows():
            k = (_limpiar_txt(rm["cedula"]), str(rm["fecha"])[:10])
            mapa_turnos.setdefault(k, []).append(rm)

    cobertura_dia = {fs: 0 for fs in fechas_rango}
    rows_html = []
    umbral_hrs_alerta = round(len(fechas_rango) / 7.0 * 48.0, 1)

    for idx_row, (ciu, nom, ced) in enumerate(personas_lista):
        cls_zebra = "r-odd" if idx_row % 2 == 0 else "r-even"
        tot_hrs = tot_ext = tot_noc = tot_df = 0.0
        cnt_desc = cnt_turnos = 0
        m_p = meta_pers.get(ced) if meta_pers else None
        es_ret = bool(m_p and m_p["estado"] != "Activo")
        fc_ret = m_p["fecha_corte"] if m_p else ""

        day_tds = []
        for fs in fechas_rango:
            q_link = dict(url_base_params)
            q_link["ed_c"] = str(ced)
            q_link["ed_f"] = fs
            href = "?" + urlencode(q_link)

            registros_celda = mapa_turnos.get((ced, fs))
            if registros_celda:
                r = registros_celda[0]
                nov = _limpiar_txt(r.get("tipo_novedad")).upper()
                hi = _limpiar_txt(r.get("hora_prog_inicio"))[:5]
                hf = _limpiar_txt(r.get("hora_prog_fin"))[:5]
                pv = _limpiar_txt(r.get("punto_venta"))
                obs_m = _limpiar_txt(r.get("observacion_malla"))
                extra_b = f" (+{len(registros_celda)-1} blq)" if len(registros_celda) > 1 else ""
                aviso_ret_t = f" [Retirado — corte {fc_ret}]" if (es_ret and fc_ret and fs > fc_ret) else ""
                tooltip = html.escape(f"Clic para {'ver' if es_ret else 'editar'} | {nom} | {fs} | {nov} | {pv} | {hi}-{hf}{extra_b}{aviso_ret_t} | {obs_m}")
                cls_pill = _clase_color_turno(nov, hi)

                if nov in ("TURNO", "APOYO"):
                    cobertura_dia[fs] += 1
                    cnt_turnos += 1
                    etq = f"{hi}-{hf}" if (hi and hf) else nov
                    pv_corto = html.escape((pv[:12] + extra_b) if pv else extra_b.strip())
                    sub_html = f'<span class="pill-sub">{pv_corto}</span>' if pv_corto else ""
                    inner = f'<span class="pill {cls_pill}">{html.escape(etq)}{sub_html}</span>'
                    for rb in registros_celda:
                        c_h = _calcular_horas_prog(fs, rb.get("hora_prog_inicio"), rb.get("hora_prog_fin"), rb.get("tipo_novedad"), rb.get("observacion_malla", ""))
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
            elif es_ret and fc_ret and fs > fc_ret:
                tip_ret = html.escape(f"Retirado (último día laborado: {fc_ret}). Para volver a programarlo, reactívalo en Retirar / Reactivar Trabajador.")
                day_tds.append(f'<td class="day-cell" title="{tip_ret}"><span class="pill p-ret">RET</span></td>')
            else:
                tip_e = html.escape(
                    f"Colaborador retirado ({fc_ret or 'sin fecha de corte'}). Clic para ver detalle."
                    if es_ret else f"Clic para asignar turno o novedad a {nom} el {fs}"
                )
                day_tds.append(f'<td class="day-cell"><a class="cell-link" href="{href}" target="_self" title="{tip_e}"><span class="cell-empty-hint">+</span></a></td>')

        cls_desc = " desc-alert" if (cnt_turnos >= 6 and cnt_desc == 0) else " desc-ok"
        cls_hrs = " hrs-over" if tot_hrs > umbral_hrs_alerta else ""
        badge_nom = ""
        tip_nom = str(nom)
        if es_ret:
            corte_corto = f"{fc_ret[8:10]}/{fc_ret[5:7]}" if fc_ret else ""
            badge_nom = f'<span class="ret-badge">RET {corte_corto}</span>' if corte_corto else '<span class="ret-badge">RET</span>'
            tip_nom = f"{nom} | {m_p['estado']}" + (f" (último día laborado: {fc_ret})" if fc_ret else "")
        rows_html.append(
            f'<tr class="{cls_zebra}">'
            f'<td class="st-l1" title="{html.escape(tip_nom)}">{html.escape(str(nom))}{badge_nom}</td>'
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
        f'<td class="st-l1">COBERTURA ACTIVA ({len(personas_lista)} pers.)</td>'
        '<td class="st-l2">—</td>'
        '<td class="st-l3">En turno / día</td>'
        + tfoot_days
        + '<td class="st-r1">—</td><td class="st-r2">—</td><td class="st-r3">—</td><td class="st-r4">—</td><td class="st-r5">—</td>'
        '</tr></tfoot>'
    )

    nav_html = (
        '<div class="malla-nav-bar">'
        '<div class="malla-nav-group">'
        '<button type="button" class="malla-nav-btn malla-btn-start" title="Ir al inicio de la matriz">⏮ Inicio</button>'
        '<button type="button" class="malla-nav-btn malla-btn-left" title="Desplazar a la izquierda (Tecla ←)">◀ Izquierda</button>'
        '<button type="button" class="malla-nav-btn malla-btn-right" title="Desplazar a la derecha (Tecla →)">Derecha ▶</button>'
        '<button type="button" class="malla-nav-btn malla-btn-end" title="Ir al final de la matriz">Fin ⏭</button>'
        '</div>'
        '<span class="malla-nav-hint">⌨️ Usa las flechas <b>← → ↑ ↓</b> del teclado, estos botones o la barra superior para desplazarte</span>'
        '</div>'
        '<div class="malla-top-scroll"><div class="malla-top-scroll-inner"></div></div>'
    )
    cls_box = "malla-scroll-box malla-tall" if alto_expandido else "malla-scroll-box"
    st.markdown(
        legend_html
        + nav_html
        + f'<div class="{cls_box}" tabindex="0"><table class="malla-tbl">{thead}<tbody>{"".join(rows_html)}</tbody>{tfoot}</table></div>',
        unsafe_allow_html=True,
    )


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
    nav_sem_html = (
        '<div class="malla-nav-bar">'
        '<div class="malla-nav-group">'
        '<button type="button" class="malla-nav-btn malla-btn-start" title="Ir al inicio">⏮ Inicio</button>'
        '<button type="button" class="malla-nav-btn malla-btn-left" title="Desplazar a la izquierda (Tecla ←)">◀ Izquierda</button>'
        '<button type="button" class="malla-nav-btn malla-btn-right" title="Desplazar a la derecha (Tecla →)">Derecha ▶</button>'
        '<button type="button" class="malla-nav-btn malla-btn-end" title="Ir al final">Fin ⏭</button>'
        '</div>'
        '<span class="malla-nav-hint">⌨️ Navega con flechas <b>← → ↑ ↓</b> o con la barra superior</span>'
        '</div>'
        '<div class="malla-top-scroll"><div class="malla-top-scroll-inner"></div></div>'
    )
    st.markdown(
        nav_sem_html
        + f'<div class="malla-scroll-box" tabindex="0" style="min-height:320px;"><table class="malla-tbl">{thead}<tbody>{"".join(body)}</tbody></table></div>',
        unsafe_allow_html=True,
    )


def _inyectar_js_navegacion_matriz():
    """Habilita navegación fluida con flechas del teclado, botones superiores y barra superior sincronizada."""
    components.html(
        """
        <script>
        (function() {
          try {
            const pWin = window.parent;
            const pDoc = pWin.document;

            function getActiveBox() {
              const boxes = pDoc.querySelectorAll('.malla-scroll-box');
              for (const b of boxes) {
                const r = b.getBoundingClientRect();
                if (b.offsetParent !== null && r.width > 0 && r.height > 0) {
                  return b;
                }
              }
              return boxes.length ? boxes[0] : null;
            }

            function findTargetBox(el) {
              if (el) {
                const bar = el.closest('.malla-nav-bar');
                if (bar) {
                  let sib = bar.nextElementSibling;
                  while (sib) {
                    if (sib.classList && sib.classList.contains('malla-scroll-box')) return sib;
                    sib = sib.nextElementSibling;
                  }
                }
              }
              return getActiveBox();
            }

            function syncTopScrollbars() {
              const mirrors = pDoc.querySelectorAll('.malla-top-scroll');
              mirrors.forEach(function(m) {
                const box = m.nextElementSibling;
                if (!box || !box.classList || !box.classList.contains('malla-scroll-box')) return;
                const inner = m.querySelector('.malla-top-scroll-inner');
                if (inner) {
                  inner.style.width = box.scrollWidth + 'px';
                }
                if (!m.dataset.boundSync) {
                  m.dataset.boundSync = '1';
                  let lockM = false;
                  let lockB = false;
                  m.addEventListener('scroll', function() {
                    if (lockB) return;
                    lockM = true;
                    box.scrollLeft = m.scrollLeft;
                    pWin.requestAnimationFrame(function() { lockM = false; });
                  });
                  box.addEventListener('scroll', function() {
                    if (lockM) return;
                    lockB = true;
                    m.scrollLeft = box.scrollLeft;
                    pWin.requestAnimationFrame(function() { lockB = false; });
                  });
                }
              });
            }

            if (pWin.__sergemMallaClickHandler) {
              pDoc.removeEventListener('click', pWin.__sergemMallaClickHandler);
            }
            pWin.__sergemMallaClickHandler = function(e) {
              const btn = e.target.closest('.malla-nav-btn');
              if (!btn) return;
              const box = findTargetBox(btn);
              if (!box) return;
              if (btn.classList.contains('malla-btn-left')) {
                box.scrollBy({ left: -320, behavior: 'smooth' });
              } else if (btn.classList.contains('malla-btn-right')) {
                box.scrollBy({ left: 320, behavior: 'smooth' });
              } else if (btn.classList.contains('malla-btn-start')) {
                box.scrollTo({ left: 0, behavior: 'smooth' });
              } else if (btn.classList.contains('malla-btn-end')) {
                box.scrollTo({ left: box.scrollWidth, behavior: 'smooth' });
              }
              box.focus({ preventScroll: true });
            };
            pDoc.addEventListener('click', pWin.__sergemMallaClickHandler);

            if (pWin.__sergemMallaKeyHandler) {
              pDoc.removeEventListener('keydown', pWin.__sergemMallaKeyHandler);
            }
            pWin.__sergemMallaKeyHandler = function(e) {
              if (!['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) return;
              if (pDoc.querySelector('[role="dialog"]')) return;
              const active = pDoc.activeElement;
              if (active) {
                const tag = (active.tagName || '').toUpperCase();
                if (['INPUT', 'TEXTAREA', 'SELECT'].includes(tag) || active.isContentEditable) return;
                const role = active.getAttribute ? (active.getAttribute('role') || '') : '';
                if (['combobox', 'textbox', 'listbox', 'spinbutton', 'slider'].includes(role)) return;
                if (active.closest && active.closest('[data-testid="stDataFrame"], [data-baseweb="select"], [data-baseweb="popover"], [data-baseweb="menu"]')) return;
              }
              const box = getActiveBox();
              if (!box) return;
              if (e.key === 'ArrowRight') {
                e.preventDefault();
                box.scrollBy({ left: 240, behavior: 'smooth' });
              } else if (e.key === 'ArrowLeft') {
                e.preventDefault();
                box.scrollBy({ left: -240, behavior: 'smooth' });
              } else if (e.key === 'ArrowDown') {
                e.preventDefault();
                box.scrollBy({ top: 120, behavior: 'smooth' });
              } else if (e.key === 'ArrowUp') {
                e.preventDefault();
                box.scrollBy({ top: -120, behavior: 'smooth' });
              }
            };
            pDoc.addEventListener('keydown', pWin.__sergemMallaKeyHandler);

            syncTopScrollbars();
            setTimeout(syncTopScrollbars, 250);
            setTimeout(syncTopScrollbars, 800);
          } catch (err) {
            // Respaldo nativo mediante tabindex="0"
          }
        })();
        </script>
        """,
        height=0,
    )


def render_tab_malla():
    mostrar_flash()
    rol_actual = _limpiar_txt(st.session_state.auth.get("rol")).lower()

    df_m = filtrar_df_por_alcance_usuario(st.session_state.get("df_malla", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    df_p = filtrar_df_por_alcance_usuario(st.session_state.get("df_personal", pd.DataFrame()), col_ciudad="ciudad", col_cenco=None)
    df_r = filtrar_df_por_alcance_usuario(st.session_state.get("df_registros", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")

    celda_pend = st.session_state.pop("celda_click_pendiente", None)
    if celda_pend:
        dialogo_editar_celda(cedula_ini=celda_pend[0], fecha_ini_str=celda_pend[1])

    if not df_m.empty:
        df_m["fecha"] = df_m["fecha"].astype(str).str[:10]

    hoy = hoy_co()
    lunes_actual = hoy - timedelta(days=hoy.weekday())

    url_fi = st.session_state.pop("url_p_fi", None)
    url_ff = st.session_state.pop("url_p_ff", None)
    url_jefe = st.session_state.pop("url_p_jefe", None)
    url_ciu = st.session_state.pop("url_p_ciu", None)
    url_cli = st.session_state.pop("url_p_cli", None)

    c_p, c_fi, c_ff, c_exp = st.columns([1.35, 1.0, 1.0, 1.05])
    atajo_opts = [
        "Personalizado (usar calendario)",
        "Semana Ant. + Actual (14 días)",
        "Mes Diciembre 2026",
        "Quincena 16-31 Dic 2026",
        "Semana 04-10 Ene 2027",
    ]
    atajo = c_p.selectbox("⚡ Atajo de periodo:", atajo_opts, index=0 if url_fi else 1, key="malla_atajo_sel")

    prev_atajo = st.session_state.get("malla_prev_atajo")
    if url_fi and url_ff:
        st.session_state["malla_fi_val"] = datetime.strptime(url_fi, "%Y-%m-%d").date()
        st.session_state["malla_ff_val"] = datetime.strptime(url_ff, "%Y-%m-%d").date()
        st.session_state["malla_prev_atajo"] = atajo
    elif prev_atajo != atajo or "malla_fi_val" not in st.session_state:
        if atajo.startswith("Semana Ant."):
            st.session_state["malla_fi_val"] = lunes_actual - timedelta(days=7)
            st.session_state["malla_ff_val"] = lunes_actual + timedelta(days=6)
        elif atajo.startswith("Mes Diciembre"):
            st.session_state["malla_fi_val"] = date(2026, 12, 1)
            st.session_state["malla_ff_val"] = date(2026, 12, 31)
        elif atajo.startswith("Quincena 16-31"):
            st.session_state["malla_fi_val"] = date(2026, 12, 16)
            st.session_state["malla_ff_val"] = date(2026, 12, 31)
        elif atajo.startswith("Semana 04-10 Ene 2027"):
            st.session_state["malla_fi_val"] = date(2027, 1, 4)
            st.session_state["malla_ff_val"] = date(2027, 1, 10)
        else:
            st.session_state.setdefault("malla_fi_val", lunes_actual - timedelta(days=7))
            st.session_state.setdefault("malla_ff_val", lunes_actual + timedelta(days=13))
        st.session_state["malla_prev_atajo"] = atajo

    f_ini = c_fi.date_input("📅 Fecha Inicio:", key="malla_fi_val")
    if "malla_ff_val" not in st.session_state or st.session_state["malla_ff_val"] < f_ini:
        st.session_state["malla_ff_val"] = f_ini + timedelta(days=6)
    f_fin = c_ff.date_input("📅 Fecha Fin:", min_value=f_ini, key="malla_ff_val")

    with c_exp:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        st.session_state.modo_compacto = st.toggle("🖥️ Expandir vista", value=st.session_state.modo_compacto)

    if rol_actual == "admin_sergem":
        cf0, cf1, cf2, cf3, cf4 = st.columns([1.1, 1.0, 0.95, 1.3, 1.05])
        jefes_opts = ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"]
        idx_j = jefes_opts.index(url_jefe) if url_jefe in jefes_opts else 0
        f_jefe = cf0.selectbox("👔 Jefe de Zona:", jefes_opts, index=idx_j, key="malla_f_jefe")
    else:
        cf1, cf2, cf3, cf4 = st.columns([1.05, 1.0, 1.45, 1.15])
        f_jefe = "Todos"

    df_m_j = filtrar_df_por_jefe_sel(df_m, f_jefe, col_ciudad="ciudad")
    df_p_j = filtrar_df_por_jefe_sel(df_p, f_jefe, col_ciudad="ciudad")

    ciudades_set = set()
    if not df_m_j.empty and "ciudad" in df_m_j.columns:
        ciudades_set.update(df_m_j["ciudad"].dropna().astype(str).tolist())
    if not df_p_j.empty and "ciudad" in df_p_j.columns:
        ciudades_set.update(df_p_j["ciudad"].dropna().astype(str).tolist())
    ciudades = sorted(c for c in ciudades_set if c.strip())

    idx_c = (ciudades.index(url_ciu) + 1) if url_ciu in ciudades else 0
    f_ciu = cf1.selectbox("📍 Ciudad:", ["Todas"] + ciudades, index=idx_c)

    clientes = sorted(df_m_j["empresa_cliente"].dropna().astype(str).unique().tolist()) if not df_m_j.empty else []
    idx_cli = (clientes.index(url_cli) + 1) if url_cli in clientes else 0
    f_cli = cf2.selectbox("🏢 Cliente:", ["Todos"] + clientes, index=idx_cli)
    f_busq = cf3.text_input("🔎 Buscar Colaborador / Cédula / Punto:").strip().lower()
    with cf4:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        mostrar_sin_prog = st.checkbox(
            "👥 Incluir sin turno",
            value=True,
            help="Incluye colaboradores activos de la zona aunque aún no tengan turnos asignados en estas fechas",
        )

    df_f = df_m_j.copy()
    if not df_f.empty:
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

    f_ini_str = f_ini.strftime("%Y-%m-%d")
    meta_pers_all = _construir_meta_personal_map(st.session_state.get("df_personal", pd.DataFrame()))
    fechas_rango = [(f_ini + timedelta(days=i)).strftime("%Y-%m-%d") for i in range((f_fin - f_ini).days + 1)]
    df_rango = df_f[df_f["fecha"].isin(fechas_rango)].copy() if not df_f.empty else pd.DataFrame()
    if not df_rango.empty and meta_pers_all:
        mask_vis = [not _oculto_por_corte_retiro(c, f_ini_str, meta_pers_all) for c in df_rango["cedula"].tolist()]
        df_rango = df_rango[mask_vis].copy()

    incluir_auto = mostrar_sin_prog or df_rango.empty
    personas_matriz = _construir_filas_base_matriz(df_rango, df_p, f_jefe, f_ciu, f_busq, incluir_sin_turno=incluir_auto, f_ini_str=f_ini_str)

    if rol_actual in ("jefe_zona", "admin_sergem"):
        render_aviso_pendientes_malla(rol_actual, f_jefe)
    if rol_actual == "admin_sergem":
        render_alerta_sin_jefe_zona(rol_actual, mostrar_ruta=True)

    ba1, ba2, ba3, ba4 = st.columns([1.2, 1.15, 1.15, 1.35])
    if ba1.button("➕ Asignar / Editar Turno", type="primary", use_container_width=True):
        dialogo_editar_celda(fecha_ini_str=f_ini.strftime("%Y-%m-%d"))
    if ba2.button("📋 Clonar Semana Anterior", use_container_width=True):
        dialogo_clonar_semana(f_ciu, f_jefe)
    if ba3.button("🔄 Permuta (Intercambiar)", use_container_width=True):
        dialogo_permuta()
    with ba4:
        if not df_rango.empty:
            etq_exp = f"{f_jefe}_{f_ciu}" if f_jefe != "Todos" else f_ciu
            xls_mat = generar_excel_matriz_colorizada(df_rango, fechas_rango, f"{etq_exp} | {f_ini} a {f_fin}")
            st.download_button(
                "📥 Exportar Matriz Color (.xlsx)",
                data=xls_mat,
                file_name=f"MATRIZ_SERGEM_{etq_exp}_{f_ini.strftime('%Y%m%d')}.xlsx",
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
        if not personas_matriz:
            st.warning("No se encontraron colaboradores con esos filtros.")
        else:
            if df_rango.empty:
                st.info(f"📅 Aún no hay turnos creados del **{f_ini}** al **{f_fin}**. Haz clic en cualquier casilla (`+`) para programar directamente o usa **📋 Clonar Semana Anterior**.")
            sid_val = f"{st.session_state.auth.get('rol')}:{st.session_state.auth.get('usuario') or st.session_state.auth.get('cedula') or ''}"
            url_params = {
                "sid": sid_val,
                "p_fi": f_ini.strftime("%Y-%m-%d"),
                "p_ff": f_fin.strftime("%Y-%m-%d"),
                "p_jefe": f_jefe,
                "p_ciu": f_ciu,
                "p_cli": f_cli,
                "p_cmp": "1" if st.session_state.modo_compacto else "0",
            }
            _render_matriz_html(df_rango, personas_matriz, fechas_rango, st.session_state.modo_compacto, url_params, meta_pers=meta_pers_all)

    with sub_sem:
        sc1, sc2 = st.columns([1, 2.5])
        min_req = sc1.number_input("Mínimo de colaboradores por sede/día:", min_value=1, max_value=20, value=1, step=1)
        sc2.caption("🔴 `0` = Sin cobertura | 🟡 `< mínimo` = Cobertura incompleta | 🟢 `>= mínimo` = Cubierto.")
        if not df_rango.empty:
            _render_semaforo_cobertura(df_rango, fechas_rango, int(min_req))
        else:
            st.info("Sin turnos programados en este rango.")

    with sub_cmp:
        st.caption("Compara automáticamente los turnos programados en `malla_programacion` contra las marcaciones reales en `registros_diarios`.")
        df_comp = construir_comparativo_prog_vs_real(df_m, df_r, f_ini.strftime("%Y-%m-%d"), f_fin.strftime("%Y-%m-%d"), f_jefe, f_ciu)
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
        cd_b1, cd_b2, cd_b3, cd_b4 = st.columns([1.15, 1.3, 1.25, 1.5])
        if cd_b1.button("👤 + Nuevo Trabajador", type="primary", use_container_width=True, key="btn_disp_new_trab"):
            dialogo_nuevo_trabajador()
        if cd_b2.button("🔄 Retirar / Reactivar", use_container_width=True, key="btn_disp_ret_reing"):
            dialogo_gestion_estado_trabajador()
        if cd_b3.button("🏢 + Nuevo Cliente / CENCO", use_container_width=True, key="btn_disp_new_cli"):
            dialogo_nuevo_cliente()
        cd_b4.caption("Gestiona ingresos, retiros, reingresos o nuevos clientes sin salir de la malla.")
        st.divider()
        c_d1, c_d2 = st.columns([1.2, 2.2])
        f_check = c_d1.date_input("🔎 Consultar personal disponible el día:", value=hoy)
        f_chk_s = f_check.strftime("%Y-%m-%d")
        if not df_p_j.empty:
            act_p = df_p_j[df_p_j["estado"] == "Activo"].copy()
            if f_ciu != "Todas":
                act_p = act_p[act_p["ciudad"] == f_ciu]
            prog_dia = set(df_m[df_m["fecha"] == f_chk_s]["cedula"].astype(str).str.strip().tolist()) if not df_m.empty else set()
            libres = act_p[~act_p["cedula"].astype(str).str.strip().isin(prog_dia)].copy()
            libres["Jefe de Zona"] = _serie_jefe_df(libres, col_ciudad="ciudad", usar_col_override=True)
            c_d2.info(f"🟢 Hay **{len(libres)} colaborador(es) activos sin programación** el **{f_chk_s}** (filtro: {f_jefe} / {f_ciu}).")
            st.dataframe(libres[["Jefe de Zona", "cedula", "nombre_completo", "ciudad", "celular", "placa", "vehiculo", "cenco_base"]], use_container_width=True, hide_index=True)

        if not df_rango.empty:
            st.markdown("**Resumen por Jefe de Zona, Cliente y Ciudad (en el rango seleccionado)**")
            df_res_tmp = df_rango.copy()
            df_res_tmp["jefe_zona"] = _serie_jefe_df(df_res_tmp, col_ciudad="ciudad", usar_col_override=False)
            res_cc = (
                df_res_tmp.groupby(["jefe_zona", "empresa_cliente", "ciudad"], as_index=False)
                .agg(
                    colaboradores=("cedula", "nunique"),
                    turnos=("tipo_novedad", lambda s: int(s.isin(["TURNO", "APOYO"]).sum())),
                    descansos=("tipo_novedad", lambda s: int((s == "DESCANSO").sum())),
                    vacaciones=("tipo_novedad", lambda s: int((s == "VACACIONES").sum())),
                    incapacidades=("tipo_novedad", lambda s: int((s == "INCAPACIDAD").sum())),
                )
            )
            st.dataframe(res_cc, use_container_width=True, hide_index=True)

    _inyectar_js_navegacion_matriz()


# ==============================================================================
# 9. PREFACTURA Y GLOSAS (ADMIN Y AUDITOR CLIENTE) + CONGELAMIENTO DE CORTES
# ==============================================================================
def render_kpis_gerenciales(df_pref: pd.DataFrame, df_pers_alcance: pd.DataFrame | None = None):
    tot_p = int(df_pref["Valor Liquidado ($)"].sum()) if not df_pref.empty else 0
    tot_a = int(df_pref[df_pref["Estado Auditoría"] == "Autorizado"]["Valor Liquidado ($)"].sum()) if not df_pref.empty else 0
    tot_rev = tot_p - tot_a
    pct = (tot_a / tot_p * 100) if tot_p > 0 else 0.0
    df_p = df_pers_alcance if df_pers_alcance is not None else st.session_state.get("df_personal", pd.DataFrame())
    activos = int((df_p["estado"] == "Activo").sum()) if not df_p.empty else 0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("💰 Total Prefactura", f"${tot_p:,.0f}")
    k2.metric("✅ Autorizado Facturar", f"${tot_a:,.0f}", f"{pct:.1f}% aprobado")
    k3.metric("🔍 En Revisión / Glosas", f"${tot_rev:,.0f}")
    k4.metric("👥 Personal Activo", f"{activos} colaboradores", "Base en línea")


def render_tab_prefactura(modo_auditor: bool = False):
    mostrar_flash()
    df_r = filtrar_df_por_alcance_usuario(st.session_state.get("df_registros", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    df_c = st.session_state.get("df_cencos", pd.DataFrame()).copy()
    df_g = st.session_state.get("df_glosas", pd.DataFrame()).copy()

    df_pref = construir_prefactura_desde_aprobados(df_r, df_c, df_g)
    if df_pref.empty:
        st.info("Aún no hay marcaciones en estado **Aprobado** para generar la prefactura.")
        return

    quincenas_disp = sorted(df_pref["Quincena"].unique().tolist(), reverse=True)
    if not modo_auditor:
        c0, c1, c2, c3, c4 = st.columns([1.05, 1.0, 1.0, 1.0, 1.0])
        f_jefe = c0.selectbox("👔 Jefe de Zona:", ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"], key="pf_f_jefe")
    else:
        c1, c2, c3, c4 = st.columns(4)
        f_jefe = "Todos"

    df_v = df_pref.copy()
    if f_jefe != "Todos":
        df_v = df_v[df_v["Jefe de Zona"] == f_jefe]

    f_q = c1.selectbox("📆 Quincena:", ["Todas"] + quincenas_disp, key=f"pf_q_{modo_auditor}")
    f_cli = c2.selectbox("🏢 Cliente:", ["Todos"] + sorted(df_v["Cliente"].unique().tolist()), key=f"pf_cli_{modo_auditor}")
    f_ciu = c3.selectbox("📍 Ciudad:", ["Todas"] + sorted(df_v["Ciudad"].unique().tolist()), key=f"pf_ciu_{modo_auditor}")
    f_est = c4.selectbox("🔍 Estado:", ["Todos"] + ESTADOS_AUDITORIA, key=f"pf_est_{modo_auditor}")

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
        "Quincena", "Jefe de Zona", "Cliente", "CENCO", "Punto de Venta", "Ciudad", "Cédula",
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
                mapa_orig_g = {
                    (_limpiar_txt(ro["Quincena"]), _limpiar_txt(ro["CENCO"]), _limpiar_txt(ro["Cédula"])): ro
                    for _, ro in df_v.iterrows()
                }
                filas_g = []
                eventos_g = []
                for _, r in ed_pf.iterrows():
                    q_r = _limpiar_txt(r["Quincena"])
                    if q_r in cortes_cong:
                        continue
                    cc_r = _limpiar_txt(r["CENCO"])
                    ced_r = _limpiar_txt(r["Cédula"])
                    obs_n = _limpiar_txt(r["Observación Cliente"])
                    resp_n = _limpiar_txt(r["Respuesta SERGEM"])
                    est_n = _limpiar_txt(r["Estado Auditoría"]) or "Pendiente"

                    filas_g.append({
                        "quincena": q_r,
                        "cenco": cc_r,
                        "cedula": ced_r,
                        "obs_cliente": obs_n,
                        "resp_sergem": resp_n,
                        "estado_auditoria": est_n,
                        "actualizado_por": st.session_state.auth["nombre"],
                    })

                    og = mapa_orig_g.get((q_r, cc_r, ced_r))
                    if og is not None and (
                        obs_n != _limpiar_txt(og["Observación Cliente"])
                        or resp_n != _limpiar_txt(og["Respuesta SERGEM"])
                        or est_n != _limpiar_txt(og["Estado Auditoría"])
                    ):
                        eventos_g.append({
                            "modulo": "Prefactura y Glosas",
                            "accion": "ACTUALIZAR_GLOSA",
                            "tabla_afectada": "prefactura_glosas",
                            "registro_id": f"{q_r}|{cc_r}|{ced_r}",
                            "ciudad": _limpiar_txt(r["Ciudad"]),
                            "descripcion": f"Actualizó glosa/auditoría ({est_n}) para {r['Mensajero']} | CENCO {cc_r} | {q_r}",
                            "detalle_anterior": {
                                "obs_cliente": _limpiar_txt(og["Observación Cliente"]),
                                "resp_sergem": _limpiar_txt(og["Respuesta SERGEM"]),
                                "estado_auditoria": _limpiar_txt(og["Estado Auditoría"]),
                            },
                            "detalle_nuevo": {
                                "obs_cliente": obs_n,
                                "resp_sergem": resp_n,
                                "estado_auditoria": est_n,
                            },
                        })

                if not filas_g:
                    st.warning("Todas las filas mostradas pertenecen a cortes congelados.")
                else:
                    ok, err = upsert_sb("prefactura_glosas", filas_g, on_conflict="quincena,cenco,cedula")
                    if ok:
                        log_traza_lote(eventos_g)
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", "✅ Glosas y estados de auditoría guardados.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err}")
    with cs2:
        df_resp = df_r[df_r["validacion"] == "Aprobado"].copy()
        df_resp = filtrar_df_por_jefe_sel(df_resp, f_jefe, col_ciudad="ciudad")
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
                        log_traza(
                            modulo="Cortes Quincenales",
                            accion="CONGELAR_CORTE",
                            tabla_afectada="cortes_cerrados",
                            registro_id=q_sel,
                            ciudad="NACIONAL",
                            jefe_zona="Nacional",
                            descripcion=f"Congeló el corte quincenal {q_sel}",
                            detalle_nuevo={"quincena": q_sel, "cerrado_por": st.session_state.auth["nombre"]},
                        )
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", f"🔒 Corte {q_sel} congelado.")
                        st.rerun()
                    else:
                        st.error(err)
                if cc3.button("🔓 Reabrir Corte", use_container_width=True):
                    ok, err = eliminar_corte_sb(q_sel)
                    if ok:
                        log_traza(
                            modulo="Cortes Quincenales",
                            accion="REABRIR_CORTE",
                            tabla_afectada="cortes_cerrados",
                            registro_id=q_sel,
                            ciudad="NACIONAL",
                            jefe_zona="Nacional",
                            descripcion=f"Reabrió el corte quincenal {q_sel}",
                            detalle_anterior={"quincena": q_sel, "estado": "Congelado"},
                            detalle_nuevo={"quincena": q_sel, "estado": "Abierto"},
                        )
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("warning", f"🔓 Corte {q_sel} reabierto.")
                        st.rerun()
                    else:
                        st.error(err)


# ==============================================================================
# 10. MARCACIONES DIARIAS, DIGITACIÓN RÁPIDA, ALTAS ZONA, NÓMINA, USUARIOS, TARIFAS
# ==============================================================================
def render_tab_marcaciones():
    mostrar_flash()
    rol_actual = _limpiar_txt(st.session_state.auth.get("rol")).lower()
    df_r = filtrar_df_por_alcance_usuario(st.session_state.get("df_registros", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    if df_r.empty:
        st.info("Aún no hay marcaciones registradas en tu operación.")
        return

    if rol_actual == "admin_sergem":
        f0, f1, f2, f3 = st.columns([1.1, 1.05, 1.05, 1.4])
        f_jefe = f0.selectbox("👔 Jefe de Zona:", ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"], key="val_f_jefe")
    else:
        f1, f2, f3 = st.columns([1.1, 1.1, 1.6])
        f_jefe = "Todos"

    df_v = filtrar_df_por_jefe_sel(df_r, f_jefe, col_ciudad="ciudad")
    ciu_opts = sorted(df_v["ciudad"].dropna().astype(str).unique().tolist()) if not df_v.empty else []
    f_ciu = f1.selectbox("📍 Ciudad:", ["Todas"] + ciu_opts, key="val_f_ciu")
    f_est = f2.selectbox("✅ Validación:", ["Todos", "Pendiente Aprobación", "Aprobado", "Rechazado"], key="val_f_est")
    f_busq = f3.text_input("🔎 Buscar Mensajero / Cédula:", key="val_f_busq").strip().lower()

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
    for col in cols_val:
        if col not in df_v.columns:
            df_v[col] = ""

    ed_ver = st.session_state.get("ed_ver", 0)
    ed_v = st.data_editor(
        df_v[cols_val].sort_values(by=["fecha", "id_reg"], ascending=[False, False]),
        use_container_width=True,
        hide_index=True,
        column_config={
            "vehiculo": st.column_config.SelectboxColumn("vehiculo", options=VEHICULOS_CATALOGO, required=True),
            "validacion": st.column_config.SelectboxColumn("validacion", options=["Pendiente Aprobación", "Aprobado", "Rechazado"], required=True),
        },
        disabled=[c for c in cols_val if c not in ("validacion", "observacion_soporte", "vehiculo")],
        key=f"ed_bandeja_val_{ed_ver}",
    )

    if st.button("💾 Confirmar Validaciones en Supabase", type="primary"):
        cambios, bloqueados = 0, 0
        eventos_val = []
        mapa_orig = df_v.set_index("id_reg").to_dict(orient="index")
        for _, r in ed_v.iterrows():
            id_r = _limpiar_txt(r["id_reg"])
            orig = mapa_orig.get(id_r, {})
            if (
                _limpiar_txt(r["validacion"]) != _limpiar_txt(orig.get("validacion"))
                or _limpiar_txt(r["observacion_soporte"]) != _limpiar_txt(orig.get("observacion_soporte"))
                or _limpiar_txt(r["vehiculo"]) != _limpiar_txt(orig.get("vehiculo"))
            ):
                if es_fecha_congelada(str(r["fecha"])):
                    bloqueados += 1
                    continue
                val_n = _limpiar_txt(r["validacion"])
                obs_n = _limpiar_txt(r["observacion_soporte"])
                veh_n = _limpiar_txt(r["vehiculo"]) or "Moto"
                ok, _ = actualizar_registro_sb(id_r, {
                    "validacion": val_n,
                    "validado_por": st.session_state.auth["nombre"],
                    "observacion_soporte": obs_n,
                    "vehiculo": veh_n,
                })
                if ok:
                    cambios += 1
                    eventos_val.append({
                        "modulo": "Marcaciones",
                        "accion": "VALIDAR_MARCACION",
                        "tabla_afectada": "registros_diarios",
                        "registro_id": id_r,
                        "ciudad": _limpiar_txt(r["ciudad"]),
                        "descripcion": (
                            f"Actualizó validación de {id_r} ({r['mensajero']} - {r['fecha']}) "
                            f"de '{_limpiar_txt(orig.get('validacion'))}' a '{val_n}'"
                        ),
                        "detalle_anterior": {
                            "validacion": _limpiar_txt(orig.get("validacion")),
                            "observacion_soporte": _limpiar_txt(orig.get("observacion_soporte")),
                            "vehiculo": _limpiar_txt(orig.get("vehiculo")),
                        },
                        "detalle_nuevo": {
                            "validacion": val_n,
                            "observacion_soporte": obs_n,
                            "vehiculo": veh_n,
                        },
                    })
        if bloqueados:
            st.warning(f"🔒 {bloqueados} registro(s) omitidos porque pertenecen a una quincena congelada.")
        if cambios:
            log_traza_lote(eventos_val)
            cargar_todo(False)
            st.session_state["flash_msg"] = ("success", f"✅ {cambios} marcación(es) actualizadas.")
            st.rerun()
        elif not bloqueados:
            st.info("No se detectaron cambios nuevos.")


def render_tab_digitacion_rapida():
    mostrar_flash()
    st.subheader("⚡ Digitación Rápida (Contingencia / Planillas Físicas)")
    rol_actual = _limpiar_txt(st.session_state.auth.get("rol")).lower()

    df_p = filtrar_df_por_alcance_usuario(st.session_state.get("df_personal", pd.DataFrame()), col_ciudad="ciudad", col_cenco=None)
    df_c = filtrar_df_por_alcance_usuario(st.session_state.get("df_cencos", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")

    if rol_actual == "admin_sergem":
        f_jefe_dig = st.selectbox("👔 Filtrar Colaboradores y CENCOs por Jefe de Zona:", ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"], key="dig_f_jefe")
        df_p = filtrar_df_por_jefe_sel(df_p, f_jefe_dig, col_ciudad="ciudad")
        df_c = filtrar_df_por_jefe_sel(df_c, f_jefe_dig, col_ciudad="ciudad")

    if df_p.empty:
        st.warning("No hay personal cargado para esta zona.")
        return

    df_act = df_p[df_p["estado"] == "Activo"].sort_values(by="nombre_completo")
    if df_act.empty:
        st.warning("No hay personal en estado Activo para esta zona.")
        return

    ops_p = {f"{r['nombre_completo']} ({r['cedula']} - {r['ciudad']})": r for _, r in df_act.iterrows()}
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
            else:
                calc = calcular_jornada(f_t, h_in, h_sa, h_ra, h_out, st.session_state.jornada_base, sin_almuerzo=turno_der, media_jornada=es_mj)
                if calc["horas_netas"] <= 0:
                    st.error("Verifica las horas: las horas netas deben ser mayores a 0.")
                else:
                    df_reg = st.session_state.get("df_registros", pd.DataFrame())
                    id_reg = generar_siguiente_id_reg(df_reg)
                    pref = "[MEDIA JORNADA AM] " if es_mj_am else ("[MEDIA JORNADA PM] " if es_mj_pm else "")
                    fila = {
                        "id_reg": id_reg, "fecha": f_str, "dia": f_t.day,
                        "dia_semana": calc["dia_semana"], "tipo_dia": calc["tipo_dia"],
                        "empresa_cliente": _limpiar_txt(c_sel["empresa_cliente"]) if c_sel is not None else "SERGEM",
                        "cenco": _limpiar_txt(c_sel["cenco"]) if c_sel is not None else _limpiar_txt(p_sel.get("cenco_base")),
                        "punto_venta": _limpiar_txt(c_sel["punto_venta"]) if c_sel is not None else _limpiar_txt(p_sel.get("ciudad")),
                        "ciudad": _limpiar_txt(c_sel["ciudad"]) if c_sel is not None else _limpiar_txt(p_sel.get("ciudad")),
                        "cedula": _limpiar_txt(p_sel["cedula"]), "mensajero": _limpiar_txt(p_sel["nombre_completo"]),
                        "vehiculo": _limpiar_txt(p_sel.get("vehiculo")) or "Moto",
                        "ingreso": h_in.strftime("%H:%M:%S"),
                        "salida_almuerzo": "00:00:00" if turno_der else h_sa.strftime("%H:%M:%S"),
                        "regreso_almuerzo": "00:00:00" if turno_der else h_ra.strftime("%H:%M:%S"),
                        "salida_turno": h_out.strftime("%H:%M:%S"),
                        "horas_netas": calc["horas_netas"], "horas_extras": calc["horas_extras"],
                        "horas_dom_fest": calc["horas_dom_fest"], "horas_nocturnas": calc["horas_nocturnas"],
                        "es_cambio_malla": False, "validacion": est_d,
                        "validado_por": st.session_state.auth["nombre"] if est_d == "Aprobado" else None,
                        "observacion_soporte": (pref + (_limpiar_txt(obs_d) or "Cargado por Gestión")).strip(),
                    }
                    ok, err = insertar_sb("registros_diarios", fila)
                    if ok:
                        log_traza(
                            modulo="Digitación Rápida",
                            accion="CREAR_MARCACION_CONTINGENCIA",
                            tabla_afectada="registros_diarios",
                            registro_id=id_reg,
                            ciudad=fila["ciudad"],
                            descripcion=f"Digitó turno {id_reg} ({est_d}) para {fila['mensajero']} el {f_str} en {fila['punto_venta']} ({calc['horas_netas']:.2f}h netas)",
                            detalle_nuevo=fila,
                        )
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", f"✅ Turno {id_reg} guardado correctamente.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err}")


MOTIVOS_PENDIENTE_MALLA_LBL = {
    "CEDULA_NO_EN_PERSONAL": "Colaborador en malla Excel, no creado en BD (cédula no registrada)",
    "SIN_CEDULA_EN_PERSONAL": "Colaborador en malla Excel, no creado en BD (sin cédula en Excel)",
}


def _formatear_nota_pendiente_malla(texto: str) -> str:
    txt = _limpiar_txt(texto)
    return txt.replace(
        "Cédula del Excel no existe en public.personal; verificar si es ingreso nuevo o corregir dígito.",
        "La cédula venía en el Excel, pero no existe en la base de datos de Personal; confirma si es ingreso nuevo o corrige algún dígito.",
    )


def _normalizar_campo_pendiente(col_name: str, val) -> str:
    raw = _limpiar_txt(val)
    if col_name == "cedula_definitiva":
        return "".join(ch for ch in raw if ch.isdigit())
    if col_name == "nombre_definitivo":
        return " ".join(raw.upper().split())
    if col_name == "ciudad":
        return raw.upper()
    if col_name == "celular":
        return "".join(ch for ch in raw if ch.isdigit())
    if col_name == "placa":
        return "".join(ch for ch in raw.upper() if ch.isalnum())
    if col_name == "cenco_base":
        return raw.upper()
    return raw


def _procesar_lote_pendientes_malla(filas_procesar: list[dict]) -> tuple[int, int, int, int, list[str], list[dict]]:
    """Ejecuta en Supabase la creación/vinculación, carga de turnos y descarte de filas confirmadas."""
    df_p_cur = st.session_state.get("df_personal", pd.DataFrame())
    personal_map = {}
    if not df_p_cur.empty:
        for _, rp in df_p_cur.iterrows():
            ck = _limpiar_txt(rp.get("cedula"))
            if ck:
                personal_map[ck] = dict(rp)

    actor_nom = _limpiar_txt(st.session_state.auth.get("nombre")) or "Sistema"
    ahora_iso = ahora_co().isoformat()

    cnt_resueltos = 0
    cnt_creados = 0
    cnt_descartados = 0
    cnt_turnos_ok = 0
    errores_pm = []
    eventos_pm = []

    for item in filas_procesar:
        acc = item["accion"]
        pid = int(item["id"])
        nom_raw_orig = item["nombre_excel_orig"]
        ced_raw_orig = item["cedula_excel_orig"]
        ciu_orig = item["ciudad_orig"]

        if acc == "No aplica / Retirado":
            ok_d, err_d = actualizar_pendiente_malla_sb(pid, {
                "estado": "DESCARTADO",
                "resuelto_por": actor_nom,
                "resuelto_en": ahora_iso,
                "observacion_resolucion": "Marcado como No aplica / Retirado desde la app.",
            })
            if ok_d:
                cnt_descartados += 1
                eventos_pm.append({
                    "modulo": "Personal",
                    "accion": "DESCARTAR_PENDIENTE_MALLA",
                    "tabla_afectada": "malla_pendientes_personal",
                    "registro_id": str(pid),
                    "ciudad": ciu_orig,
                    "descripcion": f"Descartó pendiente de malla #{pid} ({nom_raw_orig} — {ciu_orig}) como No aplica / Retirado",
                    "detalle_anterior": {"nombre_excel": nom_raw_orig, "cedula_excel": ced_raw_orig},
                    "detalle_nuevo": {"estado": "DESCARTADO"},
                })
            else:
                errores_pm.append(f"#{pid} ({nom_raw_orig}): {err_d}")
            continue

        ced_ok = item["cedula_definitiva"]
        nom_ok = item["nombre_definitivo"]
        ciu_ok = item["ciudad"] or ciu_orig
        veh_ok = item["vehiculo"] or "Moto"
        cel_ok = item["celular"]
        pla_ok = item["placa"]
        vinc_ok = item["vinculacion"] or "Fijo / Planta"
        cc_ok = item["cenco_base"]

        if not ced_ok or len(ced_ok) < 5 or not nom_ok:
            errores_pm.append(f"#{pid} ({nom_raw_orig}): debes ingresar una Cédula numérica (mín. 5 dígitos) y un Nombre Completo válido.")
            continue

        creado_nuevo = False
        if ced_ok not in personal_map:
            pin_ok = ced_ok[-4:].zfill(4)
            fila_p = {
                "cedula": ced_ok,
                "pin": pin_ok,
                "nombre_completo": nom_ok,
                "celular": cel_ok or None,
                "placa": pla_ok or None,
                "vehiculo": veh_ok,
                "vinculacion": vinc_ok,
                "ciudad": ciu_ok,
                "cenco_base": cc_ok or None,
                "estado": "Activo",
                "fecha_ingreso": hoy_co().strftime("%Y-%m-%d"),
            }
            ok_p, err_p = insertar_sb("personal", fila_p)
            if not ok_p:
                errores_pm.append(f"#{pid} ({nom_ok} / {ced_ok}): error creando en personal → {err_p}")
                continue
            personal_map[ced_ok] = dict(fila_p)
            creado_nuevo = True
            cnt_creados += 1
            nom_malla = nom_ok
            eventos_pm.append({
                "modulo": "Personal",
                "accion": "CREAR_PERSONAL",
                "tabla_afectada": "personal",
                "registro_id": ced_ok,
                "ciudad": ciu_ok,
                "descripcion": f"Creó colaborador {nom_ok} ({ced_ok}) desde Pendientes de Malla Inicial | Vehículo: {veh_ok} | CENCO: {cc_ok or 'Supernumerario'}",
                "detalle_nuevo": {k: v for k, v in fila_p.items() if k != "pin"},
            })
        else:
            reg_ex = personal_map[ced_ok]
            nom_malla = _limpiar_txt(reg_ex.get("nombre_completo")) or nom_ok
            campos_comp = {}
            if cel_ok and not _limpiar_txt(reg_ex.get("celular")):
                campos_comp["celular"] = cel_ok
            if pla_ok and not _limpiar_txt(reg_ex.get("placa")):
                campos_comp["placa"] = pla_ok
            if cc_ok and not _limpiar_txt(reg_ex.get("cenco_base")):
                campos_comp["cenco_base"] = cc_ok
            if campos_comp:
                ok_u, _ = actualizar_personal_sb(ced_ok, campos_comp)
                if ok_u:
                    reg_ex.update(campos_comp)

        ok_t, turnos_rows, err_t = leer_turnos_pendientes_sb(pid)
        if not ok_t:
            errores_pm.append(f"#{pid} ({nom_malla}): error leyendo turnos pendientes → {err_t}")
            continue

        if turnos_rows:
            filas_malla = []
            for tr in turnos_rows:
                ciu_tr = _limpiar_txt(tr.get("ciudad")).upper() or ciu_ok
                filas_malla.append({
                    "fecha": str(tr.get("fecha"))[:10],
                    "cedula": ced_ok,
                    "mensajero": nom_malla,
                    "empresa_cliente": _limpiar_txt(tr.get("empresa_cliente")) or "Grupo Éxito",
                    "cenco": _limpiar_txt(tr.get("cenco")) or cc_ok,
                    "punto_venta": _limpiar_txt(tr.get("punto_venta")) or ciu_tr,
                    "ciudad": ciu_tr,
                    "bloque": int(tr.get("bloque") or 1),
                    "hora_prog_inicio": _limpiar_time_sql(tr.get("hora_prog_inicio")) if tr.get("hora_prog_inicio") else None,
                    "hora_prog_fin": _limpiar_time_sql(tr.get("hora_prog_fin")) if tr.get("hora_prog_fin") else None,
                    "tipo_novedad": _limpiar_txt(tr.get("tipo_novedad")).upper() or "TURNO",
                    "jefe_zona_carga": _limpiar_txt(tr.get("jefe_zona_carga")) or actor_nom,
                    "observacion_malla": _limpiar_txt(tr.get("observacion_malla")),
                })
            ok_m, err_m = upsert_sb("malla_programacion", filas_malla, on_conflict="fecha,cedula,bloque")
            if not ok_m:
                errores_pm.append(f"#{pid} ({nom_malla} / {ced_ok}): error cargando turnos en malla → {err_m}")
                continue
            n_tur_carg = len(filas_malla)
        else:
            n_tur_carg = 0

        obs_res = (
            f"{'Creado en personal' if creado_nuevo else 'Vinculado a personal existente'} + {n_tur_carg} turno(s) cargado(s)."
        )
        ok_r, err_r = actualizar_pendiente_malla_sb(pid, {
            "estado": "RESUELTO",
            "cedula_resuelta": ced_ok,
            "nombre_resuelto": nom_malla,
            "resuelto_por": actor_nom,
            "resuelto_en": ahora_iso,
            "observacion_resolucion": obs_res,
        })
        if ok_r:
            cnt_resueltos += 1
            cnt_turnos_ok += n_tur_carg
            eventos_pm.append({
                "modulo": "Malla de Turnos",
                "accion": "RESOLVER_PENDIENTE_MALLA",
                "tabla_afectada": "malla_pendientes_personal",
                "registro_id": str(pid),
                "ciudad": ciu_ok,
                "descripcion": f"Resolvió pendiente #{pid} → {nom_malla} ({ced_ok}) | {obs_res}",
                "detalle_anterior": {"nombre_excel": nom_raw_orig, "cedula_excel": ced_raw_orig},
                "detalle_nuevo": {
                    "cedula_resuelta": ced_ok,
                    "nombre_resuelto": nom_malla,
                    "turnos_cargados": n_tur_carg,
                    "creado_en_personal": creado_nuevo,
                },
            })
        else:
            errores_pm.append(f"#{pid} ({nom_malla}): turnos cargados pero falló marcar como RESUELTO → {err_r}")

    return cnt_resueltos, cnt_creados, cnt_descartados, cnt_turnos_ok, errores_pm, eventos_pm


@st.dialog("⚠️ Confirmar Procesamiento de Pendientes", width="large")
def dialogo_confirmar_pendientes_malla():
    payload = st.session_state.get("confirm_pm_payload")
    if not payload:
        st.info("No hay datos preparados para confirmar. Cierra esta ventana y vuelve a intentarlo.")
        return

    filas_procesar = payload.get("filas_procesar", [])
    editadas_en_pendiente = payload.get("editadas_en_pendiente", [])
    invalidas_activar = payload.get("invalidas_activar", [])
    total_en_pendiente = int(payload.get("total_en_pendiente", 0))
    ctx_key = payload.get("contexto_key", "zona")

    st.markdown(
        "¿Estás seguro de procesar estos cambios? Antes de continuar, **verifica que en la columna `Acción` "
        "no diga `Pendiente`**, sino **`Activar y cargar`** o **`No aplica / Retirado`** (según corresponda)."
    )

    if not filas_procesar:
        if editadas_en_pendiente:
            st.warning(
                "⚠️ **No hay filas listas para procesar, pero detectamos cambios en filas que siguen en `Pendiente`:**"
            )
            st.dataframe(pd.DataFrame(editadas_en_pendiente), use_container_width=True, hide_index=True)
            st.info(
                "Para no perder lo que acabas de escribir, vuelve a la tabla y cambia el campo **`Acción`** "
                "a **`Activar y cargar`** o **`No aplica / Retirado`** antes de guardar."
            )
        else:
            st.info(
                "No se detectaron filas marcadas para procesar ni cambios en la tabla. "
                "Cambia la columna **`Acción`** a **`Activar y cargar`** o **`No aplica / Retirado`** en las filas que quieras resolver."
            )
        if st.button("↩️ Volver y revisar columna Acción", type="primary", use_container_width=True, key=f"btn_pm_back_empty_{ctx_key}"):
            st.session_state.pop("confirm_pm_payload", None)
            st.rerun()
        return

    cnt_act = sum(1 for x in filas_procesar if x["accion"] == "Activar y cargar")
    cnt_desc = sum(1 for x in filas_procesar if x["accion"] == "No aplica / Retirado")
    tur_act = sum(int(x["turnos"]) for x in filas_procesar if x["accion"] == "Activar y cargar")
    st.markdown(
        f"**Resumen:** **{cnt_act}** para **Activar y cargar** (**{tur_act:,}** turnos) | "
        f"**{cnt_desc}** para **No aplica / Retirado** | "
        f"**{total_en_pendiente}** que seguirán en **Pendiente** (sin cambios en Supabase)."
    )

    vista_prev = [
        {
            "#": x["id"],
            "Acción": x["accion"],
            "Cédula": x["cedula_definitiva"] or "(vacía)",
            "Nombre Completo": x["nombre_definitivo"] or "(vacío)",
            "Ciudad": x["ciudad"],
            "Vehículo": x["vehiculo"] or "Moto (por defecto)",
            "Vinculación": x["vinculacion"] or "Fijo / Planta (por defecto)",
            "Turnos": int(x["turnos"]) if x["accion"] == "Activar y cargar" else 0,
        }
        for x in filas_procesar
    ]
    st.dataframe(pd.DataFrame(vista_prev), use_container_width=True, hide_index=True)

    if invalidas_activar:
        st.error(
            "❌ **No se puede continuar todavía:** las siguientes filas están en `Activar y cargar` "
            "pero les falta una **Cédula numérica válida (mín. 5 dígitos)** o el **Nombre Completo**:\n\n"
            + "\n".join(f"• {txt}" for txt in invalidas_activar)
        )

    acepta_descartar_ed = True
    if editadas_en_pendiente:
        st.warning(
            f"⚠️ **Atención — posible pérdida de datos:** editaste **{len(editadas_en_pendiente)} fila(s)** "
            "que **siguen marcadas como `Pendiente`**. Esas filas **no se guardarán** y sus cambios sin marcar "
            "se perderán al recargar la tabla:"
        )
        st.dataframe(pd.DataFrame(editadas_en_pendiente), use_container_width=True, hide_index=True)
        acepta_descartar_ed = st.checkbox(
            "Entiendo que las filas con cambios que siguen en 'Pendiente' NO se guardarán.",
            value=False,
            key=f"chk_pm_skip_ed_{ctx_key}",
        )

    b_conf, b_canc = st.columns([1.3, 1])
    puede_confirmar = (not invalidas_activar) and acepta_descartar_ed
    if b_conf.button(
        "✅ Sí, confirmar y procesar",
        type="primary",
        use_container_width=True,
        disabled=not puede_confirmar,
        key=f"btn_pm_confirm_ok_{ctx_key}",
    ):
        cnt_res, cnt_cr, cnt_d, cnt_t_ok, errs, evs = _procesar_lote_pendientes_malla(filas_procesar)
        if cnt_res > 0 or cnt_d > 0:
            log_traza_lote(evs)
            cargar_todo(False)
            partes_msg = []
            if cnt_res > 0:
                partes_msg.append(
                    f"**{cnt_res}** pendiente(s) resuelto(s) (**{cnt_cr}** nuevo(s) en Personal y **{cnt_t_ok:,}** turnos cargados en la Matriz)"
                )
            if cnt_d > 0:
                partes_msg.append(f"**{cnt_d}** marcado(s) como No aplica / Retirado")
            msg_final = "✅ " + " | ".join(partes_msg) + "."
            if errs:
                msg_final += " ⚠️ Con errores en: " + " | ".join(errs)
                st.session_state["flash_msg"] = ("warning", msg_final)
            else:
                st.session_state["flash_msg"] = ("success", msg_final)
            st.session_state.pop("confirm_pm_payload", None)
            st.rerun()
        else:
            st.error(" | ".join(errs) if errs else "No se pudo procesar ningún registro. Revisa la conexión con Supabase.")

    if b_canc.button("↩️ Cancelar y revisar", use_container_width=True, key=f"btn_pm_confirm_cancel_{ctx_key}"):
        st.session_state.pop("confirm_pm_payload", None)
        st.rerun()


def render_aviso_pendientes_malla(rol_actual: str, f_jefe: str = "Todos"):
    """Muestra un aviso compacto en la Matriz cuando hay personas pendientes de la malla inicial."""
    if not st.session_state.get("tabla_pend_malla_ok", False):
        return
    df_pm = st.session_state.get("df_pend_malla", pd.DataFrame())
    if df_pm.empty or "estado" not in df_pm.columns:
        return
    df_pm_scope = filtrar_df_por_alcance_usuario(df_pm, col_ciudad="ciudad_sugerida", col_cenco=None)
    df_pm_scope = df_pm_scope[df_pm_scope["estado"].astype(str).str.upper() == "PENDIENTE"].copy()
    if rol_actual == "admin_sergem":
        df_pm_scope = filtrar_df_por_jefe_sel(df_pm_scope, f_jefe, col_ciudad="ciudad_sugerida")
    if df_pm_scope.empty:
        return

    n_pers = len(df_pm_scope)
    n_tur = int(pd.to_numeric(df_pm_scope["turnos_pendientes"], errors="coerce").fillna(0).sum())
    if rol_actual == "admin_sergem":
        det_jefe = f" ({f_jefe})" if f_jefe != "Todos" else " (todas las regionales)"
        ruta_txt = "**👥 6. Personal y Usuarios → Pendientes de Malla Inicial**"
    else:
        det_jefe = ""
        ruta_txt = "**➕ 4. Mi Personal y Clientes → Pendientes de Malla Inicial**"
    st.warning(
        f"⚠️ Hay **{n_pers} colaborador(es)** (**{n_tur:,} turnos**){det_jefe} detectados en la malla de Excel "
        f"que no aparecen aquí porque aún no han sido creados en la base de datos de Personal "
        f"(por cédula no registrada o falta de cédula en el Excel). "
        f"Revísalos en {ruta_txt} para incorporarlos automáticamente con sus turnos."
    )


def render_bloque_pendientes_malla(contexto_key: str, expanded_default: bool = True):
    """Bloque reutilizable para completar datos de personal pendiente y cargar sus turnos retenidos."""
    rol_actual = _limpiar_txt(st.session_state.auth.get("rol")).lower()
    if not st.session_state.get("tabla_pend_malla_ok", False):
        if rol_actual == "admin_sergem":
            with st.expander("📋 Pendientes de Malla Inicial (Sin datos en Personal)", expanded=False):
                st.info(
                    "Las tablas `public.malla_pendientes_personal` y `public.malla_turnos_pendientes` aún no existen en Supabase. "
                    "Ejecuta el script SQL de pendientes y pulsa **🔄 Sincronizar Supabase**."
                )
        return

    df_pm_all = filtrar_df_por_alcance_usuario(
        st.session_state.get("df_pend_malla", pd.DataFrame()),
        col_ciudad="ciudad_sugerida",
        col_cenco=None,
    )
    if df_pm_all.empty:
        return

    cnt_pend_total = int((df_pm_all["estado"].astype(str).str.upper() == "PENDIENTE").sum())
    turnos_pend_total = int(
        pd.to_numeric(
            df_pm_all.loc[df_pm_all["estado"].astype(str).str.upper() == "PENDIENTE", "turnos_pendientes"],
            errors="coerce",
        ).fillna(0).sum()
    )
    if cnt_pend_total > 0:
        titulo_exp = f"📋 Pendientes de Malla Inicial — {cnt_pend_total} colaborador(es) ({turnos_pend_total:,} turnos por incorporar)"
    else:
        titulo_exp = "📋 Pendientes de Malla Inicial — Sin pendientes (ver historial)"

    with st.expander(titulo_exp, expanded=(expanded_default and cnt_pend_total > 0)):
        st.caption(
            "Estos colaboradores fueron detectados en la malla de Excel, pero no están creados en la base de datos de Personal "
            "(por **cédula no registrada** o porque venían **sin cédula en el Excel**). "
            "Completa o corrige sus datos, cambia la columna **Acción** de *Pendiente* a **Activar y cargar** o **No aplica / Retirado** "
            "(las filas que sigan en *Pendiente* **no** se procesan), y pulsa **💾 Guardar y Cargar Turnos de Pendientes**. "
            "Se te pedirá confirmación antes de aplicar cambios. "
            "Si dejas *Vehículo* o *Vinculación* vacíos se guardarán como **Moto** y **Fijo / Planta**. "
            "Si una persona aparece repetida por ortografía, ponles la misma cédula para unificarlas."
        )

        if rol_actual == "admin_sergem":
            fp1, fp2, fp3 = st.columns([1.0, 1.0, 1.5])
            est_pm = fp1.selectbox("Estado:", ["PENDIENTE", "RESUELTO", "DESCARTADO", "Todos"], index=0, key=f"pm_est_{contexto_key}")
            jefes_pm_opts = ["Todos"] + sorted(
                {j for j in df_pm_all["jefe_zona"].dropna().astype(str).tolist() if j.strip()}
            )
            f_jefe_pm = fp2.selectbox("Jefe de Zona:", jefes_pm_opts, index=0, key=f"pm_jefe_{contexto_key}")
            busq_pm = fp3.text_input("🔎 Buscar por nombre, cédula, ciudad o PDV:", key=f"pm_busq_{contexto_key}").strip().lower()
        else:
            fp1, fp3 = st.columns([1.0, 2.2])
            est_pm = fp1.selectbox("Estado:", ["PENDIENTE", "RESUELTO", "DESCARTADO", "Todos"], index=0, key=f"pm_est_{contexto_key}")
            f_jefe_pm = "Todos"
            busq_pm = fp3.text_input("🔎 Buscar por nombre, cédula, ciudad o PDV:", key=f"pm_busq_{contexto_key}").strip().lower()

        df_pm_v = df_pm_all.copy()
        if est_pm != "Todos":
            df_pm_v = df_pm_v[df_pm_v["estado"].astype(str).str.upper() == est_pm]
        if f_jefe_pm != "Todos":
            df_pm_v = df_pm_v[df_pm_v["jefe_zona"].astype(str) == f_jefe_pm]
        if busq_pm:
            mask_pm = (
                df_pm_v["nombre_excel"].astype(str).str.lower().str.contains(busq_pm, na=False)
                | df_pm_v["cedula_excel"].astype(str).str.lower().str.contains(busq_pm, na=False)
                | df_pm_v["ciudades_malla"].astype(str).str.lower().str.contains(busq_pm, na=False)
                | df_pm_v["punto_venta_sugerido"].astype(str).str.lower().str.contains(busq_pm, na=False)
            )
            df_pm_v = df_pm_v[mask_pm]

        if df_pm_v.empty:
            st.info("No hay registros pendientes que coincidan con esos filtros.")
            return

        if est_pm != "PENDIENTE":
            df_hist = df_pm_v.copy()
            if "tipo_pendiente" in df_hist.columns:
                df_hist["tipo_pendiente"] = df_hist["tipo_pendiente"].map(
                    lambda v: MOTIVOS_PENDIENTE_MALLA_LBL.get(v, v)
                )
            cols_hist = [
                c for c in [
                    "id", "jefe_zona", "tipo_pendiente", "estado", "cedula_excel", "nombre_excel",
                    "cedula_resuelta", "nombre_resuelto", "ciudades_malla", "turnos_pendientes",
                    "resuelto_por", "resuelto_en", "observacion_resolucion",
                ]
                if c in df_hist.columns
            ]
            st.dataframe(df_hist[cols_hist].sort_values(by=["estado", "jefe_zona", "nombre_excel"]), use_container_width=True, hide_index=True)
            return

        # Vista editable para registros PENDIENTE
        df_pm_src = df_pm_v.sort_values(by=["tipo_pendiente", "jefe_zona", "nombre_excel"]).reset_index(drop=True).copy()
        df_pm_edit = pd.DataFrame({
            "id": df_pm_src["id"].astype(int),
            "accion": "Pendiente",
            "origen": df_pm_src["tipo_pendiente"].map(lambda v: MOTIVOS_PENDIENTE_MALLA_LBL.get(v, v)),
            "cedula_definitiva": df_pm_src["cedula_excel"].apply(_limpiar_txt),
            "nombre_definitivo": df_pm_src["nombre_excel"].apply(_limpiar_txt),
            "ciudad": df_pm_src["ciudad_sugerida"].apply(lambda v: _limpiar_txt(v).upper() or "NACIONAL"),
            "vehiculo": None,
            "celular": "",
            "placa": "",
            "vinculacion": None,
            "cenco_base": df_pm_src["cenco_sugerido"].apply(_limpiar_txt),
            "turnos": df_pm_src["turnos_pendientes"].astype(int),
            "ciudades_malla": df_pm_src["ciudades_malla"].apply(_limpiar_txt),
            "punto_venta": df_pm_src["punto_venta_sugerido"].apply(_limpiar_txt),
            "rango_fechas": df_pm_src["rango_fechas"].apply(_limpiar_txt),
            "nota": df_pm_src["observacion_sistema"].apply(_formatear_nota_pendiente_malla),
        })

        ciudades_opts_pm = sorted(
            set(obtener_ciudades_formulario())
            | {_limpiar_txt(v).upper() for v in df_pm_edit["ciudad"].tolist() if _limpiar_txt(v)}
        )
        t_vis = int(df_pm_edit["turnos"].sum())
        st.caption(f"Mostrando **{len(df_pm_edit)}** colaborador(es) pendiente(s) (**{t_vis:,}** turnos retenidos).")

        ed_ver = st.session_state.get("ed_ver", 0)
        ed_pm = st.data_editor(
            df_pm_edit,
            use_container_width=True,
            hide_index=True,
            disabled=["id", "origen", "turnos", "ciudades_malla", "punto_venta", "rango_fechas", "nota"],
            column_config={
                "id": st.column_config.NumberColumn("#", disabled=True, width="small"),
                "accion": st.column_config.SelectboxColumn(
                    "Acción",
                    options=["Pendiente", "Activar y cargar", "No aplica / Retirado"],
                    required=True,
                    help="Cambia de 'Pendiente' a 'Activar y cargar' o 'No aplica / Retirado' para que la fila sea procesada.",
                    width="medium",
                ),
                "origen": st.column_config.TextColumn(
                    "Motivo / Novedad",
                    disabled=True,
                    help="Indica por qué el colaborador detectado en la malla de Excel aún no está creado en la base de datos de Personal.",
                    width="large",
                ),
                "cedula_definitiva": st.column_config.TextColumn("Cédula *", width="medium"),
                "nombre_definitivo": st.column_config.TextColumn("Nombre Completo *", width="large"),
                "ciudad": st.column_config.SelectboxColumn("Ciudad", options=ciudades_opts_pm, required=False, width="medium"),
                "vehiculo": st.column_config.SelectboxColumn("Vehículo", options=list(VEHICULOS_CATALOGO), required=False, width="small"),
                "celular": st.column_config.TextColumn("Celular", width="small"),
                "placa": st.column_config.TextColumn("Placa", width="small"),
                "vinculacion": st.column_config.SelectboxColumn(
                    "Vinculación",
                    options=["Fijo / Planta", "Prestación de Servicios"],
                    required=False,
                    width="medium",
                ),
                "cenco_base": st.column_config.TextColumn("CENCO Base", width="small"),
                "turnos": st.column_config.NumberColumn("Turnos", disabled=True, width="small"),
                "ciudades_malla": st.column_config.TextColumn("Ciudades Malla", disabled=True, width="medium"),
                "punto_venta": st.column_config.TextColumn("PDV Sugerido", disabled=True, width="medium"),
                "rango_fechas": st.column_config.TextColumn("Fechas", disabled=True, width="medium"),
                "nota": st.column_config.TextColumn("Detalle", disabled=True, width="large"),
            },
            key=f"ed_pend_malla_{contexto_key}_{ed_ver}_{est_pm}_{f_jefe_pm}_{busq_pm}",
        )

        if st.button("💾 Guardar y Cargar Turnos de Pendientes", type="primary", key=f"btn_guardar_pm_{contexto_key}"):
            src_map = {int(rs["id"]): rs for _, rs in df_pm_src.iterrows()}
            orig_edit_map = {int(ro["id"]): ro for _, ro in df_pm_edit.iterrows()}
            cols_cmp_pm = [
                ("cedula_definitiva", "Cédula"),
                ("nombre_definitivo", "Nombre"),
                ("ciudad", "Ciudad"),
                ("vehiculo", "Vehículo"),
                ("celular", "Celular"),
                ("placa", "Placa"),
                ("vinculacion", "Vinculación"),
                ("cenco_base", "CENCO Base"),
            ]

            filas_procesar = []
            editadas_en_pendiente = []
            invalidas_activar = []
            total_en_pendiente = 0

            for _, rn in ed_pm.iterrows():
                pid = int(rn["id"])
                r_orig = src_map.get(pid)
                ro_ed = orig_edit_map.get(pid)
                if r_orig is None or ro_ed is None:
                    continue

                acc = _limpiar_txt(rn.get("accion")) or "Pendiente"
                if acc not in ("Activar y cargar", "No aplica / Retirado"):
                    total_en_pendiente += 1
                    campos_editados = [
                        lbl_c
                        for col_c, lbl_c in cols_cmp_pm
                        if _normalizar_campo_pendiente(col_c, rn.get(col_c)) != _normalizar_campo_pendiente(col_c, ro_ed.get(col_c))
                    ]
                    if campos_editados:
                        editadas_en_pendiente.append({
                            "#": pid,
                            "Nombre": _normalizar_campo_pendiente("nombre_definitivo", rn.get("nombre_definitivo")) or _limpiar_txt(r_orig.get("nombre_excel")),
                            "Cédula": _normalizar_campo_pendiente("cedula_definitiva", rn.get("cedula_definitiva")) or "(vacía)",
                            "Campos editados": ", ".join(campos_editados),
                        })
                    continue

                ced_ok = _normalizar_campo_pendiente("cedula_definitiva", rn.get("cedula_definitiva"))
                nom_ok = _normalizar_campo_pendiente("nombre_definitivo", rn.get("nombre_definitivo"))
                ciu_orig = _limpiar_txt(r_orig.get("ciudad_sugerida")).upper() or "NACIONAL"
                item = {
                    "id": pid,
                    "accion": acc,
                    "nombre_excel_orig": _limpiar_txt(r_orig.get("nombre_excel")),
                    "cedula_excel_orig": _limpiar_txt(r_orig.get("cedula_excel")),
                    "ciudad_orig": ciu_orig,
                    "cedula_definitiva": ced_ok,
                    "nombre_definitivo": nom_ok,
                    "ciudad": _normalizar_campo_pendiente("ciudad", rn.get("ciudad")) or ciu_orig,
                    "vehiculo": _normalizar_campo_pendiente("vehiculo", rn.get("vehiculo")),
                    "celular": _normalizar_campo_pendiente("celular", rn.get("celular")),
                    "placa": _normalizar_campo_pendiente("placa", rn.get("placa")),
                    "vinculacion": _normalizar_campo_pendiente("vinculacion", rn.get("vinculacion")),
                    "cenco_base": _normalizar_campo_pendiente("cenco_base", rn.get("cenco_base")),
                    "turnos": int(r_orig.get("turnos_pendientes") or 0),
                }
                filas_procesar.append(item)
                if acc == "Activar y cargar" and (not ced_ok or len(ced_ok) < 5 or not nom_ok):
                    invalidas_activar.append(
                        f"#{pid} ({item['nombre_excel_orig']}): cédula='{ced_ok or 'vacía'}', nombre='{nom_ok or 'vacío'}'"
                    )

            st.session_state["confirm_pm_payload"] = {
                "contexto_key": contexto_key,
                "filas_procesar": filas_procesar,
                "editadas_en_pendiente": editadas_en_pendiente,
                "invalidas_activar": invalidas_activar,
                "total_en_pendiente": total_en_pendiente,
            }
            dialogo_confirmar_pendientes_malla()

def render_tab_altas_zona():
    """Módulo operativo simple para que los Jefes de Zona gestionen ingresos, retiros, reingresos y clientes de su regional."""
    mostrar_flash()
    st.subheader("➕ Gestión Operativa de Mi Regional (Personal y Clientes)")
    st.caption(
        "Registra nuevos trabajadores, retira o reactiva personal (reingresos) y crea nuevos clientes/CENCOs de tu zona. "
        "Todo se sincroniza al instante con la Matriz de Turnos y Digitación Rápida."
    )

    ca1, ca2, ca3, _ = st.columns([1.25, 1.35, 1.35, 0.8])
    if ca1.button("👤 Registrar Nuevo Trabajador", type="primary", use_container_width=True, key="btn_tab_new_trab"):
        dialogo_nuevo_trabajador()
    if ca2.button("🔄 Retirar / Reactivar Trabajador", use_container_width=True, key="btn_tab_ret_reing"):
        dialogo_gestion_estado_trabajador()
    if ca3.button("🏢 Registrar Nuevo Cliente / CENCO", type="primary", use_container_width=True, key="btn_tab_new_cli"):
        dialogo_nuevo_cliente()

    st.divider()
    render_bloque_pendientes_malla(contexto_key="zona", expanded_default=True)
    st.markdown("### 👷 Personal de Mi Regional")
    st.caption(
        "Haz doble clic en cualquier celda editable para completar o corregir datos faltantes (nombre, ciudad, vehículo, celular, placa, vinculación o CENCO base) "
        "y pulsa **💾 Guardar Cambios en Personal**. Para retirar o reactivar personal usa **🔄 Retirar / Reactivar Trabajador**."
    )
    df_pz = filtrar_df_por_alcance_usuario(st.session_state.get("df_personal", pd.DataFrame()), col_ciudad="ciudad", col_cenco=None)
    if not df_pz.empty:
        fp1, fp2, fp3 = st.columns([1.4, 0.95, 0.95])
        busq_pz = fp1.text_input("🔎 Buscar trabajador por nombre o cédula:", key="altas_busq_p").strip().lower()
        est_pz = fp2.selectbox("Estado:", ["Todos", "Activo", "Liquidado / Retirado", "Inactivo"], key="altas_est_p")
        with fp3:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            solo_inc = st.checkbox("⚠️ Solo datos incompletos", value=False, key="altas_solo_inc_p")

        if est_pz != "Todos":
            df_pz = df_pz[df_pz["estado"] == est_pz]
        if busq_pz:
            df_pz = df_pz[
                df_pz["nombre_completo"].astype(str).str.lower().str.contains(busq_pz, na=False)
                | df_pz["cedula"].astype(str).str.lower().str.contains(busq_pz, na=False)
            ]

        cols_req_check = [c for c in ["nombre_completo", "ciudad", "vehiculo", "celular", "placa", "vinculacion", "cenco_base"] if c in df_pz.columns]
        if solo_inc and cols_req_check:
            mask_inc = df_pz[cols_req_check].apply(lambda col: col.apply(lambda v: _limpiar_txt(v) == "")).any(axis=1)
            df_pz = df_pz[mask_inc]

        cols_pz = [
            c for c in ["cedula", "nombre_completo", "ciudad", "vehiculo", "celular", "placa", "vinculacion", "cenco_base", "estado"]
            if c in df_pz.columns
        ]

        if df_pz.empty:
            st.info("No se encontraron colaboradores con esos filtros.")
        else:
            df_pz_edit = df_pz[cols_pz].sort_values(by=["estado", "ciudad", "nombre_completo"]).reset_index(drop=True).copy()

            for c_txt in ("cedula", "nombre_completo", "celular", "placa", "cenco_base", "estado"):
                if c_txt in df_pz_edit.columns:
                    df_pz_edit[c_txt] = df_pz_edit[c_txt].apply(_limpiar_txt).astype(str)

            ciudades_opts = sorted(
                set(obtener_ciudades_formulario())
                | {_limpiar_txt(v).upper() for v in df_pz_edit["ciudad"].tolist() if _limpiar_txt(v)}
            ) if "ciudad" in df_pz_edit.columns else []
            if "ciudad" in df_pz_edit.columns:
                df_pz_edit["ciudad"] = df_pz_edit["ciudad"].apply(lambda v: _limpiar_txt(v).upper() or None)

            veh_opts = list(VEHICULOS_CATALOGO)
            if "vehiculo" in df_pz_edit.columns:
                for v_ex in df_pz_edit["vehiculo"].tolist():
                    v_c = _limpiar_txt(v_ex)
                    if v_c and v_c not in veh_opts:
                        veh_opts.append(v_c)
                df_pz_edit["vehiculo"] = df_pz_edit["vehiculo"].apply(lambda v: _limpiar_txt(v) or None)

            vinc_opts = ["Fijo / Planta", "Prestación de Servicios"]
            if "vinculacion" in df_pz_edit.columns:
                for v_ex in df_pz_edit["vinculacion"].tolist():
                    v_c = _limpiar_txt(v_ex)
                    if v_c and v_c not in vinc_opts:
                        vinc_opts.append(v_c)
                df_pz_edit["vinculacion"] = df_pz_edit["vinculacion"].apply(lambda v: _limpiar_txt(v) or None)

            st.caption(f"Mostrando **{len(df_pz_edit)}** colaborador(es) en tu regional.")
            ed_ver = st.session_state.get("ed_ver", 0)
            ed_pz = st.data_editor(
                df_pz_edit,
                use_container_width=True,
                hide_index=True,
                disabled=[c for c in ("cedula", "estado") if c in cols_pz],
                column_config={
                    "cedula": st.column_config.TextColumn("Cédula", disabled=True),
                    "nombre_completo": st.column_config.TextColumn("Nombre Completo", required=True),
                    "ciudad": st.column_config.SelectboxColumn("Ciudad", options=ciudades_opts, required=False),
                    "vehiculo": st.column_config.SelectboxColumn("Vehículo", options=veh_opts, required=False),
                    "celular": st.column_config.TextColumn("Celular"),
                    "placa": st.column_config.TextColumn("Placa"),
                    "vinculacion": st.column_config.SelectboxColumn("Vinculación", options=vinc_opts, required=False),
                    "cenco_base": st.column_config.TextColumn("CENCO Base"),
                    "estado": st.column_config.TextColumn("Estado", disabled=True),
                },
                key=f"ed_personal_regional_{ed_ver}_{est_pz}_{solo_inc}_{busq_pz}",
            )

            if st.button("💾 Guardar Cambios en Personal", type="primary", key="btn_guardar_pers_regional"):
                mapa_orig_pz = {
                    _limpiar_txt(ro["cedula"]): ro
                    for _, ro in df_pz_edit.iterrows()
                }
                cambios_p = 0
                errores_p = []
                eventos_p = []
                cols_editables = [c for c in ("nombre_completo", "ciudad", "vehiculo", "celular", "placa", "vinculacion", "cenco_base") if c in cols_pz]

                for _, rn in ed_pz.iterrows():
                    ced_r = _limpiar_txt(rn.get("cedula"))
                    ro = mapa_orig_pz.get(ced_r)
                    if not ced_r or ro is None:
                        continue

                    vals_new = {}
                    vals_old = {}
                    for col_e in cols_editables:
                        v_o_raw = _limpiar_txt(ro.get(col_e))
                        v_n_raw = _limpiar_txt(rn.get(col_e))
                        if col_e == "nombre_completo":
                            v_o = " ".join(v_o_raw.upper().split())
                            v_n = " ".join(v_n_raw.upper().split())
                        elif col_e == "ciudad":
                            v_o = v_o_raw.upper()
                            v_n = v_n_raw.upper()
                        elif col_e == "celular":
                            v_o = "".join(ch for ch in v_o_raw if ch.isdigit())
                            v_n = "".join(ch for ch in v_n_raw if ch.isdigit())
                        elif col_e == "placa":
                            v_o = "".join(ch for ch in v_o_raw.upper() if ch.isalnum())
                            v_n = "".join(ch for ch in v_n_raw.upper() if ch.isalnum())
                        elif col_e == "cenco_base":
                            v_o = v_o_raw.upper()
                            v_n = v_n_raw.upper()
                        else:
                            v_o = v_o_raw
                            v_n = v_n_raw
                        vals_old[col_e] = v_o
                        vals_new[col_e] = v_n

                    if "nombre_completo" in vals_new and not vals_new["nombre_completo"]:
                        errores_p.append(f"Cédula {ced_r}: el nombre completo no puede quedar vacío.")
                        continue

                    campos_mod = {k: vals_new[k] for k in cols_editables if vals_new[k] != vals_old[k]}
                    if not campos_mod:
                        continue

                    payload_upd = {
                        k: (v if v != "" else None)
                        for k, v in campos_mod.items()
                    }
                    ok_p, err_p = actualizar_personal_sb(ced_r, payload_upd)
                    if ok_p:
                        cambios_p += 1
                        eventos_p.append({
                            "modulo": "Personal",
                            "accion": "ACTUALIZAR_PERSONAL",
                            "tabla_afectada": "personal",
                            "registro_id": ced_r,
                            "ciudad": vals_new.get("ciudad") or vals_old.get("ciudad") or "NACIONAL",
                            "descripcion": (
                                f"Actualizó datos de {vals_new.get('nombre_completo') or vals_old.get('nombre_completo')} "
                                f"({ced_r}) en Personal de Mi Regional | Campos: {', '.join(campos_mod.keys())}"
                            ),
                            "detalle_anterior": {k: vals_old[k] for k in campos_mod},
                            "detalle_nuevo": campos_mod,
                        })
                    else:
                        errores_p.append(f"Cédula {ced_r}: {err_p}")

                if errores_p:
                    st.error(" | ".join(errores_p))
                if cambios_p > 0:
                    log_traza_lote(eventos_p)
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("success", f"✅ Se actualizaron los datos de **{cambios_p}** colaborador(es) en tu regional.")
                    st.rerun()
                elif not errores_p:
                    st.info("No se detectaron cambios nuevos para guardar.")
    else:
        st.info("Aún no hay personal registrado en tu regional.")

    st.divider()
    st.markdown("### 🏢 Clientes y CENCOs de Mi Regional")
    st.caption(
        "Haz doble clic en cualquier celda editable para actualizar Cliente, Punto de Venta, Ciudad, Vehículo o Estado "
        "y pulsa **💾 Guardar Cambios en Clientes / CENCOs**. Para agregar un CENCO nuevo usa **🏢 Registrar Nuevo Cliente / CENCO**."
    )
    df_cz = filtrar_df_por_alcance_usuario(st.session_state.get("df_cencos", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
    if not df_cz.empty:
        fc1, fc2 = st.columns([1.6, 1.0])
        busq_cz = fc1.text_input("🔎 Buscar cliente, CENCO, ciudad o sede:", key="altas_busq_c").strip().lower()
        est_cz = fc2.selectbox("Estado:", ["Todos", "Activo", "Inactivo"], key="altas_est_c")
        if est_cz != "Todos":
            df_cz = df_cz[df_cz["estado"] == est_cz]
        if busq_cz:
            df_cz = df_cz[
                df_cz["empresa_cliente"].astype(str).str.lower().str.contains(busq_cz, na=False)
                | df_cz["cenco"].astype(str).str.lower().str.contains(busq_cz, na=False)
                | df_cz["punto_venta"].astype(str).str.lower().str.contains(busq_cz, na=False)
                | df_cz["ciudad"].astype(str).str.lower().str.contains(busq_cz, na=False)
            ]
        cols_cz = [c for c in ["cenco", "empresa_cliente", "punto_venta", "ciudad", "vehiculo", "estado"] if c in df_cz.columns]
        if df_cz.empty:
            st.info("No se encontraron clientes/CENCOs con esos filtros.")
        else:
            df_cz_edit = df_cz[cols_cz].sort_values(by=["ciudad", "empresa_cliente", "punto_venta"]).reset_index(drop=True).copy()
            for col_t in ("cenco", "empresa_cliente", "punto_venta"):
                if col_t in df_cz_edit.columns:
                    df_cz_edit[col_t] = df_cz_edit[col_t].apply(_limpiar_txt).astype(str)

            ciu_cz_opts = sorted(
                set(obtener_ciudades_formulario())
                | {_limpiar_txt(v).upper() for v in df_cz_edit["ciudad"].tolist() if _limpiar_txt(v)}
            ) if "ciudad" in df_cz_edit.columns else []
            if "ciudad" in df_cz_edit.columns:
                df_cz_edit["ciudad"] = df_cz_edit["ciudad"].apply(lambda v: _limpiar_txt(v).upper() or None)

            veh_cz_opts = list(VEHICULOS_CATALOGO)
            if "vehiculo" in df_cz_edit.columns:
                for v_ex in df_cz_edit["vehiculo"].tolist():
                    v_c = _limpiar_txt(v_ex)
                    if v_c and v_c not in veh_cz_opts:
                        veh_cz_opts.append(v_c)
                df_cz_edit["vehiculo"] = df_cz_edit["vehiculo"].apply(lambda v: _limpiar_txt(v) or None)

            if "estado" in df_cz_edit.columns:
                df_cz_edit["estado"] = df_cz_edit["estado"].apply(lambda v: _limpiar_txt(v) or "Activo")

            st.caption(f"Mostrando **{len(df_cz_edit)}** punto(s) / CENCO(s) en tu regional.")
            ed_ver_c = st.session_state.get("ed_ver", 0)
            ed_cz = st.data_editor(
                df_cz_edit,
                use_container_width=True,
                hide_index=True,
                disabled=["cenco"] if "cenco" in cols_cz else [],
                column_config={
                    "cenco": st.column_config.TextColumn("CENCO", disabled=True),
                    "empresa_cliente": st.column_config.TextColumn("Cliente / Empresa", required=True),
                    "punto_venta": st.column_config.TextColumn("Punto de Venta / Sede", required=True),
                    "ciudad": st.column_config.SelectboxColumn("Ciudad", options=ciu_cz_opts, required=True),
                    "vehiculo": st.column_config.SelectboxColumn("Vehículo", options=veh_cz_opts, required=False),
                    "estado": st.column_config.SelectboxColumn("Estado", options=["Activo", "Inactivo"], required=True),
                },
                key=f"ed_cencos_regional_{ed_ver_c}_{est_cz}_{busq_cz}",
            )

            if st.button("💾 Guardar Cambios en Clientes / CENCOs", type="primary", key="btn_guardar_cencos_regional"):
                mapa_orig_cz = {_limpiar_txt(ro["cenco"]): ro for _, ro in df_cz_edit.iterrows()}
                cambios_cz = 0
                errores_cz = []
                eventos_cz = []
                cols_ed_cz = [c for c in ("empresa_cliente", "punto_venta", "ciudad", "vehiculo", "estado") if c in cols_cz]

                for _, rn in ed_cz.iterrows():
                    cc_r = _limpiar_txt(rn.get("cenco"))
                    ro = mapa_orig_cz.get(cc_r)
                    if not cc_r or ro is None:
                        continue

                    vals_o = {}
                    vals_n = {}
                    for col_e in cols_ed_cz:
                        vo_r = _limpiar_txt(ro.get(col_e))
                        vn_r = _limpiar_txt(rn.get(col_e))
                        if col_e in ("punto_venta", "ciudad"):
                            vals_o[col_e] = " ".join(vo_r.upper().split())
                            vals_n[col_e] = " ".join(vn_r.upper().split())
                        elif col_e == "empresa_cliente":
                            vals_o[col_e] = " ".join(vo_r.split())
                            vals_n[col_e] = " ".join(vn_r.split())
                        else:
                            vals_o[col_e] = vo_r
                            vals_n[col_e] = vn_r

                    if not vals_n.get("empresa_cliente") or not vals_n.get("punto_venta"):
                        errores_cz.append(f"CENCO {cc_r}: Cliente y Punto de Venta son obligatorios.")
                        continue

                    campos_mod = {k: vals_n[k] for k in cols_ed_cz if vals_n[k] != vals_o[k]}
                    if not campos_mod:
                        continue

                    ok_c, err_c = actualizar_cenco_sb(cc_r, campos_mod)
                    if ok_c:
                        cambios_cz += 1
                        eventos_cz.append({
                            "modulo": "Clientes y Tarifas",
                            "accion": "ACTUALIZAR_CENCO",
                            "tabla_afectada": "cencos_tarifas",
                            "registro_id": cc_r,
                            "ciudad": vals_n.get("ciudad") or vals_o.get("ciudad") or "NACIONAL",
                            "descripcion": (
                                f"Actualizó CENCO {cc_r} ({vals_n.get('empresa_cliente')} - {vals_n.get('punto_venta')}) "
                                f"desde Mi Regional | Campos: {', '.join(campos_mod.keys())}"
                            ),
                            "detalle_anterior": {k: vals_o[k] for k in campos_mod},
                            "detalle_nuevo": campos_mod,
                        })
                    else:
                        errores_cz.append(f"CENCO {cc_r}: {err_c}")

                if errores_cz:
                    st.error(" | ".join(errores_cz))
                if cambios_cz > 0:
                    log_traza_lote(eventos_cz)
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("success", f"✅ Se actualizaron **{cambios_cz}** cliente(s) / CENCO(s) en tu regional.")
                    st.rerun()
                elif not errores_cz:
                    st.info("No se detectaron cambios nuevos en Clientes / CENCOs.")
    else:
        st.info("Aún no hay clientes/CENCOs registrados en tu regional.")


def render_tab_nomina_estadistica():
    st.subheader("💼 Nómina Interna SERGEM (Totalizado + Al Detalle) y Estadística")
    df_r = st.session_state.get("df_registros", pd.DataFrame()).copy()
    aprob = df_r[df_r["validacion"] == "Aprobado"].copy() if not df_r.empty else pd.DataFrame()
    if aprob.empty:
        st.info("Aún no hay marcaciones aprobadas para liquidar nómina.")
        return

    n1, n2 = st.columns([1.2, 1.2])
    f_jefe_nom = n1.selectbox("👔 Jefe de Zona:", ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"], key="nom_f_jefe")
    aprob = filtrar_df_por_jefe_sel(aprob, f_jefe_nom, col_ciudad="ciudad")
    ciu_n = sorted(aprob["ciudad"].dropna().astype(str).unique().tolist()) if not aprob.empty else []
    f_ciu_nom = n2.selectbox("📍 Ciudad:", ["Todas"] + ciu_n, key="nom_f_ciu")
    if f_ciu_nom != "Todas":
        aprob = aprob[aprob["ciudad"] == f_ciu_nom]

    if aprob.empty:
        st.info("No hay marcaciones aprobadas para el Jefe de Zona / Ciudad seleccionados.")
        return

    aprob["jefe_zona"] = _serie_jefe_df(aprob, col_ciudad="ciudad", usar_col_override=False)
    nom_tot = aprob.groupby(["jefe_zona", "cedula", "mensajero"], as_index=False).agg(
        dias_laborados=("fecha", "nunique"),
        turnos=("id_reg", "count"),
        horas_netas=("horas_netas", lambda s: round(float(s.sum()), 2)),
        he_ordinarias_netas=("horas_extras", lambda s: round(max(0.0, float(s.sum())), 2)),
        faltantes_ord=("horas_extras", lambda s: round(abs(min(0.0, float(s.sum()))), 2)),
        horas_dom_fest=("horas_dom_fest", lambda s: round(float(s.sum()), 2)),
        recargo_nocturno_7pm_6am=("horas_nocturnas", lambda s: round(float(s.sum()), 2)),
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
        file_name=f"NOMINA_SERGEM_{f_jefe_nom}_{hoy_co().strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.markdown("### 📋 1. Nómina Totalizada por Colaborador")
    st.dataframe(nom_tot, use_container_width=True, hide_index=True)

    st.markdown("### 🔎 2. Nómina Al Detalle (Día por Día)")
    sel_m = st.selectbox("Filtrar colaborador:", ["Todos"] + sorted(aprob["mensajero"].unique().tolist()))
    det_v = aprob if sel_m == "Todos" else aprob[aprob["mensajero"] == sel_m]
    st.dataframe(det_v.sort_values(by=["mensajero", "fecha"]), use_container_width=True, hide_index=True)


@st.dialog("👔 Crear Nuevo Jefe de Zona", width="medium")
def dialogo_nuevo_jefe_zona():
    st.caption(
        "Crea la cuenta de acceso de un nuevo Jefe de Zona en `usuarios_sistema` y asígnale sus ciudades o municipios "
        "sin tener que tocar la base de datos. Quedará disponible de inmediato en todos los filtros y asignaciones."
    )
    df_u_all = st.session_state.get("df_usuarios", pd.DataFrame())
    tabla_zonas_ok = st.session_state.get("tabla_zonas_ok", False)
    if not tabla_zonas_ok:
        st.warning(
            "ℹ️ La tabla `public.zonas_ciudades` aún no existe en Supabase. Puedes crear el usuario aquí, "
            "pero ejecuta el script `configurar_jefes_zona_y_asignacion.sql` para guardar y reasignar ciudades dinámicamente."
        )

    c1, c2 = st.columns([1.25, 1])
    nom_j = c1.text_input("Nombre Completo del Jefe de Zona *:", placeholder="Ej. Carlos Andrés Mendoza", key="nj_nom")
    sug_usr = ".".join(_normalizar_ciudad(nom_j).lower().split()[:2]) if _limpiar_txt(nom_j) else ""
    usr_j = c2.text_input("Usuario de ingreso *:", value="", placeholder=sug_usr or "carlos.mendoza", key="nj_usr")
    clave_j = st.text_input("Contraseña inicial *:", type="password", placeholder="Mínimo 4 caracteres", key="nj_pwd")

    todas_ciu = _obtener_todas_ciudades_catalogo()
    ciu_sel = st.multiselect(
        "🗺️ Ciudades / municipios a cargo (opcional — puedes asignarlos ahora o después):",
        options=todas_ciu,
        default=[],
        placeholder="Selecciona una o varias ciudades (ej. IBAGUE)",
        key="nj_cius",
    )
    ciu_extra_txt = st.text_input(
        "➕ Otras ciudades nuevas (opcional, separadas por coma):",
        placeholder="Ej. ESPINAL, MELGAR, FLORENCIA",
        key="nj_cius_extra",
    )

    ciudades_extra = [_normalizar_ciudad(x) for x in ciu_extra_txt.split(",") if _limpiar_txt(x)]
    ciudades_final = sorted({_normalizar_ciudad(x) for x in ciu_sel if _limpiar_txt(x)} | set(ciudades_extra))

    # Detectar ciudades que ya pertenecen a otro Jefe de Zona
    conflictos = []
    if ciudades_final:
        for cn in ciudades_final:
            j_act = resolver_jefe_zona_por_ciudad(cn)
            if j_act != "Sin asignar":
                conflictos.append((cn, j_act))

    confirma_reasignar = True
    if conflictos:
        det_conf = ", ".join(f"**{cn}** (en {ja})" for cn, ja in conflictos)
        st.warning(
            f"⚠️ Las siguientes ciudades ya tienen otro Jefe de Zona asignado: {det_conf}. "
            "Si confirmas la reasignación, pasarán al nuevo Jefe de Zona."
        )
        confirma_reasignar = st.checkbox(
            "Sí, reasignar estas ciudades al nuevo Jefe de Zona",
            value=False,
            key="nj_conf_reasig",
        )

    if st.button("💾 Crear Jefe de Zona", type="primary", use_container_width=True, disabled=not confirma_reasignar, key="nj_btn_save"):
        nom_ok = " ".join(_limpiar_txt(nom_j).split())
        usr_ok = _limpiar_txt(usr_j).lower().replace(" ", "")
        pwd_ok = _limpiar_txt(clave_j)
        jefes_exist_norm = {_normalizar_ciudad(j): j for j in obtener_lista_jefes_zona()}
        usrs_exist = set(df_u_all["usuario"].apply(lambda x: _limpiar_txt(x).lower()).tolist()) if not df_u_all.empty else set()

        if not nom_ok or not usr_ok or len(pwd_ok) < 4:
            st.error("Completa Nombre Completo, Usuario (sin espacios) y Contraseña (mínimo 4 caracteres).")
        elif " " in _limpiar_txt(usr_j):
            st.error("El usuario de ingreso no debe contener espacios (usa punto o guion bajo, ej. carlos.mendoza).")
        elif usr_ok in usrs_exist:
            st.error(f"⚠️ Ya existe un usuario con el login **`{usr_ok}`** en `usuarios_sistema`.")
        elif _normalizar_ciudad(nom_ok) in jefes_exist_norm:
            st.error(f"⚠️ Ya existe un Jefe de Zona llamado **`{jefes_exist_norm[_normalizar_ciudad(nom_ok)]}`**.")
        else:
            fila_u = {
                "rol": "jefe_zona",
                "usuario": usr_ok,
                "clave": pwd_ok,
                "nombre_mostrar": nom_ok,
                "ciudad_asignada": ", ".join(ciudades_final) if ciudades_final else nom_ok,
                "cenco_asignado": "Todos",
                "estado": "Activo",
            }
            ok_u, err_u = insertar_sb("usuarios_sistema", fila_u)
            if not ok_u:
                st.error(f"Error creando usuario en `usuarios_sistema`: {err_u}")
                return

            actor_nom = _limpiar_txt(st.session_state.auth.get("nombre")) or "Sistema"
            ahora_iso = ahora_co().isoformat()
            warn_zc = ""
            if ciudades_final:
                if tabla_zonas_ok:
                    filas_zc = [
                        {
                            "ciudad_norm": cn,
                            "ciudad_nombre": cn,
                            "jefe_zona": nom_ok,
                            "actualizado_por": actor_nom,
                            "actualizado_en": ahora_iso,
                        }
                        for cn in ciudades_final
                    ]
                    ok_z, err_z = upsert_zonas_ciudades_sb(filas_zc)
                    if not ok_z:
                        warn_zc = f" (Aviso: usuario creado, pero falló guardar ciudades en `zonas_ciudades`: {err_z})"
                else:
                    warn_zc = " (Aviso: ejecuta `configurar_jefes_zona_y_asignacion.sql` para persistir ciudades en `zonas_ciudades`.)"

            log_traza(
                modulo="Usuarios Sistema",
                accion="CREAR_JEFE_ZONA",
                tabla_afectada="usuarios_sistema",
                registro_id=usr_ok,
                ciudad=", ".join(ciudades_final) if ciudades_final else "SIN CIUDADES AUN",
                jefe_zona=nom_ok,
                descripcion=(
                    f"Creó Jefe de Zona '{nom_ok}' (usuario: {usr_ok}) "
                    f"| Ciudades: {', '.join(ciudades_final) if ciudades_final else 'Ninguna aún'}"
                ),
                detalle_nuevo={
                    **{k: ("***" if k == "clave" else v) for k, v in fila_u.items()},
                    "ciudades_asignadas": ciudades_final,
                    "ciudades_reasignadas": [c for c, _ in conflictos],
                },
            )
            cargar_todo(False)
            res_txt = f"✅ Jefe de Zona **{nom_ok}** (`{usr_ok}`) creado correctamente"
            if ciudades_final and not warn_zc:
                res_txt += f" con **{len(ciudades_final)} ciudad(es)** asignada(s): {', '.join(ciudades_final)}."
            else:
                res_txt += "." + warn_zc
            st.session_state["flash_msg"] = ("warning" if warn_zc else "success", res_txt)
            st.rerun()


def render_alerta_sin_jefe_zona(rol_actual: str, mostrar_ruta: bool = True):
    """Alerta visible solo para admin_sergem cuando existen colaboradores sin Jefe de Zona asignado."""
    if rol_actual != "admin_sergem":
        return
    df_p = st.session_state.get("df_personal", pd.DataFrame())
    if df_p is None or df_p.empty:
        return
    j_res = _serie_jefe_df(df_p, col_ciudad="ciudad", usar_col_override=True)
    df_sin = df_p[j_res == "Sin asignar"].copy()
    if df_sin.empty:
        return

    n_tot = len(df_sin)
    n_act = int((df_sin["estado"].astype(str) == "Activo").sum()) if "estado" in df_sin.columns else n_tot
    cius_sin = sorted({_limpiar_txt(c).upper() or "(SIN CIUDAD)" for c in df_sin["ciudad"].tolist()}) if "ciudad" in df_sin.columns else []
    muestra = [
        f"{_limpiar_txt(r.get('nombre_completo'))} (`{_limpiar_txt(r.get('cedula'))}` — {_limpiar_txt(r.get('ciudad')).upper() or 'SIN CIUDAD'})"
        for _, r in df_sin.sort_values(by=["estado", "ciudad", "nombre_completo"]).head(5).iterrows()
    ]
    extra = f" y **{n_tot - 5}** más" if n_tot > 5 else ""
    ruta = " Corrígelo en **👥 6. Personal y Usuarios → Base Maestra de Personal** marcando *Solo sin Jefe de Zona*." if mostrar_ruta else ""
    st.warning(
        f"⚠️ Hay **{n_tot} colaborador(es)** sin Jefe de Zona asignado (**{n_act} activo(s)** | ciudades: **{', '.join(cius_sin)}**): "
        f"{', '.join(muestra)}{extra}. Mientras estén `Sin asignar`, ningún Jefe de Zona los verá en su panel.{ruta}"
    )


def render_bloque_zonas_ciudades():
    """Permite al Admin ver, reasignar o agregar ciudades/municipios por Jefe de Zona desde la app."""
    with st.expander("🗺️ Cobertura Regional: Ciudades por Jefe de Zona (`zonas_ciudades`)", expanded=False):
        if not st.session_state.get("tabla_zonas_ok", False):
            st.info(
                "Para gestionar dinámicamente qué ciudades pertenecen a cada Jefe de Zona desde la interfaz, "
                "ejecuta primero el script `configurar_jefes_zona_y_asignacion.sql` en Supabase y pulsa **🔄 Sincronizar Supabase**."
            )
            return

        jefes_disp = obtener_lista_jefes_zona()
        st.caption(
            "Asigna cada ciudad o municipio al Jefe de Zona correspondiente. Todos los módulos (Matriz, Marcaciones, "
            "Digitación Rápida, Prefactura, Nómina y Tarifas) usan esta configuración al instante."
        )
        with st.form("f_add_ciudad_zona"):
            ca1, ca2, ca3 = st.columns([1.4, 1.3, 0.9])
            ciu_new = ca1.text_input("Ciudad / municipio a agregar o reasignar:", placeholder="Ej. IBAGUE, ESPINAL, MELGAR")
            jefe_new = ca2.selectbox("Asignar al Jefe de Zona:", jefes_disp)
            with ca3:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                sub_cz = st.form_submit_button("➕ Guardar Ciudad", type="primary", use_container_width=True)
            if sub_cz:
                cn_ok = _normalizar_ciudad(ciu_new)
                if not cn_ok:
                    st.error("Escribe el nombre de la ciudad o municipio.")
                else:
                    actor_nom = _limpiar_txt(st.session_state.auth.get("nombre")) or "Sistema"
                    ok_z, err_z = upsert_zonas_ciudades_sb([{
                        "ciudad_norm": cn_ok,
                        "ciudad_nombre": cn_ok,
                        "jefe_zona": jefe_new,
                        "actualizado_por": actor_nom,
                        "actualizado_en": ahora_co().isoformat(),
                    }])
                    if ok_z:
                        log_traza(
                            modulo="Usuarios Sistema",
                            accion="ASIGNAR_CIUDAD_ZONA",
                            tabla_afectada="zonas_ciudades",
                            registro_id=cn_ok,
                            ciudad=cn_ok,
                            jefe_zona=jefe_new,
                            descripcion=f"Asignó ciudad {cn_ok} al Jefe de Zona {jefe_new}",
                            detalle_nuevo={"ciudad_norm": cn_ok, "jefe_zona": jefe_new},
                        )
                        cargar_todo(False)
                        st.session_state["flash_msg"] = ("success", f"✅ Ciudad **{cn_ok}** asignada a **{jefe_new}**.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err_z}")

        df_zc = st.session_state.get("df_zonas_ciudades", pd.DataFrame()).copy()
        if df_zc.empty:
            st.info("No hay ciudades registradas en `zonas_ciudades`.")
            return

        fz1, fz2 = st.columns([1.2, 1.8])
        f_jz = fz1.selectbox("Filtrar Jefe de Zona:", ["Todos"] + jefes_disp, key="zc_f_jefe")
        f_bz = fz2.text_input("🔎 Buscar ciudad:", key="zc_f_busq").strip().upper()
        df_zc_v = df_zc.copy()
        df_zc_v["jefe_zona"] = df_zc_v["jefe_zona"].apply(_canonizar_jefe_zona)
        if f_jz != "Todos":
            df_zc_v = df_zc_v[df_zc_v["jefe_zona"] == f_jz]
        if f_bz:
            df_zc_v = df_zc_v[df_zc_v["ciudad_norm"].astype(str).str.contains(f_bz, na=False)]

        df_zc_ed_src = df_zc_v[["ciudad_norm", "ciudad_nombre", "jefe_zona"]].sort_values(by=["jefe_zona", "ciudad_nombre"]).reset_index(drop=True)
        ed_ver = st.session_state.get("ed_ver", 0)
        ed_zc = st.data_editor(
            df_zc_ed_src,
            use_container_width=True,
            hide_index=True,
            disabled=["ciudad_norm", "ciudad_nombre"],
            column_config={
                "ciudad_norm": st.column_config.TextColumn("Código / Clave", disabled=True, width="medium"),
                "ciudad_nombre": st.column_config.TextColumn("Ciudad / Municipio", disabled=True, width="medium"),
                "jefe_zona": st.column_config.SelectboxColumn("Jefe de Zona", options=jefes_disp, required=True, width="large"),
            },
            key=f"ed_zonas_ciudades_{ed_ver}_{f_jz}_{f_bz}",
        )
        if st.button("💾 Guardar Cambios en Ciudades / Zonas", type="primary", key="btn_save_zc"):
            mapa_orig_zc = {_limpiar_txt(ro["ciudad_norm"]): _limpiar_txt(ro["jefe_zona"]) for _, ro in df_zc_ed_src.iterrows()}
            actor_nom = _limpiar_txt(st.session_state.auth.get("nombre")) or "Sistema"
            ahora_iso = ahora_co().isoformat()
            filas_upd = []
            evs_zc = []
            for _, rn in ed_zc.iterrows():
                cn = _limpiar_txt(rn["ciudad_norm"])
                j_old = mapa_orig_zc.get(cn, "")
                j_new = _canonizar_jefe_zona(rn["jefe_zona"])
                if j_new and j_new != j_old:
                    filas_upd.append({
                        "ciudad_norm": cn,
                        "ciudad_nombre": cn,
                        "jefe_zona": j_new,
                        "actualizado_por": actor_nom,
                        "actualizado_en": ahora_iso,
                    })
                    evs_zc.append({
                        "modulo": "Usuarios Sistema",
                        "accion": "ASIGNAR_CIUDAD_ZONA",
                        "tabla_afectada": "zonas_ciudades",
                        "registro_id": cn,
                        "ciudad": cn,
                        "jefe_zona": j_new,
                        "descripcion": f"Reasignó ciudad {cn} de '{j_old}' a '{j_new}'",
                        "detalle_anterior": {"jefe_zona": j_old},
                        "detalle_nuevo": {"jefe_zona": j_new},
                    })
            if not filas_upd:
                st.info("No se detectaron cambios en la asignación de ciudades.")
            else:
                ok_z, err_z = upsert_zonas_ciudades_sb(filas_upd)
                if ok_z:
                    log_traza_lote(evs_zc)
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("success", f"✅ Se actualizaron **{len(filas_upd)} ciudad(es)** en Cobertura Regional.")
                    st.rerun()
                else:
                    st.error(f"Error: {err_z}")


def render_tab_personal_y_usuarios():
    mostrar_flash()
    st.subheader("👥 Personal Operativo y Usuarios del Sistema")

    ba_p1, ba_p2, ba_p3, ba_p4 = st.columns([1.15, 1.25, 1.2, 1.15])
    if ba_p1.button("👤 + Nuevo Trabajador", type="primary", use_container_width=True, key="btn_adm_new_trab"):
        dialogo_nuevo_trabajador()
    if ba_p2.button("🔄 Retirar / Reactivar Trabajador", use_container_width=True, key="btn_adm_ret_reing"):
        dialogo_gestion_estado_trabajador()
    if ba_p3.button("🏢 + Nuevo Cliente / CENCO", use_container_width=True, key="btn_adm_new_cli"):
        dialogo_nuevo_cliente()
    if ba_p4.button("👔 + Nuevo Jefe de Zona", type="primary", use_container_width=True, key="btn_adm_new_jefe"):
        dialogo_nuevo_jefe_zona()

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
                usr_v = _limpiar_txt(r.get("usuario")).lower()
                clave_v = _limpiar_txt(r.get("clave"))
                nom_v = _limpiar_txt(r.get("nombre_mostrar"))
                rol_v = _limpiar_txt(r.get("rol"))
                if not usr_v or not clave_v or not rol_v:
                    continue
                filas_u.append({
                    "rol": rol_v,
                    "usuario": usr_v,
                    "clave": clave_v,
                    "nombre_mostrar": nom_v or usr_v,
                    "ciudad_asignada": _limpiar_txt(r.get("ciudad_asignada")) or "Todas",
                    "cenco_asignado": _limpiar_txt(r.get("cenco_asignado")) or "Todos",
                    "estado": _limpiar_txt(r.get("estado")) or "Activo",
                })
            if not filas_u:
                st.warning("Completa al menos rol, usuario y clave en las filas que deseas guardar.")
            else:
                mapa_orig_u = {
                    _limpiar_txt(ru["usuario"]).lower(): ru
                    for _, ru in df_u.iterrows()
                } if not df_u.empty else {}
                eventos_u = []
                for fu in filas_u:
                    ou = mapa_orig_u.get(fu["usuario"])
                    safe_new = {k: ("***" if k == "clave" else v) for k, v in fu.items()}
                    if ou is None:
                        eventos_u.append({
                            "modulo": "Usuarios Sistema",
                            "accion": "CREAR_USUARIO",
                            "tabla_afectada": "usuarios_sistema",
                            "registro_id": fu["usuario"],
                            "ciudad": fu["ciudad_asignada"],
                            "descripcion": f"Creó usuario '{fu['usuario']}' ({fu['rol']} - {fu['nombre_mostrar']})",
                            "detalle_nuevo": safe_new,
                        })
                    else:
                        cols_cmp_u = ("rol", "clave", "nombre_mostrar", "ciudad_asignada", "cenco_asignado", "estado")
                        cambio_u = any(_limpiar_txt(fu[k]) != _limpiar_txt(ou.get(k)) for k in cols_cmp_u)
                        if cambio_u:
                            safe_old = {k: ("***" if k == "clave" else _limpiar_txt(ou.get(k))) for k in cols_cmp_u}
                            eventos_u.append({
                                "modulo": "Usuarios Sistema",
                                "accion": "ACTUALIZAR_USUARIO",
                                "tabla_afectada": "usuarios_sistema",
                                "registro_id": fu["usuario"],
                                "ciudad": fu["ciudad_asignada"],
                                "descripcion": f"Actualizó usuario '{fu['usuario']}' ({fu['rol']} - {fu['estado']})",
                                "detalle_anterior": safe_old,
                                "detalle_nuevo": {**safe_new, "clave_modificada": _limpiar_txt(fu["clave"]) != _limpiar_txt(ou.get("clave"))},
                            })

                ok, err = upsert_sb("usuarios_sistema", filas_u, on_conflict="usuario")
                if ok:
                    log_traza_lote(eventos_u)
                    cargar_todo(False)
                    st.session_state["flash_msg"] = ("success", "✅ Usuarios actualizados en Supabase.")
                    st.rerun()
                else:
                    st.error(f"Error: {err}")

    with st.expander("➕ Alta / Actualización Rápida de Colaborador (`personal`)", expanded=False):
        with st.form("f_alta_pers_adm"):
            p1, p2, p3 = st.columns(3)
            ced_p = p1.text_input("Cédula (sin puntos):")
            pin_p = p2.text_input("PIN (4 dígitos, opcional):")
            nom_p = p3.text_input("Nombre Completo:")
            p4, p5, p6, p7 = st.columns(4)
            ciu_p = p4.text_input("Ciudad:", value="SANTIAGO DE CALI")
            veh_p = p5.selectbox("Vehículo:", VEHICULOS_CATALOGO)
            cel_p = p6.text_input("Celular:")
            pla_p = p7.text_input("Placa:")
            if st.session_state.get("col_jefe_pers_ok", False):
                p8, p9, p10, p11 = st.columns(4)
                vinc_p = p8.selectbox("Vinculación:", ["Fijo / Planta", "Prestación de Servicios"])
                cc_p = p9.text_input("CENCO Base:")
                est_p = p10.selectbox("Estado:", ["Activo", "Liquidado / Retirado", "Inactivo"])
                jef_adm_p = p11.selectbox("Jefe de Zona:", ["(Según ciudad)"] + obtener_lista_jefes_zona())
            else:
                p8, p9, p10 = st.columns(3)
                vinc_p = p8.selectbox("Vinculación:", ["Fijo / Planta", "Prestación de Servicios"])
                cc_p = p9.text_input("CENCO Base:")
                est_p = p10.selectbox("Estado:", ["Activo", "Liquidado / Retirado", "Inactivo"])
                jef_adm_p = "(Según ciudad)"
            if st.form_submit_button("💾 Guardar / Actualizar Colaborador", type="primary", use_container_width=True):
                ced_ok = _limpiar_txt(ced_p.replace(".", ""))
                nom_ok = _limpiar_txt(nom_p).upper()
                if not ced_ok or not nom_ok:
                    st.error("Cédula y Nombre Completo son obligatorios.")
                else:
                    df_p_prev = st.session_state.get("df_personal", pd.DataFrame())
                    reg_prev = None
                    if not df_p_prev.empty:
                        mp_prev = df_p_prev[df_p_prev["cedula"].apply(_limpiar_txt) == ced_ok]
                        if not mp_prev.empty:
                            reg_prev = mp_prev.iloc[0]

                    est_prev = _limpiar_txt(reg_prev.get("estado")) if reg_prev is not None else ""
                    if reg_prev is not None and est_prev != "Activo" and est_p == "Activo":
                        st.warning(
                            f"⚠️ La cédula **{ced_ok}** ({_limpiar_txt(reg_prev.get('nombre_completo'))}) ya existe como **{est_prev}**. "
                            "Para no perder su trazabilidad ni crear duplicados, reactívala usando el botón "
                            "**🔄 Retirar / Reactivar Trabajador** (esto limpia su fecha de corte y registra el reingreso)."
                        )
                    else:
                        pin_ok = (_limpiar_txt(pin_p) or ced_ok[-4:]).zfill(4)
                        fila_adm_p = {
                            "cedula": ced_ok,
                            "pin": pin_ok,
                            "nombre_completo": nom_ok,
                            "celular": _limpiar_txt(cel_p) or None,
                            "placa": _limpiar_txt(pla_p).upper() or None,
                            "vehiculo": veh_p,
                            "vinculacion": vinc_p,
                            "ciudad": _limpiar_txt(ciu_p).upper() or "SANTIAGO DE CALI",
                            "cenco_base": _limpiar_txt(cc_p) or None,
                            "estado": est_p,
                        }
                        if st.session_state.get("col_jefe_pers_ok", False):
                            fila_adm_p["jefe_zona"] = None if jef_adm_p == "(Según ciudad)" else jef_adm_p
                        ok, err = upsert_sb("personal", [fila_adm_p], on_conflict="cedula")
                        if ok:
                            acc_p = "ACTUALIZAR_PERSONAL" if reg_prev is not None else "CREAR_PERSONAL"
                            det_ant_p = (
                                {
                                    "nombre_completo": _limpiar_txt(reg_prev.get("nombre_completo")),
                                    "ciudad": _limpiar_txt(reg_prev.get("ciudad")),
                                    "vehiculo": _limpiar_txt(reg_prev.get("vehiculo")),
                                    "vinculacion": _limpiar_txt(reg_prev.get("vinculacion")),
                                    "cenco_base": _limpiar_txt(reg_prev.get("cenco_base")),
                                    "estado": _limpiar_txt(reg_prev.get("estado")),
                                }
                                if reg_prev is not None else None
                            )
                            log_traza(
                                modulo="Personal",
                                accion=acc_p,
                                tabla_afectada="personal",
                                registro_id=ced_ok,
                                ciudad=fila_adm_p["ciudad"],
                                descripcion=f"{'Actualizó' if reg_prev is not None else 'Creó'} colaborador {nom_ok} ({ced_ok}) desde panel Admin | Estado: {est_p}",
                                detalle_anterior=det_ant_p,
                                detalle_nuevo={k: v for k, v in fila_adm_p.items() if k != "pin"},
                            )
                            cargar_todo(False)
                            st.session_state["flash_msg"] = ("success", f"✅ Colaborador {nom_ok} guardado (PIN `{pin_ok}`).")
                            st.rerun()
                        else:
                            st.error(f"Error: {err}")

    render_bloque_zonas_ciudades()
    render_bloque_pendientes_malla(contexto_key="admin", expanded_default=False)
    st.markdown("### 👷 Base Maestra de Personal (`personal`)")
    render_alerta_sin_jefe_zona(_limpiar_txt(st.session_state.auth.get("rol")).lower(), mostrar_ruta=False)
    df_p_all = st.session_state.get("df_personal", pd.DataFrame()).copy()
    if not df_p_all.empty:
        col_jefe_pers_ok = st.session_state.get("col_jefe_pers_ok", False)
        df_p_all["jefe_zona"] = _serie_jefe_df(df_p_all, col_ciudad="ciudad", usar_col_override=True)
        jefes_lista_act = obtener_lista_jefes_zona()
        fp1, fp2, fp3, fp4, fp5 = st.columns([1.1, 0.95, 0.95, 1.3, 1.0])
        f_j_p = fp1.selectbox("👔 Jefe de Zona:", ["Todos"] + jefes_lista_act + ["Sin asignar"], key="pers_f_jefe")
        df_pv = filtrar_df_por_jefe_sel(df_p_all, f_j_p, col_ciudad="ciudad")
        f_c_p = fp2.selectbox("📍 Ciudad:", ["Todas"] + sorted(df_pv["ciudad"].dropna().astype(str).unique().tolist()), key="pers_f_ciu")
        f_e_p = fp3.selectbox("📋 Estado:", ["Todos", "Activo", "Liquidado / Retirado", "Inactivo"], key="pers_f_est")
        f_b_p = fp4.text_input("🔎 Buscar por Nombre / Cédula:", key="pers_f_busq").strip().lower()
        with fp5:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            solo_sin_jz = st.checkbox("⚠️ Solo sin Jefe", value=False, key="pers_solo_sin_jz")
        if f_c_p != "Todas":
            df_pv = df_pv[df_pv["ciudad"] == f_c_p]
        if f_e_p != "Todos":
            df_pv = df_pv[df_pv["estado"] == f_e_p]
        if solo_sin_jz:
            df_pv = df_pv[df_pv["jefe_zona"] == "Sin asignar"]
        if f_b_p:
            df_pv = df_pv[
                df_pv["nombre_completo"].astype(str).str.lower().str.contains(f_b_p, na=False)
                | df_pv["cedula"].astype(str).str.lower().str.contains(f_b_p, na=False)
            ]

        if df_pv.empty:
            if solo_sin_jz:
                st.success("✅ Todos los colaboradores coinciden con los filtros y **tienen Jefe de Zona asignado** (0 pendientes).")
            else:
                st.info("No se encontraron colaboradores que coincidan con esos filtros.")
        else:
            orden_pref = [
                "cedula", "nombre_completo", "ciudad", "jefe_zona", "estado", "dia_descanso",
                "vehiculo", "vinculacion", "cenco_base", "celular", "placa", "pin",
                "fecha_ingreso", "fecha_corte", "id", "creado_en",
            ]
            cols_mostrar = [c for c in orden_pref if c in df_pv.columns] + [c for c in df_pv.columns if c not in orden_pref]
            df_pv_edit = df_pv[cols_mostrar].sort_values(by=["jefe_zona", "ciudad", "nombre_completo"]).reset_index(drop=True).copy()
            col_corte_nombre = "fecha_retiro" if "fecha_retiro" in cols_mostrar else ("fecha_corte" if "fecha_corte" in cols_mostrar else None)
            if col_corte_nombre:
                df_pv_edit[col_corte_nombre] = df_pv_edit[col_corte_nombre].apply(_a_date_obj_seguro)
            opciones_jefe_ed = ["Sin asignar"] + jefes_lista_act
            cols_editables_adm = []
            if col_jefe_pers_ok:
                cols_editables_adm.append("jefe_zona")
            if col_corte_nombre:
                cols_editables_adm.append(col_corte_nombre)

            st.caption(
                f"Mostrando **{len(df_pv_edit)}** de **{len(df_p_all)}** colaboradores registrados. "
                "Haz doble clic en **`jefe_zona`** para asignar/cambiar el Jefe de Zona "
                "(si vuelves a elegir `Sin asignar`, heredará el jefe de su ciudad si esta tiene uno) "
                + (f"o en **`{col_corte_nombre}`** para corregir el último día laborado de personal retirado/inactivo, " if col_corte_nombre else "")
                + "y pulsa **💾 Guardar Cambios (Jefe / Corte)**."
            )
            if not col_jefe_pers_ok:
                st.info(
                    "ℹ️ Para guardar el campo `jefe_zona` directamente desde esta tabla, ejecuta primero el script "
                    "`configurar_jefes_zona_y_asignacion.sql` en Supabase y pulsa **🔄 Sincronizar Supabase**."
                )

            col_cfg_adm = {
                "jefe_zona": st.column_config.SelectboxColumn(
                    "jefe_zona",
                    options=opciones_jefe_ed,
                    required=True,
                    help="Selecciona el Jefe de Zona responsable de este colaborador.",
                    width="medium",
                ),
            }
            if col_corte_nombre:
                col_cfg_adm[col_corte_nombre] = st.column_config.DateColumn(
                    col_corte_nombre,
                    format="YYYY-MM-DD",
                    help="Último día laborado (solo para personal retirado/inactivo). En la Matriz se muestra hasta esta fecha.",
                    width="medium",
                )

            ed_ver = st.session_state.get("ed_ver", 0)
            ed_pv = st.data_editor(
                df_pv_edit,
                use_container_width=True,
                hide_index=True,
                disabled=[c for c in cols_mostrar if c not in cols_editables_adm],
                column_config=col_cfg_adm,
                key=f"ed_base_personal_adm_{ed_ver}_{f_j_p}_{f_c_p}_{f_e_p}_{f_b_p}_{solo_sin_jz}",
            )

            cb_z1, cb_z2 = st.columns([2.2, 1.1])
            asignar_ciu_auto = cb_z1.checkbox(
                "🗺️ Si la ciudad no tiene Jefe de Zona aún (ej. IBAGUE), asignarla también en Cobertura Regional (`zonas_ciudades`)",
                value=True,
                key="chk_auto_asignar_ciu_jz",
                disabled=not (col_jefe_pers_ok and st.session_state.get("tabla_zonas_ok", False)),
            )
            if cb_z2.button(
                "💾 Guardar Cambios (Jefe / Corte)",
                type="primary",
                use_container_width=True,
                key="btn_guardar_jefe_pers_adm",
                disabled=not cols_editables_adm,
            ):
                mapa_orig_jp = {
                    _limpiar_txt(ro["cedula"]): (
                        _limpiar_txt(ro["jefe_zona"]),
                        _a_fecha_str_segura(ro[col_corte_nombre]) if col_corte_nombre else "",
                        _limpiar_txt(ro.get("estado")),
                        _limpiar_txt(ro.get("ciudad")).upper(),
                        _limpiar_txt(ro.get("nombre_completo")),
                    )
                    for _, ro in df_pv_edit.iterrows()
                }
                cambios_jp = 0
                errores_jp = []
                eventos_jp = []
                ciudades_auto_map: dict[str, set[str]] = {}

                for _, rn in ed_pv.iterrows():
                    ced_r = _limpiar_txt(rn.get("cedula"))
                    if not ced_r or ced_r not in mapa_orig_jp:
                        continue
                    j_old, fc_old, est_r, ciu_r, nom_r = mapa_orig_jp[ced_r]
                    j_new = (_canonizar_jefe_zona(rn.get("jefe_zona")) or "Sin asignar") if col_jefe_pers_ok else j_old
                    fc_new = _a_fecha_str_segura(rn.get(col_corte_nombre)) if col_corte_nombre else fc_old

                    cambio_j = col_jefe_pers_ok and (j_new != j_old)
                    cambio_fc = bool(col_corte_nombre) and (fc_new != fc_old)
                    if not cambio_j and not cambio_fc:
                        continue

                    if cambio_fc and est_r == "Activo" and fc_new:
                        errores_jp.append(
                            f"Cédula {ced_r} ({nom_r}): está Activo; para fijarle fecha de corte usa el botón Retirar / Reactivar Trabajador."
                        )
                        if not cambio_j:
                            continue
                        cambio_fc = False

                    payload_upd = {}
                    det_ant_u = {}
                    det_new_u = {}
                    desc_partes = []
                    if cambio_j:
                        payload_upd["jefe_zona"] = None if j_new == "Sin asignar" else j_new
                        det_ant_u["jefe_zona"] = j_old
                        det_new_u["jefe_zona"] = j_new
                        desc_partes.append(f"Jefe '{j_old}' → '{j_new}'")
                    if cambio_fc and col_corte_nombre:
                        payload_upd[col_corte_nombre] = fc_new or None
                        det_ant_u[col_corte_nombre] = fc_old
                        det_new_u[col_corte_nombre] = fc_new
                        desc_partes.append(f"Corte '{fc_old or 'vacío'}' → '{fc_new or 'vacío'}'")

                    ok_j, err_j = actualizar_personal_sb(ced_r, payload_upd)
                    if ok_j:
                        cambios_jp += 1
                        eventos_jp.append({
                            "modulo": "Personal",
                            "accion": "ASIGNAR_JEFE_ZONA" if (cambio_j and not cambio_fc) else "ACTUALIZAR_PERSONAL",
                            "tabla_afectada": "personal",
                            "registro_id": ced_r,
                            "ciudad": ciu_r or "NACIONAL",
                            "jefe_zona": j_new if j_new != "Sin asignar" else "Nacional",
                            "descripcion": f"Actualizó {nom_r} ({ced_r} — {ciu_r}): {' | '.join(desc_partes)}",
                            "detalle_anterior": det_ant_u,
                            "detalle_nuevo": det_new_u,
                        })
                        if cambio_j and asignar_ciu_auto and j_new != "Sin asignar" and ciu_r:
                            ciu_n = _normalizar_ciudad(ciu_r)
                            if ciu_n and resolver_jefe_zona_por_ciudad(ciu_n) == "Sin asignar":
                                ciudades_auto_map.setdefault(ciu_n, set()).add(j_new)
                    else:
                        errores_jp.append(f"Cédula {ced_r} ({nom_r}): {err_j}")

                cius_guardadas = []
                cius_conflicto = []
                if asignar_ciu_auto and st.session_state.get("tabla_zonas_ok", False) and ciudades_auto_map:
                    actor_nom = _limpiar_txt(st.session_state.auth.get("nombre")) or "Sistema"
                    ahora_iso = ahora_co().isoformat()
                    filas_zc_auto = []
                    for ciu_n, jefes_set in ciudades_auto_map.items():
                        if len(jefes_set) == 1:
                            j_uni = next(iter(jefes_set))
                            filas_zc_auto.append({
                                "ciudad_norm": ciu_n,
                                "ciudad_nombre": ciu_n,
                                "jefe_zona": j_uni,
                                "actualizado_por": actor_nom,
                                "actualizado_en": ahora_iso,
                            })
                            cius_guardadas.append(f"{ciu_n} → {j_uni}")
                            eventos_jp.append({
                                "modulo": "Usuarios Sistema",
                                "accion": "ASIGNAR_CIUDAD_ZONA",
                                "tabla_afectada": "zonas_ciudades",
                                "registro_id": ciu_n,
                                "ciudad": ciu_n,
                                "jefe_zona": j_uni,
                                "descripcion": f"Asignó automáticamente ciudad sin dueño {ciu_n} al Jefe de Zona {j_uni}",
                                "detalle_nuevo": {"ciudad_norm": ciu_n, "jefe_zona": j_uni},
                            })
                        else:
                            cius_conflicto.append(f"{ciu_n} (elegiste varios jefes distintos)")
                    if filas_zc_auto:
                        ok_za, err_za = upsert_zonas_ciudades_sb(filas_zc_auto)
                        if not ok_za:
                            errores_jp.append(f"Error guardando ciudades automáticas: {err_za}")
                            cius_guardadas = []

                if errores_jp:
                    st.error(" | ".join(errores_jp))
                if cambios_jp > 0:
                    log_traza_lote(eventos_jp)
                    cargar_todo(False)
                    msg_ok = f"✅ Se actualizaron **{cambios_jp}** colaborador(es) en Base Maestra de Personal."
                    if cius_guardadas:
                        msg_ok += f" También se asignó la cobertura regional: **{', '.join(cius_guardadas)}**."
                    if cius_conflicto:
                        msg_ok += f" (No se asignó automáticamente la ciudad {', '.join(cius_conflicto)}.)"
                    st.session_state["flash_msg"] = ("warning" if (errores_jp or cius_conflicto) else "success", msg_ok)
                    st.rerun()
                elif not errores_jp:
                    st.info("No se detectaron cambios nuevos en `jefe_zona` ni en `fecha_corte`.")
    else:
        st.info("Sin registros en `personal`.")


def render_tab_tarifas():
    mostrar_flash()
    st.subheader("💲 Matriz de Centros de Costo, Tarifas y Jornada Base")
    c_t1, c_t2 = st.columns([1, 1.4])
    st.session_state.jornada_base = c_t1.number_input(
        "Jornada Productiva Base (horas/día):", min_value=4.0, max_value=12.0,
        value=float(st.session_state.jornada_base), step=0.5,
    )
    f_jefe_tar = c_t2.selectbox("👔 Filtrar CENCOs por Jefe de Zona:", ["Todos"] + obtener_lista_jefes_zona() + ["Sin asignar"], key="tar_f_jefe")

    df_c_all = st.session_state.get("df_cencos", pd.DataFrame())
    df_c = filtrar_df_por_jefe_sel(df_c_all, f_jefe_tar, col_ciudad="ciudad")
    ed_ver = st.session_state.get("ed_ver", 0)
    cols_c = ["empresa_cliente", "cenco", "punto_venta", "ciudad", "vehiculo", "tarifa_dia", "valor_hora_extra", "tarifa_fija_dom_fest", "valor_hora_recargo_df", "valor_hora_base", "estado"]
    ed_c = st.data_editor(
        df_c[cols_c] if not df_c.empty else pd.DataFrame(columns=cols_c),
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "vehiculo": st.column_config.SelectboxColumn("vehiculo", options=VEHICULOS_CATALOGO, required=True),
            "estado": st.column_config.SelectboxColumn("estado", options=["Activo", "Inactivo"], required=True),
        },
        key=f"ed_cencos_tar_{f_jefe_tar}_{ed_ver}",
    )
    if st.button("💾 Guardar Tarifas y CENCOs", type="primary"):
        filas_c = []
        for _, r in ed_c.iterrows():
            cc_v = _limpiar_txt(r.get("cenco"))
            emp_v = _limpiar_txt(r.get("empresa_cliente"))
            pv_v = _limpiar_txt(r.get("punto_venta"))
            ciu_v = _limpiar_txt(r.get("ciudad")).upper()
            if not cc_v or not emp_v or not pv_v:
                continue
            filas_c.append({
                "empresa_cliente": emp_v,
                "cenco": cc_v,
                "punto_venta": pv_v,
                "ciudad": ciu_v or "NACIONAL",
                "vehiculo": _limpiar_txt(r.get("vehiculo")) or "Moto",
                "tarifa_dia": _limpiar_float(r.get("tarifa_dia"), 0.0),
                "valor_hora_extra": _limpiar_float(r.get("valor_hora_extra"), 0.0),
                "tarifa_fija_dom_fest": _limpiar_float(r.get("tarifa_fija_dom_fest"), 0.0),
                "valor_hora_recargo_df": _limpiar_float(r.get("valor_hora_recargo_df"), 0.0),
                "valor_hora_base": _limpiar_float(r.get("valor_hora_base"), 0.0),
                "estado": _limpiar_txt(r.get("estado")) or "Activo",
            })
        if not filas_c:
            st.warning("Completa al menos Cliente, CENCO y Punto de Venta.")
        else:
            mapa_orig_c = {
                _limpiar_txt(rc["cenco"]): rc
                for _, rc in df_c_all.iterrows()
            } if not df_c_all.empty else {}
            eventos_c = []
            cols_cmp_c = (
                "empresa_cliente", "punto_venta", "ciudad", "vehiculo",
                "tarifa_dia", "valor_hora_extra", "tarifa_fija_dom_fest",
                "valor_hora_recargo_df", "valor_hora_base", "estado",
            )
            for fc in filas_c:
                oc = mapa_orig_c.get(fc["cenco"])
                if oc is None:
                    eventos_c.append({
                        "modulo": "Clientes y Tarifas",
                        "accion": "CREAR_CENCO",
                        "tabla_afectada": "cencos_tarifas",
                        "registro_id": fc["cenco"],
                        "ciudad": fc["ciudad"],
                        "descripcion": f"Creó CENCO {fc['cenco']} ({fc['empresa_cliente']} - {fc['punto_venta']})",
                        "detalle_nuevo": fc,
                    })
                else:
                    cambio_c = any(
                        (_limpiar_float(fc[k]) != _limpiar_float(oc.get(k)) if ("tarifa" in k or "valor_" in k) else _limpiar_txt(fc[k]) != _limpiar_txt(oc.get(k)))
                        for k in cols_cmp_c
                    )
                    if cambio_c:
                        eventos_c.append({
                            "modulo": "Clientes y Tarifas",
                            "accion": "ACTUALIZAR_TARIFA",
                            "tabla_afectada": "cencos_tarifas",
                            "registro_id": fc["cenco"],
                            "ciudad": fc["ciudad"],
                            "descripcion": f"Actualizó tarifas/datos del CENCO {fc['cenco']} ({fc['punto_venta']})",
                            "detalle_anterior": {k: oc.get(k) for k in cols_cmp_c},
                            "detalle_nuevo": fc,
                        })

            ok, err = upsert_sb("cencos_tarifas", filas_c, on_conflict="cenco")
            if ok:
                log_traza_lote(eventos_c)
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
    ciudades_perm_usr = obtener_ciudades_permitidas_usuario()

    with st.sidebar:
        if RUTA_LOGO:
            st.image(str(RUTA_LOGO), use_container_width=True)
        st.markdown(f"### 👤 {st.session_state.auth['nombre']}")
        st.caption(f"Rol: `{rol_actual}` | Sync: {st.session_state.get('ultima_sincro', '-')} (CO)")
        if ciudades_perm_usr is not None and rol_actual == "jefe_zona":
            st.caption(f"🗺️ Alcance: **{len(ciudades_perm_usr)} municipios/ciudades** de tu regional")
        if st.button("🔄 Sincronizar Supabase", use_container_width=True):
            cargar_todo(True)
            st.rerun()
        if st.button("🚪 Cerrar Sesión", use_container_width=True):
            log_traza(
                modulo="Sesión",
                accion="LOGOUT",
                tabla_afectada="sesion",
                registro_id=st.session_state.auth.get("usuario") or st.session_state.auth.get("cedula"),
                ciudad=st.session_state.auth.get("ciudad"),
                descripcion=f"Cierre de sesión ({rol_actual}) — {st.session_state.auth['nombre']}",
            )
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
        render_tab_marcaciones()

    elif rol_actual == "auditor_cliente":
        st.markdown(
            f'<div class="role-strip">👨‍💼 <b>Auditoría Cliente ({html.escape(st.session_state.auth["nombre"])})</b> — Revisión de prefactura, glosas y respaldo horario.</div>',
            unsafe_allow_html=True,
        )
        df_r_aud = filtrar_df_por_alcance_usuario(st.session_state.get("df_registros", pd.DataFrame()), col_ciudad="ciudad", col_cenco="cenco")
        df_p_aud = filtrar_df_por_alcance_usuario(st.session_state.get("df_personal", pd.DataFrame()), col_ciudad="ciudad", col_cenco=None)
        df_pf_aud = construir_prefactura_desde_aprobados(
            df_r_aud,
            st.session_state.get("df_cencos", pd.DataFrame()),
            st.session_state.get("df_glosas", pd.DataFrame()),
        )
        render_kpis_gerenciales(df_pf_aud, df_p_aud)
        ta1, ta2 = st.tabs(["📊 1. Revisión de Prefactura y Autorización", "📋 2. Respaldo de Marcaciones (Solo Lectura)"])
        with ta1:
            render_tab_prefactura(modo_auditor=True)
        with ta2:
            df_bit = df_r_aud.copy()
            if "horas_nocturnas" in df_bit.columns:
                df_bit = df_bit.drop(columns=["horas_nocturnas"])
            st.dataframe(df_bit.sort_values(by="fecha", ascending=False) if not df_bit.empty else df_bit, use_container_width=True, hide_index=True)

    elif rol_actual == "jefe_zona":
        t1, t2, t3, t4 = st.tabs([
            "🗓️ 1. Matriz de Turnos",
            "✅ 2. Marcaciones Diarias",
            "⚡ 3. Digitación Rápida",
            "➕ 4. Mi Personal y Clientes",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_marcaciones()
        with t3:
            render_tab_digitacion_rapida()
        with t4:
            render_tab_altas_zona()

    else:
        if not st.session_state.modo_compacto:
            df_pf_adm = construir_prefactura_desde_aprobados(
                st.session_state.get("df_registros", pd.DataFrame()),
                st.session_state.get("df_cencos", pd.DataFrame()),
                st.session_state.get("df_glosas", pd.DataFrame()),
            )
            render_kpis_gerenciales(df_pf_adm)

        t1, t2, t3, t4, t5, t6, t7, t8 = st.tabs([
            "🗓️ 1. Matriz de Turnos",
            "📊 2. Prefactura y Glosas",
            "✅ 3. Marcaciones Diarias",
            "⚡ 4. Digitación Rápida",
            "💼 5. Nómina y Estadística",
            "👥 6. Personal y Usuarios",
            "💲 7. Tarifas y Jornada",
            "🕵️ 8. Trazabilidad y Auditoría",
        ])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_prefactura(modo_auditor=False)
        with t3:
            render_tab_marcaciones()
        with t4:
            render_tab_digitacion_rapida()
        with t5:
            render_tab_nomina_estadistica()
        with t6:
            render_tab_personal_y_usuarios()
        with t7:
            render_tab_tarifas()
        with t8:
            if rol_actual == "admin_sergem":
                render_tab_trazabilidad(
                    sb=obtener_sb(),
                    hoy_co_fn=hoy_co,
                    jefes_zona_lista=obtener_lista_jefes_zona(),
                    generar_excel_fn=generar_excel_estilizado,
                )
