import pandas as pd
import streamlit as st

from config import (
    CIUDADES_CANONICAS_ZONA,
    SUBZONAS_ALIAS,
    ZONAS_JEFE_ZONA,
    _limpiar_txt,
    _normalizar_ciudad,
)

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

