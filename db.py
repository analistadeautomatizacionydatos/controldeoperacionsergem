from datetime import datetime
import pandas as pd
import streamlit as st
from supabase import Client, create_client

from config import (
    _limpiar_txt,
    _normalizar_df_cargado,
    ahora_co,
)
from trazabilidad import (
    construir_evento_trazabilidad,
    insertar_trazabilidad_lote,
)
from zonas import resolver_jefe_zona_por_ciudad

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


