import json
from datetime import date, datetime, time, timedelta
from typing import Any, Callable

import pandas as pd
import streamlit as st

MODULOS_TRAZA = [
    "Sesión",
    "Malla de Turnos",
    "Marcaciones",
    "Digitación Rápida",
    "Prefactura y Glosas",
    "Cortes Quincenales",
    "Personal",
    "Clientes y Tarifas",
    "Usuarios Sistema",
]


def _sanitizar_json(obj: Any) -> Any:
    """Convierte recursivamente cualquier objeto (fechas, NaN, tipos pandas/numpy) a JSON válido."""
    if obj is None:
        return None
    if isinstance(obj, bool):
        return obj
    if isinstance(obj, (int, str)):
        return obj
    if isinstance(obj, float):
        return None if pd.isna(obj) else obj
    if isinstance(obj, (datetime, date, time)):
        return obj.isoformat()
    if isinstance(obj, dict):
        return {str(k): _sanitizar_json(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_sanitizar_json(v) for v in obj]
    try:
        if pd.isna(obj):
            return None
    except Exception:
        pass
    if hasattr(obj, "item"):
        try:
            return _sanitizar_json(obj.item())
        except Exception:
            pass
    return str(obj)


def _limpiar_str(val: Any) -> str:
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    s = str(val).strip()
    return "" if s.lower() in ("none", "nan", "nat") else s


def construir_evento_trazabilidad(
    auth: dict,
    ahora_dt: datetime,
    resolver_jefe_fn: Callable[[Any], str],
    modulo: str,
    accion: str,
    descripcion: str,
    tabla_afectada: str | None = None,
    registro_id: str | None = None,
    ciudad: str | None = None,
    jefe_zona: str | None = None,
    detalle_anterior: Any = None,
    detalle_nuevo: Any = None,
) -> dict:
    """Construye el diccionario listo para insertar en public.trazabilidad_operacion."""
    actor_nombre = _limpiar_str(auth.get("nombre")) or "Sistema"
    actor_login = _limpiar_str(auth.get("usuario") or auth.get("cedula")) or None
    actor_rol = _limpiar_str(auth.get("rol")) or "sistema"

    ciu_norm = _limpiar_str(ciudad).upper() if ciudad else ""
    if not ciu_norm:
        ciu_auth = _limpiar_str(auth.get("ciudad"))
        ciu_norm = ciu_auth.upper() if ciu_auth and ciu_auth.lower() != "todas" else "NACIONAL"

    if jefe_zona:
        jefe_ok = _limpiar_str(jefe_zona)
    elif ciu_norm in ("NACIONAL", "TODAS", ""):
        jefe_ok = "Nacional"
    else:
        jefe_ok = resolver_jefe_fn(ciu_norm)

    return {
        "fecha_hora": ahora_dt.isoformat(),
        "fecha": ahora_dt.strftime("%Y-%m-%d"),
        "hora": ahora_dt.strftime("%H:%M:%S"),
        "usuario_actor": actor_nombre,
        "usuario_login": actor_login,
        "rol_actor": actor_rol,
        "modulo": _limpiar_str(modulo) or "Operación",
        "accion": _limpiar_str(accion).upper() or "EVENTO",
        "tabla_afectada": _limpiar_str(tabla_afectada) or None,
        "registro_id": _limpiar_str(registro_id) or None,
        "ciudad": ciu_norm or "NACIONAL",
        "jefe_zona": jefe_ok or "Nacional",
        "descripcion": _limpiar_str(descripcion),
        "detalle_anterior": _sanitizar_json(detalle_anterior) if detalle_anterior is not None else None,
        "detalle_nuevo": _sanitizar_json(detalle_nuevo) if detalle_nuevo is not None else None,
    }


def insertar_trazabilidad_lote(sb, eventos: list[dict]) -> tuple[bool, str]:
    """Inserta uno o varios eventos en Supabase sin interrumpir la operación principal."""
    if sb is None or not eventos:
        return False, "Sin cliente Supabase o sin eventos."
    try:
        sb.table("trazabilidad_operacion").insert(eventos).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def consultar_trazabilidad_sb(
    sb,
    fecha_ini: str,
    fecha_fin: str,
    limite: int = 2000,
) -> tuple[bool, pd.DataFrame, str]:
    """Consulta la trazabilidad por rango de fechas con paginación controlada."""
    if sb is None:
        return False, pd.DataFrame(), "Sin conexión a Supabase."
    try:
        all_rows = []
        offset = 0
        page_size = 1000
        while len(all_rows) < limite:
            hasta = min(offset + page_size - 1, limite - 1)
            res = (
                sb.table("trazabilidad_operacion")
                .select("*")
                .gte("fecha", fecha_ini)
                .lte("fecha", fecha_fin)
                .order("fecha_hora", desc=True)
                .range(offset, hasta)
                .execute()
            )
            batch = res.data or []
            all_rows.extend(batch)
            if len(batch) < page_size:
                break
            offset += page_size
        return True, pd.DataFrame(all_rows), "OK"
    except Exception as exc:
        return False, pd.DataFrame(), str(exc)


def render_tab_trazabilidad(
    sb,
    hoy_co_fn: Callable[[], date],
    jefes_zona_lista: list[str],
    generar_excel_fn: Callable[[dict[str, pd.DataFrame]], bytes],
):
    """Pestaña visual de auditoría y trazabilidad operativa."""
    st.subheader("🕵️ Bitácora de Trazabilidad y Auditoría Operativa")
    st.caption(
        "Registro cronológico de todos los movimientos ejecutados en la plataforma: programación de malla, "
        "marcaciones, validaciones, glosas, cierres de corte, personal, tarifas, usuarios y sesiones."
    )

    hoy = hoy_co_fn()
    c1, c2, c3, c4 = st.columns([1.0, 1.0, 1.0, 0.9])
    f_ini = c1.date_input("📅 Desde:", value=hoy - timedelta(days=7), key="traza_f_ini")
    f_fin = c2.date_input("📅 Hasta:", value=hoy, min_value=f_ini, key="traza_f_fin")
    limite = c3.selectbox("📊 Máximo registros:", [500, 1000, 2000, 5000], index=1, key="traza_lim")
    with c4:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        st.button("🔄 Actualizar Bitácora", use_container_width=True, key="btn_recargar_traza")

    ok, df_t, err = consultar_trazabilidad_sb(
        sb,
        f_ini.strftime("%Y-%m-%d"),
        f_fin.strftime("%Y-%m-%d"),
        limite=int(limite),
    )

    if not ok:
        st.error(
            "⚠️ No fue posible leer `public.trazabilidad_operacion`. "
            f"Verifica que ya ejecutaste el script SQL en Supabase. Detalle: `{err}`"
        )
        return

    if df_t.empty:
        st.info(f"No hay movimientos registrados entre **{f_ini}** y **{f_fin}**.")
        return

    # Filtros secundarios
    fc1, fc2, fc3, fc4, fc5 = st.columns([1.05, 1.05, 1.0, 1.05, 1.35])
    mods_disp = ["Todos"] + sorted(df_t["modulo"].dropna().astype(str).unique().tolist())
    accs_disp = ["Todas"] + sorted(df_t["accion"].dropna().astype(str).unique().tolist())
    usrs_disp = ["Todos"] + sorted(df_t["usuario_actor"].dropna().astype(str).unique().tolist())
    jefes_disp = ["Todos", "Nacional"] + jefes_zona_lista + ["Sin asignar"]

    f_mod = fc1.selectbox("📦 Módulo:", mods_disp, key="traza_f_mod")
    f_acc = fc2.selectbox("⚡ Acción:", accs_disp, key="traza_f_acc")
    f_usr = fc3.selectbox("👤 Usuario:", usrs_disp, key="traza_f_usr")
    f_jefe = fc4.selectbox("👔 Jefe de Zona:", jefes_disp, key="traza_f_jefe")
    f_busq = fc5.text_input("🔎 Buscar (ID, cédula, CENCO, texto):", key="traza_f_busq").strip().lower()

    df_v = df_t.copy()
    if f_mod != "Todos":
        df_v = df_v[df_v["modulo"].astype(str) == f_mod]
    if f_acc != "Todas":
        df_v = df_v[df_v["accion"].astype(str) == f_acc]
    if f_usr != "Todos":
        df_v = df_v[df_v["usuario_actor"].astype(str) == f_usr]
    if f_jefe != "Todos":
        df_v = df_v[df_v["jefe_zona"].astype(str) == f_jefe]
    if f_busq:
        mask = (
            df_v["descripcion"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_v["registro_id"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_v["ciudad"].astype(str).str.lower().str.contains(f_busq, na=False)
            | df_v["usuario_actor"].astype(str).str.lower().str.contains(f_busq, na=False)
        )
        df_v = df_v[mask]

    # KPIs de auditoría
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("📝 Movimientos Filtrados", f"{len(df_v):,}")
    k2.metric("👥 Usuarios Activos", f"{df_v['usuario_actor'].nunique() if not df_v.empty else 0}")
    cnt_malla = int((df_v["modulo"] == "Malla de Turnos").sum()) if not df_v.empty else 0
    cnt_op = int(df_v["modulo"].isin(["Marcaciones", "Digitación Rápida", "Prefactura y Glosas", "Cortes Quincenales"]).sum()) if not df_v.empty else 0
    k3.metric("🗓️ Cambios en Malla", f"{cnt_malla:,}")
    k4.metric("✅ Marcaciones / Glosas / Cortes", f"{cnt_op:,}")

    cols_vista = [
        "id", "fecha", "hora", "usuario_actor", "rol_actor", "modulo",
        "accion", "tabla_afectada", "registro_id", "jefe_zona", "ciudad", "descripcion",
    ]
    cols_ok = [c for c in cols_vista if c in df_v.columns]
    st.dataframe(df_v[cols_ok], use_container_width=True, hide_index=True)

    # Exportación a Excel
    df_exp = df_v.copy()
    for col_j in ("detalle_anterior", "detalle_nuevo"):
        if col_j in df_exp.columns:
            df_exp[col_j] = df_exp[col_j].apply(
                lambda x: json.dumps(x, ensure_ascii=False) if isinstance(x, (dict, list)) else _limpiar_str(x)
            )
    xlsx_traza = generar_excel_fn({"Trazabilidad_Operacion": df_exp})
    st.download_button(
        "📥 Descargar Bitácora de Trazabilidad (.xlsx)",
        data=xlsx_traza,
        file_name=f"TRAZABILIDAD_SERGEM_{f_ini.strftime('%Y%m%d')}_{f_fin.strftime('%Y%m%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    # Inspector de detalle Antes / Después
    if not df_v.empty and "id" in df_v.columns:
        with st.expander("🔍 Inspeccionar Detalle Técnico (Antes vs. Después) de un Movimiento", expanded=False):
            ops_ev = {
                f"#{int(r['id'])} | {r['fecha']} {r['hora']} | {r['usuario_actor']} | {r['accion']} — {str(r['descripcion'])[:75]}": r
                for _, r in df_v.head(200).iterrows()
            }
            sel_ev = ops_ev[st.selectbox("Selecciona un evento:", list(ops_ev.keys()), key="sel_traza_det")]
            cd1, cd2 = st.columns(2)
            with cd1:
                st.markdown("**⬅️ Estado Anterior (`detalle_anterior`)**")
                if sel_ev.get("detalle_anterior") is not None:
                    st.json(sel_ev.get("detalle_anterior"))
                else:
                    st.caption("Sin estado anterior (creación o evento informativo).")
            with cd2:
                st.markdown("**➡️ Estado Nuevo / Payload (`detalle_nuevo`)**")
                if sel_ev.get("detalle_nuevo") is not None:
                    st.json(sel_ev.get("detalle_nuevo"))
                else:
                    st.caption("Sin detalle adicional.")
