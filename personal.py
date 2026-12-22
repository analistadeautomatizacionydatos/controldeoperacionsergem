from datetime import timedelta
import html
import pandas as pd
import streamlit as st

from config import (
    DIAS_ES,
    ESTADOS_RETIRO,
    ROLES_SISTEMA,
    VEHICULOS_CATALOGO,
    _a_date_obj_seguro,
    _a_fecha_str_segura,
    _limpiar_float,
    _limpiar_time_sql,
    _limpiar_txt,
    _normalizar_ciudad,
    ahora_co,
    es_fecha_congelada,
    hoy_co,
)
from db import (
    actualizar_cenco_sb,
    actualizar_pendiente_malla_sb,
    actualizar_personal_sb,
    cargar_todo,
    eliminar_malla_rango_sb,
    insertar_sb,
    leer_turnos_pendientes_sb,
    log_traza,
    log_traza_lote,
    mostrar_flash,
    upsert_sb,
    upsert_zonas_ciudades_sb,
)
from zonas import (
    _canonizar_jefe_zona,
    _obtener_todas_ciudades_catalogo,
    _serie_jefe_df,
    filtrar_df_por_alcance_usuario,
    filtrar_df_por_jefe_sel,
    obtener_ciudades_formulario,
    obtener_lista_jefes_zona,
    resolver_jefe_zona_por_ciudad,
)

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

