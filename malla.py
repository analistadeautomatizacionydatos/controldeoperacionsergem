import html
from datetime import date, datetime, time, timedelta
from urllib.parse import urlencode

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from calculos import (
    _calcular_horas_prog,
    _clase_color_turno,
    _construir_filas_base_matriz,
    construir_comparativo_prog_vs_real,
    generar_excel_matriz_colorizada,
)
from config import (
    DIAS_ABR,
    DIAS_ES,
    FESTIVOS_CO,
    PLANTILLAS_TURNO,
    TIPOS_NOVEDAD,
    _a_fecha_str_segura,
    _construir_meta_personal_map,
    _limpiar_float,
    _limpiar_time_sql,
    _limpiar_txt,
    _normalizar_ciudad,
    _oculto_por_corte_retiro,
    _parse_time_safe,
    es_fecha_congelada,
    hoy_co,
)
from db import (
    cargar_todo,
    eliminar_malla_rango_sb,
    log_traza,
    mostrar_flash,
    upsert_sb,
)
from personal import (
    dialogo_gestion_estado_trabajador,
    dialogo_nuevo_cliente,
    dialogo_nuevo_trabajador,
    render_alerta_sin_jefe_zona,
    render_aviso_pendientes_malla,
)
from zonas import (
    _serie_jefe_df,
    filtrar_df_por_alcance_usuario,
    filtrar_df_por_jefe_sel,
    obtener_lista_jefes_zona,
)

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

