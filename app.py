import html
from datetime import datetime, time, timedelta

import pandas as pd
import streamlit as st

from config import (
    DIAS_ES,
    ESTADOS_AUDITORIA,
    RUTA_ICO,
    RUTA_LOGO,
    VEHICULOS_CATALOGO,
    _es_media_jornada,
    _limpiar_txt,
    aplicar_estilos,
    es_fecha_congelada,
    generar_siguiente_id_reg,
    hoy_co,
    obtener_cortes_congelados_set,
    render_header,
)
from calculos import (
    _calcular_horas_prog,
    calcular_jornada,
    construir_prefactura_desde_aprobados,
    generar_excel_estilizado,
)
from db import (
    actualizar_registro_sb,
    cargar_todo,
    eliminar_corte_sb,
    guardar_sesion_url,
    insertar_sb,
    log_traza,
    log_traza_lote,
    mostrar_flash,
    obtener_sb,
    restaurar_sesion_y_params_url,
    upsert_sb,
)
from malla import render_tab_malla
from personal import (
    render_tab_altas_zona,
    render_tab_personal_y_usuarios,
    render_tab_tarifas,
)
from trazabilidad import render_tab_trazabilidad
from zonas import (
    _serie_jefe_df,
    filtrar_df_por_alcance_usuario,
    filtrar_df_por_jefe_sel,
    obtener_ciudades_permitidas_usuario,
    obtener_lista_jefes_zona,
)

st.set_page_config(
    page_title="SERGEM | Control Operativo, Mallas y Liquidación",
    page_icon=str(RUTA_ICO) if RUTA_ICO else "🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

aplicar_estilos()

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
