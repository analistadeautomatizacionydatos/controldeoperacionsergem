import io
from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo
import pandas as pd
import streamlit as st
from supabase import Client, create_client

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y HORA COLOMBIA (UTC-5)
# ==============================================================================
st.set_page_config(
    page_title="SERGEM | Control de Operación y Mallas",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

try:
    TZ_COLOMBIA = ZoneInfo("America/Bogota")
except Exception:
    TZ_COLOMBIA = timezone(timedelta(hours=-5))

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

DIAS_SEMANA_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
TIPOS_NOVEDAD = ["TURNO", "APOYO", "DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO"]


def ahora_colombia() -> datetime:
    return datetime.now(TZ_COLOMBIA)


def hoy_colombia() -> date:
    return ahora_colombia().date()


def _limpiar_texto(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


# ==============================================================================
# 2. CONEXIÓN A SUPABASE (POSTGRESQL)
# ==============================================================================
@st.cache_resource
def obtener_supabase() -> Client | None:
    url = st.secrets.get("SUPABASE_URL", "").strip()
    key = st.secrets.get("SUPABASE_KEY", "").strip()
    if not url or not key:
        return None
    return create_client(url, key)


def leer_tabla_sb(tabla: str) -> tuple[bool, pd.DataFrame, str]:
    sb = obtener_supabase()
    if sb is None:
        return False, pd.DataFrame(), "Falta configurar SUPABASE_URL y SUPABASE_KEY en Secrets."
    try:
        res = sb.table(tabla).select("*").execute()
        return True, pd.DataFrame(res.data or []), "OK"
    except Exception as exc:
        return False, pd.DataFrame(), str(exc)


def insertar_fila_sb(tabla: str, fila: dict) -> tuple[bool, str]:
    sb = obtener_supabase()
    if sb is None:
        return False, "Falta configurar SUPABASE_URL y SUPABASE_KEY en Secrets."
    try:
        sb.table(tabla).insert(fila).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def upsert_malla_sb(filas: list[dict]) -> tuple[bool, str]:
    sb = obtener_supabase()
    if sb is None:
        return False, "Falta configurar SUPABASE_URL y SUPABASE_KEY en Secrets."
    try:
        sb.table("malla_programacion").upsert(filas, on_conflict="fecha,cedula,bloque").execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def actualizar_validacion_sb(id_reg: str, validacion: str, validado_por: str, obs: str) -> tuple[bool, str]:
    sb = obtener_supabase()
    if sb is None:
        return False, "Falta configurar SUPABASE_URL y SUPABASE_KEY en Secrets."
    try:
        sb.table("registros_diarios").update({
            "validacion": validacion,
            "validado_por": validado_por,
            "observacion_soporte": obs,
        }).eq("id_reg", id_reg).execute()
        return True, "OK"
    except Exception as exc:
        return False, str(exc)


def cargar_datos_sistema(mostrar_toast: bool = False):
    errores = []
    for clave_df, tabla_sb in [
        ("df_personal", "personal"),
        ("df_cencos", "cencos_tarifas"),
        ("df_malla", "malla_programacion"),
        ("df_registros", "registros_diarios"),
        ("df_usuarios", "usuarios_sistema"),
    ]:
        ok, df, err = leer_tabla_sb(tabla_sb)
        if ok:
            st.session_state[clave_df] = df
        else:
            if clave_df not in st.session_state:
                st.session_state[clave_df] = pd.DataFrame()
            errores.append(f"{tabla_sb}: {err}")

    st.session_state.db_conectada = len(errores) == 0
    st.session_state.db_error = " | ".join(errores)
    st.session_state.ultima_sincro = ahora_colombia().strftime("%I:%M:%S %p")
    if mostrar_toast and st.session_state.db_conectada:
        st.toast("Datos sincronizados con Supabase.", icon="☁️")


if "auth" not in st.session_state:
    st.session_state.auth = {
        "autenticado": False,
        "rol": None,
        "nombre": None,
        "cedula": None,
        "ciudad": "Todas",
        "cenco": "Todos",
    }

if "jornada_base" not in st.session_state:
    st.session_state.jornada_base = 7.0

if "db_conectada" not in st.session_state:
    cargar_datos_sistema(mostrar_toast=False)


# ==============================================================================
# 3. MOTOR DE CÁLCULO DE JORNADA Y RECARGOS
# ==============================================================================
def _solapamiento_min(ini1: datetime, fin1: datetime, ini2: datetime, fin2: datetime) -> float:
    ini_max = max(ini1, ini2)
    fin_min = min(fin1, fin2)
    return max(0.0, (fin_min - ini_max).total_seconds() / 60.0)


def calcular_horas_turno(
    fecha_op: date,
    h_ing: time,
    h_sal_alm: time | None,
    h_reg_alm: time | None,
    h_sal: time,
    jornada_base: float = 7.0,
) -> dict:
    dt_ing = datetime.combine(fecha_op, h_ing)
    dt_sal = datetime.combine(fecha_op, h_sal)
    if dt_sal < dt_ing:
        dt_sal += timedelta(days=1)

    if h_sal_alm and h_reg_alm:
        dt_sa = datetime.combine(fecha_op, h_sal_alm)
        dt_ra = datetime.combine(fecha_op, h_reg_alm)
        if dt_sa < dt_ing:
            dt_sa += timedelta(days=1)
        if dt_ra < dt_sa:
            dt_ra += timedelta(days=1)
        min_alm = max(0.0, (dt_ra - dt_sa).total_seconds() / 60.0)
        tramos = [(dt_ing, dt_sa), (dt_ra, dt_sal)]
    else:
        min_alm = 0.0
        tramos = [(dt_ing, dt_sal)]

    min_brutos = max(0.0, (dt_sal - dt_ing).total_seconds() / 60.0)
    horas_netas = round(max(0.0, (min_brutos - min_alm) / 60.0), 2)

    fecha_str = fecha_op.strftime("%Y-%m-%d")
    dia_semana = DIAS_SEMANA_ES[fecha_op.weekday()]
    es_dom_fest = (fecha_op.weekday() == 6) or (fecha_str in FESTIVOS_CO)
    tipo_dia = "Domingo / Festivo" if es_dom_fest else "Ordinario"

    if es_dom_fest:
        horas_extras = round(max(0.0, horas_netas - jornada_base), 2)
        horas_dom_fest = horas_netas
    else:
        horas_extras = round(horas_netas - jornada_base, 2)
        horas_dom_fest = 0.0

    ventanas_noc = [
        (datetime.combine(fecha_op - timedelta(days=1), time(19, 0)), datetime.combine(fecha_op, time(6, 0))),
        (datetime.combine(fecha_op, time(19, 0)), datetime.combine(fecha_op + timedelta(days=1), time(6, 0))),
    ]
    min_noc = 0.0
    for t_ini, t_fin in tramos:
        if t_fin > t_ini:
            for n_ini, n_fin in ventanas_noc:
                min_noc += _solapamiento_min(t_ini, t_fin, n_ini, n_fin)

    return {
        "dia_semana": dia_semana,
        "tipo_dia": tipo_dia,
        "min_almuerzo": int(round(min_alm)),
        "horas_netas": horas_netas,
        "horas_extras": horas_extras,
        "horas_dom_fest": horas_dom_fest,
        "horas_nocturnas": round(min_noc / 60.0, 2),
    }


# ==============================================================================
# 4. PANTALLA DE LOGIN
# ==============================================================================
def render_login():
    st.title("🚚 SERGEM Mensajería S.A.S. — Control de Mallas y Operación")
    st.caption("Plataforma centralizada sobre PostgreSQL / Supabase")

    if not st.session_state.get("db_conectada", False):
        st.error(f"⚠️ Sin conexión a Supabase: {st.session_state.get('db_error', '')}")
        st.info("Configura `SUPABASE_URL` y `SUPABASE_KEY` en los *Secrets* de Streamlit y recarga.")
        return

    _, col_mid, _ = st.columns([1, 1.3, 1])
    with col_mid:
        perfil = st.selectbox(
            "Tipo de acceso:",
            [
                "👷 Mensajero (Marcación de Turno)",
                "📋 Gestión / Jefe de Zona / Encargado de Punto",
            ],
        )

        if perfil.startswith("👷"):
            with st.form("form_login_mensajero"):
                ced_in = st.text_input("Cédula (sin puntos):", placeholder="Ej. 1144000111")
                pin_in = st.text_input("PIN personal:", type="password", placeholder="4 dígitos")
                if st.form_submit_button("Ingresar a Marcación", type="primary", use_container_width=True):
                    ced_c = _limpiar_texto(ced_in)
                    pin_c = _limpiar_texto(pin_in)
                    df_p = st.session_state.get("df_personal", pd.DataFrame())
                    if df_p.empty:
                        st.warning("Aún no hay personal registrado en la tabla `personal`. Ingresa como Admin para crear el primer registro.")
                    else:
                        m = df_p[
                            (df_p["cedula"].astype(str).str.strip() == ced_c)
                            & (df_p["pin"].astype(str).str.strip() == pin_c)
                        ]
                        if m.empty:
                            st.error("Cédula o PIN incorrectos.")
                        elif str(m.iloc[0].get("estado", "Activo")) != "Activo":
                            st.warning("El colaborador no está en estado Activo.")
                        else:
                            row_p = m.iloc[0]
                            st.session_state.auth = {
                                "autenticado": True,
                                "rol": "mensajero",
                                "nombre": row_p["nombre_completo"],
                                "cedula": _limpiar_texto(row_p["cedula"]),
                                "ciudad": row_p.get("ciudad", ""),
                                "cenco": row_p.get("cenco_base", ""),
                            }
                            st.rerun()
        else:
            with st.form("form_login_staff"):
                usr_in = st.text_input("Usuario:", placeholder="Ej. admin")
                pwd_in = st.text_input("Contraseña:", type="password")
                if st.form_submit_button("Ingresar al Panel", type="primary", use_container_width=True):
                    df_u = st.session_state.get("df_usuarios", pd.DataFrame())
                    if df_u.empty:
                        st.error("No se encontraron usuarios en `usuarios_sistema`.")
                    else:
                        m = df_u[
                            (df_u["usuario"].astype(str).str.strip().str.lower() == usr_in.strip().lower())
                            & (df_u["clave"].astype(str).str.strip() == pwd_in.strip())
                            & (df_u["estado"].astype(str).str.strip() == "Activo")
                        ]
                        if m.empty:
                            st.error("Usuario o contraseña inválidos.")
                        else:
                            row_u = m.iloc[0]
                            st.session_state.auth = {
                                "autenticado": True,
                                "rol": row_u["rol"],
                                "nombre": row_u["nombre_mostrar"],
                                "cedula": None,
                                "ciudad": row_u.get("ciudad_asignada", "Todas"),
                                "cenco": row_u.get("cenco_asignado", "Todos"),
                            }
                            st.rerun()


# ==============================================================================
# 5. MÓDULOS OPERATIVOS
# ==============================================================================
def render_vista_mensajero():
    auth = st.session_state.auth
    ced = _limpiar_texto(auth["cedula"])
    fecha_op = st.date_input("Fecha de marcación:", value=hoy_colombia(), max_value=hoy_colombia())
    fecha_str = fecha_op.strftime("%Y-%m-%d")

    df_malla = st.session_state.get("df_malla", pd.DataFrame())
    malla_hoy = pd.DataFrame()
    if not df_malla.empty:
        malla_hoy = df_malla[
            (df_malla["cedula"].astype(str).str.strip() == ced)
            & (df_malla["fecha"].astype(str).str.strip() == fecha_str)
        ].copy()

    st.subheader(f"👷 Marcación de Turno — {auth['nombre']} ({ced})")

    if malla_hoy.empty:
        st.warning(
            f"🔒 No tienes programación cargada en `malla_programacion` para el **{fecha_str}**. "
            "La marcación se habilita cuando tu Jefe de Zona publica tu turno."
        )
        return

    novedades = malla_hoy["tipo_novedad"].astype(str).str.upper().tolist()
    if all(n in ("DESCANSO", "VACACIONES", "INCAPACIDAD", "PERMISO") for n in novedades):
        st.info(f"📅 Hoy figuras programado como **{', '.join(novedades)}**. No aplica marcación de turno.")
        return

    bloques_turno = malla_hoy[malla_hoy["tipo_novedad"].astype(str).str.upper().isin(["TURNO", "APOYO"])]
    opciones_bloque = {
        f"Bloque {r['bloque']} | {r['empresa_cliente']} - {r['punto_venta']} (CENCO {r['cenco']}) [{r['tipo_novedad']}]": r
        for _, r in bloques_turno.iterrows()
    }
    sel_bloque_lbl = st.selectbox("Selecciona tu asignación programada:", list(opciones_bloque.keys()))
    bloque_sel = opciones_bloque[sel_bloque_lbl]

    es_cambio = st.checkbox("Hubo reasignación / cambio de punto o cliente respecto a la malla")

    df_cencos = st.session_state.get("df_cencos", pd.DataFrame())
    empresa_val = str(bloque_sel["empresa_cliente"])
    cenco_val = str(bloque_sel["cenco"])
    punto_val = str(bloque_sel["punto_venta"])
    ciudad_val = str(bloque_sel["ciudad"])

    if es_cambio and not df_cencos.empty:
        cencos_opts = {
            f"{r['cenco']} | {r['empresa_cliente']} - {r['punto_venta']} ({r['ciudad']})": r
            for _, r in df_cencos.iterrows()
        }
        sel_c_lbl = st.selectbox("Selecciona el CENCO / Cliente real ejecutado:", list(cencos_opts.keys()))
        r_c = cencos_opts[sel_c_lbl]
        empresa_val = str(r_c["empresa_cliente"])
        cenco_val = str(r_c["cenco"])
        punto_val = str(r_c["punto_venta"])
        ciudad_val = str(r_c["ciudad"])

    c1, c2, c3, c4 = st.columns(4)
    h_ing = c1.time_input("Ingreso:", value=time(7, 0))
    h_sa = c2.time_input("Salida Almuerzo:", value=time(12, 0))
    h_ra = c3.time_input("Regreso Almuerzo:", value=time(13, 0))
    h_sal = c4.time_input("Salida Turno:", value=time(16, 30))

    calc = calcular_horas_turno(fecha_op, h_ing, h_sa, h_ra, h_sal, st.session_state.jornada_base)
    st.info(
        f"📅 **{calc['dia_semana']} ({calc['tipo_dia']})** | Almuerzo: **{calc['min_almuerzo']} min** | "
        f"Horas netas: **{calc['horas_netas']:.2f} h** | Extras/Balance: **{calc['horas_extras']:.2f} h** | "
        f"Nocturnas (19h-06h): **{calc['horas_nocturnas']:.2f} h**"
    )

    obs = st.text_input("Observación / Soporte:", placeholder="Ej. Apoyo ruta o novedad en punto")

    if st.button("✅ Registrar Marcación", type="primary"):
        df_pers = st.session_state.get("df_personal", pd.DataFrame())
        veh = "Moto"
        if not df_pers.empty:
            mp = df_pers[df_pers["cedula"].astype(str).str.strip() == ced]
            if not mp.empty:
                veh = str(mp.iloc[0].get("vehiculo", "Moto"))

        df_reg = st.session_state.get("df_registros", pd.DataFrame())
        n_reg = (len(df_reg) + 1) if not df_reg.empty else 1
        id_reg = f"REG-{ahora_colombia().strftime('%Y%m%d')}-{n_reg:04d}"

        fila = {
            "id_reg": id_reg,
            "fecha": fecha_str,
            "dia": fecha_op.day,
            "dia_semana": calc["dia_semana"],
            "tipo_dia": calc["tipo_dia"],
            "empresa_cliente": empresa_val,
            "cenco": cenco_val,
            "punto_venta": punto_val,
            "ciudad": ciudad_val,
            "cedula": ced,
            "mensajero": auth["nombre"],
            "vehiculo": veh,
            "ingreso": h_ing.strftime("%H:%M:%S"),
            "salida_almuerzo": h_sa.strftime("%H:%M:%S"),
            "regreso_almuerzo": h_ra.strftime("%H:%M:%S"),
            "salida_turno": h_sal.strftime("%H:%M:%S"),
            "horas_netas": calc["horas_netas"],
            "horas_extras": calc["horas_extras"],
            "horas_dom_fest": calc["horas_dom_fest"],
            "horas_nocturnas": calc["horas_nocturnas"],
            "es_cambio_malla": bool(es_cambio),
            "validacion": "Pendiente Aprobación",
            "observacion_soporte": obs.strip() or "Sin novedad",
        }
        ok, err = insertar_fila_sb("registros_diarios", fila)
        if ok:
            cargar_datos_sistema(mostrar_toast=False)
            st.success(f"✅ Marcación {id_reg} guardada en Supabase.")
            st.rerun()
        else:
            st.error(f"Error al guardar marcación: {err}")


def render_tab_malla():
    st.subheader("🗓️ Programación de Malla por Zona / Cliente")
    df_p = st.session_state.get("df_personal", pd.DataFrame())
    df_c = st.session_state.get("df_cencos", pd.DataFrame())

    if df_p.empty or df_c.empty:
        st.info("Carga primero registros en las tablas `personal` y `cencos_tarifas` desde Supabase o desde los formularios rápidos.")

    with st.form("form_cargar_malla"):
        c1, c2, c3 = st.columns(3)
        f_malla = c1.date_input("Fecha:", value=hoy_colombia())
        ced_m = c2.text_input("Cédula Mensajero:", placeholder="Ej. 1144000111")
        nom_m = c3.text_input("Nombre Mensajero:", placeholder="Ej. Juan Pérez")

        c4, c5, c6 = st.columns(3)
        emp_m = c4.text_input("Empresa / Cliente:", placeholder="Ej. Almacenes Éxito")
        cenco_m = c5.text_input("CENCO:", placeholder="Ej. 4304")
        punto_m = c6.text_input("Punto de Venta:", placeholder="Ej. Éxito Villamaría")

        c7, c8, c9, c10 = st.columns(4)
        ciudad_m = c7.text_input("Ciudad:", placeholder="Ej. Manizales")
        bloque_m = c8.number_input("Bloque:", min_value=1, max_value=4, value=1, step=1)
        tipo_nov = c9.selectbox("Tipo Programación:", TIPOS_NOVEDAD)
        h_prog_ini = c10.time_input("Hora Inicio Prog.:", value=time(7, 0))

        c11, c12 = st.columns([1, 3])
        h_prog_fin = c11.time_input("Hora Fin Prog.:", value=time(16, 0))
        obs_m = c12.text_input("Observación Malla:", placeholder="Ej. Ruta asignada o descanso programado")

        if st.form_submit_button("💾 Guardar en Malla", type="primary"):
            if not ced_m.strip() or not nom_m.strip() or not cenco_m.strip() or not ciudad_m.strip():
                st.error("Completa Cédula, Nombre, CENCO y Ciudad.")
            else:
                fila_m = {
                    "fecha": f_malla.strftime("%Y-%m-%d"),
                    "cedula": _limpiar_texto(ced_m),
                    "mensajero": nom_m.strip(),
                    "empresa_cliente": emp_m.strip() or "SERGEM",
                    "cenco": _limpiar_texto(cenco_m),
                    "punto_venta": punto_m.strip() or "Principal",
                    "ciudad": ciudad_m.strip().upper(),
                    "bloque": int(bloque_m),
                    "hora_prog_inicio": h_prog_ini.strftime("%H:%M:%S"),
                    "hora_prog_fin": h_prog_fin.strftime("%H:%M:%S"),
                    "tipo_novedad": tipo_nov,
                    "jefe_zona_carga": st.session_state.auth["nombre"],
                    "observacion_malla": obs_m.strip(),
                }
                ok, err = upsert_malla_sb([fila_m])
                if ok:
                    cargar_datos_sistema(mostrar_toast=False)
                    st.success("✅ Programación guardada en `malla_programacion`.")
                    st.rerun()
                else:
                    st.error(f"Error al guardar malla: {err}")

    df_m = st.session_state.get("df_malla", pd.DataFrame())
    if not df_m.empty:
        st.dataframe(df_m.sort_values(by=["fecha", "mensajero", "bloque"], ascending=[False, True, True]), use_container_width=True, hide_index=True)


def render_tab_validacion_y_liquidacion():
    st.subheader("✅ Validación en Punto y Detalle para Nómina / Facturación")
    df_r = st.session_state.get("df_registros", pd.DataFrame())
    if df_r.empty:
        st.info("Aún no hay marcaciones en `registros_diarios`.")
        return

    st.dataframe(df_r.sort_values(by=["fecha", "registrado_en"], ascending=[False, False]), use_container_width=True, hide_index=True)

    pend = df_r[df_r["validacion"] == "Pendiente Aprobación"]
    if not pend.empty:
        st.markdown("### Aprobación Rápida de Marcaciones Pendientes")
        opciones_reg = {
            f"{r['id_reg']} | {r['fecha']} | {r['mensajero']} ({r['cenco']} - {r['punto_venta']}) [{r['horas_netas']}h]": r
            for _, r in pend.iterrows()
        }
        sel_r_lbl = st.selectbox("Selecciona marcación pendiente:", list(opciones_reg.keys()))
        r_sel = opciones_reg[sel_r_lbl]
        c1, c2 = st.columns([1, 2])
        nuevo_est = c1.selectbox("Decisión:", ["Aprobado", "Rechazado"])
        obs_val = c2.text_input("Nota de validación:", value=str(r_sel.get("observacion_soporte") or ""))

        if st.button("💾 Guardar Validación", type="primary"):
            ok, err = actualizar_validacion_sb(r_sel["id_reg"], nuevo_est, st.session_state.auth["nombre"], obs_val)
            if ok:
                cargar_datos_sistema(mostrar_toast=False)
                st.success(f"✅ {r_sel['id_reg']} marcado como {nuevo_est}.")
                st.rerun()
            else:
                st.error(f"Error al validar: {err}")

    aprob = df_r[df_r["validacion"] == "Aprobado"].copy()
    if not aprob.empty:
        st.markdown("### Detalle Liquidado (Aprobados)")
        resumen = (
            aprob.groupby(["empresa_cliente", "cenco", "punto_venta", "ciudad", "cedula", "mensajero"], as_index=False)
            .agg(
                dias_reg=("fecha", "nunique"),
                horas_netas=("horas_netas", "sum"),
                horas_extras=("horas_extras", "sum"),
                horas_dom_fest=("horas_dom_fest", "sum"),
                horas_nocturnas=("horas_nocturnas", "sum"),
            )
        )
        st.dataframe(resumen, use_container_width=True, hide_index=True)

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            resumen.to_excel(writer, index=False, sheet_name="Detalle_Liquidacion")
            aprob.to_excel(writer, index=False, sheet_name="Marcaciones_Aprobadas")
        st.download_button(
            "📥 Descargar Detalle Excel (.xlsx)",
            data=buf.getvalue(),
            file_name=f"DETALLE_OPERACION_SERGEM_{hoy_colombia().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


def render_tab_maestros():
    st.subheader("👥 Alta Rápida de Personal y Centros de Costo (CENCO)")
    c_izq, c_der = st.columns(2)

    with c_izq:
        st.markdown("**Nuevo Colaborador (`personal`)**")
        with st.form("form_alta_pers_sb"):
            ced = st.text_input("Cédula:")
            pin = st.text_input("PIN (4 dígitos):", value="1234")
            nom = st.text_input("Nombre Completo:")
            ciu = st.text_input("Ciudad:", value="CALI")
            veh = st.selectbox("Vehículo:", ["Moto", "Carry", "Van", "Shopper", "Moto Carguero"])
            vinc = st.selectbox("Vinculación:", ["Prestación de Servicios", "Fijo / Planta"])
            c_base = st.text_input("CENCO Base (opcional):")
            if st.form_submit_button("➕ Guardar Colaborador", type="primary"):
                if not ced.strip() or not nom.strip():
                    st.error("Cédula y nombre son obligatorios.")
                else:
                    ok, err = insertar_fila_sb("personal", {
                        "cedula": _limpiar_texto(ced),
                        "pin": _limpiar_texto(pin).zfill(4),
                        "nombre_completo": nom.strip(),
                        "ciudad": ciu.strip().upper(),
                        "vehiculo": veh,
                        "vinculacion": vinc,
                        "cenco_base": _limpiar_texto(c_base),
                        "estado": "Activo",
                    })
                    if ok:
                        cargar_datos_sistema(mostrar_toast=False)
                        st.success("✅ Colaborador guardado en Supabase.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err}")

    with c_der:
        st.markdown("**Nuevo Centro de Costo (`cencos_tarifas`)**")
        with st.form("form_alta_cenco_sb"):
            emp = st.text_input("Empresa / Cliente:", value="Almacenes Éxito")
            cc_cod = st.text_input("Código CENCO:", placeholder="Ej. 4304")
            pv = st.text_input("Punto de Venta:", placeholder="Ej. Éxito Villamaría")
            ciu_c = st.text_input("Ciudad CENCO:", value="MANIZALES")
            veh_c = st.selectbox("Vehículo Tarifa:", ["Moto", "Carry", "Van", "Shopper", "Moto Carguero"], key="veh_c_sb")
            t_dia = st.number_input("Tarifa Día ($):", min_value=0.0, value=173000.0, step=1000.0)
            t_he = st.number_input("Valor Hora Extra ($):", min_value=0.0, value=25800.0, step=500.0)
            if st.form_submit_button("➕ Guardar CENCO", type="primary"):
                if not cc_cod.strip() or not pv.strip():
                    st.error("Código CENCO y Punto de Venta son obligatorios.")
                else:
                    ok, err = insertar_fila_sb("cencos_tarifas", {
                        "empresa_cliente": emp.strip(),
                        "cenco": _limpiar_texto(cc_cod),
                        "punto_venta": pv.strip(),
                        "ciudad": ciu_c.strip().upper(),
                        "vehiculo": veh_c,
                        "tarifa_dia": float(t_dia),
                        "valor_hora_extra": float(t_he),
                        "estado": "Activo",
                    })
                    if ok:
                        cargar_datos_sistema(mostrar_toast=False)
                        st.success("✅ CENCO guardado en Supabase.")
                        st.rerun()
                    else:
                        st.error(f"Error: {err}")

    st.markdown("**Personal Registrado**")
    st.dataframe(st.session_state.get("df_personal", pd.DataFrame()), use_container_width=True, hide_index=True)
    st.markdown("**Centros de Costo Registrados**")
    st.dataframe(st.session_state.get("df_cencos", pd.DataFrame()), use_container_width=True, hide_index=True)


# ==============================================================================
# 6. CONTROLADOR PRINCIPAL
# ==============================================================================
if not st.session_state.auth["autenticado"]:
    render_login()
else:
    with st.sidebar:
        st.markdown(f"### 👤 {st.session_state.auth['nombre']}")
        st.caption(f"Rol: `{st.session_state.auth['rol']}`")
        st.caption(f"Última sync: {st.session_state.get('ultima_sincro', '-')} (CO)")
        if st.button("🔄 Sincronizar Supabase", use_container_width=True):
            cargar_datos_sistema(mostrar_toast=True)
            st.rerun()
        if st.button("🚪 Cerrar Sesión", use_container_width=True):
            st.session_state.auth = {"autenticado": False, "rol": None, "nombre": None, "cedula": None, "ciudad": "Todas", "cenco": "Todos"}
            st.rerun()

    if st.session_state.auth["rol"] == "mensajero":
        render_vista_mensajero()
    else:
        t1, t2, t3 = st.tabs(["🗓️ Malla de Turnos", "✅ Validación y Liquidación", "👥 Personal y CENCOs"])
        with t1:
            render_tab_malla()
        with t2:
            render_tab_validacion_y_liquidacion()
        with t3:
            render_tab_maestros()
