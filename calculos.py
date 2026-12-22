import io
from datetime import date, datetime, time, timedelta

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import (
    DIAS_ABR,
    DIAS_ES,
    FESTIVOS_CO,
    _construir_meta_personal_map,
    _es_media_jornada,
    _limpiar_float,
    _limpiar_txt,
    _normalizar_ciudad,
    ahora_co,
    obtener_quincena_label,
)
from zonas import (
    _construir_indice_zonas,
    filtrar_df_por_jefe_sel,
    resolver_jefe_colaborador,
)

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

