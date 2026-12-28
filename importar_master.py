import sqlite3
from datetime import datetime, timedelta
from tkinter import messagebox, filedialog
import openpyxl
from importar_master_extras import importar_hojas_extra_master

def _a_float(val):
    if val is None or str(val).strip() == "":
        return None
    return float(str(val).strip().replace(",", "."))

def _a_fecha(val):
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    return str(val).strip().__getitem__(slice(0, 10))

def _a_hora(val):
    if hasattr(val, "strftime"):
        return val.strftime("%H:%M")
    txt = str(val or "08:00").strip()
    return txt.__getitem__(slice(0, 5)) if len(txt) >= 5 else "08:00"

def importar_master_actualizado(app):
    ruta = filedialog.askopenfilename(filetypes=list((("Excel Master", "*.xlsx"),)))
    if not ruta:
        return
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True)
    except Exception as e:
        messagebox.showerror("Error al abrir Excel", str(e))
        return

    res_extra = importar_hojas_extra_master(wb, app.db_name, app.db_partes)
    nuevos, omitidos = 0, 0

    if "Partes Diarios" in wb.sheetnames:
        ws = wb.__getitem__("Partes Diarios")
        filas_crudas = list()
        for r in range(2, ws.max_row + 1):
            f_raw = ws.cell(row=r, column=1).value
            pto_raw = ws.cell(row=r, column=5).value
            cm_fin_raw = ws.cell(row=r, column=9).value
            if not f_raw or not pto_raw or cm_fin_raw is None or str(cm_fin_raw).strip() == "":
                continue
            try:
                f_str = _a_fecha(f_raw)
                h_str = _a_hora(ws.cell(row=r, column=2).value)
                pto = str(pto_raw).strip()
                cm_fin = _a_float(cm_fin_raw)
                cm_rell_val = _a_float(ws.cell(row=r, column=14).value)
                cm_rell = cm_rell_val if cm_rell_val is not None else cm_fin
                obs = str(ws.cell(row=r, column=16).value or "").strip()
                dt_obj = datetime.strptime(f"{f_str} {h_str}", "%Y-%m-%d %H:%M")
                filas_crudas.append((dt_obj, f_str, h_str, pto, cm_fin, cm_rell, obs))
            except Exception:
                continue

        filas_crudas.sort(key=lambda x: (x.__getitem__(3), x.__getitem__(0)))
        conn = sqlite3.connect(app.db_partes)
        cur = conn.cursor()

        for dt_act, f_str, h_str, pto, cm_fin, cm_rell, obs in filas_crudas:
            cur.execute("SELECT COUNT(*) FROM mediciones_skid WHERE punto = ? AND fecha = ? AND hora = ?", (pto, f_str, h_str))
            if cur.fetchone().__getitem__(0) > 0:
                omitidos += 1
                continue
            cur.execute("SELECT empresa, yacimiento, producto, litros_dia, factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
            p_info = cur.fetchone()
            if not p_info:
                omitidos += 1
                continue
            emp, yac, prod, obj_dia, coef = p_info
            cur.execute("SELECT fecha, hora, cm_relleno FROM mediciones_skid WHERE punto = ? AND (fecha < ? OR (fecha = ? AND hora < ?)) ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto, f_str, f_str, h_str))
            ult = cur.fetchone()

            if not ult:
                stk_base = round(cm_rell * coef, 2)
                cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, 0, ?, ?, ?)", (f_str, h_str, pto, emp, yac, prod, cm_rell, stk_base, cm_rell, stk_base, obj_dia, cm_rell, stk_base, f"Importado inicial. {obs}".strip()))
                nuevos += 1
                continue

            dt_ant = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
            cm_ini = ult.__getitem__(2)
            if cm_fin > cm_ini or dt_act <= dt_ant:
                omitidos += 1
                continue

            stk_ini, stk_fin, stk_rell = round(cm_ini * coef, 2), round(cm_fin * coef, 2), round(cm_rell * coef, 2)
            cons_tot = round((cm_ini - cm_fin) * coef, 2)
            hs_tot = (dt_act - dt_ant).total_seconds() / 3600.0
            d24 = round((cons_tot / hs_tot) * 24.0, 2)
            desv = round(d24 - obj_dia, 2)
            dias_diff = (dt_act.date() - dt_ant.date()).days
            nota_rell = f" | Relleno {cm_rell:g}cm ({stk_rell:g}L)" if cm_rell != cm_fin else ""

            if dias_diff >= 1:
                cm_h = (cm_ini - cm_fin) / hs_tot
                cm_cur = cm_ini
                for i in range(1, dias_diff + 1):
                    dia_obj = dt_ant.date() + timedelta(days=i)
                    ult_d = (i == dias_diff)
                    hs_d = 24.0 if not ult_d else (hs_tot - (24.0 * (dias_diff - 1)))
                    h_reg = dt_ant.strftime("%H:%M") if not ult_d else h_str
                    cm_sig = round(cm_cur - (cm_h * hs_d), 2) if not ult_d else cm_fin
                    cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (dia_obj.strftime("%Y-%m-%d"), h_reg, pto, emp, yac, prod, round(cm_cur, 2), round(cm_cur * coef, 2), cm_sig, round(cm_sig * coef, 2), round((cons_tot / hs_tot) * hs_d, 2), d24, obj_dia, desv, cm_rell if ult_d else cm_sig, stk_rell if ult_d else round(cm_sig * coef, 2), f"Importado {hs_tot:.1f}hs{nota_rell if ult_d else ''}. {obs}".strip()))
                    cm_cur = cm_sig
                    nuevos += 1
            else:
                cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, h_str, pto, emp, yac, prod, cm_ini, stk_ini, cm_fin, stk_fin, cons_tot, d24, obj_dia, desv, cm_rell, stk_rell, f"Importado {hs_tot:.1f}hs{nota_rell}. {obs}".strip()))
                nuevos += 1

        conn.commit()
        conn.close()

    if hasattr(app, "refrescar_todo"):
        app.refrescar_todo()
    if hasattr(app, "actualizar_vista_skid"):
        app.actualizar_vista_skid(app.pd_punto.get().strip())

    msg = (
        f"Partes Diarios calculados: {nuevos} (omitidos: {omitidos})\n"
        f"Puntos actualizados: {res_extra.get('puntos', 0)}\n"
        f"Movimientos Stock nuevos: {res_extra.get('movs', 0)}\n"
        f"COLCHON nuevos: {res_extra.get('colchon', 0)}  |  RAMALES: {res_extra.get('ramales', 0)}  |  TK02: {res_extra.get('tk02', 0)}"
    )
    messagebox.showinfo("Importacion Master completada", msg)
