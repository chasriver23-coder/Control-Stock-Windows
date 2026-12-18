import sqlite3
from datetime import datetime, timedelta
from tkinter import messagebox, filedialog
from parte_diario_excel import previsualizar_parte
from planta_calidad import cargar_datos_planta
from generador_mensual_excel import exportar_libro_mensual_rdls

def registrar_medicion_skid(app):
    pto = app.pd_punto.get().strip()
    f_str = app.pd_fecha_carga.get().strip()
    h_str = app.pd_hora_carga.get().strip()
    obs = app.pd_obs.get().strip()
    rell_txt = app.pd_cm_relleno.get().strip().replace(",", ".")

    try:
        dt_actual = datetime.strptime(f"{f_str} {h_str}", "%Y-%m-%d %H:%M")
        cm_fin = float(app.pd_cm_consumo.get().strip().replace(",", "."))
        cm_rell = float(rell_txt) if rell_txt else cm_fin
    except Exception:
        messagebox.showerror("Dato invalido", "Verifica Fecha (AAAA-MM-DD), Hora (HH:MM) y cm.")
        return

    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT empresa, yacimiento, producto, litros_dia, factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
    p_info = cur.fetchone()
    if not p_info:
        conn.close()
        messagebox.showerror("Punto inexistente", "Carga el punto primero en la pestana 2.")
        return

    emp, yac, prod, obj_dia, coef = p_info
    cur.execute("SELECT fecha, hora, cm_relleno FROM mediciones_skid WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()

    if not ult or app.chk_inicial.get() == 1:
        stk_base = round(cm_rell * coef, 2)
        cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, 0, ?, ?, ?)", (f_str, h_str, pto, emp, yac, prod, cm_rell, stk_base, cm_rell, stk_base, obj_dia, cm_rell, stk_base, f"Nivel inicial. {obs}".strip()))
        conn.commit()
        conn.close()
        app.pd_cm_consumo.delete(0, "end")
        app.pd_cm_relleno.delete(0, "end")
        app.chk_inicial.deselect()
        app.actualizar_vista_skid(pto)
        messagebox.showinfo("Nivel Inicial", f"Fijado en {cm_rell:g} cm ({stk_base:g} L).")
        return

    dt_ant = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
    cm_ini = ult.__getitem__(2)
    if dt_actual <= dt_ant or cm_fin > cm_ini:
        conn.close()
        messagebox.showerror("Lectura invalida", "La fecha/hora debe ser posterior y los cm de consumo <= nivel inicial.")
        return

    stk_ini, stk_fin, stk_rell = round(cm_ini * coef, 2), round(cm_fin * coef, 2), round(cm_rell * coef, 2)
    cons_tot = round((cm_ini - cm_fin) * coef, 2)
    hs_tot = (dt_actual - dt_ant).total_seconds() / 3600.0
    d24 = round((cons_tot / hs_tot) * 24.0, 2)
    desv = round(d24 - obj_dia, 2)
    dias_diff = (dt_actual.date() - dt_ant.date()).days
    nota_rell = f" | Relleno {cm_rell:g}cm ({stk_rell:g}L)" if (rell_txt and cm_rell != cm_fin) else ""

    if app.chk_prorrateo.get() == 1 and dias_diff >= 1:
        cm_h = (cm_ini - cm_fin) / hs_tot
        cm_cur = cm_ini
        for i in range(1, dias_diff + 1):
            dia_obj = dt_ant.date() + timedelta(days=i)
            ult_d = (i == dias_diff)
            hs_d = 24.0 if not ult_d else (hs_tot - (24.0 * (dias_diff - 1)))
            h_reg = dt_ant.strftime("%H:%M") if not ult_d else h_str
            cm_sig = round(cm_cur - (cm_h * hs_d), 2) if not ult_d else cm_fin
            cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (dia_obj.strftime("%Y-%m-%d"), h_reg, pto, emp, yac, prod, round(cm_cur, 2), round(cm_cur * coef, 2), cm_sig, round(cm_sig * coef, 2), round((cons_tot / hs_tot) * hs_d, 2), d24, obj_dia, desv, cm_rell if ult_d else cm_sig, stk_rell if ult_d else round(cm_sig * coef, 2), f"Prorrateo {hs_tot:.1f}hs{nota_rell if ult_d else ''}. {obs}".strip()))
            cm_cur = cm_sig
    else:
        cur.execute("INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, h_str, pto, emp, yac, prod, cm_ini, stk_ini, cm_fin, stk_fin, cons_tot, d24, obj_dia, desv, cm_rell, stk_rell, f"Tramo {hs_tot:.1f}hs{nota_rell}. {obs}".strip()))

    conn.commit()
    conn.close()
    for w in (app.pd_cm_consumo, app.pd_cm_relleno, app.pd_obs, app.pd_fecha_filtro):
        w.delete(0, "end")
    app.pd_fecha_filtro.insert(0, f_str)
    app.actualizar_vista_skid(pto)
    messagebox.showinfo("Registrado", f"Consumo: {cons_tot:g} L | 24hs: {d24:g} L/d | Final+Relleno: {stk_rell:g} L")

def obtener_filas_parte(app):
    f, emp = app.pd_fecha_filtro.get().strip(), app.pd_emp_filtro.get()
    q = "SELECT hora, empresa, yacimiento, punto, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion FROM mediciones_skid WHERE fecha = ?"
    params = list((f,))
    if emp and emp != "Todas":
        q += " AND empresa = ?"
        params.append(emp)
    q += " ORDER BY empresa, punto, hora, id"
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(q, params)
    rows = cur.fetchall()
    conn.close()
    return rows

def cargar_tabla_pd(app):
    for i in app.tree_pd.get_children():
        app.tree_pd.delete(i)
    for r in obtener_filas_parte(app):
        app.tree_pd.insert("", "end", values=list(r))
    cargar_datos_planta(app)

def exportar_pd(app):
    mes = app.pd_fecha_filtro.get().strip().__getitem__(slice(0, 7))
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Parte_Diario_Mensual_{mes}.xlsx")
    if ruta and not exportar_libro_mensual_rdls(ruta, mes, app.db_partes, abrir_auto=True):
        messagebox.showwarning("Sin datos", f"No hay registros en {mes}.")

def vista_previa_pd(app):
    previsualizar_parte(app, app.pd_fecha_filtro.get().strip(), f"Empresa: {app.pd_emp_filtro.get()}", obtener_filas_parte(app))
