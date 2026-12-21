import os
import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def armar_pestana_informes_rdls(app):
    sub = ctk.CTkTabview(app.pd_tab_informes, segmented_button_selected_color="#1B365D")
    sub.pack(fill="both", expand=True, padx=6, pady=4)

    t_rep = sub.add("Reposiciones (Rellenos Skid)")
    t_con = sub.add("Consumos por Yacimiento (Cobro)")

    # --- 1. REPOSICIONES ---
    fr = ctk.CTkFrame(t_rep, fg_color="#243B53", corner_radius=8)
    fr.pack(fill="x", padx=10, pady=6)

    ctk.CTkLabel(fr, text="Desde:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(10, 4), pady=8)
    app.rep_desde = ctk.CTkEntry(fr, width=105)
    app.rep_desde.insert(0, datetime.now().strftime("%Y-%m-01"))
    app.rep_desde.pack(side="left", padx=4)

    ctk.CTkLabel(fr, text="Hasta:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.rep_hasta = ctk.CTkEntry(fr, width=105)
    app.rep_hasta.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.rep_hasta.pack(side="left", padx=4)

    ctk.CTkLabel(fr, text="Yacimiento:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.rep_yac = ctk.CTkComboBox(fr, values=list(("Todos",)), width=150)
    app.rep_yac.pack(side="left", padx=4)

    ctk.CTkButton(fr, text="Filtrar Reposiciones", width=150, command=lambda: cargar_reposiciones(app)).pack(side="left", padx=6)
    ctk.CTkButton(fr, text="Exportar Reposiciones Excel", width=185, fg_color="#1D6F42", command=lambda: exportar_tabla_simple(app, "REPOSICIONES_SKID", app.tree_rep, list(("Fecha", "Hora", "Empresa", "Yacimiento", "Punto", "Producto", "cm Antes", "cm Relleno", "Litros Repuestos", "Observacion")))).pack(side="right", padx=8)

    app.lbl_tot_rep = ctk.CTkLabel(t_rep, text="Total Litros Repuestos en el periodo: 0.00 Lts", font=("Segoe UI", 13, "bold"), text_color="#1D6F42")
    app.lbl_tot_rep.pack(anchor="w", padx=14, pady=4)

    cols_r = ("fecha", "hora", "empresa", "yacimiento", "punto", "producto", "cm_fin", "cm_rell", "lts_rep", "obs")
    app.tree_rep = ttk.Treeview(t_rep, columns=cols_r, show="headings", height=14)
    for c, h in (("fecha", "Fecha"), ("hora", "Hora"), ("empresa", "Empresa"), ("yacimiento", "Yacimiento"), ("punto", "Punto"), ("producto", "Producto"), ("cm_fin", "cm Antes"), ("cm_rell", "cm Relleno"), ("lts_rep", "Litros Repuestos"), ("obs", "Observacion")):
        app.tree_rep.heading(c, text=h)
        app.tree_rep.column(c, width=105, anchor="center")
    app.tree_rep.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 2. CONSUMOS PARA COBRO ---
    fc = ctk.CTkFrame(t_con, fg_color="#243B53", corner_radius=8)
    fc.pack(fill="x", padx=10, pady=6)

    ctk.CTkLabel(fc, text="Desde:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(10, 4), pady=8)
    app.con_desde = ctk.CTkEntry(fc, width=105)
    app.con_desde.insert(0, datetime.now().strftime("%Y-%m-01"))
    app.con_desde.pack(side="left", padx=4)

    ctk.CTkLabel(fc, text="Hasta:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.con_hasta = ctk.CTkEntry(fc, width=105)
    app.con_hasta.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.con_hasta.pack(side="left", padx=4)

    ctk.CTkLabel(fc, text="Yacimiento:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.con_yac = ctk.CTkComboBox(fc, values=list(("Todos",)), width=150)
    app.con_yac.pack(side="left", padx=4)

    ctk.CTkButton(fc, text="Calcular Consumos", width=150, command=lambda: cargar_consumos_cobro(app)).pack(side="left", padx=6)
    ctk.CTkButton(fc, text="Exportar Consumos Excel", width=180, fg_color="#1D6F42", command=lambda: exportar_tabla_simple(app, "CONSUMOS_FACTURACION", app.tree_con, list(("Empresa", "Yacimiento", "Colector", "Punto Dosif.", "Producto Quimico", "Dias Medidos", "Total Litros Consumidos", "Promedio Lts/24hs")))).pack(side="right", padx=8)

    app.lbl_tot_con = ctk.CTkLabel(t_con, text="Total Litros Consumidos a Facturar: 0.00 Lts", font=("Segoe UI", 13, "bold"), text_color="#1B365D")
    app.lbl_tot_con.pack(anchor="w", padx=14, pady=4)

    cols_c = ("empresa", "yacimiento", "colector", "punto", "producto", "dias", "tot_lts", "prom_24")
    app.tree_con = ttk.Treeview(t_con, columns=cols_c, show="headings", height=14)
    for c, h in (("empresa", "Empresa"), ("yacimiento", "Yacimiento"), ("colector", "Colector"), ("punto", "Punto Dosif."), ("producto", "Producto Quimico"), ("dias", "Registros"), ("tot_lts", "Total Litros Consumidos"), ("prom_24", "Prom. Lts/24hs")):
        app.tree_con.heading(c, text=h)
        app.tree_con.column(c, width=125, anchor="center")
    app.tree_con.pack(fill="both", expand=True, padx=10, pady=6)

    refrescar_filtros_informes(app)
    cargar_reposiciones(app)
    cargar_consumos_cobro(app)
def refrescar_filtros_informes(app):
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT yacimiento FROM puntos_dosif WHERE yacimiento != '' ORDER BY yacimiento")
    yacs = list(r.__getitem__(0) for r in cur.fetchall())
    conn.close()
    app.rep_yac.configure(values=list(("Todos",)) + yacs)
    app.con_yac.configure(values=list(("Todos",)) + yacs)

def cargar_reposiciones(app):
    for i in app.tree_rep.get_children():
        app.tree_rep.delete(i)
    d1, d2, yac = app.rep_desde.get().strip(), app.rep_hasta.get().strip(), app.rep_yac.get()
    q = "SELECT fecha, hora, empresa, yacimiento, punto, producto, cm_fin, cm_relleno, ROUND(stk_con_relleno - stk_fin, 2) AS lts_rep, observacion FROM mediciones_skid WHERE (stk_con_relleno - stk_fin) > 0.01 AND fecha >= ? AND fecha <= ?"
    params = list((d1, d2))
    if yac and yac != "Todos":
        q += " AND yacimiento = ?"
        params.append(yac)
    q += " ORDER BY fecha DESC, hora DESC"
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(q, params)
    rows = cur.fetchall()
    conn.close()
    total_lts = 0.0
    for r in rows:
        total_lts += float(r.__getitem__(8) or 0)
        app.tree_rep.insert("", "end", values=list(r))
    app.lbl_tot_rep.configure(text=f"Total Litros Repuestos en el periodo ({len(rows)} reposiciones): {total_lts:,.2f} Lts")

def cargar_consumos_cobro(app):
    for i in app.tree_con.get_children():
        app.tree_con.delete(i)
    d1, d2, yac = app.con_desde.get().strip(), app.con_hasta.get().strip(), app.con_yac.get()
    q = """
        SELECT m.empresa, m.yacimiento, COALESCE(p.colector, ''), m.punto, m.producto,
               COUNT(m.id), ROUND(SUM(m.consumo_real), 2), ROUND(AVG(m.dosis_24hs), 2)
        FROM mediciones_skid m
        LEFT JOIN puntos_dosif p ON m.punto = p.punto
        WHERE m.consumo_real > 0 AND m.fecha >= ? AND m.fecha <= ?
    """
    params = list((d1, d2))
    if yac and yac != "Todos":
        q += " AND m.yacimiento = ?"
        params.append(yac)
    q += " GROUP BY m.empresa, m.yacimiento, p.colector, m.punto, m.producto ORDER BY m.yacimiento, p.colector, m.punto"
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(q, params)
    rows = cur.fetchall()
    conn.close()
    total_cobro = 0.0
    for r in rows:
        total_cobro += float(r.__getitem__(6) or 0)
        app.tree_con.insert("", "end", values=list(r))
    app.lbl_tot_con.configure(text=f"Total Litros Consumidos a Facturar ({yac}): {total_cobro:,.2f} Lts")

def exportar_tabla_simple(app, titulo, tree, enc):
    filas = list(tree.item(i).__getitem__("values") for i in tree.get_children())
    if not filas:
        messagebox.showwarning("Sin datos", "No hay registros en la tabla para exportar.")
        return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"{titulo}_{datetime.now().strftime('%Y%m%d')}.xlsx")
    if not ruta:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = titulo.__getitem__(slice(0, 28))
    hfill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    hfont = Font(bold=True, color="FFFFFF")
    borde = Border(left=Side(style="thin", color="808080"), right=Side(style="thin", color="808080"), top=Side(style="thin", color="808080"), bottom=Side(style="thin", color="808080"))
    for ci, t in enumerate(enc, start=1):
        c = ws.cell(row=1, column=ci, value=t)
        c.fill = hfill
        c.font = hfont
        c.border = borde
    for ri, fila in enumerate(filas, start=2):
        for ci, v in enumerate(fila, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.border = borde
    wb.save(ruta)
    os.startfile(ruta)

def exportar_todo_master_rdls(app):
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel Master", "*.xlsx"),)), initialfile=f"RDLS_MASTER_{datetime.now().strftime('%Y%m%d')}.xlsx")
    if not ruta:
        return
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hfill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    hfont = Font(bold=True, color="FFFFFF")

    def volcar_hoja(nombre, enc, rows):
        ws = wb.create_sheet(title=nombre)
        for ci, t in enumerate(enc, start=1):
            c = ws.cell(row=1, column=ci, value=t)
            c.fill = hfill
            c.font = hfont
        for ri, r in enumerate(rows, start=2):
            for ci, v in enumerate(r, start=1):
                ws.cell(row=ri, column=ci, value=v)

    # 1. Datos de Stock General
    c1 = sqlite3.connect(app.db_name)
    cur1 = c1.cursor()
    cur1.execute("SELECT origen, producto, MAX(COALESCE(detalles,'')), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) FROM movimientos GROUP BY origen, producto")
    volcar_hoja("Control de Stock", list(("Origen", "Producto", "Detalles", "Ingresos", "Salidas", "Stock Actual")), cur1.fetchall())
    cur1.execute("SELECT fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones FROM movimientos ORDER BY fecha DESC")
    volcar_hoja("Movimientos Stock", list(("Fecha", "Tipo", "Producto", "Detalles", "Origen", "Destino", "Lugar", "Cantidad", "Remito", "Transporta", "Contacto", "Obs")), cur1.fetchall())
    c1.close()

    # 2. Datos de Partes Diarios, Reposiciones, Consumos y Calidad
    c2 = sqlite3.connect(app.db_partes)
    cur2 = c2.cursor()
    cur2.execute("SELECT colector, punto, empresa, yacimiento, producto, litros_dia, ppm, factor_cm FROM puntos_dosif")
    volcar_hoja("Listas Puntos", list(("Colector", "Punto", "Empresa", "Yacimiento", "Producto", "Lts/24hs", "PPM", "Coef L/cm")), cur2.fetchall())
    cur2.execute("SELECT fecha, hora, empresa, yacimiento, punto, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, cm_relleno, stk_con_relleno, observacion FROM mediciones_skid ORDER BY fecha DESC")
    volcar_hoja("Partes Diarios", list(("Fecha", "Hora", "Empresa", "Yacimiento", "Punto", "Producto", "cm Ini", "Stk Ini", "cm Fin", "Stk Fin", "Cons Real", "24hs", "Obj", "cm Rell", "Stk+Rell", "Obs")), cur2.fetchall())
    cur2.execute("SELECT fecha, hora, empresa, yacimiento, punto, producto, cm_fin, cm_relleno, ROUND(stk_con_relleno - stk_fin, 2), observacion FROM mediciones_skid WHERE (stk_con_relleno - stk_fin) > 0.01 ORDER BY fecha DESC")
    volcar_hoja("Reposiciones", list(("Fecha", "Hora", "Empresa", "Yacimiento", "Punto", "Producto", "cm Antes", "cm Relleno", "Litros Repuestos", "Obs")), cur2.fetchall())
    cur2.execute("SELECT empresa, yacimiento, punto, producto, COUNT(id), ROUND(SUM(consumo_real), 2), ROUND(AVG(dosis_24hs), 2) FROM mediciones_skid WHERE consumo_real > 0 GROUP BY empresa, yacimiento, punto, producto")
    volcar_hoja("Consumos", list(("Empresa", "Yacimiento", "Punto", "Producto", "Registros", "Total Litros", "Prom 24hs")), cur2.fetchall())
    cur2.execute("SELECT fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs FROM colchon_tk ORDER BY fecha DESC")
    volcar_hoja("COLCHON", list(("Fecha", "Tanque", "Alt Colchon", "Stock Petroleo", "Nivel Colchon", "% Corrida", "Obs")), cur2.fetchall())
    cur2.execute("SELECT fecha, hora, ramal, solidos, agua, emulsion, total, obs FROM ramales_calidad ORDER BY fecha DESC")
    volcar_hoja("RAMALES", list(("Fecha", "Hora", "Ramal", "% Solidos", "% Agua", "% Emulsion", "% Total", "Obs")), cur2.fetchall())
    cur2.execute("SELECT fecha, hora, temp_c, grifo, solidos, agua, emulsion, total, obs FROM tk02_grifos ORDER BY fecha DESC")
    volcar_hoja("TK02", list(("Fecha", "Hora", "Temp C", "Grifo", "% Solidos", "% Agua", "% Emulsion", "% Total", "Obs")), cur2.fetchall())
    c2.close()

    wb.save(ruta)
    os.startfile(ruta)

