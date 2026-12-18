import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from excel_stats import generar_excel_formateado, imprimir_informe_excel, compartir_stock_correo, actualizar_panel_estadisticas


def armar_pestana_stock(app):
    top = ctk.CTkFrame(app.tab_stock)
    top.pack(fill="x", padx=10, pady=8)
    ctk.CTkLabel(top, text="Producto / Detalle:").pack(side="left", padx=5)
    app.entry_buscar_stock = ctk.CTkEntry(top, width=200, placeholder_text="Buscar...")
    app.entry_buscar_stock.pack(side="left", padx=5)
    app.entry_buscar_stock.bind("<KeyRelease>", lambda e: cargar_stock(app))

    ctk.CTkLabel(top, text="Origen:").pack(side="left", padx=5)
    app.filtro_stock_ori = ctk.CTkComboBox(top, values=["Todos"], width=160, command=lambda _: cargar_stock(app))
    app.filtro_stock_ori.pack(side="left", padx=5)

    ctk.CTkButton(top, text="Enviar por Correo", width=130, fg_color="#6C3483", hover_color="#512E5F", command=lambda: mail_stock(app)).pack(side="right", padx=5)
    ctk.CTkButton(top, text="Imprimir", width=90, fg_color="#2B547E", command=lambda: imp_stock(app)).pack(side="right", padx=5)
    ctk.CTkButton(top, text="Exportar Excel", width=115, fg_color="#1D6F42", hover_color="#145230", command=lambda: exp_stock(app)).pack(side="right", padx=5)
    ctk.CTkButton(top, text="Actualizar", width=90, command=app.refrescar_todo).pack(side="right", padx=5)

    cols = ("origen", "producto", "detalles", "ingresos", "salidas", "stock_actual", "estado")
    app.tree_stock = ttk.Treeview(app.tab_stock, columns=cols, show="headings", height=22)
    headers = {"origen": "Origen", "producto": "Producto", "detalles": "Detalles", "ingresos": "Total Ingresos", "salidas": "Total Salidas", "stock_actual": "Stock Actual", "estado": "Estado"}
    for c, h in headers.items():
        app.tree_stock.heading(c, text=h)
        app.tree_stock.column(c, width=220 if c in ("producto", "detalles") else 130, anchor="w" if c in ("origen", "producto", "detalles") else "center")
    app.tree_stock.tag_configure("bajo", background="#ffcccc", foreground="#900000")
    app.tree_stock.pack(fill="both", expand=True, padx=10, pady=8)


def cargar_stock(app):
    for item in app.tree_stock.get_children():
        app.tree_stock.delete(item)
    busq = app.entry_buscar_stock.get().strip()
    ori = app.filtro_stock_ori.get()
    minimo = app.cfg.get("stock_minimo", 5)

    q = "SELECT origen, producto, MAX(COALESCE(detalles, '')), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) FROM movimientos WHERE 1=1"
    p = []
    if busq:
        q += " AND (producto LIKE ? OR detalles LIKE ?)"
        p.extend([f"%{busq}%", f"%{busq}%"])
    if ori and ori != "Todos":
        q += " AND origen = ?"
        p.append(ori)
    q += " GROUP BY origen, producto ORDER BY origen, producto"

    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute(q, p)
    for origen, prod, det, ing, sal, stock in cur.fetchall():
        est = "STOCK BAJO / SIN STOCK" if stock <= minimo else "DISPONIBLE"
        tag = ("bajo",) if stock <= minimo else ()
        app.tree_stock.insert("", "end", values=(origen, prod, det, f"{ing:g}", f"{sal:g}", f"{stock:g}", est), tags=tag)
    conn.close()


def exp_stock(app):
    filas = [app.tree_stock.item(i)["values"] for i in app.tree_stock.get_children()]
    if not filas:
        messagebox.showwarning("Sin datos", "No hay stock para exportar.")
        return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=f"Stock_Origen_{datetime.now().strftime('%Y%m%d')}.xlsx")
    if not ruta:
        return
    enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
    sub = f"{app.cfg.get('empresa_header', '')} | Filtro Origen: {app.filtro_stock_ori.get()}"
    generar_excel_formateado(ruta, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas)
    messagebox.showinfo("Exportado", f"Inventario guardado en:\n{ruta}")


def imp_stock(app):
    filas = [app.tree_stock.item(i)["values"] for i in app.tree_stock.get_children()]
    enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
    sub = f"{app.cfg.get('empresa_header', '')} | Filtro Origen: {app.filtro_stock_ori.get()}"
    imprimir_informe_excel(app, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas)


def mail_stock(app):
    filas = [app.tree_stock.item(i)["values"] for i in app.tree_stock.get_children()]
    enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
    compartir_stock_correo(app, enc, filas)


def armar_pestana_stats(app):
    kpi = ctk.CTkFrame(app.tab_stats)
    kpi.pack(fill="x", padx=10, pady=8)
    app.lbl_kpi_prod = ctk.CTkLabel(kpi, text="Productos: 0", font=ctk.CTkFont(size=14, weight="bold"))
    app.lbl_kpi_prod.pack(side="left", padx=20, pady=10)
    app.lbl_kpi_ori = ctk.CTkLabel(kpi, text="Origenes: 0", font=ctk.CTkFont(size=14, weight="bold"))
    app.lbl_kpi_ori.pack(side="left", padx=20, pady=10)
    app.lbl_kpi_ing = ctk.CTkLabel(kpi, text="Ingresos: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#2E8B57")
    app.lbl_kpi_ing.pack(side="left", padx=20, pady=10)
    app.lbl_kpi_sal = ctk.CTkLabel(kpi, text="Salidas: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#C0392B")
    app.lbl_kpi_sal.pack(side="left", padx=20, pady=10)

    ctk.CTkLabel(kpi, text="Tipo de Grafico:").pack(side="right", padx=(5, 15))
    app.combo_grafico = ctk.CTkComboBox(kpi, values=["Columnas", "Lineas"], width=130, command=lambda _: actualizar_panel_estadisticas(app))
    app.combo_grafico.pack(side="right", padx=5)

    app.chart_container = ctk.CTkFrame(app.tab_stats)
    app.chart_container.pack(fill="both", expand=True, padx=10, pady=8)

