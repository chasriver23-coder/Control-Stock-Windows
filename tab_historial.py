import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from excel_stats import generar_excel_formateado, importar_excel_a_db, imprimir_informe_excel


def armar_pestana_historial(app):
    f = ctk.CTkFrame(app.tab_hist)
    f.pack(fill="x", padx=10, pady=6)

    ctk.CTkLabel(f, text="Desde:").grid(row=0, column=0, padx=4, pady=4)
    app.f_desde = ctk.CTkEntry(f, width=95, placeholder_text="2026-01-01")
    app.f_desde.grid(row=0, column=1, padx=4, pady=4)

    ctk.CTkLabel(f, text="Hasta:").grid(row=0, column=2, padx=4, pady=4)
    app.f_hasta = ctk.CTkEntry(f, width=95, placeholder_text="2026-12-31")
    app.f_hasta.grid(row=0, column=3, padx=4, pady=4)

    ctk.CTkLabel(f, text="Tipo:").grid(row=0, column=4, padx=4, pady=4)
    app.f_tipo = ctk.CTkComboBox(f, values=["Todos", "Ingreso", "Salida"], width=100)
    app.f_tipo.grid(row=0, column=5, padx=4, pady=4)

    ctk.CTkLabel(f, text="Origen:").grid(row=0, column=6, padx=4, pady=4)
    app.filtro_hist_ori = ctk.CTkComboBox(f, values=["Todos"], width=130)
    app.filtro_hist_ori.grid(row=0, column=7, padx=4, pady=4)

    ctk.CTkLabel(f, text="Destino:").grid(row=0, column=8, padx=4, pady=4)
    app.filtro_hist_dest = ctk.CTkComboBox(f, values=["Todos"], width=130)
    app.filtro_hist_dest.grid(row=0, column=9, padx=4, pady=4)

    ctk.CTkLabel(f, text="Lugar:").grid(row=1, column=0, padx=4, pady=4)
    app.filtro_hist_lug = ctk.CTkComboBox(f, values=["Todos"], width=130)
    app.filtro_hist_lug.grid(row=1, column=1, columnspan=2, padx=4, pady=4, sticky="w")

    ctk.CTkLabel(f, text="Buscar:").grid(row=1, column=3, padx=4, pady=4)
    app.f_texto = ctk.CTkEntry(f, width=160, placeholder_text="Producto, remito, chofer...")
    app.f_texto.grid(row=1, column=4, columnspan=2, padx=4, pady=4, sticky="w")

    ctk.CTkButton(f, text="Filtrar", width=75, command=lambda: cargar_hist(app)).grid(row=1, column=6, padx=4, pady=4)
    ctk.CTkButton(f, text="Limpiar", width=75, fg_color="gray40", command=lambda: limpiar_hist(app)).grid(row=1, column=7, padx=4, pady=4)
    ctk.CTkButton(f, text="Excel", width=85, fg_color="#1D6F42", hover_color="#145230", command=lambda: exportar_hist(app)).grid(row=1, column=8, padx=4, pady=4)
    ctk.CTkButton(f, text="Imprimir", width=85, fg_color="#2B547E", command=lambda: imprimir_hist(app)).grid(row=1, column=9, padx=4, pady=4)
    ctk.CTkButton(f, text="Importar", width=85, fg_color="#B45F06", hover_color="#8A4804", command=lambda: importar_excel_a_db(app.db_name, app.refrescar_todo)).grid(row=0, column=10, padx=4, pady=4)

    cols = ("id", "fecha", "tipo", "producto", "detalles", "origen", "destino", "lugar", "cantidad", "remito", "transporta", "contacto", "observaciones")
    app.tree_hist = ttk.Treeview(app.tab_hist, columns=cols, show="headings", height=20)
    anchos = {"id": 40, "fecha": 85, "tipo": 65, "producto": 130, "detalles": 130, "origen": 105, "destino": 105, "lugar": 95, "cantidad": 65, "remito": 80, "transporta": 100, "contacto": 100, "observaciones": 140}
    for c in cols:
        app.tree_hist.heading(c, text=c.capitalize())
        app.tree_hist.column(c, width=anchos[c], anchor="center" if c in ("id", "fecha", "tipo", "cantidad", "remito") else "w")
    app.tree_hist.pack(fill="both", expand=True, padx=10, pady=8)


def limpiar_hist(app):
    for w in (app.f_desde, app.f_hasta, app.f_texto):
        w.delete(0, "end")
    app.f_tipo.set("Todos")
    app.filtro_hist_ori.set("Todos")
    app.filtro_hist_dest.set("Todos")
    app.filtro_hist_lug.set("Todos")
    cargar_hist(app)


def obtener_filtrados(app):
    q = "SELECT id, fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones FROM movimientos WHERE 1=1"
    p = []
    if app.f_desde.get().strip():
        q += " AND fecha >= ?"
        p.append(app.f_desde.get().strip())
    if app.f_hasta.get().strip():
        q += " AND fecha <= ?"
        p.append(app.f_hasta.get().strip())
    if app.f_tipo.get() != "Todos":
        q += " AND tipo = ?"
        p.append(app.f_tipo.get())
    if app.filtro_hist_ori.get() != "Todos":
        q += " AND origen = ?"
        p.append(app.filtro_hist_ori.get())
    if app.filtro_hist_dest.get() != "Todos":
        q += " AND destino = ?"
        p.append(app.filtro_hist_dest.get())
    if app.filtro_hist_lug.get() != "Todos":
        q += " AND lugar = ?"
        p.append(app.filtro_hist_lug.get())
    if app.f_texto.get().strip():
        t = f"%{app.f_texto.get().strip()}%"
        q += " AND (producto LIKE ? OR detalles LIKE ? OR remito LIKE ? OR transporta LIKE ? OR observaciones LIKE ?)"
        p.extend([t, t, t, t, t])
    q += " ORDER BY fecha DESC, id DESC"
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute(q, p)
    rows = cur.fetchall()
    conn.close()
    return rows


def cargar_hist(app):
    for item in app.tree_hist.get_children():
        app.tree_hist.delete(item)
    for r in obtener_filtrados(app):
        vals = list(r)
        vals[8] = f"{vals[8]:g}"
        app.tree_hist.insert("", "end", values=vals)


def exportar_hist(app):
    filas = obtener_filtrados(app)
    if not filas:
        messagebox.showwarning("Sin datos", "No hay movimientos para exportar.")
        return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=f"Movimientos_{datetime.now().strftime('%Y%m%d')}.xlsx")
    if not ruta:
        return
    enc = ["ID", "Fecha", "Tipo", "Producto", "Detalles", "Origen", "Destino", "Lugar", "Cantidad", "Remito", "Transporta", "Contacto", "Observaciones"]
    sub = f"{app.cfg.get('empresa_header', '')} | Origen: {app.filtro_hist_ori.get()} | Destino: {app.filtro_hist_dest.get()}"
    generar_excel_formateado(ruta, "INFORME DE MOVIMIENTOS DE STOCK", sub, enc, filas)
    messagebox.showinfo("Exportado", f"Informe guardado en:\n{ruta}")


def imprimir_hist(app):
    filas = obtener_filtrados(app)
    enc = ["ID", "Fecha", "Tipo", "Producto", "Detalles", "Origen", "Destino", "Lugar", "Cantidad", "Remito", "Transporta", "Contacto", "Observaciones"]
    sub = f"{app.cfg.get('empresa_header', '')} | Origen: {app.filtro_hist_ori.get()} | Destino: {app.filtro_hist_dest.get()}"
    imprimir_informe_excel(app, "INFORME DE MOVIMIENTOS DE STOCK", sub, enc, filas)

