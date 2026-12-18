import os
import sqlite3
from datetime import datetime, timedelta
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import openpyxl
from parte_diario_excel import generar_parte_diario_xlsx, previsualizar_parte

def init_db_partes(db_partes):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS materiales_pd (material TEXT PRIMARY KEY, detalle TEXT, unidad TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS registros_pd (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL, punto TEXT NOT NULL, material TEXT NOT NULL, detalle TEXT, cantidad REAL NOT NULL, unidad TEXT, comp_empresa TEXT, estado TEXT, observacion TEXT)")
    conn.commit()
    conn.close()

def armar_sistema_partes(app):
    init_db_partes(app.db_partes)
    top = ctk.CTkFrame(app.frame_partes, fg_color="#243B53", corner_radius=8)
    top.pack(fill="x", padx=10, pady=(8, 6))

    ctk.CTkLabel(top, text="Fecha Parte (AAAA-MM-DD):", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(12, 5), pady=8)
    app.pd_fecha_filtro = ctk.CTkEntry(top, width=115)
    app.pd_fecha_filtro.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_filtro.pack(side="left", padx=5)

    ctk.CTkLabel(top, text="Punto / Bateria:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(10, 5))
    app.pd_punto_filtro = ctk.CTkComboBox(top, values=list(("Todos",)), width=140, command=lambda _: cargar_tabla_pd(app))
    app.pd_punto_filtro.pack(side="left", padx=5)

    ctk.CTkButton(top, text="Ver Fecha", width=95, command=lambda: cargar_tabla_pd(app)).pack(side="left", padx=5)
    ctk.CTkButton(top, text="Exportar Parte Excel", width=155, fg_color="#1D6F42", hover_color="#145230", command=lambda: exportar_pd(app)).pack(side="right", padx=6)
    ctk.CTkButton(top, text="Vista Previa / Imprimir", width=165, fg_color="#2B547E", command=lambda: vista_previa_pd(app)).pack(side="right", padx=6)
    ctk.CTkButton(top, text="Importar Excel Master", width=155, fg_color="#B45F06", hover_color="#8A4804", command=lambda: importar_master_xlsm(app)).pack(side="right", padx=6)

    # Formulario de carga con prorrateo
    form = ctk.CTkFrame(app.frame_partes)
    form.pack(fill="x", padx=10, pady=4)

    ctk.CTkLabel(form, text="Tipo:").grid(row=0, column=0, padx=6, pady=5, sticky="w")
    app.pd_tipo = ctk.CTkComboBox(form, values=list(("Dosificacion / Salida", "Ingreso")), width=175)
    app.pd_tipo.grid(row=0, column=1, padx=6, pady=5)

    ctk.CTkLabel(form, text="Fecha Carga:").grid(row=0, column=2, padx=6, pady=5, sticky="w")
    app.pd_fecha_carga = ctk.CTkEntry(form, width=115)
    app.pd_fecha_carga.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_carga.grid(row=0, column=3, padx=6, pady=5)

    ctk.CTkLabel(form, text="Punto/Bateria *:").grid(row=0, column=4, padx=6, pady=5, sticky="w")
    app.pd_punto = ctk.CTkComboBox(form, values=list(("Bat15", "Bat33", "Base RDLS")), width=140)
    app.pd_punto.set("Bat15")
    app.pd_punto.grid(row=0, column=5, padx=6, pady=5)

    ctk.CTkLabel(form, text="Material *:").grid(row=1, column=0, padx=6, pady=5, sticky="w")
    app.pd_material = ctk.CTkComboBox(form, values=list(("",)), width=175, command=lambda v: autocompletar_mat_pd(app, v))
    app.pd_material.set("")
    app.pd_material.grid(row=1, column=1, padx=6, pady=5)

    ctk.CTkLabel(form, text="Detalle:").grid(row=1, column=2, padx=6, pady=5, sticky="w")
    app.pd_detalle = ctk.CTkEntry(form, width=170)
    app.pd_detalle.grid(row=1, column=3, padx=6, pady=5)

    ctk.CTkLabel(form, text="Cantidad Total *:").grid(row=1, column=4, padx=6, pady=5, sticky="w")
    app.pd_cant = ctk.CTkEntry(form, width=100, placeholder_text="Ej. 300")
    app.pd_cant.grid(row=1, column=5, padx=6, pady=5, sticky="w")

    ctk.CTkLabel(form, text="Unidad:").grid(row=2, column=0, padx=6, pady=5, sticky="w")
    app.pd_unidad = ctk.CTkComboBox(form, values=list(("Lts", "Kg", "Unid", "Tambores")), width=115)
    app.pd_unidad.grid(row=2, column=1, padx=6, pady=5, sticky="w")

    ctk.CTkLabel(form, text="Comp./Empresa:").grid(row=2, column=2, padx=6, pady=5, sticky="w")
    app.pd_comp = ctk.CTkEntry(form, width=170, placeholder_text="N° Comp / Empresa")
    app.pd_comp.grid(row=2, column=3, padx=6, pady=5)

    ctk.CTkLabel(form, text="Obs:").grid(row=2, column=4, padx=6, pady=5, sticky="w")
    app.pd_obs = ctk.CTkEntry(form, width=180)
    app.pd_obs.grid(row=2, column=5, padx=6, pady=5)

    app.chk_prorrateo = ctk.CTkCheckBox(form, text="Prorratear dias sin carga (desde ultimo registro en este Punto/Material)", font=("Segoe UI", 12, "bold"))
    app.chk_prorrateo.select()
    app.chk_prorrateo.grid(row=3, column=0, columnspan=4, padx=10, pady=8, sticky="w")

    ctk.CTkButton(form, text="Registrar en Parte Diario", width=210, height=36, fg_color="#1D6F42", command=lambda: guardar_registro_pd(app)).grid(row=3, column=4, columnspan=2, padx=10, pady=8, sticky="e")

    cols = ("id", "fecha", "tipo", "punto", "material", "detalle", "cantidad", "unidad", "comp_empresa", "observacion")
    app.tree_pd = ttk.Treeview(app.frame_partes, columns=cols, show="headings", height=15)
    for c in cols:
        app.tree_pd.heading(c, text=c.capitalize())
        app.tree_pd.column(c, width=115, anchor="center" if c in ("id", "fecha", "cantidad", "unidad") else "w")
    app.tree_pd.pack(fill="both", expand=True, padx=10, pady=6)
    refrescar_combos_pd(app)
    cargar_tabla_pd(app)

def autocompletar_mat_pd(app, mat):
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT detalle, unidad FROM materiales_pd WHERE material = ?", (mat,))
    r = cur.fetchone()
    conn.close()
    if r:
        app.pd_detalle.delete(0, "end")
        app.pd_detalle.insert(0, r.__getitem__(0) or "")
        if r.__getitem__(1):
            app.pd_unidad.set(r.__getitem__(1))

def refrescar_combos_pd(app):
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT punto FROM registros_pd WHERE punto != '' ORDER BY punto")
    pts = list(r.__getitem__(0) for r in cur.fetchall())
    cur.execute("SELECT DISTINCT material FROM materiales_pd ORDER BY material")
    mats = list(r.__getitem__(0) for r in cur.fetchall())
    conn.close()
    base_pts = list(("Bat15", "Bat33", "Base RDLS"))
    todos_pts = sorted(list(set(base_pts + pts)))
    app.pd_punto.configure(values=todos_pts)
    app.pd_punto_filtro.configure(values=list(("Todos",)) + todos_pts)
    app.pd_material.configure(values=mats if mats else list(("",)))

def guardar_registro_pd(app):
    tipo = app.pd_tipo.get()
    fecha_str = app.pd_fecha_carga.get().strip()
    punto = app.pd_punto.get().strip()
    mat = app.pd_material.get().strip()
    det = app.pd_detalle.get().strip()
    uni = app.pd_unidad.get().strip()
    comp = app.pd_comp.get().strip()
    obs = app.pd_obs.get().strip()
    try:
        fecha_actual = datetime.strptime(fecha_str, "%Y-%m-%d").date()
        cant_total = float(app.pd_cant.get().strip().replace(",", "."))
        if cant_total <= 0:
            raise ValueError
    except Exception:
        messagebox.showerror("Dato invalido", "Verifica que la fecha sea AAAA-MM-DD y la cantidad sea mayor a 0.")
        return
    if not punto or not mat:
        messagebox.showerror("Faltan datos", "Punto/Bateria y Material son obligatorios.")
        return

    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO materiales_pd (material, detalle, unidad) VALUES (?, ?, ?)", (mat, det, uni))

    fechas_a_cargar = list((fecha_actual,))
    if app.chk_prorrateo.get() == 1 and tipo == "Dosificacion / Salida":
        cur.execute("SELECT MAX(fecha) FROM registros_pd WHERE punto = ? AND material = ? AND tipo = 'Dosificacion / Salida' AND fecha < ?", (punto, mat, fecha_str))
        ult = cur.fetchone().__getitem__(0)
        if ult:
            fecha_ult = datetime.strptime(ult, "%Y-%m-%d").date()
            dias_diff = (fecha_actual - fecha_ult).days
            if dias_diff > 1:
                fechas_a_cargar = list(fecha_ult + timedelta(days=i) for i in range(1, dias_diff + 1))

    n_dias = len(fechas_a_cargar)
    dosis_diaria = round(cant_total / n_dias, 2)
    nota_prorrateo = f" [Prorrateo {n_dias} dias - Total: {cant_total:g}]" if n_dias > 1 else ""

    for f_dia in fechas_a_cargar:
        cur.execute(
            "INSERT INTO registros_pd (fecha, tipo, punto, material, detalle, cantidad, unidad, comp_empresa, estado, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (f_dia.strftime("%Y-%m-%d"), tipo, punto, mat, det, dosis_diaria, uni, comp, "OK", (obs + nota_prorrateo).strip())
        )

    conn.commit()
    conn.close()
    app.pd_cant.delete(0, "end")
    app.pd_obs.delete(0, "end")
    app.pd_fecha_filtro.delete(0, "end")
    app.pd_fecha_filtro.insert(0, fecha_str)
    refrescar_combos_pd(app)
    cargar_tabla_pd(app)
    if n_dias > 1:
        messagebox.showinfo("Prorrateo aplicado", f"Se distribuyeron {cant_total:g} {uni} en {n_dias} dias ({dosis_diaria:g} {uni}/dia) desde {fechas_a_cargar.__getitem__(0)} hasta {fecha_actual}.")
    else:
        messagebox.showinfo("Guardado", "Registro cargado en el Parte Diario.")

def obtener_datos_parte(app):
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    q = "SELECT id, fecha, tipo, punto, material, detalle, cantidad, unidad, comp_empresa, observacion FROM registros_pd WHERE fecha = ?"
    params = list((f,))
    if p and p != "Todos":
        q += " AND punto = ?"
        params.append(p)
    q += " ORDER BY tipo, punto, id"
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(q, params)
    rows = cur.fetchall()
    conn.close()
    return rows

def cargar_tabla_pd(app):
    for i in app.tree_pd.get_children():
    app.tree_pd.delete(i)
    for r in obtener_datos_parte(app):
    v = list(r)
    v.setitem(6, f"{v.getitem(6):g}")
    app.tree_pd.insert("", "end", values=v)
def exportar_pd(app):
    rows = obtener_datos_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    ing = list((r.getitem(3), r.getitem(4), r.getitem(5), r.getitem(6), r.getitem(7), r.getitem(8), r.getitem(9)) for r in rows if r.getitem(2) == "Ingreso")
    sal = list((r.getitem(3), r.getitem(4), r.getitem(5), r.getitem(6), r.getitem(7), r.getitem(8), r.getitem(9)) for r in rows if r.getitem(2) != "Ingreso")
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Parte_Diario_RDLS_{f}.xlsx")
    if ruta:
    generar_parte_diario_xlsx(ruta, f, p, ing, sal, app.cfg.get("empresa_header", "RDLS"), abrir_auto=True)
def vista_previa_pd(app):
    rows = obtener_datos_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    ing = list((r.getitem(3), r.getitem(4), r.getitem(5), r.getitem(6), r.getitem(7), r.getitem(8), r.getitem(9)) for r in rows if r.getitem(2) == "Ingreso")
    sal = list((r.getitem(3), r.getitem(4), r.getitem(5), r.getitem(6), r.getitem(7), r.getitem(8), r.getitem(9)) for r in rows if r.getitem(2) != "Ingreso")
    previsualizar_parte(app, f, p, ing, sal)
    def importar_master_xlsm(app):
    ruta = filedialog.askopenfilename(filetypes=list((("Excel Macro / Libro", "*.xlsm *.xlsx"),)))
    if not ruta:
    return
    try:
    wb = openpyxl.load_workbook(ruta, data_only=True)
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    imp = 0
    for hoja, tipo_reg in list((("Ingreso", "Ingreso"), ("Salida", "Dosificacion / Salida"))):
    if hoja in wb.sheetnames:
    ws = wb.getitem(hoja)
    for r in range(2, ws.max_row + 1):
    f_val = ws.cell(row=r, column=1).value
    mat = ws.cell(row=r, column=5).value
    cant = ws.cell(row=r, column=7).value
    if not f_val or not mat or cant is None:
    continue
    f_str = f_val.strftime("%Y-%m-%d") if isinstance(f_val, datetime) else str(f_val).getitem(slice(0, 10))
    emp = str(ws.cell(row=r, column=2).value or "")
    comp = str(ws.cell(row=r, column=3).value or "")
    det = str(ws.cell(row=r, column=6).value or "")
    uni = str(ws.cell(row=r, column=8).value or "")
    ori = str(ws.cell(row=r, column=9).value or "Base RDLS").strip()
    est = str(ws.cell(row=r, column=10).value or "")
    obs = str(ws.cell(row=r, column=12).value or "")
    cur.execute("INSERT OR IGNORE INTO materiales_pd (material, detalle, unidad) VALUES (?, ?, ?)", (str(mat).strip(), det, uni))
    cur.execute("INSERT INTO registros_pd (fecha, tipo, punto, material, detalle, cantidad, unidad, comp_empresa, estado, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, tipo_reg, ori, str(mat).strip(), det, float(cant), uni, f"{emp} {comp}".strip(), est, obs))
    imp += 1
    conn.commit()
    conn.close()
    refrescar_combos_pd(app)
    cargar_tabla_pd(app)
    messagebox.showinfo("Migracion exitosa", f"Se importaron {imp} registros historicos desde tu archivo Master.")
    except Exception as e:
    messagebox.showerror("Error al importar", str(e))
