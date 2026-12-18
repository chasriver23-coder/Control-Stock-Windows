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
    cur.execute("CREATE TABLE IF NOT EXISTS registros_pd (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, hora TEXT NOT NULL, tipo TEXT NOT NULL, punto TEXT NOT NULL, material TEXT NOT NULL, detalle TEXT, consumo_real REAL NOT NULL, dosis_24hs REAL NOT NULL, unidad TEXT, comp_empresa TEXT, observacion TEXT)")
    conn.commit()
    conn.close()

def armar_sistema_partes(app):
    init_db_partes(app.db_partes)
    top = ctk.CTkFrame(app.frame_partes, fg_color="#243B53", corner_radius=8)
    top.pack(fill="x", padx=10, pady=(8, 6))

    ctk.CTkLabel(top, text="Fecha Parte:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(10, 4), pady=8)
    app.pd_fecha_filtro = ctk.CTkEntry(top, width=105)
    app.pd_fecha_filtro.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_filtro.pack(side="left", padx=4)

    ctk.CTkLabel(top, text="Punto:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.pd_punto_filtro = ctk.CTkComboBox(top, values=list(("Todos",)), width=130, command=lambda _: cargar_tabla_pd(app))
    app.pd_punto_filtro.pack(side="left", padx=4)

    ctk.CTkButton(top, text="Ver Fecha", width=85, command=lambda: cargar_tabla_pd(app)).pack(side="left", padx=4)
    ctk.CTkButton(top, text="Exportar Excel", width=135, fg_color="#1D6F42", hover_color="#145230", command=lambda: exportar_pd(app)).pack(side="right", padx=5)
    ctk.CTkButton(top, text="Vista Previa / Imprimir", width=165, fg_color="#2B547E", command=lambda: vista_previa_pd(app)).pack(side="right", padx=5)
    ctk.CTkButton(top, text="Importar Master", width=135, fg_color="#B45F06", hover_color="#8A4804", command=lambda: importar_master_xlsm(app)).pack(side="right", padx=5)

    form = ctk.CTkFrame(app.frame_partes)
    form.pack(fill="x", padx=10, pady=4)

    ctk.CTkLabel(form, text="Tipo:").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    app.pd_tipo = ctk.CTkComboBox(form, values=list(("Dosificacion / Salida", "Ingreso")), width=170)
    app.pd_tipo.grid(row=0, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Fecha (AAAA-MM-DD):").grid(row=0, column=2, padx=6, pady=4, sticky="w")
    app.pd_fecha_carga = ctk.CTkEntry(form, width=110)
    app.pd_fecha_carga.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_carga.grid(row=0, column=3, padx=6, pady=4, sticky="w")

    ctk.CTkLabel(form, text="Hora (HH:MM):").grid(row=0, column=4, padx=6, pady=4, sticky="w")
    app.pd_hora_carga = ctk.CTkEntry(form, width=85)
    app.pd_hora_carga.insert(0, datetime.now().strftime("%H:%M"))
    app.pd_hora_carga.grid(row=0, column=5, padx=6, pady=4, sticky="w")

    ctk.CTkLabel(form, text="Punto/Bateria *:").grid(row=1, column=0, padx=6, pady=4, sticky="w")
    app.pd_punto = ctk.CTkComboBox(form, values=list(("Bat15", "Bat33", "Base RDLS")), width=170)
    app.pd_punto.set("Bat15")
    app.pd_punto.grid(row=1, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Material *:").grid(row=1, column=2, padx=6, pady=4, sticky="w")
    app.pd_material = ctk.CTkComboBox(form, values=list(("",)), width=175, command=lambda v: autocompletar_mat_pd(app, v))
    app.pd_material.set("")
    app.pd_material.grid(row=1, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Detalle:").grid(row=1, column=4, padx=6, pady=4, sticky="w")
    app.pd_detalle = ctk.CTkEntry(form, width=170)
    app.pd_detalle.grid(row=1, column=5, padx=6, pady=4)

    ctk.CTkLabel(form, text="Consumo Real *:").grid(row=2, column=0, padx=6, pady=4, sticky="w")
    app.pd_cant = ctk.CTkEntry(form, width=170, placeholder_text="Consumo desde ult. carga")
    app.pd_cant.grid(row=2, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Unidad:").grid(row=2, column=2, padx=6, pady=4, sticky="w")
    app.pd_unidad = ctk.CTkComboBox(form, values=list(("Lts", "Kg", "Unid", "Tambores")), width=110)
    app.pd_unidad.grid(row=2, column=3, padx=6, pady=4, sticky="w")

    ctk.CTkLabel(form, text="Comp./Empresa:").grid(row=2, column=4, padx=6, pady=4, sticky="w")
    app.pd_comp = ctk.CTkEntry(form, width=170, placeholder_text="N° Comp / Empresa")
    app.pd_comp.grid(row=2, column=5, padx=6, pady=4)

    ctk.CTkLabel(form, text="Observacion:").grid(row=3, column=0, padx=6, pady=4, sticky="w")
    app.pd_obs = ctk.CTkEntry(form, width=480, placeholder_text="Notas adicionales...")
    app.pd_obs.grid(row=3, column=1, columnspan=3, padx=6, pady=4, sticky="w")

    app.chk_prorrateo = ctk.CTkCheckBox(form, text="Calcular Dosis 24hs y prorratear dias sin carga (por hora exacta)", font=("Segoe UI", 12, "bold"))
    app.chk_prorrateo.select()
    app.chk_prorrateo.grid(row=4, column=0, columnspan=4, padx=10, pady=8, sticky="w")

    ctk.CTkButton(form, text="Registrar en Parte Diario", width=210, height=36, fg_color="#1D6F42", command=lambda: guardar_registro_pd(app)).grid(row=4, column=4, columnspan=2, padx=10, pady=8, sticky="e")

    cols = ("id", "fecha", "hora", "tipo", "punto", "material", "detalle", "consumo_real", "dosis_24hs", "unidad", "comp_empresa", "observacion")
    app.tree_pd = ttk.Treeview(app.frame_partes, columns=cols, show="headings", height=14)
    enc_map = {"id": "ID", "fecha": "Fecha", "hora": "Hora", "tipo": "Tipo", "punto": "Punto", "material": "Material", "detalle": "Detalle", "consumo_real": "Cons. Real", "dosis_24hs": "Dosis 24hs", "unidad": "Unid", "comp_empresa": "Comp./Emp.", "observacion": "Observacion"}
    for c in cols:
        app.tree_pd.heading(c, text=enc_map.__getitem__(c))
        app.tree_pd.column(c, width=95, anchor="center" if c in ("id", "fecha", "hora", "consumo_real", "dosis_24hs", "unidad") else "w")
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
    todos_pts = sorted(list(set(list(("Bat15", "Bat33", "Base RDLS")) + pts)))
    app.pd_punto.configure(values=todos_pts)
    app.pd_punto_filtro.configure(values=list(("Todos",)) + todos_pts)
    app.pd_material.configure(values=mats if mats else list(("",)))

def guardar_registro_pd(app):
    tipo = app.pd_tipo.get()
    f_str = app.pd_fecha_carga.get().strip()
    h_str = app.pd_hora_carga.get().strip()
    punto = app.pd_punto.get().strip()
    mat = app.pd_material.get().strip()
    det = app.pd_detalle.get().strip()
    uni = app.pd_unidad.get().strip()
    comp = app.pd_comp.get().strip()
    obs = app.pd_obs.get().strip()

    try:
        dt_actual = datetime.strptime(f"{f_str} {h_str}", "%Y-%m-%d %H:%M")
        consumo_total = float(app.pd_cant.get().strip().replace(",", "."))
        if consumo_total <= 0:
            raise ValueError
    except Exception:
        messagebox.showerror("Dato invalido", "Verifica Fecha (AAAA-MM-DD), Hora (HH:MM) y Consumo mayor a 0.")
        return
    if not punto or not mat:
        messagebox.showerror("Faltan datos", "Punto/Bateria y Material son obligatorios.")
        return

    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO materiales_pd (material, detalle, unidad) VALUES (?, ?, ?)", (mat, det, uni))

    dt_anterior = None
    if app.chk_prorrateo.get() == 1 and tipo == "Dosificacion / Salida":
        cur.execute("SELECT fecha, hora FROM registros_pd WHERE punto = ? AND material = ? AND tipo = 'Dosificacion / Salida' ORDER BY fecha DESC, hora DESC LIMIT 1", (punto, mat))
        ult = cur.fetchone()
        if ult:
            try:
                dt_cand = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
                if dt_cand < dt_actual:
                    dt_anterior = dt_cand
            except Exception:
                pass

    if dt_anterior:
        horas_totales = (dt_actual - dt_anterior).total_seconds() / 3600.0
        dosis_24 = round((consumo_total / horas_totales) * 24.0, 2)
        dias_diff = (dt_actual.date() - dt_anterior.date()).days

        if dias_diff >= 1:
            # Reparte horas reales por cada dia transcurrido y prorratea la hora
            for i in range(1, dias_diff + 1):
                dia_obj = dt_anterior.date() + timedelta(days=i)
                if i < dias_diff:
                    horas_dia = 24.0
                    hora_reg = dt_anterior.strftime("%H:%M")
                else:
                    # Ultimo dia: incluye las 24hs base + diferencia horaria hasta dt_actual
                    horas_dia = horas_totales - (24.0 * (dias_diff - 1))
                    hora_reg = h_str
                real_dia = round((consumo_total / horas_totales) * horas_dia, 2)
                nota = f" [Prorrateo {horas_totales:.1f}hs | RealTot:{consumo_total:g} | 24hs:{dosis_24:g}]"
                cur.execute(
                    "INSERT INTO registros_pd (fecha, hora, tipo, punto, material, detalle, consumo_real, dosis_24hs, unidad, comp_empresa, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (dia_obj.strftime("%Y-%m-%d"), hora_reg, tipo, punto, mat, det, real_dia, dosis_24, uni, comp, (obs + nota).strip())
                )
        else:
            nota = f" [Tramo {horas_totales:.1f}hs | 24hs:{dosis_24:g}]"
            cur.execute(
                "INSERT INTO registros_pd (fecha, hora, tipo, punto, material, detalle, consumo_real, dosis_24hs, unidad, comp_empresa, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (f_str, h_str, tipo, punto, mat, det, round(consumo_total, 2), dosis_24, uni, comp, (obs + nota).strip())
            )
    else:
        dosis_24 = round(consumo_total, 2)
        cur.execute(
            "INSERT INTO registros_pd (fecha, hora, tipo, punto, material, detalle, consumo_real, dosis_24hs, unidad, comp_empresa, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (f_str, h_str, tipo, punto, mat, det, round(consumo_total, 2), dosis_24, uni, comp, obs)
        )

    conn.commit()
    conn.close()
    app.pd_cant.delete(0, "end")
    app.pd_obs.delete(0, "end")
    app.pd_fecha_filtro.delete(0, "end")
    app.pd_fecha_filtro.insert(0, f_str)
    refrescar_combos_pd(app)
    cargar_tabla_pd(app)
    messagebox.showinfo("Registrado", f"Carga guardada.\nConsumo Real: {consumo_total:g} {uni}\nEquivalente a 24hs: {dosis_24:g} {uni}/dia")

def obtener_datos_parte(app):
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    q = "SELECT id, fecha, hora, tipo, punto, material, detalle, consumo_real, dosis_24hs, unidad, comp_empresa, observacion FROM registros_pd WHERE fecha = ?"
    params = list((f,))
    if p and p != "Todos":
        q += " AND punto = ?"
        params.append(p)
    q += " ORDER BY tipo, punto, hora, id"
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
        v.__setitem__(7, f"{v.__getitem__(7):g}")
        v.__setitem__(8, f"{v.__getitem__(8):g}")
        app.tree_pd.insert("", "end", values=v)

def exportar_pd(app):
    rows = obtener_datos_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    ing = list((r.__getitem__(2), r.__getitem__(4), r.__getitem__(5), r.__getitem__(6), r.__getitem__(7), r.__getitem__(8), r.__getitem__(9), r.__getitem__(10), r.__getitem__(11)) for r in rows if r.__getitem__(3) == "Ingreso")
    sal = list((r.__getitem__(2), r.__getitem__(4), r.__getitem__(5), r.__getitem__(6), r.__getitem__(7), r.__getitem__(8), r.__getitem__(9), r.__getitem__(10), r.__getitem__(11)) for r in rows if r.__getitem__(3) != "Ingreso")
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Parte_Diario_RDLS_{f}.xlsx")
    if ruta:
        generar_parte_diario_xlsx(ruta, f, p, ing, sal, app.cfg.get("empresa_header", "RDLS"), abrir_auto=True)

def vista_previa_pd(app):
    rows = obtener_datos_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    p = app.pd_punto_filtro.get()
    ing = list((r.__getitem__(2), r.__getitem__(4), r.__getitem__(5), r.__getitem__(6), r.__getitem__(7), r.__getitem__(8), r.__getitem__(9), r.__getitem__(10), r.__getitem__(11)) for r in rows if r.__getitem__(3) == "Ingreso")
    sal = list((r.__getitem__(2), r.__getitem__(4), r.__getitem__(5), r.__getitem__(6), r.__getitem__(7), r.__getitem__(8), r.__getitem__(9), r.__getitem__(10), r.__getitem__(11)) for r in rows if r.__getitem__(3) != "Ingreso")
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
                ws = wb.__getitem__(hoja)
                for r in range(2, ws.max_row + 1):
                    f_val = ws.cell(row=r, column=1).value
                    mat = ws.cell(row=r, column=5).value
                    cant = ws.cell(row=r, column=7).value
                    if not f_val or not mat or cant is None:
                        continue
                    f_str = f_val.strftime("%Y-%m-%d") if isinstance(f_val, datetime) else str(f_val).__getitem__(slice(0, 10))
                    emp = str(ws.cell(row=r, column=2).value or "")
                    comp = str(ws.cell(row=r, column=3).value or "")
                    det = str(ws.cell(row=r, column=6).value or "")
                    uni = str(ws.cell(row=r, column=8).value or "")
                    ori = str(ws.cell(row=r, column=9).value or "Base RDLS").strip()
                    obs = str(ws.cell(row=r, column=12).value or "")
                    cur.execute("INSERT OR IGNORE INTO materiales_pd (material, detalle, unidad) VALUES (?, ?, ?)", (str(mat).strip(), det, uni))
                    cur.execute("INSERT INTO registros_pd (fecha, hora, tipo, punto, material, detalle, consumo_real, dosis_24hs, unidad, comp_empresa, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, "08:00", tipo_reg, ori, str(mat).strip(), det, float(cant), float(cant), uni, f"{emp} {comp}".strip(), obs))
                    imp += 1
                    conn.commit()
                    conn.close()
        refrescar_combos_pd(app)
        cargar_tabla_pd(app)
        messagebox.showinfo("Migracion exitosa", f"Se importaron {imp} registros historicos.")
    except Exception as e:
        messagebox.showerror("Error al importar", str(e))
