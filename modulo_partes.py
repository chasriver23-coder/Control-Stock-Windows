import sqlite3
from datetime import datetime, timedelta
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from parte_diario_excel import generar_parte_diario_xlsx, previsualizar_parte
from puntos_dosificacion import armar_pestana_puntos, cargar_puntos_y_historial

def init_db_partes(db_partes):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS puntos_dosif (punto TEXT PRIMARY KEY, empresa TEXT, yacimiento TEXT, detalle TEXT, producto TEXT, litros_dia REAL DEFAULT 0, factor_cm REAL DEFAULT 10.83)")
    cur.execute("CREATE TABLE IF NOT EXISTS historial_setpoints (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha_hora TEXT, punto TEXT, empresa TEXT, yacimiento TEXT, producto TEXT, litros_dia REAL, neta_m3 REAL, ppm REAL)")
    cur.execute("CREATE TABLE IF NOT EXISTS mediciones_cm (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, hora TEXT NOT NULL, punto TEXT NOT NULL, empresa TEXT, yacimiento TEXT, producto TEXT, cm_anterior REAL NOT NULL, cm_actual REAL NOT NULL, consumo_real REAL NOT NULL, dosis_24hs REAL NOT NULL, objetivo_dia REAL NOT NULL, desvio REAL NOT NULL, es_recarga INTEGER DEFAULT 0, observacion TEXT)")
    conn.commit()
    conn.close()

def armar_sistema_partes(app):
    init_db_partes(app.db_partes)
    sub_tabs = ctk.CTkTabview(app.frame_partes, segmented_button_selected_color="#1B365D")
    sub_tabs.pack(fill="both", expand=True, padx=8, pady=6)

    app.pd_tab_carga = sub_tabs.add("1. Carga Diaria (cm) y Parte Diario")
    app.pd_tab_puntos = sub_tabs.add("2. Puntos de Dosificacion y Setpoints (Lts/dia)")

    armar_pestana_puntos(app)
    cargar_puntos_y_historial(app)

    # Barra de filtros e impresion del Parte Diario
    top = ctk.CTkFrame(app.pd_tab_carga, fg_color="#243B53", corner_radius=8)
    top.pack(fill="x", padx=10, pady=(6, 4))

    ctk.CTkLabel(top, text="Fecha Parte:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(10, 4), pady=8)
    app.pd_fecha_filtro = ctk.CTkEntry(top, width=105)
    app.pd_fecha_filtro.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_filtro.pack(side="left", padx=4)

    ctk.CTkLabel(top, text="Empresa:", text_color="white", font=("Segoe UI", 12, "bold")).pack(side="left", padx=(8, 4))
    app.pd_emp_filtro = ctk.CTkComboBox(top, values=list(("Todas",)), width=140, command=lambda _: cargar_tabla_pd(app))
    app.pd_emp_filtro.pack(side="left", padx=4)

    ctk.CTkButton(top, text="Ver Parte", width=85, command=lambda: cargar_tabla_pd(app)).pack(side="left", padx=4)
    ctk.CTkButton(top, text="Exportar Parte Excel", width=155, fg_color="#1D6F42", hover_color="#145230", command=lambda: exportar_pd(app)).pack(side="right", padx=6)
    ctk.CTkButton(top, text="Vista Previa / Imprimir", width=165, fg_color="#2B547E", command=lambda: vista_previa_pd(app)).pack(side="right", padx=6)

    # Formulario rapido: Punto + Fecha + Hora + Altura (cm)
    form = ctk.CTkFrame(app.pd_tab_carga)
    form.pack(fill="x", padx=10, pady=4)

    ctk.CTkLabel(form, text="Punto Dosificacion *:").grid(row=0, column=0, padx=8, pady=6, sticky="w")
    app.pd_punto = ctk.CTkComboBox(form, values=list(("",)), width=180, command=lambda v: mostrar_info_punto(app, v))
    app.pd_punto.set("")
    app.pd_punto.grid(row=0, column=1, padx=8, pady=6)

    ctk.CTkLabel(form, text="Fecha (AAAA-MM-DD) *:").grid(row=0, column=2, padx=8, pady=6, sticky="w")
    app.pd_fecha_carga = ctk.CTkEntry(form, width=115)
    app.pd_fecha_carga.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_carga.grid(row=0, column=3, padx=8, pady=6, sticky="w")

    ctk.CTkLabel(form, text="Hora (HH:MM) *:").grid(row=0, column=4, padx=8, pady=6, sticky="w")
    app.pd_hora_carga = ctk.CTkEntry(form, width=90)
    app.pd_hora_carga.insert(0, datetime.now().strftime("%H:%M"))
    app.pd_hora_carga.grid(row=0, column=5, padx=8, pady=6, sticky="w")

    ctk.CTkLabel(form, text="Altura Regla (cm) *:").grid(row=1, column=0, padx=8, pady=6, sticky="w")
    app.pd_cm = ctk.CTkEntry(form, width=180, placeholder_text="Ej. 84.5 (1cm = 10.83L)")
    app.pd_cm.grid(row=1, column=1, padx=8, pady=6)

    ctk.CTkLabel(form, text="Observaciones:").grid(row=1, column=2, padx=8, pady=6, sticky="w")
    app.pd_obs = ctk.CTkEntry(form, width=330, placeholder_text="Opcional (ej. Tanque recargado / bomba purgada)")
    app.pd_obs.grid(row=1, column=3, columnspan=3, padx=8, pady=6, sticky="w")

    app.lbl_info_punto = ctk.CTkLabel(form, text="Selecciona un punto de dosificacion para ver su empresa, producto, objetivo Lts/dia y ultima lectura en cm.", text_color="#1B365D", font=("Segoe UI", 11, "bold"))
    app.lbl_info_punto.grid(row=2, column=0, columnspan=6, padx=10, pady=4, sticky="w")

    app.chk_recarga = ctk.CTkCheckBox(form, text="Es recarga / llenado de tanque (reinicia nivel cm sin calcular consumo)", font=("Segoe UI", 11))
    app.chk_recarga.grid(row=3, column=0, columnspan=3, padx=10, pady=6, sticky="w")

    app.chk_prorrateo = ctk.CTkCheckBox(form, text="Prorratear dosis a 24hs en dias sin carga (sabados/domingos)", font=("Segoe UI", 11, "bold"))
    app.chk_prorrateo.select()
    app.chk_prorrateo.grid(row=3, column=3, columnspan=2, padx=8, pady=6, sticky="w")

    ctk.CTkButton(form, text="Registrar Medicion (cm)", width=200, height=36, fg_color="#1D6F42", command=lambda: registrar_medicion_cm(app)).grid(row=3, column=5, padx=10, pady=6, sticky="e")

    cols = ("hora", "empresa", "yacimiento", "punto", "producto", "cm_ant", "cm_act", "real", "d24", "obj", "desvio", "obs")
    app.tree_pd = ttk.Treeview(app.pd_tab_carga, columns=cols, show="headings", height=14)
    headers = {"hora": "Hora", "empresa": "Empresa", "yacimiento": "Yacimiento", "punto": "Punto", "producto": "Producto", "cm_ant": "cm Ant.", "cm_act": "cm Act.", "real": "Cons. Real (L)", "d24": "Dosis 24hs (L)", "obj": "Obj. (L/d)", "desvio": "Desvio (L)", "obs": "Observaciones"}
    for c in cols:
        app.tree_pd.heading(c, text=headers.__getitem__(c))
        app.tree_pd.column(c, width=92, anchor="center" if c not in ("empresa", "yacimiento", "producto", "obs") else "w")
    app.tree_pd.pack(fill="both", expand=True, padx=10, pady=6)

    app.refrescar_lista_puntos_carga = lambda: refrescar_puntos_pd(app)
    refrescar_puntos_pd(app)
    cargar_tabla_pd(app)
def refrescar_puntos_pd(app):
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT punto FROM puntos_dosif ORDER BY punto")
    pts = list(r.__getitem__(0) for r in cur.fetchall())
    cur.execute("SELECT DISTINCT empresa FROM puntos_dosif WHERE empresa != '' ORDER BY empresa")
    emps = list(r.__getitem__(0) for r in cur.fetchall())
    conn.close()
    app.pd_punto.configure(values=pts if pts else list(("",)))
    app.pd_emp_filtro.configure(values=list(("Todas",)) + emps)
    if pts and not app.pd_punto.get():
        app.pd_punto.set(pts.__getitem__(0))
        mostrar_info_punto(app, pts.__getitem__(0))

def mostrar_info_punto(app, pto):
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT empresa, yacimiento, producto, litros_dia, factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
    info = cur.fetchone()
    cur.execute("SELECT fecha, hora, cm_actual FROM mediciones_cm WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()
    conn.close()
    if info:
        ult_txt = f"Ultima lectura: {ult.__getitem__(2):g} cm ({ult.__getitem__(0)} {ult.__getitem__(1)})" if ult else "Sin lecturas previas (primera carga fijara nivel base)"
        app.lbl_info_punto.configure(text=f"Empresa: {info.__getitem__(0)} | Yacimiento: {info.__getitem__(1)} | Quimico: {info.__getitem__(2)} | Objetivo: {info.__getitem__(3):g} Lts/dia | Factor: {info.__getitem__(4):g} L/cm  -->  {ult_txt}")

def registrar_medicion_cm(app):
    pto = app.pd_punto.get().strip()
    f_str = app.pd_fecha_carga.get().strip()
    h_str = app.pd_hora_carga.get().strip()
    obs = app.pd_obs.get().strip()
    try:
        dt_actual = datetime.strptime(f"{f_str} {h_str}", "%Y-%m-%d %H:%M")
        cm_actual = float(app.pd_cm.get().strip().replace(",", "."))
    except Exception:
        messagebox.showerror("Dato invalido", "Verifica Fecha (AAAA-MM-DD), Hora (HH:MM) y Altura en cm.")
        return

    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT empresa, yacimiento, producto, litros_dia, factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
    p_info = cur.fetchone()
    if not p_info:
        conn.close()
        messagebox.showerror("Punto inexistente", "Primero carga el punto en la pestana '2. Puntos de Dosificacion y Setpoints'.")
        return

    emp, yac, prod, obj_dia, factor_cm = p_info
    cur.execute("SELECT fecha, hora, cm_actual FROM mediciones_cm WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()

    # Si es primera lectura o recarga de tanque, solo registra el nuevo nivel cm
    if not ult or app.chk_recarga.get() == 1:
        nota = "Recarga / Nivel inicial registrado" if app.chk_recarga.get() == 1 else "Lectura inicial de nivel"
        cur.execute(
            "INSERT INTO mediciones_cm (fecha, hora, punto, empresa, yacimiento, producto, cm_anterior, cm_actual, consumo_real, dosis_24hs, objetivo_dia, desvio, es_recarga, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, 0, 1, ?)",
            (f_str, h_str, pto, emp, yac, prod, cm_actual, cm_actual, obj_dia, f"{nota}. {obs}".strip())
        )
        conn.commit()
        conn.close()
        app.pd_cm.delete(0, "end")
        app.chk_recarga.deselect()
        mostrar_info_punto(app, pto)
        cargar_tabla_pd(app)
        messagebox.showinfo("Nivel registrado", f"Nivel base fijado en {cm_actual:g} cm para {pto}.")
        return

    dt_ant = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
    cm_ant = ult.__getitem__(2)
    if dt_actual <= dt_ant:
        conn.close()
        messagebox.showerror("Fecha/Hora invalida", f"La medicion debe ser posterior a la ultima ({ult.__getitem__(0)} {ult.__getitem__(1)}).")
        return
    if cm_actual > cm_ant:
        conn.close()
        messagebox.showwarning("Nivel mayor al anterior", f"La altura ({cm_actual:g} cm) es mayor a la anterior ({cm_ant:g} cm). Si cargaron quimico en el tanque, tilda la casilla 'Es recarga / llenado de tanque'.")
        return

    cm_diff = cm_ant - cm_actual
    consumo_total_lts = round(cm_diff * factor_cm, 2)
    horas_totales = (dt_actual - dt_ant).total_seconds() / 3600.0
    dosis_24hs = round((consumo_total_lts / horas_totales) * 24.0, 2)
    desvio_24hs = round(dosis_24hs - obj_dia, 2)
    dias_diff = (dt_actual.date() - dt_ant.date()).days

    if app.chk_prorrateo.get() == 1 and dias_diff >= 1:
        cm_por_hora = cm_diff / horas_totales
        cm_cursor = cm_ant
        for i in range(1, dias_diff + 1):
            dia_obj = dt_ant.date() + timedelta(days=i)
            if i < dias_diff:
                horas_dia = 24.0
                hora_reg = dt_ant.strftime("%H:%M")
            else:
                horas_dia = horas_totales - (24.0 * (dias_diff - 1))
                hora_reg = h_str
            cm_sig = round(cm_cursor - (cm_por_hora * horas_dia), 2) if i < dias_diff else cm_actual
            real_dia = round((consumo_total_lts / horas_totales) * horas_dia, 2)
            nota = f"Prorrateo {horas_totales:.1f}hs ({cm_diff:g}cm={consumo_total_lts:g}L). {obs}".strip()
            cur.execute(
                "INSERT INTO mediciones_cm (fecha, hora, punto, empresa, yacimiento, producto, cm_anterior, cm_actual, consumo_real, dosis_24hs, objetivo_dia, desvio, es_recarga, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)",
                (dia_obj.strftime("%Y-%m-%d"), hora_reg, pto, emp, yac, prod, round(cm_cursor, 2), cm_sig, real_dia, dosis_24hs, obj_dia, desvio_24hs, nota)
            )
            cm_cursor = cm_sig
    else:
        nota = f"Tramo {horas_totales:.1f}hs ({cm_diff:g}cm). {obs}".strip()
        cur.execute(
            "INSERT INTO mediciones_cm (fecha, hora, punto, empresa, yacimiento, producto, cm_anterior, cm_actual, consumo_real, dosis_24hs, objetivo_dia, desvio, es_recarga, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)",
            (f_str, h_str, pto, emp, yac, prod, cm_ant, cm_actual, consumo_total_lts, dosis_24hs, obj_dia, desvio_24hs, nota)
        )

    conn.commit()
    conn.close()
    app.pd_cm.delete(0, "end")
    app.pd_obs.delete(0, "end")
    app.pd_fecha_filtro.delete(0, "end")
    app.pd_fecha_filtro.insert(0, f_str)
    mostrar_info_punto(app, pto)
    cargar_tabla_pd(app)
    messagebox.showinfo("Medicion Registrada", f"Diferencia: {cm_diff:g} cm ({consumo_total_lts:g} Lts)\nDosis normalizada a 24hs: {dosis_24hs:g} Lts/dia (Objetivo: {obj_dia:g} Lts/dia)")

def obtener_filas_parte(app):
    f = app.pd_fecha_filtro.get().strip()
    emp = app.pd_emp_filtro.get()
    q = "SELECT hora, empresa, yacimiento, punto, producto, cm_anterior, cm_actual, consumo_real, dosis_24hs, objetivo_dia, desvio, observacion FROM mediciones_cm WHERE fecha = ?"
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

def exportar_pd(app):
    filas = obtener_filas_parte(app)
    if not filas:
        messagebox.showwarning("Sin datos", "No hay mediciones en esta fecha para exportar.")
        return
    f = app.pd_fecha_filtro.get().strip()
    emp = app.pd_emp_filtro.get()
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Parte_Diario_RDLS_{f}.xlsx")
    if ruta:
        generar_parte_diario_xlsx(ruta, f, f"Empresa: {emp}", filas, app.cfg.get("empresa_header", "RDLS"), abrir_auto=True)

def vista_previa_pd(app):
    filas = obtener_filas_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    emp = app.pd_emp_filtro.get()
    previsualizar_parte(app, f, f"Empresa: {emp}", filas)


