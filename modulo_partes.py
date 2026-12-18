from generador_mensual_excel import exportar_libro_mensual_rdls
from planta_calidad import armar_pestana_planta, cargar_datos_planta
import sqlite3
from datetime import datetime, timedelta
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from parte_diario_excel import generar_parte_diario_xlsx, previsualizar_parte
from puntos_dosificacion import armar_pestana_puntos, cargar_puntos_y_historial

def init_db_partes(db_partes):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS puntos_dosif (punto TEXT PRIMARY KEY, colector TEXT, empresa TEXT, yacimiento TEXT, producto TEXT, litros_dia REAL DEFAULT 0, ppm REAL DEFAULT 0, factor_cm REAL DEFAULT 10.83, id_orden INTEGER DEFAULT 0)")
    cur.execute("CREATE TABLE IF NOT EXISTS historial_setpoints (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha_hora TEXT, punto TEXT, empresa TEXT, yacimiento TEXT, producto TEXT, litros_dia REAL, neta_m3 REAL, ppm REAL)")
    cur.execute("CREATE TABLE IF NOT EXISTS mediciones_skid (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, hora TEXT NOT NULL, punto TEXT NOT NULL, empresa TEXT, yacimiento TEXT, producto TEXT, cm_ini REAL NOT NULL, stk_ini REAL NOT NULL, cm_fin REAL NOT NULL, stk_fin REAL NOT NULL, consumo_real REAL NOT NULL, dosis_24hs REAL NOT NULL, objetivo_dia REAL NOT NULL, desvio REAL NOT NULL, cm_relleno REAL NOT NULL, stk_con_relleno REAL NOT NULL, observacion TEXT)")
    conn.commit()
    conn.close()

def armar_sistema_partes(app):
    init_db_partes(app.db_partes)
    sub_tabs = ctk.CTkTabview(app.frame_partes, segmented_button_selected_color="#1B365D")
    sub_tabs.pack(fill="both", expand=True, padx=8, pady=6)

    app.pd_tab_carga = sub_tabs.add("1. Carga Diaria Skid (cm) y Parte Diario")
    app.pd_tab_puntos = sub_tabs.add("2. Puntos de Dosificacion y Coeficientes")
        app.pd_tab_planta = sub_tabs.add("3. Colchon, Ramales, TK02 y Novedades")
    armar_pestana_planta(app)

    armar_pestana_puntos(app)
    cargar_puntos_y_historial(app)

    # Barra superior de filtros e impresion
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

    # Formulario con 2 campos de cm: Consumo (antes de rellenar) + Relleno final del Skid
    form = ctk.CTkFrame(app.pd_tab_carga)
    form.pack(fill="x", padx=10, pady=4)

    ctk.CTkLabel(form, text="Punto Dosificacion *:").grid(row=0, column=0, padx=8, pady=5, sticky="w")
    app.pd_punto = ctk.CTkComboBox(form, values=list(("",)), width=170, command=lambda v: mostrar_info_punto(app, v))
    app.pd_punto.set("")
    app.pd_punto.grid(row=0, column=1, padx=8, pady=5)

    ctk.CTkLabel(form, text="Fecha (AAAA-MM-DD) *:").grid(row=0, column=2, padx=8, pady=5, sticky="w")
    app.pd_fecha_carga = ctk.CTkEntry(form, width=115)
    app.pd_fecha_carga.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_carga.grid(row=0, column=3, padx=8, pady=5, sticky="w")

    ctk.CTkLabel(form, text="Hora (HH:MM) *:").grid(row=0, column=4, padx=8, pady=5, sticky="w")
    app.pd_hora_carga = ctk.CTkEntry(form, width=90)
    app.pd_hora_carga.insert(0, datetime.now().strftime("%H:%M"))
    app.pd_hora_carga.grid(row=0, column=5, padx=8, pady=5, sticky="w")

    ctk.CTkLabel(form, text="1) cm Consumo (Antes Relleno) *:").grid(row=1, column=0, padx=8, pady=5, sticky="w")
    app.pd_cm_consumo = ctk.CTkEntry(form, width=170, placeholder_text="Ej. 8 (nivel actual regla)")
    app.pd_cm_consumo.grid(row=1, column=1, padx=8, pady=5)

    ctk.CTkLabel(form, text="2) cm Relleno Skid (Opcional):").grid(row=1, column=2, padx=8, pady=5, sticky="w")
    app.pd_cm_relleno = ctk.CTkEntry(form, width=140, placeholder_text="Ej. 93.5 (si repuso)")
    app.pd_cm_relleno.grid(row=1, column=3, padx=8, pady=5, sticky="w")

    ctk.CTkLabel(form, text="Observaciones:").grid(row=1, column=4, padx=8, pady=5, sticky="w")
    app.pd_obs = ctk.CTkEntry(form, width=220, placeholder_text="Notas / Remito reposicion")
    app.pd_obs.grid(row=1, column=5, padx=8, pady=5, sticky="w")

    app.lbl_info_punto = ctk.CTkLabel(form, text="Selecciona un punto para ver su Empresa, Quimico, Objetivo Lts/dia, Coeficiente L/cm y Stock Inicial.", text_color="#1B365D", font=("Segoe UI", 11, "bold"))
    app.lbl_info_punto.grid(row=2, column=0, columnspan=6, padx=10, pady=4, sticky="w")

    app.chk_inicial = ctk.CTkCheckBox(form, text="Fijar solo como nivel inicial base (primera carga del punto)", font=("Segoe UI", 11))
    app.chk_inicial.grid(row=3, column=0, columnspan=2, padx=10, pady=6, sticky="w")

    app.chk_prorrateo = ctk.CTkCheckBox(form, text="Prorratear dosis a 24hs en dias sin carga (sabados/domingos)", font=("Segoe UI", 11, "bold"))
    app.chk_prorrateo.select()
    app.chk_prorrateo.grid(row=3, column=2, columnspan=3, padx=8, pady=6, sticky="w")

    ctk.CTkButton(form, text="Registrar Medicion Skid", width=200, height=36, fg_color="#1D6F42", command=lambda: registrar_medicion_skid(app)).grid(row=3, column=5, padx=10, pady=6, sticky="e")

    cols = ("hora", "empresa", "yacimiento", "punto", "producto", "cm_ini", "stk_ini", "cm_fin", "stk_fin", "real", "d24", "obj", "desv", "cm_rell", "stk_rell", "obs")
    app.tree_pd = ttk.Treeview(app.pd_tab_carga, columns=cols, show="headings", height=14)
    headers = {"hora": "Hora", "empresa": "Empresa", "yacimiento": "Yacimiento", "punto": "Punto", "producto": "Producto", "cm_ini": "cm Ini", "stk_ini": "Stk Ini(L)", "cm_fin": "cm Fin", "stk_fin": "Stk Fin(L)", "real": "Cons.Real(L)", "d24": "24hs(L)", "obj": "Obj(L/d)", "desv": "Desvio", "cm_rell": "cm Rell.", "stk_rell": "Stk+Rell(L)", "obs": "Observaciones"}
    for c in cols:
        app.tree_pd.heading(c, text=headers.__getitem__(c))
        app.tree_pd.column(c, width=76, anchor="center" if c not in ("empresa", "yacimiento", "producto", "obs") else "w")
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
    cur.execute("SELECT fecha, hora, cm_relleno, stk_con_relleno FROM mediciones_skid WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()
    conn.close()
    if info:
        coef = info.__getitem__(4)
        ult_txt = f"Nivel Inicial Base: {ult.__getitem__(2):g} cm ({ult.__getitem__(3):g} Lts) del {ult.__getitem__(0)} {ult.__getitem__(1)}" if ult else "Sin nivel previo (tilda 'Fijar nivel inicial' en la primera carga)"
        app.lbl_info_punto.configure(text=f"{info.__getitem__(0)} - {info.__getitem__(1)} | Quimico: {info.__getitem__(2)} | Obj: {info.__getitem__(3):g} L/d | Coef: {coef:g} L/cm  -->  {ult_txt}")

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
        messagebox.showerror("Dato invalido", "Verifica Fecha (AAAA-MM-DD), Hora (HH:MM) y los valores en cm.")
        return

    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT empresa, yacimiento, producto, litros_dia, factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
    p_info = cur.fetchone()
    if not p_info:
        conn.close()
        messagebox.showerror("Punto inexistente", "Primero carga el punto en la pestana '2. Puntos de Dosificacion y Coeficientes'.")
        return

    emp, yac, prod, obj_dia, coef = p_info
    cur.execute("SELECT fecha, hora, cm_relleno FROM mediciones_skid WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()

    # Primera carga base del Skid
    if not ult or app.chk_inicial.get() == 1:
        stk_base = round(cm_rell * coef, 2)
        cur.execute(
            "INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, ?, 0, ?, ?, ?)",
            (f_str, h_str, pto, emp, yac, prod, cm_rell, stk_base, cm_rell, stk_base, obj_dia, cm_rell, stk_base, f"Nivel inicial fijado. {obs}".strip())
        )
        conn.commit()
        conn.close()
        app.pd_cm_consumo.delete(0, "end")
        app.pd_cm_relleno.delete(0, "end")
        app.chk_inicial.deselect()
        mostrar_info_punto(app, pto)
        cargar_tabla_pd(app)
        messagebox.showinfo("Nivel Inicial", f"Stock inicial del Skid fijado en {cm_rell:g} cm ({stk_base:g} Lts).")
        return

    dt_ant = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
    cm_ini = ult.__getitem__(2)
    if dt_actual <= dt_ant:
        conn.close()
        messagebox.showerror("Fecha/Hora invalida", f"La medicion debe ser posterior a la ultima ({ult.__getitem__(0)} {ult.__getitem__(1)}).")
        return
    if cm_fin > cm_ini:
        conn.close()
        messagebox.showwarning("Error de lectura", f"El nivel de consumo ({cm_fin:g} cm) no puede ser mayor al nivel inicial ({cm_ini:g} cm). Carga primero los cm antes de rellenar y en el segundo campo los cm luego de rellenar.")
        return

    stk_ini = round(cm_ini * coef, 2)
    stk_fin = round(cm_fin * coef, 2)
    stk_rell = round(cm_rell * coef, 2)
    consumo_total_lts = round((cm_ini - cm_fin) * coef, 2)
    horas_totales = (dt_actual - dt_ant).total_seconds() / 3600.0
    dosis_24hs = round((consumo_total_lts / horas_totales) * 24.0, 2)
    desvio_24hs = round(dosis_24hs - obj_dia, 2)
    dias_diff = (dt_actual.date() - dt_ant.date()).days
    hubo_relleno = bool(rell_txt and cm_rell != cm_fin)
    nota_rell = f" | Relleno a {cm_rell:g}cm ({stk_rell:g}L)" if hubo_relleno else ""

    if app.chk_prorrateo.get() == 1 and dias_diff >= 1:
        cm_diff_total = cm_ini - cm_fin
        cm_por_hora = cm_diff_total / horas_totales
        cm_cursor = cm_ini
        for i in range(1, dias_diff + 1):
            dia_obj = dt_ant.date() + timedelta(days=i)
            es_ultimo_dia = (i == dias_diff)
            horas_dia = 24.0 if not es_ultimo_dia else (horas_totales - (24.0 * (dias_diff - 1)))
            hora_reg = dt_ant.strftime("%H:%M") if not es_ultimo_dia else h_str
            cm_sig = round(cm_cursor - (cm_por_hora * horas_dia), 2) if not es_ultimo_dia else cm_fin
            stk_dia_ini = round(cm_cursor * coef, 2)
            stk_dia_fin = round(cm_sig * coef, 2)
            real_dia = round((consumo_total_lts / horas_totales) * horas_dia, 2)
            cm_r_dia = cm_rell if es_ultimo_dia else cm_sig
            stk_r_dia = stk_rell if es_ultimo_dia else stk_dia_fin
            nota = f"Prorrateo {horas_totales:.1f}hs{nota_rell if es_ultimo_dia else ''}. {obs}".strip()
            cur.execute(
                "INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (dia_obj.strftime("%Y-%m-%d"), hora_reg, pto, emp, yac, prod, round(cm_cursor, 2), stk_dia_ini, cm_sig, stk_dia_fin, real_dia, dosis_24hs, obj_dia, desvio_24hs, cm_r_dia, stk_r_dia, nota)
            )
            cm_cursor = cm_sig
    else:
        nota = f"Tramo {horas_totales:.1f}hs{nota_rell}. {obs}".strip()
        cur.execute(
            "INSERT INTO mediciones_skid (fecha, hora, punto, empresa, yacimiento, producto, cm_ini, stk_ini, cm_fin, stk_fin, consumo_real, dosis_24hs, objetivo_dia, desvio, cm_relleno, stk_con_relleno, observacion) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (f_str, h_str, pto, emp, yac, prod, cm_ini, stk_ini, cm_fin, stk_fin, consumo_total_lts, dosis_24hs, obj_dia, desvio_24hs, cm_rell, stk_rell, nota)
        )

    conn.commit()
    conn.close()
    app.pd_cm_consumo.delete(0, "end")
    app.pd_cm_relleno.delete(0, "end")
    app.pd_obs.delete(0, "end")
    app.pd_fecha_filtro.delete(0, "end")
    app.pd_fecha_filtro.insert(0, f_str)
    mostrar_info_punto(app, pto)
    cargar_tabla_pd(app)
    cargar_datos_planta(app)
    messagebox.showinfo(
        "Medicion Registrada",
        f"Stock Inicial: {stk_ini:g} L ({cm_ini:g} cm)\n"
        f"Stock Final (antes relleno): {stk_fin:g} L ({cm_fin:g} cm)\n"
        f"Consumo Real: {consumo_total_lts:g} L  |  Dosis 24hs: {dosis_24hs:g} L/d\n"
        f"Stock Final luego de rellenar: {stk_rell:g} L ({cm_rell:g} cm)"
    )

def obtener_filas_parte(app):
    f = app.pd_fecha_filtro.get().strip()
    emp = app.pd_emp_filtro.get()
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

def exportar_pd(app):
    f = app.pd_fecha_filtro.get().strip()
    mes = f.__getitem__(slice(0, 7))
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Parte_Diario_Mensual_{mes}.xlsx")
    if ruta:
        ok = exportar_libro_mensual_rdls(ruta, mes, app.db_partes, abrir_auto=True)
        if not ok:
            messagebox.showwarning("Sin datos", f"No hay registros cargados en el mes {mes}.")

def vista_previa_pd(app):
    filas = obtener_filas_parte(app)
    f = app.pd_fecha_filtro.get().strip()
    emp = app.pd_emp_filtro.get()
    previsualizar_parte(app, f, f"Empresa: {emp}", filas)




