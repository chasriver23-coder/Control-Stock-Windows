import sqlite3
from datetime import datetime
from tkinter import ttk
import customtkinter as ctk
from puntos_dosificacion import armar_pestana_puntos, cargar_puntos_y_historial
from planta_calidad import armar_pestana_planta
from skid_calculos import registrar_medicion_skid, cargar_tabla_pd, exportar_pd, vista_previa_pd
from informes_facturacion import armar_pestana_informes_rdls, refrescar_filtros_informes, cargar_reposiciones, cargar_consumos_cobro
from importar_master import importar_master_actualizado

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

    app.pd_tab_carga = sub_tabs.add("1. Carga Diaria Skid (cm)")
    app.pd_tab_puntos = sub_tabs.add("2. Puntos y Coeficientes")
    app.pd_tab_planta = sub_tabs.add("3. Colchon, Ramales y TK02")
    app.pd_tab_informes = sub_tabs.add("4. Reposiciones y Consumos (Cobro)")

    armar_pestana_puntos(app)
    cargar_puntos_y_historial(app)
    armar_pestana_planta(app)
    armar_pestana_informes_rdls(app)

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
    ctk.CTkButton(top, text="Exportar Mes Excel", width=155, fg_color="#1D6F42", hover_color="#145230", command=lambda: exportar_pd(app)).pack(side="right", padx=6)
    ctk.CTkButton(top, text="Importar Master", width=140, fg_color="#B45F06", hover_color="#8A4804", command=lambda: importar_master_actualizado(app)).pack(side="right", padx=6)
    ctk.CTkButton(top, text="Vista Previa / Imprimir", width=165, fg_color="#2B547E", command=lambda: vista_previa_pd(app)).pack(side="right", padx=6)

    form = ctk.CTkFrame(app.pd_tab_carga)
    form.pack(fill="x", padx=10, pady=4)

    ctk.CTkLabel(form, text="Punto Dosificacion *:").grid(row=0, column=0, padx=8, pady=4, sticky="w")
    app.pd_punto = ctk.CTkComboBox(form, values=list(("",)), width=170, command=lambda v: mostrar_info_punto(app, v))
    app.pd_punto.set("")
    app.pd_punto.grid(row=0, column=1, padx=8, pady=4)

    ctk.CTkLabel(form, text="Fecha (AAAA-MM-DD) *:").grid(row=0, column=2, padx=8, pady=4, sticky="w")
    app.pd_fecha_carga = ctk.CTkEntry(form, width=115)
    app.pd_fecha_carga.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.pd_fecha_carga.grid(row=0, column=3, padx=8, pady=4, sticky="w")
    app.pd_fecha_carga.bind("<KeyRelease>", lambda e: calcular_preview_vivo(app))

    ctk.CTkLabel(form, text="Hora (HH:MM) *:").grid(row=0, column=4, padx=8, pady=4, sticky="w")
    app.pd_hora_carga = ctk.CTkEntry(form, width=90)
    app.pd_hora_carga.insert(0, datetime.now().strftime("%H:%M"))
    app.pd_hora_carga.grid(row=0, column=5, padx=8, pady=4, sticky="w")
    app.pd_hora_carga.bind("<KeyRelease>", lambda e: calcular_preview_vivo(app))

    ctk.CTkLabel(form, text="1) cm Consumo (Antes Relleno) *:").grid(row=1, column=0, padx=8, pady=4, sticky="w")
    app.pd_cm_consumo = ctk.CTkEntry(form, width=170, placeholder_text="Ej. 8")
    app.pd_cm_consumo.grid(row=1, column=1, padx=8, pady=4)
    app.pd_cm_consumo.bind("<KeyRelease>", lambda e: calcular_preview_vivo(app))

    ctk.CTkLabel(form, text="2) cm Relleno Skid (Opcional):").grid(row=1, column=2, padx=8, pady=4, sticky="w")
    app.pd_cm_relleno = ctk.CTkEntry(form, width=140, placeholder_text="Ej. 93.5")
    app.pd_cm_relleno.grid(row=1, column=3, padx=8, pady=4, sticky="w")
    app.pd_cm_relleno.bind("<KeyRelease>", lambda e: calcular_preview_vivo(app))

    ctk.CTkLabel(form, text="Observaciones:").grid(row=1, column=4, padx=8, pady=4, sticky="w")
    app.pd_obs = ctk.CTkEntry(form, width=220, placeholder_text="Notas / Remito")
    app.pd_obs.grid(row=1, column=5, padx=8, pady=4, sticky="w")

    app.lbl_info_punto = ctk.CTkLabel(form, text="Selecciona un punto para ver su Empresa, Quimico, Objetivo y Coeficiente.", text_color="#1B365D", font=("Segoe UI", 11, "bold"))
    app.lbl_info_punto.grid(row=2, column=0, columnspan=6, padx=10, pady=2, sticky="w")

    # Cartel de calculo en vivo justo debajo de los cm
    app.lbl_calculo_vivo = ctk.CTkLabel(form, text="Vista previa litros: Ingresa los cm para ver Consumo Real, Dosis a 24hs y Stock Final c/ Relleno...", text_color="#1D6F42", font=("Segoe UI", 12, "bold"))
    app.lbl_calculo_vivo.grid(row=3, column=0, columnspan=6, padx=10, pady=3, sticky="w")

    app.chk_inicial = ctk.CTkCheckBox(form, text="Fijar solo como nivel inicial base (primera carga)", font=("Segoe UI", 11))
    app.chk_inicial.grid(row=4, column=0, columnspan=2, padx=10, pady=5, sticky="w")

    app.chk_prorrateo = ctk.CTkCheckBox(form, text="Prorratear dosis a 24hs en dias sin carga", font=("Segoe UI", 11, "bold"))
    app.chk_prorrateo.select()
    app.chk_prorrateo.grid(row=4, column=2, columnspan=3, padx=8, pady=5, sticky="w")

    ctk.CTkButton(form, text="Registrar Medicion Skid", width=200, height=36, fg_color="#1D6F42", command=lambda: registrar_medicion_skid(app)).grid(row=4, column=5, padx=10, pady=5, sticky="e")

    cols = ("hora", "empresa", "yacimiento", "punto", "producto", "cm_ini", "stk_ini", "cm_fin", "stk_fin", "real", "d24", "obj", "desv", "cm_rell", "stk_rell", "obs")
    app.tree_pd = ttk.Treeview(app.pd_tab_carga, columns=cols, show="headings", height=13)
    headers = {"hora": "Hora", "empresa": "Empresa", "yacimiento": "Yacimiento", "punto": "Punto", "producto": "Producto", "cm_ini": "cm Ini", "stk_ini": "Stk Ini(L)", "cm_fin": "cm Fin", "stk_fin": "Stk Fin(L)", "real": "Cons.Real(L)", "d24": "24hs(L)", "obj": "Obj(L/d)", "desv": "Desvio", "cm_rell": "cm Rell.", "stk_rell": "Stk+Rell(L)", "obs": "Observaciones"}
    for c in cols:
        app.tree_pd.heading(c, text=headers.__getitem__(c))
        app.tree_pd.column(c, width=76, anchor="center" if c not in ("empresa", "yacimiento", "producto", "obs") else "w")
    app.tree_pd.pack(fill="both", expand=True, padx=10, pady=6)

    app.actualizar_vista_skid = lambda pto: (mostrar_info_punto(app, pto), cargar_tabla_pd(app), cargar_reposiciones(app), cargar_consumos_cobro(app))
    app.refrescar_lista_puntos_carga = lambda: (refrescar_puntos_pd(app), refrescar_filtros_informes(app))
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
        ult_txt = f"Nivel Base: {ult.__getitem__(2):g} cm ({ult.__getitem__(3):g} L) del {ult.__getitem__(0)} {ult.__getitem__(1)}" if ult else "Sin nivel previo (tilda 'Fijar nivel inicial')"
        app.lbl_info_punto.configure(text=f"{info.__getitem__(0)} - {info.__getitem__(1)} | Quimico: {info.__getitem__(2)} | Obj: {info.__getitem__(3):g} L/d | Coef: {coef:g} L/cm --> {ult_txt}")
        calcular_preview_vivo(app)

def calcular_preview_vivo(app):
    pto = app.pd_punto.get().strip()
    try:
        cm_fin = float(app.pd_cm_consumo.get().strip().replace(",", "."))
        rell_s = app.pd_cm_relleno.get().strip().replace(",", ".")
        cm_rell = float(rell_s) if rell_s else cm_fin
    except Exception:
        app.lbl_calculo_vivo.configure(text="Vista previa litros: Ingresa un numero valido en cm...")
        return
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT factor_cm FROM puntos_dosif WHERE punto = ?", (pto,))
    p_row = cur.fetchone()
    cur.execute("SELECT fecha, hora, cm_relleno FROM mediciones_skid WHERE punto = ? ORDER BY fecha DESC, hora DESC, id DESC LIMIT 1", (pto,))
    ult = cur.fetchone()
    conn.close()
    if not p_row:
        return
    coef = p_row.__getitem__(0)
    stk_fin = round(cm_fin * coef, 2)
    stk_rell = round(cm_rell * coef, 2)
    if not ult:
        app.lbl_calculo_vivo.configure(text=f"Nivel Inicial: {stk_rell:g} Lts ({cm_rell:g} cm x {coef:g} L/cm)")
        return
    cm_ini = ult.__getitem__(2)
    cons_real = round((cm_ini - cm_fin) * coef, 2)
    try:
        dt_ant = datetime.strptime(f"{ult.__getitem__(0)} {ult.__getitem__(1)}", "%Y-%m-%d %H:%M")
        dt_act = datetime.strptime(f"{app.pd_fecha_carga.get().strip()} {app.pd_hora_carga.get().strip()}", "%Y-%m-%d %H:%M")
        hs = max((dt_act - dt_ant).total_seconds() / 3600.0, 0.1)
        d24 = round((cons_real / hs) * 24.0, 2)
        dias = max((dt_act.date() - dt_ant.date()).days, 1)
        prom_dia = round(cons_real / dias, 2)
        app.lbl_calculo_vivo.configure(text=f"Consumo Real: {cons_real:g} Lts  |  Promedio Diario: {prom_dia:g} Lts/dia  |  Dosis a 24hs: {d24:g} Lts/24h  |  Stock Final: {stk_fin:g} Lts  |  Stock c/ Relleno: {stk_rell:g} Lts")
    except Exception:
        app.lbl_calculo_vivo.configure(text=f"Consumo Real: {cons_real:g} Lts  |  Stock Final: {stk_fin:g} Lts  |  Stock c/ Relleno: {stk_rell:g} Lts")
