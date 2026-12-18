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

