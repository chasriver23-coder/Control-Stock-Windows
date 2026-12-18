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
