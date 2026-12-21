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

