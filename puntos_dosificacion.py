import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk

def armar_pestana_puntos(app):
    form = ctk.CTkFrame(app.pd_tab_puntos)
    form.pack(fill="x", padx=12, pady=8)

    ctk.CTkLabel(form, text="Configuracion de Puntos de Dosificacion (Colector, Punto, Quimico, Lts/24hs y PPM)", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, columnspan=6, pady=(6, 10), padx=10, sticky="w")

    ctk.CTkLabel(form, text="Grupo / Colector *:").grid(row=1, column=0, padx=6, pady=4, sticky="w")
    app.pt_colector = ctk.CTkComboBox(form, values=list(("LOMITAS 1", "LOMITAS 2", "LOMITAS 3", "CHIHUIDO 1", "CHIHUIDO 2", "CHIHUIDO 3", "El Limite", "Tratamiento PAD2")), width=165)
    app.pt_colector.grid(row=1, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Punto Dosif. *:").grid(row=1, column=2, padx=6, pady=4, sticky="w")
    app.pt_punto = ctk.CTkEntry(form, width=165, placeholder_text="Ej. BATERIA 33 / POZO702")
    app.pt_punto.grid(row=1, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Producto Quimico *:").grid(row=1, column=4, padx=6, pady=4, sticky="w")
    app.pt_producto = ctk.CTkEntry(form, width=165, placeholder_text="Ej. RECO 705 / R-739")
    app.pt_producto.grid(row=1, column=5, padx=6, pady=4)

    ctk.CTkLabel(form, text="Empresa:").grid(row=2, column=0, padx=6, pady=4, sticky="w")
    app.pt_empresa = ctk.CTkEntry(form, width=165)
    app.pt_empresa.insert(0, "YPF")
    app.pt_empresa.grid(row=2, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Yacimiento:").grid(row=2, column=2, padx=6, pady=4, sticky="w")
    app.pt_yacimiento = ctk.CTkEntry(form, width=165)
    app.pt_yacimiento.insert(0, "PTC CHIHUIDO")
    app.pt_yacimiento.grid(row=2, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Coeficiente L/cm:").grid(row=2, column=4, padx=6, pady=4, sticky="w")
    app.pt_factor = ctk.CTkEntry(form, width=165)
    app.pt_factor.insert(0, "10.83")
    app.pt_factor.grid(row=2, column=5, padx=6, pady=4)

    ctk.CTkLabel(form, text="Neta (m3/d) [Opc]:").grid(row=3, column=0, padx=6, pady=4, sticky="w")
    app.pt_neta = ctk.CTkEntry(form, width=165, placeholder_text="Ej. 150")
    app.pt_neta.grid(row=3, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="PPM Tratamiento:").grid(row=3, column=2, padx=6, pady=4, sticky="w")
    app.pt_ppm = ctk.CTkEntry(form, width=165, placeholder_text="Ej. 190")
    app.pt_ppm.grid(row=3, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Objetivo Lts/24hs *:").grid(row=3, column=4, padx=6, pady=4, sticky="w")
    app.pt_litros_dia = ctk.CTkEntry(form, width=165, placeholder_text="Ej. 17.56")
    app.pt_litros_dia.grid(row=3, column=5, padx=6, pady=4)

    ctk.CTkButton(form, text="Calcular Lts/24hs (Neta x PPM)", width=210, fg_color="#2B547E", command=lambda: calc_ppm(app)).grid(row=4, column=0, columnspan=2, padx=8, pady=8, sticky="w")
    ctk.CTkButton(form, text="Guardar Punto y Registrar Historial", width=270, fg_color="#1D6F42", command=lambda: guardar_punto(app)).grid(row=4, column=3, columnspan=3, padx=8, pady=8, sticky="e")

    split = ctk.CTkFrame(app.pd_tab_puntos, fg_color="transparent")
    split.pack(fill="both", expand=True, padx=12, pady=4)

    izq = ctk.CTkFrame(split)
    izq.pack(side="left", fill="both", expand=True, padx=(0, 6))
    ctk.CTkLabel(izq, text="Puntos Activos (Clic para editar o ver historial)", font=("Segoe UI", 12, "bold")).pack(pady=4)
    cols_p = ("colector", "punto", "producto", "litros_dia", "ppm", "factor", "empresa", "yacimiento")
    app.tree_puntos = ttk.Treeview(izq, columns=cols_p, show="headings", height=12)
    for c in cols_p:
        app.tree_puntos.heading(c, text=c.capitalize())
        app.tree_puntos.column(c, width=85, anchor="center")
    app.tree_puntos.pack(fill="both", expand=True, padx=6, pady=6)
    app.tree_puntos.bind("<<TreeviewSelect>>", lambda e: al_seleccionar_punto(app))

    der = ctk.CTkFrame(split)
    der.pack(side="right", fill="both", expand=True, padx=(6, 0))
    ctk.CTkLabel(der, text="Historial de Cambios de Dosis / PPM", font=("Segoe UI", 12, "bold")).pack(pady=4)
    cols_h = ("fecha_hora", "punto", "litros_dia", "neta", "ppm", "producto")
    app.tree_hist_dosis = ttk.Treeview(der, columns=cols_h, show="headings", height=12)
    for c in cols_h:
        app.tree_hist_dosis.heading(c, text=c.capitalize())
        app.tree_hist_dosis.column(c, width=85, anchor="center")
    app.tree_hist_dosis.pack(fill="both", expand=True, padx=6, pady=6)

def calc_ppm(app):
    try:
        neta = float(app.pt_neta.get().strip().replace(",", "."))
        ppm = float(app.pt_ppm.get().strip().replace(",", "."))
        lts = round((neta * ppm) / 1000.0, 2)
        app.pt_litros_dia.delete(0, "end")
        app.pt_litros_dia.insert(0, str(lts))
    except Exception:
        messagebox.showerror("Error", "Ingresa valores numericos validos en Neta y PPM.")

def guardar_punto(app):
    col = app.pt_colector.get().strip()
    pto = app.pt_punto.get().strip()
    prod = app.pt_producto.get().strip()
    emp = app.pt_empresa.get().strip()
    yac = app.pt_yacimiento.get().strip()
    neta_s = app.pt_neta.get().strip().replace(",", ".")
    ppm_s = app.pt_ppm.get().strip().replace(",", ".")
    try:
        lts_dia = float(app.pt_litros_dia.get().strip().replace(",", "."))
        factor = float(app.pt_factor.get().strip().replace(",", "."))
        ppm_val = float(ppm_s) if ppm_s else 0.0
    except Exception:
        messagebox.showerror("Dato invalido", "Litros/24hs, PPM y Coeficiente deben ser numeros.")
        return
    if not col or not pto or not prod:
        messagebox.showerror("Faltan datos", "Colector, Punto Dosif. y Producto son obligatorios.")
        return

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(
        "INSERT OR REPLACE INTO puntos_dosif (punto, colector, empresa, yacimiento, producto, litros_dia, ppm, factor_cm) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (pto, col, emp, yac, prod, lts_dia, ppm_val, factor)
    )
    cur.execute(
        "INSERT INTO historial_setpoints (fecha_hora, punto, empresa, yacimiento, producto, litros_dia, neta_m3, ppm) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (ahora, pto, emp, yac, prod, lts_dia, float(neta_s) if neta_s else 0.0, ppm_val)
    )
    conn.commit()
    conn.close()
    cargar_puntos_y_historial(app)
    if hasattr(app, "refrescar_lista_puntos_carga"):
        app.refrescar_lista_puntos_carga()
    messagebox.showinfo("Guardado", f"Punto '{pto}' ({col}) guardado con {lts_dia:g} Lts/24hs.")

def cargar_puntos_y_historial(app, filtro_pto=None):
    for i in app.tree_puntos.get_children():
        app.tree_puntos.delete(i)
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT colector, punto, producto, litros_dia, ppm, factor_cm, empresa, yacimiento FROM puntos_dosif ORDER BY id_orden, colector, punto")
    for r in cur.fetchall():
        app.tree_puntos.insert("", "end", values=r)

    for i in app.tree_hist_dosis.get_children():
        app.tree_hist_dosis.delete(i)
    if filtro_pto:
        cur.execute("SELECT fecha_hora, punto, litros_dia, neta_m3, ppm, producto FROM historial_setpoints WHERE punto = ? ORDER BY id DESC", (filtro_pto,))
    else:
        cur.execute("SELECT fecha_hora, punto, litros_dia, neta_m3, ppm, producto FROM historial_setpoints ORDER BY id DESC LIMIT 100")
    for r in cur.fetchall():
        app.tree_hist_dosis.insert("", "end", values=r)
    conn.close()

def al_seleccionar_punto(app):
    sel = app.tree_puntos.selection()
    if not sel:
        return
    v = app.tree_puntos.item(sel.__getitem__(0)).__getitem__("values")
    app.pt_colector.set(v.__getitem__(0))
    app.pt_punto.delete(0, "end")
    app.pt_punto.insert(0, v.__getitem__(1))
    app.pt_producto.delete(0, "end")
    app.pt_producto.insert(0, v.__getitem__(2))
    app.pt_litros_dia.delete(0, "end")
    app.pt_litros_dia.insert(0, v.__getitem__(3))
    app.pt_ppm.delete(0, "end")
    app.pt_ppm.insert(0, v.__getitem__(4))
    app.pt_factor.delete(0, "end")
    app.pt_factor.insert(0, v.__getitem__(5))
    app.pt_empresa.delete(0, "end")
    app.pt_empresa.insert(0, v.__getitem__(6))
    app.pt_yacimiento.delete(0, "end")
    app.pt_yacimiento.insert(0, v.__getitem__(7))
    cargar_puntos_y_historial(app, filtro_pto=v.__getitem__(1))
