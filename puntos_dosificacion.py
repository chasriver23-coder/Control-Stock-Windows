import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk

def armar_pestana_puntos(app):
    form = ctk.CTkFrame(app.pd_tab_puntos)
    form.pack(fill="x", padx=12, pady=8)

    ctk.CTkLabel(form, text="Configuracion de Punto de Dosificacion y Setpoint (Litros/dia)", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, columnspan=6, pady=(6, 10), padx=10, sticky="w")

    ctk.CTkLabel(form, text="Empresa *:").grid(row=1, column=0, padx=6, pady=4, sticky="w")
    app.pt_empresa = ctk.CTkEntry(form, width=160, placeholder_text="Ej. YPF / Vista / Pluspetrol")
    app.pt_empresa.grid(row=1, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Yacimiento *:").grid(row=1, column=2, padx=6, pady=4, sticky="w")
    app.pt_yacimiento = ctk.CTkEntry(form, width=160, placeholder_text="Ej. Puesto Hernandez")
    app.pt_yacimiento.grid(row=1, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Punto Dosif. *:").grid(row=1, column=4, padx=6, pady=4, sticky="w")
    app.pt_punto = ctk.CTkEntry(form, width=160, placeholder_text="Ej. Bat15 / Bat33")
    app.pt_punto.grid(row=1, column=5, padx=6, pady=4)

    ctk.CTkLabel(form, text="Producto Quimico *:").grid(row=2, column=0, padx=6, pady=4, sticky="w")
    app.pt_producto = ctk.CTkEntry(form, width=160, placeholder_text="Demulsificante / Inhibidor")
    app.pt_producto.grid(row=2, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Detalle:").grid(row=2, column=2, padx=6, pady=4, sticky="w")
    app.pt_detalle = ctk.CTkEntry(form, width=160, placeholder_text="Bomba / Tanque / Colector")
    app.pt_detalle.grid(row=2, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Litros/cm Tanque:").grid(row=2, column=4, padx=6, pady=4, sticky="w")
    app.pt_factor = ctk.CTkEntry(form, width=160)
    app.pt_factor.insert(0, "10.83")
    app.pt_factor.grid(row=2, column=5, padx=6, pady=4)

    # Calculadora opcional Neta + PPM -> Litros/dia
    ctk.CTkLabel(form, text="Neta (m3/d) [Opc]:").grid(row=3, column=0, padx=6, pady=4, sticky="w")
    app.pt_neta = ctk.CTkEntry(form, width=160, placeholder_text="Ej. 150")
    app.pt_neta.grid(row=3, column=1, padx=6, pady=4)

    ctk.CTkLabel(form, text="Dosis (PPM) [Opc]:").grid(row=3, column=2, padx=6, pady=4, sticky="w")
    app.pt_ppm = ctk.CTkEntry(form, width=160, placeholder_text="Ej. 40")
    app.pt_ppm.grid(row=3, column=3, padx=6, pady=4)

    ctk.CTkLabel(form, text="Litros / Dia *:").grid(row=3, column=4, padx=6, pady=4, sticky="w")
    app.pt_litros_dia = ctk.CTkEntry(form, width=160, placeholder_text="Ej. 60")
    app.pt_litros_dia.grid(row=3, column=5, padx=6, pady=4)

    ctk.CTkButton(form, text="Calcular Lts/dia (Neta x PPM)", width=210, fg_color="#2B547E", command=lambda: calc_ppm(app)).grid(row=4, column=0, columnspan=2, padx=8, pady=8, sticky="w")
    ctk.CTkButton(form, text="Guardar Punto y Registrar Cambio de Dosis", width=290, fg_color="#1D6F42", command=lambda: guardar_punto(app)).grid(row=4, column=3, columnspan=3, padx=8, pady=8, sticky="e")

    # Panel dividido: Izquierda Puntos activos | Derecha Historial de cambios de Litros/dia
    split = ctk.CTkFrame(app.pd_tab_puntos, fg_color="transparent")
    split.pack(fill="both", expand=True, padx=12, pady=4)

    izq = ctk.CTkFrame(split)
    izq.pack(side="left", fill="both", expand=True, padx=(0, 6))
    ctk.CTkLabel(izq, text="Puntos de Dosificacion Activos (Clic para ver historial)", font=("Segoe UI", 12, "bold")).pack(pady=4)
    cols_p = ("punto", "empresa", "yacimiento", "producto", "litros_dia", "factor", "detalle")
    app.tree_puntos = ttk.Treeview(izq, columns=cols_p, show="headings", height=12)
    for c in cols_p:
        app.tree_puntos.heading(c, text=c.capitalize())
        app.tree_puntos.column(c, width=95, anchor="center")
    app.tree_puntos.pack(fill="both", expand=True, padx=6, pady=6)
    app.tree_puntos.bind("<<TreeviewSelect>>", lambda e: al_seleccionar_punto(app))

    der = ctk.CTkFrame(split)
    der.pack(side="right", fill="both", expand=True, padx=(6, 0))
    ctk.CTkLabel(der, text="Historial de Cambios de Dosis (Litros/dia)", font=("Segoe UI", 12, "bold")).pack(pady=4)
    cols_h = ("fecha_hora", "punto", "litros_dia", "neta", "ppm", "producto")
    app.tree_hist_dosis = ttk.Treeview(der, columns=cols_h, show="headings", height=12)
    for c in cols_h:
        app.tree_hist_dosis.heading(c, text=c.capitalize())
        app.tree_hist_dosis.column(c, width=95, anchor="center")
    app.tree_hist_dosis.pack(fill="both", expand=True, padx=6, pady=6)

def calc_ppm(app):
    try:
        neta = float(app.pt_neta.get().strip().replace(",", "."))
        ppm = float(app.pt_ppm.get().strip().replace(",", "."))
        # 1 m3 = 1000 litros -> (neta * 1000 * ppm) / 1.000.000 = neta * ppm / 1000
        lts = round((neta * ppm) / 1000.0, 2)
        app.pt_litros_dia.delete(0, "end")
        app.pt_litros_dia.insert(0, str(lts))
    except Exception:
        messagebox.showerror("Error", "Ingresa valores numericos validos en Neta (m3/d) y PPM.")

def guardar_punto(app):
    emp = app.pt_empresa.get().strip()
    yac = app.pt_yacimiento.get().strip()
    pto = app.pt_punto.get().strip()
    prod = app.pt_producto.get().strip()
    det = app.pt_detalle.get().strip()
    neta_s = app.pt_neta.get().strip().replace(",", ".")
    ppm_s = app.pt_ppm.get().strip().replace(",", ".")
    try:
        lts_dia = float(app.pt_litros_dia.get().strip().replace(",", "."))
        factor = float(app.pt_factor.get().strip().replace(",", "."))
    except Exception:
        messagebox.showerror("Dato invalido", "Litros/dia y Factor cm deben ser numeros validos.")
        return
    if not emp or not yac or not pto or not prod:
        messagebox.showerror("Faltan datos", "Empresa, Yacimiento, Punto y Producto son obligatorios.")
        return

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute(
        "INSERT OR REPLACE INTO puntos_dosif (punto, empresa, yacimiento, detalle, producto, litros_dia, factor_cm) VALUES (?, ?, ?, ?, ?, ?, ?)",
        (pto, emp, yac, det, prod, lts_dia, factor)
    )
    cur.execute(
        "INSERT INTO historial_setpoints (fecha_hora, punto, empresa, yacimiento, producto, litros_dia, neta_m3, ppm) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (ahora, pto, emp, yac, prod, lts_dia, float(neta_s) if neta_s else 0.0, float(ppm_s) if ppm_s else 0.0)
    )
    conn.commit()
    conn.close()
    cargar_puntos_y_historial(app)
    if hasattr(app, "refrescar_lista_puntos_carga"):
        app.refrescar_lista_puntos_carga()
    messagebox.showinfo("Guardado", f"Punto '{pto}' actualizado con objetivo de {lts_dia:g} Lts/dia (registrado en historial).")

def cargar_puntos_y_historial(app, filtro_pto=None):
    for i in app.tree_puntos.get_children():
        app.tree_puntos.delete(i)
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("SELECT punto, empresa, yacimiento, producto, litros_dia, factor_cm, detalle FROM puntos_dosif ORDER BY empresa, punto")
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
    vals = app.tree_puntos.item(sel.__getitem__(0)).__getitem__("values")
    app.pt_punto.delete(0, "end")
    app.pt_punto.insert(0, vals.__getitem__(0))
    app.pt_empresa.delete(0, "end")
    app.pt_empresa.insert(0, vals.__getitem__(1))
    app.pt_yacimiento.delete(0, "end")
    app.pt_yacimiento.insert(0, vals.__getitem__(2))
    app.pt_producto.delete(0, "end")
    app.pt_producto.insert(0, vals.__getitem__(3))
    app.pt_litros_dia.delete(0, "end")
    app.pt_litros_dia.insert(0, vals.__getitem__(4))
    app.pt_factor.delete(0, "end")
    app.pt_factor.insert(0, vals.__getitem__(5))
    app.pt_detalle.delete(0, "end")
    app.pt_detalle.insert(0, vals.__getitem__(6))
    cargar_puntos_y_historial(app, filtro_pto=vals.__getitem__(0))


