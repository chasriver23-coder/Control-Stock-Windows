import sqlite3
from datetime import datetime
from tkinter import messagebox
import customtkinter as ctk


def armar_pestana_movimientos(app):
    card = ctk.CTkFrame(app.tab_mov)
    card.pack(padx=20, pady=15, fill="x")

    ctk.CTkLabel(card, text="Carga de Ingresos y Salidas Multi-Deposito", font=ctk.CTkFont(size=16, weight="bold")).grid(
        row=0, column=0, columnspan=4, pady=(12, 15), padx=15, sticky="w"
    )

    campos = [
        ("Tipo de Movimiento:", 1, 0), ("Fecha (AAAA-MM-DD):", 1, 2),
        ("Producto *:", 2, 0), ("Detalles:", 2, 2),
        ("Deposito *:", 3, 0), ("Cantidad *:", 3, 2),
        ("Empresa:", 4, 0), ("Lugar:", 4, 2), ("Observaciones:", 5, 0)
    ]
    for txt, r, c in campos:
        ctk.CTkLabel(card, text=txt).grid(row=r, column=c, padx=12, pady=6, sticky="w")

    app.combo_tipo = ctk.CTkComboBox(card, values=["Ingreso", "Salida"], width=220)
    app.combo_tipo.grid(row=1, column=1, padx=12, pady=6, sticky="w")

    app.entry_fecha = ctk.CTkEntry(card, width=220)
    app.entry_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.entry_fecha.grid(row=1, column=3, padx=12, pady=6, sticky="w")

    app.entry_producto = ctk.CTkEntry(card, width=220)
    app.entry_producto.grid(row=2, column=1, padx=12, pady=6, sticky="w")

    app.entry_detalles = ctk.CTkEntry(card, width=220)
    app.entry_detalles.grid(row=2, column=3, padx=12, pady=6, sticky="w")

    app.entry_deposito = ctk.CTkEntry(card, width=220)
    app.entry_deposito.grid(row=3, column=1, padx=12, pady=6, sticky="w")

    app.entry_cantidad = ctk.CTkEntry(card, width=220)
    app.entry_cantidad.grid(row=3, column=3, padx=12, pady=6, sticky="w")

    app.entry_empresa = ctk.CTkEntry(card, width=220)
    app.entry_empresa.grid(row=4, column=1, padx=12, pady=6, sticky="w")

    app.entry_lugar = ctk.CTkEntry(card, width=220)
    app.entry_lugar.grid(row=4, column=3, padx=12, pady=6, sticky="w")

    app.entry_obs = ctk.CTkEntry(card, width=590)
    app.entry_obs.grid(row=5, column=1, columnspan=3, padx=12, pady=6, sticky="w")

    ctk.CTkButton(card, text="Guardar Movimiento", height=38, width=240, command=lambda: guardar_mov(app)).grid(
        row=6, column=0, columnspan=4, pady=18
    )


def guardar_mov(app):
    tipo = app.combo_tipo.get()
    fecha = app.entry_fecha.get().strip()
    prod = app.entry_producto.get().strip()
    det = app.entry_detalles.get().strip()
    dep = app.entry_deposito.get().strip()
    emp = app.entry_empresa.get().strip()
    lug = app.entry_lugar.get().strip()
    obs = app.entry_obs.get().strip()
    cant_txt = app.entry_cantidad.get().strip().replace(",", ".")

    if not fecha or not prod or not dep:
        messagebox.showerror("Faltan datos", "Fecha, Producto y Deposito son obligatorios.")
        return
    try:
        cant = float(cant_txt)
        if cant <= 0:
            raise ValueError
    except ValueError:
        messagebox.showerror("Cantidad invalida", "Ingresa un numero mayor a 0.")
        return

    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    if tipo == "Salida":
        cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END), 0) FROM movimientos WHERE deposito = ? AND producto = ?", (dep, prod))
        disp = cur.fetchone()[0]
        if disp < cant:
            conn.close()
            messagebox.showwarning("Stock insuficiente", f"En '{dep}' solo hay {disp:g} unidades.")
            return

    cur.execute("INSERT INTO movimientos (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", (fecha, tipo, prod, det, dep, emp, lug, cant, obs))
    conn.commit()
    conn.close()

    for c in (app.entry_producto, app.entry_detalles, app.entry_cantidad, app.entry_obs):
        c.delete(0, "end")
    app.refrescar_todo()
    messagebox.showinfo("Registrado", f"{tipo} guardado en {dep}.")

