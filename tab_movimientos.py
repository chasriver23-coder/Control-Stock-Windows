import sqlite3
from datetime import datetime
from tkinter import messagebox
import customtkinter as ctk


def armar_pestana_movimientos(app):
    card = ctk.CTkFrame(app.tab_mov)
    card.pack(padx=15, pady=10, fill="x")

    ctk.CTkLabel(card, text="Registro de Entradas y Salidas", font=ctk.CTkFont(size=16, weight="bold")).grid(
        row=0, column=0, columnspan=4, pady=(10, 12), padx=15, sticky="w"
    )

    etiquetas = [
        ("Tipo de Movimiento:", 1, 0), ("Fecha (AAAA-MM-DD):", 1, 2),
        ("Producto *:", 2, 0), ("Detalles (Auto / Manual):", 2, 2),
        ("Origen *:", 3, 0), ("Destino:", 3, 2),
        ("Lugar:", 4, 0), ("Cantidad *:", 4, 2),
        ("Remito N°:", 5, 0), ("Transporta:", 5, 2),
        ("Contacto:", 6, 0), ("Observaciones:", 6, 2)
    ]
    for txt, r, c in etiquetas:
        ctk.CTkLabel(card, text=txt).grid(row=r, column=c, padx=12, pady=5, sticky="w")

    app.combo_tipo = ctk.CTkComboBox(card, values=["Ingreso", "Salida"], width=240)
    app.combo_tipo.grid(row=1, column=1, padx=12, pady=5, sticky="w")

    app.entry_fecha = ctk.CTkEntry(card, width=240)
    app.entry_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.entry_fecha.grid(row=1, column=3, padx=12, pady=5, sticky="w")

    app.combo_producto = ctk.CTkComboBox(card, values=[""], width=240, command=lambda val: al_elegir_producto(app, val))
    app.combo_producto.set("")
    app.combo_producto.grid(row=2, column=1, padx=12, pady=5, sticky="w")

    app.entry_detalles = ctk.CTkEntry(card, width=240, placeholder_text="Se completa al elegir producto...")
    app.entry_detalles.grid(row=2, column=3, padx=12, pady=5, sticky="w")

    app.combo_origen = ctk.CTkComboBox(card, values=[""], width=240)
    app.combo_origen.set("")
    app.combo_origen.grid(row=3, column=1, padx=12, pady=5, sticky="w")

    app.combo_destino = ctk.CTkComboBox(card, values=[""], width=240)
    app.combo_destino.set("")
    app.combo_destino.grid(row=3, column=3, padx=12, pady=5, sticky="w")

    app.combo_lugar = ctk.CTkComboBox(card, values=[""], width=240)
    app.combo_lugar.set("")
    app.combo_lugar.grid(row=4, column=1, padx=12, pady=5, sticky="w")

    app.entry_cantidad = ctk.CTkEntry(card, width=240, placeholder_text="Ej. 10")
    app.entry_cantidad.grid(row=4, column=3, padx=12, pady=5, sticky="w")

    app.entry_remito = ctk.CTkEntry(card, width=240, placeholder_text="N° de Remito")
    app.entry_remito.grid(row=5, column=1, padx=12, pady=5, sticky="w")

    app.combo_transporta = ctk.CTkComboBox(card, values=[""], width=240)
    app.combo_transporta.set("")
    app.combo_transporta.grid(row=5, column=3, padx=12, pady=5, sticky="w")

    app.entry_contacto = ctk.CTkEntry(card, width=240, placeholder_text="Nombre / Telefono chofer o receptor")
    app.entry_contacto.grid(row=6, column=1, padx=12, pady=5, sticky="w")

    app.entry_obs = ctk.CTkEntry(card, width=240, placeholder_text="Notas adicionales...")
    app.entry_obs.grid(row=6, column=3, padx=12, pady=5, sticky="w")

    ctk.CTkButton(card, text="Guardar Movimiento", height=38, width=260, command=lambda: guardar_mov(app)).grid(
        row=7, column=0, columnspan=4, pady=15
    )


def al_elegir_producto(app, nombre_prod):
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("SELECT descripcion FROM productos WHERE nombre = ?", (nombre_prod,))
    fila = cur.fetchone()
    conn.close()
    if fila and fila[0]:
        app.entry_detalles.delete(0, "end")
        app.entry_detalles.insert(0, fila[0])


def guardar_mov(app):
    tipo = app.combo_tipo.get()
    fecha = app.entry_fecha.get().strip()
    prod = app.combo_producto.get().strip()
    det = app.entry_detalles.get().strip()
    ori = app.combo_origen.get().strip()
    dest = app.combo_destino.get().strip()
    lug = app.combo_lugar.get().strip()
    rem = app.entry_remito.get().strip()
    tra = app.combo_transporta.get().strip()
    con = app.entry_contacto.get().strip()
    obs = app.entry_obs.get().strip()
    cant_txt = app.entry_cantidad.get().strip().replace(",", ".")

    if not fecha or not prod or not ori:
        messagebox.showerror("Faltan datos", "Fecha, Producto y Origen son obligatorios.")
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

    # Si el producto no existe en el catalogo maestro, lo agrega automaticamente
    cur.execute("INSERT OR IGNORE INTO productos (nombre, descripcion) VALUES (?, ?)", (prod, det))

    if tipo == "Salida":
        cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END), 0) FROM movimientos WHERE origen = ? AND producto = ?", (ori, prod))
        disp = cur.fetchone()[0]
        if disp < cant:
            conn.close()
            messagebox.showwarning("Stock insuficiente", f"En Origen '{ori}' solo hay {disp:g} unidades disponibles.")
            return

    cur.execute(
        "INSERT INTO movimientos (fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (fecha, tipo, prod, det, ori, dest, lug, cant, rem, tra, con, obs)
    )
    conn.commit()
    conn.close()

    for c in (app.entry_detalles, app.entry_cantidad, app.entry_remito, app.entry_contacto, app.entry_obs):
        c.delete(0, "end")
    app.combo_producto.set("")
    app.refrescar_todo()
    messagebox.showinfo("Registrado", f"{tipo} guardado correctamente en Origen: {ori}.")

