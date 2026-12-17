import os
import json
import sqlite3
from tkinter import ttk, messagebox
import customtkinter as ctk


def armar_pestana_productos(app):
    top = ctk.CTkFrame(app.tab_prod)
    top.pack(fill="x", padx=15, pady=10)

    ctk.CTkLabel(top, text="Producto *:").grid(row=0, column=0, padx=8, pady=6)
    app.cat_nombre = ctk.CTkEntry(top, width=200, placeholder_text="Nombre o codigo")
    app.cat_nombre.grid(row=0, column=1, padx=8, pady=6)

    ctk.CTkLabel(top, text="Descripcion / Detalle:").grid(row=0, column=2, padx=8, pady=6)
    app.cat_desc = ctk.CTkEntry(top, width=280, placeholder_text="Descripcion automatica al elegirlo")
    app.cat_desc.grid(row=0, column=3, padx=8, pady=6)

    ctk.CTkLabel(top, text="Categoria:").grid(row=0, column=4, padx=8, pady=6)
    app.cat_rubro = ctk.CTkEntry(top, width=150, placeholder_text="Opcional")
    app.cat_rubro.grid(row=0, column=5, padx=8, pady=6)

    ctk.CTkButton(top, text="Guardar / Actualizar", fg_color="#1D6F42", command=lambda: guardar_prod_catalogo(app)).grid(row=0, column=6, padx=8, pady=6)
    ctk.CTkButton(top, text="Eliminar", width=80, fg_color="#A93226", command=lambda: eliminar_prod_catalogo(app)).grid(row=0, column=7, padx=6, pady=6)

    cols = ("nombre", "descripcion", "categoria")
    app.tree_prod = ttk.Treeview(app.tab_prod, columns=cols, show="headings", height=20)
    for c, w in (("nombre", 240), ("descripcion", 450), ("categoria", 180)):
        app.tree_prod.heading(c, text=c.capitalize())
        app.tree_prod.column(c, width=w, anchor="w")
    app.tree_prod.pack(fill="both", expand=True, padx=15, pady=8)
    app.tree_prod.bind("<<TreeviewSelect>>", lambda e: seleccionar_prod_catalogo(app))


def cargar_catalogo_productos(app):
    for item in app.tree_prod.get_children():
        app.tree_prod.delete(item)
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("SELECT nombre, descripcion, categoria FROM productos ORDER BY nombre")
    for r in cur.fetchall():
        app.tree_prod.insert("", "end", values=r)
    conn.close()


def seleccionar_prod_catalogo(app):
    sel = app.tree_prod.selection()
    if not sel:
        return
    vals = app.tree_prod.item(sel[0])["values"]
    app.cat_nombre.delete(0, "end")
    app.cat_nombre.insert(0, vals[0])
    app.cat_desc.delete(0, "end")
    app.cat_desc.insert(0, vals[1])
    app.cat_rubro.delete(0, "end")
    app.cat_rubro.insert(0, vals[2])


def guardar_prod_catalogo(app):
    nom = app.cat_nombre.get().strip()
    desc = app.cat_desc.get().strip()
    cat = app.cat_rubro.get().strip()
    if not nom:
        messagebox.showerror("Error", "Ingresa el nombre del producto.")
        return
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO productos (nombre, descripcion, categoria) VALUES (?, ?, ?)", (nom, desc, cat))
    conn.commit()
    conn.close()
    for e in (app.cat_nombre, app.cat_desc, app.cat_rubro):
        e.delete(0, "end")
    app.refrescar_todo()
    messagebox.showinfo("Guardado", "Producto actualizado en el catalogo.")


def eliminar_prod_catalogo(app):
    sel = app.tree_prod.selection()
    if not sel:
        return
    nom = app.tree_prod.item(sel[0])["values"][0]
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("DELETE FROM productos WHERE nombre = ?", (nom,))
    conn.commit()
    conn.close()
    app.refrescar_todo()


def armar_pestana_opciones(app):
    card = ctk.CTkFrame(app.tab_cfg)
    card.pack(padx=25, pady=20, fill="x")

    ctk.CTkLabel(card, text="Opciones Avanzadas y Personalizacion Pro", font=ctk.CTkFont(size=16, weight="bold")).grid(
        row=0, column=0, columnspan=2, pady=(12, 15), padx=15, sticky="w"
    )

    ctk.CTkLabel(card, text="Titulo de la Aplicacion:").grid(row=1, column=0, padx=15, pady=8, sticky="w")
    app.cfg_titulo = ctk.CTkEntry(card, width=350)
    app.cfg_titulo.insert(0, app.cfg.get("titulo_app", "Control de Stock Pro - Multi-Origen"))
    app.cfg_titulo.grid(row=1, column=1, padx=15, pady=8, sticky="w")

    ctk.CTkLabel(card, text="Nombre de Empresa / Encabezado Excel:").grid(row=2, column=0, padx=15, pady=8, sticky="w")
    app.cfg_empresa = ctk.CTkEntry(card, width=350)
    app.cfg_empresa.insert(0, app.cfg.get("empresa_header", "Mi Empresa S.A."))
    app.cfg_empresa.grid(row=2, column=1, padx=15, pady=8, sticky="w")

    ctk.CTkLabel(card, text="Alerta de Stock Bajo (Unidades <=):").grid(row=3, column=0, padx=15, pady=8, sticky="w")
    app.cfg_minimo = ctk.CTkEntry(card, width=120)
    app.cfg_minimo.insert(0, str(app.cfg.get("stock_minimo", 5)))
    app.cfg_minimo.grid(row=3, column=1, padx=15, pady=8, sticky="w")

    ctk.CTkLabel(card, text="Tema Visual:").grid(row=4, column=0, padx=15, pady=8, sticky="w")
    app.cfg_tema = ctk.CTkComboBox(card, values=["System", "Dark", "Light"], width=180)
    app.cfg_tema.set(app.cfg.get("tema", "System"))
    app.cfg_tema.grid(row=4, column=1, padx=15, pady=8, sticky="w")

    ctk.CTkButton(card, text="Guardar Configuracion", fg_color="#1D6F42", width=220, height=36, command=lambda: guardar_opciones(app)).grid(row=5, column=0, padx=15, pady=18, sticky="w")
    ctk.CTkButton(card, text="Abrir Carpeta de Base de Datos / Respaldo", width=280, height=36, command=lambda: os.startfile(app.app_dir)).grid(row=5, column=1, padx=15, pady=18, sticky="w")


def guardar_opciones(app):
    try:
        min_val = int(app.cfg_minimo.get().strip())
    except ValueError:
        min_val = 5
    app.cfg["titulo_app"] = app.cfg_titulo.get().strip() or "Control de Stock Pro"
    app.cfg["empresa_header"] = app.cfg_empresa.get().strip()
    app.cfg["stock_minimo"] = min_val
    app.cfg["tema"] = app.cfg_tema.get()

    with open(app.cfg_file, "w", encoding="utf-8") as f:
        json.dump(app.cfg, f, indent=2)

    app.title(app.cfg["titulo_app"])
    ctk.set_appearance_mode(app.cfg["tema"])
    app.refrescar_todo()
    messagebox.showinfo("Configuracion guardada", "Los cambios se aplicaron correctamente.")


