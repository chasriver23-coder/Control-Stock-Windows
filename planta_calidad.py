import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk

def init_db_planta(db_partes):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS colchon_tk (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, tanque TEXT, altura_colchon REAL, stock_petroleo REAL, nivel_colchon REAL, corrida_pct REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS ramales_calidad (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, ramal TEXT, solidos REAL, agua REAL, emulsion REAL, total REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS tk02_grifos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, grifo TEXT, solidos REAL, agua REAL, emulsion REAL, total REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS obs_parte_diario (fecha TEXT PRIMARY KEY, novedad TEXT)")
    conn.commit()
    conn.close()

def armar_pestana_planta(app):
    init_db_planta(app.db_partes)
    sub = ctk.CTkTabview(app.pd_tab_planta, segmented_button_selected_color="#1B365D")
    sub.pack(fill="both", expand=True, padx=6, pady=4)

    t_col = sub.add("Colchon Tanque")
    t_ram = sub.add("Ramales (6)")
    t_tk2 = sub.add("TK02 Grifos")
    t_nov = sub.add("Novedades Planta / Campo")

    # --- 1. COLCHON ---
    fc = ctk.CTkFrame(t_col)
    fc.pack(fill="x", padx=10, pady=6)
    ctk.CTkLabel(fc, text="Fecha:").grid(row=0, column=0, padx=5, pady=5)
    app.col_fecha = ctk.CTkEntry(fc, width=105)
    app.col_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.col_fecha.grid(row=0, column=1, padx=5, pady=5)

    ctk.CTkLabel(fc, text="Tanque:").grid(row=0, column=2, padx=5, pady=5)
    app.col_tk = ctk.CTkComboBox(fc, values=list(("TK-01", "TK-02", "TK-03", "TK-Cortador")), width=130)
    app.col_tk.grid(row=0, column=3, padx=5, pady=5)

    ctk.CTkLabel(fc, text="Alt. Colchon (cm):").grid(row=0, column=4, padx=5, pady=5)
    app.col_alt = ctk.CTkEntry(fc, width=90)
    app.col_alt.grid(row=0, column=5, padx=5, pady=5)

    ctk.CTkLabel(fc, text="Stock Petroleo:").grid(row=1, column=0, padx=5, pady=5)
    app.col_stk = ctk.CTkEntry(fc, width=105)
    app.col_stk.grid(row=1, column=1, padx=5, pady=5)

    ctk.CTkLabel(fc, text="Nivel Colchon:").grid(row=1, column=2, padx=5, pady=5)
    app.col_niv = ctk.CTkEntry(fc, width=130)
    app.col_niv.grid(row=1, column=3, padx=5, pady=5)

    ctk.CTkLabel(fc, text="Obs:").grid(row=1, column=4, padx=5, pady=5)
    app.col_obs = ctk.CTkEntry(fc, width=180)
    app.col_obs.grid(row=1, column=5, padx=5, pady=5)

    ctk.CTkButton(fc, text="Guardar Colchon", fg_color="#1D6F42", command=lambda: guardar_colchon(app)).grid(row=0, column=6, rowspan=2, padx=10, pady=5)

    cols_c = ("fecha", "tanque", "alt_cm", "stock_pet", "nivel_col", "corrida_pct", "obs")
    app.tree_col = ttk.Treeview(t_col, columns=cols_c, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("tanque", "Tanque"), ("alt_cm", "Alt. Colchon"), ("stock_pet", "Stock Petroleo"), ("nivel_col", "Nivel Colchon"), ("corrida_pct", "% Corrida Tk"), ("obs", "Observacion")):
        app.tree_col.heading(c, text=h)
        app.tree_col.column(c, width=120, anchor="center")
    app.tree_col.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 2. RAMALES ---
    fr = ctk.CTkFrame(t_ram)
    fr.pack(fill="x", padx=10, pady=6)
    ctk.CTkLabel(fr, text="Fecha:").grid(row=0, column=0, padx=5, pady=5)
    app.ram_fecha = ctk.CTkEntry(fr, width=105)
    app.ram_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.ram_fecha.grid(row=0, column=1, padx=5, pady=5)

    ctk.CTkLabel(fr, text="Ramal:").grid(row=0, column=2, padx=5, pady=5)
    app.ram_nombre = ctk.CTkComboBox(fr, values=list(("Lomitas 1", "Lomitas 2", "Lomitas 3", "Chihuido 1", "Chihuido 2", "Chihuido 3")), width=135)
    app.ram_nombre.grid(row=0, column=3, padx=5, pady=5)

    ctk.CTkLabel(fr, text="% Solidos:").grid(row=0, column=4, padx=5, pady=5)
    app.ram_sol = ctk.CTkEntry(fr, width=75)
    app.ram_sol.grid(row=0, column=5, padx=5, pady=5)

    ctk.CTkLabel(fr, text="% Agua:").grid(row=1, column=0, padx=5, pady=5)
    app.ram_agu = ctk.CTkEntry(fr, width=105)
    app.ram_agu.grid(row=1, column=1, padx=5, pady=5)

    ctk.CTkLabel(fr, text="% Emulsion:").grid(row=1, column=2, padx=5, pady=5)
    app.ram_emu = ctk.CTkEntry(fr, width=135)
    app.ram_emu.grid(row=1, column=3, padx=5, pady=5)

    ctk.CTkLabel(fr, text="Obs:").grid(row=1, column=4, padx=5, pady=5)
    app.ram_obs = ctk.CTkEntry(fr, width=160)
    app.ram_obs.grid(row=1, column=5, padx=5, pady=5)

    ctk.CTkButton(fr, text="Guardar Ramal", fg_color="#1D6F42", command=lambda: guardar_muestra(app, "ramales")).grid(row=0, column=6, rowspan=2, padx=10, pady=5)

    cols_r = ("fecha", "ramal", "sol", "agu", "emu", "tot", "obs")
    app.tree_ram = ttk.Treeview(t_ram, columns=cols_r, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("ramal", "Ramal"), ("sol", "% Solidos"), ("agu", "% Agua"), ("emu", "% Emulsion"), ("tot", "% Total"), ("obs", "Observacion")):
        app.tree_ram.heading(c, text=h)
        app.tree_ram.column(c, width=120, anchor="center")
    app.tree_ram.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 3. TK02 GRIFOS ---
    ft = ctk.CTkFrame(t_tk2)
    ft.pack(fill="x", padx=10, pady=6)
    ctk.CTkLabel(ft, text="Fecha:").grid(row=0, column=0, padx=5, pady=5)
    app.tk2_fecha = ctk.CTkEntry(ft, width=105)
    app.tk2_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.tk2_fecha.grid(row=0, column=1, padx=5, pady=5)

    ctk.CTkLabel(ft, text="Grifo TK02:").grid(row=0, column=2, padx=5, pady=5)
    app.tk2_grifo = ctk.CTkComboBox(ft, values=list(("Grifo 1", "Grifo 2", "Grifo 3", "Grifo 4", "Grifo 5", "Grifo 6")), width=130)
    app.tk2_grifo.grid(row=0, column=3, padx=5, pady=5)

    ctk.CTkLabel(ft, text="% Solidos:").grid(row=0, column=4, padx=5, pady=5)
    app.tk2_sol = ctk.CTkEntry(ft, width=75)
    app.tk2_sol.grid(row=0, column=5, padx=5, pady=5)

    ctk.CTkLabel(ft, text="% Agua:").grid(row=1, column=0, padx=5, pady=5)
    app.tk2_agu = ctk.CTkEntry(ft, width=105)
    app.tk2_agu.grid(row=1, column=1, padx=5, pady=5)

    ctk.CTkLabel(ft, text="% Emulsion:").grid(row=1, column=2, padx=5, pady=5)
    app.tk2_emu = ctk.CTkEntry(ft, width=130)
    app.tk2_emu.grid(row=1, column=3, padx=5, pady=5)

    ctk.CTkLabel(ft, text="Obs:").grid(row=1, column=4, padx=5, pady=5)
    app.tk2_obs = ctk.CTkEntry(ft, width=160)
    app.tk2_obs.grid(row=1, column=5, padx=5, pady=5)

    ctk.CTkButton(ft, text="Guardar Grifo TK02", fg_color="#1D6F42", command=lambda: guardar_muestra(app, "tk02")).grid(row=0, column=6, rowspan=2, padx=10, pady=5)

    cols_t = ("fecha", "grifo", "sol", "agu", "emu", "tot", "obs")
    app.tree_tk2 = ttk.Treeview(t_tk2, columns=cols_t, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("grifo", "Grifo TK02"), ("sol", "% Solidos"), ("agu", "% Agua"), ("emu", "% Emulsion"), ("tot", "% Total"), ("obs", "Observacion")):
        app.tree_tk2.heading(c, text=h)
        app.tree_tk2.column(c, width=120, anchor="center")
    app.tree_tk2.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 4. NOVEDADES OPERATIVAS DE PLANTA / CAMPO ---
    fn = ctk.CTkFrame(t_nov)
    fn.pack(fill="both", expand=True, padx=15, pady=12)
    ctk.CTkLabel(fn, text="Observaciones Generales del Parte Diario (Calidad de Petroleo, Ajustes PPM, Cambio de Quimico, Parada Planta/Baterias):", font=("Segoe UI", 13, "bold")).pack(anchor="w", padx=12, pady=(10, 6))
    app.txt_novedad_planta = ctk.CTkTextbox(fn, height=180, font=("Segoe UI", 12))
    app.txt_novedad_planta.pack(fill="both", expand=True, padx=12, pady=6)
    ctk.CTkButton(fn, text="Guardar Novedad para la Fecha del Parte", width=280, height=38, fg_color="#1D6F42", command=lambda: guardar_novedad_parte(app)).pack(pady=10)

    cargar_datos_planta(app)

def guardar_colchon(app):
    try:
        f = app.col_fecha.get().strip()
        tk = app.col_tk.get().strip()
        alt = float(app.col_alt.get().strip().replace(",", "."))
        stk = float(app.col_stk.get().strip().replace(",", "."))
        niv = float(app.col_niv.get().strip().replace(",", "."))
        obs = app.col_obs.get().strip()
        corrida = round((niv / stk) * 100.0, 2) if stk > 0 else 0.0
    except Exception:
        messagebox.showerror("Error", "Verifica que Altura, Stock Petroleo y Nivel Colchon sean numericos.")
        return
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("INSERT INTO colchon_tk (fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs) VALUES (?, ?, ?, ?, ?, ?, ?)", (f, tk, alt, stk, niv, corrida, obs))
    conn.commit()
    conn.close()
    cargar_datos_planta(app)
    messagebox.showinfo("Guardado", f"Colchon registrado. % Corrida de Tanque: {corrida}%")

def guardar_muestra(app, tabla_tipo):
    try:
        if tabla_tipo == "ramales":
            f, item = app.ram_fecha.get().strip(), app.ram_nombre.get().strip()
            s = float(app.ram_sol.get().strip().replace(",", ".") or 0)
            a = float(app.ram_agu.get().strip().replace(",", ".") or 0)
            e = float(app.ram_emu.get().strip().replace(",", ".") or 0)
            obs = app.ram_obs.get().strip()
            sql = "INSERT INTO ramales_calidad (fecha, ramal, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?)"
        else:
            f, item = app.tk2_fecha.get().strip(), app.tk2_grifo.get().strip()
            s = float(app.tk2_sol.get().strip().replace(",", ".") or 0)
            a = float(app.tk2_agu.get().strip().replace(",", ".") or 0)
            e = float(app.tk2_emu.get().strip().replace(",", ".") or 0)
            obs = app.tk2_obs.get().strip()
            sql = "INSERT INTO tk02_grifos (fecha, grifo, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?)"
        tot = round(s + a + e, 2)
  except Exception:
    messagebox.showerror("Error", "Ingresa valores numericos validos en Solidos, Agua y Emulsion.")
      return
  conn = sqlite3.connect(app.db_partes)
  cur = conn.cursor()
  cur.execute(sql, (f, item, s, a, e, tot, obs))
  conn.commit()
  conn.close()
  cargar_datos_planta(app)
  messagebox.showinfo("Guardado", f"Muestra de {item} guardada (Total: {tot}%).")
def guardar_novedad_parte(app):
  f = app.pd_fecha_filtro.get().strip()
  txt = app.txt_novedad_planta.get("1.0", "end").strip()
  conn = sqlite3.connect(app.db_partes)
  cur = conn.cursor()
  cur.execute("INSERT OR REPLACE INTO obs_parte_diario (fecha, novedad) VALUES (?, ?)", (f, txt))
  conn.commit()
  conn.close()
  messagebox.showinfo("Guardado", f"Observacion general guardada para el Parte Diario del {f}.")
def cargar_datos_planta(app):
  f = app.pd_fecha_filtro.get().strip() if hasattr(app, "pd_fecha_filtro") else datetime.now().strftime("%Y-%m-%d")
  conn = sqlite3.connect(app.db_partes)
  cur = conn.cursor()
  for tree, q in list((
    (app.tree_col, "SELECT fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs FROM colchon_tk WHERE fecha = ? ORDER BY id DESC"),
    (app.tree_ram, "SELECT fecha, ramal, solidos, agua, emulsion, total, obs FROM ramales_calidad WHERE fecha = ? ORDER BY id ASC"),
    (app.tree_tk2, "SELECT fecha, grifo, solidos, agua, emulsion, total, obs FROM tk02_grifos WHERE fecha = ? ORDER BY id ASC")
    )):
  for i in tree.get_children():
    tree.delete(i)
    cur.execute(q, (f,))
  for r in cur.fetchall():
    tree.insert("", "end", values=list(r))
    cur.execute("SELECT novedad FROM obs_parte_diario WHERE fecha = ?", (f,))
    nov = cur.fetchone()
    app.txt_novedad_planta.delete("1.0", "end")
  if nov and nov.getitem(0):
    app.txt_novedad_planta.insert("1.0", nov.getitem(0))
    conn.close()
