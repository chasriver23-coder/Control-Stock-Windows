import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk

def init_db_planta(db_partes):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS colchon_tk (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, tanque TEXT, altura_colchon REAL, stock_petroleo REAL, nivel_colchon REAL, corrida_pct REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS ramales_calidad (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, hora TEXT, ramal TEXT, solidos REAL, agua REAL, emulsion REAL, total REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS tk02_grifos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, hora TEXT, temp_c REAL, grifo TEXT, solidos REAL, agua REAL, emulsion REAL, total REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS tk03_entrada (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT, solidos REAL, agua REAL, emulsion REAL, total REAL, obs TEXT)")
    cur.execute("CREATE TABLE IF NOT EXISTS obs_parte_diario (fecha TEXT PRIMARY KEY, operadores TEXT, novedad TEXT)")
    conn.commit()
    conn.close()

def armar_pestana_planta(app):
    init_db_planta(app.db_partes)
    sub = ctk.CTkTabview(app.pd_tab_planta, segmented_button_selected_color="#1B365D")
    sub.pack(fill="both", expand=True, padx=6, pady=4)

    t_ram = sub.add("Ramales y TK03")
    t_tk2 = sub.add("Grifos TK02 (T°C)")
    t_col = sub.add("Colchon TK02 (Grafico)")
    t_nov = sub.add("Operadores y Novedades")

    # --- 1. RAMALES DE ENTRADA + ENTRADA GENERAL TK03 ---
    fr = ctk.CTkFrame(t_ram)
    fr.pack(fill="x", padx=10, pady=5)
    ctk.CTkLabel(fr, text="Fecha:").grid(row=0, column=0, padx=4, pady=4)
    app.ram_fecha = ctk.CTkEntry(fr, width=95)
    app.ram_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.ram_fecha.grid(row=0, column=1, padx=4, pady=4)

    ctk.CTkLabel(fr, text="Hora:").grid(row=0, column=2, padx=4, pady=4)
    app.ram_hora = ctk.CTkEntry(fr, width=70)
    app.ram_hora.insert(0, datetime.now().strftime("%H:%M"))
    app.ram_hora.grid(row=0, column=3, padx=4, pady=4)

    ctk.CTkLabel(fr, text="Ramal / Punto:").grid(row=0, column=4, padx=4, pady=4)
    app.ram_nombre = ctk.CTkComboBox(fr, values=list(("LOMITAS 1", "LOMITAS 2", "LOMITAS 3", "CHSN-1", "CHSN-2", "CHSN-3", "ENTRADA GENERAL TK03")), width=175)
    app.ram_nombre.grid(row=0, column=5, padx=4, pady=4)

    ctk.CTkLabel(fr, text="% Solidos:").grid(row=1, column=0, padx=4, pady=4)
    app.ram_sol = ctk.CTkEntry(fr, width=75)
    app.ram_sol.grid(row=1, column=1, padx=4, pady=4)

    ctk.CTkLabel(fr, text="% Agua:").grid(row=1, column=2, padx=4, pady=4)
    app.ram_agu = ctk.CTkEntry(fr, width=75)
    app.ram_agu.grid(row=1, column=3, padx=4, pady=4)

    ctk.CTkLabel(fr, text="% Emulsion:").grid(row=1, column=4, padx=4, pady=4)
    app.ram_emu = ctk.CTkEntry(fr, width=75)
    app.ram_emu.grid(row=1, column=5, padx=4, pady=4, sticky="w")

    ctk.CTkLabel(fr, text="Obs:").grid(row=1, column=6, padx=4, pady=4)
    app.ram_obs = ctk.CTkEntry(fr, width=160)
    app.ram_obs.grid(row=1, column=7, padx=4, pady=4)

    ctk.CTkButton(fr, text="Guardar Ramal/TK03", fg_color="#1D6F42", command=lambda: guardar_muestra(app, "ramales")).grid(row=0, column=7, padx=6, pady=4, sticky="e")

    cols_r = ("fecha", "hora", "ramal", "sol", "agu", "emu", "tot", "obs")
    app.tree_ram = ttk.Treeview(t_ram, columns=cols_r, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("hora", "Hora"), ("ramal", "Ramal / TK03"), ("sol", "% Solidos"), ("agu", "% Agua"), ("emu", "% Emulsion"), ("tot", "% Total"), ("obs", "Obs")):
        app.tree_ram.heading(c, text=h)
        app.tree_ram.column(c, width=110, anchor="center")
    app.tree_ram.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 2. GRIFOS TK02 ---
    ft = ctk.CTkFrame(t_tk2)
    ft.pack(fill="x", padx=10, pady=5)
    ctk.CTkLabel(ft, text="Fecha:").grid(row=0, column=0, padx=4, pady=4)
    app.tk2_fecha = ctk.CTkEntry(ft, width=95)
    app.tk2_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.tk2_fecha.grid(row=0, column=1, padx=4, pady=4)

    ctk.CTkLabel(ft, text="Hora:").grid(row=0, column=2, padx=4, pady=4)
    app.tk2_hora = ctk.CTkEntry(ft, width=70)
    app.tk2_hora.insert(0, datetime.now().strftime("%H:%M"))
    app.tk2_hora.grid(row=0, column=3, padx=4, pady=4)

    ctk.CTkLabel(ft, text="T° (°C):").grid(row=0, column=4, padx=4, pady=4)
    app.tk2_temp = ctk.CTkEntry(ft, width=70, placeholder_text="0.0")
    app.tk2_temp.grid(row=0, column=5, padx=4, pady=4)

    ctk.CTkLabel(ft, text="Grifo TK02:").grid(row=0, column=6, padx=4, pady=4)
    app.tk2_grifo = ctk.CTkComboBox(ft, values=list(("6", "8", "9", "10", "11")), width=95)
    app.tk2_grifo.grid(row=0, column=7, padx=4, pady=4)

    ctk.CTkLabel(ft, text="% Solidos:").grid(row=1, column=0, padx=4, pady=4)
    app.tk2_sol = ctk.CTkEntry(ft, width=75)
    app.tk2_sol.grid(row=1, column=1, padx=4, pady=4)

    ctk.CTkLabel(ft, text="% Agua:").grid(row=1, column=2, padx=4, pady=4)
    app.tk2_agu = ctk.CTkEntry(ft, width=75)
    app.tk2_agu.grid(row=1, column=3, padx=4, pady=4)

    ctk.CTkLabel(ft, text="% Emulsion:").grid(row=1, column=4, padx=4, pady=4)
    app.tk2_emu = ctk.CTkEntry(ft, width=75)
    app.tk2_emu.grid(row=1, column=5, padx=4, pady=4)

    ctk.CTkLabel(ft, text="Obs:").grid(row=1, column=6, padx=4, pady=4)
    app.tk2_obs = ctk.CTkEntry(ft, width=150)
    app.tk2_obs.grid(row=1, column=7, padx=4, pady=4)

    ctk.CTkButton(ft, text="Guardar Grifo", fg_color="#1D6F42", command=lambda: guardar_muestra(app, "tk02")).grid(row=0, column=8, rowspan=2, padx=8, pady=4)

    cols_t = ("fecha", "hora", "temp", "grifo", "sol", "agu", "emu", "tot", "obs")
    app.tree_tk2 = ttk.Treeview(t_tk2, columns=cols_t, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("hora", "Hora"), ("temp", "T° °C"), ("grifo", "Grifo"), ("sol", "% Solidos"), ("agu", "% Agua"), ("emu", "% Emulsion"), ("tot", "% Total"), ("obs", "Obs")):
        app.tree_tk2.heading(c, text=h)
        app.tree_tk2.column(c, width=95, anchor="center")
    app.tree_tk2.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 3. COLCHON TK02 ---
    fc = ctk.CTkFrame(t_col)
    fc.pack(fill="x", padx=10, pady=5)
    ctk.CTkLabel(fc, text="Fecha:").grid(row=0, column=0, padx=5, pady=4)
    app.col_fecha = ctk.CTkEntry(fc, width=100)
    app.col_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
    app.col_fecha.grid(row=0, column=1, padx=5, pady=4)

    ctk.CTkLabel(fc, text="Tanque:").grid(row=0, column=2, padx=5, pady=4)
    app.col_tk = ctk.CTkComboBox(fc, values=list(("TK 02", "TK 01", "TK 03")), width=110)
    app.col_tk.grid(row=0, column=3, padx=5, pady=4)

    ctk.CTkLabel(fc, text="Alt. Colchon (cm):").grid(row=0, column=4, padx=5, pady=4)
    app.col_alt = ctk.CTkEntry(fc, width=85)
    app.col_alt.grid(row=0, column=5, padx=5, pady=4)

    ctk.CTkLabel(fc, text="Stock Petroleo:").grid(row=1, column=0, padx=5, pady=4)
    app.col_stk = ctk.CTkEntry(fc, width=100)
    app.col_stk.grid(row=1, column=1, padx=5, pady=4)

    ctk.CTkLabel(fc, text="Nivel Colchon:").grid(row=1, column=2, padx=5, pady=4)
    app.col_niv = ctk.CTkEntry(fc, width=110)
    app.col_niv.grid(row=1, column=3, padx=5, pady=4)

    ctk.CTkLabel(fc, text="Obs:").grid(row=1, column=4, padx=5, pady=4)
    app.col_obs = ctk.CTkEntry(fc, width=170)
    app.col_obs.grid(row=1, column=5, padx=5, pady=4)

    ctk.CTkButton(fc, text="Guardar Colchon", fg_color="#1D6F42", command=lambda: guardar_colchon(app)).grid(row=0, column=6, rowspan=2, padx=10, pady=4)

    cols_c = ("fecha", "tanque", "alt_cm", "stock_pet", "nivel_col", "corrida_pct", "obs")
    app.tree_col = ttk.Treeview(t_col, columns=cols_c, show="headings", height=12)
    for c, h in (("fecha", "Fecha"), ("tanque", "Tanque"), ("alt_cm", "Alt. Colchon"), ("stock_pet", "Stock Petroleo"), ("nivel_col", "Nivel Colchon"), ("corrida_pct", "% Corrida"), ("obs", "Obs")):
        app.tree_col.heading(c, text=h)
        app.tree_col.column(c, width=115, anchor="center")
    app.tree_col.pack(fill="both", expand=True, padx=10, pady=6)

    # --- 4. OPERADORES Y NOVEDADES ---
    fn = ctk.CTkFrame(t_nov)
    fn.pack(fill="both", expand=True, padx=15, pady=10)
    ctk.CTkLabel(fn, text="Operadores de Turno (ej. Sandrini / Guerra):", font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
    app.entry_operadores = ctk.CTkEntry(fn, width=380, placeholder_text="Sandrini / Guerra")
    app.entry_operadores.pack(anchor="w", padx=12, pady=(0, 8))

    ctk.CTkLabel(fn, text="Observaciones de Planta / Campo (Ajustes PPM, Cambio Quimico, Paradas):", font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=4)
    app.txt_novedad_planta = ctk.CTkTextbox(fn, height=140, font=("Segoe UI", 12))
    app.txt_novedad_planta.pack(fill="both", expand=True, padx=12, pady=6)
    ctk.CTkButton(fn, text="Guardar Operadores y Novedad del Dia", width=290, height=36, fg_color="#1D6F42", command=lambda: guardar_novedad_parte(app)).pack(pady=8)

    cargar_datos_planta(app)

def guardar_colchon(app):
    try:
        f, tk = app.col_fecha.get().strip(), app.col_tk.get().strip()
        alt = float(app.col_alt.get().strip().replace(",", "."))
        stk = float(app.col_stk.get().strip().replace(",", "."))
        niv = float(app.col_niv.get().strip().replace(",", "."))
        obs = app.col_obs.get().strip()
        corrida = round((niv / stk) * 100.0, 2) if stk > 0 else 0.0
    except Exception:
        messagebox.showerror("Error", "Verifica valores numericos en Colchon.")
        return
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("INSERT INTO colchon_tk (fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs) VALUES (?, ?, ?, ?, ?, ?, ?)", (f, tk, alt, stk, niv, corrida, obs))
    conn.commit()
    conn.close()
    cargar_datos_planta(app)
    messagebox.showinfo("Guardado", f"Colchon guardado (% Corrida: {corrida}%).")
def guardar_muestra(app, tabla_tipo):
    try:
        if tabla_tipo == "ramales":
        f, h, item = app.ram_fecha.get().strip(), app.ram_hora.get().strip(), app.ram_nombre.get().strip()
        s = float(app.ram_sol.get().strip().replace(",", ".") or 0)
        a = float(app.ram_agu.get().strip().replace(",", ".") or 0)
        e = float(app.ram_emu.get().strip().replace(",", ".") or 0)
        obs = app.ram_obs.get().strip()
        tot = round(s + a + e, 2)
        conn = sqlite3.connect(app.db_partes)
        cur = conn.cursor()
        if item == "ENTRADA GENERAL TK03":
            cur.execute("INSERT INTO tk03_entrada (fecha, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?)", (f, s, a, e, tot, obs))
        else:
            cur.execute("INSERT INTO ramales_calidad (fecha, hora, ramal, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", (f, h, item, s, a, e, tot, obs))
        else:
            f, h, item = app.tk2_fecha.get().strip(), app.tk2_hora.get().strip(), app.tk2_grifo.get().strip()
            temp = float(app.tk2_temp.get().strip().replace(",", ".") or 0)
            s = float(app.tk2_sol.get().strip().replace(",", ".") or 0)
            a = float(app.tk2_agu.get().strip().replace(",", ".") or 0)
            e = float(app.tk2_emu.get().strip().replace(",", ".") or 0)
            obs = app.tk2_obs.get().strip()
            tot = round(s + a + e, 2)
            conn = sqlite3.connect(app.db_partes)
            cur = conn.cursor()
            cur.execute("INSERT INTO tk02_grifos (fecha, hora, temp_c, grifo, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", (f, h, temp, item, s, a, e, tot, obs))
            conn.commit()
            conn.close()
cargar_datos_planta(app)
    messagebox.showinfo("Guardado", f"Muestra de {item} registrada (Total: {tot}%).")
    except Exception:
        messagebox.showerror("Error", "Ingresa valores numericos validos.")
def guardar_novedad_parte(app):
    f = app.pd_fecha_filtro.get().strip()
    ops = app.entry_operadores.get().strip()
    txt = app.txt_novedad_planta.get("1.0", "end").strip()
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO obs_parte_diario (fecha, operadores, novedad) VALUES (?, ?, ?)", (f, ops, txt))
    conn.commit()
    conn.close()
    messagebox.showinfo("Guardado", f"Operadores y novedad guardados para el {f}.")
def cargar_datos_planta(app):
    f = app.pd_fecha_filtro.get().strip() if hasattr(app, "pd_fecha_filtro") else datetime.now().strftime("%Y-%m-%d")
    conn = sqlite3.connect(app.db_partes)
    cur = conn.cursor()
    for i in app.tree_col.get_children():
        app.tree_col.delete(i)
        cur.execute("SELECT fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs FROM colchon_tk WHERE fecha = ? ORDER BY id DESC", (f,))
    for r in cur.fetchall():
        app.tree_col.insert("", "end", values=list(r))
    for i in app.tree_ram.get_children():
        app.tree_ram.delete(i)
        cur.execute("SELECT fecha, hora, ramal, solidos, agua, emulsion, total, obs FROM ramales_calidad WHERE fecha = ? ORDER BY id ASC", (f,))
    for r in cur.fetchall():
        app.tree_ram.insert("", "end", values=list(r))
        cur.execute("SELECT fecha, '', 'ENTRADA GENERAL TK03', solidos, agua, emulsion, total, obs FROM tk03_entrada WHERE fecha = ? ORDER BY id ASC", (f,))
    for r in cur.fetchall():
        app.tree_ram.insert("", "end", values=list(r))
    for i in app.tree_tk2.get_children():
        app.tree_tk2.delete(i)
        cur.execute("SELECT fecha, hora, temp_c, grifo, solidos, agua, emulsion, total, obs FROM tk02_grifos WHERE fecha = ? ORDER BY id ASC", (f,))
    for r in cur.fetchall():
        app.tree_tk2.insert("", "end", values=list(r))
        cur.execute("SELECT operadores, novedad FROM obs_parte_diario WHERE fecha = ?", (f,))
        nov = cur.fetchone()
        app.entry_operadores.delete(0, "end")
        app.txt_novedad_planta.delete("1.0", "end")
    if nov:
        app.entry_operadores.insert(0, nov.getitem(0) or "")
        app.txt_novedad_planta.insert("1.0", nov.getitem(1) or "")
conn.close()
