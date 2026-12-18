import os
import sqlite3
from tkinter import ttk, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

def generar_parte_diario_xlsx(ruta, fecha_parte, filtro_texto, filas, empresa_titulo, db_partes, abrir_auto=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PARTE DIARIO"

    logo = os.path.join(os.getcwd(), "logo.png")
    if os.path.exists(logo):
        try:
            img = XLImage(logo)
            img.width = 115
            img.height = 55
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("B1:P1")
    ws.__getitem__("B1").value = f"PARTE DIARIO DE DOSIFICACION Y CALIDAD - {empresa_titulo}"
    ws.__getitem__("B1").font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws.__getitem__("B1").fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    ws.__getitem__("B1").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(1).height = 32

    ws.merge_cells("B2:P2")
    ws.__getitem__("B2").value = f"Fecha: {fecha_parte}   |   {filtro_texto}   |   Rincon de los Sauces"
    ws.__getitem__("B2").font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ws.__getitem__("B2").fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    ws.__getitem__("B2").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(2).height = 22

    borde = Border(left=Side(style="thin", color="829AB1"), right=Side(style="thin", color="829AB1"), top=Side(style="thin", color="829AB1"), bottom=Side(style="thin", color="829AB1"))
    hfill = PatternFill(start_color="243B53", end_color="243B53", fill_type="solid")
    hfont = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    enc = list(("Hora", "Empresa", "Yacimiento", "Punto Dosif.", "Producto Quimico", "cm Ini.", "Stock Ini (L)", "cm Fin.", "Stock Fin (L)", "Cons. Real (L)", "Dosis 24hs (L)", "Objetivo (L/d)", "Desvio (L)", "cm Relleno", "Stock c/Relleno (L)", "Observaciones"))
    for ci, t in enumerate(enc, start=1):
        c = ws.cell(row=4, column=ci, value=t)
        c.fill = hfill
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    fpar = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    for idx_r, r in enumerate(filas, start=5):
        for ci, v in enumerate(r, start=1):
            c = ws.cell(row=idx_r, column=ci, value=v)
            c.border = borde
            if idx_r % 2 == 0:
                c.fill = fpar

    # Obtener datos de Colchon, Ramales, TK02 y Novedades desde DB
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("SELECT novedad FROM obs_parte_diario WHERE fecha = ?", (fecha_parte,))
    nov_row = cur.fetchone()
    novedad_txt = nov_row.__getitem__(0) if nov_row and nov_row.__getitem__(0) else "Sin novedades operativas registradas."

    cur.execute("SELECT fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs FROM colchon_tk WHERE fecha = ?", (fecha_parte,))
    rows_col = cur.fetchall()
    cur.execute("SELECT fecha, ramal, solidos, agua, emulsion, total, obs FROM ramales_calidad WHERE fecha = ?", (fecha_parte,))
    rows_ram = cur.fetchall()
    cur.execute("SELECT fecha, grifo, solidos, agua, emulsion, total, obs FROM tk02_grifos WHERE fecha = ?", (fecha_parte,))
    rows_tk2 = cur.fetchall()
    conn.close()

    # Recuadro de Observacion General de Planta/Campo al pie del Parte Diario
    f_obs = len(filas) + 6
    ws.merge_cells(f"A{f_obs}:P{f_obs}")
    ws.cell(row=f_obs, column=1, value="OBSERVACIONES GENERALES DE PLANTA / CAMPO (PPM, Quimicos, Paradas, Calidad de Crudo):").font = Font(bold=True, color="1B365D")
    ws.merge_cells(f"A{f_obs+1}:P{f_obs+1}")
    c_nov = ws.cell(row=f_obs + 1, column=1, value=novedad_txt)
    c_nov.alignment = Alignment(wrap_text=True, vertical="top")
    c_nov.border = borde
    ws.row_dimensions.__getitem__(f_obs + 1).height = 42

    # Firmas
    f_pie = f_obs + 3
    ws.merge_cells(f"A{f_pie}:F{f_pie}")
    ws.cell(row=f_pie, column=1, value="____________________________________\nRECORREDOR / OPERADOR (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.merge_cells(f"I{f_pie}:P{f_pie}")
    ws.cell(row=f_pie, column=9, value="____________________________________\nSUPERVISION / CLIENTE (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.row_dimensions.__getitem__(f_pie).height = 34

    anchos = list((8, 15, 15, 14, 20, 9, 13, 9, 13, 13, 13, 13, 11, 10, 17, 26))
    for idx, w in enumerate(anchos, start=1):
        ws.column_dimensions.__getitem__(openpyxl.utils.get_column_letter(idx)).width = w

    # Hojas adicionales: COLCHON, RAMALES y TK02
    hojas_extra = list((
        ("COLCHON", list(("Fecha", "Tanque", "Altura Colchon (cm)", "Stock Petroleo", "Nivel Colchon", "% Corrida Tanque", "Observacion")), rows_col),
        ("RAMALES", list(("Fecha", "Ramal", "% Solidos", "% Agua", "% Emulsion", "% Total", "Observacion")), rows_ram),
        ("TK02", list(("Fecha", "Grifo TK02", "% Solidos", "% Agua", "% Emulsion", "% Total", "Observacion")), rows_tk2)
    ))
    for nombre_h, enc_h, datos_h in hojas_extra:
        wsh = wb.create_sheet(title=nombre_h)
        wsh.merge_cells("A1:G1")
        wsh.__getitem__("A1").value = f"CONTROL DE CALIDAD - {nombre_h} ({fecha_parte})"
        wsh.__getitem__("A1").font = Font(size=13, bold=True, color="FFFFFF")
        wsh.__getitem__("A1").fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
        wsh.__getitem__("A1").alignment = Alignment(horizontal="center", vertical="center")
        wsh.row_dimensions.__getitem__(1).height = 28
        for ci, th in enumerate(enc_h, start=1):
            ch = wsh.cell(row=3, column=ci, value=th)
            ch.fill = hfill
            ch.font = hfont
            ch.border = borde
            ch.alignment = Alignment(horizontal="center")
        for ri, rh in enumerate(datos_h, start=4):
            for ci, vh in enumerate(rh, start=1):
                cd = wsh.cell(row=ri, column=ci, value=vh)
                cd.border = borde
        for ci in range(1, 8):
            wsh.column_dimensions.__getitem__(openpyxl.utils.get_column_letter(ci)).width = 18

    wb.save(ruta)
    if abrir_auto:
        try:
            os.startfile(ruta)
        except Exception:
            pass

def previsualizar_parte(app, fecha_p, filtro_txt, filas):
    if not filas:
        messagebox.showwarning("Sin datos", "No hay mediciones registradas en esta fecha para previsualizar.")
        return
    win = ctk.CTkToplevel(app)
    win.title(f"Vista Previa Parte Diario - {fecha_p}")
    win.geometry("1280x650")
    win.grab_set()
    hdr = ctk.CTkFrame(win, fg_color="#1B365D", corner_radius=8)
    hdr.pack(fill="x", padx=12, pady=(12, 6))
    ctk.CTkLabel(hdr, text=f"PARTE DIARIO DE DOSIFICACION Y CALIDAD - {fecha_p}", font=ctk.CTkFont(size=17, weight="bold"), text_color="white").pack(pady=(10, 2))
    ctk.CTkLabel(hdr, text=f"Filtro: {filtro_txt}  |  Incluye hojas COLCHON, RAMALES, TK02 y Novedades", font=ctk.CTkFont(size=12), text_color="#D9E2EC").pack(pady=(0, 10))

    cols = ("Hora", "Empresa", "Yacimiento", "Punto", "Producto", "cm Ini", "Stk Ini", "cm Fin", "Stk Fin", "Real(L)", "24hs(L)", "Obj", "Desv", "cm Rell", "Stk Final+Rell", "Obs")
    tree = ttk.Treeview(win, columns=cols, show="headings")
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=78, anchor="center")
    for r in filas:
        tree.insert("", "end", values=list(r))
    tree.pack(fill="both", expand=True, padx=12, pady=6)

    def mandar_impresora():
        tmp = os.path.join(app.app_dir, f"Parte_Imprimir_{fecha_p}.xlsx")
        generar_parte_diario_xlsx(tmp, fecha_p, filtro_txt, filas, app.cfg.get("empresa_header", "RDLS"), app.db_partes, abrir_auto=False)
        try:
            os.startfile(tmp, "print")
            messagebox.showinfo("Imprimiendo", "Parte Diario enviado a la impresora.")
            win.destroy()
        except Exception:
            os.startfile(tmp)
            win.destroy()

    btns = ctk.CTkFrame(win, fg_color="transparent")
    btns.pack(fill="x", padx=12, pady=10)
    ctk.CTkButton(btns, text="Imprimir Parte Ahora", width=180, height=36, fg_color="#1D6F42", command=mandar_impresora).pack(side="right", padx=6)
    ctk.CTkButton(btns, text="Cerrar", width=120, height=36, fg_color="gray40", command=win.destroy).pack(side="right", padx=6)
