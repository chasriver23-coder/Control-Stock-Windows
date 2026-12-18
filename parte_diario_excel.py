import os
from tkinter import ttk, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

def generar_parte_diario_xlsx(ruta, fecha_parte, filtro_texto, filas, empresa_titulo, abrir_auto=True):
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
    ws.__getitem__("B1").value = f"PARTE DIARIO DE DOSIFICACION Y NIVELES DE SKID - {empresa_titulo}"
    ws.__getitem__("B1").font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws.__getitem__("B1").fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    ws.__getitem__("B1").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(1).height = 32

    ws.merge_cells("B2:P2")
    ws.__getitem__("B2").value = f"Fecha del Parte: {fecha_parte}   |   Filtro: {filtro_texto}   |   Rincon de los Sauces"
    ws.__getitem__("B2").font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ws.__getitem__("B2").fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    ws.__getitem__("B2").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(2).height = 22

    borde = Border(left=Side(style="thin", color="829AB1"), right=Side(style="thin", color="829AB1"), top=Side(style="thin", color="829AB1"), bottom=Side(style="thin", color="829AB1"))
    hfill = PatternFill(start_color="243B53", end_color="243B53", fill_type="solid")
    hfont = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    enc = list((
        "Hora", "Empresa", "Yacimiento", "Punto Dosif.", "Producto Quimico",
        "cm Ini.", "Stock Ini (L)", "cm Fin.", "Stock Fin (L)",
        "Cons. Real (L)", "Dosis 24hs (L)", "Objetivo (L/d)", "Desvio (L)",
        "cm Relleno", "Stock c/Relleno (L)", "Observaciones"
    ))
    for ci, t in enumerate(enc, start=1):
        c = ws.cell(row=4, column=ci, value=t)
        c.fill = hfill
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde
    ws.row_dimensions.__getitem__(4).height = 24

    fpar = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    for idx_r, r in enumerate(filas, start=5):
        for ci, v in enumerate(r, start=1):
            c = ws.cell(row=idx_r, column=ci, value=v)
            c.border = borde
            if idx_r % 2 == 0:
                c.fill = fpar

    fila_pie = len(filas) + 7
    ws.merge_cells(f"A{fila_pie}:F{fila_pie}")
    ws.cell(row=fila_pie, column=1, value="____________________________________\nRECORREDOR / OPERADOR (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.merge_cells(f"I{fila_pie}:P{fila_pie}")
    ws.cell(row=fila_pie, column=9, value="____________________________________\nSUPERVISION / CLIENTE (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.row_dimensions.__getitem__(fila_pie).height = 34

    anchos = list((8, 15, 15, 14, 20, 9, 13, 9, 13, 13, 13, 13, 11, 10, 17, 26))
    for idx, w in enumerate(anchos, start=1):
        ws.column_dimensions.__getitem__(openpyxl.utils.get_column_letter(idx)).width = w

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
    ctk.CTkLabel(hdr, text=f"PARTE DIARIO DE DOSIFICACION - {fecha_p}", font=ctk.CTkFont(size=17, weight="bold"), text_color="white").pack(pady=(10, 2))
    ctk.CTkLabel(hdr, text=f"Filtro: {filtro_txt}  |  Registros: {len(filas)}", font=ctk.CTkFont(size=12), text_color="#D9E2EC").pack(pady=(0, 10))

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
        generar_parte_diario_xlsx(tmp, fecha_p, filtro_txt, filas, app.cfg.get("empresa_header", "RDLS"), abrir_auto=False)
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

