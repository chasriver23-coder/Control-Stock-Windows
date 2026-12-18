import os
import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

def generar_parte_diario_xlsx(ruta, fecha_parte, punto_filtro, ingresos, salidas, empresa_titulo, abrir_auto=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IMPRIMIR"

    logo = os.path.join(os.getcwd(), "logo.png")
    if os.path.exists(logo):
        try:
            img = XLImage(logo)
            img.width = 115
            img.height = 55
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("B1:G1")
    ws["B1"] = f"PARTE DIARIO DE OPERACIONES Y DOSIFICACION - {empresa_titulo}"
    ws["B1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["B1"].fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells("B2:G2")
    ws["B2"] = f"Fecha del Parte: {fecha_parte}   |   Punto / Origen: {punto_filtro}   |   Rincon de los Sauces"
    ws["B2"].font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ws["B2"].fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    borde = Border(left=Side(style="thin", color="829AB1"), right=Side(style="thin", color="829AB1"), top=Side(style="thin", color="829AB1"), bottom=Side(style="thin", color="829AB1"))
    hfill_ing = PatternFill(start_color="1D6F42", end_color="1D6F42", fill_type="solid")
    hfill_sal = PatternFill(start_color="243B53", end_color="243B53", fill_type="solid")
    hfont = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

    # Bloque 1: INGRESOS DEL DIA
    ws.merge_cells("A4:G4")
    ws["A4"] = "1. INGRESOS DEL DIA"
    ws["A4"].font = Font(name="Calibri", size=11, bold=True, color="1D6F42")
    enc = list(("Punto / Bateria", "Material / Producto", "Detalle", "Cantidad", "Unidad", "Comprobante / Empresa", "Observaciones"))
    for ci, t in enumerate(enc, start=1):
        c = ws.cell(row=5, column=ci, value=t)
        c.fill = hfill_ing
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    fila_actual = 6
    for r in ingresos:
        for ci, v in enumerate(r, start=1):
            c = ws.cell(row=fila_actual, column=ci, value=v)
            c.border = borde
        fila_actual += 1
    if not ingresos:
        ws.merge_cells(f"A{fila_actual}:G{fila_actual}")
        ws.cell(row=fila_actual, column=1, value="Sin ingresos registrados en esta fecha.").border = borde
        fila_actual += 1

    # Bloque 2: DOSIFICACION / SALIDAS DEL DIA
    fila_actual += 1
    ws.merge_cells(f"A{fila_actual}:G{fila_actual}")
    ws.cell(row=fila_actual, column=1, value="2. DOSIFICACION Y SALIDAS DEL DIA").font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    fila_actual += 1
    for ci, t in enumerate(enc, start=1):
        c = ws.cell(row=fila_actual, column=ci, value=t)
        c.fill = hfill_sal
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    fila_actual += 1
    for r in salidas:
        for ci, v in enumerate(r, start=1):
            c = ws.cell(row=fila_actual, column=ci, value=v)
            c.border = borde
        fila_actual += 1
    if not salidas:
        ws.merge_cells(f"A{fila_actual}:G{fila_actual}")
        ws.cell(row=fila_actual, column=1, value="Sin dosificaciones ni salidas en esta fecha.").border = borde
        fila_actual += 1

    # Pie de Firmas
    fila_actual += 2
    ws.merge_cells(f"A{fila_actual}:C{fila_actual}")
    ws.cell(row=fila_actual, column=1, value="_______________________________\nENTREGO (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.merge_cells(f"E{fila_actual}:G{fila_actual}")
    ws.cell(row=fila_actual, column=5, value="_______________________________\nRECIBIO / CONFORME (Firma y Aclaracion)").alignment = Alignment(horizontal="center")
    ws.row_dimensions.__getitem__(fila_actual).height = 34

    anchos = list((18, 24, 24, 12, 10, 22, 28))
    for idx, w in enumerate(anchos, start=1):
        ws.column_dimensions.__getitem__(openpyxl.utils.get_column_letter(idx)).width = w

    wb.save(ruta)
    if abrir_auto:
        try:
            os.startfile(ruta)
        except Exception:
            pass

def previsualizar_parte(app, fecha_p, punto_f, ingresos, salidas):
    win = ctk.CTkToplevel(app)
    win.title(f"Vista Previa Parte Diario - {fecha_p}")
    win.geometry("1040x640")
    win.grab_set()

    hdr = ctk.CTkFrame(win, fg_color="#1B365D", corner_radius=8)
    hdr.pack(fill="x", padx=12, pady=(12, 6))
    ctk.CTkLabel(hdr, text=f"PARTE DIARIO RDLS - {fecha_p}", font=ctk.CTkFont(size=17, weight="bold"), text_color="white").pack(pady=(10, 2))
    ctk.CTkLabel(hdr, text=f"Punto/Bateria: {punto_f}  |  Ingresos: {len(ingresos)}  |  Dosificaciones/Salidas: {len(salidas)}", font=ctk.CTkFont(size=12), text_color="#D9E2EC").pack(pady=(0, 10))

    cols = ("Tipo", "Punto", "Material", "Detalle", "Cant.", "Unidad", "Comp./Empresa", "Observaciones")
    tree = ttk.Treeview(win, columns=cols, show="headings")
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=120, anchor="center")
    for r in ingresos:
        tree.insert("", "end", values=list(("INGRESO",)) + list(r))
    for r in salidas:
        tree.insert("", "end", values=list(("DOSIF/SALIDA",)) + list(r))
    tree.pack(fill="both", expand=True, padx=12, pady=6)

    def mandar_impresora():
        tmp = os.path.join(app.app_dir, f"Parte_Imprimir_{fecha_p}.xlsx")
        generar_parte_diario_xlsx(tmp, fecha_p, punto_f, ingresos, salidas, app.cfg.get("empresa_header", "RDLS"), abrir_auto=False)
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

