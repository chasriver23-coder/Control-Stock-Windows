import os
import subprocess
import urllib.parse
import webbrowser
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from graficos import dibujar_graficos, actualizar_panel_estadisticas
from excel_import import importar_excel_a_db


def generar_excel_formateado(ruta, titulo, subtitulo, enc, filas, abrir_auto=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Informe Stock"

    logo = os.path.join(os.getcwd(), "logo.png")
    if os.path.exists(logo):
        try:
            img = XLImage(logo)
            img.width = 110
            img.height = 55
            ws.add_image(img, "A1")
        except Exception:
            pass

    ucol = openpyxl.utils.get_column_letter(len(enc))
    ws.merge_cells(f"B1:{ucol}1")
    ws.__getitem__("B1").value = titulo
    ws.__getitem__("B1").font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws.__getitem__("B1").fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    ws.__getitem__("B1").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(1).height = 34

    ws.merge_cells(f"B2:{ucol}2")
    ws.__getitem__("B2").value = f"Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {subtitulo}"
    ws.__getitem__("B2").font = Font(name="Calibri", size=10, italic=True, color="1B365D")
    ws.__getitem__("B2").fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    ws.__getitem__("B2").alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions.__getitem__(2).height = 22

    hfill = PatternFill(start_color="243B53", end_color="243B53", fill_type="solid")
    hfont = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    borde = Border(left=Side(style="thin", color="CBD2D9"), right=Side(style="thin", color="CBD2D9"), top=Side(style="thin", color="CBD2D9"), bottom=Side(style="thin", color="CBD2D9"))

    for ci, txt in enumerate(enc, start=1):
        c = ws.cell(row=4, column=ci, value=txt)
        c.fill = hfill
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde
    ws.row_dimensions.__getitem__(4).height = 25

    fpar = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    for ri, fila in enumerate(filas, start=5):
        for ci, val in enumerate(fila, start=1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = borde
            if ri % 2 == 0:
                c.fill = fpar

    for ci in range(1, len(enc) + 1):
        cl = openpyxl.utils.get_column_letter(ci)
        ml = max((len(str(ws.cell(row=r, column=ci).value or "")) for r in range(4, len(filas) + 5)), default=12)
        ws.column_dimensions.__getitem__(cl).width = min(ml + 5, 42)

    wb.save(ruta)
    if abrir_auto:
        try:
            os.startfile(ruta)
        except Exception:
            pass


def imprimir_informe_excel(app, titulo, subtitulo, enc, filas):
    if not filas:
        messagebox.showwarning("Sin datos", "No hay registros visibles para previsualizar.")
        return
    win = ctk.CTkToplevel(app)
    win.title(f"Vista Previa - {titulo}")
    win.geometry("1020x620")
    win.grab_set()

    hdr = ctk.CTkFrame(win, fg_color="#1B365D", corner_radius=8)
    hdr.pack(fill="x", padx=12, pady=(12, 6))
    ctk.CTkLabel(hdr, text=titulo, font=ctk.CTkFont(size=17, weight="bold"), text_color="white").pack(pady=(10, 2))
    ctk.CTkLabel(hdr, text=f"Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {subtitulo}  |  Total: {len(filas)}", font=ctk.CTkFont(size=12), text_color="#D9E2EC").pack(pady=(0, 10))

    tabla_frame = ctk.CTkFrame(win)
    tabla_frame.pack(fill="both", expand=True, padx=12, pady=6)
    tree = ttk.Treeview(tabla_frame, columns=enc, show="headings")
    for col in enc:
        tree.heading(col, text=col)
        tree.column(col, width=115, anchor="center")
    for f in filas:
        tree.insert("", "end", values=list(f))
    tree.pack(fill="both", expand=True, padx=6, pady=6)

    def ejecutar_impresion():
        temp_xlsx = os.path.join(app.app_dir, f"Impresion_{datetime.now().strftime('%H%M%S')}.xlsx")
        generar_excel_formateado(temp_xlsx, titulo, subtitulo, enc, filas, abrir_auto=False)
        try:
            os.startfile(temp_xlsx, "print")
            messagebox.showinfo("Enviado", "Documento enviado a la impresora predeterminada.")
            win.destroy()
        except Exception:
            os.startfile(temp_xlsx)
            win.destroy()

    btns = ctk.CTkFrame(win, fg_color="transparent")
    btns.pack(fill="x", padx=12, pady=10)
    ctk.CTkButton(btns, text="Imprimir Ahora", width=160, height=36, fg_color="#1D6F42", command=ejecutar_impresion).pack(side="right", padx=6)
    ctk.CTkButton(btns, text="Cerrar Vista Previa", width=150, height=36, fg_color="gray40", command=win.destroy).pack(side="right", padx=6)


def compartir_stock_correo(app, enc, filas):
    if not filas:
        messagebox.showwarning("Sin datos", "No hay stock visible para compartir.")
        return
    adjunto = os.path.join(app.app_dir, f"Stock_Origen_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
    sub = f"{app.cfg.get('empresa_header', '')} | Filtro Origen: {app.filtro_stock_ori.get()}"
    generar_excel_formateado(adjunto, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas, abrir_auto=False)
    asunto = f"Informe de Stock Actual - {datetime.now().strftime('%d/%m/%Y')}"
    cuerpo = f"Adjunto informe de stock actualizado.\n\nArchivo generado en:\n{adjunto}"
    try:
        ps_cmd = f"$ol = New-Object -ComObject Outlook.Application; $m = $ol.CreateItem(0); $m.Subject = '{asunto}'; $m.Body = 'Adjunto informe de stock por Origen.'; $m.Attachments.Add('{adjunto}'); $m.Display()"
        subprocess.Popen(list(("powershell", "-WindowStyle", "Hidden", "-Command", ps_cmd)))
        messagebox.showinfo("Correo listo", "Se abrio un borrador en Outlook con el Excel adjunto.")
    except Exception:
        webbrowser.open(f"mailto:?subject={urllib.parse.quote(asunto)}&body={urllib.parse.quote(cuerpo)}")
        os.startfile(app.app_dir)
