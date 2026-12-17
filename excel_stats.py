import os
import sqlite3
from datetime import datetime
from tkinter import messagebox, filedialog
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg


def generar_excel_formateado(ruta, titulo, subtitulo, enc, filas):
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
    ws["B1"] = titulo
    ws["B1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws["B1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(f"B2:{ucol}2")
    ws["B2"] = f"Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {subtitulo}"
    ws["B2"].font = Font(name="Calibri", size=10, italic=True, color="1F4E78")
    ws["B2"].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    hfill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    hfont = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    borde = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF")
    )

    for ci, txt in enumerate(enc, start=1):
        c = ws.cell(row=4, column=ci, value=txt)
        c.fill = hfill
        c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde
    ws.row_dimensions[4].height = 24

    fpar = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    for ri, fila in enumerate(filas, start=5):
        for ci, val in enumerate(fila, start=1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = borde
            if ri % 2 == 0:
                c.fill = fpar

    for ci in range(1, len(enc) + 1):
        cl = openpyxl.utils.get_column_letter(ci)
        ml = max((len(str(ws.cell(row=r, column=ci).value or "")) for r in range(4, len(filas) + 5)), default=12)
        ws.column_dimensions[cl].width = min(ml + 5, 42)

    wb.save(ruta)


def importar_excel_a_db(db_name, callback_refrescar):
    ruta = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if not ruta:
        return
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True)
        ws = wb.active
        fini = None
        mapa = {}
        for r in range(1, 15):
            vals = [str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            if "fecha" in vals and "producto" in vals:
                fini = r + 1
                for idx, nom in enumerate(vals, start=1):
                    mapa[nom] = idx
                break
        if not fini:
            messagebox.showerror("Error", "El Excel debe tener columnas: Fecha, Tipo, Producto, Deposito y Cantidad.")
            return
        conn = sqlite3.connect(db_name)
        cur = conn.cursor()
        imp = 0
        for r in range(fini, ws.max_row + 1):
            prod = ws.cell(row=r, column=mapa.get("producto", 0)).value
            cant = ws.cell(row=r, column=mapa.get("cantidad", 0)).value
            if not prod or cant is None:
                continue
            fraw = ws.cell(row=r, column=mapa.get("fecha", 0)).value
            fecha = fraw.strftime("%Y-%m-%d") if isinstance(fraw, datetime) else str(fraw or datetime.now().strftime("%Y-%m-%d"))[:10]
            tipo = str(ws.cell(row=r, column=mapa.get("tipo", 0)).value or "Ingreso").strip().capitalize()
            if tipo not in ("Ingreso", "Salida"):
                tipo = "Ingreso"
            det = str(ws.cell(row=r, column=mapa.get("detalles", 0)).value or "")
            dep = str(ws.cell(row=r, column=mapa.get("deposito", 0)).value or "General").strip()
            emp = str(ws.cell(row=r, column=mapa.get("empresa", 0)).value or "")
            lug = str(ws.cell(row=r, column=mapa.get("lugar", 0)).value or "")
            obs = str(ws.cell(row=r, column=mapa.get("observaciones", 0)).value or "")
            cur.execute("INSERT INTO movimientos (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", (fecha, tipo, str(prod).strip(), det, dep, emp, lug, float(cant), obs))
            imp += 1
        conn.commit()
        conn.close()
        callback_refrescar()
        messagebox.showinfo("Listo", f"Se importaron {imp} movimientos.")
    except Exception as e:
        messagebox.showerror("Error", str(e))


def dibujar_graficos(container, d_dep, d_top):
    for w in container.winfo_children():
        w.destroy()
    fig = Figure(figsize=(11, 4.5), dpi=100)
    ax1 = fig.add_subplot(121)
    ax2 = fig.add_subplot(122)

    if d_dep:
        ax1.bar([d[0] for d in d_dep], [max(d[1], 0) for d in d_dep], color="#2F5597")
        ax1.set_title("Stock Actual por Deposito")
        ax1.tick_params(axis="x", rotation=25)
    else:
        ax1.set_title("Sin datos de depositos aun")

    if d_top:
        ax2.barh([d[0] for d in d_top][::-1], [d[1] for d in d_top][::-1], color="#D96B27")
        ax2.set_title("Top Productos con Mayor Salida")
    else:
        ax2.set_title("Sin salidas registradas aun")

    fig.tight_layout()
    canvas = FigureCanvasTkAgg(fig, master=container)
    canvas.draw()
    canvas.get_tk_widget().pack(fill="both", expand=True)
