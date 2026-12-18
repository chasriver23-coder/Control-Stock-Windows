import os
import sqlite3
import subprocess
import urllib.parse
import webbrowser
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


def imprimir_informe_excel(app, titulo, subtitulo, enc, filas):
    if not filas:
        messagebox.showwarning("Sin datos", "No hay registros visibles para imprimir.")
        return
    temp_xlsx = os.path.join(app.app_dir, f"Impresion_{datetime.now().strftime('%H%M%S')}.xlsx")
    generar_excel_formateado(temp_xlsx, titulo, subtitulo, enc, filas)
    try:
        os.startfile(temp_xlsx, "print")
        messagebox.showinfo("Imprimiendo", "El informe se envio a tu impresora predeterminada.")
    except Exception:
        os.startfile(temp_xlsx)
        messagebox.showinfo("Vista previa", "Se abrio el informe en Excel para que lo imprimas desde alli (Ctrl + P).")


def compartir_stock_correo(app, enc, filas):
    if not filas:
        messagebox.showwarning("Sin datos", "No hay stock visible para compartir.")
        return
    adjunto = os.path.join(app.app_dir, f"Stock_Origen_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
    sub = f"{app.cfg.get('empresa_header', '')} | Filtro Origen: {app.filtro_stock_ori.get()}"
    generar_excel_formateado(adjunto, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas)

    # Intenta abrir cliente de correo predeterminado con archivo adjunto (Outlook / MAPI) o mailto
    asunto = f"Informe de Stock Actual - {datetime.now().strftime('%d/%m/%Y')}"
    cuerpo = f"Adjunto informe de stock actualizado.\n\nArchivo generado en:\n{adjunto}"
    try:
        ps_cmd = (
            f"$ol = New-Object -ComObject Outlook.Application; "
            f"$m = $ol.CreateItem(0); "
            f"$m.Subject = '{asunto}'; "
            f"$m.Body = 'Adjunto informe de stock por Origen.'; "
            f"$m.Attachments.Add('{adjunto}'); "
            f"$m.Display()"
        )
        subprocess.Popen(["powershell", "-WindowStyle", "Hidden", "-Command", ps_cmd])
        messagebox.showinfo("Correo listo", "Se abrio un borrador en Outlook con el Excel ya adjuntado.")
    except Exception:
        app.clipboard_clear()
        app.clipboard_append(adjunto)
        mailto = f"mailto:?subject={urllib.parse.quote(asunto)}&body={urllib.parse.quote(cuerpo)}"
        webbrowser.open(mailto)
        os.startfile(app.app_dir)
        messagebox.showinfo("Correo abierto", f"Se abrio tu correo predeterminado y la carpeta del archivo para que lo arrastres:\n{adjunto}")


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
            messagebox.showerror("Error", "El Excel debe tener columnas: Fecha, Tipo, Producto, Origen y Cantidad.")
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
            ori = str(ws.cell(row=r, column=mapa.get("origen", mapa.get("deposito", 0))).value or "General").strip()
            dest = str(ws.cell(row=r, column=mapa.get("destino", mapa.get("empresa", 0))).value or "")
            lug = str(ws.cell(row=r, column=mapa.get("lugar", 0)).value or "")
            rem = str(ws.cell(row=r, column=mapa.get("remito", 0)).value or "")
            tra = str(ws.cell(row=r, column=mapa.get("transporta", 0)).value or "")
            con = str(ws.cell(row=r, column=mapa.get("contacto", 0)).value or "")
            obs = str(ws.cell(row=r, column=mapa.get("observaciones", 0)).value or "")
            cur.execute(
                "INSERT INTO movimientos (fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (fecha, tipo, str(prod).strip(), det, ori, dest, lug, float(cant), rem, tra, con, obs)
            )
            imp += 1
        conn.commit()
        conn.close()
        callback_refrescar()
        messagebox.showinfo("Listo", f"Se importaron {imp} movimientos.")
    except Exception as e:
        messagebox.showerror("Error", str(e))


def dibujar_graficos(container, tipo_grafico, d_ori, d_top, d_linea):
    for w in container.winfo_children():
        w.destroy()
    fig = Figure(figsize=(11.5, 4.5), dpi=100)

    if tipo_grafico == "Lineas":
        ax = fig.add_subplot(111)
        if d_linea:
            fechas = [r[0] for r in d_linea]
            ing = [r[1] for r in d_linea]
            sal = [r[2] for r in d_linea]
            ax.plot(fechas, ing, marker="o", linewidth=2.5, color="#2E8B57", label="Ingresos")
            ax.plot(fechas, sal, marker="s", linewidth=2.5, color="#C0392B", label="Salidas")
            ax.set_title("Evolucion Diaria de Ingresos vs Salidas")
            ax.legend()
            ax.grid(True, linestyle="--", alpha=0.5)
            ax.tick_params(axis="x", rotation=25)
        else:
            ax.set_title("Sin movimientos suficientes para grafico de lineas")
    else:
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)
        if d_ori:
            ax1.bar([d[0] for d in d_ori], [max(d[1], 0) for d in d_ori], color="#2F5597")
            ax1.set_title("Stock Actual por Origen")
            ax1.tick_params(axis="x", rotation=25)
        else:
            ax1.set_title("Sin datos de Origen aun")
        if d_top:
            ax2.barh([d[0] for d in d_top][::-1], [d[1] for d in d_top][::-1], color="#D96B27")
            ax2.set_title("Top Productos con Mayor Salida")
        else:
            ax2.set_title("Sin salidas registradas aun")

    fig.tight_layout()
    canvas = FigureCanvasTkAgg(fig, master=container)
    canvas.draw()
    canvas.get_tk_widget().pack(fill="both", expand=True)
def actualizar_panel_estadisticas(app):
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("SELECT COUNT(DISTINCT producto), COUNT(DISTINCT origen) FROM movimientos")
    cp, co = cur.fetchone()
    cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) FROM movimientos")
    ti, ts = cur.fetchone()

    app.lbl_kpi_prod.configure(text=f"Productos: {cp}")
    app.lbl_kpi_ori.configure(text=f"Origenes: {co}")
    app.lbl_kpi_ing.configure(text=f"Total Ingresos: {ti:g}")
    app.lbl_kpi_sal.configure(text=f"Total Salidas: {ts:g}")

    cur.execute("SELECT origen, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) AS stock FROM movimientos GROUP BY origen ORDER BY stock DESC LIMIT 8")
    d_ori = cur.fetchall()
    cur.execute("SELECT producto, SUM(cantidad) AS total_sal FROM movimientos WHERE tipo='Salida' GROUP BY producto ORDER BY total_sal DESC LIMIT 6")
    d_top = cur.fetchall()
    cur.execute("SELECT fecha, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END) FROM movimientos GROUP BY fecha ORDER BY fecha ASC LIMIT 25")
    d_linea = cur.fetchall()
    conn.close()

    dibujar_graficos(app.chart_container, app.combo_grafico.get(), d_ori, d_top, d_linea)

