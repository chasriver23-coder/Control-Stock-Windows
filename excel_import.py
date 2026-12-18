import sqlite3
from datetime import datetime
from tkinter import messagebox, filedialog
import openpyxl


def importar_excel_a_db(db_name, callback_refrescar):
    ruta = filedialog.askopenfilename(filetypes=list((("Excel", "*.xlsx"),)))
    if not ruta:
        return
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True)
        ws = wb.active
        fini, mapa = None, {}
        for r in range(1, 15):
            vals = list(str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1))
            if "fecha" in vals and "producto" in vals:
                fini = r + 1
                mapa = {nom: idx for idx, nom in enumerate(vals, start=1)}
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
            fecha = fraw.strftime("%Y-%m-%d") if isinstance(fraw, datetime) else str(fraw or datetime.now().strftime("%Y-%m-%d")).__getitem__(slice(0, 10))
            tipo = str(ws.cell(row=r, column=mapa.get("tipo", 0)).value or "Ingreso").strip().capitalize()
            tipo = tipo if tipo in ("Ingreso", "Salida") else "Ingreso"
            det = str(ws.cell(row=r, column=mapa.get("detalles", 0)).value or "")
            ori = str(ws.cell(row=r, column=mapa.get("origen", mapa.get("deposito", 0))).value or "General").strip()
            dest = str(ws.cell(row=r, column=mapa.get("destino", mapa.get("empresa", 0))).value or "")
            lug = str(ws.cell(row=r, column=mapa.get("lugar", 0)).value or "")
            rem = str(ws.cell(row=r, column=mapa.get("remito", 0)).value or "")
            tra = str(ws.cell(row=r, column=mapa.get("transporta", 0)).value or "")
            con = str(ws.cell(row=r, column=mapa.get("contacto", 0)).value or "")
            obs = str(ws.cell(row=r, column=mapa.get("observaciones", 0)).value or "")
            cur.execute("INSERT INTO movimientos (fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (fecha, tipo, str(prod).strip(), det, ori, dest, lug, float(cant), rem, tra, con, obs))
            imp += 1
        conn.commit()
        conn.close()
        callback_refrescar()
        messagebox.showinfo("Listo", f"Se importaron {imp} movimientos.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

