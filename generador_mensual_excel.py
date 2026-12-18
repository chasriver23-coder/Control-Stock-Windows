import os
import sqlite3
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.chart import BarChart, LineChart, Reference

MESES_ES = list(("", "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"))
DIAS_ES = list(("lun", "mar", "mie", "jue", "vie", "sab", "dom"))

def exportar_libro_mensual_rdls(ruta_xlsx, mes_yyyy_mm, db_partes, abrir_auto=True):
    conn = sqlite3.connect(db_partes)
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT fecha FROM mediciones_skid WHERE fecha LIKE ? ORDER BY fecha ASC", (f"{mes_yyyy_mm}%",))
    fechas = list(r.__getitem__(0) for r in cur.fetchall())
    if not fechas:
        conn.close()
        return False

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    borde = Border(left=Side(style="thin", color="808080"), right=Side(style="thin", color="808080"), top=Side(style="thin", color="808080"), bottom=Side(style="thin", color="808080"))
    fill_negro = PatternFill(start_color="1C1C1C", end_color="1C1C1C", fill_type="solid")
    fill_gris = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    fill_amarillo = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")
    font_blanco = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=10, bold=True)

    for f_str in fechas:
        dt = datetime.strptime(f_str, "%Y-%m-%d")
        nombre_hoja = f"{dt.day}-{MESES_ES.__getitem__(dt.month)}"
        ws = wb.create_sheet(title=nombre_hoja)
        ws.sheet_properties.tabColor = "C00000"

        # Logos opcionales (logo_reco.png y logo_ypf.png o logo.png)
        for img_name, celda in list((("logo_reco.png", "A1"), ("logo.png", "A1"), ("logo_ypf.png", "P1"))):
            p_img = os.path.join(os.getcwd(), img_name)
            if os.path.exists(p_img):
                try:
                    im = XLImage(p_img)
                    im.width = 110
                    im.height = 48
                    ws.add_image(im, celda)
                except Exception:
                    pass

        ws.merge_cells("D1:N1")
        ws.__getitem__("D1").value = "TRATAMIENTO QUIMICO - PTC CHIHUIDO"
        ws.__getitem__("D1").font = Font(name="Calibri", size=14, bold=True)
        ws.__getitem__("D1").alignment = Alignment(horizontal="center")

        ws.merge_cells("D2:N2")
        ws.__getitem__("D2").value = "DESHIDRATACION"
        ws.__getitem__("D2").font = Font(name="Calibri", size=12, bold=True)
        ws.__getitem__("D2").alignment = Alignment(horizontal="center")

        ws.merge_cells("D3:N3")
        ws.__getitem__("D3").value = "PARTE DIARIO"
        ws.__getitem__("D3").font = Font(name="Calibri", size=13, bold=True, color="1F4E78")
        ws.__getitem__("D3").alignment = Alignment(horizontal="center")

        # Fecha y Operadores
        ws.__getitem__("A5").value = "FECHA:"
        ws.__getitem__("A5").font = Font(bold=True, color="C00000")
        ws.__getitem__("B5").value = f"{DIAS_ES.__getitem__(dt.weekday())} {dt.strftime('%d/%m/%Y')}"
        ws.__getitem__("B5").font = font_bold
        ws.__getitem__("B5").border = borde

        cur.execute("SELECT operadores, novedad FROM obs_parte_diario WHERE fecha = ?", (f_str,))
        nov_row = cur.fetchone()
        ops_txt = nov_row.__getitem__(0) if nov_row and nov_row.__getitem__(0) else ""
        nov_txt = nov_row.__getitem__(1) if nov_row and nov_row.__getitem__(1) else ""

        ws.__getitem__("O4").value = "Op:"
        ws.__getitem__("P4").value = ops_txt
        ws.__getitem__("P4").font = font_bold

        # --- BLOQUE IZQUIERDO: TABLA DE DOSIFICACION ---
        ws.merge_cells("E6:G6")
        ws.__getitem__("E6").value = "STOCK"
        ws.__getitem__("E6").fill = fill_negro
        ws.__getitem__("E6").font = font_blanco
        ws.__getitem__("E6").alignment = Alignment(horizontal="center")

        enc_izq = list(("COLECTOR", "PUNTO DOSIF", "PRODUCTO", "DOSIF Lts/24HS", "DIAS", "LTS", "Dia Anterior", "PPM", "Reposicion", "OBS"))
        for ci, t in enumerate(enc_izq, start=1):
            c = ws.cell(row=7, column=ci, value=t)
            c.fill = fill_gris
            c.font = font_bold
            c.border = borde
            c.alignment = Alignment(horizontal="center", wrap_text=True)

        cur.execute("""
            SELECT p.colector, m.punto, m.producto, m.dosis_24hs, m.stk_con_relleno, m.stk_ini, p.ppm, (m.stk_con_relleno - m.stk_fin), m.observacion
            FROM mediciones_skid m
            LEFT JOIN puntos_dosif p ON m.punto = p.punto
            WHERE m.fecha = ?
            ORDER BY p.colector, m.punto
        """, (f_str,))
        regs = cur.fetchall()

        fila = 8
        tot_deshid = 0.0
        for r in regs:
            col_nom, pto, prod, d24, stk_act, stk_ant, ppm, repos, obs = r
            dias_aut = round(stk_act / d24) if d24 > 0 else 0
            tot_deshid += float(d24 or 0)
            vals = list((col_nom or "", pto, prod, round(d24, 2), dias_aut, round(stk_act), round(stk_ant), round(ppm or 0), round(repos or 0), obs or ""))
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(row=fila, column=ci, value=v)
                c.border = borde
                if ci == 1:
                    c.fill = fill_amarillo
                    c.font = font_bold
                elif ci in (4, 5, 6, 7, 8, 9):
                    c.alignment = Alignment(horizontal="center")
            fila += 1

        ws.__getitem__(f"A{fila}").value = "TOTAL DESHIDRATACION"
        ws.__getitem__(f"A{fila}").font = Font(bold=True, color="1F4E78")
        ws.__getitem__(f"D{fila}").value = round(tot_deshid)
        ws.__getitem__(f"D{fila}").font = Font(size=11, bold=True)
        ws.__getitem__(f"D{fila}").fill = fill_gris
        ws.__getitem__(f"D{fila}").border = borde
        ws.__getitem__(f"D{fila}").alignment = Alignment(horizontal="center")

        if nov_txt:
            ws.merge_cells(f"A{fila+2}:J{fila+2}")
            ws.cell(row=fila + 2, column=1, value=f"NOVEDADES PLANTA / CAMPO: {nov_txt}").font = Font(bold=True, color="900000")
                  # --- BLOQUE DERECHO: RAMALES DE ENTRADA, GRIFOS TK02, TK03 Y GRAFICO ---
        ws.merge_cells("L7:O7")
        ws.__getitem__("L7").value = "RAMALES DE ENTRADA"
        ws.__getitem__("L7").fill = fill_negro
        ws.__getitem__("L7").font = font_blanco

        cur.execute("SELECT hora, ramal, solidos, agua, emulsion, total, obs FROM ramales_calidad WHERE fecha = ?", (f_str,))
        ram_rows = cur.fetchall()
        hora_ram = ram_rows.__getitem__(0).__getitem__(0) if ram_rows else ""
        ws.__getitem__("P7").value = f"HORA: {hora_ram}"
        ws.__getitem__("P7").fill = fill_gris
        ws.__getitem__("P7").font = font_bold

        for ci, t in enumerate(list(("GRIFO", "SOLIDOS", "AGUA", "EMULSION", "TOTAL", "OBS")), start=12):
            c = ws.cell(row=8, column=ci, value=t)
            c.fill = fill_negro
            c.font = font_blanco
            c.border = borde
            c.alignment = Alignment(horizontal="center")

        mapa_ram = {r.__getitem__(1): r for r in ram_rows}
        for idx_r, nom_r in enumerate(list(("LOMITAS 1", "LOMITAS 2", "LOMITAS 3", "CHSN-1", "CHSN-2", "CHSN-3")), start=9):
            dat = mapa_ram.get(nom_r)
            vals_r = list((nom_r, dat.__getitem__(2) if dat else "", dat.__getitem__(3) if dat else "", dat.__getitem__(4) if dat else "", dat.__getitem__(5) if dat else "", dat.__getitem__(6) if dat else ""))
            for ci, v in enumerate(vals_r, start=12):
                c = ws.cell(row=idx_r, column=ci, value=v)
                c.border = borde
                if ci == 12:
                    c.fill = fill_gris

        # GRIFOS TK02
        cur.execute("SELECT hora, temp_c, grifo, solidos, agua, emulsion, total, obs FROM tk02_grifos WHERE fecha = ?", (f_str,))
        tk2_rows = cur.fetchall()
        h_tk2 = tk2_rows.__getitem__(0).__getitem__(0) if tk2_rows else ""
        t_tk2 = tk2_rows.__getitem__(0).__getitem__(1) if tk2_rows else 0.0

        ws.merge_cells("L15:M15")
        ws.__getitem__("L15").value = "GRIFOS TK02"
        ws.__getitem__("L15").fill = fill_negro
        ws.__getitem__("L15").font = font_blanco
        ws.__getitem__("N15").value = f"T° {t_tk2} °C"
        ws.__getitem__("N15").fill = fill_gris
        ws.__getitem__("N15").font = font_bold
        ws.__getitem__("P15").value = f"HORA: {h_tk2}"
        ws.__getitem__("P15").fill = fill_gris
        ws.__getitem__("P15").font = font_bold

        for ci, t in enumerate(list(("GRIFO", "SOLIDOS", "AGUA", "EMULSION", "TOTAL", "OBS")), start=12):
            c = ws.cell(row=17, column=ci, value=t)
            c.fill = fill_negro
            c.font = font_blanco
            c.border = borde
            c.alignment = Alignment(horizontal="center")

        mapa_tk2 = {str(r.__getitem__(2)): r for r in tk2_rows}
        for idx_g, g_num in enumerate(list(("6", "8", "9", "10", "11")), start=18):
            dg = mapa_tk2.get(g_num)
            vals_g = list((g_num, dg.__getitem__(3) if dg else "", dg.__getitem__(4) if dg else "", dg.__getitem__(5) if dg else "", dg.__getitem__(6) if dg else "", dg.__getitem__(7) if dg else ""))
            for ci, v in enumerate(vals_g, start=12):
                c = ws.cell(row=idx_g, column=ci, value=v)
                c.border = borde
                if ci == 12:
                    c.fill = fill_gris

        # ENTRADA GENERAL TK03
        ws.merge_cells("L24:Q24")
        ws.__getitem__("L24").value = "ENTRADA GENERAL TK03"
        ws.__getitem__("L24").fill = fill_negro
        ws.__getitem__("L24").font = font_blanco
        for ci, t in enumerate(list(("SOLIDOS", "AGUA", "EMULSION", "TOTAL")), start=13):
            c = ws.cell(row=25, column=ci, value=t)
            c.fill = fill_negro
            c.font = font_blanco
            c.border = borde
            c.alignment = Alignment(horizontal="center")

        cur.execute("SELECT solidos, agua, emulsion, total FROM tk03_entrada WHERE fecha = ? ORDER BY id DESC LIMIT 1", (f_str,))
        d_tk3 = cur.fetchone()
        for ci, v in enumerate(list((d_tk3.__getitem__(0) if d_tk3 else "", d_tk3.__getitem__(1) if d_tk3 else "", d_tk3.__getitem__(2) if d_tk3 else "", d_tk3.__getitem__(3) if d_tk3 else "")), start=13):
            c = ws.cell(row=26, column=ci, value=v)
            c.border = borde
            c.alignment = Alignment(horizontal="center")

        # Datos y Grafico TK 02 (Stock Petroleo vs % Corrida)
        cur.execute("SELECT fecha, stock_petroleo, corrida_pct FROM colchon_tk WHERE fecha <= ? ORDER BY fecha DESC LIMIT 7", (f_str,))
        hist_col = list(reversed(cur.fetchall()))
        if hist_col:
            ws.__getitem__("L38").value = "Fecha"
            ws.__getitem__("M38").value = "STOCK PETROLEO"
            ws.__getitem__("N38").value = "% CORRIDA"
            for idx_c, rc in enumerate(hist_col, start=39):
                ws.cell(row=idx_c, column=12, value=rc.__getitem__(0).__getitem__(slice(5, 10)))
                ws.cell(row=idx_c, column=13, value=rc.__getitem__(1))
                ws.cell(row=idx_c, column=14, value=rc.__getitem__(2))
            chart = BarChart()
            chart.title = "TK 02"
            chart.height = 6.5
            chart.width = 14
            data_ref = Reference(ws, min_col=13, min_row=38, max_row=38 + len(hist_col))
            cats_ref = Reference(ws, min_col=12, min_row=39, max_row=38 + len(hist_col))
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            line = LineChart()
            line_ref = Reference(ws, min_col=14, min_row=38, max_row=38 + len(hist_col))
            line.add_data(line_ref, titles_from_data=True)
            line.y_axis.axId = 200
            line.y_axis.crosses = "max"
            chart += line
            ws.add_chart(chart, "L28")

        anchos = {1: 15, 2: 16, 3: 12, 4: 13, 5: 8, 6: 9, 7: 11, 8: 8, 9: 10, 10: 24, 11: 3, 12: 13, 13: 10, 14: 10, 15: 10, 16: 10, 17: 18}
        for col_i, w_val in anchos.items():
            ws.column_dimensions.__getitem__(openpyxl.utils.get_column_letter(col_i)).width = w_val

    conn.close()
    wb.save(ruta_xlsx)
    if abrir_auto:
        try:
            os.startfile(ruta_xlsx)
        except Exception:
            pass
    return True
