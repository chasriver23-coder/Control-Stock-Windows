import sqlite3
from datetime import datetime

def _num(val, default=0.0):
    if val is None or str(val).strip() == "":
        return default
    return float(str(val).strip().replace(",", "."))

def _fecha(val):
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    return str(val).strip().__getitem__(slice(0, 10))

def _hora(val):
    if hasattr(val, "strftime"):
        return val.strftime("%H:%M")
    txt = str(val or "08:00").strip()
    return txt.__getitem__(slice(0, 5)) if len(txt) >= 5 else "08:00"

def importar_hojas_extra_master(wb, db_stock, db_partes):
    cont = {"puntos": 0, "movs": 0, "colchon": 0, "ramales": 0, "tk02": 0}

    # 1. Movimientos de Control de Stock
    if "Movimientos Stock" in wb.sheetnames:
        ws = wb.__getitem__("Movimientos Stock")
        c1 = sqlite3.connect(db_stock)
        cur1 = c1.cursor()
        for r in range(2, ws.max_row + 1):
            f_raw = ws.cell(row=r, column=1).value
            prod = ws.cell(row=r, column=3).value
            cant_raw = ws.cell(row=r, column=8).value
            if not f_raw or not prod or cant_raw is None or str(cant_raw).strip() == "":
                continue
            f_str = _fecha(f_raw)
            tipo = str(ws.cell(row=r, column=2).value or "Ingreso").strip().capitalize()
            tipo = tipo if tipo in ("Ingreso", "Salida") else "Ingreso"
            prod_s = str(prod).strip()
            det = str(ws.cell(row=r, column=4).value or "").strip()
            ori = str(ws.cell(row=r, column=5).value or "General").strip()
            dest = str(ws.cell(row=r, column=6).value or "").strip()
            lug = str(ws.cell(row=r, column=7).value or "").strip()
            cant = _num(cant_raw)
            rem = str(ws.cell(row=r, column=9).value or "").strip()
            tra = str(ws.cell(row=r, column=10).value or "").strip()
            con = str(ws.cell(row=r, column=11).value or "").strip()
            obs = str(ws.cell(row=r, column=12).value or "").strip()
            cur1.execute("SELECT COUNT(*) FROM movimientos WHERE fecha = ? AND tipo = ? AND producto = ? AND origen = ? AND cantidad = ? AND COALESCE(remito, '') = ?", (f_str, tipo, prod_s, ori, cant, rem))
            if cur1.fetchone().__getitem__(0) == 0:
                cur1.execute("INSERT OR IGNORE INTO productos (nombre, descripcion, categoria) VALUES (?, ?, '')", (prod_s, det))
                cur1.execute("INSERT INTO movimientos (fecha, tipo, producto, detalles, origen, destino, lugar, cantidad, remito, transporta, contacto, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, tipo, prod_s, det, ori, dest, lug, cant, rem, tra, con, obs))
                cont.__setitem__("movs", cont.__getitem__("movs") + 1)
        c1.commit()
        c1.close()

    # 2. Listas Puntos, COLCHON, RAMALES y TK02
    c2 = sqlite3.connect(db_partes)
    cur2 = c2.cursor()

    if "Listas Puntos" in wb.sheetnames:
        ws = wb.__getitem__("Listas Puntos")
        for r in range(2, ws.max_row + 1):
            pto = ws.cell(row=r, column=2).value
            if not pto or str(pto).strip() == "":
                continue
            col = str(ws.cell(row=r, column=1).value or "").strip()
            emp = str(ws.cell(row=r, column=3).value or "").strip()
            yac = str(ws.cell(row=r, column=4).value or "").strip()
            prod = str(ws.cell(row=r, column=5).value or "").strip()
            l24 = _num(ws.cell(row=r, column=6).value)
            ppm = _num(ws.cell(row=r, column=7).value)
            coef = _num(ws.cell(row=r, column=8).value, 10.83)
            cur2.execute("INSERT OR REPLACE INTO puntos_dosif (punto, colector, empresa, yacimiento, producto, litros_dia, ppm, factor_cm) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", (str(pto).strip(), col, emp, yac, prod, l24, ppm, coef))
            cont.__setitem__("puntos", cont.__getitem__("puntos") + 1)

    if "COLCHON" in wb.sheetnames:
        ws = wb.__getitem__("COLCHON")
        for r in range(2, ws.max_row + 1):
            f_raw, tk_raw = ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value
            if not f_raw or not tk_raw:
                continue
            f_str, tk = _fecha(f_raw), str(tk_raw).strip()
            alt = _num(ws.cell(row=r, column=3).value)
            stk = _num(ws.cell(row=r, column=4).value)
            niv = _num(ws.cell(row=r, column=5).value)
            corr = round((niv / stk) * 100.0, 2) if stk > 0 else _num(ws.cell(row=r, column=6).value)
            obs = str(ws.cell(row=r, column=7).value or "").strip()
            cur2.execute("SELECT COUNT(*) FROM colchon_tk WHERE fecha = ? AND tanque = ?", (f_str, tk))
            if cur2.fetchone().__getitem__(0) == 0:
                cur2.execute("INSERT INTO colchon_tk (fecha, tanque, altura_colchon, stock_petroleo, nivel_colchon, corrida_pct, obs) VALUES (?, ?, ?, ?, ?, ?, ?)", (f_str, tk, alt, stk, niv, corr, obs))
                cont.__setitem__("colchon", cont.__getitem__("colchon") + 1)

    if "RAMALES" in wb.sheetnames:
        ws = wb.__getitem__("RAMALES")
        for r in range(2, ws.max_row + 1):
            f_raw, ram_raw = ws.cell(row=r, column=1).value, ws.cell(row=r, column=3).value
            if not f_raw or not ram_raw:
                continue
            f_str, h_str, ram = _fecha(f_raw), _hora(ws.cell(row=r, column=2).value), str(ram_raw).strip()
            s, a, e = _num(ws.cell(row=r, column=4).value), _num(ws.cell(row=r, column=5).value), _num(ws.cell(row=r, column=6).value)
            tot = round(s + a + e, 2)
            obs = str(ws.cell(row=r, column=8).value or "").strip()
            cur2.execute("SELECT COUNT(*) FROM ramales_calidad WHERE fecha = ? AND hora = ? AND ramal = ?", (f_str, h_str, ram))
            if cur2.fetchone().__getitem__(0) == 0:
                cur2.execute("INSERT INTO ramales_calidad (fecha, hora, ramal, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?, ?)", (f_str, h_str, ram, s, a, e, tot, obs))
                cont.__setitem__("ramales", cont.__getitem__("ramales") + 1)

    if "TK02" in wb.sheetnames:
        ws = wb.__getitem__("TK02")
        for r in range(2, ws.max_row + 1):
            f_raw, gr_raw = ws.cell(row=r, column=1).value, ws.cell(row=r, column=4).value
            if not f_raw or not gr_raw:
                continue
            f_str, h_str, gr = _fecha(f_raw), _hora(ws.cell(row=r, column=2).value), str(gr_raw).strip()
            temp = _num(ws.cell(row=r, column=3).value)
            s, a, e = _num(ws.cell(row=r, column=5).value), _num(ws.cell(row=r, column=6).value), _num(ws.cell(row=r, column=7).value)
            tot = round(s + a + e, 2)
            obs = str(ws.cell(row=r, column=9).value or "").strip()
            cur2.execute("SELECT COUNT(*) FROM tk02_grifos WHERE fecha = ? AND hora = ? AND grifo = ?", (f_str, h_str, gr))
            if cur2.fetchone().__getitem__(0) == 0:
                cur2.execute("INSERT INTO tk02_grifos (fecha, hora, temp_c, grifo, solidos, agua, emulsion, total, obs) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", (f_str, h_str, temp, gr, s, a, e, tot, obs))
                cont.__setitem__("tk02", cont.__getitem__("tk02") + 1)

    c2.commit()
    c2.close()
    return cont

