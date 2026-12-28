import calendar
import re
import sqlite3
from datetime import datetime
import customtkinter as ctk

_RE_DDMMAA = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{2}|\d{4})$")
_RE_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")

def a_ddmmaa(txt):
    s = str(txt or "").strip()
    m = _RE_ISO.match(s)
    if m:
        return f"{m.group(3)}/{m.group(2)}/{m.group(1).__getitem__(slice(2, 4))}"
    m2 = _RE_DDMMAA.match(s)
    if m2:
        anio = m2.group(3)
        anio2 = anio.__getitem__(slice(2, 4)) if len(anio) == 4 else anio
        return f"{int(m2.group(1)):02d}/{int(m2.group(2)):02d}/{anio2}"
    return s

def _a_iso_param(val):
    if not isinstance(val, str):
        return val
    s = val.strip()
    m = _RE_DDMMAA.match(s)
    if m:
        anio = int(m.group(3))
        if anio < 100:
            anio += 2000
        return f"{anio:04d}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    if len(s) == 8 and _RE_DDMMAA.match(s.__getitem__(slice(0, 8))):
        return _a_iso_param(s.__getitem__(slice(0, 8)))
    return val

def _convertir_params(params):
    if isinstance(params, tuple):
        return tuple(_a_iso_param(p) for p in params)
    if isinstance(params, list):
        return list(_a_iso_param(p) for p in params)
    return params

def instalar_parche_fechas_sqlite():
    if getattr(sqlite3, "_parche_ddmmaa", False):
        return
    orig_connect = sqlite3.connect

    class CursorDDMMAA(sqlite3.Cursor):
        def execute(self, sql, parameters=()):
            return super().execute(sql, _convertir_params(parameters))

        def executemany(self, sql, seq_of_parameters):
            return super().executemany(sql, list(_convertir_params(p) for p in seq_of_parameters))

    class ConnDDMMAA(sqlite3.Connection):
        def cursor(self, *args, **kwargs):
            return super().cursor(CursorDDMMAA)

    def connect_envuelto(*args, **kwargs):
        kwargs.setdefault("factory", ConnDDMMAA)
        return orig_connect(*args, **kwargs)

    sqlite3.connect = connect_envuelto
    sqlite3._parche_ddmmaa = True

def abrir_calendario(entry_widget):
    if getattr(entry_widget, "_cal_abierto", False):
        return
    entry_widget._cal_abierto = True
    actual = a_ddmmaa(entry_widget.get())
    try:
        dt_base = datetime.strptime(actual, "%d/%m/%y")
    except Exception:
        dt_base = datetime.now()

    estado = {"anio": dt_base.year, "mes": dt_base.month}
    win = ctk.CTkToplevel(entry_widget)
    win.title("Elegir Fecha")
    win.resizable(False, False)
    win.attributes("-topmost", True)
    x = entry_widget.winfo_rootx()
    y = entry_widget.winfo_rooty() + entry_widget.winfo_height() + 4
    win.geometry(f"276x248+{x}+{y}")

    def cerrar():
        entry_widget._cal_abierto = False
        if win.winfo_exists():
            win.destroy()

    win.protocol("WM_DELETE_WINDOW", cerrar)
    hdr = ctk.CTkFrame(win, fg_color="#1B365D", corner_radius=6)
    hdr.pack(fill="x", padx=6, pady=6)
    lbl_mes = ctk.CTkLabel(hdr, text="", text_color="white", font=("Segoe UI", 12, "bold"))
    grilla = ctk.CTkFrame(win, fg_color="transparent")
    grilla.pack(fill="both", expand=True, padx=6, pady=(0, 6))

    meses = list(("", "Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"))

    def elegir(dia):
        fecha_txt = f"{dia:02d}/{estado.get('mes'):02d}/{str(estado.get('anio')).__getitem__(slice(2, 4))}"
        entry_widget.delete(0, "end")
        entry_widget.insert(0, fecha_txt)
        entry_widget.event_generate("<KeyRelease>")
        cerrar()

    def mover(delta):
        m = estado.get("mes") + delta
        a = estado.get("anio")
        if m < 1:
            m, a = 12, a - 1
        elif m > 12:
            m, a = 1, a + 1
        estado.__setitem__("mes", m)
        estado.__setitem__("anio", a)
        pintar()

    def pintar():
        for w in grilla.winfo_children():
            w.destroy()
        lbl_mes.configure(text=f"{meses.__getitem__(estado.get('mes'))} {estado.get('anio')}")
        for ci, d_nom in enumerate(list(("Lu", "Ma", "Mi", "Ju", "Vi", "Sa", "Do"))):
            ctk.CTkLabel(grilla, text=d_nom, width=34, font=("Segoe UI", 10, "bold")).grid(row=0, column=ci, padx=1, pady=2)
        for ri, sem in enumerate(calendar.monthcalendar(estado.get("anio"), estado.get("mes")), start=1):
            for ci, dia in enumerate(sem):
                if dia > 0:
                    ctk.CTkButton(grilla, text=str(dia), width=34, height=26, corner_radius=5, border_width=1, command=lambda d=dia: elegir(d)).grid(row=ri, column=ci, padx=1, pady=1)

    ctk.CTkButton(hdr, text="<", width=30, height=24, command=lambda: mover(-1)).pack(side="left", padx=4, pady=4)
    lbl_mes.pack(side="left", expand=True)
    ctk.CTkButton(hdr, text=">", width=30, height=24, command=lambda: mover(1)).pack(side="right", padx=4, pady=4)
    pintar()

def _activar_coma_en_cm(entry_widget):
    def convertir(event=None):
        txt = entry_widget.get()
        if "." in txt:
            pos = entry_widget.index("insert")
            entry_widget.delete(0, "end")
            entry_widget.insert(0, txt.replace(".", ","))
            entry_widget.icursor(pos)
    entry_widget.bind("<KeyRelease>", convertir, add="+")

def instalar_asistentes_campos(app):
    revisados = set()

    def escanear():
        for nombre, widget in list(app.__dict__.items()):
            if not isinstance(widget, ctk.CTkEntry):
                continue
            wid = id(widget)
            if wid in revisados:
                continue
            revisados.add(wid)
            nom_l = nombre.lower()
            if "fecha" in nom_l or nom_l in ("f_desde", "f_hasta", "rep_desde", "rep_hasta", "con_desde", "con_hasta"):
                val = widget.get().strip()
                if val:
                    widget.delete(0, "end")
                    widget.insert(0, a_ddmmaa(val))
                widget.bind("<Button-1>", lambda e, w=widget: w.after(40, lambda: abrir_calendario(w)), add="+")
                widget.bind("<FocusIn>", lambda e, w=widget: w.after(40, lambda: abrir_calendario(w)), add="+")
            elif "cm" in nom_l:
                _activar_coma_en_cm(widget)

    app.after(250, escanear)
def parsear_fecha_hora(f_str, h_str="00:00"):
    f_iso = _a_iso_param(str(f_str or "").strip())
    h_txt = str(h_str or "00:00").strip().__getitem__(slice(0, 5))
    return datetime.strptime(f"{f_iso} {h_txt}", "%Y-%m-%d %H:%M")

