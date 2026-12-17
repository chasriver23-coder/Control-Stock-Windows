import os
import json
import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from excel_stats import generar_excel_formateado, dibujar_graficos, imprimir_informe_excel, compartir_stock_correo
from tab_movimientos import armar_pestana_movimientos
from tab_historial import armar_pestana_historial, cargar_hist
from tab_catalogos_config import armar_pestana_productos, cargar_catalogo_productos, armar_pestana_opciones

APP_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ControlStockProV2")
os.makedirs(APP_DIR, exist_ok=True)


class StockAppPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.app_dir = APP_DIR
        self.db_name = os.path.join(APP_DIR, "stock_pro_v2.db")
        self.cfg_file = os.path.join(APP_DIR, "config.json")
        self.cfg = self.cargar_config()

        ctk.set_appearance_mode(self.cfg.get("tema", "System"))
        ctk.set_default_color_theme("blue")

        self.title(self.cfg.get("titulo_app", "Control de Stock Pro - Multi-Origen"))
        self.geometry("1300x760")
        self.init_db()
        self.crear_interfaz()
        self.refrescar_todo()

    def cargar_config(self):
        if os.path.exists(self.cfg_file):
            try:
                with open(self.cfg_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {"titulo_app": "Control de Stock Pro - Multi-Origen", "empresa_header": "Gestion de Inventario", "stock_minimo": 5, "tema": "System"}

    def init_db(self):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute("""CREATE TABLE IF NOT EXISTS productos (
            nombre TEXT PRIMARY KEY, descripcion TEXT, categoria TEXT)""")
        cur.execute("""CREATE TABLE IF NOT EXISTS movimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL,
            producto TEXT NOT NULL, detalles TEXT, origen TEXT NOT NULL, destino TEXT,
            lugar TEXT, cantidad REAL NOT NULL, remito TEXT, transporta TEXT,
            contacto TEXT, observaciones TEXT)""")
        conn.commit()
        conn.close()

    def crear_interfaz(self):
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=10, pady=10)
        self.tab_stock = self.tabview.add("1. Stock por Origen")
        self.tab_mov = self.tabview.add("2. Entradas y Salidas")
        self.tab_hist = self.tabview.add("3. Historial y Filtros")
        self.tab_stats = self.tabview.add("4. Estadisticas y Graficos")
        self.tab_prod = self.tabview.add("5. Catalogo Productos")
        self.tab_cfg = self.tabview.add("6. Opciones Avanzadas")

        self.armar_tab_stock()
        armar_pestana_movimientos(self)
        armar_pestana_historial(self)
        self.armar_tab_estadisticas()
        armar_pestana_productos(self)
        armar_pestana_opciones(self)

    def obtener_unicos(self, tabla, col):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute(f"SELECT DISTINCT {col} FROM {tabla} WHERE {col} IS NOT NULL AND {col} != '' ORDER BY {col}")
        vals = [r[0] for r in cur.fetchall()]
        conn.close()
        return vals

    def refrescar_todo(self):
        prods = self.obtener_unicos("productos", "nombre")
        origenes = self.obtener_unicos("movimientos", "origen")
        destinos = self.obtener_unicos("movimientos", "destino")
        lugares = self.obtener_unicos("movimientos", "lugar")
        transp = self.obtener_unicos("movimientos", "transporta")

        self.combo_producto.configure(values=prods if prods else [""])
        self.combo_origen.configure(values=origenes if origenes else [""])
        self.combo_destino.configure(values=destinos if destinos else [""])
        self.combo_lugar.configure(values=lugares if lugares else [""])
        self.combo_transporta.configure(values=transp if transp else [""])

        self.filtro_stock_ori.configure(values=["Todos"] + origenes)
        self.filtro_hist_ori.configure(values=["Todos"] + origenes)
        self.filtro_hist_dest.configure(values=["Todos"] + destinos)
        self.filtro_hist_lug.configure(values=["Todos"] + lugares)

        self.cargar_stock_actual()
        cargar_hist(self)
        cargar_catalogo_productos(self)
        self.actualizar_estadisticas()

    def armar_tab_stock(self):
        top = ctk.CTkFrame(self.tab_stock)
        top.pack(fill="x", padx=10, pady=8)
        ctk.CTkLabel(top, text="Producto / Detalle:").pack(side="left", padx=5)
        self.entry_buscar_stock = ctk.CTkEntry(top, width=200, placeholder_text="Buscar...")
        self.entry_buscar_stock.pack(side="left", padx=5)
        self.entry_buscar_stock.bind("<KeyRelease>", lambda e: self.cargar_stock_actual())

        ctk.CTkLabel(top, text="Origen:").pack(side="left", padx=5)
        self.filtro_stock_ori = ctk.CTkComboBox(top, values=["Todos"], width=160, command=lambda _: self.cargar_stock_actual())
        self.filtro_stock_ori.pack(side="left", padx=5)

        ctk.CTkButton(top, text="Enviar por Correo", width=130, fg_color="#6C3483", hover_color="#512E5F", command=self.enviar_stock_mail).pack(side="right", padx=5)
        ctk.CTkButton(top, text="Imprimir", width=90, fg_color="#2B547E", command=self.imprimir_stock).pack(side="right", padx=5)
        ctk.CTkButton(top, text="Exportar Excel", width=115, fg_color="#1D6F42", hover_color="#145230", command=self.exportar_stock_excel).pack(side="right", padx=5)
        ctk.CTkButton(top, text="Actualizar", width=90, command=self.refrescar_todo).pack(side="right", padx=5)

        cols = ("origen", "producto", "detalles", "ingresos", "salidas", "stock_actual", "estado")
        self.tree_stock = ttk.Treeview(self.tab_stock, columns=cols, show="headings", height=22)
        headers = {"origen": "Origen", "producto": "Producto", "detalles": "Detalles", "ingresos": "Total Ingresos", "salidas": "Total Salidas", "stock_actual": "Stock Actual", "estado": "Estado"}
        for c, h in headers.items():
            self.tree_stock.heading(c, text=h)
            self.tree_stock.column(c, width=220 if c in ("producto", "detalles") else 130, anchor="w" if c in ("origen", "producto", "detalles") else "center")
        self.tree_stock.tag_configure("bajo", background="#ffcccc", foreground="#900000")
        self.tree_stock.pack(fill="both", expand=True, padx=10, pady=8)

    def cargar_stock_actual(self):
        for item in self.tree_stock.get_children():
            self.tree_stock.delete(item)
        busq = self.entry_buscar_stock.get().strip()
        ori = self.filtro_stock_ori.get()
        minimo = self.cfg.get("stock_minimo", 5)

        q = "SELECT origen, producto, MAX(COALESCE(detalles, '')), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) FROM movimientos WHERE 1=1"
        p = []
        if busq:
            q += " AND (producto LIKE ? OR detalles LIKE ?)"
            p.extend([f"%{busq}%", f"%{busq}%"])
        if ori and ori != "Todos":
            q += " AND origen = ?"
            p.append(ori)
        q += " GROUP BY origen, producto ORDER BY origen, producto"

        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute(q, p)
        for origen, prod, det, ing, sal, stock in cur.fetchall():
            est = "STOCK BAJO / SIN STOCK" if stock <= minimo else "DISPONIBLE"
            tag = ("bajo",) if stock <= minimo else ()
            self.tree_stock.insert("", "end", values=(origen, prod, det, f"{ing:g}", f"{sal:g}", f"{stock:g}", est), tags=tag)
        conn.close()

    def exportar_stock_excel(self):
        filas = [self.tree_stock.item(i)["values"] for i in self.tree_stock.get_children()]
        if not filas:
            messagebox.showwarning("Sin datos", "No hay stock para exportar.")
            return
        ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=f"Stock_Origen_{datetime.now().strftime('%Y%m%d')}.xlsx")
        if not ruta:
            return
        enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
        sub = f"{self.cfg.get('empresa_header', '')} | Filtro Origen: {self.filtro_stock_ori.get()}"
        generar_excel_formateado(ruta, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas)
        messagebox.showinfo("Exportado", f"Inventario guardado en:\n{ruta}")

    def imprimir_stock(self):
        filas = [self.tree_stock.item(i)["values"] for i in self.tree_stock.get_children()]
        enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
        sub = f"{self.cfg.get('empresa_header', '')} | Filtro Origen: {self.filtro_stock_ori.get()}"
        imprimir_informe_excel(self, "INVENTARIO ACTUAL POR ORIGEN", sub, enc, filas)

    def enviar_stock_mail(self):
        filas = [self.tree_stock.item(i)["values"] for i in self.tree_stock.get_children()]
        enc = ["Origen", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
        compartir_stock_correo(self, enc, filas)

    def armar_tab_estadisticas(self):
        kpi = ctk.CTkFrame(self.tab_stats)
        kpi.pack(fill="x", padx=10, pady=8)
        self.lbl_kpi_prod = ctk.CTkLabel(kpi, text="Productos: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_prod.pack(side="left", padx=20, pady=10)
        self.lbl_kpi_ori = ctk.CTkLabel(kpi, text="Origenes: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_ori.pack(side="left", padx=20, pady=10)
        self.lbl_kpi_ing = ctk.CTkLabel(kpi, text="Ingresos: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#2E8B57")
self.lbl_kpi_ing.pack(side="left", padx=20, pady=10)
self.lbl_kpi_sal = ctk.CTkLabel(kpi, text="Salidas: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#C0392B")
self.lbl_kpi_sal.pack(side="left", padx=20, pady=10)
ctk.CTkLabel(kpi, text="Tipo de Grafico:").pack(side="right", padx=(5, 15))
self.combo_grafico = ctk.CTkComboBox(kpi, values=["Columnas", "Lineas"], width=130, command=lambda _: self.actualizar_estadisticas())
self.combo_grafico.pack(side="right", padx=5)
self.chart_container = ctk.CTkFrame(self.tab_stats)
self.chart_container.pack(fill="both", expand=True, padx=10, pady=8)
def actualizar_estadisticas(self):
conn = sqlite3.connect(self.db_name)
cur = conn.cursor()
cur.execute("SELECT COUNT(DISTINCT producto), COUNT(DISTINCT origen) FROM movimientos")
cp, co = cur.fetchone()
cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) FROM movimientos")
ti, ts = cur.fetchone()
self.lbl_kpi_prod.configure(text=f"Productos: {cp}")
self.lbl_kpi_ori.configure(text=f"Origenes: {co}")
self.lbl_kpi_ing.configure(text=f"Total Ingresos: {ti:g}")
self.lbl_kpi_sal.configure(text=f"Total Salidas: {ts:g}")
cur.execute("SELECT origen, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) AS stock FROM movimientos GROUP BY origen ORDER BY stock DESC LIMIT 8")
d_ori = cur.fetchall()
cur.execute("SELECT producto, SUM(cantidad) AS total_sal FROM movimientos WHERE tipo='Salida' GROUP BY producto ORDER BY total_sal DESC LIMIT 6")
d_top = cur.fetchall()
cur.execute("SELECT fecha, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END) FROM movimientos GROUP BY fecha ORDER BY fecha ASC LIMIT 25")
d_linea = cur.fetchall()
conn.close()
dibujar_graficos(self.chart_container, self.combo_grafico.get(), d_ori, d_top, d_linea)
if name == "main":
app = StockAppPro()
app.mainloop()
