import os
import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
from excel_stats import generar_excel_formateado, dibujar_graficos
from tab_movimientos import armar_pestana_movimientos
from tab_historial import armar_pestana_historial, cargar_hist

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

APP_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ControlStockPro")
os.makedirs(APP_DIR, exist_ok=True)


class StockAppPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.db_name = os.path.join(APP_DIR, "stock_multideposito.db")
        self.title("Control de Stock Pro - Multi-Deposito")
        self.geometry("1260x740")
        self.init_db()
        self.crear_interfaz()
        self.refrescar_todo()

    def init_db(self):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute("""CREATE TABLE IF NOT EXISTS movimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL,
            producto TEXT NOT NULL, detalles TEXT, deposito TEXT NOT NULL, empresa TEXT,
            lugar TEXT, cantidad REAL NOT NULL, observaciones TEXT)""")
        conn.commit()
        conn.close()

    def crear_interfaz(self):
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=12, pady=12)
        self.tab_stock = self.tabview.add("1. Stock por Deposito")
        self.tab_mov = self.tabview.add("2. Registrar Movimiento")
        self.tab_hist = self.tabview.add("3. Historial y Filtros")
        self.tab_stats = self.tabview.add("4. Estadisticas y Graficos")
        self.armar_tab_stock()
        armar_pestana_movimientos(self)
        armar_pestana_historial(self)
        self.armar_tab_estadisticas()

    def refrescar_todo(self):
        deps = ["Todos"] + self.obtener_unicos("deposito")
        emps = ["Todas"] + self.obtener_unicos("empresa")
        lugs = ["Todos"] + self.obtener_unicos("lugar")
        self.filtro_stock_dep.configure(values=deps)
        self.filtro_hist_dep.configure(values=deps)
        self.filtro_hist_emp.configure(values=emps)
        self.filtro_hist_lug.configure(values=lugs)
        self.cargar_stock_actual()
        cargar_hist(self)
        self.actualizar_estadisticas()

    def obtener_unicos(self, col):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute(f"SELECT DISTINCT {col} FROM movimientos WHERE {col} IS NOT NULL AND {col} != '' ORDER BY {col}")
        vals = [r[0] for r in cur.fetchall()]
        conn.close()
        return vals

    def armar_tab_stock(self):
        top = ctk.CTkFrame(self.tab_stock)
        top.pack(fill="x", padx=10, pady=8)
        ctk.CTkLabel(top, text="Producto / Detalle:").pack(side="left", padx=6)
        self.entry_buscar_stock = ctk.CTkEntry(top, width=220, placeholder_text="Buscar...")
        self.entry_buscar_stock.pack(side="left", padx=5)
        self.entry_buscar_stock.bind("<KeyRelease>", lambda e: self.cargar_stock_actual())
        ctk.CTkLabel(top, text="Deposito:").pack(side="left", padx=6)
        self.filtro_stock_dep = ctk.CTkComboBox(top, values=["Todos"], width=170, command=lambda _: self.cargar_stock_actual())
        self.filtro_stock_dep.pack(side="left", padx=5)
        ctk.CTkButton(top, text="Exportar Stock a Excel", fg_color="#1D6F42", hover_color="#145230", command=self.exportar_stock_excel).pack(side="right", padx=8)
        ctk.CTkButton(top, text="Actualizar", width=100, command=self.refrescar_todo).pack(side="right", padx=5)

        cols = ("deposito", "producto", "detalles", "ingresos", "salidas", "stock_actual", "estado")
        self.tree_stock = ttk.Treeview(self.tab_stock, columns=cols, show="headings", height=22)
        headers = {"deposito": "Deposito", "producto": "Producto", "detalles": "Detalles", "ingresos": "Total Ingresos", "salidas": "Total Salidas", "stock_actual": "Stock Actual", "estado": "Estado"}
        for c, h in headers.items():
            self.tree_stock.heading(c, text=h)
            self.tree_stock.column(c, width=220 if c in ("producto", "detalles") else 130, anchor="w" if c in ("deposito", "producto", "detalles") else "center")
        self.tree_stock.tag_configure("bajo", background="#ffcccc", foreground="#900000")
        self.tree_stock.pack(fill="both", expand=True, padx=10, pady=8)

    def cargar_stock_actual(self):
        for item in self.tree_stock.get_children():
            self.tree_stock.delete(item)
        busq = self.entry_buscar_stock.get().strip()
        dep = self.filtro_stock_dep.get()
        q = "SELECT deposito, producto, MAX(COALESCE(detalles, '')), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) FROM movimientos WHERE 1=1"
        p = []
        if busq:
            q += " AND (producto LIKE ? OR detalles LIKE ?)"
            p.extend([f"%{busq}%", f"%{busq}%"])
        if dep and dep != "Todos":
            q += " AND deposito = ?"
            p.append(dep)
        q += " GROUP BY deposito, producto ORDER BY deposito, producto"
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute(q, p)
        for deposito, prod, det, ing, sal, stock in cur.fetchall():
            est = "SIN STOCK / BAJO" if stock <= 5 else "DISPONIBLE"
            tag = ("bajo",) if stock <= 5 else ()
            self.tree_stock.insert("", "end", values=(deposito, prod, det, f"{ing:g}", f"{sal:g}", f"{stock:g}", est), tags=tag)
        conn.close()

    def exportar_stock_excel(self):
        filas = [self.tree_stock.item(i)["values"] for i in self.tree_stock.get_children()]
        if not filas:
            messagebox.showwarning("Sin datos", "No hay stock para exportar.")
            return
        ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=f"Stock_Actual_{datetime.now().strftime('%Y%m%d')}.xlsx")
        if not ruta:
            return
        enc = ["Deposito", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
        generar_excel_formateado(ruta, "INVENTARIO VALORIZADO POR DEPOSITO", f"Filtro Deposito: {self.filtro_stock_dep.get()}", enc, filas)
        messagebox.showinfo("Exportado", f"Inventario guardado en:\n{ruta}")

    def armar_tab_estadisticas(self):
        kpi = ctk.CTkFrame(self.tab_stats)
        kpi.pack(fill="x", padx=10, pady=8)
        self.lbl_kpi_prod = ctk.CTkLabel(kpi, text="Productos distintos: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_prod.pack(side="left", padx=25, pady=12)
        self.lbl_kpi_dep = ctk.CTkLabel(kpi, text="Depositos activos: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_dep.pack(side="left", padx=25, pady=12)
        self.lbl_kpi_ing = ctk.CTkLabel(kpi, text="Total Ingresos: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#2E8B57")
        self.lbl_kpi_ing.pack(side="left", padx=25, pady=12)
        self.lbl_kpi_sal = ctk.CTkLabel(kpi, text="Total Salidas: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#C0392B")
        self.lbl_kpi_sal.pack(side="left", padx=25, pady=12)
        self.chart_container = ctk.CTkFrame(self.tab_stats)
        self.chart_container.pack(fill="both", expand=True, padx=10, pady=8)

    def actualizar_estadisticas(self):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute("SELECT COUNT(DISTINCT producto), COUNT(DISTINCT deposito) FROM movimientos")
        cp, cd = cur.fetchone()
        cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) FROM movimientos")
        ti, ts = cur.fetchone()
        self.lbl_kpi_prod.configure(text=f"Productos distintos: {cp}")
        self.lbl_kpi_dep.configure(text=f"Depositos activos: {cd}")
        self.lbl_kpi_ing.configure(text=f"Total Ingresos: {ti:g}")
        self.lbl_kpi_sal.configure(text=f"Total Salidas: {ts:g}")
        cur.execute("SELECT deposito, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) AS stock FROM movimientos GROUP BY deposito ORDER BY stock DESC LIMIT 8")
        d_dep = cur.fetchall()
        cur.execute("SELECT producto, SUM(cantidad) AS total_sal FROM movimientos WHERE tipo='Salida' GROUP BY producto ORDER BY total_sal DESC LIMIT 6")
        d_top = cur.fetchall()
        conn.close()
        dibujar_graficos(self.chart_container, d_dep, d_top)


if __name__ == "__main__":
    app = StockAppPro()
    app.mainloop()
