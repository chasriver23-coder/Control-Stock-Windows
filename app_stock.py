import os
import sqlite3
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

APP_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ControlStockPro")
os.makedirs(APP_DIR, exist_ok=True)
DB_NAME = os.path.join(APP_DIR, "stock_multideposito.db")


class StockAppPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Control de Stock Pro - Multi-Depósito")
        self.geometry("1260x740")

        self.init_db()
        self.crear_interfaz()
        self.refrescar_todo()

    def init_db(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS movimientos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL,
                tipo TEXT NOT NULL,
                producto TEXT NOT NULL,
                detalles TEXT,
                deposito TEXT NOT NULL,
                empresa TEXT,
                lugar TEXT,
                cantidad REAL NOT NULL,
                observaciones TEXT
            )
        """)
        conn.commit()
        conn.close()

    def crear_interfaz(self):
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=12, pady=12)

        self.tab_stock = self.tabview.add("1. Stock por Depósito")
        self.tab_mov = self.tabview.add("2. Registrar Movimiento")
        self.tab_hist = self.tabview.add("3. Historial y Filtros")
        self.tab_stats = self.tabview.add("4. Estadísticas y Gráficos")

        self.armar_tab_stock()
        self.armar_tab_movimientos()
        self.armar_tab_historial()
        self.armar_tab_estadisticas()

    def refrescar_todo(self):
        self.actualizar_combos_filtro()
        self.cargar_stock_actual()
        self.cargar_historial()
        self.actualizar_estadisticas()

    def obtener_valores_unicos(self, columna):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(f"SELECT DISTINCT {columna} FROM movimientos WHERE {columna} IS NOT NULL AND {columna} != '' ORDER BY {columna}")
        vals = [r[0] for r in cur.fetchall()]
        conn.close()
        return vals

    def actualizar_combos_filtro(self):
        depositos = ["Todos"] + self.obtener_valores_unicos("deposito")
        empresas = ["Todas"] + self.obtener_valores_unicos("empresa")
        lugares = ["Todos"] + self.obtener_valores_unicos("lugar")

        self.filtro_stock_dep.configure(values=depositos)
        self.filtro_hist_dep.configure(values=depositos)
        self.filtro_hist_emp.configure(values=empresas)
        self.filtro_hist_lug.configure(values=lugares)

    # ---------------- PESTAÑA 1: STOCK POR DEPÓSITO ----------------
    def armar_tab_stock(self):
        top = ctk.CTkFrame(self.tab_stock)
        top.pack(fill="x", padx=10, pady=8)

        ctk.CTkLabel(top, text="Producto / Detalle:").pack(side="left", padx=6)
        self.entry_buscar_stock = ctk.CTkEntry(top, width=220, placeholder_text="Buscar...")
        self.entry_buscar_stock.pack(side="left", padx=5)
        self.entry_buscar_stock.bind("<KeyRelease>", lambda e: self.cargar_stock_actual())

        ctk.CTkLabel(top, text="Depósito:").pack(side="left", padx=6)
        self.filtro_stock_dep = ctk.CTkComboBox(top, values=["Todos"], width=170, command=lambda _: self.cargar_stock_actual())
        self.filtro_stock_dep.pack(side="left", padx=5)

        ctk.CTkButton(top, text="Exportar Stock a Excel", fg_color="#1D6F42", hover_color="#145230",
                      command=self.exportar_stock_excel).pack(side="right", padx=8)
        ctk.CTkButton(top, text="Actualizar", width=100, command=self.refrescar_todo).pack(side="right", padx=5)

        cols = ("deposito", "producto", "detalles", "ingresos", "salidas", "stock_actual", "estado")
        self.tree_stock = ttk.Treeview(self.tab_stock, columns=cols, show="headings", height=22)
        headers = {
            "deposito": "Depósito",
            "producto": "Producto",
            "detalles": "Detalles",
            "ingresos": "Total Ingresos",
            "salidas": "Total Salidas",
            "stock_actual": "Stock Actual",
            "estado": "Estado"
        }
        for c, h in headers.items():
            self.tree_stock.heading(c, text=h)
            self.tree_stock.column(c, width=220 if c in ("producto", "detalles") else 130,
                                   anchor="w" if c in ("deposito", "producto", "detalles") else "center")

        self.tree_stock.tag_configure("bajo", background="#ffcccc", foreground="#900000")
        self.tree_stock.pack(fill="both", expand=True, padx=10, pady=8)

    def cargar_stock_actual(self):
        for item in self.tree_stock.get_children():
            self.tree_stock.delete(item)

        busqueda = self.entry_buscar_stock.get().strip()
        dep = self.filtro_stock_dep.get()

        query = """
            SELECT
                deposito,
                producto,
                MAX(COALESCE(detalles, '')) AS detalles,
                SUM(CASE WHEN tipo = 'Ingreso' THEN cantidad ELSE 0 END) AS ingresos,
                SUM(CASE WHEN tipo = 'Salida' THEN cantidad ELSE 0 END) AS salidas,
                SUM(CASE WHEN tipo = 'Ingreso' THEN cantidad ELSE -cantidad END) AS stock
            FROM movimientos
            WHERE 1=1
        """
        params = []
        if busqueda:
            query += " AND (producto LIKE ? OR detalles LIKE ?)"
            params.extend([f"%{busqueda}%", f"%{busqueda}%"])
        if dep and dep != "Todos":
            query += " AND deposito = ?"
            params.append(dep)

        query += " GROUP BY deposito, producto ORDER BY deposito, producto"

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(query, params)
        for row in cur.fetchall():
            deposito, prod, det, ing, sal, stock = row
            estado = "SIN STOCK / BAJO" if stock <= 5 else "DISPONIBLE"
            tag = ("bajo",) if stock <= 5 else ()
            self.tree_stock.insert("", "end", values=(deposito, prod, det, f"{ing:g}", f"{sal:g}", f"{stock:g}", estado), tags=tag)
        conn.close()
    # ---------------- PESTAÑA 2: REGISTRAR MOVIMIENTO ----------------
    def armar_tab_movimientos(self):
        card = ctk.CTkFrame(self.tab_mov)
        card.pack(padx=20, pady=15, fill="x")

        ctk.CTkLabel(card, text="Carga de Ingresos y Salidas Multi-Depósito", font=ctk.CTkFont(size=16, weight="bold")).grid(
            row=0, column=0, columnspan=4, pady=(12, 15), padx=15, sticky="w"
        )

        # Fila 1
        ctk.CTkLabel(card, text="Tipo de Movimiento:").grid(row=1, column=0, padx=12, pady=6, sticky="w")
        self.combo_tipo = ctk.CTkComboBox(card, values=["Ingreso", "Salida"], width=220)
        self.combo_tipo.grid(row=1, column=1, padx=12, pady=6, sticky="w")

        ctk.CTkLabel(card, text="Fecha (AAAA-MM-DD):").grid(row=1, column=2, padx=12, pady=6, sticky="w")
        self.entry_fecha = ctk.CTkEntry(card, width=220)
        self.entry_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.entry_fecha.grid(row=1, column=3, padx=12, pady=6, sticky="w")

        # Fila 2
        ctk.CTkLabel(card, text="Producto *:").grid(row=2, column=0, padx=12, pady=6, sticky="w")
        self.entry_producto = ctk.CTkEntry(card, width=220, placeholder_text="Nombre o código del producto")
        self.entry_producto.grid(row=2, column=1, padx=12, pady=6, sticky="w")

        ctk.CTkLabel(card, text="Detalles:").grid(row=2, column=2, padx=12, pady=6, sticky="w")
        self.entry_detalles = ctk.CTkEntry(card, width=220, placeholder_text="Marca, medida, modelo, serie...")
        self.entry_detalles.grid(row=2, column=3, padx=12, pady=6, sticky="w")

        # Fila 3
        ctk.CTkLabel(card, text="Depósito *:").grid(row=3, column=0, padx=12, pady=6, sticky="w")
        self.entry_deposito = ctk.CTkEntry(card, width=220, placeholder_text="Ej. Depósito Central / Base")
        self.entry_deposito.grid(row=3, column=1, padx=12, pady=6, sticky="w")

        ctk.CTkLabel(card, text="Cantidad *:").grid(row=3, column=2, padx=12, pady=6, sticky="w")
        self.entry_cantidad = ctk.CTkEntry(card, width=220, placeholder_text="Ej. 10")
        self.entry_cantidad.grid(row=3, column=3, padx=12, pady=6, sticky="w")

        # Fila 4
        ctk.CTkLabel(card, text="Empresa:").grid(row=4, column=0, padx=12, pady=6, sticky="w")
        self.entry_empresa = ctk.CTkEntry(card, width=220, placeholder_text="Proveedor o cliente")
        self.entry_empresa.grid(row=4, column=1, padx=12, pady=6, sticky="w")

        ctk.CTkLabel(card, text="Lugar:").grid(row=4, column=2, padx=12, pady=6, sticky="w")
        self.entry_lugar = ctk.CTkEntry(card, width=220, placeholder_text="Yacimiento, obra, sector...")
        self.entry_lugar.grid(row=4, column=3, padx=12, pady=6, sticky="w")

        # Fila 5
        ctk.CTkLabel(card, text="Observaciones:").grid(row=5, column=0, padx=12, pady=6, sticky="w")
        self.entry_obs = ctk.CTkEntry(card, width=590, placeholder_text="N° remito, factura, notas adicionales...")
        self.entry_obs.grid(row=5, column=1, columnspan=3, padx=12, pady=6, sticky="w")

        ctk.CTkButton(card, text="Guardar Movimiento", height=38, width=240, command=self.guardar_movimiento).grid(
            row=6, column=0, columnspan=4, pady=18
        )

    def guardar_movimiento(self):
        tipo = self.combo_tipo.get()
        fecha = self.entry_fecha.get().strip()
        producto = self.entry_producto.get().strip()
        detalles = self.entry_detalles.get().strip()
        deposito = self.entry_deposito.get().strip()
        empresa = self.entry_empresa.get().strip()
        lugar = self.entry_lugar.get().strip()
        obs = self.entry_obs.get().strip()
        cant_txt = self.entry_cantidad.get().strip().replace(",", ".")

        if not fecha or not producto or not deposito:
            messagebox.showerror("Faltan datos", "Fecha, Producto y Depósito son obligatorios.")
            return
        try:
            cantidad = float(cant_txt)
            if cantidad <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Cantidad inválida", "Ingresá un número mayor a 0 en Cantidad.")
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        if tipo == "Salida":
            cur.execute("""
                SELECT COALESCE(SUM(CASE WHEN tipo = 'Ingreso' THEN cantidad ELSE -cantidad END), 0)
                FROM movimientos WHERE deposito = ? AND producto = ?
            """, (deposito, producto))
            disponible = cur.fetchone()[0]
            if disponible < cantidad:
                conn.close()
                messagebox.showwarning("Stock insuficiente", f"En '{deposito}' solo hay {disponible:g} unidades de '{producto}'.")
                return

        cur.execute("""
            INSERT INTO movimientos (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, obs))
        conn.commit()
        conn.close()

        for campo in (self.entry_producto, self.entry_detalles, self.entry_cantidad, self.entry_obs):
            campo.delete(0, "end")

        self.refrescar_todo()
        messagebox.showinfo("Registrado", f"{tipo} guardado correctamente en {deposito}.")

    # ---------------- PESTAÑA 3: HISTORIAL, FILTROS Y EXCEL ----------------
    def armar_tab_historial(self):
        f_frame = ctk.CTkFrame(self.tab_hist)
        f_frame.pack(fill="x", padx=10, pady=6)

        # Fila 1 de filtros
        ctk.CTkLabel(f_frame, text="Desde:").grid(row=0, column=0, padx=5, pady=5)
        self.f_desde = ctk.CTkEntry(f_frame, width=105, placeholder_text="2026-01-01")
        self.f_desde.grid(row=0, column=1, padx=5, pady=5)

        ctk.CTkLabel(f_frame, text="Hasta:").grid(row=0, column=2, padx=5, pady=5)
        self.f_hasta = ctk.CTkEntry(f_frame, width=105, placeholder_text="2026-12-31")
        self.f_hasta.grid(row=0, column=3, padx=5, pady=5)

        ctk.CTkLabel(f_frame, text="Tipo:").grid(row=0, column=4, padx=5, pady=5)
        self.f_tipo = ctk.CTkComboBox(f_frame, values=["Todos", "Ingreso", "Salida"], width=110)
        self.f_tipo.grid(row=0, column=5, padx=5, pady=5)

        ctk.CTkLabel(f_frame, text="Depósito:").grid(row=0, column=6, padx=5, pady=5)
        self.filtro_hist_dep = ctk.CTkComboBox(f_frame, values=["Todos"], width=140)
        self.filtro_hist_dep.grid(row=0, column=7, padx=5, pady=5)

        ctk.CTkLabel(f_frame, text="Empresa:").grid(row=0, column=8, padx=5, pady=5)
        self.filtro_hist_emp = ctk.CTkComboBox(f_frame, values=["Todas"], width=140)
        self.filtro_hist_emp.grid(row=0, column=9, padx=5, pady=5)

        # Fila 2 de filtros y botones Excel
        ctk.CTkLabel(f_frame, text="Lugar:").grid(row=1, column=0, padx=5, pady=5)
        self.filtro_hist_lug = ctk.CTkComboBox(f_frame, values=["Todos"], width=140)
        self.filtro_hist_lug.grid(row=1, column=1, columnspan=2, padx=5, pady=5, sticky="w")

        ctk.CTkLabel(f_frame, text="Texto:").grid(row=1, column=3, padx=5, pady=5)
        self.f_texto = ctk.CTkEntry(f_frame, width=180, placeholder_text="Producto, detalle u obs...")
        self.f_texto.grid(row=1, column=4, columnspan=2, padx=5, pady=5, sticky="w")

        ctk.CTkButton(f_frame, text="Filtrar", width=90, command=self.cargar_historial).grid(row=1, column=6, padx=5, pady=5)
        ctk.CTkButton(f_frame, text="Limpiar", width=80, fg_color="gray40", command=self.limpiar_filtros_hist).grid(row=1, column=7, padx=5, pady=5)
        ctk.CTkButton(f_frame, text="Exportar Excel", width=125, fg_color="#1D6F42", hover_color="#145230",
                      command=self.exportar_historial_excel).grid(row=1, column=8, padx=5, pady=5)
        ctk.CTkButton(f_frame, text="Importar Excel", width=125, fg_color="#B45F06", hover_color="#8A4804",
                      command=self.importar_desde_excel).grid(row=1, column=9, padx=5, pady=5)

        cols = ("id", "fecha", "tipo", "producto", "detalles", "deposito", "empresa", "lugar", "cantidad", "observaciones")
        self.tree_hist = ttk.Treeview(self.tab_hist, columns=cols, show="headings", height=20)
        anchos = {"id": 45, "fecha": 95, "tipo": 75, "producto": 150, "detalles": 150, "deposito": 120,
                  "empresa": 120, "lugar": 110, "cantidad": 80, "observaciones": 180}
        for c in cols:
            self.tree_hist.heading(c, text=c.capitalize())
            self.tree_hist.column(c, width=anchos[c], anchor="center" if c in ("id", "fecha", "tipo", "cantidad") else "w")
        self.tree_hist.pack(fill="both", expand=True, padx=10, pady=8)

    def limpiar_filtros_hist(self):
        self.f_desde.delete(0, "end")
        self.f_hasta.delete(0, "end")
        self.f_texto.delete(0, "end")
        self.f_tipo.set("Todos")
        self.filtro_hist_dep.set("Todos")
        self.filtro_hist_emp.set("Todas")
        self.filtro_hist_lug.set("Todos")
        self.cargar_historial()

    def obtener_registros_filtrados(self):
        query = "SELECT id, fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones FROM movimientos WHERE 1=1"
        params = []

        if self.f_desde.get().strip():
            query += " AND fecha >= ?"
            params.append(self.f_desde.get().strip())
        if self.f_hasta.get().strip():
            query += " AND fecha <= ?"
            params.append(self.f_hasta.get().strip())
        if self.f_tipo.get() != "Todos":
            query += " AND tipo = ?"
            params.append(self.f_tipo.get())
        if self.filtro_hist_dep.get() != "Todos":
            query += " AND deposito = ?"
            params.append(self.filtro_hist_dep.get())
        if self.filtro_hist_emp.get() != "Todas":
            query += " AND empresa = ?"
params.append(self.filtro_hist_emp.get())
if self.filtro_hist_lug.get() != "Todos":
query += " AND lugar = ?"
params.append(self.filtro_hist_lug.get())
if self.f_texto.get().strip():
txt = f"%{self.f_texto.get().strip()}%"
query += " AND (producto LIKE ? OR detalles LIKE ? OR observaciones LIKE ?)"
params.extend([txt, txt, txt])
query += " ORDER BY fecha DESC, id DESC"
conn = sqlite3.connect(DB_NAME)
cur = conn.cursor()
cur.execute(query, params)
rows = cur.fetchall()
conn.close()
return rows
def cargar_historial(self):
for item in self.tree_hist.get_children():
self.tree_hist.delete(item)
for r in self.obtener_registros_filtrados():
vals = list(r)
vals[8] = f"{vals[8]:g}"
self.tree_hist.insert("", "end", values=vals)
### Parte 3 (Exportación/Importación Excel con Formato + Pestaña Estadísticas y Gráficos)
```python
    # ---------------- EXPORTAR / IMPORTAR EXCEL CON FORMATO ----------------
    def generar_excel_formateado(self, ruta_archivo, titulo_principal, subtitulo_filtro, encabezados, filas):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Informe Stock"

        # Logotipo opcional si existe 'logo.png' junto al ejecutable
        logo_path = os.path.join(os.getcwd(), "logo.png")
        if os.path.exists(logo_path):
            try:
                img = XLImage(logo_path)
                img.width = 110
                img.height = 55
                ws.add_image(img, "A1")
            except Exception:
                pass

        ultima_col = openpyxl.utils.get_column_letter(len(encabezados))

        # Título Principal
        ws.merge_cells(f"B1:{ultima_col}1")
        ws["B1"] = titulo_principal
        ws["B1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
        ws["B1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 32

        # Fecha de emisión y filtros aplicados
        ws.merge_cells(f"B2:{ultima_col}2")
        ws["B2"] = f"Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  {subtitulo_filtro}"
        ws["B2"].font = Font(name="Calibri", size=10, italic=True, color="1F4E78")
        ws["B2"].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 22

        # Encabezados de tabla (Fila 4)
        header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        borde_fino = Border(
            left=Side(style="thin", color="BFBFBF"),
            right=Side(style="thin", color="BFBFBF"),
            top=Side(style="thin", color="BFBFBF"),
            bottom=Side(style="thin", color="BFBFBF")
        )

        for col_idx, text in enumerate(encabezados, start=1):
            cell = ws.cell(row=4, column=col_idx, value=text)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = borde_fino
        ws.row_dimensions[4].height = 24

        # Datos con filas cebradas
        fill_par = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
        for row_idx, fila in enumerate(filas, start=5):
            for col_idx, val in enumerate(fila, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.border = borde_fino
                if row_idx % 2 == 0:
                    cell.fill = fill_par

        # Ajuste automático de ancho de columnas
        for col_idx in range(1, len(encabezados) + 1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            max_len = max((len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(4, len(filas) + 5)), default=12)
            ws.column_dimensions[col_letter].width = min(max_len + 5, 42)

        wb.save(ruta_archivo)

    def exportar_historial_excel(self):
        filas = self.obtener_registros_filtrados()
        if not filas:
            messagebox.showwarning("Sin datos", "No hay movimientos para exportar con los filtros actuales.")
            return

        ruta = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Archivo Excel", "*.xlsx")],
            initialfile=f"Movimientos_Stock_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )
        if not ruta:
            return

        encabezados = ["ID", "Fecha", "Tipo", "Producto", "Detalles", "Depósito", "Empresa", "Lugar", "Cantidad", "Observaciones"]
        subtitulo = f"Depósito: {self.filtro_hist_dep.get()} | Empresa: {self.filtro_hist_emp.get()} | Lugar: {self.filtro_hist_lug.get()}"
        self.generar_excel_formateado(ruta, "INFORME DE MOVIMIENTOS DE STOCK", subtitulo, encabezados, filas)
        messagebox.showinfo("Exportado", f"Informe guardado con éxito en:\n{ruta}")

    def exportar_stock_excel(self):
        filas = [self.tree_stock.item(i)["values"] for i in self.tree_stock.get_children()]
        if not filas:
            messagebox.showwarning("Sin datos", "No hay datos de stock para exportar.")
            return

        ruta = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Archivo Excel", "*.xlsx")],
            initialfile=f"Stock_Actual_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )
        if not ruta:
            return

        encabezados = ["Depósito", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"]
        subtitulo = f"Filtro Depósito: {self.filtro_stock_dep.get()}"
        self.generar_excel_formateado(ruta, "INVENTARIO VALORIZADO POR DEPÓSITO", subtitulo, encabezados, filas)
        messagebox.showinfo("Exportado", f"Inventario guardado con éxito en:\n{ruta}")

    def importar_desde_excel(self):
        ruta = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx")])
        if not ruta:
            return

        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            ws = wb.active

            # Buscar automáticamente la fila de encabezados (donde diga 'Fecha' y 'Producto')
            fila_inicio = None
            mapa_cols = {}
            for r in range(1, 15):
                valores = [str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
                if "fecha" in valores and "producto" in valores:
                    fila_inicio = r + 1
                    for idx, nombre in enumerate(valores, start=1):
                        mapa_cols[nombre] = idx
                    break

            if not fila_inicio:
                messagebox.showerror("Formato no reconocido", "El Excel debe tener columnas llamadas al menos: Fecha, Tipo, Producto, Depósito y Cantidad.")
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            importados = 0

            for r in range(fila_inicio, ws.max_row + 1):
                prod = ws.cell(row=r, column=mapa_cols.get("producto", 0)).value
                cant = ws.cell(row=r, column=mapa_cols.get("cantidad", 0)).value
                if not prod or cant is None:
                    continue

                fecha_raw = ws.cell(row=r, column=mapa_cols.get("fecha", 0)).value
                fecha = fecha_raw.strftime("%Y-%m-%d") if isinstance(fecha_raw, datetime) else str(fecha_raw or datetime.now().strftime("%Y-%m-%d"))[:10]
                tipo = str(ws.cell(row=r, column=mapa_cols.get("tipo", 0)).value or "Ingreso").strip().capitalize()
                if tipo not in ("Ingreso", "Salida"):
                    tipo = "Ingreso"
                detalles = str(ws.cell(row=r, column=mapa_cols.get("detalles", 0)).value or "")
                deposito = str(ws.cell(row=r, column=mapa_cols.get("depósito", mapa_cols.get("deposito", 0))).value or "General").strip()
                empresa = str(ws.cell(row=r, column=mapa_cols.get("empresa", 0)).value or "")
                lugar = str(ws.cell(row=r, column=mapa_cols.get("lugar", 0)).value or "")
                obs = str(ws.cell(row=r, column=mapa_cols.get("observaciones", 0)).value or "")

                cur.execute("""
                    INSERT INTO movimientos (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (fecha, tipo, str(prod).strip(), detalles, deposito, empresa, lugar, float(cant), obs))
                importados += 1

            conn.commit()
            conn.close()
            self.refrescar_todo()
            messagebox.showinfo("Importación completa", f"Se importaron {importados} movimientos desde el Excel.")
        except Exception as e:
            messagebox.showerror("Error al importar", f"No se pudo leer el archivo:\n{e}")

    # ---------------- PESTAÑA 4: ESTADÍSTICAS Y GRÁFICOS ----------------
    def armar_tab_estadisticas(self):
        kpi_frame = ctk.CTkFrame(self.tab_stats)
        kpi_frame.pack(fill="x", padx=10, pady=8)

        self.lbl_kpi_prod = ctk.CTkLabel(kpi_frame, text="Productos distintos: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_prod.pack(side="left", padx=25, pady=12)

        self.lbl_kpi_dep = ctk.CTkLabel(kpi_frame, text="Depósitos activos: 0", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_kpi_dep.pack(side="left", padx=25, pady=12)

        self.lbl_kpi_ing = ctk.CTkLabel(kpi_frame, text="Total Ingresos: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#2E8B57")
        self.lbl_kpi_ing.pack(side="left", padx=25, pady=12)

        self.lbl_kpi_sal = ctk.CTkLabel(kpi_frame, text="Total Salidas: 0", font=ctk.CTkFont(size=14, weight="bold"), text_color="#C0392B")
        self.lbl_kpi_sal.pack(side="left", padx=25, pady=12)

        self.chart_container = ctk.CTkFrame(self.tab_stats)
        self.chart_container.pack(fill="both", expand=True, padx=10, pady=8)

    def actualizar_estadisticas(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        cur.execute("SELECT COUNT(DISTINCT producto), COUNT(DISTINCT deposito) FROM movimientos")
        cant_prod, cant_dep = cur.fetchone()

        cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) FROM movimientos")
        tot_ing, tot_sal = cur.fetchone()
        self.lbl_kpi_prod.configure(text=f"Productos distintos: {cant_prod}")
self.lbl_kpi_dep.configure(text=f"Depósitos activos: {cant_dep}")
self.lbl_kpi_ing.configure(text=f"Total Ingresos: {tot_ing:g}")
self.lbl_kpi_sal.configure(text=f"Total Salidas: {tot_sal:g}")
# Datos para Gráfico 1: Stock actual por depósito
cur.execute("""
SELECT deposito, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) AS stock
FROM movimientos GROUP BY deposito ORDER BY stock DESC LIMIT 8
""")
datos_dep = cur.fetchall()
# Datos para Gráfico 2: Top 6 productos con más salidas
cur.execute("""
SELECT producto, SUM(cantidad) AS total_sal
FROM movimientos WHERE tipo='Salida' GROUP BY producto ORDER BY total_sal DESC LIMIT 6
""")
datos_top = cur.fetchall()
conn.close()
for widget in self.chart_container.winfo_children():
widget.destroy()
fig = Figure(figsize=(11, 4.5), dpi=100)
ax1 = fig.add_subplot(121)
ax2 = fig.add_subplot(122)
if datos_dep:
ax1.bar([d[0] for d in datos_dep], [max(d[1], 0) for d in datos_dep], color="#2F5597")
ax1.set_title("Stock Actual por Depósito")
ax1.tick_params(axis="x", rotation=25)
else:
ax1.set_title("Sin datos de depósitos aún")
if datos_top:
ax2.barh([d[0] for d in datos_top][::-1], [d[1] for d in datos_top][::-1], color="#D96B27")
ax2.set_title("Top Productos con Mayor Salida")
else:
ax2.set_title("Sin salidas registradas aún")
fig.tight_layout()
canvas = FigureCanvasTkAgg(fig, master=self.chart_container)
canvas.draw()
canvas.get_tk_widget().pack(fill="both", expand=True)
if name == "main":
app = StockAppPro()
app.mainloop()
# Paso 3: Compilar y descargar tu nueva versión
1. Hacé **Confirmar cambios** (*Commit*) en ambos archivos (`build_windows.yml` y `app_stock.py`).
2. Entrá a la pestaña **Acciones** (*Actions*), esperá el tilde verde y descargá **`ControlStockPro-Windows.zip`** desde **Artifacts**.
3. Extraelo en una carpeta (por ejemplo `C:\ControlStockPro\`). Si querés que tus informes de Excel salgan con el logo de tu empresa, simplemente copiá un archivo **`logo.png`** dentro de esa misma carpeta `C:\ControlStockPro\`.

<FollowUp>
Cuando lo pruebes en Windows, avisame si querés agregarle:

* **Edición o eliminación** de movimientos cargados por error (con doble clic en la tabla)
* **Transferencias directas entre depósitos** en un solo paso (descuenta de un depósito y suma en otro)
</FollowUp>
