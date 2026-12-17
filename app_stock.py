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
            messagebox.showerror("Faltan datos", "Fecha, Producto y Deposito son obligatorios.")
            return
        try:
            cantidad = float(cant_txt)
            if cantidad <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Cantidad invalida", "Ingresa un numero mayor a 0.")
            return
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        if tipo == "Salida":
            cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END), 0) FROM movimientos WHERE deposito = ? AND producto = ?", (deposito, producto))
            disp = cur.fetchone().__getitem__(0)
            if disp < cantidad:
                conn.close()
                messagebox.showwarning("Stock insuficiente", f"En '{deposito}' solo hay {disp:g} unidades.")
                return
        cur.execute("INSERT INTO movimientos (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", (fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, obs))
        conn.commit()
        conn.close()
        for c in (self.entry_producto, self.entry_detalles, self.entry_cantidad, self.entry_obs):
            c.delete(0, "end")
        self.refrescar_todo()
        messagebox.showinfo("Registrado", f"{tipo} guardado correctamente en {deposito}.")

    def armar_tab_historial(self):
        f = ctk.CTkFrame(self.tab_hist)
        f.pack(fill="x", padx=10, pady=6)
        ctk.CTkLabel(f, text="Desde:").grid(row=0, column=0, padx=5, pady=5)
        self.f_desde = ctk.CTkEntry(f, width=105, placeholder_text="2026-01-01")
        self.f_desde.grid(row=0, column=1, padx=5, pady=5)
        ctk.CTkLabel(f, text="Hasta:").grid(row=0, column=2, padx=5, pady=5)
        self.f_hasta = ctk.CTkEntry(f, width=105, placeholder_text="2026-12-31")
        self.f_hasta.grid(row=0, column=3, padx=5, pady=5)
        ctk.CTkLabel(f, text="Tipo:").grid(row=0, column=4, padx=5, pady=5)
        self.f_tipo = ctk.CTkComboBox(f, values=list(("Todos", "Ingreso", "Salida")), width=110)
        self.f_tipo.grid(row=0, column=5, padx=5, pady=5)
        ctk.CTkLabel(f, text="Deposito:").grid(row=0, column=6, padx=5, pady=5)
        self.filtro_hist_dep = ctk.CTkComboBox(f, values=list(("Todos",)), width=140)
        self.filtro_hist_dep.grid(row=0, column=7, padx=5, pady=5)
        ctk.CTkLabel(f, text="Empresa:").grid(row=0, column=8, padx=5, pady=5)
        self.filtro_hist_emp = ctk.CTkComboBox(f, values=list(("Todas",)), width=140)
        self.filtro_hist_emp.grid(row=0, column=9, padx=5, pady=5)
        ctk.CTkLabel(f, text="Lugar:").grid(row=1, column=0, padx=5, pady=5)
        self.filtro_hist_lug = ctk.CTkComboBox(f, values=list(("Todos",)), width=140)
        self.filtro_hist_lug.grid(row=1, column=1, columnspan=2, padx=5, pady=5, sticky="w")
        ctk.CTkLabel(f, text="Texto:").grid(row=1, column=3, padx=5, pady=5)
        self.f_texto = ctk.CTkEntry(f, width=180, placeholder_text="Producto, detalle u obs...")
        self.f_texto.grid(row=1, column=4, columnspan=2, padx=5, pady=5, sticky="w")
        ctk.CTkButton(f, text="Filtrar", width=90, command=self.cargar_historial).grid(row=1, column=6, padx=5, pady=5)
        ctk.CTkButton(f, text="Limpiar", width=80, fg_color="gray40", command=self.limpiar_filtros_hist).grid(row=1, column=7, padx=5, pady=5)
        ctk.CTkButton(f, text="Exportar Excel", width=125, fg_color="#1D6F42", hover_color="#145230", command=self.exportar_historial_excel).grid(row=1, column=8, padx=5, pady=5)
        ctk.CTkButton(f, text="Importar Excel", width=125, fg_color="#B45F06", hover_color="#8A4804", command=self.importar_desde_excel).grid(row=1, column=9, padx=5, pady=5)

        cols = ("id", "fecha", "tipo", "producto", "detalles", "deposito", "empresa", "lugar", "cantidad", "observaciones")
        self.tree_hist = ttk.Treeview(self.tab_hist, columns=cols, show="headings", height=20)
        anchos = {"id": 45, "fecha": 95, "tipo": 75, "producto": 150, "detalles": 150, "deposito": 120, "empresa": 120, "lugar": 110, "cantidad": 80, "observaciones": 180}
        for c in cols:
            self.tree_hist.heading(c, text=c.capitalize())
            self.tree_hist.column(c, width=anchos.get(c), anchor="center" if c in ("id", "fecha", "tipo", "cantidad") else "w")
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
        q = "SELECT id, fecha, tipo, producto, detalles, deposito, empresa, lugar, cantidad, observaciones FROM movimientos WHERE 1=1"
        p = list()
        if self.f_desde.get().strip():
            q += " AND fecha >= ?"
            p.append(self.f_desde.get().strip())
        if self.f_hasta.get().strip():
            q += " AND fecha <= ?"
            p.append(self.f_hasta.get().strip())
        if self.f_tipo.get() != "Todos":
            q += " AND tipo = ?"
            p.append(self.f_tipo.get())
        if self.filtro_hist_dep.get() != "Todos":
            q += " AND deposito = ?"
            p.append(self.filtro_hist_dep.get())
        if self.filtro_hist_emp.get() != "Todas":
            q += " AND empresa = ?"
            p.append(self.filtro_hist_emp.get())
        if self.filtro_hist_lug.get() != "Todos":
            q += " AND lugar = ?"
            p.append(self.filtro_hist_lug.get())
        if self.f_texto.get().strip():
            t = f"%{self.f_texto.get().strip()}%"
            q += " AND (producto LIKE ? OR detalles LIKE ? OR observaciones LIKE ?)"
            p.extend((t, t, t))
        q += " ORDER BY fecha DESC, id DESC"
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(q, p)
        rows = cur.fetchall()
        conn.close()
        return rows

    def cargar_historial(self):
        for item in self.tree_hist.get_children():
            self.tree_hist.delete(item)
        for r in self.obtener_registros_filtrados():
            vals = list(r)
            vals.__setitem__(8, f"{vals.__getitem__(8):g}")
            self.tree_hist.insert("", "end", values=vals)

    def generar_excel_formateado(self, ruta, titulo, subtitulo, enc, filas):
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
        ws.__getitem__("B1").fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        ws.__getitem__("B1").alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions.__getitem__(1).height = 32
        ws.merge_cells(f"B2:{ucol}2")
        ws.__getitem__("B2").value = f"Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M')} | {subtitulo}"
        ws.__getitem__("B2").font = Font(name="Calibri", size=10, italic=True, color="1F4E78")
        ws.__getitem__("B2").fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        ws.__getitem__("B2").alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions.__getitem__(2).height = 22
        hfill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        hfont = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        borde = Border(left=Side(style="thin", color="BFBFBF"), right=Side(style="thin", color="BFBFBF"), top=Side(style="thin", color="BFBFBF"), bottom=Side(style="thin", color="BFBFBF"))
        for ci, txt in enumerate(enc, start=1):
            c = ws.cell(row=4, column=ci, value=txt)
            c.fill = hfill
            c.font = hfont
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borde
        ws.row_dimensions.__getitem__(4).height = 24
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
            ws.column_dimensions.__getitem__(cl).width = min(ml + 5, 42)
        wb.save(ruta)

    def exportar_historial_excel(self):
      filas = self.obtener_registros_filtrados()
if not filas:
messagebox.showwarning("Sin datos", "No hay movimientos para exportar.")
return
ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Movimientos_{datetime.now().strftime('%Y%m%d')}.xlsx")
if not ruta:
return
enc = list(("ID", "Fecha", "Tipo", "Producto", "Detalles", "Deposito", "Empresa", "Lugar", "Cantidad", "Observaciones"))
sub = f"Deposito: {self.filtro_hist_dep.get()} | Empresa: {self.filtro_hist_emp.get()} | Lugar: {self.filtro_hist_lug.get()}"
self.generar_excel_formateado(ruta, "INFORME DE MOVIMIENTOS DE STOCK", sub, enc, filas)
messagebox.showinfo("Exportado", f"Informe guardado en:\n{ruta}")
def exportar_stock_excel(self):
filas = list(self.tree_stock.item(i).getitem("values") for i in self.tree_stock.get_children())
if not filas:
messagebox.showwarning("Sin datos", "No hay stock para exportar.")
return
ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=list((("Excel", "*.xlsx"),)), initialfile=f"Stock_Actual_{datetime.now().strftime('%Y%m%d')}.xlsx")
if not ruta:
return
enc = list(("Deposito", "Producto", "Detalles", "Total Ingresos", "Total Salidas", "Stock Actual", "Estado"))
sub = f"Filtro Deposito: {self.filtro_stock_dep.get()}"
self.generar_excel_formateado(ruta, "INVENTARIO VALORIZADO POR DEPOSITO", sub, enc, filas)
messagebox.showinfo("Exportado", f"Inventario guardado en:\n{ruta}")
def importar_desde_excel(self):
ruta = filedialog.askopenfilename(filetypes=list((("Excel", "*.xlsx"),)))
if not ruta:
return
try:
wb = openpyxl.load_workbook(ruta, data_only=True)
ws = wb.active
fini = None
mapa = {}
for r in range(1, 15):
vals = list(str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1))
if "fecha" in vals and "producto" in vals:
fini = r + 1
for idx, nom in enumerate(vals, start=1):
mapa.setitem(nom, idx)
break
if not fini:
messagebox.showerror("Error", "El Excel debe tener columnas: Fecha, Tipo, Producto, Deposito y Cantidad.")
return
conn = sqlite3.connect(DB_NAME)
cur = conn.cursor()
imp = 0
for r in range(fini, ws.max_row + 1):
prod = ws.cell(row=r, column=mapa.get("producto", 0)).value
cant = ws.cell(row=r, column=mapa.get("cantidad", 0)).value
if not prod or cant is None:
continue
fraw = ws.cell(row=r, column=mapa.get("fecha", 0)).value
fecha = fraw.strftime("%Y-%m-%d") if isinstance(fraw, datetime) else str(fraw or datetime.now().strftime("%Y-%m-%d")).getitem(slice(0, 10))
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
self.refrescar_todo()
messagebox.showinfo("Listo", f"Se importaron {imp} movimientos.")
except Exception as e:
messagebox.showerror("Error", str(e))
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
conn = sqlite3.connect(DB_NAME)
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
for w in self.chart_container.winfo_children():
w.destroy()
fig = Figure(figsize=(11, 4.5), dpi=100)
ax1 = fig.add_subplot(121)
ax2 = fig.add_subplot(122)
if d_dep:
ax1.bar(list(d.getitem(0) for d in d_dep), list(max(d.getitem(1), 0) for d in d_dep), color="#2F5597")
ax1.set_title("Stock Actual por Deposito")
ax1.tick_params(axis="x", rotation=25)
else:
ax1.set_title("Sin datos de depositos aun")
if d_top:
ax2.barh(list(reversed(list(d.getitem(0) for d in d_top))), list(reversed(list(d.getitem(1) for d in d_top))), color="#D96B27")
ax2.set_title("Top Productos con Mayor Salida")
else:
ax2.set_title("Sin salidas registradas aun")
fig.tight_layout()
canvas = FigureCanvasTkAgg(fig, master=self.chart_container)
canvas.draw()
canvas.get_tk_widget().pack(fill="both", expand=True)
if name == "main":
app = StockAppPro()
app.mainloop()
