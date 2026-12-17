import sqlite3
from datetime import datetime
from tkinter import ttk, messagebox
import customtkinter as ctk

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

DB_NAME = "stock_local.db"


class StockApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Control de Stock - Windows")
        self.geometry("1050x650")

        self.init_db()
        self.crear_interfaz()
        self.cargar_productos()
        self.cargar_movimientos()

    def init_db(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS productos (
                codigo TEXT PRIMARY KEY,
                descripcion TEXT NOT NULL,
                categoria TEXT,
                stock_minimo INTEGER DEFAULT 0,
                stock_actual INTEGER DEFAULT 0
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS movimientos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha TEXT NOT NULL,
                tipo TEXT NOT NULL,
                comprobante TEXT,
                empresa TEXT,
                codigo TEXT NOT NULL,
                cantidad INTEGER NOT NULL,
                FOREIGN KEY (codigo) REFERENCES productos(codigo)
            )
        """)
        conn.commit()
        conn.close()

    def crear_interfaz(self):
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=15, pady=15)

        self.tab_stock = self.tabview.add("Stock Actual")
        self.tab_mov = self.tabview.add("Ingresos y Salidas")
        self.tab_prod = self.tabview.add("Nuevo Producto")

        self.armar_tab_stock()
        self.armar_tab_movimientos()
        self.armar_tab_productos()

    def armar_tab_stock(self):
        frame_top = ctk.CTkFrame(self.tab_stock)
        frame_top.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(frame_top, text="Buscar (Código o Descripción):").pack(side="left", padx=10)
        self.entry_buscar = ctk.CTkEntry(frame_top, width=300, placeholder_text="Escribí para filtrar...")
        self.entry_buscar.pack(side="left", padx=5)
        self.entry_buscar.bind("<KeyRelease>", lambda e: self.cargar_productos())

        ctk.CTkButton(frame_top, text="Actualizar", command=self.cargar_productos).pack(side="right", padx=10)

        columnas = ("codigo", "descripcion", "categoria", "minimo", "actual", "estado")
        self.tree_stock = ttk.Treeview(self.tab_stock, columns=columnas, show="headings", height=20)
        encabezados = {
            "codigo": "Código",
            "descripcion": "Descripción",
            "categoria": "Categoría",
            "minimo": "Stock Mín.",
            "actual": "Stock Actual",
            "estado": "Estado"
        }
        for col, texto in encabezados.items():
            self.tree_stock.heading(col, text=texto)
            self.tree_stock.column(
                col,
                width=140 if col != "descripcion" else 280,
                anchor="center" if col not in ("descripcion", "categoria") else "w"
            )

        self.tree_stock.tag_configure("bajo", background="#ffcccc", foreground="#900000")
        self.tree_stock.pack(fill="both", expand=True, padx=10, pady=10)

    def cargar_productos(self):
        filtro = self.entry_buscar.get().strip() if hasattr(self, "entry_buscar") else ""
        for item in self.tree_stock.get_children():
            self.tree_stock.delete(item)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        if filtro:
            cur.execute(
                "SELECT codigo, descripcion, categoria, stock_minimo, stock_actual FROM productos WHERE codigo LIKE ? OR descripcion LIKE ? ORDER BY descripcion",
                (f"%{filtro}%", f"%{filtro}%")
            )
        else:
            cur.execute("SELECT codigo, descripcion, categoria, stock_minimo, stock_actual FROM productos ORDER BY descripcion")

        for row in cur.fetchall():
            codigo, desc, cat, minimo, actual = row
            estado = "REPONER" if actual <= minimo else "OK"
            tag = ("bajo",) if actual <= minimo else ()
            self.tree_stock.insert("", "end", values=(codigo, desc, cat, minimo, actual, estado), tags=tag)
        conn.close()

    def armar_tab_movimientos(self):
        form = ctk.CTkFrame(self.tab_mov)
        form.pack(fill="x", padx=10, pady=10)

        self.combo_tipo = ctk.CTkComboBox(form, values=["Ingreso", "Salida"], width=120)
        self.combo_tipo.grid(row=0, column=0, padx=8, pady=10)

        self.entry_mov_codigo = ctk.CTkEntry(form, placeholder_text="Código Producto", width=150)
        self.entry_mov_codigo.grid(row=0, column=1, padx=8, pady=10)

        self.entry_mov_cant = ctk.CTkEntry(form, placeholder_text="Cantidad", width=100)
        self.entry_mov_cant.grid(row=0, column=2, padx=8, pady=10)

        self.entry_mov_comp = ctk.CTkEntry(form, placeholder_text="N° Comprobante", width=150)
        self.entry_mov_comp.grid(row=0, column=3, padx=8, pady=10)

        self.entry_mov_emp = ctk.CTkEntry(form, placeholder_text="Empresa / Destino", width=180)
        self.entry_mov_emp.grid(row=0, column=4, padx=8, pady=10)

        ctk.CTkButton(form, text="Registrar", command=self.registrar_movimiento, width=120).grid(row=0, column=5, padx=8, pady=10)

        cols = ("id", "fecha", "tipo", "comprobante", "empresa", "codigo", "cantidad")
        self.tree_mov = ttk.Treeview(self.tab_mov, columns=cols, show="headings", height=18)
        for c in cols:
            self.tree_mov.heading(c, text=c.capitalize())
            self.tree_mov.column(c, width=130, anchor="center")
        self.tree_mov.pack(fill="both", expand=True, padx=10, pady=10)
    def registrar_movimiento(self):
        tipo = self.combo_tipo.get()
        codigo = self.entry_mov_codigo.get().strip()
        comp = self.entry_mov_comp.get().strip()
        emp = self.entry_mov_emp.get().strip()
        cant_str = self.entry_mov_cant.get().strip()

        if not codigo or not cant_str.isdigit() or int(cant_str) <= 0:
            messagebox.showerror("Error", "Ingresá un código válido y una cantidad mayor a 0.")
            return

        cantidad = int(cant_str)
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT stock_actual FROM productos WHERE codigo = ?", (codigo,))
        prod = cur.fetchone()

        if not prod:
            conn.close()
            messagebox.showerror("Error", f"El código '{codigo}' no existe. Crealo primero en 'Nuevo Producto'.")
            return

        stock_actual = prod[0]
        if tipo == "Salida" and stock_actual < cantidad:
            conn.close()
            messagebox.showwarning("Stock insuficiente", f"Solo hay {stock_actual} unidades disponibles.")
            return

        nuevo_stock = stock_actual + cantidad if tipo == "Ingreso" else stock_actual - cantidad
        fecha_hoy = datetime.now().strftime("%Y-%m-%d %H:%M")

        cur.execute("UPDATE productos SET stock_actual = ? WHERE codigo = ?", (nuevo_stock, codigo))
        cur.execute(
            "INSERT INTO movimientos (fecha, tipo, comprobante, empresa, codigo, cantidad) VALUES (?, ?, ?, ?, ?, ?)",
            (fecha_hoy, tipo, comp, emp, codigo, cantidad)
        )
        conn.commit()
        conn.close()

        self.entry_mov_codigo.delete(0, "end")
        self.entry_mov_cant.delete(0, "end")
        self.entry_mov_comp.delete(0, "end")
        self.entry_mov_emp.delete(0, "end")

        self.cargar_productos()
        self.cargar_movimientos()
        messagebox.showinfo("Éxito", f"{tipo} registrado correctamente.")

    def cargar_movimientos(self):
        for item in self.tree_mov.get_children():
            self.tree_mov.delete(item)
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT id, fecha, tipo, comprobante, empresa, codigo, cantidad FROM movimientos ORDER BY id DESC LIMIT 200")
        for row in cur.fetchall():
            self.tree_mov.insert("", "end", values=row)
        conn.close()

    def armar_tab_productos(self):
        frame = ctk.CTkFrame(self.tab_prod)
        frame.pack(padx=20, pady=20, fill="x")

        self.entry_p_cod = ctk.CTkEntry(frame, placeholder_text="Código único (ej. A001)", width=250)
        self.entry_p_cod.pack(pady=8)

        self.entry_p_desc = ctk.CTkEntry(frame, placeholder_text="Descripción del producto", width=250)
        self.entry_p_desc.pack(pady=8)

        self.entry_p_cat = ctk.CTkEntry(frame, placeholder_text="Categoría", width=250)
        self.entry_p_cat.pack(pady=8)

        self.entry_p_min = ctk.CTkEntry(frame, placeholder_text="Stock mínimo (ej. 5)", width=250)
        self.entry_p_min.pack(pady=8)

        self.entry_p_ini = ctk.CTkEntry(frame, placeholder_text="Stock inicial (ej. 10)", width=250)
        self.entry_p_ini.pack(pady=8)

        ctk.CTkButton(frame, text="Guardar Producto", command=self.guardar_producto, width=250).pack(pady=15)

    def guardar_producto(self):
        cod = self.entry_p_cod.get().strip()
        desc = self.entry_p_desc.get().strip()
        cat = self.entry_p_cat.get().strip()
        minimo = int(self.entry_p_min.get()) if self.entry_p_min.get().isdigit() else 0
        inicial = int(self.entry_p_ini.get()) if self.entry_p_ini.get().isdigit() else 0

        if not cod or not desc:
            messagebox.showerror("Error", "El código y la descripción son obligatorios.")
            return

        try:
            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            sql = "INSERT INTO productos (codigo, descripcion, categoria, stock_minimo, stock_actual) VALUES (?, ?, ?, ?, ?)"
            cur.execute(sql, (cod, desc, cat, minimo, inicial))
            conn.commit()
            conn.close()
        except sqlite3.IntegrityError:
            messagebox.showerror("Error", "Ya existe un producto con ese código.")
            return

        for entry in (self.entry_p_cod, self.entry_p_desc, self.entry_p_cat, self.entry_p_min, self.entry_p_ini):
            entry.delete(0, "end")

        self.cargar_productos()
        messagebox.showinfo("Guardado", "Producto agregado al catálogo.")


if __name__ == "__main__":
    app = StockApp()
    app.mainloop()
