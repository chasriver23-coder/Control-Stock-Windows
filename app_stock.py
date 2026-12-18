import os
import json
import sqlite3
import customtkinter as ctk
from excel_stats import actualizar_panel_estadisticas
from tab_stock_stats import armar_pestana_stock, cargar_stock, armar_pestana_stats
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
        cur.execute("CREATE TABLE IF NOT EXISTS productos (nombre TEXT PRIMARY KEY, descripcion TEXT, categoria TEXT)")
        cur.execute("CREATE TABLE IF NOT EXISTS movimientos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL, producto TEXT NOT NULL, detalles TEXT, origen TEXT NOT NULL, destino TEXT, lugar TEXT, cantidad REAL NOT NULL, remito TEXT, transporta TEXT, contacto TEXT, observaciones TEXT)")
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

        armar_pestana_stock(self)
        armar_pestana_movimientos(self)
        armar_pestana_historial(self)
        armar_pestana_stats(self)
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

        cargar_stock(self)
        cargar_hist(self)
        cargar_catalogo_productos(self)
        actualizar_panel_estadisticas(self)


if __name__ == "__main__":
    app = StockAppPro()
    app.mainloop()
