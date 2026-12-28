import os
import json
import sqlite3
from tkinter import ttk
import customtkinter as ctk
from ui_helpers import instalar_parche_fechas_sqlite, instalar_asistentes_campos
instalar_parche_fechas_sqlite()
from PIL import Image
from excel_stats import actualizar_panel_estadisticas
from tab_stock_stats import armar_pestana_stock, cargar_stock, armar_pestana_stats
from tab_movimientos import armar_pestana_movimientos
from tab_historial import armar_pestana_historial, cargar_hist
from tab_catalogos_config import armar_pestana_productos, cargar_catalogo_productos, armar_pestana_opciones
from modulo_partes import armar_sistema_partes
from informes_facturacion import exportar_todo_master_rdls

APP_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ControlStockProV2")
os.makedirs(APP_DIR, exist_ok=True)

class StockAppPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.app_dir = APP_DIR
        self.db_name = os.path.join(APP_DIR, "stock_pro_v2.db")
        self.db_partes = os.path.join(APP_DIR, "partes_diarios_rdls.db")
        self.cfg_file = os.path.join(APP_DIR, "config.json")
        self.cfg = self.cargar_config()

        ctk.set_appearance_mode(self.cfg.get("tema", "System"))
        ctk.set_default_color_theme("blue")

        self.title(self.cfg.get("titulo_app", "Control de Stock Pro & Partes Diarios RDLS"))
        self.geometry("1350x800")
        self.aplicar_estilo_tablas()
        self.aplicar_estilo_botones_3d()
        self.bind_all("<Return>", lambda e: e.widget.tk_focusNext().focus() if not isinstance(e.widget, ctk.CTkTextbox) else None)
        self.init_db()
        self.crear_interfaz()
        self.refrescar_todo()
        instalar_asistentes_campos(self)

    def aplicar_estilo_tablas(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=28, font=("Segoe UI", 10), background="#FFFFFF", fieldbackground="#FFFFFF", foreground="#102A43")
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#1B365D", foreground="#FFFFFF", relief="flat")
        style.map("Treeview.Heading", background=list((("active", "#243B53"),)))

    def aplicar_estilo_botones_3d(self):
        orig_init = ctk.CTkButton.__init__
        def boton_3d_init(btn_self, *args, **kwargs):
            kwargs.setdefault("corner_radius", 10)
            kwargs.setdefault("border_width", 2)
            kwargs.setdefault("border_color", "#9FB3C8")
            kwargs.setdefault("font", ("Segoe UI", 12, "bold"))
            orig_init(btn_self, *args, **kwargs)
            btn_self.bind("<ButtonPress-1>", lambda e: btn_self.configure(border_width=1, border_color="#102A43"), add="+")
            btn_self.bind("<ButtonRelease-1>", lambda e: btn_self.configure(border_width=2, border_color="#9FB3C8"), add="+")
        ctk.CTkButton.__init__ = boton_3d_init

    def cargar_config(self):
        if os.path.exists(self.cfg_file):
            try:
                with open(self.cfg_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {"titulo_app": "Control de Stock Pro & Partes Diarios RDLS", "empresa_header": "Gestion de Inventario y Operaciones RDLS", "stock_minimo": 5, "tema": "System"}

    def init_db(self):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute("CREATE TABLE IF NOT EXISTS productos (nombre TEXT PRIMARY KEY, descripcion TEXT, categoria TEXT)")
        cur.execute("CREATE TABLE IF NOT EXISTS movimientos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, tipo TEXT NOT NULL, producto TEXT NOT NULL, detalles TEXT, origen TEXT NOT NULL, destino TEXT, lugar TEXT, cantidad REAL NOT NULL, remito TEXT, transporta TEXT, contacto TEXT, observaciones TEXT)")
        conn.commit()
        conn.close()

    def crear_interfaz(self):
        banner = ctk.CTkFrame(self, fg_color="#1B365D", corner_radius=10, height=66)
        banner.pack(fill="x", padx=12, pady=(10, 6))
        banner.pack_propagate(False)

        logo_path = os.path.join(os.getcwd(), "logo.png")
        if os.path.exists(logo_path):
            try:
                img_pil = Image.open(logo_path)
                ctk_img = ctk.CTkImage(light_image=img_pil, dark_image=img_pil, size=(92, 46))
                ctk.CTkLabel(banner, image=ctk_img, text="").pack(side="left", padx=(14, 6), pady=8)
            except Exception:
                pass

        tit_box = ctk.CTkFrame(banner, fg_color="transparent")
        tit_box.pack(side="left", padx=12, pady=6)
        self.lbl_banner_tit = ctk.CTkLabel(tit_box, text=self.cfg.get("titulo_app", "Control de Stock Pro"), font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"), text_color="#FFFFFF")
        self.lbl_banner_tit.pack(anchor="w")
        self.lbl_banner_sub = ctk.CTkLabel(tit_box, text=self.cfg.get("empresa_header", ""), font=ctk.CTkFont(family="Segoe UI", size=11), text_color="#BCCCDC")
        self.lbl_banner_sub.pack(anchor="w")

        self.btn_export_master = ctk.CTkButton(banner, text="EXPORTAR MASTER EXCEL", width=185, height=40, fg_color="#1D6F42", border_color="#A3E4D7", command=lambda: exportar_todo_master_rdls(self))
        self.btn_export_master.pack(side="right", padx=(6, 14), pady=12)

        self.btn_sys_partes = ctk.CTkButton(banner, text="2. PARTES DIARIOS RDLS", width=200, height=40, command=lambda: self.cambiar_sistema("partes"))
        self.btn_sys_partes.pack(side="right", padx=6, pady=12)

        self.btn_sys_stock = ctk.CTkButton(banner, text="1. CONTROL DE STOCK", width=190, height=40, command=lambda: self.cambiar_sistema("stock"))
        self.btn_sys_stock.pack(side="right", padx=6, pady=12)

        self.frame_stock_sys = ctk.CTkFrame(self, fg_color="transparent")
        nav_bar = ctk.CTkFrame(self.frame_stock_sys, fg_color="#243B53", corner_radius=10, height=50)
        nav_bar.pack(fill="x", padx=12, pady=(0, 6))
        nav_bar.pack_propagate(False)

        self.contenedor = ctk.CTkFrame(self.frame_stock_sys, corner_radius=10)
        self.contenedor.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        self.tab_stock = ctk.CTkFrame(self.contenedor, fg_color="transparent")
        self.tab_mov = ctk.CTkFrame(self.contenedor, fg_color="transparent")
        self.tab_hist = ctk.CTkFrame(self.contenedor, fg_color="transparent")
        self.tab_stats = ctk.CTkFrame(self.contenedor, fg_color="transparent")
        self.tab_prod = ctk.CTkFrame(self.contenedor, fg_color="transparent")
        self.tab_cfg = ctk.CTkFrame(self.contenedor, fg_color="transparent")

        self.secciones = {"stock": self.tab_stock, "mov": self.tab_mov, "hist": self.tab_hist, "stats": self.tab_stats, "prod": self.tab_prod, "cfg": self.tab_cfg}
        self.botones_menu = {}
        for clave, texto in list((("stock", "Stock por Origen"), ("mov", "Entradas y Salidas"), ("hist", "Historial y Filtros"), ("stats", "Estadisticas"), ("prod", "Catalogo Productos"), ("cfg", "Opciones Pro"))):
            btn = ctk.CTkButton(nav_bar, text=texto, height=34, command=lambda k=clave: self.cambiar_seccion(k))
            btn.pack(side="left", expand=True, fill="x", padx=5, pady=8)
            self.botones_menu.__setitem__(clave, btn)

        armar_pestana_stock(self)
        armar_pestana_movimientos(self)
        armar_pestana_historial(self)
        armar_pestana_stats(self)
        armar_pestana_productos(self)
        armar_pestana_opciones(self)
        self.cambiar_seccion("stock")

        self.frame_partes = ctk.CTkFrame(self, corner_radius=10)
        armar_sistema_partes(self)
        self.cambiar_sistema("stock")

    def cambiar_sistema(self, sys_name):
        if sys_name == "stock":
            self.frame_partes.pack_forget()
            self.frame_stock_sys.pack(fill="both", expand=True)
            self.btn_sys_stock.configure(fg_color="#1D6F42", border_color="#A3E4D7")
            self.btn_sys_partes.configure(fg_color="#334E68", border_color="#829AB1")
        else:
            self.frame_stock_sys.pack_forget()
            self.frame_partes.pack(fill="both", expand=True, padx=12, pady=(0, 12))
            self.btn_sys_partes.configure(fg_color="#D96B27", border_color="#FAD7A0")
            self.btn_sys_stock.configure(fg_color="#334E68", border_color="#829AB1")

    def cambiar_seccion(self, clave_activa):
        for clave, frame in self.secciones.items():
            frame.pack_forget()
            btn = self.botones_menu.__getitem__(clave)
            if clave == clave_activa:
                btn.configure(fg_color="#1D6F42", hover_color="#145230", border_color="#A3E4D7")
            else:
                btn.configure(fg_color="#334E68", hover_color="#486581", border_color="#829AB1")
        self.secciones.__getitem__(clave_activa).pack(fill="both", expand=True)

    def obtener_unicos(self, tabla, col):
        conn = sqlite3.connect(self.db_name)
        cur = conn.cursor()
        cur.execute(f"SELECT DISTINCT {col} FROM {tabla} WHERE {col} IS NOT NULL AND {col} != '' ORDER BY {col}")
        vals = list(r.__getitem__(0) for r in cur.fetchall())
        conn.close()
        return vals

    def refrescar_todo(self):
        self.lbl_banner_tit.configure(text=self.cfg.get("titulo_app", "Control de Stock Pro"))
        self.lbl_banner_sub.configure(text=self.cfg.get("empresa_header", ""))
        prods = self.obtener_unicos("productos", "nombre")
        origenes = self.obtener_unicos("movimientos", "origen")
        destinos = self.obtener_unicos("movimientos", "destino")
        lugares = self.obtener_unicos("movimientos", "lugar")
        transp = self.obtener_unicos("movimientos", "transporta")

        self.combo_producto.configure(values=prods if prods else list(("",)))
        self.combo_origen.configure(values=origenes if origenes else list(("",)))
        self.combo_destino.configure(values=destinos if destinos else list(("",)))
        self.combo_lugar.configure(values=lugares if lugares else list(("",)))
        self.combo_transporta.configure(values=transp if transp else list(("",)))

        self.filtro_stock_ori.configure(values=list(("Todos",)) + origenes)
        self.filtro_hist_ori.configure(values=list(("Todos",)) + origenes)
        self.filtro_hist_dest.configure(values=list(("Todos",)) + destinos)
        self.filtro_hist_lug.configure(values=list(("Todos",)) + lugares)

        cargar_stock(self)
        cargar_hist(self)
        cargar_catalogo_productos(self)
        actualizar_panel_estadisticas(self)

if __name__ == "__main__":
    app = StockAppPro()
    app.mainloop()
