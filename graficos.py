import sqlite3

def dibujar_graficos(container, tipo_grafico, d_ori, d_top, d_linea):
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    for w in container.winfo_children():
        w.destroy()
    fig = Figure(figsize=(11.5, 4.3), dpi=100)
    if tipo_grafico == "Lineas":
        ax = fig.add_subplot(111)
        if d_linea:
            ax.plot([r[0] for r in d_linea], [r[1] for r in d_linea], marker="o", linewidth=2.5, color="#1D6F42", label="Ingresos")
            ax.plot([r[0] for r in d_linea], [r[2] for r in d_linea], marker="s", linewidth=2.5, color="#C0392B", label="Salidas")
            ax.set_title("Evolucion Diaria de Ingresos vs Salidas")
            ax.legend()
            ax.grid(True, linestyle="--", alpha=0.5)
            ax.tick_params(axis="x", rotation=25)
        else:
            ax.set_title("Sin movimientos suficientes para grafico de lineas")
    else:
        ax1, ax2 = fig.add_subplot(121), fig.add_subplot(122)
        if d_ori:
            ax1.bar([d[0] for d in d_ori], [max(d[1], 0) for d in d_ori], color="#1B365D")
            ax1.set_title("Stock Actual por Origen")
            ax1.tick_params(axis="x", rotation=25)
        else:
            ax1.set_title("Sin datos de Origen aun")
        if d_top:
            ax2.barh([d[0] for d in d_top][::-1], [d[1] for d in d_top][::-1], color="#D96B27")
            ax2.set_title("Top Productos con Mayor Salida")
        else:
            ax2.set_title("Sin salidas registradas aun")
    fig.tight_layout()
    canvas = FigureCanvasTkAgg(fig, master=container)
    canvas.draw()
    canvas.get_tk_widget().pack(fill="both", expand=True)


def actualizar_panel_estadisticas(app):
    conn = sqlite3.connect(app.db_name)
    cur = conn.cursor()
    cur.execute("SELECT COUNT(DISTINCT producto), COUNT(DISTINCT origen) FROM movimientos")
    cp, co = cur.fetchone()
    cur.execute("SELECT COALESCE(SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END),0), COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) FROM movimientos")
    ti, ts = cur.fetchone()
    app.lbl_kpi_prod.configure(text=f"Productos: {cp}")
    app.lbl_kpi_ori.configure(text=f"Origenes: {co}")
    app.lbl_kpi_ing.configure(text=f"Total Ingresos: {ti:g}")
    app.lbl_kpi_sal.configure(text=f"Total Salidas: {ts:g}")
    cur.execute("SELECT origen, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE -cantidad END) AS stock FROM movimientos GROUP BY origen ORDER BY stock DESC LIMIT 8")
    d_ori = cur.fetchall()
    cur.execute("SELECT producto, SUM(cantidad) AS total_sal FROM movimientos WHERE tipo='Salida' GROUP BY producto ORDER BY total_sal DESC LIMIT 6")
    d_top = cur.fetchall()
    cur.execute("SELECT fecha, SUM(CASE WHEN tipo='Ingreso' THEN cantidad ELSE 0 END), SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END) FROM movimientos GROUP BY fecha ORDER BY fecha ASC LIMIT 25")
    d_linea = cur.fetchall()
    conn.close()
    dibujar_graficos(app.chart_container, app.combo_grafico.get(), d_ori, d_top, d_linea)


