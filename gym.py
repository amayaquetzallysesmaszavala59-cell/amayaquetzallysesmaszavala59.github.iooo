import tkinter as tk
from tkinter import ttk, messagebox
import sqlite3
import os
import subprocess
from datetime import datetime, timedelta

# Librerías para Excel y Gráficas
try:
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:
    pass

class GymMaster:
    def __init__(self, root):
        self.root = root
        self.root.title("SISTEMA GYM MASTER - PANTHERS EDITION")
        self.root.geometry("1100x850")
        
        self.ruta_base = os.path.dirname(os.path.abspath(__file__))
        self.carpeta_reportes = os.path.join(self.ruta_base, "Reportes_panthers")
        
        self.productos_info = {
            "Agua grande": {"precio": 15, "stock": 50}, "Agua chica": {"precio": 10, "stock": 50},
            "Powerade 1L": {"precio": 30, "stock": 50}, "Powerade 1/2L": {"precio": 22, "stock": 50},
            "Monster": {"precio": 37, "stock": 50}, "Proteína": {"precio": 30, "stock": 50},
            "Creatina": {"precio": 30, "stock": 50}, "Pre entreno": {"precio": 30, "stock": 50},
            "Pastilla quema grasa": {"precio": 20, "stock": 50}, "Shorts": {"precio": 200, "stock": 50},
            "Mayones": {"precio": 200, "stock": 50}, "Tops": {"precio": 100, "stock": 50},
            "Chamarras": {"precio": 250, "stock": 50}, "Playeras": {"precio": 400, "stock": 50}
        }
        
        self.db_init()
        if not os.path.exists(self.carpeta_reportes):
            os.makedirs(self.carpeta_reportes)
            
        self.root.protocol("WM_DELETE_WINDOW", self.cerrar_con_reporte)
        self.crear_interfaz()
        self.actualizar_tablas()

    def db_init(self):
        db_path = os.path.join(self.ruta_base, 'gym_datos.db')
        conn = sqlite3.connect(db_path); c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS registros 
                     (id INTEGER PRIMARY KEY, nombre TEXT, tipo TEXT, monto REAL, 
                      fecha TEXT, hora TEXT, vencimiento TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS ventas 
                     (id INTEGER PRIMARY KEY, producto TEXT, precio REAL, cantidad INTEGER, total REAL, fecha TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS inventario (producto TEXT PRIMARY KEY, cantidad INTEGER)''')
        c.execute('''CREATE TABLE IF NOT EXISTS promos 
                     (id INTEGER PRIMARY KEY, promocion TEXT, cliente TEXT, monto REAL, inicio TEXT, fin TEXT)''')
        c.execute('''CREATE TABLE IF NOT EXISTS pagos 
                     (id INTEGER PRIMARY KEY, cliente TEXT, metodo TEXT, fecha TEXT, cuenta TEXT)''')
        for prod, info in self.productos_info.items():
            c.execute("INSERT OR IGNORE INTO inventario VALUES (?, ?)", (prod, info['stock']))
        conn.commit(); conn.close()

    def crear_interfaz(self):
        notebook = ttk.Notebook(self.root)
        notebook.pack(pady=10, expand=True, fill="both")

        style = ttk.Style()
        style.theme_use('clam')

        # --- 1. REGISTRO DIARIO ---
        tab1 = ttk.Frame(notebook); notebook.add(tab1, text="📘 REGISTRO DIARIO")
        frame_busqueda = ttk.Frame(tab1); frame_busqueda.pack(fill="x", padx=20, pady=5)
        ttk.Label(frame_busqueda, text="🔍 Buscar Cliente:").pack(side="left")
        self.ent_buscar = ttk.Entry(frame_busqueda)
        self.ent_buscar.pack(side="left", padx=10, fill="x", expand=True)
        self.ent_buscar.bind("<KeyRelease>", lambda e: self.actualizar_tablas())
        frame_input = ttk.LabelFrame(tab1, text="Entrada de Datos"); frame_input.pack(padx=20, pady=10, fill="x")
        ttk.Label(frame_input, text="Nombre:").grid(row=0, column=0, padx=5, pady=10)
        self.ent_nombre = ttk.Entry(frame_input); self.ent_nombre.grid(row=0, column=1, padx=5)
        ttk.Label(frame_input, text="Tipo:").grid(row=0, column=2, padx=5)
        self.combo_tipo = ttk.Combobox(frame_input, values=["Inscripción", "Mensualidad", "Visita"], state="readonly")
        self.combo_tipo.grid(row=0, column=3, padx=5)
        ttk.Label(frame_input, text="Monto $:").grid(row=0, column=4, padx=5)
        self.ent_monto = ttk.Entry(frame_input, width=10); self.ent_monto.grid(row=0, column=5, padx=5)
        ttk.Label(frame_input, text="Fecha:").grid(row=1, column=0, padx=5)
        self.ent_fecha_reg = ttk.Entry(frame_input); self.ent_fecha_reg.grid(row=1, column=1)
        self.ent_fecha_reg.insert(0, datetime.now().strftime("%Y-%m-%d"))
        ttk.Label(frame_input, text="Vence:").grid(row=1, column=2, padx=5)
        self.ent_vence_reg = ttk.Entry(frame_input); self.ent_vence_reg.grid(row=1, column=3)
        self.ent_vence_reg.insert(0, (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d"))
        btn_f = ttk.Frame(tab1); btn_f.pack(pady=5)
        ttk.Button(btn_f, text="✅ GUARDAR", command=self.guardar_registro).pack(side="left", padx=5)
        ttk.Button(btn_f, text="✏️ EDITAR", command=self.editar_registro).pack(side="left", padx=5)
        ttk.Button(btn_f, text="🗑️ ELIMINAR", command=self.eliminar_registro).pack(side="left", padx=5)
        
        self.tree_reg = ttk.Treeview(tab1, columns=("ID", "Nombre", "Tipo", "Monto", "Fecha", "Hora", "Vence", "Estado"), show='headings')
        for col in self.tree_reg["columns"]: self.tree_reg.heading(col, text=col)
        self.tree_reg.pack(padx=20, pady=10, fill="both", expand=True)
        
        # COLORES DE ESTADO
        self.tree_reg.tag_configure('vencido', background="#b20f0f", foreground='white')
        self.tree_reg.tag_configure('por_vencer', background="#e1e12d", foreground='black')
        self.tree_reg.tag_configure('activo', background="#16aa16", foreground='white')
        self.tree_reg.tag_configure('separador', background="#333333", foreground='white')

        # --- 2. VENTAS ---
        tab2 = ttk.Frame(notebook); notebook.add(tab2, text="📗 VENTAS")
        frame_vta = ttk.LabelFrame(tab2, text="Punto de Venta"); frame_vta.pack(padx=20, pady=10, fill="x")
        self.combo_prod = ttk.Combobox(frame_vta, values=list(self.productos_info.keys()), state="readonly")
        self.combo_prod.grid(row=0, column=0, padx=10, pady=10); self.combo_prod.bind("<<ComboboxSelected>>", self.actualizar_label_precio)
        self.lbl_p = ttk.Label(frame_vta, text="$0.0", font=("Arial", 12, "bold")); self.lbl_p.grid(row=0, column=1, padx=10)
        self.ent_cant = ttk.Entry(frame_vta, width=5); self.ent_cant.insert(0, "1"); self.ent_cant.grid(row=0, column=3, padx=5)
        
        # Botones de Ventas
        ttk.Button(frame_vta, text="🛒 VENDER", command=self.guardar_venta).grid(row=0, column=4, padx=5)
        ttk.Button(frame_vta, text="✏️ EDITAR FECHA/VTA", command=self.editar_venta).grid(row=0, column=5, padx=5)
        ttk.Button(frame_vta, text="🗑️ ELIMINAR VENTA", command=self.eliminar_venta).grid(row=0, column=6, padx=5)
        
        # Campo de fecha para ventas (oculto/disponible para edición)
        self.ent_fecha_vta = ttk.Entry(frame_vta, width=12)
        self.ent_fecha_vta.grid(row=0, column=7, padx=5)
        self.ent_fecha_vta.insert(0, datetime.now().strftime("%Y-%m-%d"))

        self.lbl_total_caja = ttk.Label(frame_vta, text="Total ventas general: $0.0", foreground="blue", font=("Arial", 10, "bold")); self.lbl_total_caja.grid(row=1, column=0, columnspan=8, pady=5)
        
        self.tree_vta = ttk.Treeview(tab2, columns=("ID", "Producto", "Precio", "Cant", "Total", "Fecha"), show='headings')
        for col in self.tree_vta["columns"]: self.tree_vta.heading(col, text=col)
        self.tree_vta.pack(padx=20, pady=10, fill="both", expand=True)
        self.tree_vta.tag_configure('bajo_stock', background='#ffcc99')
        self.tree_vta.tag_configure('separador', background="#333333", foreground='white')

        # --- 3. PROMOCIONES ---
        tab_promo = ttk.Frame(notebook); notebook.add(tab_promo, text="🎁 PROMOCIONES")
        f_promo = ttk.LabelFrame(tab_promo, text="Registrar Promoción Adquirida"); f_promo.pack(padx=20, pady=10, fill="x")
        ttk.Label(f_promo, text="Promoción:").grid(row=0, column=0); self.ent_p_nombre = ttk.Entry(f_promo); self.ent_p_nombre.grid(row=0, column=1, padx=5)
        ttk.Label(f_promo, text="Cliente:").grid(row=0, column=2); self.ent_p_cliente = ttk.Entry(f_promo); self.ent_p_cliente.grid(row=0, column=3, padx=5)
        ttk.Label(f_promo, text="Precio $:").grid(row=0, column=4, padx=5)
        self.ent_p_monto = ttk.Entry(f_promo, width=10); self.ent_p_monto.grid(row=0, column=5, padx=5)
        ttk.Label(f_promo, text="Inicio:").grid(row=1, column=0); self.ent_p_ini = ttk.Entry(f_promo); self.ent_p_ini.grid(row=1, column=1, pady=5)
        self.ent_p_ini.insert(0, datetime.now().strftime("%Y-%m-%d"))
        ttk.Label(f_promo, text="Fin:").grid(row=1, column=2); self.ent_p_fin = ttk.Entry(f_promo); self.ent_p_fin.grid(row=1, column=3, pady=5)
        self.ent_p_fin.insert(0, (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d"))
        
        btn_promos = ttk.Frame(tab_promo); btn_promos.pack(pady=5)
        ttk.Button(btn_promos, text="✅ REGISTRAR", command=self.guardar_promo).pack(side="left", padx=5)
        ttk.Button(btn_promos, text="✏️ EDITAR PROMO", command=self.editar_promo).pack(side="left", padx=5)
        ttk.Button(btn_promos, text="🗑️ BORRAR", command=self.eliminar_promo).pack(side="left", padx=5)
        
        self.tree_promo = ttk.Treeview(tab_promo, columns=("ID", "Promo", "Cliente", "Precio", "Inicia", "Termina"), show='headings')
        for col in self.tree_promo["columns"]: self.tree_promo.heading(col, text=col)
        self.tree_promo.pack(padx=20, pady=10, fill="both", expand=True)

        # --- 4. MÉTODOS DE PAGO ---
        tab_pagos = ttk.Frame(notebook); notebook.add(tab_pagos, text="💳 PAGOS")
        f_pagos = ttk.LabelFrame(tab_pagos, text="Registro de Método de Pago"); f_pagos.pack(padx=20, pady=10, fill="x")
        ttk.Label(f_pagos, text="Cliente:").grid(row=0, column=0, padx=5, pady=5)
        self.ent_pago_cliente = ttk.Entry(f_pagos); self.ent_pago_cliente.grid(row=0, column=1, padx=5)
        ttk.Label(f_pagos, text="Método:").grid(row=0, column=2, padx=5)
        self.combo_metodo = ttk.Combobox(f_pagos, values=["Efectivo", "Tarjeta", "Transferencia"], state="readonly")
        self.combo_metodo.grid(row=0, column=3, padx=5)
        ttk.Label(f_pagos, text="Fecha:").grid(row=1, column=0, padx=5, pady=5)
        self.ent_pago_fecha = ttk.Entry(f_pagos); self.ent_pago_fecha.grid(row=1, column=1)
        self.ent_pago_fecha.insert(0, datetime.now().strftime("%Y-%m-%d"))
        ttk.Label(f_pagos, text="Cuenta/Ref:").grid(row=1, column=2, padx=5)
        self.ent_pago_cuenta = ttk.Entry(f_pagos); self.ent_pago_cuenta.grid(row=1, column=3)
        btn_pagos_f = ttk.Frame(tab_pagos); btn_pagos_f.pack(pady=5)
        ttk.Button(btn_pagos_f, text="✅ REGISTRAR PAGO", command=self.guardar_pago).pack(side="left", padx=5)
        ttk.Button(btn_pagos_f, text="🗑️ ELIMINAR PAGO", command=self.eliminar_pago).pack(side="left", padx=5)
        self.tree_pagos = ttk.Treeview(tab_pagos, columns=("ID", "Cliente", "Método", "Fecha", "Cuenta/Ref"), show='headings')
        for col in self.tree_pagos["columns"]: self.tree_pagos.heading(col, text=col)
        self.tree_pagos.pack(padx=20, pady=10, fill="both", expand=True)

        # --- 5. REPORTES ---
        tab3 = ttk.Frame(notebook); notebook.add(tab3, text="📊 REPORTES")
        btn_rep_frame = ttk.Frame(tab3); btn_rep_frame.pack(pady=20)
        ttk.Button(btn_rep_frame, text="📊 REPORTE SEMANAL", command=self.generar_reporte_semanal).pack(side="left", padx=5)
        ttk.Button(btn_rep_frame, text="📊 REPORTE MENSUAL", command=self.generar_reporte).pack(side="left", padx=5)
        ttk.Button(btn_rep_frame, text="📊 REPORTE GENERAL", command=self.generar_reporte_general).pack(side="left", padx=5)
        self.txt_rep = tk.Text(tab3, height=20, width=80, font=("Courier", 10), bg="#f0f0f0"); self.txt_rep.pack(padx=20, pady=10)

    def actualizar_tablas(self):
        for tree in [self.tree_reg, self.tree_vta, self.tree_promo, self.tree_pagos]:
            for i in tree.get_children(): tree.delete(i)
        
        db_path = os.path.join(self.ruta_base, 'gym_datos.db')
        conn = sqlite3.connect(db_path); c = conn.cursor()
        
        hoy = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        busqueda = f"%{self.ent_buscar.get()}%"
        
        # --- SECCIÓN REGISTROS ---
        c.execute("SELECT * FROM registros WHERE nombre LIKE ? ORDER BY fecha DESC, hora DESC", (busqueda,))
        fecha_actual_reg = None
        for r in c.fetchall():
            if r[4] != fecha_actual_reg:
                self.tree_reg.insert("", "end", values=("---", f"📅 DÍA: {r[4]}", "---", "---", "---", "---", "---", "---"), tags=('separador',))
                fecha_actual_reg = r[4]
            tag = 'activo'; estado = "ACTIVO"
            try:
                vence = datetime.strptime(r[6], "%Y-%m-%d")
                dias = (vence - hoy).days
                if dias < 0: tag, estado = 'vencido', "INACTIVO"
                elif dias <= 3: tag, estado = 'por_vencer', "POR VENCER"
            except: estado = "S/FECHA"
            self.tree_reg.insert("", "end", values=list(r) + [estado], tags=(tag,))

        # --- SECCIÓN VENTAS ---
        c.execute("SELECT * FROM ventas ORDER BY fecha DESC, id DESC")
        fecha_actual_vta = None
        for v in c.fetchall():
            if v[5] != fecha_actual_vta:
                self.tree_vta.insert("", "end", values=("---", f"📅 VENTAS DEL: {v[5]}", "---", "---", "---", "---"), tags=('separador',))
                fecha_actual_vta = v[5]
            
            c_inv = conn.cursor()
            stock_res = c_inv.execute("SELECT cantidad FROM inventario WHERE producto=?", (v[1],)).fetchone()
            tag = 'bajo_stock' if stock_res and stock_res[0] < 5 else ''
            self.tree_vta.insert("", "end", values=v, tags=(tag,))
        
        c.execute("SELECT id, promocion, cliente, monto, inicio, fin FROM promos ORDER BY fin ASC")
        for p in c.fetchall(): self.tree_promo.insert("", "end", values=p)
        c.execute("SELECT * FROM pagos ORDER BY id DESC")
        for pg in c.fetchall(): self.tree_pagos.insert("", "end", values=pg)
        
        # MODIFICACIÓN SOLICITADA: Total General ÚNICAMENTE de Ventas (sin gym)
        c.execute("SELECT SUM(total) FROM ventas")
        tot = c.fetchone()[0] or 0.0
        self.lbl_total_caja.config(text=f"Total ventas general: ${tot:,.2f}")
        conn.close()

    def generar_reporte_detallado(self, dias=None):
        db_path = os.path.join(self.ruta_base, 'gym_datos.db')
        conn = sqlite3.connect(db_path); c = conn.cursor()
        filtro = f"WHERE fecha >= '{(datetime.now() - timedelta(days=dias)).strftime('%Y-%m-%d')}'" if dias else ""
        c.execute(f"SELECT fecha FROM registros {filtro} UNION SELECT fecha FROM ventas {filtro} ORDER BY fecha DESC")
        fechas = [f[0] for f in c.fetchall()]

        reporte_texto = f"{'='*55}\n REPORTE DETALLADO DIARIO - PANTHERS\n{'='*55}\n\n"
        total_p = 0
        for f in fechas:
            c.execute("SELECT SUM(monto) FROM registros WHERE fecha = ?", (f,))
            gym_d = c.fetchone()[0] or 0.0
            c.execute("SELECT producto, SUM(cantidad), SUM(total) FROM ventas WHERE fecha = ? GROUP BY producto", (f,))
            vts_d = c.fetchall()
            tienda_d = sum(v[2] for v in vts_d)
            
            reporte_texto += f"📅 FECHA: {f}\n   🔹 Gym: ${gym_d:,.2f}\n   🔹 Tienda: ${tienda_d:,.2f}\n"
            for v in vts_d: reporte_texto += f"      > {v[0]} (x{v[1]}): ${v[2]:,.2f}\n"
            reporte_texto += f"   TOTAL DÍA: ${gym_d + tienda_d:,.2f}\n{'-'*45}\n"
            total_p += (gym_d + tienda_d)

        reporte_texto += f"\n💰 TOTAL DEL PERIODO: ${total_p:,.2f}"
        self.txt_rep.delete('1.0', tk.END); self.txt_rep.insert(tk.END, reporte_texto)
        self.guardar_archivo_reporte("Reporte_Detallado", reporte_texto)
        conn.close()

    def generar_reporte_semanal(self): self.generar_reporte_detallado(dias=7)
    def generar_reporte(self): self.generar_reporte_detallado(dias=30)
    def generar_reporte_general(self): self.generar_reporte_detallado(dias=None)

    def guardar_archivo_reporte(self, tipo, contenido):
        time_str = datetime.now().strftime('%Y%m%d_%H%M%S')
        with open(os.path.join(self.carpeta_reportes, f"{tipo}_{time_str}.txt"), "w", encoding="utf-8") as f: f.write(contenido)
        os.startfile(self.carpeta_reportes)

    def guardar_pago(self):
        try:
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("INSERT INTO pagos (cliente, metodo, fecha, cuenta) VALUES (?,?,?,?)", (self.ent_pago_cliente.get(), self.combo_metodo.get(), self.ent_pago_fecha.get(), self.ent_pago_cuenta.get()))
            conn.commit(); conn.close(); self.actualizar_tablas()
        except: pass

    def eliminar_pago(self):
        sel = self.tree_pagos.selection()
        if sel:
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("DELETE FROM pagos WHERE id=?", (self.tree_pagos.item(sel)['values'][0],)); conn.commit(); conn.close(); self.actualizar_tablas()

    def eliminar_venta(self):
        sel = self.tree_vta.selection()
        if sel:
            d = self.tree_vta.item(sel)['values']
            if d[0] == "---": return
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("UPDATE inventario SET cantidad = cantidad + ? WHERE producto = ?", (d[3], d[1]))
            c.execute("DELETE FROM ventas WHERE id=?", (d[0],)); conn.commit(); conn.close(); self.actualizar_tablas()

    def guardar_registro(self):
        try:
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("INSERT INTO registros (nombre, tipo, monto, fecha, hora, vencimiento) VALUES (?,?,?,?,?,?)", (self.ent_nombre.get(), self.combo_tipo.get(), float(self.ent_monto.get()), self.ent_fecha_reg.get(), datetime.now().strftime("%H:%M"), self.ent_vence_reg.get()))
            conn.commit(); conn.close(); self.actualizar_tablas(); self.limpiar_campos()
        except: messagebox.showerror("Error", "Datos inválidos")

    def guardar_promo(self):
        try:
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("INSERT INTO promos (promocion, cliente, monto, inicio, fin) VALUES (?,?,?,?,?)", (self.ent_p_nombre.get(), self.ent_p_cliente.get(), float(self.ent_p_monto.get()), self.ent_p_ini.get(), self.ent_p_fin.get()))
            conn.commit(); conn.close(); self.actualizar_tablas()
        except: pass

    def eliminar_promo(self):
        sel = self.tree_promo.selection()
        if sel:
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("DELETE FROM promos WHERE id=?", (self.tree_promo.item(sel)['values'][0],)); conn.commit(); conn.close(); self.actualizar_tablas()

    def actualizar_label_precio(self, event):
        prod = self.combo_prod.get()
        conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
        res = c.execute("SELECT cantidad FROM inventario WHERE producto=?", (prod,)).fetchone()
        self.lbl_p.config(text=f"${self.productos_info[prod]['precio']} (Stock: {res[0] if res else 0})"); conn.close()

    def guardar_venta(self):
        try:
            prod = self.combo_prod.get(); cant = int(self.ent_cant.get())
            fecha_v = self.ent_fecha_vta.get()
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            stock = c.execute("SELECT cantidad FROM inventario WHERE producto=?", (prod,)).fetchone()[0]
            if stock >= cant:
                c.execute("INSERT INTO ventas (producto, precio, cantidad, total, fecha) VALUES (?,?,?,?,?)", (prod, self.productos_info[prod]['precio'], cant, self.productos_info[prod]['precio']*cant, fecha_v))
                c.execute("UPDATE inventario SET cantidad=? WHERE producto=?", (stock-cant, prod))
                conn.commit(); conn.close(); self.actualizar_tablas()
            else: messagebox.showerror("Error", "Sin stock")
        except: pass

    def cerrar_con_reporte(self): self.root.destroy()
    
    def eliminar_registro(self):
        sel = self.tree_reg.selection()
        if sel:
            val = self.tree_reg.item(sel)['values']
            if val[0] == "---": return
            conn = sqlite3.connect(os.path.join(self.ruta_base, 'gym_datos.db')); c = conn.cursor()
            c.execute("DELETE FROM registros WHERE id=?", (val[0],)); conn.commit(); conn.close(); self.actualizar_tablas()

    def editar_registro(self):
        sel = self.tree_reg.selection()
        if sel:
            v = self.tree_reg.item(sel)['values']
            if v[0] == "---": return
            self.ent_nombre.delete(0, tk.END); self.ent_nombre.insert(0, v[1])
            self.combo_tipo.set(v[2]); self.ent_monto.delete(0, tk.END); self.ent_monto.insert(0, v[3])
            self.ent_fecha_reg.delete(0, tk.END); self.ent_fecha_reg.insert(0, v[4])
            self.ent_vence_reg.delete(0, tk.END); self.ent_vence_reg.insert(0, v[6])

    # NUEVAS FUNCIONES DE EDICIÓN
    def editar_venta(self):
        sel = self.tree_vta.selection()
        if sel:
            v = self.tree_vta.item(sel)['values']
            if v[0] == "---": return
            self.combo_prod.set(v[1])
            self.ent_cant.delete(0, tk.END); self.ent_cant.insert(0, v[3])
            self.ent_fecha_vta.delete(0, tk.END); self.ent_fecha_vta.insert(0, v[5])

    def editar_promo(self):
        sel = self.tree_promo.selection()
        if sel:
            p = self.tree_promo.item(sel)['values']
            self.ent_p_nombre.delete(0, tk.END); self.ent_p_nombre.insert(0, p[1])
            self.ent_p_cliente.delete(0, tk.END); self.ent_p_cliente.insert(0, p[2])
            self.ent_p_monto.delete(0, tk.END); self.ent_p_monto.insert(0, p[3])
            self.ent_p_ini.delete(0, tk.END); self.ent_p_ini.insert(0, p[4])
            self.ent_p_fin.delete(0, tk.END); self.ent_p_fin.insert(0, p[5])

    def limpiar_campos(self): self.ent_nombre.delete(0, tk.END); self.ent_monto.delete(0, tk.END)

if __name__ == "__main__":
    root = tk.Tk(); app = GymMaster(root); root.mainloop()