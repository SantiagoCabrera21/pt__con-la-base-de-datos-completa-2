import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, Toplevel, VERTICAL, HORIZONTAL, BOTH, RIGHT, Y, BOTTOM, X, END
from datetime import datetime
import io
import sys
import os
from tkinter import TclError

# Importaciones para ReportLab (generación de PDF)
from reportlab.lib.pagesizes import A4, portrait
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RlImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT
from reportlab.lib.units import mm # Importar mm para medidas en milímetros
from reportlab.pdfgen import canvas # Importar canvas para el cálculo de altura

# Importar tkcalendar para el calendario (asegúrate de instalarlo: pip install tkcalendar)
try:
    from tkcalendar import Calendar
except ImportError:
    messagebox.showwarning("Advertencia", "La librería 'tkcalendar' no está instalada. Algunas funciones de calendario pueden no estar disponibles. Instálela con: pip install tkcalendar")
    Calendar = None # Establecer a None si no está disponible

import pandas as pd # Importar pandas para exportar a Excel
from PIL import Image, ImageTk # Importar para manejo de imágenes

# Function to get the base path for bundled assets (read-only)
def get_bundled_assets_path():
    """Obtiene la ruta base para archivos empaquetados por PyInstaller (solo lectura)."""
    if hasattr(sys, '_MEIPASS'):
        # Estamos en un paquete PyInstaller
        return sys._MEIPASS
    else:
        # Estamos en un entorno de desarrollo
        return os.path.abspath(".")

# Function to get a persistent, user-writable path for data (e.g., database)
def get_persistent_data_path():
    """
    Obtiene una ruta persistente y escribible por el usuario para los datos de la aplicación.
    Si está empaquetado, usa el directorio del ejecutable; de lo contrario, usa el directorio del script.
    """
    if hasattr(sys, '_MEIPASS'):
        # Estamos en un paquete PyInstaller, usa el directorio del ejecutable
        return os.path.dirname(sys.executable)
    else:
        # Estamos en un entorno de desarrollo, usa el directorio del script
        return os.path.abspath(os.path.dirname(__file__))

class Ventas(tk.Frame):
    db_name = "database.db"

    def __init__(self, parent, numero_factura=None):
        super().__init__(parent)
        self.pack(fill="both", expand=True) # Asegura que el frame principal ocupe todo el espacio de la ventana

        # Determinar la ruta de la base de datos (ubicación persistente)
        self.db_path = os.path.join(get_persistent_data_path(), self.db_name)
        print(f"DEBUG: Ruta de la base de datos: {self.db_path}") # Mensaje de depuración

        # Determinar la ruta para los assets empaquetados (ej. imágenes)
        self.bundled_assets_path = get_bundled_assets_path()
        print(f"DEBUG: Ruta de assets empaquetados: {self.bundled_assets_path}")

        # Tamaño original de referencia (1100x650)
        # Usado para calcular los factores de escala al redimensionar
        self.original_width = 1100
        self.original_height = 650

        # Configurar geometría inicial de la ventana principal
        self.master.geometry(f"{self.original_width}x{self.original_height}")
        self.master.minsize(1000, 600) # Establece un tamaño mínimo para la ventana
        self.master.resizable(True, True) # Permite que la ventana sea redimensionable

        # Variable para el número de factura
        self.numero_factura = tk.StringVar()
        if numero_factura:
            self.numero_factura.set(numero_factura)

        # Inicializar document_type_var aquí
        self.document_type_var = tk.StringVar(value="C.C.") # Valor por defecto

        # Inicializar las StringVars para los Entry y Combobox
        self.entry_cliente_var = tk.StringVar()
        self.entry_documento_var = tk.StringVar()
        self.entry_telefono_var = tk.StringVar()
        self.entry_correo_var = tk.StringVar()
        self.entry_cantidad_var = tk.StringVar()
        self.entry_valor_var = tk.StringVar()
        self.entry_nombre_var = tk.StringVar()

        # Cargar la imagen del logo original y sus dimensiones
        self.original_logo_image = None
        self.original_logo_width = 0
        self.original_logo_height = 0
        try:
            # Ruta de la imagen actualizada para incluir la carpeta 'imagenes'
            logo_path = os.path.join(self.bundled_assets_path, "imagenes", "logoferreteriaRyR.png")
            self.original_logo_image = Image.open(logo_path)
            self.original_logo_width, self.original_logo_height = self.original_logo_image.size
        except FileNotFoundError:
            print("Advertencia: 'imagenes/logoferreteriaRyR.png' no encontrado. El logo no se mostrará.")
        except Exception as e:
            print(f"Error al cargar el logo: {e}. El logo no se mostrará.")

        # Asegurarse de que las tablas existan con el esquema correcto ANTES de crear widgets
        self.crear_tablas_si_no_existen()

        # Llama al método para crear los widgets de la interfaz
        self.create_widgets()

        if not numero_factura:
            self.mostrar_numero_factura()
        self.actualizar_reloj()  # Iniciar el reloj para mostrar la hora y fecha

        # Diccionario para almacenar la información original de los widgets
        # Esto es crucial para el redimensionamiento dinámico
        self.widget_info = {}
        # Guardar posiciones y tamaños originales después de crear los widgets
        self.save_original_geometry()

        # Llamada inicial para mostrar el logo si existe, después de guardar la geometría original
        if self.original_logo_image:
            self._update_logo_display()

        # Configurar evento de redimensionamiento para el frame principal (self)
        # Cuando la ventana se redimensiona, este evento se dispara
        self.bind("<Configure>", self.on_window_resize)

        # Cargar los clientes en el combobox al iniciar
        self.cargar_clientes_combobox()

        # Vincular la tecla '*' a la función para abrir la ventana de productos
        self.master.bind("<KeyPress-asterisk>", lambda event: self.abrir_ventana_productos())

        # Bandera para saber si estamos modificando una factura
        self.modifying_invoice = False
        # Almacenar los items originales de la factura para referencia al recargar inventario
        self.original_invoice_items_for_reconciliation = []

    def crear_tablas_si_no_existen(self):
        """Crea las tablas 'inventario', 'ventas' y 'cliente' si no existen, con sus esquemas."""
        conn = None
        try:
            # Usar self.db_path para conectar a la base de datos
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()

            # Tabla inventario (con referencia TEXT UNIQUE)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS inventario (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    referencia TEXT UNIQUE NOT NULL,
                    nombre TEXT NOT NULL,
                    proveedor TEXT,
                    precio REAL NOT NULL,
                    costo REAL NOT NULL,
                    cantidad INTEGER NOT NULL
                )
            """)

            # Tabla ventas (con referencia_producto y pdf BLOB)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS ventas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    factura INTEGER NOT NULL,
                    nombre_articulo TEXT NOT NULL,
                    valor_articulo REAL NOT NULL,
                    cantidad INTEGER NOT NULL,
                    subtotal REAL NOT NULL,
                    fecha NUMERIC,
                    referencia_producto TEXT,
                    pdf BLOB, -- Nueva columna para almacenar el PDF como BLOB
                    cliente_documento TEXT, -- Columna para almacenar el número de documento del cliente
                    cliente_documento_tipo TEXT, -- Nueva columna para almacenar el tipo de documento del cliente
                    metodo_pago TEXT, -- Columna para el método de pago (Efectivo/Transferencia)
                    referencia_transferencia TEXT, -- COLUMNA RESTAURADA: para la referencia de transferencia
                    tipo_transferencia TEXT, -- Columna para el tipo específico de transferencia (Nequi, Bancolombia, Daviplata)
                    FOREIGN KEY(referencia_producto) REFERENCES inventario(referencia)
                )
            """)
            conn.commit()

            # Tabla cliente
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS cliente (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre_cliente TEXT,
                    documento TEXT UNIQUE, -- Almacena el número de documento
                    documento_tipo TEXT, -- Nueva columna para el tipo de documento (C.C., NIT, PAS)
                    telefono TEXT,
                    correo TEXT,
                    fecha_registro NUMERIC
                )
            """)
            conn.commit()

            # Add missing columns if they don't exist
            self._add_column_if_not_exists(cursor, "ventas", "pdf", "BLOB")
            self._add_column_if_not_exists(cursor, "ventas", "cliente_documento", "TEXT")
            self._add_column_if_not_exists(cursor, "cliente", "documento_tipo", "TEXT")
            self._add_column_if_not_exists(cursor, "ventas", "cliente_documento_tipo", "TEXT")
            self._add_column_if_not_exists(cursor, "ventas", "metodo_pago", "TEXT")
            self._add_column_if_not_exists(cursor, "ventas", "referencia_transferencia", "TEXT")
            self._add_column_if_not_exists(cursor, "ventas", "tipo_transferencia", "TEXT")
            conn.commit()

            # Insertar algunos productos de ejemplo si la tabla inventario está vacía
            cursor.execute("SELECT COUNT(*) FROM inventario")
            if cursor.fetchone()[0] == 0:
                productos_ejemplo = [
                    ("00001", "Espatula plastica 4 pulgada", "Proveedor A", 1000, 500, 29),
                    ("00002", "Espatula plastica 5 pulgada", "Proveedor A", 1200, 600, 9),
                    ("00003", "Espatula plastica con mango 4", "Proveedor B", 1200, 650, 19),
                    ("00004", "Espatula metalica 1 pulgada", "Proveedor C", 2800, 1500, 6),
                    ("00005", "Espatula metalica 1.5 pulgada", "Proveedor C", 3500, 1800, 5),
                    ("00006", "Espatula metalica 2 pulgada", "Proveedor D", 4000, 2000, 4),
                    ("00007", "Espatula metalica 3 pulgada", "Proveedor D", 5000, 2500, 4),
                    ("00008", "Espatula metalica 4 pulgada", "Proveedor E", 5500, 2800, 6),
                    ("00009", "Espatula metalica 3 pulgada", "Proveedor E", 6200, 3100, 3),
                    ("00010", "Juego de llaves allen min", "Proveedor F", 7000, 3500, 4),
                    ("00011", "Juego de llaves allen", "Proveedor F", 16000, 8000, 3),
                    ("00012", "Juego de llaves allen gra", "Proveedor G", 21000, 10500, 2),
                    ("00013", "llaves allen forma T", "Proveedor G", 7000, 3500, 9),
                    ("00014", "Juego de llaves allen y to", "Proveedor H", 16000, 8000, 8),
                    ("00015", "Puntos pistola de aire", "Proveedor H", 7000, 3500, 4)
                ]
                cursor.executemany("INSERT INTO inventario (referencia, nombre, proveedor, precio, costo, cantidad) VALUES (?, ?, ?, ?, ?, ?)", productos_ejemplo)
                conn.commit()

        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al crear o inicializar las tablas: {e}")
        finally:
            if conn:
                conn.close()

    def _add_column_if_not_exists(self, cursor, table_name, column_name, column_type):
        """Función auxiliar para añadir una columna a una tabla si no existe."""
        try:
            cursor.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_type}")
        except sqlite3.OperationalError as e:
            if "duplicate column name" not in str(e):
                raise # Re-lanzar si no es el error de "la columna ya existe"

    def create_widgets(self):
        """Crea y posiciona todos los widgets de la interfaz de usuario."""
        # Frame 1 (Cabecera) - Altura aumentada para el logo
        self.frame1 = tk.Frame(self, bg="#C6D9E3")
        self.frame1.place(x=0, y=0, width=1100, height=150) # Altura ajustada

        # Logo Label (si la imagen se cargó correctamente)
        if self.original_logo_image:
            self.logo_label = tk.Label(self.frame1, bg="#C6D9E3")
            # Dimensiones iniciales para el logo (se escalarán dinámicamente)
            initial_logo_display_height = 40
            initial_logo_display_width = int(self.original_logo_width * (initial_logo_display_height / self.original_logo_height))

            # Centrar horizontalmente
            initial_logo_x = (self.original_width - initial_logo_display_width) / 2
            initial_logo_y = 5 # Pequeño padding desde arriba

            self.logo_label.place(x=initial_logo_x, y=initial_logo_y, width=initial_logo_display_width, height=initial_logo_display_height)

            # Ajustar la posición 'y' del título para que esté debajo del logo
            self.titulo = tk.Label(self.frame1, text="Sistema de Ventas", bg="#C6D9E3", font="sans 40 bold")
            self.titulo.place(x=5, y=initial_logo_y + initial_logo_display_height + 5, width=1090, height=90) # 'y' ajustada
        else:
            # Si no hay logo, el título comienza desde arriba
            self.titulo = tk.Label(self.frame1, text="Sistema de Ventas", bg="#C6D9E3", font="sans 40 bold")
            self.titulo.place(x=5, y=0, width=1090, height=90)

        self.reloj = tk.Label(self.frame1, text="", bg="#C6D9E3", font="sans 10 bold")
        self.reloj.place(x=900, y=110, width=180) # Posición ajustada para estar dentro del frame1 más alto

        # Frame 2 (Contenido principal) - Posición 'y' ajustada
        self.frame2 = tk.Frame(self, bg="#C6D9E3")
        self.frame2.place(x=0, y=150, width=1100, height=500) # 'y' ajustada para iniciar después de frame1

        # LabelFrame para información del cliente y artículo
        self.LblFrame = tk.LabelFrame(self.frame2, text="Información del Cliente y Artículo", bg="#C6D9E3", font="sans 10 bold")
        self.LblFrame.place(x=10, y=10, width=1060, height=100)

        # Campos de entrada de texto (Labels y Entries/Combobox)
        self.label_cliente = tk.Label(self.LblFrame, text="Cliente:", bg="#C6D9E3", font="sans 10 bold")
        self.label_cliente.place(x=5, y=10)
        # entry_cliente ahora es un Combobox
        self.entry_cliente = ttk.Combobox(self.LblFrame, textvariable=self.entry_cliente_var, font="sans 10")
        self.entry_cliente.place(x=70, y=10, width=130)
        self.entry_cliente.bind("<<ComboboxSelected>>", self.actualizar_cliente_info)
        self.entry_cliente.bind("<KeyRelease>", self.actualizar_cliente_info) # Permite escribir para filtrar/actualizar

        self.label_documento = tk.Label(self.LblFrame, text="Documento:", bg="#C6D9E3", font="sans 10 bold")
        self.label_documento.place(x=210, y=12)

        # Nuevo Combobox para el tipo de documento
        self.document_type_combobox = ttk.Combobox(self.LblFrame, textvariable=self.document_type_var,
                                                     values=("C.C.", "NIT", "PAS"), state="readonly", font="sans 10")
        self.document_type_combobox.place(x=300, y=10, width=70)
        self.document_type_combobox.set("C.C.") # Asegura que el valor por defecto se muestre

        self.entry_documento = ttk.Combobox(self.LblFrame, textvariable=self.entry_documento_var, font="sans 10", values=["2222222-7"], state="normal")
        self.entry_documento.place(x=380, y=10, width=100)
        self.entry_documento.set("2222222-7")  # valor inicial mostrado

        self.label_telefono = tk.Label(self.LblFrame, text="Teléfono:", bg="#C6D9E3", font="sans 10 bold")
        self.label_telefono.place(x=490, y=12)
        self.entry_telefono = ttk.Entry(self.LblFrame, textvariable=self.entry_telefono_var, font="sans 10")
        self.entry_telefono.place(x=560, y=10, width=120)

        self.label_correo = tk.Label(self.LblFrame, text="Correo:", bg="#C6D9E3", font="sans 10 bold")
        self.label_correo.place(x=695, y=12)
        self.entry_correo = ttk.Entry(self.LblFrame, textvariable=self.entry_correo_var, font="sans 10")
        self.entry_correo.place(x=785, y=10, width=270)

        self.label_numero_factura = tk.Label(self.LblFrame, text="Factura No:", bg="#C6D9E3", font="sans 10 bold")
        self.label_numero_factura.place(x=10, y=42)
        self.entry_numero_factura = ttk.Entry(self.LblFrame, textvariable=self.numero_factura, state="readonly", font="sans 10")
        self.entry_numero_factura.place(x=110, y=40, width=80)

        self.label_nombre = tk.Label(self.LblFrame, text="Artículo:", bg="#C6D9E3", font="sans 10 bold")
        self.label_nombre.place(x=210, y=42)
        self.entry_nombre = ttk.Combobox(self.LblFrame, textvariable=self.entry_nombre_var, font="sans 10")
        self.entry_nombre.place(x=300, y=40, width=150)
        self.entry_nombre.bind("<<ComboboxSelected>>", self.actualizar_precio)
        self.entry_nombre.bind("<KeyRelease>", self.actualizar_precio) # Permite escribir para filtrar/actualizar

        self.label_valor = tk.Label(self.LblFrame, text="Valor:", bg="#C6D9E3", font="sans 10 bold")
        self.label_valor.place(x=470, y=42)
        self.entry_valor = ttk.Entry(self.LblFrame, textvariable=self.entry_valor_var, state="readonly", font="sans 10")
        self.entry_valor.place(x=540, y=40, width=120)

        self.label_cantidad = tk.Label(self.LblFrame, text="Cantidad:", bg="#C6D9E3", font="sans 10 bold")
        self.label_cantidad.place(x=680, y=42)
        self.entry_cantidad = ttk.Entry(self.LblFrame, textvariable=self.entry_cantidad_var, font="sans 10")
        self.entry_cantidad.place(x=770, y=40, width=80)
        # Vincular la tecla Enter al método registrar para el campo de cantidad
        self.entry_cantidad.bind("<Return>", lambda event: self.registrar())

        # Botón circular para "Producto No Registrado"
        self.bg_color = "#3498db"
        self.hover_color = "#2980b9"
        self.canvas_new_product = tk.Canvas(self.LblFrame, width=22, height=22, bg="#C6D9E3", highlightthickness=0)
        self.canvas_new_product.place(x=270, y=40)
        self.circle_shape = self.canvas_new_product.create_oval(2, 2, 20, 20, fill=self.bg_color, outline="")
        self.canvas_new_product.create_text(11, 11, text="+", fill="white", font=("Arial", 12, "bold"))
        self.canvas_new_product.bind("<Enter>", self.on_enter_button)
        self.canvas_new_product.bind("<Leave>", self.on_leave_button)
        self.canvas_new_product.bind("<Button-1>", self.on_click_button)

        # Nuevo botón circular para abrir ventana de productos (fuera de LblFrame para mejor posicionamiento)
        self.canvas_products_button = tk.Canvas(self.frame2, width=22, height=22, bg="#C6D9E3", highlightthickness=0)
        self.canvas_products_button.place(x=50, y=150) # Posición ajustada relativa a frame2
        self.circle_products_shape = self.canvas_products_button.create_oval(2, 2, 20, 20, fill=self.bg_color, outline="")
        self.canvas_products_button.create_text(11, 11, text="...", fill="white", font=("Arial", 12, "bold"))
        self.canvas_products_button.bind("<Enter>", self.on_enter_products_button)
        self.canvas_products_button.bind("<Leave>", self.on_leave_products_button)
        self.canvas_products_button.bind("<Button-1>", self.on_click_products_button)

        # Treeview para mostrar los artículos de la venta
        self.treFrame = tk.Frame(self.frame2, bg="#C6D9E3")
        self.treFrame.place(x=150, y=140, width=800, height=200)

        sy = ttk.Scrollbar(self.treFrame, orient=VERTICAL); sy.pack(side=RIGHT, fill=Y)
        sx = ttk.Scrollbar(self.treFrame, orient=HORIZONTAL); sx.pack(side=BOTTOM, fill=X)

        style = ttk.Style()
        style.configure("Treeview", background="white", foreground="black",
                        rowheight=25, fieldbackground="white", font=('Arial', 10))
        style.configure("Treeview.Heading", font=('Arial', 10, 'bold'))
        style.map('Treeview', background=[('selected', '#347083')])

        self.tree = ttk.Treeview(self.treFrame, columns=("Artículo", "Valor", "Cantidad", "Subtotal", "Referencia"),
                                 show="headings", height=10,
                                 yscrollcommand=sy.set, xscrollcommand=sx.set,
                                 style="Treeview")

        sy.config(command=self.tree.yview)
        sx.config(command=self.tree.xview)

        encabezados = ["Artículo", "Valor", "Cantidad", "Subtotal", "Referencia"]
        anchos = [200, 100, 80, 100, 100]
        for h, a in zip(encabezados, anchos):
            self.tree.heading(h, text=h)
            self.tree.column(h, width=a, anchor="center")

        # Ocultar la columna de Referencia en el Treeview principal si no se desea mostrar
        self.tree.column("Referencia", width=0, stretch=False)
        self.tree.heading("Referencia", text="")

        self.tree.pack(expand=True, fill=BOTH)

        # Label para mostrar el total
        self.label_suma_total = tk.Label(self.frame2, text="Total a pagar: COP 0", bg="#C6D9E3", font="sans 25 bold")
        self.label_suma_total.place(x=360, y=355)

        # LabelFrame para los botones de acción
        self.LblFrame1 = tk.LabelFrame(self.frame2, text="Acciones", bg="#C6D9E3", font="sans 10 bold")
        self.LblFrame1.place(x=10, y=400, width=1060, height=100)

        # Botones
        self.boton_agregar = tk.Button(self.LblFrame1, text="Agregar Artículo", bg="#dddddd",
                                        font=("sans", 10, "bold"), command=self.registrar)
        self.boton_agregar.place(x=30, y=10, width=150, height=50)

        self.boton_eliminar = tk.Button(self.LblFrame1, text="Eliminar Artículo", bg="#dddddd",
                                        font=("sans", 10, "bold"), command=self.eliminar_articulo)
        self.boton_eliminar.place(x=190, y=10, width=150, height=50)

        self.boton_pagar = tk.Button(self.LblFrame1, text="Pagar", bg="#dddddd",
                                        font=("sans", 10, "bold"), command=self.abrir_ventana_pago)
        self.boton_pagar.place(x=345, y=10, width=160, height=50)

        self.boton_ver_facturas = tk.Button(self.LblFrame1, text="Ver Facturas", bg="#dddddd",
                                             font=("sans", 10, "bold"), command=self.abrir_ventana_facturas)
        self.boton_ver_facturas.place(x=520, y=10, width=160, height=50)

        self.boton_siguiente = tk.Button(self.LblFrame1, text="Nueva Venta", bg="#dddddd",
                                             font=("sans", 10, "bold"), command=self.nueva_ventana_venta)
        self.boton_siguiente.place(x=695, y=10, width=160, height=50)

        self.boton_excel = tk.Button(self.LblFrame1, text="Excel", bg="#4CAF50", fg="white",
                                        font=("sans", 10, "bold"), command=self.exportar_ventas_a_excel)
        self.boton_excel.place(x=870, y=10, width=160, height=50)

        # Inicializar la referencia del producto actual
        self._current_product_ref = None
        # Cargar los productos en el combobox al iniciar
        self.cargar_productos_combobox()

    def save_original_geometry(self):
        """
        Guarda la geometría inicial (posición, tamaño) y el tamaño de la fuente de los widgets clave.
        Esto se hace una vez al inicio para tener una referencia para el escalado.
        """
        # Se llama después de create_widgets() para asegurar que los widgets ya existen

        # Almacenar información para Frame 1 y Frame 2
        self.widget_info['frame1'] = self._get_widget_info(self.frame1)
        self.widget_info['frame2'] = self._get_widget_info(self.frame2)

        # Almacenar información para el logo si existe
        if hasattr(self, 'logo_label'):
            self.widget_info['logo_label'] = self._get_widget_info(self.logo_label)
            # También almacenar las dimensiones originales de la imagen para escalado proporcional
            self.widget_info['logo_label']['original_image_width'] = self.original_logo_width
            self.widget_info['logo_label']['original_image_height'] = self.original_logo_height

        # Almacenar información para el título y el reloj
        self.widget_info['titulo'] = self._get_widget_info(self.titulo)
        self.widget_info['reloj'] = self._get_widget_info(self.reloj)

        # Almacenar información para LblFrame y sus hijos
        self.widget_info['LblFrame'] = self._get_widget_info(self.LblFrame)
        self.widget_info['label_cliente'] = self._get_widget_info(self.label_cliente)
        self.widget_info['entry_cliente'] = self._get_widget_info(self.entry_cliente)
        self.widget_info['label_documento'] = self._get_widget_info(self.label_documento)
        self.widget_info['document_type_combobox'] = self._get_widget_info(self.document_type_combobox)
        self.widget_info['entry_documento'] = self._get_widget_info(self.entry_documento)
        self.widget_info['label_telefono'] = self._get_widget_info(self.label_telefono)
        self.widget_info['entry_telefono'] = self._get_widget_info(self.entry_telefono)
        self.widget_info['label_correo'] = self._get_widget_info(self.label_correo)
        self.widget_info['entry_correo'] = self._get_widget_info(self.entry_correo)
        self.widget_info['label_numero_factura'] = self._get_widget_info(self.label_numero_factura)
        self.widget_info['entry_numero_factura'] = self._get_widget_info(self.entry_numero_factura)
        self.widget_info['label_nombre'] = self._get_widget_info(self.label_nombre)
        self.widget_info['entry_nombre'] = self._get_widget_info(self.entry_nombre)
        self.widget_info['label_valor'] = self._get_widget_info(self.label_valor)
        self.widget_info['entry_valor'] = self._get_widget_info(self.entry_valor)
        self.widget_info['label_cantidad'] = self._get_widget_info(self.label_cantidad)
        self.widget_info['entry_cantidad'] = self._get_widget_info(self.entry_cantidad)
        self.widget_info['canvas_new_product'] = self._get_widget_info(self.canvas_new_product)

        # Hijos directos de Frame2 (botones, treeview, etiqueta de total)
        self.widget_info['canvas_products_button'] = self._get_widget_info(self.canvas_products_button)
        self.widget_info['treFrame'] = self._get_widget_info(self.treFrame)
        self.widget_info['label_suma_total'] = self._get_widget_info(self.label_suma_total)
        self.widget_info['LblFrame1'] = self._get_widget_info(self.LblFrame1)

        # Hijos de LblFrame1 (botones)
        self.widget_info['boton_agregar'] = self._get_widget_info(self.boton_agregar)
        self.widget_info['boton_eliminar'] = self._get_widget_info(self.boton_eliminar)
        self.widget_info['boton_pagar'] = self._get_widget_info(self.boton_pagar)
        self.widget_info['boton_ver_facturas'] = self._get_widget_info(self.boton_ver_facturas)
        self.widget_info['boton_siguiente'] = self._get_widget_info(self.boton_siguiente)
        self.widget_info['boton_excel'] = self._get_widget_info(self.boton_excel)

    def _get_widget_info(self, widget):
        """
        Función auxiliar para obtener la información de posicionamiento (.place) y el tamaño de la fuente
        de un widget, si aplica.
        """
        info = {}
        place_info = widget.place_info()

        info['x'] = float(place_info.get('x', 0))
        info['y'] = float(place_info.get('y', 0))

        # Almacenar el ancho y alto solo si fueron explícitamente establecidos por .place()
        # y si no son cadenas vacías.
        width_val = place_info.get('width')
        info['width'] = float(width_val) if width_val and width_val.strip() else None

        height_val = place_info.get('height')
        info['height'] = float(height_val) if height_val and height_val.strip() else None

        # Intentar obtener la configuración de la fuente si el widget la tiene
        try:
            font_config = widget.cget('font')
            if isinstance(font_config, str):
                # Parsear la cadena de la fuente (ej. "sans 10 bold")
                parts = font_config.split()
                if len(parts) >= 2 and parts[1].isdigit():
                    info['font_family'] = parts[0]
                    info['font_size'] = int(parts[1])
                    info['font_weight'] = ' '.join(parts[2:]) if len(parts) > 2 else ''
                else:
                    info['font_size'] = None # No se pudo parsear, no escalar la fuente
            elif isinstance(font_config, tuple):
                # Si la fuente es una tupla (ej. ("Arial", 12, "bold"))
                info['font_family'] = font_config[0]
                info['font_size'] = font_config[1]
                info['font_weight'] = font_config[2] if len(font_config) > 2 else ''
            else:
                info['font_size'] = None # No es un objeto de fuente reconocible
        except TclError:
            info['font_size'] = None # El widget no tiene una opción 'font'

        return info

    def actualizar_reloj(self):
        """Actualiza el reloj cada segundo para mostrar la hora y fecha actuales."""
        ahora = datetime.now()
        texto_reloj = ahora.strftime("%H:%M:%S\n%d/%m/%Y")
        self.reloj.config(text=texto_reloj)
        self.after(1000, self.actualizar_reloj)

    def on_window_resize(self, event):
        """
        Ajusta todos los widgets cuando la ventana cambia de tamaño.
        Calcula factores de escala independientes para ancho y alto para "moldear" la interfaz.
        """
        # Solo procesar el evento si proviene del frame principal (self)
        if event.widget == self:
            new_width = event.width
            new_height = event.height

            # Calcula los factores de escala para el ancho y el alto
            # Estos factores se usarán para escalar proporcionalmente todos los elementos
            width_scale = new_width / self.original_width
            height_scale = new_height / self.original_height

            # Aplica el escalado a los frames principales (frame1 y frame2)
            # Usa la altura original de frame1 de widget_info para el escalado
            new_frame1_height = self.widget_info['frame1']['height'] * height_scale
            self.frame1.place_configure(
                x=0, y=0,
                width=new_width,
                height=new_frame1_height
            )
            self.frame2.place_configure(
                x=0,
                y=new_frame1_height, # frame2 comienza justo después del frame1 escalado
                width=new_width,
                height=new_height - new_frame1_height # frame2 ocupa el resto de la altura
            )

            # Actualiza la visualización del logo si existe, basada en las nuevas escalas
            if hasattr(self, 'logo_label'):
                self._update_logo_display(width_scale, height_scale)

            # Aplica el redimensionamiento a todos los demás widgets
            self.resize_all_widgets(width_scale, height_scale)

    def _update_logo_display(self, width_scale=1.0, height_scale=1.0):
        """
        Redimensiona la imagen del logo y actualiza su visualización y posición.
        """
        if hasattr(self, 'logo_label') and self.original_logo_image:
            # Calcula las nuevas dimensiones para la imagen basándose en las escalas de la ventana
            new_logo_width = int(self.widget_info['logo_label']['original_image_width'] * width_scale)
            new_logo_height = int(self.widget_info['logo_label']['original_image_height'] * height_scale)

            # Asegura que las dimensiones sean al menos 1 para evitar errores
            new_logo_width = max(1, new_logo_width)
            new_logo_height = max(1, new_logo_height)

            # Redimensiona la imagen original usando un filtro de alta calidad
            resized_image = self.original_logo_image.resize((new_logo_width, new_logo_height), Image.Resampling.LANCZOS)
            self.logo_photo = ImageTk.PhotoImage(resized_image)
            self.logo_label.config(image=self.logo_photo)

            # Recalcula la posición para centrar el logo horizontalmente
            centered_x = (self.frame1.winfo_width() - new_logo_width) / 2
            # Usa la posición 'y' original escalada para la posición vertical
            new_y = self.widget_info['logo_label']['y'] * height_scale

            self.logo_label.place_configure(x=centered_x, y=new_y, width=new_logo_width, height=new_logo_height)

    def resize_all_widgets(self, width_scale, height_scale):
        """
        Itera sobre todos los widgets guardados y ajusta su posición, tamaño y fuente
        según los factores de escala de ancho y alto.
        """
        for widget_name, original_info in self.widget_info.items():
            widget = getattr(self, widget_name, None)
            if widget:
                # Omitir los frames principales y el logo, ya que se manejan directamente
                if widget_name in ['frame1', 'frame2', 'logo_label']:
                    continue

                # Calcula las nuevas posiciones X e Y
                new_x = original_info['x'] * width_scale
                new_y = original_info['y'] * height_scale

                place_args = {'x': new_x, 'y': new_y}

                # Si el widget tenía un ancho y alto explícitos, escalarlos
                if original_info['width'] is not None:
                    place_args['width'] = original_info['width'] * width_scale
                if original_info['height'] is not None:
                    place_args['height'] = original_info['height'] * height_scale

                # Aplica la nueva geometría al widget
                widget.place_configure(**place_args)

                # Escalar el tamaño de la fuente si está disponible
                if original_info['font_size'] is not None:
                    # El tamaño de la fuente se escala principalmente con el ancho para mantener la legibilidad
                    new_font_size = max(1, int(original_info['font_size'] * width_scale))
                    font_family = original_info.get('font_family', 'sans')
                    font_weight = original_info.get('font_weight', '')
                    try:
                        widget.config(font=(font_family, new_font_size, font_weight))
                    except TclError:
                        # Algunos widgets (como Combobox o Treeview) pueden no tener una configuración de 'font' directa
                        # para sus elementos internos, o la manejan de forma diferente.
                        pass

        # Manejo especial para los anchos de columna del Treeview
        if hasattr(self, 'tree'):
            encabezados = ["Artículo", "Valor", "Cantidad", "Subtotal", "Referencia"]
            # Anchos originales de las columnas del Treeview
            original_col_widths = [200, 100, 80, 100, 100]
            for i, h in enumerate(encabezados):
                if h == "Referencia":
                    # La columna de referencia se mantiene oculta
                    self.tree.column(h, width=0, stretch=False)
                else:
                    # Las demás columnas se escalan con el factor de ancho
                    self.tree.column(h, width=int(original_col_widths[i] * width_scale), anchor="center")

    def on_enter_button(self, event):
        """Cambia el color del botón al pasar el ratón por encima."""
        self.canvas_new_product.itemconfig(self.circle_shape, fill=self.hover_color)

    def on_leave_button(self, event):
        """Restaura el color del botón al quitar el ratón."""
        self.canvas_new_product.itemconfig(self.circle_shape, fill=self.bg_color)

    def on_click_button(self, event):
        """Maneja el clic en el botón circular para abrir la ventana de producto no registrado."""
        self.abrir_ventana_producto_no_registrado()

    def on_enter_products_button(self, event):
        """Cambia el color del botón de productos al pasar el ratón por encima."""
        self.canvas_products_button.itemconfig(self.circle_products_shape, fill=self.hover_color)

    def on_leave_products_button(self, event):
        """Restaura el color del botón de productos al quitar el ratón."""
        self.canvas_products_button.itemconfig(self.circle_products_shape, fill=self.bg_color)

    def on_click_products_button(self, event):
        """Maneja el clic en el botón circular para abrir la ventana de inventario de productos."""
        self.abrir_ventana_productos()

    def abrir_ventana_producto_no_registrado(self):
        """Abre una ventana para agregar un producto no registrado en el inventario directamente a la venta."""
        vp = Toplevel(self)
        vp.title("Producto No Registrado")
        vp.geometry("400x300")
        vp.config(bg="#C6D9E3")
        vp.resizable(False, False) # Esta ventana modal no es redimensionable
        vp.grab_set() # Hace la ventana modal (bloquea la interacción con la ventana principal)
        vp.focus_set() # Le da el foco a la ventana

        # Título de la ventana modal
        tk.Label(vp, text="Agregar producto no registrado", bg="#C6D9E3",
                 font=("sans", 16, "bold")).pack(pady=10)

        # Frame para los campos de entrada
        frame_campos = tk.Frame(vp, bg="#C6D9E3")
        frame_campos.pack(pady=20)

        # Campos del producto (nombre, cantidad, precio)
        tk.Label(frame_campos, text="Producto:", bg="#C6D9E3", font="sans 12 bold").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        entry_producto = tk.Entry(frame_campos, font="sans 12")
        entry_producto.grid(row=0, column=1, padx=5, pady=5)

        tk.Label(frame_campos, text="Cantidad:", bg="#C6D9E3", font="sans 12 bold").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        entry_cantidad = tk.Entry(frame_campos, font="sans 12")
        entry_cantidad.grid(row=1, column=1, padx=5, pady=5)

        tk.Label(frame_campos, text="Precio:", bg="#C6D9E3", font="sans 12 bold").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        entry_precio = tk.Entry(frame_campos, font="sans 12")
        entry_precio.grid(row=2, column=1, padx=5, pady=5)

        # Frame para los botones de acción
        frame_botones = tk.Frame(vp, bg="#C6D9E3")
        frame_botones.pack(pady=20)

        def agregar_producto():
            """Agrega el producto no registrado a la venta actual en el Treeview y al inventario."""
            # Validar el límite de 100 productos
            if len(self.tree.get_children()) >= 100:
                messagebox.showwarning("Límite de Productos", "No se pueden agregar más de 100 productos a una sola venta.")
                vp.destroy() # Cerrar la ventana modal
                return

            producto = entry_producto.get().strip()
            cantidad = entry_cantidad.get().strip()
            precio = entry_precio.get().strip()

            if not (producto and cantidad and precio):
                messagebox.showerror("Error", "Debe completar todos los campos")
                return

            try:
                cant_i = int(cantidad)
                pr = float(precio)
                subtotal = cant_i * pr

                conn = None
                try:
                    conn = sqlite3.connect(self.db_path)
                    c = conn.cursor()

                    # Check if product already exists in inventory by name
                    c.execute("SELECT referencia FROM inventario WHERE nombre = ?", (producto,))
                    existing_product = c.fetchone()

                    if not existing_product:
                        # Generate a unique reference for the unregistered product
                        # Using a timestamp to ensure uniqueness
                        unique_ref = f"UNREG-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"

                        # Insert into inventory with the specified quantity
                        # Fill 'proveedor' with "N/A" and 'costo' with 0.0 as default values
                        c.execute(
                            "INSERT INTO inventario (referencia, nombre, proveedor, precio, costo, cantidad) VALUES (?, ?, ?, ?, ?, ?)",
                            (unique_ref, producto, "N/A", pr, 0.0, cant_i) # Quantity is now cant_i
                        )
                        conn.commit()
                        messagebox.showinfo("Inventario Actualizado", f"Producto '{producto}' agregado al inventario con cantidad {cant_i}.")
                    else:
                        # If product exists, use its reference
                        unique_ref = existing_product[0]
                        messagebox.showinfo("Inventario", f"Producto '{producto}' ya existe en inventario.")

                    # Insert into the current sale's Treeview
                    self.tree.insert("", "end", values=(producto, f"{pr:.0f}", cant_i, f"{subtotal:.0f}", unique_ref))

                    # Update the total of the sale
                    self.actualizar_total()

                    # Close the modal window
                    self.cargar_productos_combobox() # Recargar el combobox de productos
                    vp.destroy()

                except sqlite3.IntegrityError as e:
                    messagebox.showerror("Error de BD", f"Error de integridad al agregar producto al inventario: {e}\nEs posible que la referencia ya exista.")
                    if conn:
                        conn.rollback()
                except sqlite3.Error as e:
                    messagebox.showerror("Error de BD", f"Error de base de datos al agregar producto al inventario: {e}")
                    if conn:
                        conn.rollback()
                finally:
                    if conn:
                        conn.close()

            except ValueError:
                messagebox.showerror("Error", "Cantidad y precio deben ser números válidos")
            except Exception as e:
                messagebox.showerror("Error", f"Ocurrió un error inesperado al agregar el artículo: {e}")

        # Botones de la ventana modal
        tk.Button(frame_botones, text="Agregar", bg="#dddddd", font="sans 12 bold",
                  command=agregar_producto).grid(row=0, column=0, padx=10)

        tk.Button(frame_botones, text="Cancelar", bg="#dddddd", font="sans 12 bold",
                  command=vp.destroy).grid(row=0, column=1, padx=10)

        # Etiqueta para el costo (opcional, solo informativa)
        tk.Label(vp, text="Costo:", bg="#C6D9E3", font="sans 12 bold").pack(pady=5)

    def abrir_ventana_productos(self):
        """Abre una nueva ventana para mostrar la lista de productos del inventario y permitir agregarlos a la venta."""
        vp = Toplevel(self)
        vp.title("Inventario de Productos")
        vp.geometry("800x500")
        vp.config(bg="#C6D9E3")
        vp.resizable(True, True) # Esta ventana de inventario es redimensionable
        vp.grab_set() # Hace la ventana modal
        vp.focus_set() # Le da el foco a la ventana

        # Vincular la tecla '-' para cerrar la ventana de productos
        vp.bind("<KeyPress-minus>", lambda event: vp.destroy())

        # Título de la ventana
        tk.Label(vp, text="Inventario de Productos", bg="#C6D9E3", font=("sans", 20, "bold")).pack(pady=10)

        # Frame para la barra de búsqueda
        frame_busqueda = tk.Frame(vp, bg="#C6D9E3")
        frame_busqueda.pack(pady=5, fill="x", padx=10)

        tk.Label(frame_busqueda, text="Buscar:", bg="#C6D9E3", font="sans 12 bold").pack(side="left", padx=5)
        entry_buscar = ttk.Entry(frame_busqueda, font="sans 12")
        entry_buscar.pack(side="left", fill="x", expand=True, padx=5)

        # Frame para el Treeview del inventario
        tf = tk.Frame(vp, bg="#C6D9E3")
        tf.pack(pady=10, fill="both", expand=True, padx=10)

        sy = ttk.Scrollbar(tf, orient=VERTICAL); sy.pack(side=RIGHT, fill=Y)
        sx = ttk.Scrollbar(tf, orient=HORIZONTAL); sx.pack(side=BOTTOM, fill=X)

        style = ttk.Style()
        style.configure("Treeview", background="white", foreground="black",
                                rowheight=25, fieldbackground="white", font=('Arial', 10))
        style.configure("Treeview.Heading", font=('Arial', 10, 'bold'))
        style.map('Treeview', background=[('selected', '#347083')])

        tree_inventario = ttk.Treeview(tf, columns=("Referencia", "Nombre", "Precio", "Cantidad"),
                                         show="headings", height=10,
                                         yscrollcommand=sy.set, xscrollcommand=sx.set,
                                         style="Treeview")

        sy.config(command=tree_inventario.yview)
        sx.config(command=tree_inventario.xview)

        encabezados = ["Referencia", "Nombre", "Precio", "Cantidad"]
        anchos = [100, 250, 100, 80] # Anchos iniciales para las columnas
        for h, a in zip(encabezados, anchos):
            tree_inventario.heading(h, text=h)
            tree_inventario.column(h, width=a, anchor="center")

        tree_inventario.pack(expand=True, fill=BOTH)

        self.cargar_inventario_productos_en_ventana(tree_inventario) # Carga los productos en este Treeview

        def filtrar_productos(event=None):
            """Filtra los productos en el Treeview del inventario según el texto de búsqueda."""
            busqueda = entry_buscar.get().lower()
            for item in tree_inventario.get_children():
                tree_inventario.delete(item) # Limpiar el treeview antes de mostrar los resultados filtrados

            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            # Buscar productos por referencia o nombre
            c.execute("SELECT referencia, nombre, precio, cantidad FROM inventario WHERE LOWER(referencia) LIKE ? OR LOWER(nombre) LIKE ?", (f"%{busqueda}%", f"%{busqueda}%"))
            for row in c.fetchall():
                tree_inventario.insert("", "end", values=row)
            conn.close()

        entry_buscar.bind("<KeyRelease>", filtrar_productos) # Vincula la función de filtro a la pulsación de teclas

        # Frame para la cantidad a agregar y el botón
        frame_agregar = tk.Frame(vp, bg="#C6D9E3")
        frame_agregar.pack(pady=10, fill="x", padx=10)

        tk.Label(frame_agregar, text="Cantidad a agregar:", bg="#C6D9E3", font="sans 12 bold").pack(side="left", padx=5)
        entry_cantidad_agregar = tk.Entry(frame_agregar, font="sans 12", width=10)
        entry_cantidad_agregar.pack(side="left", padx=5)

        def agregar_seleccion_a_venta():
            """Agrega el producto seleccionado del inventario a la venta principal."""
            seleccionado = tree_inventario.selection()
            if not seleccionado:
                messagebox.showwarning("Advertencia", "Seleccione un producto del inventario para agregar.")
                return

            # Validar el límite de 100 productos
            if len(self.tree.get_children()) >= 100:
                messagebox.showwarning("Límite de Productos", "No se pueden agregar más de 100 productos a una sola venta.")
                return

            item_values = tree_inventario.item(seleccionado, "values")
            # item_values: (Referencia, Nombre, Precio, Cantidad_en_inventario)
            prod_referencia = item_values[0]
            prod_nombre = item_values[1]
            prod_precio = item_values[2]
            cant_disponible = item_values[3]

            cantidad_str = entry_cantidad_agregar.get()
            if not cantidad_str.isdigit() or int(cantidad_str) <= 0:
                messagebox.showerror("Error", "Ingrese una cantidad válida (número entero positivo).")
                return

            cantidad_a_agregar = int(cantidad_str)

            # Verificar cantidad en inventario antes de agregar
            conn = None
            try:
                conn = sqlite3.connect(self.db_path) # Usar self.db_path
                c = conn.cursor()
                if not self.verificar_cantidad(prod_referencia, cantidad_a_agregar, conn, c):
                    messagebox.showerror("Error", f"Cantidad insuficiente de {prod_nombre}. Disponible: {cant_disponible}")
                    return

                # Descontar la cantidad del inventario
                c.execute("UPDATE inventario SET cantidad = cantidad - ? WHERE referencia = ?", (cantidad_a_agregar, prod_referencia))
                conn.commit()
            except sqlite3.Error as e:
                messagebox.showerror("Error de BD", f"Error al actualizar inventario: {e}")
                return
            finally:
                if conn:
                    conn.close()

            # Agrega el producto a la venta principal (Treeview)
            subtotal = cantidad_a_agregar * float(prod_precio)
            self.tree.insert("", "end", values=(prod_nombre, f"{float(prod_precio):.0f}", cantidad_a_agregar, f"{subtotal:.0f}", prod_referencia))
            self.actualizar_total() # Actualiza el total de la venta

            # Limpiar el campo de cantidad en la ventana de productos
            entry_cantidad_agregar.delete(0, END)
            messagebox.showinfo("Éxito", f"{cantidad_a_agregar} unidades de {prod_nombre} agregadas a la venta.")

            # Actualizar el Treeview del inventario en la ventana de productos para reflejar el cambio de stock
            self.cargar_inventario_productos_en_ventana(tree_inventario)

        tk.Button(frame_agregar, text="Agregar al Carrito", command=agregar_seleccion_a_venta, bg="#dddddd", font="sans 10 bold").pack(side="left", padx=10)
        # Botón "Cerrar" movido al lado de "Agregar al Carrito"
        tk.Button(frame_agregar, text="Cerrar", command=vp.destroy, bg="#dddddd", font="sans 10 bold").pack(side="left", padx=10)

        # Vincular la tecla Enter en el Treeview del inventario
        def on_tree_inventario_enter(event):
            selected_item = tree_inventario.selection()
            if selected_item:
                entry_cantidad_agregar.delete(0, END)
                entry_cantidad_agregar.insert(0, "1") # Set quantity to 1
                agregar_seleccion_a_venta()
                vp.destroy() # Close the product window after adding

        tree_inventario.bind("<Return>", on_tree_inventario_enter)

    def cargar_inventario_productos_en_ventana(self, tree_inventario):
        """Carga los productos del inventario en el Treeview de la ventana de productos."""
        for item in tree_inventario.get_children():
            tree_inventario.delete(item) # Limpiar el treeview existente

        conn = None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            # Seleccionar referencia, nombre, precio y cantidad del inventario
            c.execute("SELECT referencia, nombre, precio, cantidad FROM inventario ORDER BY nombre")
            productos = c.fetchall()
            for row in productos:
                tree_inventario.insert("", "end", values=row)
        except sqlite3.Error as e:
            messagebox.showerror("Error", f"Error al cargar productos del inventario: {e}")
        finally:
            if conn:
                conn.close()


    def cargar_productos_combobox(self):
        """Carga los nombres de los productos en el Combobox de la ventana principal."""
        conn = None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            c.execute("SELECT nombre FROM inventario ORDER BY nombre")
            productos = c.fetchall()
            self.entry_nombre["values"] = [p[0] for p in productos]
        except sqlite3.Error as e:
            print("Error al cargar productos en combobox:", e)
        finally:
            if conn:
                conn.close()

    def cargar_clientes_combobox(self):
        """Carga los nombres de los clientes en el Combobox de la ventana principal, incluyendo 'Cliente Final'."""
        conn = None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            c.execute("SELECT nombre_cliente FROM cliente ORDER BY nombre_cliente")
            clientes = [p[0] for p in c.fetchall()]

            # Asegurarse de que "Cliente Final" esté siempre en la lista
            if "Cliente Final" not in clientes:
                clientes.insert(0, "Cliente Final") # Insertar al principio

            self.entry_cliente["values"] = clientes
        except sqlite3.Error as e:
            print("Error al cargar clientes en combobox:", e)
        finally:
            if conn:
                conn.close()

    def actualizar_cliente_info(self, event):
        """
        Actualiza los campos de documento, teléfono y correo cuando se selecciona un cliente
        del combobox o se escribe en él.
        """
        nombre_cliente = self.entry_cliente.get()

        if nombre_cliente == "Cliente Final":
            self.entry_documento_var.set("")
            self.entry_telefono_var.set("")
            self.entry_correo_var.set("")
            self.document_type_var.set("C.C.") # Resetear a C.C.
            return

        conn = None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            c.execute("SELECT documento, documento_tipo, telefono, correo FROM cliente WHERE nombre_cliente = ?", (nombre_cliente,))
            resultado = c.fetchone()

            if resultado:
                documento, documento_tipo, telefono, correo = resultado
                self.entry_documento_var.set(documento if documento else "")
                self.document_type_var.set(documento_tipo if documento_tipo else "C.C.")
                self.entry_telefono_var.set(telefono if telefono else "")
                self.entry_correo_var.set(correo if correo else "")
            else:
                # Si el cliente no se encuentra (por ejemplo, si se escribe un nuevo nombre)
                self.entry_documento_var.set("")
                self.entry_telefono_var.set("")
                self.entry_correo_var.set("")
                self.document_type_var.set("C.C.") # Resetear a C.C.
        except sqlite3.Error as e:
            messagebox.showerror("Error", f"Error al obtener información del cliente: {e}")
        finally:
            if conn:
                conn.close()

    def actualizar_precio(self, event):
        """Actualiza el campo de valor y la referencia del producto cuando se selecciona un artículo del combobox."""
        nombre = self.entry_nombre.get()
        conn = None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            # Obtener precio y referencia del producto seleccionado
            c.execute("SELECT precio, referencia FROM inventario WHERE nombre = ?", (nombre,))
            resultado = c.fetchone()
            if resultado:
                precio, referencia = resultado
                self.entry_valor.config(state="normal") # Habilitar para escribir
                self.entry_valor.delete(0, END)
                self.entry_valor.insert(0, precio)
                self.entry_valor.config(state="readonly") # Deshabilitar para proteger el valor
                # Almacenar la referencia del producto seleccionado (útil para el registro de venta)
                self._current_product_ref = referencia
            else:
                self.entry_valor.config(state="normal")
                self.entry_valor.delete(0, END)
                self.entry_valor.insert(0, "Precio no disponible")
                self._current_product_ref = None # Resetear la referencia si no se encuentra el producto
        except sqlite3.Error as e:
            messagebox.showerror("Error", f"Error al obtener precio: {e}")
        finally:
            if conn:
                conn.close()

    def actualizar_total(self):
        """Calcula y actualiza el total a pagar sumando los subtotales de los artículos en el Treeview."""
        total = sum(float(self.tree.item(c, "values")[3]) for c in self.tree.get_children())
        self.label_suma_total.config(text=f"Total a pagar: COP {total:.0f}")

    def registrar(self):
        """
        Registra un artículo en el Treeview de la venta actual.
        Si el artículo no está en el inventario y se escribe su nombre, lo auto-registra.
        Verifica que la cantidad sea suficiente para productos existentes.
        También valida que no se exceda el límite de 100 productos por venta.
        """
        print(f"DEBUG: registrar llamado. Artículos actuales en el Treeview: {len(self.tree.get_children())}")

        # Validar el límite de 100 productos
        if len(self.tree.get_children()) >= 100:
            messagebox.showwarning("Límite de Productos", "No se pueden agregar más de 100 productos a una sola venta.")
            print("DEBUG: Límite de 100 productos alcanzado.")
            return

        prod_nombre = self.entry_nombre.get().strip()
        precio_str = self.entry_valor.get().strip()
        cant_str = self.entry_cantidad.get().strip()

        print(f"DEBUG: Valores de entrada - Nombre: '{prod_nombre}', Precio: '{precio_str}', Cantidad: '{cant_str}'")

        if not (prod_nombre and precio_str and cant_str):
            messagebox.showerror("Error", "Debe completar todos los campos (Artículo, Valor, Cantidad).")
            print("DEBUG: Campos incompletos.")
            return

        try:
            cant_i = int(cant_str)
            pr = float(precio_str)
            subtotal = cant_i * pr

            prod_referencia = getattr(self, '_current_product_ref', None)
            print(f"DEBUG: prod_referencia inicial: {prod_referencia}")

            conn = None
            try:
                conn = sqlite3.connect(self.db_path)
                c = conn.cursor()

                # Si la referencia del producto no está establecida (no se seleccionó del combobox)
                if prod_referencia is None:
                    # Intentar encontrar el producto por nombre en el inventario
                    c.execute("SELECT referencia, precio FROM inventario WHERE nombre = ?", (prod_nombre,))
                    existing_product_in_inventory = c.fetchone()

                    if existing_product_in_inventory:
                        # Si se encuentra, usar su referencia y precio
                        prod_referencia = existing_product_in_inventory[0]
                        pr = existing_product_in_inventory[1] # Usar el precio del inventario para consistencia
                        subtotal = cant_i * pr
                        messagebox.showinfo("Producto Existente", f"Artículo '{prod_nombre}' ya existe en el inventario. Usando su precio y referencia.")
                        print(f"DEBUG: Producto existente encontrado en inventario: {prod_referencia}")
                    else:
                        # Producto no encontrado, auto-registarlo en el inventario
                        unique_ref = f"AUTO-UNREG-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
                        # Rellenar 'proveedor' con "XXX", 'costo' con 0.0, y 'cantidad' con 0
                        # La cantidad inicial en inventario para un producto auto-registrado es 0
                        # ya que no se espera que tenga stock físico inicialmente.
                        c.execute(
                            "INSERT INTO inventario (referencia, nombre, proveedor, precio, costo, cantidad) VALUES (?, ?, ?, ?, ?, ?)",
                            (unique_ref, prod_nombre, "XXX", pr, 0.0, 0) # Cantidad inicial en inventario es 0
                        )
                        conn.commit()
                        prod_referencia = unique_ref
                        messagebox.showinfo("Producto Auto-Registrado", f"Artículo '{prod_nombre}' auto-registrado en inventario con referencia '{prod_referencia}'.")
                        print(f"DEBUG: Producto nuevo auto-registrado: {prod_referencia}")

                # En este punto, prod_referencia debería ser válida (existente o recién creada).

                # Verificar la cantidad solo para productos que no son auto-registrados
                # Para los auto-registrados, su cantidad en inventario es 0, y se asume que se venden "directo"
                if not prod_referencia.startswith("AUTO-UNREG-"):
                    if not self.verificar_cantidad(prod_referencia, cant_i, conn, c):
                        messagebox.showerror("Error", f"Cantidad insuficiente de '{prod_nombre}' en inventario.")
                        print(f"DEBUG: Cantidad insuficiente para {prod_nombre}.")
                        return

                # Almacenar el número inicial de elementos en el Treeview para verificación
                initial_tree_items = len(self.tree.get_children())

                # Insertar el artículo en el Treeview de la venta, incluyendo la referencia
                item_values_to_insert = (prod_nombre, f"{pr:.0f}", cant_i, f"{subtotal:.0f}", prod_referencia)
                self.tree.insert("", "end", values=item_values_to_insert)
                print(f"DEBUG: Intentando insertar en Treeview: {item_values_to_insert}")

                # Verificar si el elemento fue añadido al Treeview
                if len(self.tree.get_children()) == initial_tree_items:
                    print("ERROR: El artículo no se añadió al Treeview. Esto no debería ocurrir.")
                    messagebox.showerror("Error Interno", "No se pudo añadir el artículo al carrito. Intente de nuevo.")
                    return
                else:
                    print(f"DEBUG: Artículo añadido al Treeview. Nuevos artículos en Treeview: {len(self.tree.get_children())}")
                    # Desplazarse al final para ver el nuevo elemento
                    self.tree.see(self.tree.get_children()[-1])

                # Actualizar el inventario: descontar la cantidad vendida
                # Esto se aplica tanto a productos existentes como a los auto-registrados
                # (para los auto-registrados, esto reducirá su cantidad de 0 a un valor negativo,
                # lo cual es una forma de indicar que no tenía stock inicial)
                c.execute("UPDATE inventario SET cantidad = cantidad - ? WHERE referencia = ?", (cant_i, prod_referencia))
                conn.commit() # Confirmar la actualización del inventario
                print(f"DEBUG: Inventario actualizado para {prod_referencia}. Cantidad descontada: {cant_i}")

            except sqlite3.Error as e:
                messagebox.showerror("Error de BD", f"Error al procesar el artículo: {e}")
                print(f"ERROR: Error de SQLite en registrar: {e}")
                if conn:
                    conn.rollback()
                return
            finally:
                if conn:
                    conn.close()

            # Limpiar campos de entrada para el siguiente artículo
            self.entry_nombre_var.set("")
            self.entry_valor.config(state="normal")
            self.entry_valor.delete(0, END)
            self.entry_valor.config(state="readonly")
            self.entry_cantidad_var.set("")
            self._current_product_ref = None # Resetear la referencia del producto actual

            self.actualizar_total() # Actualizar el total de la venta
            print("DEBUG: Método registrar completado exitosamente.")
        except ValueError as e:
            messagebox.showerror("Error", f"Cantidad y precio deben ser números válidos. Detalle: {e}")
            print(f"ERROR: ValueError en registrar: {e}")
        except Exception as e:
            messagebox.showerror("Error Inesperado", f"Ocurrió un error inesperado al agregar el artículo: {e}")
            print(f"ERROR: Error inesperado en registrar: {e}")

    def verificar_cantidad(self, referencia_producto, cantidad_requerida, conn, cursor):
        """
        Verifica si hay suficiente cantidad de un producto en el inventario por su referencia.
        Recibe la conexión y el cursor para usar la misma transacción de la base de datos.
        """
        try:
            cursor.execute("SELECT cantidad FROM inventario WHERE referencia = ?", (referencia_producto,))
            resultado = cursor.fetchone()

            if resultado:
                cantidad_disponible = resultado[0]
                return cantidad_disponible >= cantidad_requerida
            else:
                # Si el producto no se encuentra por referencia, se asume que no hay stock
                return False
        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al verificar cantidad en inventario: {e}")
            return False

    def obtener_total(self):
        """Retorna la suma total de los subtotales de los artículos en el Treeview de la venta."""
        return sum(float(self.tree.item(c, "values")[3]) for c in self.tree.get_children())

    def abrir_ventana_pago(self):
        """Abre la ventana para procesar el pago de la venta actual."""
        if not self.tree.get_children():
            messagebox.showerror("Error", "No hay artículos para pagar")
            return

        vp = Toplevel(self)
        vp.title("Realizar pago")
        vp.geometry("400x600") # Aumentado el tamaño de la ventana para los nuevos campos
        vp.config(bg="#C6D9E3")
        vp.resizable(False, False) # La ventana de pago no es redimensionable
        vp.grab_set() # Hace la ventana modal
        vp.focus_set() # Le da el foco a la ventana

        total_frame = tk.Frame(vp, bg="#C6D9E3")
        total_frame.pack(pady=20)

        tk.Label(
            total_frame,
            bg="#C6D9E3",
            text=f"Total a pagar: COP {self.obtener_total():.0f}",
            font=("sans", 20, "bold")
        ).pack()

        tk.Label(vp, bg="#C6D9E3", text="Cantidad pagada:", font="sans 16 bold")\
            .place(x=100, y=150)

        entry_cant = ttk.Entry(vp, font="sans 16 bold")
        entry_cant.place(x=60, y=190, width=280)

        label_cambio = tk.Label(vp, bg="#C6D9E3", text="", font="sans 16 bold")
        label_cambio.place(x=60, y=240)

        def calc_cambio():
            """Calcula y muestra el vuelto al cliente."""
            try:
                pag = float(entry_cant.get())
                cambio = pag - self.obtener_total()
                if cambio < 0:
                    messagebox.showerror("Error", "Pago insuficiente")
                else:
                    label_cambio.config(text=f"Vuelto: COP{cambio:,.0f}") # Formatear el vuelto con coma para miles
            except ValueError:
                messagebox.showerror("Error", "Cantidad inválida")

        tk.Button(vp, text="Calcular Vuelto", bg="white", font="sans 14 bold", command=calc_cambio)\
            .place(x=55, y=290, width=300, height=50)

        # Sección de Método de Pago
        self.metodo_pago_var = tk.StringVar(value="Efectivo") # Valor por defecto

        tk.Label(vp, bg="#C6D9E3", text="Método de Pago:", font="sans 12 bold")\
            .place(x=100, y=360)

        rb_efectivo = ttk.Radiobutton(vp, text="Efectivo", variable=self.metodo_pago_var, value="Efectivo",
                                        command=lambda: self.toggle_transferencia_options(self.metodo_pago_var.get()))
        rb_efectivo.place(x=100, y=390)

        rb_transferencia = ttk.Radiobutton(vp, text="Transferencia", variable=self.metodo_pago_var, value="Transferencia",
                                             command=lambda: self.toggle_transferencia_options(self.metodo_pago_var.get()))
        rb_transferencia.place(x=200, y=390)

        # RESTAURADO: Campo y etiqueta para Referencia de Transferencia (inicialmente ocultos)
        self.label_referencia_transferencia = tk.Label(vp, bg="#C6D9E3", text="Referencia:", font="sans 12 bold")
        # CAMBIO: Ahora es un Combobox con opciones predefinidas
        self.referencia_transferencia_var = tk.StringVar(value="") # Variable para el Combobox
        self.entry_referencia_transferencia = ttk.Combobox(vp, textvariable=self.referencia_transferencia_var,
                                                             values=("Rosa", "Ricardo", "Juan Miguel", "Santiago"),
                                                             state="readonly", font="sans 12")

        # Campo y etiqueta para Tipo de Transferencia (inicialmente ocultos)
        self.label_tipo_transferencia = tk.Label(vp, bg="#C6D9E3", text="Tipo:", font="sans 12 bold")
        self.tipo_transferencia_var = tk.StringVar(value="") # Inicializar vacío
        self.tipo_transferencia_combobox = ttk.Combobox(vp, textvariable=self.tipo_transferencia_var,
                                                         values=("Nequi", "Bancolombia", "Daviplata"), state="readonly", font="sans 12")

        # Llamada inicial para establecer el estado correcto (Efectivo por defecto)
        self.toggle_transferencia_options(self.metodo_pago_var.get())

        tk.Button(vp, text="Pagar", bg="white", font="sans 14 bold",
                  command=lambda: self.mostrar_seleccion_factura(vp, entry_cant,
                                                                 self.metodo_pago_var.get(),
                                                                 self.referencia_transferencia_var.get(), # Ahora usa la variable del Combobox
                                                                 self.tipo_transferencia_var.get()))\
            .place(x=53, y=500, width=300, height=50) # Ajustada la posición y el tamaño

    def toggle_transferencia_options(self, selected_method):
        """
        Muestra u oculta los campos de referencia y tipo de transferencia según el método de pago seleccionado.
        """
        if selected_method == "Transferencia":
            self.label_referencia_transferencia.place(x=100, y=420)
            self.entry_referencia_transferencia.place(x=200, y=420, width=200)
            self.entry_referencia_transferencia.config(state="readonly") # Asegura que sea readonly
            # Establecer un valor por defecto para la referencia si no hay uno seleccionado
            if not self.referencia_transferencia_var.get():
                self.referencia_transferencia_var.set("Rosa")

            self.label_tipo_transferencia.place(x=100, y=460)
            self.tipo_transferencia_combobox.place(x=200, y=460, width=200)
            self.tipo_transferencia_combobox.config(state="readonly")
            # Establecer un valor por defecto para el tipo si no hay uno seleccionado
            if not self.tipo_transferencia_var.get():
                self.tipo_transferencia_var.set("Nequi")
        else:
            self.label_referencia_transferencia.place_forget()
            self.entry_referencia_transferencia.place_forget()
            self.entry_referencia_transferencia.config(state="disabled")
            self.referencia_transferencia_var.set("") # Limpiar el valor cuando se oculta

            self.label_tipo_transferencia.place_forget()
            self.tipo_transferencia_combobox.place_forget()
            self.tipo_transferencia_combobox.config(state="disabled")
            self.tipo_transferencia_var.set("") # Limpiar el valor cuando se oculta

    def mostrar_seleccion_factura(self, ventana_pago, entry_cant, metodo_pago, referencia_transferencia, tipo_transferencia):
        """Muestra la ventana de selección del tipo de factura a generar."""
        try:
            pag = float(entry_cant.get())
            total = self.obtener_total()

            # RESTAURADO: Validación de pago insuficiente para permitir la venta
            if pag < total:
                messagebox.showerror("Error", "Pago insuficiente")
                return

            # Validar referencia de transferencia y tipo de transferencia si el método es "Transferencia"
            if metodo_pago == "Transferencia":
                if not referencia_transferencia.strip():
                    messagebox.showerror("Error", "Debe seleccionar una referencia para la transferencia.")
                    return
                if not tipo_transferencia.strip():
                    messagebox.showerror("Error", "Debe seleccionar un tipo de transferencia (Nequi, Bancolombia, Daviplata).")
                    return

            vp = Toplevel(ventana_pago)
            vp.title("Seleccionar tipo de factura")
            vp.geometry("400x400")
            vp.config(bg="#C6D9E3")
            vp.resizable(False, False) # Esta ventana modal no es redimensionable
            vp.grab_set() # Hace la ventana modal
            vp.focus_set() # Le da el foco a la ventana

            # Título de la ventana
            tk.Label(vp, text="Selecciona un tipo de Factura", bg="#C6D9E3",
                     font=("sans", 16, "bold")).pack(pady=20)

            # Variable para guardar la selección del tipo de factura
            self.tipo_factura = tk.StringVar(value="80mm")  # Valor por defecto a "80mm"

            # Opciones de tipo de factura (Radiobuttons)
            frame_opciones = tk.Frame(vp, bg="#C6D9E3")
            frame_opciones.pack(pady=10)

            tk.Radiobutton(frame_opciones, text="Factura A4", variable=self.tipo_factura,
                           value="A4", bg="#C6D9E3", font=("sans", 12)).pack(anchor="w", pady=5)
            tk.Radiobutton(frame_opciones, text="Ticket 80 mm", variable=self.tipo_factura,
                           value="80mm", bg="#C6D9E3", font=("sans", 12)).pack(anchor="w", pady=5)
            tk.Radiobutton(frame_opciones, text="Ticket 50 mm", variable=self.tipo_factura,
                           value="50mm", bg="#C6D9E3", font=("sans", 12)).pack(anchor="w", pady=5)
            tk.Radiobutton(frame_opciones, text="No generar", variable=self.tipo_factura,
                           value="ninguna", bg="#C6D9E3", font=("sans", 12)).pack(anchor="w", pady=5)

            # Botones de confirmación/cancelación
            frame_botones = tk.Frame(vp, bg="#C6D9E3")
            frame_botones.pack(pady=20)

            def confirmar_pago():
                """Cierra la ventana de selección y procede a procesar el pago completo."""
                vp.destroy()
                # La lógica de generar_factura_pdf ahora maneja el forzado a 80mm para tickets
                # Así que pasamos la selección del usuario, pero generar_factura_pdf la ajustará si es necesario
                selected_invoice_type_for_generation = self.tipo_factura.get()
                if self.modifying_invoice:
                    self.actualizar_factura(ventana_pago, pag, total, metodo_pago, referencia_transferencia, tipo_transferencia, selected_invoice_type_for_generation)
                else:
                    self.finalizar_venta(ventana_pago, pag, total, metodo_pago, referencia_transferencia, tipo_transferencia, selected_invoice_type_for_generation)

            tk.Button(frame_botones, text="Confirmar", bg="#4CAF50", fg="white", font="sans 12 bold",
                      command=confirmar_pago).grid(row=0, column=0, padx=10)
            tk.Button(frame_botones, text="Cancelar", bg="#f44336", fg="white", font="sans 12 bold",
                      command=vp.destroy).grid(row=0, column=1, padx=10)

        except ValueError:
            messagebox.showerror("Error", "Cantidad inválida")

    def finalizar_venta(self, ventana_pago, pag, total, metodo_pago, referencia_transferencia, tipo_transferencia, selected_invoice_type):
        """
        Procesa el pago completo de una NUEVA venta: guarda el cliente, actualiza el inventario,
        genera el PDF de la factura (si se selecciona) y registra la venta en la base de datos.
        """
        conn = None # Inicializar la conexión a None
        try:
            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()

            factura = int(self.numero_factura.get())
            current_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # Definir la información del cliente
            cliente_info = {
                'nombre': self.entry_cliente_var.get().strip(),
                'documento_tipo': self.document_type_var.get().strip(),
                'documento': self.entry_documento_var.get().strip(),
                'telefono': self.entry_telefono_var.get().strip(),
                'correo': self.entry_correo_var.get().strip()
            }

            # Guardar o actualizar la información del cliente en la base de datos, pasando el tipo de documento
            self.guardar_cliente(conn, c, cliente_info['documento_tipo'])

            items_for_invoice = [] # Lista para recolectar los artículos para la factura
            for it in self.tree.get_children():
                prod_nombre, precio, cant, sub, prod_referencia = self.tree.item(it, "values")
                items_for_invoice.append((prod_nombre, precio, cant, sub, prod_referencia))

                # Verificar que la referencia del producto exista en inventario (esto debería ser siempre verdad ahora)
                c.execute("SELECT 1 FROM inventario WHERE referencia = ?", (prod_referencia,))
                if c.fetchone() is None:
                    messagebox.showerror("Error de Integridad",
                                         f"El producto '{prod_nombre}' con referencia '{prod_referencia}' no existe en el inventario. "
                                         "La venta no puede ser registrada debido a un problema de datos. (Error inesperado)")
                    conn.rollback()
                    return

                # Solo actualizar el inventario si el producto tiene una referencia válida y no es "UNREG-"
                # La lógica de auto-registro ya maneja la cantidad en inventario al agregar el producto.
                # Aquí simplemente se descuenta la cantidad vendida.
                # Para productos AUTO-UNREG-, su cantidad inicial en inventario es 0, y se descuenta a un valor negativo.
                # Para productos MANUAL-UNREG- (desde el botón '+'), su cantidad inicial es la ingresada, y se descuenta.
                # Para productos existentes, se descuenta de su stock.
                c.execute("UPDATE inventario SET cantidad = cantidad - ? WHERE referencia = ?", (int(cant), prod_referencia))

            pdf_data = None
            # Generar el PDF de la factura si el usuario no seleccionó "No generar"
            if selected_invoice_type != "ninguna":
                cambio_calc = pag - total
                # Pass the selected_invoice_type to generate_factura_pdf
                pdf_data = self.generar_factura_pdf(total, pag, cambio_calc, items_for_invoice, cliente_info, factura, selected_invoice_type)
                if pdf_data is None: # Si la generación del PDF falló, deshacer y retornar
                    messagebox.showerror("Error", "La generación del PDF de la factura falló. Venta no registrada.")
                    conn.rollback()
                    return
            else:
                messagebox.showinfo("Información", "No se generará ninguna factura en archivo.")

            # Obtener el documento y tipo del cliente para almacenar en la tabla de ventas
            client_document = self.entry_documento_var.get().strip()
            client_document_type = self.document_type_var.get().strip()
            if not client_document: # Si el número de documento está vacío
                client_document = None
                client_document_type = None # También establecer el tipo a None si el número está vacío

            # Insertar cada artículo de la venta en la tabla 'ventas', incluyendo los datos del PDF, el número y tipo de documento del cliente
            for item in items_for_invoice:
                prod_nombre, precio, cant, sub, prod_referencia = item
                # Incluir metodo_pago, referencia_transferencia y tipo_transferencia en el INSERT
                c.execute("INSERT INTO ventas (factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha, referencia_producto, pdf, cliente_documento, cliente_documento_tipo, metodo_pago, referencia_transferencia, tipo_transferencia) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                                (factura, prod_nombre, float(precio), int(cant), float(sub), current_date, prod_referencia, pdf_data, client_document, client_document_type, metodo_pago, referencia_transferencia, tipo_transferencia))
                print(f"DEBUG: Insertando item '{prod_nombre}' para factura {factura}") # Debugging insertion

            conn.commit() # Confirmar todas las operaciones de la transacción en la base de datos
            print("DEBUG: Commit de la transacción de venta realizado.")

            # Mover la llamada a mostrar_numero_factura antes del messagebox
            # para que la UI se actualice inmediatamente.
            print("DEBUG: Llamando a mostrar_numero_factura para actualizar el número de factura.")
            self.mostrar_numero_factura() # Muestra el siguiente número de factura para una nueva venta

            messagebox.showinfo("Éxito", "Venta registrada exitosamente y cantidades de inventario actualizadas.")

            # --- Abrir el PDF de la factura inmediatamente después de generarlo y registrarlo ---
            if pdf_data:
                temp_pdf_path = f"temp_factura_{factura}_{datetime.now().strftime('%Y%m%d%H%M%S')}.pdf"
                try:
                    with open(temp_pdf_path, "wb") as f:
                        f.write(pdf_data) # Usar pdf_data, no pdf_blob

                    messagebox.showinfo("PDF Generado", f"PDF de la factura {factura} guardado temporalmente en '{temp_pdf_path}'. Abriendo...")

                    if os.name == 'nt': # Para Windows
                        os.startfile(temp_pdf_path)
                    elif os.name == 'posix': # Para macOS y Linux
                        # En macOS, sys.platform es 'darwin'. En Linux, es 'linux'. os.name es 'posix' para ambos.
                        # Para abrir archivos en macOS/Linux, se usa 'open' o 'xdg-open'
                        if sys.platform == 'darwin':
                            os.system(f"open {temp_pdf_path}")
                        else: # Asumimos Linux
                            os.system(f"xdg-open {temp_pdf_path}")
                except Exception as e:
                    messagebox.showerror("Error al abrir PDF", f"No se pudo abrir el PDF generado: {e}")
            # --- Fin de la lógica para abrir PDF ---

            # Limpiar la interfaz de la venta actual
            for it in self.tree.get_children():
                self.tree.delete(it)
            self.label_suma_total.config(text="Total a pagar: COP 0")

            # Limpiar los campos del cliente para la próxima venta
            self.entry_cliente_var.set("Cliente Final")
            self.entry_documento_var.set("")
            self.entry_telefono_var.set("")
            self.entry_correo_var.set("")
            self.document_type_var.set("C.C.") # Resetear el tipo de documento

            ventana_pago.destroy() # Cerrar la ventana de pago

        except sqlite3.IntegrityError as e:
            # CAMBIO: Usar showwarning y un mensaje más genérico para errores de integridad
            messagebox.showwarning("Advertencia de Base de Datos",
                                   f"Hubo un problema de integridad de datos al registrar la venta. La venta podría no haberse guardado completamente. Por favor, revise la base de datos o contacte al soporte. Detalle: {e}")
            print(f"ERROR: IntegrityError al registrar venta: {e}")
            if conn:
                conn.rollback() # Deshacer los cambios en caso de error de integridad
        except sqlite3.Error as e:
            messagebox.showerror("Error de Base de Datos", f"Error de base de datos al registrar la venta: {e}")
            print(f"ERROR: SQLite Error al registrar venta: {e}")
            if conn:
                conn.rollback() # Deshacer los cambios en caso de error de BD
        except Exception as e:
            messagebox.showerror("Error Inesperado", f"Ocurrió un error inesperado al procesar el pago: {e}")
            print(f"ERROR: Error inesperado al procesar pago: {e}")
            if conn:
                conn.rollback() # Deshacer los cambios en caso de error general
        finally:
            if conn:
                conn.close() # Asegurarse de cerrar la conexión en cualquier caso

    def actualizar_factura(self, ventana_pago, pag, total, metodo_pago, referencia_transferencia, tipo_transferencia, selected_invoice_type):
        """
        Actualiza una factura existente: recalcula inventario, elimina registros antiguos
        e inserta los nuevos, y regenera el PDF.
        """
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()

            factura_numero_a_modificar = int(self.numero_factura.get())
            current_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            # Paso 1: Reconciliar inventario con los cambios
            # Los items originales ya fueron devueltos a inventario en cargar_venta_para_modificacion
            # Ahora, descontamos las cantidades de los items actualmente en self.tree
            items_for_invoice = []
            for it in self.tree.get_children():
                prod_nombre, precio, cant, sub, prod_referencia = self.tree.item(it, "values")
                items_for_invoice.append((prod_nombre, precio, cant, sub, prod_referencia))

                # Verificar que la referencia del producto exista en inventario (esto debería ser siempre verdad ahora)
                c.execute("SELECT 1 FROM inventario WHERE referencia = ?", (prod_referencia,))
                if c.fetchone() is None:
                    messagebox.showerror("Error de Integridad",
                                         f"El producto '{prod_nombre}' con referencia '{prod_referencia}' no existe en el inventario. "
                                         "La venta no puede ser actualizada debido a un problema de datos. (Error inesperado)")
                    conn.rollback()
                    return

                # Descontar las cantidades de los productos de la venta modificada
                # Esto se aplica tanto a productos existentes como a los auto-registrados.
                c.execute("UPDATE inventario SET cantidad = cantidad - ? WHERE referencia = ?", (int(cant), prod_referencia))

            # Paso 2: Eliminar todos los registros antiguos de esta factura
            c.execute("DELETE FROM ventas WHERE factura = ?", (factura_numero_a_modificar,))

            # Paso 3: Insertar los nuevos registros de la factura modificada
            # Obtener la información del cliente actual
            cliente_info = {
                'nombre': self.entry_cliente_var.get().strip(),
                'documento_tipo': self.document_type_var.get().strip(),
                'documento': self.entry_documento_var.get().strip(),
                'telefono': self.entry_telefono_var.get().strip(),
                'correo': self.entry_correo_var.get().strip()
            }
            # Guardar o actualizar la información del cliente en la base de datos
            self.guardar_cliente(conn, c, cliente_info['documento_tipo'])

            pdf_data = None
            # Generar el PDF de la factura si el usuario no seleccionó "No generar"
            if selected_invoice_type != "ninguna":
                cambio_calc = pag - total
                # Pass the selected_invoice_type to generate_factura_pdf
                pdf_data = self.generar_factura_pdf(total, pag, cambio_calc, items_for_invoice, cliente_info, factura_numero_a_modificar, selected_invoice_type)
                if pdf_data is None:
                    messagebox.showerror("Error", "La generación del PDF de la factura falló. Venta no actualizada.")
                    conn.rollback()
                    return
            else:
                messagebox.showinfo("Información", "No se generará ninguna factura en archivo.")

            client_document = self.entry_documento_var.get().strip()
            client_document_type = self.document_type_var.get().strip()
            if not client_document:
                client_document = None
                client_document_type = None

            for item in items_for_invoice:
                prod_nombre, precio, cant, sub, prod_referencia = item
                c.execute("INSERT INTO ventas (factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha, referencia_producto, pdf, cliente_documento, cliente_documento_tipo, metodo_pago, referencia_transferencia, tipo_transferencia) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                                (factura_numero_a_modificar, prod_nombre, float(precio), int(cant), float(sub), current_date, prod_referencia, pdf_data, client_document, client_document_type, metodo_pago, referencia_transferencia, tipo_transferencia))

            conn.commit()
            messagebox.showinfo("Éxito", f"Factura {factura_numero_a_modificar} actualizada exitosamente y cantidades de inventario ajustadas.")

            # --- Abrir el PDF de la factura inmediatamente después de generarlo y registrarlo ---
            if pdf_data:
                temp_pdf_path = f"temp_factura_{factura_numero_a_modificar}_{datetime.now().strftime('%Y%m%d%H%M%S')}.pdf"
                try:
                    with open(temp_pdf_path, "wb") as f:
                        f.write(pdf_data)

                    messagebox.showinfo("PDF Generado", f"PDF de la factura {factura_numero_a_modificar} guardado temporalmente en '{temp_pdf_path}'. Abriendo...")

                    if os.name == 'nt':
                        os.startfile(temp_pdf_path)
                    elif sys.platform == 'darwin':
                        os.system(f"open {temp_pdf_path}")
                    else:
                        os.system(f"xdg-open {temp_pdf_path}")
                except Exception as e:
                    messagebox.showerror("Error al abrir PDF", f"No se pudo abrir el PDF generado: {e}")
            # --- Fin de la lógica para abrir PDF ---

            # Resetear la interfaz para una nueva venta
            self.nueva_ventana_venta()
            ventana_pago.destroy()

        except sqlite3.Error as e:
            messagebox.showerror("Error de Base de Datos", f"Error de base de datos al actualizar la venta: {e}")
            if conn:
                conn.rollback()
        except Exception as e:
            messagebox.showerror("Error Inesperado", f"Ocurrió un error inesperado al actualizar el pago: {e}")
            if conn:
                conn.rollback()
        finally:
            if conn:
                conn.close()

    def _get_invoice_story_flowables(self, total, pagado, cambio, items_venta, cliente_info, factura_numero, current_styles, col_widths, table_style, is_ticket=True):
        """
        Función auxiliar para generar la lista de flowables de ReportLab para un PDF de factura.
        Esta función es utilizada por generar_factura_pdf para construir el contenido.
        """
        story_elements = []
        styles = getSampleStyleSheet() # Obtener estilos aquí para consistencia

        # --- Detalles de la Empresa (hardcodeados para el ejemplo) ---
        company_name = "Miscelanea y Ferroelectricos RyR"
        company_nit = "NIT: 6102866-1"
        company_address = "Calle 71 #1a3-30 bloq 148 Local 102"
        company_tel = "TEL: 3163359205 - 3166140690"
        company_email = "ferreteriaryr194@gmail.com"
        company_regimen = "Regimen: comun"
        company_factura = "Factura POS"


        # --- Logo de la Empresa (solo si el archivo existe) ---
        try:
            # Usar self.bundled_assets_path para el logo
            logo_path = os.path.join(self.bundled_assets_path, "imagenes", "logoferreteriaRyR.png")
            if os.path.exists(logo_path):
                img = RlImage(logo_path)

                # Escalar la imagen proporcionalmente para que quepa en el ancho de la página
                # y tenga una altura máxima razonable (e.g., 20mm for tickets)
                page_width_for_calc = 80 * mm if is_ticket else A4[0] # Use 80mm for tickets, A4 width for A4
                left_margin_for_calc = 5 * mm if is_ticket else 20 * mm
                right_margin_for_calc = 5 * mm if is_ticket else 20 * mm

                max_width_pt = page_width_for_calc - (left_margin_for_calc + right_margin_for_calc)
                max_height_pt = 20 * mm if is_ticket else 30 * mm # Smaller logo for tickets

                pil_img = Image.open(logo_path)
                
                # Convertir mm a píxeles para el redimensionamiento de PIL (asumiendo 96 DPI)
                mm_to_px = 96 / 25.4
                target_width_px = int(max_width_pt * mm_to_px / (72/96)) # Convert pt to px, then to mm, then to px
                target_height_px = int(max_height_pt * mm_to_px / (72/96))
                
                pil_img.thumbnail((target_width_px, target_height_px), Image.Resampling.LANCZOS)
                
                # Convertir la imagen PIL a un formato que ReportLab pueda usar (BytesIO)
                img_byte_arr = io.BytesIO()
                pil_img.save(img_byte_arr, format='PNG')
                img_byte_arr.seek(0)
                
                img = RlImage(img_byte_arr)
                img.drawWidth = pil_img.width * (72/96) # Convert px back to pt for ReportLab
                img.drawHeight = pil_img.height * (72/96)
                
                img.hAlign = 'CENTER'
                story_elements.append(img)
                story_elements.append(Spacer(1, 5*mm))
        except Exception as e:
            print(f"Error al preparar logo para PDF: {e}") # Log the error, don't show messagebox

        story_elements.append(Paragraph(company_name, current_styles['Title']))
        story_elements.append(Spacer(1, 3*mm))
        story_elements.append(Paragraph(company_nit, current_styles['Normal']))
        story_elements.append(Paragraph(company_address, current_styles['Normal']))
        story_elements.append(Paragraph(company_tel, current_styles['Normal']))
        story_elements.append(Paragraph(company_email, current_styles['Normal']))
        story_elements.append(Paragraph(company_regimen, current_styles['Normal']))
        story_elements.append(Paragraph(company_factura, current_styles['Normal']))  # ✅ Aquí agregamos "Factura POS"
        story_elements.append(Spacer(1, 5*mm))
        story_elements.append(Paragraph("-" * 30, current_styles['Normal']))
        story_elements.append(Spacer(1, 2*mm))

        # --- Detalles de la Factura ---
        story_elements.append(Paragraph(f"<b>Factura No:</b> {factura_numero}", current_styles['Bold']))
        sale_date = datetime.now().strftime('%d-%m-%Y %H:%M')
        story_elements.append(Paragraph(f"<b>Fecha:</b> {sale_date}", current_styles['Bold']))
        story_elements.append(Paragraph(f"<b>Cajero:</b> Admin", current_styles['Bold']))

        # Información del Cliente
        if cliente_info['nombre'] and cliente_info['nombre'] != "Cliente Final":
            story_elements.append(Paragraph(f"<b>Cliente:</b> {cliente_info['nombre']}", current_styles['Bold']))
            if cliente_info['documento'] and cliente_info['documento_tipo']:
                story_elements.append(Paragraph(f"<b>Documento:</b> {cliente_info['documento_tipo']} {cliente_info['documento']}", current_styles['Bold']))
            elif cliente_info['documento']:
                story_elements.append(Paragraph(f"<b>Documento:</b> {cliente_info['documento']}", current_styles['Bold']))
            if cliente_info['telefono']:
                story_elements.append(Paragraph(f"<b>Teléfono:</b> {cliente_info['telefono']}", current_styles['Bold']))
            if cliente_info['correo']:
                story_elements.append(Paragraph(f"<b>Correo:</b> {cliente_info['correo']}", current_styles['Bold']))
        else:
            story_elements.append(Paragraph(f"<b>Cliente:</b> Cliente Final", current_styles['Bold']))
            if cliente_info['documento'] and cliente_info['documento_tipo']:
                story_elements.append(Paragraph(f"<b>NIT:</b> {cliente_info['documento_tipo']} {cliente_info['documento']}", current_styles['Bold']))
            elif cliente_info['documento']:
                story_elements.append(Paragraph(f"<b>NIT:</b> {cliente_info['documento']}", current_styles['Bold']))

        story_elements.append(Spacer(1, 5*mm))
        story_elements.append(Paragraph("-" * 30, current_styles['Normal']))
        story_elements.append(Spacer(1, 2*mm))

        # --- Tabla de Artículos ---
        data = [['PROD', 'CANT', 'PRECIO']]
        for item in items_venta:
            prod_nombre = item[0]
            precio = float(item[1])
            cant = int(item[2])
            # Envolver el nombre del producto en un Paragraph para que se ajuste automáticamente
            data.append([Paragraph(prod_nombre, current_styles['Normal']), str(cant), f"{precio:,.0f}"])

        table = Table(data, colWidths=col_widths)
        table.setStyle(table_style)
        story_elements.append(table)

        story_elements.append(Spacer(1, 5*mm))
        story_elements.append(Paragraph("-" * 30, current_styles['Normal']))
        story_elements.append(Spacer(1, 2*mm))

        # --- Resumen de Pago ---
        summary_style_bold_right = current_styles['BoldRight']
        summary_style_normal = current_styles['Normal']

        story_elements.append(Paragraph(f"<b>Subtotal:</b> COP {total:,.0f}", summary_style_bold_right))
        story_elements.append(Paragraph(f"<b>TOTAL:</b> COP {total:,.0f}", summary_style_bold_right))
        story_elements.append(Paragraph(f"<b>Pagado:</b> COP {pagado:,.0f}", summary_style_normal))
        story_elements.append(Paragraph(f"<b>Cambio:</b> COP {cambio:,.0f}", summary_style_normal))

        story_elements.append(Spacer(1, 5*mm))
        story_elements.append(Paragraph("-" * 30, current_styles['Normal']))
        story_elements.append(Spacer(1, 2*mm))

        # --- Pie de página ---
        story_elements.append(Paragraph("Gracias por su compra!", current_styles['Header']))
        story_elements.append(Paragraph("*" * 30, current_styles['Normal']))

        # Add a final spacer only for tickets to ensure 10mm total bottom margin
        if is_ticket:
            # If bottomMargin is 5mm, adding another 5mm spacer makes it 10mm total from content to edge
            story_elements.append(Spacer(1, 5*mm))

        return story_elements

    def generar_factura_pdf(self, total, pagado, cambio, items_venta, cliente_info, factura_numero, tipo_factura_seleccionado):
        """
        Genera una factura en formato PDF.
        Para las facturas de venta (ticket), fuerza un ancho de 80mm y una altura dinámica
        para que todo el contenido quepa en una sola página.
        Para facturas A4 (como el reporte de cierre de día), usa el tamaño A4 estándar.
        Retorna el contenido binario del PDF.
        """
        styles = getSampleStyleSheet()

        # Define estilos personalizados para diferentes tamaños de fuente en tickets
        styles.add(ParagraphStyle(name='TicketHeader_80mm', parent=styles['Normal'], fontSize=12, alignment=TA_CENTER, fontName='Helvetica-Bold'))
        styles.add(ParagraphStyle(name='TicketNormal_80mm', parent=styles['Normal'], fontSize=10, alignment=TA_LEFT))
        styles.add(ParagraphStyle(name='TicketRight_80mm', parent=styles['Normal'], fontSize=10, alignment=TA_RIGHT))
        styles.add(ParagraphStyle(name='TicketBold_80mm', parent=styles['Normal'], fontSize=10, alignment=TA_LEFT, fontName='Helvetica-Bold'))
        styles.add(ParagraphStyle(name='TicketBoldRight_80mm', parent=styles['Normal'], fontSize=10, alignment=TA_RIGHT, fontName='Helvetica-Bold'))
        styles.add(ParagraphStyle(name='TicketTitle_80mm', parent=styles['Normal'], fontSize=14, alignment=TA_CENTER, fontName='Helvetica-Bold'))

        pdf_buffer = io.BytesIO()
        doc_template = None

        # Check if it's a sales invoice (ticket) or an A4 report
        if tipo_factura_seleccionado == "A4":
            # A4 report (e.g., Cierre de Día) - keep standard A4 behavior
            doc_template = SimpleDocTemplate(pdf_buffer, pagesize=portrait(A4))
            current_styles = {
                'Header': styles['h1'],
                'Normal': styles['Normal'],
                'Right': styles['Normal'],
                'Bold': styles['Normal'],
                'BoldRight': styles['Normal'],
                'Title': styles['h1']
            }
            col_widths = [250, 70, 100] # Anchos para A4
            table_style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), '#DDDDDD'),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('GRID', (0, 0), (-1, -1), 0.25, 'black'),
                ('VALIGN', (0,0), (-1,-1), 'TOP'),
                ('ALIGN', (1,0), (1,-1), 'CENTER'),
                ('ALIGN', (2,0), (2,-1), 'RIGHT'),
            ])
            story = self._get_invoice_story_flowables(total, pagado, cambio, items_venta, cliente_info, factura_numero, current_styles, col_widths, table_style, is_ticket=False)
        else:
            # Force 80mm width for all sales invoices (tickets) and dynamic height
            page_width = 80 * mm
            left_margin = 5 * mm
            right_margin = 5 * mm
            top_margin = 5 * mm
            bottom_margin = 5 * mm # This is the margin from the content area to the bottom edge

            current_styles = {
                'Header': styles['TicketHeader_80mm'],
                'Normal': styles['TicketNormal_80mm'],
                'Right': styles['TicketRight_80mm'],
                'Bold': styles['TicketBold_80mm'],
                'BoldRight': styles['TicketBoldRight_80mm'],
                'Title': styles['TicketTitle_80mm']
            }
            col_widths = [35*mm, 15*mm, 20*mm] # Anchos para 80mm
            table_style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), '#DDDDDD'),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10), # Header font size for 80mm
                ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
                ('GRID', (0, 0), (-1, -1), 0.25, 'black'),
                ('FONTSIZE', (0, 1), (-1, -1), 10), # Content font size for 80mm
                ('VALIGN', (0,0), (-1,-1), 'TOP'),
                ('ALIGN', (1,0), (1,-1), 'CENTER'),
                ('ALIGN', (2,0), (2,-1), 'RIGHT'),
            ])
            story = self._get_invoice_story_flowables(total, pagado, cambio, items_venta, cliente_info, factura_numero, current_styles, col_widths, table_style, is_ticket=True)

            # Calculate dynamic height for the ticket to ensure all content fits on one page.
            total_content_height = 0
            # Create a dummy canvas for wrapOn calculations
            dummy_canvas = canvas.Canvas(io.BytesIO())

            # Calculate the height needed for each flowable
            for flowable in story:
                # Use a very large available height to ensure wrapOn calculates the natural height
                w, h = flowable.wrapOn(dummy_canvas, page_width - (left_margin + right_margin), 1000000 * mm)
                total_content_height += h

            # The final page height includes the content height plus the top and bottom margins
            final_page_height_pt = total_content_height + top_margin + bottom_margin

            # Set a practical minimum height for the ticket
            min_ticket_height_pt = 100 * mm / mm * 72 # Minimum 100mm

            final_page_height_pt = max(min_ticket_height_pt, final_page_height_pt)

            doc_template = SimpleDocTemplate(pdf_buffer,
                                             pagesize=(page_width, final_page_height_pt),
                                             leftMargin=left_margin, rightMargin=right_margin,
                                             topMargin=top_margin, bottomMargin=bottom_margin)

        try:
            doc_template.build(story) # Use the generated story here
            pdf_buffer.seek(0)
            return pdf_buffer.getvalue()
        except Exception as e:
            messagebox.showerror("Error al generar PDF", f"No se pudo generar la factura: {e}")
            return None


    def numero_factura_actual(self):
        """Obtiene el último número de factura de la base de datos y calcula el siguiente."""
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()

            # No es necesario verificar o crear la tabla aquí, ya se hace en crear_tablas_si_no_existen()
            c.execute("SELECT MAX(factura) FROM ventas")
            mf = c.fetchone()[0]
            print(f"DEBUG: MAX(factura) actual en DB: {mf}")
            next_factura = mf + 1 if mf else 1
            print(f"DEBUG: Siguiente número de factura calculado: {next_factura}")
            return next_factura
        finally:
            if conn:
                conn.close()

    def mostrar_numero_factura(self):
        """
        Actualiza el campo de número de factura en la interfaz con el siguiente número disponible.
        Se utiliza `self.master.update_idletasks()` para forzar la actualización visual inmediata.
        """
        next_num = self.numero_factura_actual()
        self.numero_factura.set(next_num)
        print(f"DEBUG: StringVar 'numero_factura' set to: {self.numero_factura.get()}")
        print(f"DEBUG: Número de factura establecido en UI: {next_num}")
        self.master.update_idletasks()


    def eliminar_articulo(self):
        """
        Elimina el artículo seleccionado del Treeview de la venta actual y devuelve la cantidad
        al inventario si el producto tiene una referencia válida.
        """
        selected_item = self.tree.selection()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Seleccione un artículo para eliminar.")
            return

        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()
            for item in selected_item:
                # Recuperar los valores del elemento antes de eliminarlo
                prod_nombre, precio, cant, sub, prod_referencia = self.tree.item(item, "values")

                # Si el producto tiene una referencia (no "N/A") y no es un producto no registrado, devolver la cantidad al inventario
                if prod_referencia and not prod_referencia.startswith("UNREG-") and not prod_referencia.startswith("AUTO-UNREG-"):
                    c.execute("UPDATE inventario SET cantidad = cantidad + ? WHERE referencia = ?", (int(cant), prod_referencia))

                self.tree.delete(item)
            conn.commit()
            messagebox.showinfo("Éxito", "Artículo(s) eliminado(s) de la venta.")
        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al devolver cantidad a inventario: {e}")
            if conn:
                conn.rollback()
        finally:
            if conn:
                conn.close()

        self.actualizar_total()
        self.cargar_productos_combobox()


    def nueva_ventana_venta(self):
        """
        Inicia una nueva venta: limpia la interfaz, actualiza el número de factura,
        y resetea el modo de modificación.
        """
        # Limpiar los artículos del Treeview de la venta actual
        for it in self.tree.get_children():
            self.tree.delete(it)
        self.label_suma_total.config(text="Total a pagar: COP 0")

        # Limpiar los campos de información del cliente
        self.entry_cliente_var.set("Cliente Final")
        self.entry_documento_var.set("")
        self.entry_telefono_var.set("")
        self.entry_correo_var.set("")
        self.document_type_var.set("C.C.") # Resetear el tipo de documento
        # Limpiar los campos de información del artículo
        self.entry_nombre_var.set("")
        self.entry_valor.config(state="normal")
        self.entry_valor.delete(0, END)
        self.entry_valor.config(state="readonly")
        self.entry_cantidad_var.set("")
        self._current_product_ref = None # Reiniciar la referencia del producto actual

        # Resetear el modo de modificación
        self.modifying_invoice = False
        self.original_invoice_items_for_reconciliation = [] # Limpiar items originales

        # Restaurar el botón "Pagar" a su estado original
        self.boton_pagar.config(text="Pagar", command=self.abrir_ventana_pago)
        self.boton_siguiente.config(state="normal") # Asegurarse de que "Nueva Venta" esté habilitado

        # Actualizar el número de factura para la nueva venta
        self.mostrar_numero_factura()
        # Recargar los productos en el combobox para asegurar que la lista esté actualizada
        self.cargar_productos_combobox()
        # Recargar los clientes en el combobox para asegurar que la lista esté actualizada
        self.cargar_clientes_combobox()
        messagebox.showinfo("Nueva Venta", "Se ha iniciado una nueva venta.")


    def abrir_ventana_facturas(self):
        """Abre una ventana para ver el historial de facturas registradas."""
        vf = Toplevel(self)
        vf.title("Facturas")
        vf.geometry("1300x500") # Tamaño de la ventana de facturas, ajustado para las nuevas columnas
        vf.config(bg="#C6D9E3")
        vf.resizable(False, False) # Esta ventana no es redimensionable
        vf.grab_set() # Hace la ventana modal
        vf.focus_set() # Le da el foco a la ventana

        tk.Label(vf, bg="#C6D9E3", text="Facturas registradas", font="sans 36 bold")\
            .place(x=150, y=15)

        # Frame para la barra de búsqueda
        frame_busqueda_facturas = tk.Frame(vf, bg="#C6D9E3")
        frame_busqueda_facturas.place(x=10, y=70, width=1280, height=30) # Posición ajustada

        tk.Label(frame_busqueda_facturas, text="Buscar Factura:", bg="#C6D9E3", font="sans 10 bold").pack(side="left", padx=5)
        entry_buscar_factura = ttk.Entry(frame_busqueda_facturas, font="sans 10")
        entry_buscar_factura.pack(side="left", fill="x", expand=True, padx=5)

        # Treeview para mostrar las facturas
        tf = tk.Frame(vf, bg="#C6D9E3")
        tf.place(x=10, y=100, width=1280, height=300)

        sy = ttk.Scrollbar(tf, orient=VERTICAL); sy.pack(side=RIGHT, fill=Y)
        sx = ttk.Scrollbar(tf, orient=HORIZONTAL); sx.pack(side=BOTTOM, fill=X)

        style = ttk.Style()
        style.configure("Treeview", background="white", foreground="black",
                                rowheight=25, fieldbackground="white", font=('Arial', 10))
        style.configure("Treeview.Heading", font=('Arial', 10, 'bold'))
        style.map('Treeview', background=[('selected', '#347083')])

        # RESTAURADO: Añadir las nuevas columnas al Treeview y hacer visible "Método Pago" y "Tipo Transferencia"
        treef = ttk.Treeview(tf, columns=("ID", "Factura", "Producto", "Precio", "Cantidad", "Subtotal", "Fecha",
                                          "Referencia Producto", "Método Pago", "Tipo Transferencia", "Ref. Transferencia", "PDF_BLOB"),
                                         show="headings", height=10,
                                         yscrollcommand=sy.set, xscrollcommand=sx.set,
                                         style="Treeview")

        sy.config(command=treef.yview)
        sx.config(command=treef.xview)

        # RESTAURADO: Ajustar anchos para que "Método Pago" y "Tipo Transferencia" sean visibles
        encabezados = ["ID", "Factura", "Producto", "Precio", "Cantidad", "Subtotal", "Fecha",
                       "Referencia Producto", "Método Pago", "Tipo Transferencia", "Ref. Transferencia", "PDF_BLOB"]
        # Anchos de columna, 0 para ocultar
        anchos = [50, 70, 150, 80, 80, 80, 120, 120, 100, 100, 100, 0]
        for h, a in zip(encabezados, anchos):
            treef.heading(h, text=h)
            treef.column(h, width=a, anchor="center")

        # Ocultar la columna PDF_BLOB en la visualización del Treeview
        treef.column("PDF_BLOB", width=0, stretch=False)
        treef.heading("PDF_BLOB", text="")


        treef.pack(expand=True, fill=BOTH)
        self.cargar_facturas(treef) # Carga las facturas en el Treeview

        def filtrar_facturas_en_ventana(event=None):
            """Filtra las facturas en el Treeview de la ventana de facturas según el texto de búsqueda."""
            busqueda = entry_buscar_factura.get().lower()
            for item in treef.get_children():
                treef.delete(item) # Limpiar el treeview antes de mostrar los resultados filtrados

            conn = sqlite3.connect(self.db_path) # Usar self.db_path
            c = conn.cursor()
            # Buscar facturas por número de factura, nombre de artículo o referencia de producto
            # RESTAURADO: Incluir la nueva columna en la consulta de filtrado
            c.execute("""
                SELECT id, factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha, referencia_producto, metodo_pago, tipo_transferencia, referencia_transferencia, pdf
                FROM ventas
                WHERE LOWER(CAST(factura AS TEXT)) LIKE ?
                    OR LOWER(nombre_articulo) LIKE ?
                    OR LOWER(referencia_producto) LIKE ?
                    OR LOWER(metodo_pago) LIKE ?
                    OR LOWER(tipo_transferencia) LIKE ?
                    OR LOWER(referencia_transferencia) LIKE ? -- RESTAURADO: Filtrar por referencia de transferencia
                ORDER BY factura DESC, id ASC
            """, (f"%{busqueda}%", f"%{busqueda}%", f"%{busqueda}%", f"%{busqueda}%", f"%{busqueda}%", f"%{busqueda}%"))
            for row in c.fetchall():
                treef.insert("", "end", values=row)
            conn.close()

        entry_buscar_factura.bind("<KeyRelease>", filtrar_facturas_en_ventana) # Vincula la función de filtro a la pulsación de teclas

        # Botón para ver el PDF de la factura seleccionada
        btn_ver_pdf = tk.Button(vf, text="Ver PDF Seleccionado", bg="#007bff", fg="white",
                                 font=("sans", 10, "bold"), command=lambda: self.ver_pdf_factura(treef))
        btn_ver_pdf.place(x=10, y=420, width=200, height=40)

        # Nuevo botón para eliminar factura
        btn_eliminar_factura = tk.Button(vf, text="Eliminar Factura Seleccionada", bg="#dc3545", fg="white",
                                         font=("sans", 10, "bold"), command=lambda: self.eliminar_factura(treef))
        btn_eliminar_factura.place(x=220, y=420, width=250, height=40)

        # Nuevo botón para exportar todas las facturas
        btn_exportar_facturas = tk.Button(vf, text="Exportar Facturas", bg="#28a745", fg="white",
                                          font=("sans", 10, "bold"), command=self.exportar_todos_los_pdfs)
        btn_exportar_facturas.place(x=480, y=420, width=200, height=40)

        # Nuevo botón para limpiar PDFs de la base de datos
        btn_limpiar_pdfs = tk.Button(vf, text="Limpiar PDFs", bg="#ffc107", fg="black",
                                         font=("sans", 10, "bold"), command=lambda: self.limpiar_pdfs_en_bd(treef))
        btn_limpiar_pdfs.place(x=690, y=420, width=200, height=40)

        # Nuevo botón para "Cambio Factura" (Modificar Factura)
        btn_cambio_factura = tk.Button(vf, text="Cambio Factura", bg="#17a2b8", fg="white",
                                         font=("sans", 10, "bold"), command=lambda: self.modificar_factura(treef, vf))
        btn_cambio_factura.place(x=900, y=420, width=200, height=40)

        # NUEVO: Botón "Cierre de Día"
        btn_cierre_dia = tk.Button(vf, text="Cierre de Día", bg="#6f42c1", fg="white",
                                        font=("sans", 10, "bold"), command=self.abrir_calendario_cierre_dia)
        btn_cierre_dia.place(x=1110, y=420, width=170, height=40) # Posición al lado de "Cambio Factura"

    def modificar_factura(self, treef, ventana_facturas):
        """
        Carga la factura seleccionada en el panel principal para su modificación.
        """
        selected_item = treef.selection()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Seleccione una factura para modificar.")
            return

        # Obtener el número de factura del elemento seleccionado (columna 'Factura' es la segunda, índice 1)
        factura_numero_a_modificar = treef.item(selected_item[0], "values")[1]

        confirmacion = messagebox.askyesno(
            "Confirmar Modificación",
            f"¿Está seguro de que desea modificar la factura número {factura_numero_a_modificar}?\nEsto cargará la venta en el panel principal."
        )

        if confirmacion:
            self.cargar_venta_para_modificacion(factura_numero_a_modificar)
            ventana_facturas.destroy() # Cerrar la ventana de facturas registradas
            messagebox.showinfo("Modificación Iniciada",
                                 f"Factura {factura_numero_a_modificar} cargada para modificación.")

    def cargar_venta_para_modificacion(self, factura_numero):
        """
        Carga los detalles de una factura existente en el Treeview principal de ventas
        y prepara la interfaz para la modificación.
        """
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()

            # 1. Limpiar el Treeview actual de la venta
            for item in self.tree.get_children():
                self.tree.delete(item)
            self.label_suma_total.config(text="Total a pagar: COP 0")

            # 2. Recuperar los ítems de la factura y devolverlos al inventario
            c.execute("SELECT nombre_articulo, valor_articulo, cantidad, subtotal, referencia_producto, cliente_documento, cliente_documento_tipo FROM ventas WHERE factura = ?", (factura_numero,))
            items_de_factura = c.fetchall()

            # Almacenar los items originales para referencia (aunque la reconciliación de inventario se hace aquí)
            self.original_invoice_items_for_reconciliation = []

            for item in items_de_factura:
                prod_nombre, precio, cant, sub, prod_referencia, cliente_doc, cliente_doc_tipo = item
                self.original_invoice_items_for_reconciliation.append((prod_nombre, precio, cant, sub, prod_referencia, cliente_doc, cliente_doc_tipo))

                # Devolver cantidades al inventario, solo si no es un producto no registrado
                if prod_referencia and not prod_referencia.startswith("UNREG-") and not prod_referencia.startswith("AUTO-UNREG-"):
                    c.execute("UPDATE inventario SET cantidad = cantidad + ? WHERE referencia = ?", (int(cant), prod_referencia))
            conn.commit() # Confirmar la devolución al inventario

            # 3. Cargar los ítems en el Treeview principal
            for item in items_de_factura:
                prod_nombre, precio, cant, sub, prod_referencia, _, _ = item # Ignorar cliente_doc y cliente_doc_tipo aquí
                self.tree.insert("", "end", values=(prod_nombre, f"{precio:.0f}", cant, f"{sub:.0f}", prod_referencia))
            self.actualizar_total()

            # 4. Establecer el número de factura en el campo principal
            self.numero_factura.set(factura_numero)

            # 5. Cargar la información del cliente
            if items_de_factura:
                # Tomar la información del cliente del primer item de la factura (debería ser consistente)
                _, _, _, _, _, cliente_documento, cliente_documento_tipo = items_de_factura[0]

                self.entry_documento_var.set(cliente_documento if cliente_documento else "")
                self.document_type_var.set(cliente_documento_tipo if cliente_documento_tipo else "C.C.")

                if cliente_documento:
                    c.execute("SELECT nombre_cliente, telefono, correo FROM cliente WHERE documento = ?", (cliente_documento,))
                    cliente_data = c.fetchone()
                    if cliente_data:
                        nombre_cliente, telefono, correo = client_data
                        self.entry_cliente_var.set(nombre_cliente if nombre_cliente else "")
                        self.entry_telefono_var.set(telefono if telefono else "")
                        self.entry_correo_var.set(correo if correo else "")
                    else:
                        # Si el cliente no se encuentra en la tabla 'cliente' pero sí en 'ventas'
                        # (caso de cliente final sin registro completo, o datos inconsistentes)
                        self.entry_cliente_var.set("Cliente Final")
                        self.entry_telefono_var.set("")
                        self.entry_correo_var.set("")
                else:
                    self.entry_cliente_var.set("Cliente Final")
                    self.entry_telefono_var.set("")
                    self.entry_correo_var.set("")
                    self.document_type_var.set("C.C.")

            else:
                # Si la factura está vacía (no debería pasar si se selecciona una factura existente)
                self.entry_cliente_var.set("Cliente Final")
                self.entry_telefono_var.set("")
                self.entry_correo_var.set("")
                self.document_type_var.set("C.C.")

            # 6. Establecer el modo de modificación
            self.modifying_invoice = True
            self.boton_pagar.config(text="Actualizar Factura") # Cambiar texto del botón
            self.boton_siguiente.config(state="disabled") # Deshabilitar "Nueva Venta"

        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al cargar la factura para modificación: {e}")
            if conn:
                conn.rollback() # Deshacer si algo falla
            self.nueva_ventana_venta() # Volver al estado de nueva venta
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error inesperado al cargar la factura: {e}")
            self.nueva_ventana_venta() # Volver al estado de nueva venta
        finally:
            if conn:
                conn.close()

    def eliminar_factura(self, treef):
        """
        Elimina la factura seleccionada (todos los artículos con el mismo número de factura)
        de la base de datos y devuelve la cantidad al inventario.
        """
        selected_item = treef.selection()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Seleccione una factura para eliminar.")
            return

        # Obtener el número de factura del elemento seleccionado
        # Asumimos que la columna 'Factura' es la segunda (índice 1) en el Treeview
        factura_numero_a_eliminar = treef.item(selected_item[0], "values")[1]

        confirmacion = messagebox.askyesno(
            "Confirmar Eliminación",
            f"¿Está seguro de que desea eliminar la factura número {factura_numero_a_eliminar} y todos sus artículos?\nEsta acción es irreversible."
        )

        if confirmacion:
            conn = None
            try:
                conn = sqlite3.connect(self.db_path)
                c = conn.cursor()

                # Paso 1: Recuperar los artículos de la factura antes de eliminarlos
                c.execute("SELECT referencia_producto, cantidad FROM ventas WHERE factura = ?", (factura_numero_a_eliminar,))
                items_to_return = c.fetchall()

                # Paso 2: Devolver las cantidades al inventario
                for ref_prod, qty in items_to_return:
                    if ref_prod and not ref_prod.startswith("UNREG-") and not ref_prod.startswith("AUTO-UNREG-"): # Solo si es un producto registrado
                        c.execute("UPDATE inventario SET cantidad = cantidad + ? WHERE referencia = ?", (qty, ref_prod))

                # Paso 3: Eliminar todos los registros de la tabla 'ventas' que pertenezcan a esta factura
                c.execute("DELETE FROM ventas WHERE factura = ?", (factura_numero_a_eliminar,))

                conn.commit()

                messagebox.showinfo("Éxito", f"Factura número {factura_numero_a_eliminar} eliminada exitosamente y cantidades devueltas al inventario.")
                self.cargar_facturas(treef) # Recargar el Treeview para mostrar los cambios
            except sqlite3.Error as e:
                messagebox.showerror("Error de BD", f"Error al eliminar la factura o devolver al inventario: {e}")
                if conn:
                    conn.rollback()
            except Exception as e:
                messagebox.showerror("Error", f"Ocurrió un error inesperado al eliminar la factura: {e}")
            finally:
                if conn:
                    conn.close()

    def cargar_facturas(self, tree):
        """Carga todas las facturas registradas en la base de datos en el Treeview de la ventana de facturas."""
        for item in tree.get_children():
            tree.delete(item)

        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()
            # RESTAURADO: Seleccionar las nuevas columnas de la tabla 'ventas'
            c.execute("SELECT id, factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha, referencia_producto, metodo_pago, tipo_transferencia, referencia_transferencia, pdf FROM ventas ORDER BY factura DESC, id ASC")
            for f in c.fetchall():
                tree.insert("", "end", values=f)
        except sqlite3.Error as e:
            messagebox.showerror("Error", f"Error al cargar facturas: {e}")
        finally:
            if conn:
                conn.close()

    def guardar_cliente(self, conn, cursor, documento_tipo):
        """
        Guarda los datos del cliente en la tabla 'cliente' de la BD.
        Si el documento ya existe, intenta actualizar los datos, de lo contrario, inserta uno nuevo.
        Recibe la conexión y el cursor para usar la misma transacción.

        NOTA: Si el campo 'documento' está vacío, no se intentará guardar o actualizar
        el cliente en la tabla 'cliente' debido a la restricción UNIQUE en 'documento'.
        Esto evita errores de base de datos.
        """
        datos = {
            'nombre': self.entry_cliente_var.get().strip(),
            'documento': self.entry_documento_var.get().strip(),
            'telefono': self.entry_telefono_var.get().strip(),
            'correo': self.entry_correo_var.get().strip(),
            'fecha_registro': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'documento_tipo': documento_tipo
        }

        # Si el número de documento está vacío, no se guarda el cliente en la tabla 'cliente'
        if not datos['documento']:
            print("Documento del cliente vacío. No se guardarán los detalles del cliente en la tabla 'cliente'.")
            return

        try:
            # Verificar si el documento ya existe en la tabla 'cliente'
            cliente_existente = None
            cursor.execute("SELECT id FROM cliente WHERE documento = ?", (datos['documento'],))
            cliente_existente = cursor.fetchone()

            if cliente_existente:
                # Actualizar cliente existente, incluyendo el tipo de documento
                cursor.execute(
                    """
                    UPDATE cliente
                    SET nombre_cliente = ?, telefono = ?, correo = ?, fecha_registro = ?, documento_tipo = ?
                    WHERE documento = ?
                    """,
                    (datos['nombre'], datos['telefono'], datos['correo'], datos['fecha_registro'], datos['documento_tipo'], datos['documento'])
                )
            else:
                # Insertar nuevo cliente, incluyendo el tipo de documento
                cursor.execute(
                    """
                    INSERT INTO cliente (nombre_cliente, documento, telefono, correo, fecha_registro, documento_tipo)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (datos['nombre'], datos['documento'], datos['telefono'], datos['correo'], datos['fecha_registro'], datos['documento_tipo'])
                )

            # No se hace commit aquí; el commit se realiza en procesar_pago_completo
        except sqlite3.Error as e:
            # Re-lanzar la excepción para que sea manejada por el bloque try/except superior
            raise
        except Exception as e:
            # Re-lanzar cualquier otra excepción
            raise

    def exportar_ventas_a_excel(self):
        """Exporta todas las ventas registradas en la base de datos a un archivo Excel."""
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            # Obtener todos los datos de la tabla 'ventas', incluyendo el tipo de documento del cliente
            # y uniendo con la tabla 'cliente' para obtener la información del cliente
            query = """
                SELECT
                    v.factura,
                    COALESCE(c.nombre_cliente, 'Cliente Final') AS nombre_cliente, -- Usar COALESCE para 'Cliente Final'
                    v.cliente_documento_tipo AS tipo_documento,
                    v.cliente_documento AS numero_documento,
                    COALESCE(c.telefono, '') AS telefono_cliente, -- COALESCE para valores vacíos
                    COALESCE(c.correo, '') AS correo_cliente, -- COALESCE para valores vacíos
                    v.nombre_articulo,
                    v.valor_articulo,
                    v.cantidad,
                    v.subtotal,
                    v.fecha,
                    v.referencia_producto,
                    v.metodo_pago,
                    v.tipo_transferencia,
                    v.referencia_transferencia
                FROM
                    ventas v
                LEFT JOIN
                    cliente c ON v.cliente_documento = c.documento
                ORDER BY
                    v.factura DESC, v.fecha DESC
            """
            df = pd.read_sql_query(query, conn)

            # Determinar la ruta del escritorio del usuario
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            export_folder_path = os.path.join(desktop_path, "ventas")

            # Crear la carpeta "ventas" si no existe
            os.makedirs(export_folder_path, exist_ok=True)

            # Definir el nombre del archivo Excel dentro de la nueva carpeta
            excel_file_name = f"reporte_ventas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            full_excel_path = os.path.join(export_folder_path, excel_file_name)

            # Exportar a Excel
            df.to_excel(full_excel_path, index=False, engine='openpyxl')

            messagebox.showinfo("Exportación Exitosa",
                                 f"Todas las ventas han sido exportadas a:\n'{full_excel_path}'.")

            # Abrir la carpeta de exportación
            if os.name == 'nt':
                os.startfile(export_folder_path)
            elif sys.platform == 'darwin':
                os.system(f"open {export_folder_path}")
            else:
                os.system(f"xdg-open {export_folder_path}")

        except sqlite3.Error as e:
            messagebox.showerror("Error de Base de Datos", f"No se pudieron cargar los datos de ventas: {e}")
        except Exception as e:
            messagebox.showerror("Error de Exportación", f"No se pudo exportar a Excel: {e}")
        finally:
            if conn:
                conn.close()

    def ver_pdf_factura(self, tree):
        """Recupera y abre el PDF de la factura seleccionada desde la base de datos."""
        selected_item = tree.selection()
        if not selected_item:
            messagebox.showwarning("Advertencia", "Seleccione una factura para ver el PDF.")
            return

        # Obtener el ID de la factura seleccionada (asumiendo que el ID es la primera columna)
        factura_id = tree.item(selected_item, "values")[0]
        factura_num = tree.item(selected_item, "values")[1]

        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()
            # Seleccionar el BLOB del PDF
            c.execute("SELECT pdf FROM ventas WHERE id = ?", (factura_id,))
            result = c.fetchone()

            if result and result[0]: # Verificar si el BLOB del PDF existe
                pdf_blob = result[0]

                # Crear un archivo temporal para guardar el PDF
                temp_pdf_path = f"temp_factura_{factura_num}_{datetime.now().strftime('%Y%m%d%H%M%S')}.pdf"
                with open(temp_pdf_path, "wb") as f:
                    f.write(pdf_blob)

                messagebox.showinfo("Éxito", f"PDF de la factura {factura_num} guardado temporalmente en '{temp_pdf_path}'. Abriendo...")

                # Abrir el archivo PDF temporal
                if os.name == 'nt':
                    os.startfile(temp_pdf_path)
                elif sys.platform == 'darwin':
                    os.system(f"open {temp_pdf_path}")
                else:
                    os.system(f"xdg-open {temp_pdf_path}")
            else:
                messagebox.showinfo("Información", "No se encontró un PDF asociado a la factura seleccionada.")
                print(f"DEBUG: No PDF found for factura_id: {factura_id}")
        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al recuperar el PDF: {e}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el PDF: {e}")
        finally:
            if conn:
                conn.close()

    def exportar_todos_los_pdfs(self):
        """
        Exporta todos los PDFs de las facturas almacenados en la base de datos
        a una carpeta "facturas" en el escritorio del usuario.
        """
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()

            # Obtener todos los PDFs y sus números de factura de la tabla 'ventas'
            # Se usa DISTINCT para evitar duplicados si una factura tiene múltiples artículos
            c.execute("SELECT DISTINCT factura, pdf FROM ventas WHERE pdf IS NOT NULL")
            facturas_con_pdf = c.fetchall()

            if not facturas_con_pdf:
                messagebox.showinfo("Información", "No hay facturas con PDF para exportar.")
                return

            # Determinar la ruta del escritorio del usuario
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            export_folder_path = os.path.join(desktop_path, "facturas")

            os.makedirs(export_folder_path, exist_ok=True)

            exported_count = 0
            for factura_num, pdf_blob in facturas_con_pdf:
                if pdf_blob:
                    # Generar un nombre de archivo único para cada PDF
                    filename = f"factura_{factura_num}_{datetime.now().strftime('%Y%m%d%H%M%S')}.pdf"
                    file_path = os.path.join(export_folder_path, filename)

                    with open(file_path, "wb") as f:
                        f.write(pdf_blob)
                    exported_count += 1

            messagebox.showinfo("Exportación Completa",
                                 f"Se han exportado {exported_count} facturas a la carpeta:\n{export_folder_path}")

            # Abrir la carpeta de exportación
            if os.name == 'nt':
                os.startfile(export_folder_path)
            elif sys.platform == 'darwin':
                os.system(f"open {export_folder_path}")
            else:
                os.system(f"xdg-open {export_folder_path}")

        except sqlite3.Error as e:
            messagebox.showerror("Error de Base de Datos", f"Error al recuperar PDFs para exportar: {e}")
        except Exception as e:
            messagebox.showerror("Error de Exportación", f"No se pudieron exportar los PDFs: {e}")
        finally:
            if conn:
                conn.close()

    def limpiar_pdfs_en_bd(self, treef):
        """
        Elimina todos los datos BLOB de PDF de la tabla 'ventas' en la base de datos.
        Esto no elimina las entradas de la factura, solo el archivo PDF asociado.
        """
        confirmacion = messagebox.askyesno(
            "Confirmar Limpieza de PDFs",
            "¿Está seguro de que desea eliminar TODOS los archivos PDF almacenados en la base de datos?\nEsta acción es irreversible y no afectará los PDFs exportados previamente."
        )

        if confirmacion:
            conn = None
            try:
                conn = sqlite3.connect(self.db_path)
                c = conn.cursor()

                # Actualizar la columna 'pdf' a NULL para todos los registros en la tabla 'ventas'
                c.execute("UPDATE ventas SET pdf = NULL WHERE pdf IS NOT NULL")

                conn.commit()

                messagebox.showinfo("Éxito", "Todos los archivos PDF han sido eliminados de la base de datos.")
                self.cargar_facturas(treef) # Recargar el Treeview para reflejar que los PDFs ya no están
            except sqlite3.Error as e:
                messagebox.showerror("Error de BD", f"Error al limpiar PDFs de la base de datos: {e}")
                if conn:
                    conn.rollback()
            except Exception as e:
                messagebox.showerror("Error", f"Ocurrió un error inesperado al limpiar los PDFs: {e}")
            finally:
                if conn:
                    conn.close()

    def abrir_calendario_cierre_dia(self):
        """
        Abre una ventana de calendario para que el usuario seleccione una fecha
        para generar el reporte de cierre de día.
        """
        if Calendar is None:
            messagebox.showerror("Error", "La librería 'tkcalendar' no está instalada. No se puede abrir el calendario.")
            return

        top = Toplevel(self)
        top.title("Seleccionar Fecha")
        top.geometry("300x300")
        top.config(bg="#C6D9E3")
        top.resizable(False, False)
        top.grab_set()
        top.focus_set()

        cal = Calendar(top, selectmode='day',
                        year=datetime.now().year,
                        month=datetime.now().month,
                        day=datetime.now().day,
                        date_pattern='yyyy-mm-dd')
        cal.pack(pady=20)

        def get_selected_date():
            selected_date_str = cal.get_date()
            selected_date = datetime.strptime(selected_date_str, '%Y-%m-%d').date()
            top.destroy()
            self.generar_cierre_dia_pdf_reporte(selected_date)

        tk.Button(top, text="Generar Reporte", command=get_selected_date, bg="#4CAF50", fg="white", font="sans 10 bold").pack(pady=10)

    def generar_cierre_dia_pdf_reporte(self, selected_date):
        """
        Genera el reporte de cierre de día en formato PDF para la fecha seleccionada.
        """
        print(f"DEBUG: Generando reporte de cierre de día para la fecha: {selected_date}")
        conn = None
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()

            # Obtener todas las ventas para la fecha seleccionada
            # Asumimos que la columna 'fecha' en la BD está en formato 'YYYY-MM-DD HH:MM:SS'
            query_date_str = selected_date.strftime('%Y-%m-%d')
            print(f"DEBUG: Consultando ventas para la fecha: {query_date_str}")
            c.execute("""
                SELECT
                    factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha,
                    metodo_pago, tipo_transferencia, referencia_transferencia,
                    cliente_documento, cliente_documento_tipo -- Agregamos cliente info para el reporte
                FROM
                    ventas
                WHERE
                    STRFTIME('%Y-%m-%d', fecha) = ?
                ORDER BY
                    factura ASC, fecha ASC
            """, (query_date_str,))
            sales_data = c.fetchall()
            print(f"DEBUG: Ventas encontradas para {query_date_str}: {len(sales_data)}")

            if not sales_data:
                messagebox.showinfo("Información", f"No hay ventas registradas para el día {query_date_str}.")
                return

            # Procesar los datos para el reporte
            invoices_summary = {}
            total_ventas_dia = 0.0
            total_productos_dia = 0

            # Primero, agrupar los ítems por factura y calcular el total de cada factura
            for sale in sales_data:
                factura, nombre_articulo, valor_articulo, cantidad, subtotal, fecha, metodo_pago, tipo_transferencia, referencia_transferencia, cliente_documento, cliente_documento_tipo = sale

                if factura not in invoices_summary:
                    # Obtener nombre del cliente si está disponible en la tabla 'cliente'
                    client_name = "Cliente Final"
                    client_tel = ""
                    client_email = ""
                    if cliente_documento:
                        c.execute("SELECT nombre_cliente, telefono, correo FROM cliente WHERE documento = ?", (cliente_documento,))
                        client_data = c.fetchone()
                        if client_data:
                            client_name, client_tel, client_email = client_data

                    invoices_summary[factura] = {
                        'items': [],
                        'metodo_pago': metodo_pago, # Asumimos que el método de pago es el mismo para toda la factura
                        'tipo_transferencia': tipo_transferencia,
                        'referencia_transferencia': referencia_transferencia,
                        'total_factura': 0.0,
                        'cliente_nombre': client_name,
                        'cliente_documento': cliente_documento,
                        'cliente_documento_tipo': cliente_documento_tipo,
                        'cliente_telefono': client_tel,
                        'cliente_correo': client_email,
                        'fecha_factura': fecha # Guardar la fecha completa de la primera entrada de la factura
                    }

                invoices_summary[factura]['items'].append({
                    'nombre': nombre_articulo,
                    'valor': valor_articulo,
                    'cantidad': cantidad,
                    'subtotal': subtotal
                })
                invoices_summary[factura]['total_factura'] += subtotal
                total_productos_dia += cantidad # Sumar todas las unidades vendidas

            # Calcular los totales de efectivo y transferencia sumando los totales de las facturas
            total_efectivo = 0.0
            total_transferencia = 0.0
            for factura_num, invoice_data in invoices_summary.items():
                if invoice_data['metodo_pago'] == "Efectivo":
                    total_efectivo += invoice_data['total_factura']
                elif invoice_data['metodo_pago'] == "Transferencia":
                    total_transferencia += invoice_data['total_factura']
                # total_ventas_dia se calcula sumando los totales de las facturas al final
                # para evitar duplicaciones si una factura tiene múltiples ítems.

            # Asegurarse de que total_ventas_dia se calcule una sola vez sumando los totales de las facturas
            total_ventas_dia = sum(inv['total_factura'] for inv in invoices_summary.values())


            print(f"DEBUG: Resumen de facturas procesado: {len(invoices_summary)} facturas.")
            print(f"DEBUG: Total ventas del día: {total_ventas_dia}")
            print(f"DEBUG: Total efectivo: {total_efectivo}")
            print(f"DEBUG: Total transferencia: {total_transferencia}")

            # Generar el PDF de cierre de día
            pdf_buffer = io.BytesIO()
            doc_template = SimpleDocTemplate(pdf_buffer,
                                             pagesize=portrait(A4),
                                             leftMargin=20*mm, rightMargin=20*mm,
                                             topMargin=20*mm, bottomMargin=20*mm)
            styles = getSampleStyleSheet()

            # --- Modificar estilos existentes para el reporte de cierre de día ---
            styles['h1'].fontName = 'Helvetica-Bold'
            styles['h1'].fontSize = 16
            styles['h1'].alignment = TA_CENTER

            styles['h2'].fontName = 'Helvetica-Bold'
            styles['h2'].fontSize = 14
            styles['h2'].alignment = TA_CENTER

            styles['h3'].fontName = 'Helvetica-Bold'
            styles['h3'].fontSize = 12
            styles['h3'].alignment = TA_LEFT

            styles['Normal'].fontName = 'Helvetica'
            styles['Normal'].fontSize = 10
            styles['Normal'].alignment = TA_LEFT

            story = []

                        # --- Encabezado de la Empresa ---
            company_name = "Miscelanea y Ferroelectricos RyR"
            company_nit = "NIT: 6102866-1"
            company_address = "Calle 71 #1a3-30 bloq 148 Local 102"
            company_tel = "TEL: 3163359205 - 3166140690"
            company_email = "ferreteriaryr194@gmail.com"
            company_regimen = "Regimen: comun"
            company_factura = "Factura POS"  # ✅ agregado

            # --- Logo de la Empresa ---
            try:
                logo_path = os.path.join(self.bundled_assets_path, "imagenes", "logoferreteriaRyR.png")
                if os.path.exists(logo_path):
                    pil_img = Image.open(logo_path)
                    # Redimensionar el logo para el reporte A4 (ej. 50mm de ancho)
                    target_width_mm = 50
                    mm_to_px = 96 / 25.4 # Assuming 96 DPI
                    target_width_px = int(target_width_mm * mm_to_px)
                    pil_img.thumbnail((target_width_px, target_width_px * pil_img.height / pil_img.width), Image.Resampling.LANCZOS)

                    img_byte_arr = io.BytesIO()
                    pil_img.save(img_byte_arr, format='PNG')
                    img_byte_arr.seek(0)

                    img = RlImage(img_byte_arr)
                    # ReportLab expects dimensions in points (1 inch = 72 points)
                    # Convert px to pt
                    img.drawWidth = pil_img.width * (72 / 96)
                    img.drawHeight = pil_img.height * (72 / 96)

                    img.hAlign = 'CENTER'
                    story.append(img)
                    story.append(Spacer(1, 5*mm))
            except Exception as e:
                print(f"Error al insertar el logo en el PDF de cierre de día: {e}")

            story.append(Paragraph(company_name, styles['h1']))
            story.append(Paragraph(company_nit, styles['Normal']))
            story.append(Paragraph(company_address, styles['Normal']))
            story.append(Paragraph(company_tel, styles['Normal']))
            story.append(Paragraph(company_email, styles['Normal']))
            story.append(Paragraph(company_regimen, styles['Normal']))
            story.append(Paragraph(company_factura, styles['Normal']))  # ✅ agregado
            story.append(Spacer(1, 10*mm))


            # --- Título del Reporte ---
            story.append(Paragraph("<b>Resumen de Ventas del Día</b>", styles['h2']))
            story.append(Paragraph(f"<b>Fecha:</b> {selected_date.strftime('%d-%m-%Y')}", styles['Normal']))
            story.append(Spacer(1, 5*mm))
            story.append(Paragraph("-" * 80, styles['Normal'])) # Separador
            story.append(Spacer(1, 5*mm))

            # --- Listado de Facturas del Día ---
            for factura_num in sorted(invoices_summary.keys()):
                invoice = invoices_summary[factura_num]
                story.append(Paragraph(f"<b>Factura No: {factura_num}</b>", styles['h3']))
                # Formatear la fecha de la factura para mostrar solo la hora si es del mismo día, o fecha y hora si es diferente
                factura_datetime = datetime.strptime(invoice['fecha_factura'], "%Y-%m-%d %H:%M:%S")
                if factura_datetime.date() == selected_date:
                    story.append(Paragraph(f"Hora Factura: {factura_datetime.strftime('%H:%M:%S')}", styles['Normal']))
                else:
                    story.append(Paragraph(f"Fecha y Hora Factura: {factura_datetime.strftime('%d-%m-%Y %H:%M:%S')}", styles['Normal']))


                # Información del Cliente de la factura
                if invoice['cliente_nombre'] and invoice['cliente_nombre'] != "Cliente Final":
                    story.append(Paragraph(f"Cliente: {invoice['cliente_nombre']}", styles['Normal']))
                    if invoice['cliente_documento'] and invoice['cliente_documento_tipo']:
                        story.append(Paragraph(f"Documento: {invoice['cliente_documento_tipo']} {invoice['cliente_documento']}", styles['Normal']))
                    if invoice['cliente_telefono']:
                        story.append(Paragraph(f"Teléfono: {invoice['cliente_telefono']}", styles['Normal']))
                    if invoice['cliente_correo']:
                        story.append(Paragraph(f"Correo: {invoice['cliente_correo']}", styles['Normal']))
                else:
                    story.append(Paragraph(f"Cliente: Cliente Final", styles['Normal']))
                    if invoice['cliente_documento'] and invoice['cliente_documento_tipo']:
                        story.append(Paragraph(f"Documento: {invoice['cliente_documento_tipo']} {invoice['cliente_documento']}", styles['Normal']))

                # Detalles de pago de la factura
                payment_details = f"Método: {invoice['metodo_pago']}"
                if invoice['metodo_pago'] == "Transferencia":
                    payment_details += f" ({invoice['tipo_transferencia']} - {invoice['referencia_transferencia']})"
                story.append(Paragraph(payment_details, styles['Normal']))

                # Tabla de artículos para esta factura
                items_data = [['Producto', 'Cant', 'Valor Unit.', 'Subtotal']]
                for item in invoice['items']:
                    items_data.append([
                        Paragraph(item['nombre'], styles['Normal']),
                        str(item['cantidad']),
                        f"{item['valor']:,.0f}",
                        f"{item['subtotal']:,.0f}"
                    ])

                table = Table(items_data, colWidths=[180, 50, 80, 80])
                table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), '#DDDDDD'),
                    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
                    ('GRID', (0, 0), (-1, -1), 0.25, 'black'),
                    ('ALIGN', (1,0), (1,-1), 'CENTER'),
                    ('ALIGN', (2,0), (2,-1), 'RIGHT'),
                    ('ALIGN', (3,0), (3,-1), 'RIGHT'),
                ]))
                story.append(table)
                story.append(Paragraph(f"<b>Total Factura {factura_num}: COP {invoice['total_factura']:,.0f}</b>", styles['Normal']))
                story.append(Spacer(1, 5*mm))
                story.append(Paragraph("-" * 80, styles['Normal'])) # Separador entre facturas
                story.append(Spacer(1, 5*mm))

            # --- Resumen de Formas de Pago del Día ---
            story.append(Paragraph("<b>Formas de Pago del Día</b>", styles['h3']))
            story.append(Paragraph(f"Efectivo: COP {total_efectivo:,.0f}", styles['Normal']))
            story.append(Paragraph(f"Transferencia: COP {total_transferencia:,.0f}", styles['Normal']))
            story.append(Spacer(1, 5*mm))
            story.append(Paragraph("-" * 80, styles['Normal'])) # Separador
            story.append(Spacer(1, 5*mm))

            # --- Resumen Final del Día ---
            story.append(Paragraph("<b>Resumen Final del Día</b>", styles['h3']))
            story.append(Paragraph(f"Total Ventas: COP {total_ventas_dia:,.0f}", styles['h2']))
            story.append(Paragraph(f"Total Productos Vendidos: {total_productos_dia}", styles['Normal']))
            story.append(Spacer(1, 10*mm))
            story.append(Paragraph("Gracias por su trabajo!", styles['h3']))

            # Construir el PDF
            doc_template.build(story)
            pdf_buffer.seek(0)
            pdf_data = pdf_buffer.getvalue()

            # Guardar y abrir el PDF temporalmente
            temp_pdf_path = f"cierre_dia_{query_date_str}.pdf"
            try:
                with open(temp_pdf_path, "wb") as f:
                    f.write(pdf_data)

                messagebox.showinfo("Reporte Generado", f"Reporte de cierre de día para {query_date_str} guardado en '{temp_pdf_path}'. Abriendo...")

                if os.name == 'nt':
                    os.startfile(temp_pdf_path)
                elif sys.platform == 'darwin':
                    os.system(f"open {temp_pdf_path}")
                else:
                    os.system(f"xdg-open {temp_pdf_path}")
            except Exception as e:
                messagebox.showerror("Error al abrir PDF", f"No se pudo abrir el reporte de cierre de día: {e}")

        except sqlite3.Error as e:
            messagebox.showerror("Error de BD", f"Error al generar el reporte de cierre de día: {e}")
            print(f"ERROR: SQLite Error al generar reporte de cierre de día: {e}")
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error inesperado al generar el reporte: {e}")
            print(f"ERROR: Error inesperado al generar reporte de cierre de día: {e}")
        finally:
            if conn:
                conn.close()


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Sistema de Ventas")
    app = Ventas(root)
    root.mainloop()