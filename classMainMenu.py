import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox
from classGestorInventario import GestorInventario
from classProductos import Producto

class MenuPrincipal:
    def __init__(self, root, excel_path, folder_path):
        self.root = root
        self.root.title("Warehouse System FJ")
        self.root.geometry("400x500")
        
        self.excel_path = excel_path
        self.folder_path = folder_path

        # 1. Cargar la lista de usuarios autorizados desde el Excel
        try:
            df_users = pd.read_excel(excel_path, sheet_name='Users')
            # Convertimos la columna a una lista y limpiamos espacios/minúsculas para comparar fácil
            self.lista_autorizada = df_users['User_code'].astype(str).str.strip().str.lower().tolist()
        except Exception as e:
            messagebox.showerror("Error", f"Could not load user list: {e}")
            self.lista_autorizada = []

        self.usuario_actual = tk.StringVar()
        self.usuario_actual.trace_add("write", self.validar_operador)

        self.setup_ui()

    def setup_ui(self):
        label_titulo = ttk.Label(self.root, text="MAIN MENU", font=("Arial", 18, "bold"))
        label_titulo.pack(pady=30)

        # Campo para el nombre del usuario
        frame_user = ttk.Frame(self.root)
        frame_user.pack(pady=10)
        self.lbl_nombre = ttk.Label(frame_user, text="Operator Name:")
        self.lbl_nombre.pack()
        self.entry_nombre = ttk.Entry(frame_user, textvariable=self.usuario_actual, width=30)
        self.entry_nombre.pack()
        # Vincular la tecla Enter para abrir el gestor a este boton y no a otros. 
        self.entry_nombre.bind('<Return>', lambda event: self.abrir_gestor())

        # Botón para abrir el Gestor de Inventario
        self.btn_gestor = ttk.Button(
            self.root, 
            text="📦 Open Inventory Manager", 
            width=30,
            state="disabled",
            command=self.abrir_gestor
        )
        self.btn_gestor.pack(pady=10)

        # Botón para futuras aplicaciones (ejemplo)
        self.btn_reportes = ttk.Button(
            self.root, 
            text="📊 View Reports (Coming Soon)", 
            width=30,
            state="disabled"
        )
        self.btn_reportes.pack(pady=10)

        # Botón para CRUD productos
        self.btn_crud_productos = ttk.Button(
            self.root, 
            text="🛠 Manage Products (CRUD)", 
            width=30, 
            state="disabled",
            command=self.abrir_CRUD
        )
        self.btn_crud_productos.pack(pady=10)

        # Botón Salir
        ttk.Button(self.root, text="Exit", width=10, command=self.root.quit).pack(side="bottom", pady=20)

    def validar_operador(self, *args):
        """Activa o desactiva el botón según si hay texto o no"""
        entrada = self.usuario_actual.get().strip().lower()
        
        if entrada in self.lista_autorizada:
            self.btn_gestor.config(state="normal")
            self.btn_crud_productos.config(state="normal")
            return True
        else:
            self.btn_gestor.config(state="disabled")
            self.btn_crud_productos.config(state="disabled")
            return False

    def abrir_gestor(self):
        if self.validar_operador():
            # Obtenemos el nombre tal cual se escribió (o formateado)
            operador_final = self.usuario_actual.get().strip().upper()
            # Instanciamos la clase del gestor pasándole la ventana principal como padre
            GestorInventario(self.root, self.excel_path, self.folder_path, operador_final)

            # Opcional: Ocultar el menú mientras el gestor está abierto
            self.root.withdraw()

    def abrir_CRUD(self):
        if self.validar_operador():
            # Obtenemos el nombre tal cual se escribió (o formateado)
            operador_final = self.usuario_actual.get().strip().upper()
            # Instanciamos la clase del gestor pasándole la ventana principal como padre
            Producto(self.root, self.excel_path, operador_final)

            # Opcional: Ocultar el menú mientras el gestor está abierto
            self.root.withdraw()
            