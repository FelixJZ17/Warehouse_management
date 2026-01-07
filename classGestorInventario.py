import tkinter as tk
from tkinter import ttk, messagebox
import os
import fitz  # PyMuPDF
from PIL import Image, ImageTk
import pandas as pd

class GestorInventario:
    def __init__(self, parent, excel_path, folder_path, operador):
        self.window = tk.Toplevel(parent)
        self.parent = parent
        self.window.title(f"Inventory Manager - {operador}")
        self.window.geometry("1200x800")
        
        self.excel_path = excel_path
        self.folder_path = folder_path
        self.operador = operador
        self.pdf_doc = None
        self.current_page = 0
        
        # Cargar Datos de Excel
        self.df_productos = pd.read_excel(self.excel_path, sheet_name='Product_list')
        # Filtrar solo activos
        self.df_productos = self.df_productos[self.df_productos['Active'] == 'Y']

        self.setup_ui()
        self.actualizar_lista_archivos()

        self.window.protocol("WM_DELETE_WINDOW", self.al_cerrar)

    def setup_ui(self):
        # --- COLUMNA IZQUIERDA: ARCHIVOS ---
        self.frame_left = ttk.LabelFrame(self.window, text="Documents to process")
        self.frame_left.pack(side="left", fill="y", padx=5, pady=5)
        
        self.lista_archivos = tk.Listbox(self.frame_left, width=30)
        self.lista_archivos.pack(fill="both", expand=True)
        self.lista_archivos.bind('<<ListboxSelect>>', self.cargar_documento)

        # --- COLUMNA CENTRAL: VISOR PDF ---
        self.frame_center = ttk.LabelFrame(self.window, text="Preview")
        self.frame_center.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        self.canvas = tk.Canvas(self.frame_center, bg="gray")
        self.canvas.pack(fill="both", expand=True)
        
        btn_nav = ttk.Frame(self.frame_center)
        btn_nav.pack(fill="x")
        ttk.Button(btn_nav, text="Anterior", command=lambda: self.cambiar_pagina(-1)).pack(side="left")
        ttk.Button(btn_nav, text="Siguiente", command=lambda: self.cambiar_pagina(1)).pack(side="right")

        # --- COLUMNA DERECHA: REGISTRO ---
        self.frame_right = ttk.LabelFrame(self.window, text="Register movement")
        self.frame_right.pack(side="right", fill="y", padx=5, pady=5)

        ttk.Label(self.frame_right, text="Search Product:").pack()
        self.entry_busqueda = ttk.Entry(self.frame_right)
        self.entry_busqueda.pack(fill="x")
        self.entry_busqueda.bind('<KeyRelease>', self.filtrar_productos)

        btn_refresh = ttk.Button(self.frame_right, text="🔄 Refresh Products", command=self.refrescar_datos)
        btn_refresh.pack(fill="x", pady=5)

        self.list_prod = tk.Listbox(self.frame_right, height=15)
        self.list_prod.pack(fill="x")

        ttk.Label(self.frame_right, text="Quantity:").pack()
        self.entry_cant = ttk.Entry(self.frame_right)
        self.entry_cant.pack(fill="x")

        self.tipo_mov = tk.StringVar(value="SALIDA")
        ttk.Radiobutton(self.frame_right, text="Inbound (IN)", variable=self.tipo_mov, value="IN").pack()
        ttk.Radiobutton(self.frame_right, text="Sales (OUT)", variable=self.tipo_mov, value="OUT").pack()

        ttk.Button(self.frame_right, text="Save movement", command=self.grabar).pack(pady=20)

    def filtrar_productos(self, event=None):
        busqueda = self.entry_busqueda.get().lower()
        self.list_prod.delete(0, tk.END)
        
        # Si no hay búsqueda, mostramos todos los productos
        if not busqueda:
            filtrados = self.df_productos
        else:
            # Filtro por barcode, descripcion o código
            mask = (
                self.df_productos['Barcode'].astype(str).str.lower().str.contains(busqueda) |
                self.df_productos['product_description'].str.lower().str.contains(busqueda) |
                self.df_productos['Desc_code'].str.lower().str.contains(busqueda)
            )
            filtrados = self.df_productos[mask]
            
            for index, row in filtrados.iterrows():
                self.list_prod.insert(tk.END, f"{row['Desc_code']} - {row['product_description']}")

    def cargar_documento(self, event):
        seleccion = self.lista_archivos.get(self.lista_archivos.curselection())
        path = os.path.join(self.folder_path, seleccion)
        
        if path.lower().endswith(".pdf"):
            self.pdf_doc = fitz.open(path)
            self.current_page = 0
            self.mostrar_pagina()

    def mostrar_pagina(self):
        if self.pdf_doc:
            page = self.pdf_doc.load_page(self.current_page)
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)) # Zoom 1.5x
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            self.photo = ImageTk.PhotoImage(img)
            self.canvas.create_image(0, 0, anchor="nw", image=self.photo)

    def cambiar_pagina(self, delta):
        if self.pdf_doc:
            nueva = self.current_page + delta
            if 0 <= nueva < self.pdf_doc.page_count:
                self.current_page = nueva
                self.mostrar_pagina()

    def actualizar_lista_archivos(self):
        self.lista_archivos.delete(0, tk.END)
        for f in os.listdir(self.folder_path):
            if f.lower().endswith(('.pdf', '.png', '.jpg')):
                self.lista_archivos.insert(tk.END, f)

    def grabar(self):
        try:
            # 1. Validar selección de producto
            seleccion = self.list_prod.curselection()
            if not seleccion:
                messagebox.showwarning("Error", "Please, you must select a product from the list.")
                return
            
            # Obtener el ID del producto (asumiendo que es la primera parte del texto en el Listbox)
            texto_prod = self.list_prod.get(seleccion[0])
            id_producto = texto_prod.split(" - ")[0]
            
            # 2. Validar cantidad
            try:
                cantidad = float(self.entry_cant.get())
                if cantidad <= 0: raise ValueError
            except ValueError:
                messagebox.showwarning("Error", "Type an amount diferent to 0.")
                return

            # 3. Preparar los datos
            tipo = self.tipo_mov.get()
            nombre_archivo = self.lista_archivos.get(self.lista_archivos.curselection()) if self.lista_archivos.curselection() else "Manual"

            # 4. Leer el Excel completo para actualizar ambas pestañas
            with pd.ExcelWriter(self.excel_path, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                # Actualizar Pestaña Movimientos
                df_movs = pd.read_excel(self.excel_path, sheet_name='Movs')
                nueva_fila = pd.DataFrame([{
                    'id_mov': pd.Timestamp.now().strftime('%Y%m%d%H%M%S'),
                    'datetime': pd.Timestamp.now(),
                    'created_by': self.operador,
                    'Product_id': id_producto,
                    'type': tipo,
                    'Quantity': cantidad,
                    'Ref1': nombre_archivo,
                    'Processed': 'Y'
                }])
                df_movs = pd.concat([df_movs, nueva_fila], ignore_index=True)
                df_movs.to_excel(writer, sheet_name='Movs', index=False)

                # Actualizar Pestaña Productos (Stock Actual)
                df_prod = pd.read_excel(self.excel_path, sheet_name='Product_list')
                ajuste = cantidad if tipo == 'IN' else -cantidad
                df_prod.loc[df_prod['Desc_code'] == id_producto, 'Current_Stock'] += ajuste
                df_prod.to_excel(writer, sheet_name='Product_list', index=False)

            messagebox.showinfo("Success", f"Movement of {tipo} save successfully.")
            
            # Limpiar campos tras grabar
            self.entry_cant.delete(0, tk.END)
            self.entry_busqueda.delete(0, tk.END)
            self.filtrar_productos() # Refresca la lista de productos

        except PermissionError:
            messagebox.showerror("Error", "Excel file is open. Close it before prese on SAVE button.")
        except Exception as e:
            messagebox.showerror("Critical Error", f"Unable to save: {e}")

    def refrescar_datos(self):
        try:
            # Re-leer el Excel
            self.df_productos = pd.read_excel(self.excel_path, sheet_name='Product_list')
            
            # Limpiar y filtrar de nuevo
            self.df_productos.columns = self.df_productos.columns.str.strip().str.lower()
            if 'active' in self.df_productos.columns:
                self.df_productos = self.df_productos[self.df_productos['active'] == 'Y']
            
            # Limpiar buscador y lista visual
            self.entry_busqueda.delete(0, tk.END)
            self.filtrar_productos()
            
            messagebox.showinfo("Refresh", "Succesfully updated data.")
        
        except PermissionError:
            messagebox.showerror("Error", "Excel file is open. Unable to refresh.")
        except Exception as e:
            messagebox.showerror("Error", f"Error in refreshing: {e}")

    def al_cerrar(self):
        self.window.destroy()
        # Si ocultaste el menú con withdraw(), aquí lo recuperas con:
        self.parent.deiconify()