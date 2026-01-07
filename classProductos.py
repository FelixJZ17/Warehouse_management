import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet


from classExportDialog import ExportDialog
from classVentanaMovimientos import VentanaMovimientos


class Producto:
    def __init__(self, parent, excel_path, operador):
        self.window = tk.Toplevel(parent)
        self.window.title("Product Management - CRUD")
        self.window.geometry("1000x700")
        self.parent = parent
        
        self.excel_path = excel_path
        self.operador = operador
        
        # Cargar Datos
        self.cargar_datos()
        self.setup_ui()

        self.window.protocol("WM_DELETE_WINDOW", self.al_cerrar)

    def cargar_datos(self):
        try:
            self.df_prod = pd.read_excel(self.excel_path, sheet_name='Product_list')
            self.df_cat = pd.read_excel(self.excel_path, sheet_name='Categories')
            self.categorias = self.df_cat['Category_name'].tolist()
        except Exception as e:
            messagebox.showerror("Error", f"Could not load data: {e}")

    def setup_ui(self):
        # Frame contenedor superior que agrupa Formulario y Herramientas
        self.frame_superior_global = ttk.Frame(self.window)
        self.frame_superior_global.pack(fill="x", padx=10, pady=5)

        # --- FORMULARIO (Arriba) ---
        frame_form = ttk.LabelFrame(self.frame_superior_global, text="Product Details")
        frame_form.pack(side="left", fill="both", expand=True, padx=(0, 10))

        # Usaremos un grid para organizar los campos
        # Fila 0
        ttk.Label(frame_form, text="Product ID:").grid(row=0, column=0, padx=5, pady=5)
        self.lbl_id = ttk.Label(frame_form)
        self.lbl_id.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(frame_form, text="Category:").grid(row=0, column=2, padx=5, pady=5)
        self.cmb_cat = ttk.Combobox(frame_form, values=self.categorias, state="readonly")
        self.cmb_cat.grid(row=0, column=3, padx=5, pady=5)

        # Fila 1
        ttk.Label(frame_form, text="Barcode:").grid(row=1, column=0, padx=5, pady=5)
        self.ent_bar = ttk.Entry(frame_form)
        self.ent_bar.grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(frame_form, text="Desc Code:").grid(row=1, column=2, padx=5, pady=5)
        self.ent_desc_code = ttk.Entry(frame_form)
        self.ent_desc_code.grid(row=1, column=3, padx=5, pady=5)

        # Fila 2 (Descripción larga)
        ttk.Label(frame_form, text="Description:").grid(row=2, column=0, padx=5, pady=5)
        self.ent_desc = ttk.Entry(frame_form, width=50)
        self.ent_desc.grid(row=2, column=1, columnspan=3, padx=5, pady=5)

        # Fila 3 (Precios y Stock)
        ttk.Label(frame_form, text="Buy Cost:").grid(row=3, column=0, padx=5, pady=5)
        self.ent_buy = ttk.Entry(frame_form)
        self.ent_buy.grid(row=3, column=1, padx=5, pady=5)

        ttk.Label(frame_form, text="Sell Price:").grid(row=3, column=2, padx=5, pady=5)
        self.ent_sell = ttk.Entry(frame_form)
        self.ent_sell.grid(row=3, column=3, padx=5, pady=5)

        # Fila 4 (Status y URL)
        ttk.Label(frame_form, text="Min Stock:").grid(row=4, column=0, padx=5, pady=5)
        self.ent_min = ttk.Entry(frame_form)
        self.ent_min.grid(row=4, column=1, padx=5, pady=5)

        ttk.Label(frame_form, text="Active (Y/N):").grid(row=4, column=2, padx=5, pady=5)
        self.cmb_active = ttk.Combobox(frame_form, values=["Y", "N"], state="readonly")
        self.cmb_active.grid(row=4, column=3, padx=5, pady=5)

        # --- PANEL DE HERRAMIENTAS (Lado Derecho) ---
        self.frame_tools = ttk.LabelFrame(self.frame_superior_global, text="Tools", width=200)
        self.frame_tools.pack(side="right", fill="y")


        # Estado para el filtro de activos (Iniciado en Falso para no mostrar 'N')
        self.mostrar_inactivos = tk.BooleanVar(value=False)

        # Botón de Toggle para Activos/Inactivos
        self.btn_toggle_active = tk.Checkbutton(
            self.frame_tools, 
            text="Show Inactives (N)", 
            variable=self.mostrar_inactivos,
            command=self.filtrar_crud, # Refresca la tabla al cambiar
            relief="raised",
            pady=5
        )
        self.btn_toggle_active.pack(fill="x", padx=10, pady=10)

        # En setup_ui, dentro de self.frame_tools:
        ttk.Button(
            self.frame_tools,
            text="📥 Export Filtered", 
            command=self.exportar_filtro_dialogo
        ).pack(fill="x", padx=10, pady=10)
        
        ttk.Button(
            self.frame_tools, 
            text="📜 View Movements", 
            command=self.abrir_historial_producto # Nueva función de llamada
        ).pack(fill="x", padx=10, pady=10)

        # --- BOTONES DE ACCIÓN ---
        frame_btns = ttk.Frame(self.window)
        frame_btns.pack(pady=10)

        ttk.Button(frame_btns, text="Save New", command=self.crear_producto).pack(side="left", padx=5)
        ttk.Button(frame_btns, text="Update Selected", command=self.actualizar_producto).pack(side="left", padx=5)
        ttk.Button(frame_btns, text="Clear Form", command=self.limpiar_form).pack(side="left", padx=5)

        # --- BUSCADOR (Encima del Treeview) ---
        frame_search = ttk.Frame(self.window)
        frame_search.pack(fill="x", padx=10, pady=(10, 0))

        # Filtro por Categoría
        ttk.Label(frame_search, text="Filter by Category:").pack(side="left", padx=5)
        self.cmb_filter_cat = ttk.Combobox(frame_search, values=["ALL"] + self.categorias, state="readonly", width=20)
        self.cmb_filter_cat.set("ALL")
        self.cmb_filter_cat.pack(side="left", padx=5)
        
        # Vincular cambio de categoría al filtrado
        self.cmb_filter_cat.bind("<<ComboboxSelected>>", self.filtrar_crud)

        # Buscador de Texto
        ttk.Label(frame_search, text="🔍 Search (Description/ID/Barcode):", font=("Arial", 10, "bold")).pack(side="left", padx=5)
        self.ent_search_crud = ttk.Entry(frame_search)
        self.ent_search_crud.pack(side="left", fill="x", expand=True, padx=5)
        
        # Vincular el evento de escritura al método de filtrado
        self.ent_search_crud.bind("<KeyRelease>", self.filtrar_crud)

        # --- TABLA DE PRODUCTOS (Abajo) ---
        self.tree = ttk.Treeview(self.window, columns=("Product_id", "Barcode", "Category", "Desc_code", "product_description", "Current_Stock", "Active"), show="headings")
        self.tree.heading("Product_id", text="ID")
        self.tree.heading("Barcode", text="Barcode")
        self.tree.heading("Desc_code", text="Desc_code")
        self.tree.heading("Category", text="Category")
        self.tree.heading("product_description", text="Description")
        self.tree.heading("Current_Stock", text="Current Stock")
        self.tree.heading("Active", text="Active")

        self.tree.pack(fill="both", expand=True, padx=10, pady=10)

        self.tree.column("Product_id", width=5, minwidth=5)
        self.tree.column("Barcode", width=40, minwidth=5)
        self.tree.column("Desc_code", width=40, minwidth=5)
        self.tree.column("Category", width=40, minwidth=5)
        self.tree.column("product_description", width=250, minwidth=50) # La descripción es la más ancha
        self.tree.column("Current_Stock", width=30, minwidth=10)
        self.tree.column("Active", width=5, minwidth=2)
        
        self.tree.bind("<<TreeviewSelect>>", self.cargar_seleccion)
        self.refrescar_tabla()

        
    def al_cerrar(self):
        self.window.destroy()
        # Si ocultaste el menú con withdraw(), aquí lo recuperas con:
        self.parent.deiconify()
    
    def refrescar_tabla(self):
        # En lugar de insertar manualmente, llamamos al filtro 
        # para que respete lo que el usuario esté buscando
        self.filtrar_crud()

    def cargar_seleccion(self, event):
        item = self.tree.selection()
        if not item: return
        # Obtener ID y buscar en el DF para rellenar el formulario
        prod_id = self.tree.item(item)['values'][0]
        row = self.df_prod[self.df_prod['Product_id'] == prod_id].iloc[0]
        
        self.limpiar_form()
        self.lbl_id.config(text=row['Product_id'])
        self.cmb_cat.set(row['Category'])
        self.ent_bar.insert(0, row['Barcode'])
        self.ent_desc_code.insert(0, row['Desc_code'])
        self.ent_desc.insert(0, row['product_description'])
        self.ent_buy.insert(0, row['Buy_cost'])
        self.ent_sell.insert(0, row['Sell_price'])
        self.ent_min.insert(0, row['Stock_minimun'])
        self.cmb_active.set(row['Active'])

    def limpiar_form(self):
        self.lbl_id.config(text="")
        self.ent_bar.delete(0, tk.END)
        self.ent_desc_code.delete(0, tk.END)
        self.ent_desc.delete(0, tk.END)
        self.ent_buy.delete(0, tk.END)
        self.ent_sell.delete(0, tk.END)
        self.ent_min.delete(0, tk.END)
        self.cmb_cat.set("")
        self.cmb_active.set("")
        self.ent_search_crud.delete(0, tk.END) # Limpiar buscador

        self.refrescar_tabla()



    def crear_producto(self):
        # Lógica para añadir nueva fila al DF y guardar en Excel
        try:
            # 1. Generar ID automático (si es numérico)
            # Buscamos el valor máximo en la columna product_id y sumamos 1
            if not self.df_prod.empty:
                # Convertimos a numérico por si hay errores, y tomamos el max
                ultimo_id = pd.to_numeric(self.df_prod['Product_id'], errors='coerce').max()
                nuevo_id = int(ultimo_id) + 1 if not pd.isna(ultimo_id) else 1
            else:
                nuevo_id = 1
            
            # 2. Validar campos obligatorios (Categoría y Descripción)
            if not self.cmb_cat.get() or not self.ent_desc.get():
                messagebox.showwarning("Missing Data", "Category and Description are required.")
                return

            # Validar que no exista ya el ID
            if nuevo_id in self.df_prod['Product_id'].astype(str).values:
                messagebox.showerror("Error", "Product ID already exists!")
                return

            nueva_fila = {
                'Product_id': nuevo_id,
                'Category': self.cmb_cat.get(),
                'Barcode': self.ent_bar.get(),
                'Desc_code': self.ent_desc_code.get(),
                'product_description': self.ent_desc.get(),
                'Buy_cost': float(self.ent_buy.get() or 0),
                'Sell_price': float(self.ent_sell.get() or 0),
                'Stock_minimun': float(self.ent_min.get() or 0),
                'Current_Stock': 0, # Empieza en cero
                'Active': self.cmb_active.get(),
                'Product_url': "", # Puedes añadir campo si quieres
                'Created_by': self.operador,
                'Date_created': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'Last_modified': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'Last_modified_by': self.operador
            }

            self.df_prod = pd.concat([self.df_prod, pd.DataFrame([nueva_fila])], ignore_index=True)
            self.guardar_en_excel()
            messagebox.showinfo("Success", f"Product {nuevo_id} created successfully!")
            self.limpiar_form()
            
        except ValueError as e:
            messagebox.showerror("Format Error", "Please ensure Costs and Stock are numbers.")
        except Exception as e:
            messagebox.showerror("Error", f"Could not create product: {e}")

    def actualizar_producto(self):
        pid = self.lbl_id.cget("text").strip()
        if pid in self.df_prod['Product_id'].astype(str).values:
            idx = self.df_prod[self.df_prod['Product_id'].astype(str) == pid].index[0]
            
            # Actualizar campos
            self.df_prod.at[idx, 'Category'] = self.cmb_cat.get()
            self.df_prod.at[idx, 'Barcode'] = self.ent_bar.get()
            self.df_prod.at[idx, 'Desc_code'] = self.ent_desc_code.get()
            self.df_prod.at[idx, 'product_description'] = self.ent_desc.get()
            self.df_prod.at[idx, 'Buy_cost'] = float(self.ent_buy.get() or 0)
            self.df_prod.at[idx, 'Sell_price'] = float(self.ent_sell.get() or 0)
            self.df_prod.at[idx, 'Stock_minium'] = self.ent_desc.get()
            self.df_prod.at[idx, 'active'] = self.cmb_active.get()
            
            # Auditoría de modificación
            self.df_prod.at[idx, 'last_modified'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.df_prod.at[idx, 'last_modified_by'] = self.operador
            
            self.guardar_en_excel()
            messagebox.showinfo("Success", "Product updated")
        else:
            messagebox.showwarning("Warning", "Select a valid product first")

    def guardar_en_excel(self):
        try:
            # Usamos ExcelWriter con openpyxl para sobreescribir solo la hoja de productos
            with pd.ExcelWriter(self.excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                self.df_prod.to_excel(writer, sheet_name='Product_list', index=False)
            
            # Refrescamos la tabla visual para ver el nuevo producto
            self.refrescar_tabla()
        except PermissionError:
            messagebox.showerror("File Locked", "Please close the Excel file before saving.")

    def filtrar_crud(self, event=None):
        query_text = self.ent_search_crud.get().lower().strip()
        query_cat = self.cmb_filter_cat.get()
        solo_activos = not self.mostrar_inactivos.get() # Si el check está OFF, filtramos solo 'Y'
        
        # Limpiar tabla visual
        for item in self.tree.get_children():
            self.tree.delete(item)

        # 1. Base de datos completa
        df_filtrado = self.df_prod.copy()

        # 2. FILTRO DE ACTIVOS (Nuevo)
        if solo_activos:
            df_filtrado = df_filtrado[df_filtrado['Active'] == 'Y']

        # 3. Filtro de Categoría
        if query_cat != "ALL":
            df_filtrado = df_filtrado[df_filtrado['Category'].astype(str) == query_cat]

        # 4. Filtro de Texto
        if query_text:
            mask = (
                df_filtrado['Product_id'].astype(str).str.lower().str.contains(query_text) |
                df_filtrado['product_description'].str.lower().str.contains(query_text) |
                df_filtrado['Barcode'].astype(str).str.lower().str.contains(query_text)
            )
            df_filtrado = df_filtrado[mask]

        # Insertar los resultados filtrados
        for _, row in df_filtrado.iterrows():
            self.tree.insert("", "end", values=(
                row['Product_id'], 
                row["Barcode"],
                row["Category"],
                row["Desc_code"],
                row['product_description'], 
                row['Current_Stock'], 
                row['Active']
            ))

    def exportar_filtro_dialogo(self):
        # 1. Obtener los datos que están actualmente filtrados en el Treeview
        # En lugar de leer el Treeview, usamos la misma lógica de filtrado para obtener el DF
        df_a_exportar = self.obtener_df_filtrado() # Función auxiliar

        if df_a_exportar.empty:
            messagebox.showwarning("Export", "No data to export with current filters.")
            return

        # 2. Abrir diálogo de selección
        dialogo = ExportDialog(self.window, self.df_prod.columns.tolist())
        
        if dialogo.result:
            columnas, formato = dialogo.result
            df_final = df_a_exportar[columnas]
            
            if formato == "Excel":
                self.exportar_a_excel(df_final)
            else:
                self.exportar_a_pdf(df_final)

    def obtener_df_filtrado(self):
        """Retorna el DataFrame aplicando los filtros actuales del UI"""
        query_text = self.ent_search_crud.get().lower().strip()
        query_cat = self.cmb_filter_cat.get()
        solo_activos = not self.mostrar_inactivos.get()

        df = self.df_prod.copy()
        if solo_activos:
            df = df[df['Active'] == 'Y']
        if query_cat != "ALL":
            df = df[df['Category'] == query_cat]
        if query_text:
            mask = (df['Product_id'].astype(str).str.contains(query_text) | 
                    df['product_description'].str.lower().str.contains(query_text))
            df = df[mask]
        return df

    def exportar_a_excel(self, df):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            df.to_excel(path, index=False)
            messagebox.showinfo("Export", "Excel file saved successfully!")

    def exportar_a_pdf(self, df):
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            title="Save PDF Report"
        )
        if not path:
            return

        try:
            # Si hay muchas columnas, usamos orientación horizontal (landscape)
            doc = SimpleDocTemplate(path, pagesize=landscape(A4))
            elements = []
            styles = getSampleStyleSheet()

            # Título del Reporte
            titulo = Paragraph(f"Inventory Report - Operator: {self.operador}", styles['Title'])
            elements.append(titulo)
            elements.append(Spacer(1, 12))

            # Convertir DataFrame a Lista para ReportLab (incluyendo encabezados)
            data = [df.columns.tolist()] + df.values.tolist()

            # Crear la Tabla
            # Ajustamos el ancho de las columnas proporcionalmente
            tabla = Table(data, repeatRows=1)

            # Estilo de la Tabla
            style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.cadetblue), # Encabezado
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey) # Rejilla
            ])
            tabla.setStyle(style)
            
            elements.append(tabla)
            
            # Generar PDF
            doc.build(elements)
            messagebox.showinfo("Export Success", f"PDF Report generated successfully!")

        except Exception as e:
            messagebox.showerror("Export Error", f"Could not generate PDF: {e}")

    def abrir_historial_producto(self):
        # 1. Obtener ID del label y nombre del entry de descripción
        pid = self.lbl_id.cget("text").strip()
        pname = self.ent_desc.get().strip()

        if pid == "-" or not pid:
            messagebox.showwarning("Selection Required", "Please select a product from the table first.")
            return

        # 2. Instanciar la nueva clase
        VentanaMovimientos(self.window, self.excel_path, pid, pname)