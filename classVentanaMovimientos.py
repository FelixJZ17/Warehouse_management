import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd

class VentanaMovimientos:
    def __init__(self, parent, excel_path, product_id, product_name):
        self.window = tk.Toplevel(parent)
        self.window.title(f"Movement History - {product_id}")
        self.window.geometry("900x500")
        
        self.excel_path = excel_path
        self.product_id = str(product_id)
        self.product_name = product_name

        self.setup_ui()
        self.cargar_y_filtrar_movimientos()

    def setup_ui(self):
        # Cabecera informativa
        header_frame = ttk.Frame(self.window, padding=10)
        header_frame.pack(fill="x")
        
        ttk.Label(header_frame, text=f"Product ID: {self.product_id}", font=("Arial", 10, "bold")).pack(side="left", padx=10)
        ttk.Label(header_frame, text=f"Description: {self.product_name}", font=("Arial", 10)).pack(side="left", padx=10)

        # Contenedor para la tabla y scrollbar
        table_frame = ttk.Frame(self.window)
        table_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Definición de columnas (Asegúrate de que coincidan con tu Excel 'Movs')
        columnas = ("date", "type", "qty", "operator", "ref")
        self.tree = ttk.Treeview(table_frame, columns=columnas, show="headings")
        
        # Encabezados
        self.tree.heading("date", text="Date & Time")
        self.tree.heading("type", text="Transaction Type")
        self.tree.heading("qty", text="Quantity")
        self.tree.heading("operator", text="User / Operator")
        self.tree.heading("ref", text="Reference / Notes")

        # Configuración de anchos y alineación
        self.tree.column("date", width=150, anchor="center")
        self.tree.column("type", width=120, anchor="center")
        self.tree.column("qty", width=80, anchor="center")
        self.tree.column("operator", width=120)
        self.tree.column("ref", width=300)

        # Scrollbar
        scrolly = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrolly.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrolly.pack(side="right", fill="y")

    def cargar_y_filtrar_movimientos(self):
        try:
            # Leer pestaña de movimientos
            df_movs = pd.read_excel(self.excel_path, sheet_name='Movs')
            
            # Normalización de columnas para evitar KeyErrors
            df_movs.columns = df_movs.columns.str.strip().str.lower()
            
            # Filtrar por el ID seleccionado
            # Usamos astype(str) para evitar problemas si el Excel lee IDs como números
            df_filtrado = df_movs[df_movs['product_id'].astype(str) == self.product_id].copy()

            if df_filtrado.empty:
                self.tree.insert("", "end", values=("No records", "-", "-", "-", "-"))
                return

            # Opcional: Ordenar por fecha si existe la columna 'date'
            if 'date' in df_filtrado.columns:
                df_filtrado['date'] = pd.to_datetime(df_filtrado['date'])
                df_filtrado = df_filtrado.sort_values(by='date', ascending=False)

            # Insertar en el Treeview
            for _, row in df_filtrado.iterrows():
                # Formatear fecha para que se vea limpia
                fecha_str = row['date'].strftime('%Y-%m-%d %H:%M') if isinstance(row['date'], pd.Timestamp) else row['date']
                
                self.tree.insert("", "end", values=(
                    fecha_str,
                    row.get('type', 'N/A').upper(),
                    row.get('quantity', 0),
                    row.get('operator', 'Unknown'),
                    row.get('reference', '-')
                ))

        except Exception as e:
            messagebox.showerror("Database Error", f"Error accessing movement history: {e}")