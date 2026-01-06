import tkinter as tk
import os
from classGestorInventario import GestorInventario


if __name__ == "__main__":
    root = tk.Tk()
    # Ajusta estas rutas a tu OneDrive
    ruta_excel = r"C:\Users\FJges\OneDrive\Warehouse\Database_Warehouse.xlsx"
    ruta_pdfs = r"C:\Users\FJges\Downloads"

    app = GestorInventario(root, ruta_excel, ruta_pdfs)
    root.mainloop()