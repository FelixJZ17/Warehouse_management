import tkinter as tk
from tkinter import ttk, simpledialog, filedialog, messagebox

class ExportDialog(tk.Toplevel):
    def __init__(self, parent, columnas_disponibles):
        super().__init__(parent)
        self.title("Export Options")
        self.geometry("400x400")
        self.result = None
        self.columnas_seleccionadas = {}

        self.transient(parent)
        self.grab_set()

        # 1. Contenedor principal
        main_container = ttk.Frame(self)
        main_container.pack(fill="both", expand=True, padx=10, pady=10)

        # 2. Canvas y Scrollbar
        self.canvas = tk.Canvas(main_container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_container, orient="vertical", command=self.canvas.yview)
        
        # 3. El Frame que contiene los checks
        self.scrollable_frame = ttk.Frame(self.canvas)

        # Vincular el scroll
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )

        # Crear la ventana dentro del canvas
        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")

        # Ajustar el ancho del frame interno al ancho del canvas
        self.canvas.bind('<Configure>', self._on_canvas_configure)

        self.canvas.configure(yscrollcommand=scrollbar.set)

        # Empaquetar Canvas y Scrollbar
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        # --- AÑADIR SOPORTE PARA RUEDA DEL RATÓN ---
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        # --- 2. AÑADIR LOS CHECKBUTTONS ---
        ttk.Label(self.scrollable_frame, text="Select Columns:", font=("Arial", 10, "bold")).pack(anchor="w", pady=5)
        for col in columnas_disponibles:
            var = tk.BooleanVar(value=True)
            self.columnas_seleccionadas[col] = var
            ttk.Checkbutton(self.scrollable_frame, text=col.replace('_', ' ').title(), variable=var).pack(anchor="w", padx=10)

        # --- 3. SELECCIÓN DE FORMATO (Fijo abajo) ---
        bottom_frame = ttk.Frame(self)
        bottom_frame.pack(fill="x", padx=10, pady=10)
        
        ttk.Separator(bottom_frame, orient="horizontal").pack(fill="x", pady=5)
        ttk.Label(bottom_frame, text="Select Format:", font=("Arial", 10, "bold")).pack(anchor="w")
        
        self.formato = tk.StringVar(value="Excel")
        ttk.Radiobutton(bottom_frame, text="Excel (.xlsx)", variable=self.formato, value="Excel").pack(side="left", padx=20)
        ttk.Radiobutton(bottom_frame, text="PDF (.pdf)", variable=self.formato, value="PDF").pack(side="left")

        # --- 4. BOTONES DE ACCIÓN ---
        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill="x", padx=10, pady=10)
        ttk.Button(btn_frame, text="Confirm Export", command=self.confirmar).pack(side="right", padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.destroy).pack(side="right")

        self.wait_window()

    def _on_canvas_configure(self, event):
        # Hace que el frame interno sea tan ancho como el canvas
        self.canvas.itemconfig(self.canvas_window, width=event.width)

    def _on_mousewheel(self, event):
        # Movimiento con la rueda del ratón
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")

    def confirmar(self):
        cols = [col for col, var in self.columnas_seleccionadas.items() if var.get()]
        if not cols:
            messagebox.showwarning("Warning", "Select at least one column.")
            return
        # Desvincular el evento del ratón antes de cerrar para evitar errores en otras ventanas
        self.canvas.unbind_all("<MouseWheel>")
        self.result = (cols, self.formato.get())
        self.destroy()