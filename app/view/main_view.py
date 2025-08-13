# app/view/main_view.py

import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext

class MainView:
    """
    Define y controla todos los widgets de la interfaz gráfica.
    Delega todas las acciones al controlador.
    """
    def __init__(self, root, controller):
        self.root = root
        self.controller = controller
        self.root.title("Automatización de Envío de Nóminas")
        self.root.geometry("700x600")

        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")

        self._create_widgets()

    def _create_widgets(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Sección de Selección de Carpeta
        folder_frame = ttk.LabelFrame(main_frame, text="1. Seleccionar Carpeta de Trabajo", padding="10")
        folder_frame.pack(fill=tk.X, pady=5)
        self.folder_path_entry = ttk.Entry(folder_frame, width=60)
        self.folder_path_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        browse_button = ttk.Button(folder_frame, text="Seleccionar...", command=self.select_folder)
        browse_button.pack(side=tk.LEFT)

        # Sección de Configuración de Envío
        config_frame = ttk.LabelFrame(main_frame, text="2. Configuración del Envío", padding="10")
        config_frame.pack(fill=tk.X, pady=5)
        config_frame.columnconfigure(1, weight=1)

        ttk.Label(config_frame, text="Periodo de Pago:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=2)
        self.periodo_entry = ttk.Entry(config_frame)
        self.periodo_entry.grid(row=0, column=1, sticky=tk.EW, padx=5, pady=2)
        self.periodo_entry.insert(0, " ____ 202_")

        ttk.Label(config_frame, text="Correo Remitente:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=2)
        self.email_entry = ttk.Entry(config_frame)
        self.email_entry.grid(row=1, column=1, sticky=tk.EW, padx=5, pady=2)

        ttk.Label(config_frame, text="Contraseña:").grid(row=2, column=0, sticky=tk.W, padx=5, pady=2)
        self.password_entry = ttk.Entry(config_frame, show="*")
        self.password_entry.grid(row=2, column=1, sticky=tk.EW, padx=5, pady=2)

        # Botón de Inicio
        action_frame = ttk.Frame(main_frame, padding="10")
        action_frame.pack(fill=tk.X, pady=5)
        self.start_button = ttk.Button(action_frame, text="Iniciar Envío", command=self.controller.start_process)
        self.start_button.pack(pady=5)

        # Consola de Registro de Actividad
        log_frame = ttk.LabelFrame(main_frame, text="Registro de Actividad", padding="10")
        log_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        self.log_widget = scrolledtext.ScrolledText(log_frame, width=80, height=20, wrap=tk.WORD, state="disabled")
        self.log_widget.pack(fill=tk.BOTH, expand=True)

    def select_folder(self):
        """Maneja la selección de carpetas y actualiza el campo de texto."""
        folder_selected = filedialog.askdirectory()
        if folder_selected:
            self.folder_path_entry.delete(0, tk.END)
            self.folder_path_entry.insert(0, folder_selected)

    def log_message(self, message):
        """Inserta un mensaje en el widget de log de forma segura."""
        self.log_widget.config(state="normal")
        self.log_widget.insert(tk.END, message + "\n")
        self.log_widget.see(tk.END)  # Auto-scroll
        self.log_widget.config(state="disabled")