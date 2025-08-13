# src/main.py

import tkinter as tk
# Ajustamos la ruta de importación debido a la nueva estructura de carpetas
from controller.payroll_controller import PayrollController

def run_app():
    """Inicializa y corre la aplicación."""
    root = tk.Tk()
    app = PayrollController(root)
    root.mainloop()

if __name__ == "__main__":
    run_app()