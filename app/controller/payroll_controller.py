# app/controller/payroll_controller.py

import threading
from model.payroll_processor import PayrollProcessor
from view.main_view import MainView

class PayrollController:
    """
    Conecta la Vista (interfaz de usuario) con el Modelo (lógica de negocio).
    """
    def __init__(self, root):
        self.model = PayrollProcessor()
        self.view = MainView(root, self)
        
    def start_process(self):
        """
        Inicia el proceso de nómina en un hilo separado para no congelar la GUI.
        """
        self.view.start_button.config(state="disabled")
        self.view.log_widget.config(state="normal")
        self.view.log_widget.delete(1.0, "end")
        self.view.log_widget.config(state="disabled")

        # Recolectar datos de la vista
        folder_path = self.view.folder_path_entry.get()
        periodo_pago = self.view.periodo_entry.get()
        remitente_email = self.view.email_entry.get()
        password = self.view.password_entry.get()

        # Validación de entrada
        if not all([folder_path, periodo_pago, remitente_email, password]):
            self.view.log_message("[ERROR] Todos los campos son obligatorios.")
            self.view.start_button.config(state="normal")
            return
            
        # Ejecutar el proceso del modelo en un hilo para mantener la GUI responsiva
        thread = threading.Thread(
            target=self.run_model_in_thread,
            args=(folder_path, periodo_pago, remitente_email, password)
        )
        thread.daemon = True
        thread.start()

    def run_model_in_thread(self, folder_path, periodo_pago, remitente_email, password):
        """Función que será ejecutada por el hilo."""
        try:
            # Ahora llamamos a run_process del modelo
            self.model.run_process(
                folder_path,
                periodo_pago,
                remitente_email,
                password,
                progress_callback=self.view.log_message # Pasamos el método de log de la vista como callback
            )
        finally:
            # Asegurarse de que el botón se reactive al final, incluso si hay un error
            self.view.start_button.config(state="normal")