# app/model/payroll_processor.py

import pandas as pd
from mailmerge import MailMerge
from docx2pdf import convert
from pypdf import PdfReader, PdfWriter
from num2words import num2words
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime

class PayrollProcessor:
    """
    Maneja toda la lógica de negocio para el procesamiento de la nómina.
    
    """

    def __init__(self):
        # Constantes de configuración
        self.ARCHIVO_MAESTRO = 'Listado de correos.xlsx'
        self.ARCHIVO_CONCEPTOS = 'conceptos.xlsx'
        self.PLANTILLA_WORD = 'plantilla_desprendible_pago.docx'
        self.CARPETA_PDFS_SALIDA = 'nominas_generadas'
        self.SMTP_SERVER = 'smtp.office365.com'
        self.SMTP_PORT = 587

    def _formatear_moneda(self, valor):
        """Formatea un valor como moneda, devolviendo '' si es nulo."""
        if pd.notna(valor) and isinstance(valor, (int, float)):
            # Formatear sin el símbolo $ al inicio
            return f"{int(valor):,.0f}".replace(',', '.')
        return ''

    def _send_secure_email(self, remitente, password, destinatario, asunto, cuerpo, ruta_adjunto):
        """Lógica interna para enviar un correo."""
        try:
            msg = MIMEMultipart()
            msg['From'] = remitente
            msg['To'] = destinatario
            msg['Subject'] = asunto
            msg.attach(MIMEText(cuerpo, 'plain'))
            with open(ruta_adjunto, 'rb') as attachment:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f"attachment; filename= {os.path.basename(ruta_adjunto)}")
            msg.attach(part)
            
            server = smtplib.SMTP(self.SMTP_SERVER, self.SMTP_PORT)
            server.starttls()
            server.login(remitente, password)
            server.sendmail(remitente, destinatario, msg.as_string())
            server.quit()
            return True, f"-> Correo enviado exitosamente a {destinatario}"
        except smtplib.SMTPAuthenticationError:
            return False, "\n[ERROR DE AUTENTICACIÓN] Verifique su correo/contraseña o use una 'Contraseña de aplicación'."
        except Exception as e:
            return False, f"[ERROR DE ENVÍO] No se pudo enviar el correo a {destinatario}. Causa: {e}"

    def run_process(self, folder_path, periodo_pago, remitente_email, password, progress_callback):
        """
        El método principal que ejecuta todo el flujo de trabajo de la nómina.
        
        """
        try:
            progress_callback("--- Iniciando proceso de envío de desprendibles de nómina ---")
            progress_callback(f"Carpeta de trabajo: {folder_path}")

            path_maestro = os.path.join(folder_path, self.ARCHIVO_MAESTRO)
            path_conceptos = os.path.join(folder_path, self.ARCHIVO_CONCEPTOS)
            path_plantilla = os.path.join(folder_path, self.PLANTILLA_WORD)
            path_salida_pdfs = os.path.join(folder_path, self.CARPETA_PDFS_SALIDA)

            if not os.path.exists(path_salida_pdfs):
                os.makedirs(path_salida_pdfs)

            progress_callback("Cargando archivos Excel...")
            df_maestro = pd.read_excel(path_maestro)
            
            # Leer el archivo de conceptos detectando la fila de encabezados
            # Primero leemos todo el archivo sin encabezados
            df_temp = pd.read_excel(path_conceptos, header=None)
            
            # Buscamos la fila que contiene 'IDENTIFICACION' y 'EMPLEADO'
            header_row = -1
            for idx, row in df_temp.iterrows():
                if 'IDENTIFICACION' in [str(cell).strip().upper() for cell in row]:
                    header_row = idx
                    break
            
            if header_row == -1:
                raise ValueError("No se encontró la fila de encabezados en el archivo de conceptos")
                
            # Leemos el archivo nuevamente pero ahora usando la fila correcta como encabezado
            progress_callback(f"Encabezados encontrados en la fila {header_row + 1}")
            df_conceptos = pd.read_excel(path_conceptos, header=header_row)
            progress_callback("Archivos cargados correctamente.")
            
            # Asegurarse de que las columnas estén correctamente nombradas
            df_maestro.columns = df_maestro.columns.str.strip()
            df_conceptos.columns = df_conceptos.columns.str.strip()
            
            # Verificar que las columnas necesarias existen
            required_columns = ['IDENTIFICACION', 'EMPLEADO', 'SUELDO', 'CONCEPTO', 'RECEPTOR PAGO', 'CANTIDAD', 'DEVENGADOS', 'DESCUENTOS', 'SALDOS NETO']
            missing_columns = [col for col in required_columns if col not in df_conceptos.columns]
            if missing_columns:
                raise ValueError(f"Faltan las siguientes columnas en el archivo de conceptos: {', '.join(missing_columns)}")
                
            # Mostrar las columnas encontradas para diagnóstico
            progress_callback(f"Columnas encontradas en el archivo de conceptos: {', '.join(df_conceptos.columns)}")

            for index, employee in df_maestro.iterrows():
                id_employee = employee['IDENTIFICACION']
                password_pdf = str(id_employee)
                full_name = employee['Nombre']
                
                progress_callback(f"\nProcesando a: {full_name} ({id_employee})")
                
                # Filtrar conceptos por identificación del empleado
                employee_concepts = df_conceptos[df_conceptos['IDENTIFICACION'] == id_employee].copy()
                if employee_concepts.empty:
                    progress_callback(f"-> ADVERTENCIA: No se encontraron conceptos para el empleado. Se omitirá.")
                    continue
                
                payroll_details = []
                total_accrued = 0
                total_discount = 0

                for _, concept in employee_concepts.iterrows():
                    # Manejar todos los valores, si son NaN quedan vacíos
                    cantidad = concept.get('CANTIDAD')
                    cantidad_str = str(int(cantidad)) if pd.notna(cantidad) else ''
                    
                    # Para valores monetarios, solo formatear si no son NaN
                    devengados = concept.get('DEVENGADOS')
                    descuentos = concept.get('DESCUENTOS')
                    saldo_neto = concept.get('SALDOS NETO')
                    
                    # Formatear los valores monetarios
                    devengados_str = self._formatear_moneda(devengados) if pd.notna(devengados) else ''
                    descuentos_str = self._formatear_moneda(descuentos) if pd.notna(descuentos) else ''

                    payroll_details.append({
                        'CONCEPTO': str(concept.get('CONCEPTO', '')),
                        'CANTIDAD': cantidad_str,
                        'DEVENGADOS': devengados_str,
                        'DESCUENTOS': descuentos_str,
                        'SALDO_NETO': ''  # Dejamos el saldo neto vacío para todas las filas excepto el subtotal
                    })
                    
                    # Actualizar totales solo con valores no nulos
                    if pd.notna(devengados):
                        total_accrued += devengados
                    if pd.notna(descuentos):
                        total_discount += descuentos
                
                # Buscar el salario base por el concepto "ASIGNACION BASICA"
                base_salary_row = employee_concepts[employee_concepts['CONCEPTO'].str.contains("ASIGNACION BASICA", case=False, na=False)]
                base_salary = base_salary_row['DEVENGADOS'].iloc[0] if not base_salary_row.empty else 0
                
                net_pay_num = total_accrued - total_discount
                net_letters = f"{num2words(int(net_pay_num), lang='es').upper()} PESOS M/CTE"

                # Agregar subtotal
                payroll_details.append({
                    'CONCEPTO': 'SUBTOTAL PUESTO',
                    'CANTIDAD': '',
                    'DEVENGADOS': self._formatear_moneda(total_accrued),
                    'DESCUENTOS': self._formatear_moneda(total_discount),
                    'SALDO_NETO': self._formatear_moneda(net_pay_num)
                })

                # Agregar número de registro si existe una libranza
                libranza_row = employee_concepts[employee_concepts['CONCEPTO'].str.contains("LIBRANZAS", case=False, na=False)]
                if not libranza_row.empty:
                    num_registro = libranza_row.iloc[0].get('CANTIDAD')
                    if pd.notna(num_registro):
                        payroll_details.append({
                            'CONCEPTO': '    NÚMERO DE REGISTRO DE DETALLE PUESTO',
                            'CANTIDAD': str(int(num_registro)),
                            'DEVENGADOS': '',
                            'DESCUENTOS': '',
                            'SALDO_NETO': ''
                        })
                
                progress_callback("Rellenando plantilla de Word...")
                document = MailMerge(path_plantilla)
                document.merge(
                    NOMBRE_EMPLEADO=full_name, CEDULA=str(id_employee), PERIODO=periodo_pago,
                    BANCO=str(employee['Banco']), CUENTA=str(employee['Cuenta']), IDENTIFICACION=str(employee['IDENTIFICACION']), CARGO=str(employee['Cargo']),
                    DEPENDENCIA=str(employee['Dependencia']), SALARIO=self._formatear_moneda(base_salary),
                    NETO_LETRAS=net_letters, NETO_NUMERO=self._formatear_moneda(net_pay_num)
                )
                document.merge_rows('CONCEPTO', payroll_details)
                
                nombre_base = f'Desprendible_{full_name.replace(" ", "_")}_{periodo_pago.replace(" ", "_")}'
                ruta_docx_temp = os.path.join(path_salida_pdfs, f"temp_{nombre_base}.docx")
                ruta_pdf_temp = os.path.join(path_salida_pdfs, f"temp_{nombre_base}.pdf")
                ruta_pdf_final = os.path.join(path_salida_pdfs, f"{nombre_base}.pdf")
                
                document.write(ruta_docx_temp)
                
                progress_callback("Convirtiendo a PDF...")
                try:
                    # Asegurarse de que el archivo Word existe
                    if not os.path.exists(ruta_docx_temp):
                        raise FileNotFoundError(f"El archivo Word no se encontró en: {ruta_docx_temp}")
                    
                    # Verificar que el archivo Word no está vacío
                    if os.path.getsize(ruta_docx_temp) == 0:
                        raise ValueError(f"El archivo Word está vacío: {ruta_docx_temp}")
                        
                    progress_callback(f"Iniciando conversión de {os.path.basename(ruta_docx_temp)}")
                    convert(ruta_docx_temp, ruta_pdf_temp, keep_active=False)
                    
                    # Verificar que el PDF se creó correctamente
                    if not os.path.exists(ruta_pdf_temp):
                        raise FileNotFoundError(f"El PDF no se generó correctamente en: {ruta_pdf_temp}")
                        
                    progress_callback(f"PDF generado correctamente en: {os.path.basename(ruta_pdf_temp)}")
                except Exception as e:
                    progress_callback(f"Error al convertir a PDF: {str(e)}")
                    progress_callback("Intentando cerrar Word y reintentar la conversión...")
                    
                    # Intentar cerrar cualquier instancia de Word que pueda estar causando problemas
                    try:
                        import subprocess
                        subprocess.run(['taskkill', '/F', '/IM', 'WINWORD.EXE'], 
                                    stdout=subprocess.PIPE, 
                                    stderr=subprocess.PIPE)
                    except:
                        pass
                    
                    # Esperar un momento y reintentar
                    import time
                    time.sleep(2)
                    convert(ruta_docx_temp, ruta_pdf_temp, keep_active=False)

                progress_callback(f"Añadiendo contraseña al PDF...")
                reader = PdfReader(ruta_pdf_temp)
                writer = PdfWriter()
                for page in reader.pages:
                    writer.add_page(page)
                writer.encrypt(password_pdf)
                with open(ruta_pdf_final, "wb") as f_out:
                    writer.write(f_out)
                progress_callback(f"PDF final protegido generado: {os.path.basename(ruta_pdf_final)}")

                os.remove(ruta_docx_temp)
                os.remove(ruta_pdf_temp)

                asunto_correo = f"Desprendible de Pago - {periodo_pago} - {full_name}"
                cuerpo_correo = f"Estimado(a) {full_name},\n\nAdjunto encontrará su desprendible de pago.\n\nLa contraseña para abrir el document es su número de identificación.\n\nSaludos cordiales."
                
                success, message = self._send_secure_email(remitente_email, password, employee['Correo'], asunto_correo, cuerpo_correo, ruta_pdf_final)
                progress_callback(message)
                if not success:
                    return

            progress_callback("\n--- PROCESO COMPLETADO EXITOSAMENTE ---")

        except Exception as e:
            progress_callback(f"[ERROR INESPERADO] Ocurrió un error: {e}")