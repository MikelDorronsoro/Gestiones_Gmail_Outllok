"""
SCRIPT: Extractor de Adjuntos de Gmail
--------------------------------------
Este script automatiza la descarga de ficheros adjuntos desde una cuenta de Gmail,
filtrando por un remitente específico (PostaMail@laboralkutxa.com) y organizando
los archivos localmente en carpetas según el año del envío.

PASOS PREVIOS (IMPORTANTE):
1. Habilitar IMAP en Gmail:
   - Ve a Configuración (rueda dentada) -> Ver todos los ajustes.
   - Pestaña 'Reenvío y correo POP/IMAP'.
   - Asegúrate de que 'Acceso IMAP' esté en 'Habilitar IMAP'.
2. Crear Contraseña de Aplicación:
   - Ve a tu Cuenta de Google (Seguridad).
   - Necesitas tener activada la 'Verificación en 2 pasos'.
   - Busca 'Contraseñas de aplicación'.
   - Genera una para 'Correo' en tu 'Equipo Windows'.
3. Ejecutar el script:
   - Se abrirá una ventana para que selecciones la carpeta donde guardar los adjuntos.
4. Instalar dependencias:
   - Ejecuta: pip install python-dotenv

Módulos utilizados:
- imaplib: Permite la conexión con el servidor IMAP de Gmail para acceder a los correos.
- email: Biblioteca para parsear mensajes de correo y extraer sus componentes (cuerpo, adjuntos).
- os: Utilizado para la gestión de rutas y creación de carpetas en el sistema de archivos.
- email.header: Específicamente 'decode_header' para manejar nombres de archivos con caracteres especiales.
- datetime: Para procesar la fecha del correo y determinar el año correspondiente.
- dotenv: (Opcional) Facilita la carga de credenciales (correo/contraseña) desde un archivo .env por seguridad.
"""

import imaplib
import email
import os
from email.header import decode_header
import datetime
import tkinter as tk
from tkinter import filedialog
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

GMAIL_USER = os.getenv("GMAIL_USER") or "TU_CORREO@gmail.com"
GMAIL_PASS = os.getenv("GMAIL_PASS") or "TU_CONTRASEÑA_DE_APP"
#concretamos para los correos de PostaMail@laboralkutxa.com
SENDER_FILTER = "PostaMail@laboralkutxa.com"

def select_directory():
    # Ocultar la ventana principal de tkinter
    root = tk.Tk()
    root.withdraw()
    
    print("Por favor, selecciona la carpeta de destino en la ventana emergente...")
    folder_selected = filedialog.askdirectory(title="Selecciona la carpeta para los adjuntos")
    
    # Si el usuario cancela, terminar el proceso
    if not folder_selected:
        print("Operación cancelada: No se seleccionó ninguna carpeta.")
        return None
        
    return folder_selected

def clean(text):
    # Limpia caracteres no válidos para nombres de archivos
    return "".join(c if c.isalnum() or c in (' ', '.', '_', '-') else "_" for c in text)

def extract_attachments(target_dir):
    print(f"Buscando en Gmail ({GMAIL_USER})...")
    
    try:
        # Carpeta base para las descargas
        BASE_DIR = target_dir
        # Conexión al servidor IMAP de Gmail
        mail = imaplib.IMAP4_SSL("imap.gmail.com")
        mail.login(GMAIL_USER, GMAIL_PASS)
        
        # --- Gestión de Etiquetas ---
        # En IMAP, las etiquetas de Gmail son carpetas (mailboxes)
        LABEL_NAME = "LaboralKutxa"
        status, mailboxes = mail.list()
        label_exists = any(f'"{LABEL_NAME}"' in str(mb) or f' {LABEL_NAME}' in str(mb) for mb in mailboxes)
        
        if not label_exists:
            print(f"Creando etiqueta '{LABEL_NAME}'...")
            res, detail = mail.create(LABEL_NAME)
            if res == 'OK':
                print(f"  [√] Etiqueta creada con éxito.")
            else:
                print(f"  [!] No se pudo crear la etiqueta: {res} {detail}")
        else:
            print(f"Etiqueta '{LABEL_NAME}' detectada.")
        # ----------------------------

        # Seleccionar la bandeja de entrada (INBOX)
        mail.select("inbox")
        
        # Buscar correos del remitente específico
        status, messages = mail.search(None, f'FROM "{SENDER_FILTER}"')
        
        if status != "OK":
            print("Error al buscar mensajes.")
            return

        mail_ids = messages[0].split()
        print(f"Se han encontrado {len(mail_ids)} correos de {SENDER_FILTER}.")

        for idx, mail_id in enumerate(mail_ids):
            # Obtener el contenido del correo
            status, msg_data = mail.fetch(mail_id, "(RFC822)")
            if status != "OK":
                continue
                
            for response_part in msg_data:
                if isinstance(response_part, tuple):
                    # Parsear el mensaje
                    msg = email.message_from_bytes(response_part[1])
                    
                    # Obtener la fecha para determinar el año
                    date_str = msg.get("Date")
                    try:
                        date_tuple = email.utils.parsedate_tz(date_str)
                        if date_tuple:
                            message_date = datetime.datetime.fromtimestamp(email.utils.mktime_tz(date_tuple))
                            year = str(message_date.year)
                        else:
                            year = "Desconocido"
                    except Exception:
                        year = "Err_Fecha"

                    print(f"[{idx+1}/{len(mail_ids)}] Procesando correo de: {date_str}")

                    # --- Asignar Etiqueta ---
                    # Intentamos asignar la etiqueta (copiar el mensaje)
                    res_copy, detail_copy = mail.copy(mail_id, LABEL_NAME)
                    if res_copy == 'OK':
                        print(f"  [√] Etiqueta '{LABEL_NAME}' asignada.")
                    else:
                        print(f"  [!] Error al asignar etiqueta: {res_copy}")
                    # ------------------------

                    # Crear la carpeta del año si no existe
                    year_dir = os.path.join(BASE_DIR, year)
                    if not os.path.exists(year_dir):
                        os.makedirs(year_dir)

                    # Iterar sobre las partes del correo para encontrar adjuntos
                    for part in msg.walk():
                        if part.get_content_maintype() == 'multipart':
                            continue
                        if part.get('Content-Disposition') is None:
                            continue

                        filename = part.get_filename()
                        if filename:
                            decoded_filename, encoding = decode_header(filename)[0]
                            if isinstance(decoded_filename, bytes):
                                filename = decoded_filename.decode(encoding or 'utf-8')
                            
                            filename = clean(filename)
                            filepath = os.path.join(year_dir, filename)
                            
                            # Comprobar si ya existe para no duplicar descargas
                            if os.path.exists(filepath):
                                print(f"  [-] Saltado (ya existe): {filename}")
                                continue

                            with open(filepath, "wb") as f:
                                f.write(part.get_payload(decode=True))
                            
                            print(f"  [+] Adjunto guardado: {filename}")

        # Cerrar conexión
        mail.logout()
        print("\nProceso finalizado correctamente.")

    except Exception as e:
        print(f"Ocurrió un error: {e}")
        print("\nRECUERDA: Debes usar una 'Contraseña de Aplicación' de Gmail.")

if __name__ == "__main__":
    if GMAIL_USER == "TU_CORREO@gmail.com" or GMAIL_PASS == "TU_CONTRASEÑA_DE_APP":
        print("ERROR: Por favor, edita el script (o el archivo .env) con tus credenciales.")
    else:
        folder = select_directory()
        if folder:
            extract_attachments(folder)
