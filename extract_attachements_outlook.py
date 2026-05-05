"""
SCRIPT: Extractor de Adjuntos de Outlook
----------------------------------------
Este script automatiza la descarga de ficheros adjuntos desde la aplicación de escritorio
de Microsoft Outlook en Windows, filtrando por un remitente específico y organizando
los archivos localmente por año.

PASOS PREVIOS (IMPORTANTE):
1. Tener Outlook de escritorio instalado:
   - El script requiere que la aplicación de Outlook esté configurada con una cuenta activa.
2. Mantener Outlook abierto:
   - Para que el script funcione correctamente, la aplicación Outlook debe estar abierta o cargada en segundo plano.
3. Ejecutar el script:
   - Se abrirá una ventana para que selecciones la carpeta donde guardar los adjuntos.
4. Instalar dependencias:
   - Ejecuta: pip install pywin32

Módulos utilizados:
- win32com.client: Proporciona la interfaz para comunicarse con la aplicación Outlook.
- os: Gestión de rutas y carpetas locales.
- datetime: Para procesar la fecha de envío del correo.
"""

import win32com.client
import os
import datetime
import tkinter as tk
from tkinter import filedialog

# Configuración
SENDER_FILTER = "PostaMail@laboralkutxa.com"
CATEGORY_NAME = "LaboralKutxa"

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

def extract_attachments_outlook(target_dir):
    print("Conectando con la aplicación Outlook...")
    
    try:
        # Carpeta base para las descargas
        BASE_DIR = target_dir
        # Conexión con Outlook
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        
        # Acceder a la carpeta "Personal"
        # Intentamos buscarla en la raíz de las carpetas o como subcarpeta del buzón principal
        found_folder = None
        try:
            # Opción 1: Buscar como subcarpeta en el mismo nivel que la Bandeja de Entrada
            found_folder = outlook.GetDefaultFolder(6).Parent.Folders.Item("Personal")
        except:
             # Opción 2: Buscar en todas las carpetas raíz (diferentes cuentas o PSTs)
             for folder in outlook.Folders:
                 try:
                     found_folder = folder.Folders.Item("Personal")
                     break
                 except:
                     continue
        
        if not found_folder:
            raise Exception("No se encontró la carpeta 'Personal' en Outlook. Asegúrate de que el nombre sea exacto.")

        messages = found_folder.Items
        total_items = messages.Count
        print(f"Total de elementos detectados en la carpeta 'Personal' (antes de filtrar): {total_items}")
        
        # Ordenar mensajes por fecha (descendente)
        messages.Sort("[ReceivedTime]", True)
        
        # Filtrar por remitente
        # Nota: Outlook usa un formato de filtro SQL o Jet
        filter_str = f"[SenderEmailAddress] = '{SENDER_FILTER}'"
        filtered_messages = messages.Restrict(filter_str)
        
        count = len(filtered_messages)
        print(f"Se han encontrado {count} correos de {SENDER_FILTER} (después de filtrar).")

        for idx, msg in enumerate(filtered_messages):
            try:
                # Obtener fecha de recepción
                received_time = msg.ReceivedTime
                year = str(received_time.year)
                
                print(f"[{idx+1}/{count}] Procesando correo del {received_time.strftime('%d/%m/%Y %H:%M')}")

                # --- Asignar Categoría (Equivalente a Etiqueta) ---
                if CATEGORY_NAME not in msg.Categories:
                    if msg.Categories:
                        msg.Categories += f"; {CATEGORY_NAME}"
                    else:
                        msg.Categories = CATEGORY_NAME
                    msg.Save()
                    print(f"  [√] Categoría '{CATEGORY_NAME}' asignada.")
                # --------------------------------------------------

                # Crear carpeta de año si no existe
                year_dir = os.path.join(BASE_DIR, year)
                if not os.path.exists(year_dir):
                    os.makedirs(year_dir)

                # Procesar adjuntos
                for attachment in msg.Attachments:
                    filename = clean(attachment.FileName)
                    filepath = os.path.join(year_dir, filename)
                    
                    # Evitar duplicados
                    if os.path.exists(filepath):
                        print(f"  [-] Saltado (ya existe): {filename}")
                        continue
                        
                    attachment.SaveAsFile(filepath)
                    print(f"  [+] Adjunto guardado: {filename}")

            except Exception as e_inner:
                print(f"  [!] Error procesando correo individual: {e_inner}")

        print("\nProceso finalizado correctamente.")

    except Exception as e:
        print(f"Ocurrió un error general: {e}")
        print("\nRECUERDA: Debes tener la aplicación de Outlook de escritorio abierta o configurada.")

if __name__ == "__main__":
    folder = select_directory()
    if folder:
        extract_attachments_outlook(folder)
