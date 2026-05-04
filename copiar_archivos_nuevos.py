import os
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox

def seleccionar_carpetas():
    # Ocultar la ventana principal de tkinter
    root = tk.Tk()
    root.withdraw()

    # Mostrar ventana flotante por encima de otras
    root.attributes('-topmost', True)

    messagebox.showinfo("Paso 1", "A continuación, selecciona la CARPETA ORIGEN.")
    carpeta_origen = filedialog.askdirectory(title="Selecciona la CARPETA ORIGEN")
    if not carpeta_origen:
        print("Operación cancelada: No se seleccionó la carpeta origen.")
        return None, None

    messagebox.showinfo("Paso 2", "Ahora, selecciona la CARPETA FINAL.")
    carpeta_final = filedialog.askdirectory(title="Selecciona la CARPETA FINAL")
    if not carpeta_final:
        print("Operación cancelada: No se seleccionó la carpeta final.")
        return None, None

    return carpeta_origen, carpeta_final

def sincronizar_carpetas():
    carpeta_origen, carpeta_final = seleccionar_carpetas()
    
    if not carpeta_origen or not carpeta_final:
        return

    if carpeta_origen == carpeta_final:
        messagebox.showerror("Error", "La carpeta origen y la carpeta final no pueden ser la misma.")
        return

    try:
        # Obtener lista de archivos (ignorando subcarpetas)
        archivos_origen = {f for f in os.listdir(carpeta_origen) if os.path.isfile(os.path.join(carpeta_origen, f))}
        archivos_final = {f for f in os.listdir(carpeta_final) if os.path.isfile(os.path.join(carpeta_final, f))}
        
        # Encontrar archivos que están en origen pero no en final
        archivos_nuevos = archivos_origen - archivos_final
        
        if not archivos_nuevos:
            messagebox.showinfo("Resultado", "No se encontraron archivos nuevos para copiar.")
            print("No hay archivos nuevos para copiar.")
            return

        archivos_copiados = 0
        
        for archivo in archivos_nuevos:
            ruta_origen = os.path.join(carpeta_origen, archivo)
            
            # Separar el nombre del archivo y su extensión para añadir "_nuevo"
            nombre, extension = os.path.splitext(archivo)
            nuevo_nombre = f"{nombre}_nuevo{extension}"
            ruta_final = os.path.join(carpeta_final, nuevo_nombre)
            
            # Copiar el archivo
            shutil.copy2(ruta_origen, ruta_final)
            print(f"Copiado: '{archivo}' como '{nuevo_nombre}'")
            archivos_copiados += 1

        mensaje_exito = f"Sincronización completada.\nSe han copiado {archivos_copiados} archivos nuevos."
        messagebox.showinfo("¡Éxito!", mensaje_exito)
        print(mensaje_exito)

    except Exception as e:
        error_msg = f"Ocurrió un error inesperado: {str(e)}"
        messagebox.showerror("Error", error_msg)
        print(error_msg)

if __name__ == "__main__":
    print("Iniciando herramienta de sincronización de carpetas...")
    sincronizar_carpetas()
