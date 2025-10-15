import os
import shutil
import pandas as pd
from tkinter import Tk, Button, Label, filedialog, messagebox, Checkbutton, BooleanVar
from tqdm import tqdm
def listar_archivos(carpeta):
    archivos = []
    for root, _, files in os.walk(carpeta):
        for file in files:
            archivos.append(os.path.join(root, file))
    return archivos
def crear_tabla_edicion(directorio):
    archivos = listar_archivos(directorio)
    if not archivos:
        messagebox.showwarning("Sin archivos", "No se encontraron archivos en la carpeta.")
        return
    df = pd.DataFrame({
        'Archivo_origen': archivos,
        'Nuevo_nombre': [os.path.basename(a) for a in archivos],
        'Nueva_ruta': ['' for _ in archivos],
        'Accion': ['mover' for _ in archivos],
        'Carpeta_1': ['' for _ in archivos],
        'Carpeta_2': ['' for _ in archivos],
        'Carpeta_3': ['' for _ in archivos],
        'Carpeta_4': ['' for _ in archivos],
        'Carpeta_5': ['' for _ in archivos],
    })
    archivo_excel = os.path.join(directorio, 'plan_de_movimiento.xlsx')
    df.to_excel(archivo_excel, index=False)
    messagebox.showinfo("Plan creado", f"Plan de movimiento guardado en:\n{archivo_excel}")
def aplicar_cambios(tabla_path, carpeta_base, simular=False):
    df = pd.read_excel(tabla_path)
    errores = []
    columnas_requeridas = {'Archivo_origen', 'Nuevo_nombre', 'Nueva_ruta', 'Accion',
                           'Carpeta_1', 'Carpeta_2', 'Carpeta_3', 'Carpeta_4', 'Carpeta_5'}
    if not columnas_requeridas.issubset(df.columns):
        messagebox.showerror("Error", "El archivo Excel no contiene las columnas necesarias.")
        return
    for idx, row in tqdm(df.iterrows(), total=len(df), desc="Procesando archivos"):
        try:
            origen = row['Archivo_origen']
            nuevo_nombre = row['Nuevo_nombre']
            nueva_ruta = row['Nueva_ruta']
            accion = str(row['Accion']).strip().lower()
            if not os.path.exists(origen):
                errores.append(f"Archivo no encontrado: {origen}")
                continue
            destino_dir = carpeta_base
            if pd.notna(nueva_ruta) and nueva_ruta.strip():
                destino_dir = os.path.join(destino_dir, nueva_ruta.strip())
            for col in ['Carpeta_1', 'Carpeta_2', 'Carpeta_3', 'Carpeta_4', 'Carpeta_5']:
                if pd.notna(row[col]) and str(row[col]).strip():
                    destino_dir = os.path.join(destino_dir, str(row[col]).strip())
            destino_final = os.path.join(destino_dir, nuevo_nombre)
            if os.path.exists(destino_final):
                errores.append(f"Ya existe el archivo destino: {destino_final}")
                continue
            if simular:
                print(f"[SIMULACIÓN] {accion.upper()} de {origen} → {destino_final}")
            else:
                os.makedirs(destino_dir, exist_ok=True)
                if accion == "mover":
                    shutil.move(origen, destino_final)
                elif accion == "copiar":
                    shutil.copy2(origen, destino_final)
                elif accion == "eliminar":
                    os.remove(origen)
                else:
                    errores.append(f"Acción inválida en fila {idx+2}: {accion}")
        except Exception as e:
            errores.append(f"Error en fila {idx+2}: {str(e)}")
    if errores:
        log_path = os.path.join(os.path.dirname(tabla_path), 'log_errores.txt')
        with open(log_path, 'w') as f:
            for error in errores:
                f.write(error + '\n')
        messagebox.showwarning("Errores encontrados", f"Se generaron errores.\nRevisa:\n{log_path}")
    else:
        messagebox.showinfo("Éxito", "Todos los archivos se procesaron correctamente.")
# ================
# INTERFAZ TKINTER
# ================
def seleccionar_carpeta():
    carpeta = filedialog.askdirectory()
    if carpeta:
        crear_tabla_edicion(carpeta)
def seleccionar_y_aplicar():
    archivo_excel = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx")])
    if not archivo_excel:
        return
    carpeta_destino = filedialog.askdirectory()
    if not carpeta_destino:
        return
    aplicar_cambios(archivo_excel, carpeta_destino, simular=simular_var.get())
# Ventana principal
ventana = Tk()
ventana.title("Gestor de Archivos")
ventana.geometry("400x250")
ventana.resizable(False, False)
Label(ventana, text="GESTOR DE ARCHIVOS CON EXCEL", font=("Arial", 12, "bold")).pack(pady=10)
Button(ventana, text="1. Crear Excel desde carpeta", command=seleccionar_carpeta, width=30).pack(pady=10)
Button(ventana, text="2. Aplicar cambios desde Excel", command=seleccionar_y_aplicar, width=30).pack(pady=10)
simular_var = BooleanVar()
Checkbutton(ventana, text="Simular (no mover archivos)", variable=simular_var).pack(pady=5)
Label(ventana, text="Desarrollado por Estasdistica", font=("Arial", 9)).pack(side="bottom", pady=10)
ventana.mainloop()