import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import os

# -------------------------------
#     CARGA DE DATOS INICIAL
# -------------------------------
estudiantes = []

if os.path.exists("control_estudio.xlsx"):
    estudiantes = pd.read_excel("control_estudio.xlsx").to_dict(orient="records")

# -------------------------------
#     FUNCIONES PRINCIPALES
# -------------------------------

def agregar_estudiante():
    nombre = entry_nombre.get().strip()
    try:
        n1 = float(entry_nota1.get())
        n2 = float(entry_nota2.get())
        n3 = float(entry_nota3.get())
        n4 = float(entry_nota4.get())
        porcentaje = float(entry_porcentaje.get())
    except ValueError:
        messagebox.showerror("Error", "Debe ingresar valores numéricos válidos en las notas y el porcentaje.")
        return

    if not nombre:
        messagebox.showwarning("Advertencia", "Debe ingresar el nombre del estudiante.")
        return

    nota_final = (n1 + n2 + n3 + n4) / 4
    estado = "Aprobado" if nota_final >= 10 else "Reprobado"

    estudiante = {
        "Nombre": nombre,
        "Nota 1": n1,
        "Nota 2": n2,
        "Nota 3": n3,
        "Nota 4": n4,
        "Nota Final": nota_final,
        "Porcentaje": porcentaje,
        "Estado": estado
    }

    estudiantes.append(estudiante)
    actualizar_tabla()
    guardar_en_excel()
    limpiar_campos()
    messagebox.showinfo("Éxito", f"Estudiante {nombre} agregado correctamente.")

def editar_estudiante():
    seleccionado = tabla.focus()
    if not seleccionado:
        messagebox.showwarning("Atención", "Seleccione un estudiante de la tabla para editar.")
        return

    index = tabla.index(seleccionado)
    nombre = entry_nombre.get().strip()

    try:
        n1 = float(entry_nota1.get())
        n2 = float(entry_nota2.get())
        n3 = float(entry_nota3.get())
        n4 = float(entry_nota4.get())
        porcentaje = float(entry_porcentaje.get())
    except ValueError:
        messagebox.showerror("Error", "Debe ingresar valores numéricos válidos.")
        return

    if not nombre:
        messagebox.showwarning("Advertencia", "Debe ingresar el nombre del estudiante.")
        return

    nota_final = (n1 + n2 + n3 + n4 ) / 4
    estado = "Aprobado" if nota_final >= 10 else "Reprobado"

    estudiantes[index] = {
        "Nombre": nombre,
        "Nota 1": n1,
        "Nota 2": n2,
        "Nota 3": n3,
        "Nota 4": n4,
        "Nota Final": nota_final,
        "Porcentaje": porcentaje,
        "Estado": estado
    }

    actualizar_tabla()
    guardar_en_excel()
    limpiar_campos()
    messagebox.showinfo("Actualizado", f"Datos del estudiante {nombre} actualizados correctamente.")

def eliminar_estudiante():
    seleccionado = tabla.focus()
    if not seleccionado:
        messagebox.showwarning("Atención", "Seleccione un estudiante de la tabla para eliminar.")
        return

    index = tabla.index(seleccionado)
    nombre = estudiantes[index]["Nombre"]

    confirmar = messagebox.askyesno("Confirmar", f"¿Desea eliminar a {nombre}?")
    if confirmar:
        estudiantes.pop(index)
        actualizar_tabla()
        guardar_en_excel()
        limpiar_campos()
        messagebox.showinfo("Eliminado", f"Estudiante {nombre} eliminado correctamente.")

def mostrar_resumen():
    if not estudiantes:
        messagebox.showinfo("Información", "No hay estudiantes registrados.")
        return

    total = len(estudiantes)
    aprobados = sum(1 for e in estudiantes if e["Estado"] == "Aprobado")
    promedio = sum(e["Nota Final"] for e in estudiantes) / total
    porc_aprobados = (aprobados / total) * 100
    porc_reprobados = 100 - porc_aprobados

    resumen = (
        f"Total de estudiantes: {total}\n"
        f"Promedio general: {promedio:.2f}\n"
        f"Porcentaje aprobados: {porc_aprobados:.2f}%\n"
        f"Porcentaje reprobados: {porc_reprobados:.2f}%"
    )
    messagebox.showinfo("Resumen General", resumen)

def limpiar_campos():
    entry_nombre.delete(0, tk.END)
    entry_nota1.delete(0, tk.END)
    entry_nota2.delete(0, tk.END)
    entry_nota3.delete(0, tk.END)
    entry_nota4.delete(0, tk.END)
    entry_porcentaje.delete(0, tk.END)
    entry_buscar.delete(0, tk.END)
    actualizar_tabla()

def guardar_en_excel():
    df = pd.DataFrame(estudiantes)
    df.to_excel("control_estudio.xlsx", index=False)

def actualizar_tabla(filtro=None):
    for fila in tabla.get_children():
        tabla.delete(fila)
    for e in estudiantes:
        if filtro:
            if filtro.lower() not in e["Nombre"].lower():
                continue
        tabla.insert("", "end", values=(e["Nombre"], e["Nota 1"], e["Nota 2"], e["Nota 3"],e["Nota 4"], e["Nota Final"], e["Porcentaje"], e["Estado"]))

def seleccionar_estudiante(event):
    seleccionado = tabla.focus()
    if not seleccionado:
        return
    valores = tabla.item(seleccionado, "values")
    entry_nombre.delete(0, tk.END)
    entry_nombre.insert(0, valores[0])
    entry_nota1.delete(0, tk.END)
    entry_nota1.insert(0, valores[1])
    entry_nota2.delete(0, tk.END)
    entry_nota2.insert(0, valores[2])
    entry_nota3.delete(0, tk.END)
    entry_nota3.insert(0, valores[3])
    entry_nota4.delete(0, tk.END)
    entry_nota4.insert(0, valores[4])
    entry_porcentaje.delete(0, tk.END)
    entry_porcentaje.insert(0, valores[6])

def buscar_estudiante(*args):
    filtro = entry_buscar.get().strip()
    actualizar_tabla(filtro=filtro)

# -------------------------------
#     INTERFAZ GRÁFICA (UI)
# -------------------------------

root = tk.Tk()
root.title("📘 Control de Estudios")
root.geometry("1200x750")
root.resizable(True, True)

# --- Marco superior de datos ---
frame_entrada = tk.LabelFrame(root, text="Gestión de Estudiantes", padx=10, pady=10)
frame_entrada.pack(fill="x", padx=10, pady=10)

tk.Label(frame_entrada, text="Nombre:").grid(row=0, column=0, padx=5, pady=5)
entry_nombre = tk.Entry(frame_entrada)
entry_nombre.grid(row=0, column=1, padx=5, pady=5)

tk.Label(frame_entrada, text="Nota 1:").grid(row=0, column=2)
entry_nota1 = tk.Entry(frame_entrada, width=6)
entry_nota1.grid(row=0, column=3)

tk.Label(frame_entrada, text="Nota 2:").grid(row=0, column=4)
entry_nota2 = tk.Entry(frame_entrada, width=6)
entry_nota2.grid(row=0, column=5)

tk.Label(frame_entrada, text="Nota 3:").grid(row=0, column=6)
entry_nota3 = tk.Entry(frame_entrada, width=6)
entry_nota3.grid(row=0, column=7)

tk.Label(frame_entrada, text="Nota 4:").grid(row=0, column=8)
entry_nota4 = tk.Entry(frame_entrada, width=6)
entry_nota4.grid(row=0, column=9)

tk.Label(frame_entrada, text="Porcentaje (%):").grid(row=0, column=10)
entry_porcentaje = tk.Entry(frame_entrada, width=6)
entry_porcentaje.grid(row=0, column=11)

# --- Botones ---
tk.Button(frame_entrada, text="Agregar", command=agregar_estudiante, bg="#4CAF50", fg="white").grid(row=1, column=0, pady=5)
tk.Button(frame_entrada, text="Editar", command=editar_estudiante, bg="#FFC107", fg="black").grid(row=1, column=1, pady=5)
tk.Button(frame_entrada, text="Eliminar", command=eliminar_estudiante, bg="#F44336", fg="white").grid(row=1, column=2, pady=5)
tk.Button(frame_entrada, text="Resumen", command=mostrar_resumen, bg="#2196F3", fg="white").grid(row=1, column=3, pady=5)
tk.Button(frame_entrada, text="Limpiar", command=limpiar_campos, bg="#9C27B0", fg="white").grid(row=1, column=4, pady=5)

# --- Campo de búsqueda ---
frame_buscar = tk.LabelFrame(root, text="Buscar Estudiante", padx=10, pady=5)
frame_buscar.pack(fill="x", padx=10, pady=5)

tk.Label(frame_buscar, text="Buscar por estudiante:").pack(side="left")
entry_buscar = tk.Entry(frame_buscar, width=30)
entry_buscar.pack(side="left", padx=5)
entry_buscar.bind("<KeyRelease>", buscar_estudiante)

# --- Tabla principal con scrollbars ---
frame_tabla = tk.Frame(root)
frame_tabla.pack(fill="both", expand=True, padx=10, pady=10)

# Scrollbars
scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical")
scrollbar_y.pack(side="right", fill="y")

scrollbar_x = ttk.Scrollbar(frame_tabla, orient="horizontal")
scrollbar_x.pack(side="bottom", fill="x")

columnas = ("Nombre", "Nota 1", "Nota 2", "Nota 3", "Nota 4", "Nota Final", "Porcentaje", "Estado")
tabla = ttk.Treeview(frame_tabla, columns=columnas, show="headings", 
                     yscrollcommand=scrollbar_y.set,
                     xscrollcommand=scrollbar_x.set)

scrollbar_y.config(command=tabla.yview)
scrollbar_x.config(command=tabla.xview)

for col in columnas:
    tabla.heading(col, text=col)
    tabla.column(col, anchor="center", width=145)

tabla.pack(fill="both", expand=True)
tabla.bind("<<TreeviewSelect>>", seleccionar_estudiante)

# Cargar datos iniciales
actualizar_tabla()

root.mainloop()