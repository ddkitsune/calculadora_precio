import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os

import utils.transport
import utils.session
class CalculadorPrecios:
    def __init__(self, root):
        self.root = root
        self.root.title('Calculador de Precios')
        self.root.geometry('400x200')
        self.archivo = None

        self.label = tk.Label(root, text='Selecciona el archivo Excel:')
        self.label.pack(pady=5)

        self.boton_archivo = tk.Button(root, text='Seleccionar archivo', command=self.seleccionar_archivo)
        self.boton_archivo.pack(pady=5)

        self.label_porcentaje = tk.Label(root, text='Porcentaje de ganancia (%):')
        self.label_porcentaje.pack(pady=5)

        self.entrada_porcentaje = tk.Entry(root)
        self.entrada_porcentaje.pack(pady=5)

        self.boton_calcular = tk.Button(root, text='Calcular precios', command=self.calcular_precios)
        self.boton_calcular.pack(pady=10)

    def seleccionar_archivo(self):
        self.archivo = filedialog.askopenfilename(filetypes=[('Archivos Excel', '*.xlsx *.xls')])
        if self.archivo:
            messagebox.showinfo('Archivo seleccionado', f'Archivo: {os.path.basename(self.archivo)}')

    def calcular_precios(self):
        if not self.archivo:
            messagebox.showerror('Error', 'Debes seleccionar un archivo Excel.')
            return
        try:
            porcentaje = float(self.entrada_porcentaje.get())
        except ValueError:
            messagebox.showerror('Error', 'Porcentaje inválido.')
            return
        try:
            df = pd.read_excel(self.archivo)
            # Ahora buscamos la columna 'PRECIO' en mayúsculas
            if 'PRECIO' not in df.columns:
                messagebox.showerror('Error', "El archivo debe tener una columna llamada 'PRECIO'.")
                return
            df['PrecioVenta'] = df['PRECIO'] * (1 + porcentaje / 100)
            salida = os.path.splitext(self.archivo)[0] + '_precios.xlsx'
            df.to_excel(salida, index=False)
            messagebox.showinfo('Éxito', f'Archivo guardado como: {os.path.basename(salida)}')
        except Exception as e:
            messagebox.showerror('Error', f'Ocurrió un error: {e}')

if __name__ == '__main__':
    root = tk.Tk()
    app = CalculadorPrecios(root)
    root.mainloop()
