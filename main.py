"""Ventana de exportación de Copa Fácil."""
import queue
import threading
import tkinter as tk
from tkinter import messagebox
from exportador import exportar, validar_id


def main():
    ventana = tk.Tk()
    ventana.title('Copa Fácil · Exportar a Excel')
    ventana.resizable(False, False)
    panel = tk.Frame(ventana, padx=24, pady=20)
    panel.pack()
    tk.Label(panel, text='ID del campeonato', font=('Segoe UI', 11)).pack(anchor='w')
    entrada = tk.Entry(panel, width=44, font=('Segoe UI', 11))
    entrada.pack(pady=(8, 4))
    tk.Label(panel, text='Ejemplos: -hypib o -u1g4x').pack(anchor='w')
    estado = tk.StringVar(value='Se utilizará la clave del archivo .env o del sistema.')
    tk.Label(panel, textvariable=estado, wraplength=380, justify='left').pack(pady=12)
    bajar_escudos = tk.BooleanVar(value=True)
    casilla = tk.Checkbutton(panel, text='Descargar escudos a source', variable=bajar_escudos)
    casilla.pack(pady=(0, 8))
    eventos = queue.Queue()
    ocupado = False

    def trabajar(campeonato, descargar):
        try:
            resultado = exportar(campeonato, lambda mensaje: eventos.put(('progreso', mensaje)), descargar_imagenes=descargar)
            eventos.put(('listo', resultado))
        except Exception as error:
            eventos.put(('error', str(error)))

    def generar():
        nonlocal ocupado
        if ocupado:
            return
        try:
            campeonato = validar_id(entrada.get())
        except ValueError as error:
            messagebox.showwarning('Revisa el ID', str(error), parent=ventana)
            return
        ocupado = True
        boton.config(state='disabled')
        entrada.config(state='disabled')
        casilla.config(state='disabled')
        estado.set('Iniciando exportación…')
        threading.Thread(target=trabajar, args=(campeonato, bajar_escudos.get()), daemon=True).start()

    def revisar():
        nonlocal ocupado
        try:
            while True:
                tipo, dato = eventos.get_nowait()
                if tipo == 'progreso':
                    estado.set(dato)
                    continue
                ocupado = False
                boton.config(state='normal')
                entrada.config(state='normal')
                casilla.config(state='normal')
                if tipo == 'error':
                    estado.set('La exportación no se completó.')
                    messagebox.showerror('No se pudo exportar', dato, parent=ventana)
                else:
                    destino, incidencias = dato
                    estado.set('Excel generado con incidencias.' if incidencias else 'Excel generado correctamente.')
                    mensaje = f'Reporte completo creado en:\n\n{destino}\n\nLas fuentes para Canva se guardan junto a él con los prefijos canva_posiciones_defensa y canva_resultados. Revisa las incidencias si falta alguna.'
                    if bajar_escudos.get():
                        mensaje += f'\n\nEscudos e índice en: {destino.parent / "source" / entrada.get().strip()}'
                    if incidencias:
                        mensaje += f'\n\nHay {len(incidencias)} incidencias. Revisa la hoja Incidencias.'
                        messagebox.showwarning('Exportación parcial', mensaje, parent=ventana)
                    else:
                        messagebox.showinfo('Exportación completa', mensaje, parent=ventana)
        except queue.Empty:
            pass
        ventana.after(100, revisar)

    def cerrar():
        if not ocupado or messagebox.askyesno('Exportación en curso', '¿Cerrar y detener la exportación?', parent=ventana):
            ventana.destroy()

    boton = tk.Button(panel, text='Generar Excel', command=generar, padx=16, pady=6)
    boton.pack()
    ventana.bind('<Return>', lambda evento: generar())
    ventana.protocol('WM_DELETE_WINDOW', cerrar)
    entrada.focus_set()
    revisar()
    ventana.mainloop()


if __name__ == '__main__':
    main()

