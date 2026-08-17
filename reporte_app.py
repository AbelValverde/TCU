# -*- coding: utf-8 -*-
"""
================================================================================
 APLICACIÓN — Generador de Reportes de Impacto
 Asociación Restaura ASORE Internacional
================================================================================

Ventana sencilla con botones para generar el reporte SIN usar la terminal:
  1) "Seleccionar archivo de registro" → se elige el Excel del sistema de registro.
  2) "Generar reporte PDF" → crea el PDF y ofrece abrirlo.

Se puede abrir con doble clic (ver los lanzadores .bat / .command) o convertir
en un ejecutable .exe (ver README).

Requiere que 'generar_reporte.py', la carpeta 'fonts' y 'restaura_logo_tp.png'
estén en la misma carpeta.
================================================================================
"""

import os
import sys
import subprocess
import tempfile
import shutil
import threading
import traceback

import tkinter as tk
from tkinter import filedialog, messagebox

import generar_reporte as gr  # reutiliza toda la lógica del generador

# Colores de marca
AZUL_OSC = "#134A7C"
AZUL = "#1E77BD"
VERDE = "#5E9E32"
PAPEL = "#F4F7F9"
GRIS = "#5B6B75"


def abrir_archivo(ruta):
    """Abre un archivo con el programa por defecto del sistema operativo."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)  # type: ignore
        elif sys.platform == "darwin":
            subprocess.run(["open", ruta])
        else:
            subprocess.run(["xdg-open", ruta])
    except Exception:
        pass


class ReporteApp:
    def __init__(self, root):
        self.root = root
        self.entrada = None

        root.title("Reporte de Impacto — Restaura")
        root.configure(bg=PAPEL)
        root.geometry("560x420")
        root.resizable(False, False)

        # Encabezado
        tk.Label(root, text="Generador de Reportes de Impacto", bg=PAPEL,
                 fg=AZUL_OSC, font=("Segoe UI", 18, "bold")).pack(pady=(26, 2))
        tk.Label(root, text="Asociación Restaura ASORE Internacional", bg=PAPEL,
                 fg=VERDE, font=("Segoe UI", 11, "bold")).pack()
        tk.Label(root, text="Generá un reporte en PDF a partir del sistema de registro.",
                 bg=PAPEL, fg=GRIS, font=("Segoe UI", 10)).pack(pady=(4, 20))

        # Paso 1
        tk.Button(root, text="1.  Seleccionar archivo de registro (Excel)",
                  command=self.seleccionar, bg=AZUL, fg="white",
                  font=("Segoe UI", 11, "bold"), relief="flat",
                  activebackground=AZUL_OSC, activeforeground="white",
                  padx=16, pady=10, cursor="hand2").pack(pady=6)

        self.lbl_archivo = tk.Label(root, text="Ningún archivo seleccionado",
                                    bg=PAPEL, fg=GRIS, font=("Segoe UI", 9, "italic"),
                                    wraplength=500)
        self.lbl_archivo.pack(pady=(2, 16))

        # Paso 2
        tk.Button(root, text="2.  Generar reporte PDF",
                  command=self.generar, bg=VERDE, fg="white",
                  font=("Segoe UI", 12, "bold"), relief="flat",
                  activebackground="#4a7320", activeforeground="white",
                  padx=20, pady=12, cursor="hand2").pack(pady=6)

        # Estado
        self.lbl_estado = tk.Label(root, text="", bg=PAPEL, fg=AZUL_OSC,
                                   font=("Segoe UI", 10, "bold"))
        self.lbl_estado.pack(pady=(16, 0))

        tk.Label(root, text="Del sueño al cumplimiento", bg=PAPEL, fg="#9FB0BB",
                 font=("Segoe UI", 9, "italic")).pack(side="bottom", pady=10)

    # -- acciones --
    def seleccionar(self):
        ruta = filedialog.askopenfilename(
            title="Elegí el archivo del sistema de registro",
            filetypes=[("Archivos de Excel", "*.xlsx"), ("Todos", "*.*")])
        if ruta:
            self.entrada = ruta
            self.lbl_archivo.config(text=os.path.basename(ruta), fg=AZUL_OSC)
            self.lbl_estado.config(text="")

    def generar(self):
        if not self.entrada:
            messagebox.showwarning("Falta un paso",
                                   "Primero seleccioná el archivo de registro (Excel).")
            return
        salida = filedialog.asksaveasfilename(
            title="Guardar el reporte como…",
            defaultextension=".pdf",
            initialfile="Reporte_de_Impacto.pdf",
            filetypes=[("Archivo PDF", "*.pdf")])
        if not salida:
            return

        self.lbl_estado.config(text="Generando reporte…  por favor esperá.", fg=AZUL)
        self.root.update_idletasks()
        # correr en un hilo para que la ventana no se congele
        threading.Thread(target=self._trabajo, args=(self.entrada, salida),
                         daemon=True).start()

    def _trabajo(self, entrada, salida):
        try:
            personas, actividades = gr.leer_datos(entrada)
            if not personas:
                raise ValueError("El archivo no tiene personas registradas "
                                 "(recordá que los datos van a partir de la fila 3).")
            ind = gr.calcular_indicadores(personas, actividades)
            tmp = tempfile.mkdtemp(prefix="rep_graf_")
            try:
                graficos = gr.generar_graficos(ind, tmp)
                resumen = gr.redactar_resumen(ind)
                html = gr.construir_html(ind, graficos, resumen)
                gr.generar_pdf(html, salida)
            finally:
                shutil.rmtree(tmp, ignore_errors=True)
            self.root.after(0, self._ok, salida, len(personas), len(actividades))
        except Exception as e:
            detalle = f"{e}\n\n{traceback.format_exc()}"
            self.root.after(0, self._error, detalle)

    def _ok(self, salida, n_personas, n_act):
        self.lbl_estado.config(text="¡Reporte generado con éxito!", fg=VERDE)
        if messagebox.askyesno(
                "Listo",
                f"Reporte generado con éxito.\n\n"
                f"Personas: {n_personas}   ·   Actividades: {n_act}\n"
                f"Archivo: {os.path.basename(salida)}\n\n¿Querés abrirlo ahora?"):
            abrir_archivo(salida)

    def _error(self, detalle):
        self.lbl_estado.config(text="Ocurrió un error.", fg="#C0392B")
        messagebox.showerror("No se pudo generar el reporte", detalle)


def main():
    root = tk.Tk()
    ReporteApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
