# -*- coding: utf-8 -*-
"""
Vista: ventana principal en Tkinter.

La vista solo muestra información y avisa al controlador de las acciones del
usuario; no contiene lógica de verificación.
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from modelo.reporte import formatear

COLOR_FONDO = "#f5f6f8"
COLOR_OK = "#1e7d3a"
COLOR_FALLA = "#b3261e"
COLOR_NEUTRO = "#5f6368"


class VentanaPrincipal:
    def __init__(self, raiz):
        self.raiz = raiz
        self.al_seleccionar = None
        self.al_verificar = None
        self.al_guardar = None

        raiz.title("Verificador de la prueba de concepto D→R→A")
        raiz.geometry("900x640")
        raiz.minsize(640, 480)
        raiz.configure(background=COLOR_FONDO)
        self._configurar_estilo()
        self._construir()

    # ------------------------------------------------------------------ estilo
    def _configurar_estilo(self):
        estilo = ttk.Style(self.raiz)
        if "clam" in estilo.theme_names():
            estilo.theme_use("clam")
        estilo.configure("TFrame", background=COLOR_FONDO)
        estilo.configure("TLabel", background=COLOR_FONDO, font=("Segoe UI", 10))
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 15, "bold"))
        estilo.configure("Subtitulo.TLabel", foreground=COLOR_NEUTRO, font=("Segoe UI", 9))
        estilo.configure("Cifra.TLabel", font=("Segoe UI", 20, "bold"))
        estilo.configure("Etiqueta.TLabel", foreground=COLOR_NEUTRO, font=("Segoe UI", 9))
        estilo.configure("Tarjeta.TFrame", background="white", relief="solid", borderwidth=1)
        estilo.configure("Tarjeta.TLabel", background="white")
        estilo.configure("Accion.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 6))
        estilo.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
        estilo.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    # ---------------------------------------------------------- construcción
    def _construir(self):
        contenedor = ttk.Frame(self.raiz, padding=16)
        contenedor.pack(fill="both", expand=True)
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(4, weight=1)

        # Encabezado
        encabezado = ttk.Frame(contenedor)
        encabezado.grid(row=0, column=0, sticky="ew")
        ttk.Label(encabezado, text="Verificación independiente de la prueba de concepto D→R→A",
                  style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(encabezado, style="Subtitulo.TLabel", wraplength=820, justify="left",
                  text="Recalcula en Python los indicadores del libro a partir de sus datos de entrada "
                       "y compara cada resultado con el valor calculado por las fórmulas. "
                       "Datos sintéticos con fines académicos (TFIA, sección 4.14 y Apéndice M)."
                  ).pack(anchor="w", pady=(2, 0))

        # Selección del archivo
        marco_archivo = ttk.Frame(contenedor)
        marco_archivo.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        marco_archivo.columnconfigure(0, weight=1)
        self.variable_ruta = tk.StringVar(value="Ningún archivo seleccionado")
        ttk.Entry(marco_archivo, textvariable=self.variable_ruta, state="readonly").grid(
            row=0, column=0, sticky="ew", ipady=4)
        ttk.Button(marco_archivo, text="Seleccionar Excel…",
                   command=lambda: self._avisar(self.al_seleccionar)).grid(row=0, column=1, padx=(8, 0))
        self.boton_verificar = ttk.Button(marco_archivo, text="Verificar", style="Accion.TButton",
                                          state="disabled",
                                          command=lambda: self._avisar(self.al_verificar))
        self.boton_verificar.grid(row=0, column=2, padx=(8, 0))

        # Estado general
        self.etiqueta_estado = tk.Label(contenedor, text="Seleccione el archivo .xlsx de la prueba de concepto.",
                                        anchor="w", padx=12, pady=8, fg="white", bg=COLOR_NEUTRO,
                                        font=("Segoe UI", 10, "bold"), wraplength=820, justify="left")
        self.etiqueta_estado.grid(row=2, column=0, sticky="ew", pady=(14, 0))

        # Tarjetas con cifras
        marco_cifra = ttk.Frame(contenedor)
        marco_cifra.grid(row=3, column=0, sticky="ew", pady=(12, 0))
        self.variable_cifra = {}
        for indice, (clave, texto) in enumerate((("total", "Comparaciones"), ("coincidente", "Coinciden"),
                                                  ("discrepancia", "Discrepancias"))):
            marco_cifra.columnconfigure(indice, weight=1, uniform="cifra")
            tarjeta = ttk.Frame(marco_cifra, style="Tarjeta.TFrame", padding=10)
            tarjeta.grid(row=0, column=indice, sticky="ew", padx=(0 if indice == 0 else 8, 0))
            self.variable_cifra[clave] = tk.StringVar(value="—")
            ttk.Label(tarjeta, textvariable=self.variable_cifra[clave],
                      style="Cifra.TLabel", background="white").pack(anchor="w")
            ttk.Label(tarjeta, text=texto, style="Etiqueta.TLabel", background="white").pack(anchor="w")

        # Pestañas: resumen y detalle
        cuaderno = ttk.Notebook(contenedor)
        cuaderno.grid(row=4, column=0, sticky="nsew", pady=(12, 0))
        self.tabla_resumen = self._crear_tabla(
            cuaderno, (("grupo", "Indicador o regla", 340, "w"), ("total", "Comparaciones", 110, "center"),
                       ("coincidente", "Coinciden", 100, "center"), ("discrepancia", "Discrepancias", 110, "center")))
        cuaderno.add(self.tabla_resumen.master, text="Resumen por indicador")
        self.tabla_detalle = self._crear_tabla(
            cuaderno, (("grupo", "Grupo", 230, "w"), ("celda", "Celda", 80, "center"),
                       ("sku", "SKU o clase", 90, "center"), ("calculado", "Python", 170, "w"),
                       ("libro", "Libro", 170, "w"), ("resultado", "Resultado", 100, "center")))
        cuaderno.add(self.tabla_detalle.master, text="Detalle de comparaciones")
        for tabla in (self.tabla_resumen, self.tabla_detalle):
            tabla.tag_configure("falla", foreground=COLOR_FALLA)
            tabla.tag_configure("total", font=("Segoe UI", 9, "bold"))

        # Acciones finales
        marco_accion = ttk.Frame(contenedor)
        marco_accion.grid(row=5, column=0, sticky="ew", pady=(12, 0))
        self.boton_guardar = ttk.Button(marco_accion, text="Guardar resultados (TXT y CSV)…",
                                        style="Accion.TButton", state="disabled",
                                        command=lambda: self._avisar(self.al_guardar))
        self.boton_guardar.pack(side="right")

    def _crear_tabla(self, padre, lista_columna):
        marco = ttk.Frame(padre)
        marco.rowconfigure(0, weight=1)
        marco.columnconfigure(0, weight=1)
        tabla = ttk.Treeview(marco, columns=[c[0] for c in lista_columna], show="headings")
        for clave, titulo, ancho, alineacion in lista_columna:
            tabla.heading(clave, text=titulo)
            tabla.column(clave, width=ancho, minwidth=60, anchor=alineacion, stretch=True)
        barra_vertical = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        barra_horizontal = ttk.Scrollbar(marco, orient="horizontal", command=tabla.xview)
        tabla.configure(yscrollcommand=barra_vertical.set, xscrollcommand=barra_horizontal.set)
        tabla.grid(row=0, column=0, sticky="nsew")
        barra_vertical.grid(row=0, column=1, sticky="ns")
        barra_horizontal.grid(row=1, column=0, sticky="ew")
        return tabla

    @staticmethod
    def _avisar(accion):
        if accion is not None:
            accion()

    # ------------------------------------------------- métodos para el controlador
    def pedir_archivo(self):
        return filedialog.askopenfilename(
            title="Seleccionar el libro de la prueba de concepto",
            filetypes=[("Libro de Excel", "*.xlsx"), ("Todos los archivos", "*.*")])

    def pedir_carpeta(self):
        return filedialog.askdirectory(title="Carpeta donde guardar los resultados")

    def mostrar_archivo(self, ruta):
        self.variable_ruta.set(ruta)
        self.boton_verificar.configure(state="normal")
        self.boton_guardar.configure(state="disabled")
        self.limpiar_resultado()
        self._cambiar_estado("Archivo listo. Presione «Verificar».", COLOR_NEUTRO)

    def indicar_ocupado(self, ocupado):
        self.raiz.configure(cursor="watch" if ocupado else "")
        self.boton_verificar.configure(state="disabled" if ocupado else "normal")
        self.raiz.update_idletasks()

    def limpiar_resultado(self):
        for tabla in (self.tabla_resumen, self.tabla_detalle):
            tabla.delete(*tabla.get_children())
        for variable in self.variable_cifra.values():
            variable.set("—")

    def mostrar_resultado(self, resultado):
        self.limpiar_resultado()
        self.variable_cifra["total"].set(str(resultado.total))
        self.variable_cifra["coincidente"].set(str(resultado.coincidente))
        self.variable_cifra["discrepancia"].set(str(resultado.discrepancia))

        for resumen in resultado.lista_resumen:
            self.tabla_resumen.insert("", "end", tags=("falla",) if resumen.discrepancia else (),
                                      values=(resumen.grupo, resumen.total, resumen.coincidente,
                                              resumen.discrepancia))
        self.tabla_resumen.insert("", "end", tags=("total",),
                                  values=("TOTAL", resultado.total, resultado.coincidente,
                                          resultado.discrepancia))

        for c in resultado.lista_comparacion:
            self.tabla_detalle.insert("", "end", tags=() if c["coincide"] else ("falla",), values=(
                c["grupo"], c["celda"], c["sku"], formatear(c["calculado"]), formatear(c["libro"]),
                "Coincide" if c["coincide"] else "Discrepancia"))

        if resultado.superado:
            self._cambiar_estado("✔ Verificación superada: las {} comparaciones coinciden "
                                 "(0 discrepancias).".format(resultado.total), COLOR_OK)
        else:
            self._cambiar_estado("✖ Se encontraron {} discrepancias de {} comparaciones. "
                                 "Revise la pestaña «Detalle» (filas en rojo).".format(
                                     resultado.discrepancia, resultado.total), COLOR_FALLA)
        self.boton_guardar.configure(state="normal")

    def mostrar_error(self, mensaje):
        self.limpiar_resultado()
        self.boton_guardar.configure(state="disabled")
        self._cambiar_estado("No se pudo verificar el archivo.", COLOR_FALLA)
        messagebox.showerror("No se pudo verificar", mensaje, parent=self.raiz)

    def mostrar_mensaje(self, titulo, mensaje):
        messagebox.showinfo(titulo, mensaje, parent=self.raiz)

    def _cambiar_estado(self, texto, color):
        self.etiqueta_estado.configure(text=texto, bg=color)
