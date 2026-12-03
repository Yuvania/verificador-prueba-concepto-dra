# -*- coding: utf-8 -*-
"""
Controlador: conecta la vista Tkinter con el modelo de verificación y de reportes.
"""

import logging
import os

from modelo.reporte import NOMBRE_CSV, NOMBRE_TXT, guardar_csv, guardar_texto
from modelo.verificacion import ErrorLibro, verificar_libro

registro = logging.getLogger(__name__)


class VerificacionControlador:
    def __init__(self, vista):
        self.vista = vista
        self.ruta_archivo = None
        self.resultado = None
        vista.al_seleccionar = self.seleccionar_archivo
        vista.al_verificar = self.verificar
        vista.al_guardar = self.guardar_resultado

    def seleccionar_archivo(self):
        ruta = self.vista.pedir_archivo()
        if not ruta:
            return
        self.ruta_archivo = ruta
        self.resultado = None
        self.vista.mostrar_archivo(ruta)

    def verificar(self):
        if not self.ruta_archivo:
            self.vista.mostrar_error("Primero seleccione el archivo .xlsx de la prueba de concepto.")
            return
        self.vista.indicar_ocupado(True)
        try:
            self.resultado = verificar_libro(self.ruta_archivo)
        except ErrorLibro as error:
            registro.warning("Archivo no válido %s: %s", self.ruta_archivo, error)
            self.resultado = None
            self.vista.mostrar_error(str(error))
            return
        except Exception as error:  # error inesperado: se registra y se informa
            registro.exception("Error inesperado al verificar %s", self.ruta_archivo)
            self.resultado = None
            self.vista.mostrar_error("Ocurrió un error inesperado: {}".format(error))
            return
        finally:
            self.vista.indicar_ocupado(False)

        registro.info("Verificación de %s: %d de %d coincidencias", self.resultado.nombre_archivo,
                      self.resultado.coincidente, self.resultado.total)
        self.vista.mostrar_resultado(self.resultado)

    def guardar_resultado(self):
        if self.resultado is None:
            self.vista.mostrar_error("Primero ejecute la verificación.")
            return
        carpeta = self.vista.pedir_carpeta()
        if not carpeta:
            return
        ruta_txt = os.path.join(carpeta, NOMBRE_TXT)
        ruta_csv = os.path.join(carpeta, NOMBRE_CSV)
        try:
            guardar_texto(self.resultado, ruta_txt)
            guardar_csv(self.resultado, ruta_csv)
        except OSError as error:
            registro.error("No se pudieron guardar los resultados en %s: %s", carpeta, error)
            self.vista.mostrar_error("No se pudieron guardar los archivos: {}".format(error))
            return
        self.vista.mostrar_mensaje("Resultados guardados",
                                   "Se guardaron los archivos:\n\n{}\n{}".format(ruta_txt, ruta_csv))
