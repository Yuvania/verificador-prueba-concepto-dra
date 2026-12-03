# -*- coding: utf-8 -*-
"""
Verificador de la prueba de concepto D→R→A — aplicación de escritorio (Tkinter).

Ejecución:  python main.py
"""

import logging
import tkinter as tk

from controlador.verificacion_controlador import VerificacionControlador
from vista.ventana_principal import VentanaPrincipal


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    raiz = tk.Tk()
    vista = VentanaPrincipal(raiz)
    VerificacionControlador(vista)
    raiz.mainloop()


if __name__ == "__main__":
    main()
