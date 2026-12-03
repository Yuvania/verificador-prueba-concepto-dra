# -*- coding: utf-8 -*-
"""
Verificador de la prueba de concepto D→R→A — versión de línea de comandos.

Uso:
    python verificar_consola.py PRUEBA_CONCEPTO_MODELO_DRA_20_PRODUCTOS.xlsx
    python verificar_consola.py ARCHIVO.xlsx --salida carpeta_resultados

Imprime el resumen en pantalla. Con --salida guarda además salida_verificacion.txt
y detalle_comparaciones.csv en la carpeta indicada. Devuelve código 0 si todas las
comparaciones coinciden y 1 si hay discrepancias o el archivo no es válido.
"""

import argparse
import os
import sys

from modelo.reporte import NOMBRE_CSV, NOMBRE_TXT, generar_texto, guardar_csv, guardar_texto
from modelo.verificacion import ErrorLibro, verificar_libro


def main():
    analizador = argparse.ArgumentParser(
        description="Verificación independiente del libro de la prueba de concepto D→R→A.")
    analizador.add_argument("archivo", help="Ruta del archivo .xlsx recalculado")
    analizador.add_argument("--salida", help="Carpeta donde guardar el TXT y el CSV de resultados")
    argumento = analizador.parse_args()

    try:
        resultado = verificar_libro(argumento.archivo)
    except ErrorLibro as error:
        print("Error:", error, file=sys.stderr)
        return 1

    print(generar_texto(resultado), end="")
    if argumento.salida:
        os.makedirs(argumento.salida, exist_ok=True)
        guardar_texto(resultado, os.path.join(argumento.salida, NOMBRE_TXT))
        guardar_csv(resultado, os.path.join(argumento.salida, NOMBRE_CSV))
        print("Resultados guardados en:", os.path.abspath(argumento.salida))
    return 0 if resultado.superado else 1


if __name__ == "__main__":
    sys.exit(main())
