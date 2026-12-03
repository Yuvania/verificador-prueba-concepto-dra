# -*- coding: utf-8 -*-
"""
Modelo: generación de los archivos de resultados de la verificación.

- salida_verificacion.txt: resumen por indicador, total y lista de discrepancias.
- detalle_comparaciones.csv: una fila por comparación (separador «;», UTF-8 con BOM
  para que Excel lo abra con tildes correctas).
"""

import csv
from datetime import date, datetime

from modelo.verificacion import a_fecha

NOMBRE_TXT = "salida_verificacion.txt"
NOMBRE_CSV = "detalle_comparaciones.csv"


def formatear(valor):
    if isinstance(valor, float):
        return "{:.6f}".format(valor).rstrip("0").rstrip(".")
    if isinstance(valor, (date, datetime)):
        return a_fecha(valor).isoformat()
    return str(valor)


def generar_texto(resultado):
    """Devuelve el informe en texto plano, igual al que imprime la versión de consola."""
    linea = []
    linea.append("=" * 78)
    linea.append("VERIFICACIÓN INDEPENDIENTE DE LA PRUEBA DE CONCEPTO D→R→A")
    linea.append("Archivo verificado: " + resultado.nombre_archivo)
    linea.append("Fecha de ejecución: " + resultado.fecha_ejecucion.strftime("%Y-%m-%d %H:%M"))
    linea.append("=" * 78)
    linea.append("{:<42}{:>12}{:>12}{:>12}".format("Indicador o regla", "Comparac.", "Coinciden", "Discrep."))
    linea.append("-" * 78)
    for resumen in resultado.lista_resumen:
        linea.append("{:<42}{:>12}{:>12}{:>12}".format(
            resumen.grupo, resumen.total, resumen.coincidente, resumen.discrepancia))
    linea.append("-" * 78)
    linea.append("{:<42}{:>12}{:>12}{:>12}".format(
        "TOTAL", resultado.total, resultado.coincidente, resultado.discrepancia))
    linea.append("=" * 78)
    linea.append("")
    if resultado.lista_discrepancia:
        linea.append("DISCREPANCIAS:")
        for c in resultado.lista_discrepancia:
            linea.append("  {:<12} {:<10} calculado = {:<30} libro = {}".format(
                c["celda"], c["sku"], formatear(c["calculado"]), formatear(c["libro"])))
    else:
        linea.append("Resultado: todas las comparaciones coinciden (0 discrepancias).")
    return "\n".join(linea) + "\n"


def guardar_texto(resultado, ruta):
    with open(ruta, "w", encoding="utf-8") as archivo:
        archivo.write(generar_texto(resultado))


def guardar_csv(resultado, ruta):
    with open(ruta, "w", newline="", encoding="utf-8-sig") as archivo:
        escritor = csv.writer(archivo, delimiter=";")
        escritor.writerow(["Grupo", "Celda del libro", "SKU o clase", "Valor recalculado (Python)",
                           "Valor del libro", "Resultado"])
        for c in resultado.lista_comparacion:
            escritor.writerow([c["grupo"], c["celda"], c["sku"], formatear(c["calculado"]),
                               formatear(c["libro"]), "Coincide" if c["coincide"] else "Discrepancia"])
