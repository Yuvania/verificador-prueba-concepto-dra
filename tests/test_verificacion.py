# -*- coding: utf-8 -*-
"""Pruebas del modelo de verificación con el libro de ejemplo."""

import csv
import os
import sys

import openpyxl
import pytest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

from modelo.reporte import generar_texto, guardar_csv, guardar_texto  # noqa: E402
from modelo.verificacion import ErrorLibro, verificar_libro  # noqa: E402

LIBRO_EJEMPLO = os.path.join(RAIZ, "ejemplo", "PRUEBA_CONCEPTO_MODELO_DRA_20_PRODUCTOS.xlsx")


def test_libro_ejemplo_coincide_en_todas_las_comparaciones():
    resultado = verificar_libro(LIBRO_EJEMPLO)
    assert resultado.total == 478
    assert resultado.discrepancia == 0
    assert resultado.superado


def test_resumen_por_grupo_suma_el_total():
    resultado = verificar_libro(LIBRO_EJEMPLO)
    assert sum(r.total for r in resultado.lista_resumen) == resultado.total
    conteo = {r.grupo: r.total for r in resultado.lista_resumen}
    assert conteo["Quiebres y servicio"] == 100
    assert conteo["Stock de seguridad SS"] == 19
    assert conteo["Margen, DOH y rotación"] == 27


def _copia_alterada(tmp_path, cambio):
    libro = openpyxl.load_workbook(LIBRO_EJEMPLO, data_only=True)
    for hoja, celda, valor in cambio:
        libro[hoja][celda] = valor
    ruta = tmp_path / "alterado.xlsx"
    libro.save(ruta)
    return ruta


def test_detecta_cambio_de_plazo_sin_recalcular(tmp_path):
    # Prueba de sensibilidad P1: L_ref de SKU-002 de 4 a 20 días.
    ruta = _copia_alterada(tmp_path, [("Indicadores y alertas", "C21", 20)])
    resultado = verificar_libro(ruta)
    assert not resultado.superado
    rop = [c for c in resultado.lista_discrepancia if c["celda"] == "F44"]
    assert rop and rop[0]["calculado"] == 66


def test_detecta_conteo_sin_movimiento(tmp_path):
    # Prueba de sensibilidad P2: lote L002-B de 40 a 35 sin registrar movimiento.
    ruta = _copia_alterada(tmp_path, [("Productos y lotes", "F31", 35)])
    resultado = verificar_libro(ruta)
    conciliacion = [c for c in resultado.lista_discrepancia if c["celda"] == "J44"]
    assert conciliacion and conciliacion[0]["calculado"] == "Diferencia: -5"


def test_rechaza_libro_sin_hojas_esperadas(tmp_path):
    libro = openpyxl.Workbook()
    ruta = tmp_path / "otro.xlsx"
    libro.save(ruta)
    with pytest.raises(ErrorLibro):
        verificar_libro(ruta)


def test_rechaza_archivo_que_no_es_excel(tmp_path):
    ruta = tmp_path / "texto.xlsx"
    ruta.write_text("no es un libro", encoding="utf-8")
    with pytest.raises(ErrorLibro):
        verificar_libro(ruta)


def test_genera_txt_y_csv(tmp_path):
    resultado = verificar_libro(LIBRO_EJEMPLO)
    ruta_txt, ruta_csv = tmp_path / "salida.txt", tmp_path / "detalle.csv"
    guardar_texto(resultado, ruta_txt)
    guardar_csv(resultado, ruta_csv)
    assert "0 discrepancias" in ruta_txt.read_text(encoding="utf-8")
    assert "TOTAL" in generar_texto(resultado)
    with open(ruta_csv, encoding="utf-8-sig", newline="") as archivo:
        fila = list(csv.reader(archivo, delimiter=";"))
    assert len(fila) == 479  # encabezado + 478 comparaciones
