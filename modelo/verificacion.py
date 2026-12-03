# -*- coding: utf-8 -*-
"""
Modelo: verificación independiente del libro de la prueba de concepto D→R→A.

Lee del libro únicamente las celdas de entrada (datos sintéticos y parámetros),
recalcula en Python los indicadores y alertas de los 20 SKU según las secciones
4.5 y 4.6 de la tesis (Tabla M2 del Apéndice M) y compara cada valor con el que
el libro guardó tras recalcularse en LibreOffice Calc o Excel.

Este módulo no depende de la interfaz: lo usan la vista Tkinter (por medio del
controlador) y la versión de línea de comandos.
"""

import math
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

import zipfile

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException


class ErrorLibro(Exception):
    """El archivo no tiene la estructura esperada o no contiene valores calculados."""


# ---------------------------------------------------------------------------
# Ubicación de las hojas y bloques en el libro
# ---------------------------------------------------------------------------
HOJA_PRODUCTO = "Productos y lotes"
HOJA_MOVIMIENTO = "Movimientos"
HOJA_INDICADOR = "Indicadores y alertas"
HOJA_DECISION = "Decisiones y seguimiento"

FILA_MAESTRO = (6, 25)        # Hoja 1, bloque A
FILA_LOTE = (29, 54)          # Hoja 1, bloque B
FILA_MOVIMIENTO = (6, 204)    # Hoja 2
FILA_PARAMETRO_SKU = (20, 39) # Hoja 3, bloque 1
FILA_REGLA1 = 43              # Hoja 3, bloque 2 (primera fila)
FILA_REGLA2 = 66              # Hoja 3, bloque 3
FILA_REGLA3 = 90              # Hoja 3, bloque 4
FILA_REGLA4 = 113             # Hoja 3, bloque 5
FILA_FINANCIERO = 136         # Hoja 3, bloque 6
FILA_CLASE = (159, 161)       # Hoja 3, bloque 6b
FILA_ESCENARIO = (165, 176)   # Hoja 3, bloque 7
FILA_CONTROL = (180, 191)     # Hoja 3, bloque 8
FILA_BITACORA = (6, 15)       # Hoja 4

TOLERANCIA = 1e-6
TEXTO_ERROR = ("#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!",
               "#VALOR!", "#NOMBRE?", "#¡DIV/0!", "#¡REF!", "#¡VALOR!", "Err:")


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def a_fecha(valor):
    """Convierte un valor de celda en date, o devuelve None si no es una fecha."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    return None


def es_numero(valor):
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


def redondear_mas(valor):
    """Equivalente de REDONDEAR.MAS(x; 0) para valores positivos."""
    return math.ceil(round(valor, 9))


def restar_meses(fecha, meses):
    """Equivalente de FECHA.MES(fecha; -meses): conserva el día o usa el último del mes."""
    total = fecha.year * 12 + (fecha.month - 1) - meses
    anio, mes = divmod(total, 12)
    mes += 1
    if mes == 12:
        ultimo_dia = 31
    else:
        ultimo_dia = (date(anio, mes + 1, 1) - timedelta(days=1)).day
    return date(anio, mes, min(fecha.day, ultimo_dia))


def es_texto_error(valor):
    return isinstance(valor, str) and valor.strip().startswith(TEXTO_ERROR)


def valores_iguales(calculado, libro):
    """Compara un valor recalculado con el valor guardado en el libro."""
    if es_numero(calculado) and es_numero(libro):
        return abs(calculado - libro) <= TOLERANCIA * max(1.0, abs(libro))
    fecha_calculada, fecha_libro = a_fecha(calculado), a_fecha(libro)
    if fecha_calculada is not None or fecha_libro is not None:
        return fecha_calculada == fecha_libro
    return str(calculado).strip() == str(libro).strip()


# ---------------------------------------------------------------------------
# Lectura de las celdas de entrada
# ---------------------------------------------------------------------------
def leer_entrada(libro):
    hoja_producto = libro[HOJA_PRODUCTO]
    hoja_movimiento = libro[HOJA_MOVIMIENTO]
    hoja_indicador = libro[HOJA_INDICADOR]
    hoja_decision = libro[HOJA_DECISION]

    def celda(hoja, fila, columna):
        return hoja.cell(fila, columna).value

    # Parámetros generales (bloque 0). INICIO se recalcula, no se lee.
    parametro = {
        "corte": a_fecha(celda(hoja_indicador, 5, 2)),
        "ventana": celda(hoja_indicador, 6, 2),
        "rojo": celda(hoja_indicador, 8, 2),
        "ambar": celda(hoja_indicador, 9, 2),
        "alerta_dev": celda(hoja_indicador, 10, 2),
        "umbral_quiebre": celda(hoja_indicador, 11, 2),
        "ventana_episodio": celda(hoja_indicador, 12, 2),
        "servicio_min": celda(hoja_indicador, 13, 2),
        "factor_sobrestock": celda(hoja_indicador, 14, 2),
        "semana_sobrestock": celda(hoja_indicador, 15, 2),
        "vigencia": a_fecha(celda(hoja_indicador, 16, 2)),
    }
    parametro["inicio"] = parametro["corte"] - timedelta(days=parametro["ventana"] - 1)

    lista_producto = []
    for fila in range(FILA_MAESTRO[0], FILA_MAESTRO[1] + 1):
        lista_producto.append({
            "sku": celda(hoja_producto, fila, 1),
            "abc": celda(hoja_producto, fila, 4),
            "meses_devolucion": celda(hoja_producto, fila, 6),
            "costo": celda(hoja_producto, fila, 7),
            "precio": celda(hoja_producto, fila, 8),
            "situacion": celda(hoja_producto, fila, 9),
            "pmcm": celda(hoja_producto, fila, 10),
            "pmvc": celda(hoja_producto, fila, 11),
        })

    lista_lote = []
    for fila in range(FILA_LOTE[0], FILA_LOTE[1] + 1):
        lista_lote.append({
            "lote": celda(hoja_producto, fila, 1),
            "sku": celda(hoja_producto, fila, 2),
            "fisica": celda(hoja_producto, fila, 6),
            "estado": celda(hoja_producto, fila, 7),
            "vencimiento": a_fecha(celda(hoja_producto, fila, 9)),
        })

    lista_movimiento = []
    for fila in range(FILA_MOVIMIENTO[0], FILA_MOVIMIENTO[1] + 1):
        if celda(hoja_movimiento, fila, 1) is None:
            continue
        lista_movimiento.append({
            "sku": celda(hoja_movimiento, fila, 2),
            "fecha": a_fecha(celda(hoja_movimiento, fila, 3)),
            "tipo": celda(hoja_movimiento, fila, 4),
            "cantidad": celda(hoja_movimiento, fila, 5),
            "estado": celda(hoja_movimiento, fila, 7),
            "despacho": a_fecha(celda(hoja_movimiento, fila, 10)),
            "recepcion": a_fecha(celda(hoja_movimiento, fila, 11)),
            "fin": a_fecha(celda(hoja_movimiento, fila, 12)),
            "fecha_texto_valida": celda(hoja_movimiento, fila, 3) is not None,
            "recepcion_vacia": celda(hoja_movimiento, fila, 11) in (None, ""),
        })

    parametro_sku = {}
    for fila in range(FILA_PARAMETRO_SKU[0], FILA_PARAMETRO_SKU[1] + 1):
        # La columna A del bloque 1 es un vínculo; el SKU se toma del maestro por posición.
        sku = lista_producto[fila - FILA_PARAMETRO_SKU[0]]["sku"]
        parametro_sku[sku] = {
            "l_ref": celda(hoja_indicador, fila, 3),
            "dias_adicional": celda(hoja_indicador, fila, 4),
            "horizonte": celda(hoja_indicador, fila, 5),
            "meta": celda(hoja_indicador, fila, 6),
            "registro_completo": celda(hoja_indicador, fila, 7),
        }

    lista_escenario = []
    for fila in range(FILA_ESCENARIO[0], FILA_ESCENARIO[1] + 1):
        lista_escenario.append({
            "numero": celda(hoja_indicador, fila, 1),
            "sku": celda(hoja_indicador, fila, 3),
            "esperado": celda(hoja_indicador, fila, 6),
        })

    umbral_clase = {}
    for fila in range(FILA_CLASE[0], FILA_CLASE[1] + 1):
        umbral_clase[celda(hoja_indicador, fila, 1)] = celda(hoja_indicador, fila, 7)

    lista_bitacora = []
    for fila in range(FILA_BITACORA[0], FILA_BITACORA[1] + 1):
        lista_bitacora.append({
            "id": celda(hoja_decision, fila, 1),
            "sku": celda(hoja_decision, fila, 3),
            "regla": celda(hoja_decision, fila, 4) or "",
            "descripcion": celda(hoja_decision, fila, 5) or "",
        })

    return (parametro, lista_producto, lista_lote, lista_movimiento, parametro_sku,
            lista_escenario, umbral_clase, lista_bitacora)


# ---------------------------------------------------------------------------
# Recalculo independiente
# ---------------------------------------------------------------------------
def calcular_movimiento(mov, p):
    """Fecha efectiva, efecto físico, efecto en PI, demanda en ventana y días sin existencias."""
    tipo, estado, cantidad = mov["tipo"], mov["estado"], mov["cantidad"] or 0

    if tipo in ("Recepción de compra", "Traslado entrante"):
        efectiva = mov["recepcion"] or mov["fecha"]
    elif tipo in ("Traslado saliente", "Devolución a proveedor"):
        efectiva = mov["despacho"] or mov["fecha"]
    else:
        efectiva = mov["fecha"]

    if tipo == "Saldo inicial (conteo)":
        fisico = cantidad
    elif tipo in ("Recepción de compra", "Traslado entrante") and estado == "Recibido":
        fisico = cantidad
    elif tipo in ("Venta", "Salida por canje"):
        fisico = -cantidad
    elif tipo == "Traslado saliente" and estado in ("Despachado", "Recibido en destino"):
        fisico = -cantidad
    elif tipo == "Devolución a proveedor" and estado in ("Despachado", "Aceptada"):
        fisico = -cantidad
    elif tipo == "Baja (disposición final)" and estado == "Ejecutada":
        fisico = -cantidad
    else:
        fisico = 0

    if tipo in ("Pedido a proveedor", "Traslado entrante") and estado in ("Confirmado", "Despachado"):
        efecto_pi = cantidad
    elif tipo == "Traslado saliente" and estado == "Autorizado":
        efecto_pi = -cantidad
    elif tipo == "Apartado" and estado == "Vigente":
        efecto_pi = -cantidad
    else:
        efecto_pi = 0

    en_ventana = mov["fecha"] is not None and p["inicio"] <= mov["fecha"] <= p["corte"]
    demanda = cantidad if (tipo in ("Venta", "Salida por canje", "Demanda no atendida") and en_ventana) else 0

    dias_quiebre = 0
    if tipo == "Episodio de quiebre":
        fin = min(mov["fin"] or p["corte"], p["corte"])
        dias_quiebre = max(0, (fin - max(mov["fecha"], p["inicio"])).days + 1)

    return efectiva, fisico, efecto_pi, demanda, dias_quiebre


def validar_movimiento(mov, conjunto_sku):
    if mov["sku"] not in conjunto_sku:
        return "SKU no válido"
    if mov["fecha"] is None:
        return "Fecha no válida"
    if (mov["tipo"] in ("Recepción de compra", "Traslado entrante") and mov["estado"] == "Recibido"
            and mov["recepcion_vacia"]):
        return "Falta fecha de recepción"
    if mov["recepcion"] is not None and mov["recepcion"] < mov["fecha"]:
        return "Recepción anterior al registro"
    if mov["tipo"] == "Episodio de quiebre" and mov["fin"] is not None and mov["fin"] < mov["fecha"]:
        return "Fin anterior al inicio"
    if mov["tipo"] != "Episodio de quiebre" and not es_numero(mov["cantidad"]):
        return "Cantidad faltante"
    return "OK"


def calcular_lote(lote, producto_por_sku, p):
    dias = (lote["vencimiento"] - p["corte"]).days if lote["vencimiento"] else None
    utilizable = lote["fisica"] if (lote["estado"] == "Apto" and dias is not None and dias > 0) else 0

    if dias is None:
        semaforo = "Revisar fecha"
    elif dias <= 0:
        semaforo = "Vencido"
    elif dias <= p["rojo"]:
        semaforo = "Rojo"
    elif dias <= p["ambar"]:
        semaforo = "Ámbar"
    else:
        semaforo = "Verde"

    meses = producto_por_sku[lote["sku"]]["meses_devolucion"]
    if lote["vencimiento"] is None:
        limite = "Fecha no válida"
    elif meses in (None, ""):
        limite = "Sin política registrada"
    else:
        limite = restar_meses(lote["vencimiento"], meses)

    if isinstance(limite, date):
        dias_limite = (limite - p["corte"]).days
        if dias_limite < 0:
            alerta_dev = "Plazo de devolución vencido"
        elif dias_limite <= p["alerta_dev"]:
            alerta_dev = "Devolución próxima"
        else:
            alerta_dev = "Sin alerta"
    else:
        alerta_dev = "Sin política registrada"

    return {"utilizable": utilizable, "semaforo": semaforo, "alerta_dev": alerta_dev}


def recalcular(entrada):
    (p, lista_producto, lista_lote, lista_movimiento, parametro_sku,
     lista_escenario, umbral_clase, lista_bitacora) = entrada

    producto_por_sku = OrderedDict((prod["sku"], prod) for prod in lista_producto)
    conjunto_sku = set(producto_por_sku)

    for mov in lista_movimiento:
        (mov["efectiva"], mov["fisico"], mov["efecto_pi"],
         mov["demanda"], mov["dias_quiebre"]) = calcular_movimiento(mov, p)
        mov["validacion"] = validar_movimiento(mov, conjunto_sku)

    for lote in lista_lote:
        lote.update(calcular_lote(lote, producto_por_sku, p))

    def movimiento_de(sku):
        return [m for m in lista_movimiento if m["sku"] == sku]

    def lote_de(sku):
        return [l for l in lista_lote if l["sku"] == sku]

    def existencia_a(sku, fecha_cierre, estricto=False):
        total = 0
        for m in movimiento_de(sku):
            if m["efectiva"] is None:
                continue
            if (m["efectiva"] < fecha_cierre) if estricto else (m["efectiva"] <= fecha_cierre):
                total += m["fisico"]
        return total

    resultado = OrderedDict()
    for sku, prod in producto_por_sku.items():
        ps = parametro_sku[sku]
        r = {}

        # Bloque 2 — Regla 1
        r["demanda_ventana"] = sum(m["demanda"] for m in movimiento_de(sku))
        con_base = r["demanda_ventana"] > 0
        r["d"] = r["demanda_ventana"] / p["ventana"] if con_base else 0
        r["ss"] = redondear_mas(r["d"] * ps["dias_adicional"]) if con_base else "—"
        r["rop"] = r["d"] * ps["l_ref"] + r["ss"] if con_base else "—"
        r["fisica_lote"] = sum(l["fisica"] for l in lote_de(sku))
        r["utilizable"] = sum(l["utilizable"] for l in lote_de(sku))
        r["fisica_mov"] = existencia_a(sku, p["corte"])
        diferencia = r["fisica_lote"] - r["fisica_mov"]
        r["conciliacion"] = "Conciliado" if diferencia == 0 else "Diferencia: " + str(diferencia)
        recepcion = sum(m["efecto_pi"] for m in movimiento_de(sku) if m["efecto_pi"] > 0)
        compromiso = -sum(m["efecto_pi"] for m in movimiento_de(sku) if m["efecto_pi"] < 0)
        r["pi"] = r["utilizable"] + recepcion - compromiso
        r["cobertura"] = r["utilizable"] / r["d"] if con_base else "Sin base de consumo"
        if not con_base:
            r["alerta_reposicion"] = "Revisión humana: sin base de consumo"
        else:
            r["alerta_reposicion"] = "Alerta: PI < ROP" if r["pi"] < r["rop"] else "Sin alerta"
        if con_base:
            s_f = r["d"] * (ps["l_ref"] + ps["horizonte"]) + r["ss"]
            r["q_f"] = max(0, s_f - r["pi"])
        else:
            r["q_f"] = "—"

        # Bloque 3 — Regla 2
        semaforo = [l["semaforo"] for l in lote_de(sku)]
        if "Vencido" in semaforo:
            r["alerta_fefo"] = "Vencido – separar del inventario utilizable"
        elif "Rojo" in semaforo:
            r["alerta_fefo"] = "Rojo – revisión sanitaria y comercial"
        elif "Ámbar" in semaforo:
            r["alerta_fefo"] = "Ámbar – mayor vigilancia"
        elif "Verde" in semaforo:
            r["alerta_fefo"] = "Verde – control ordinario"
        else:
            r["alerta_fefo"] = "Sin lotes"
        alerta_dev = [l["alerta_dev"] for l in lote_de(sku)]
        if "Devolución próxima" in alerta_dev:
            r["alerta_devolucion"] = "Devolución próxima"
        elif "Plazo de devolución vencido" in alerta_dev:
            r["alerta_devolucion"] = "Plazo de devolución vencido"
        else:
            r["alerta_devolucion"] = "Sin alerta"

        # Bloque 4 — Regla 3 (cuatro cierres semanales)
        lista_cierre = [p["corte"] - timedelta(days=dias) for dias in (21, 14, 7, 0)]
        lista_saldo = [m for m in movimiento_de(sku) if m["tipo"] == "Saldo inicial (conteo)"]
        observado = sum(1 for c in lista_cierre if any(m["fecha"] <= c for m in lista_saldo))
        if con_base:
            lista_cobertura = [existencia_a(sku, c) / r["d"] for c in lista_cierre]
            excedido = sum(1 for cob in lista_cobertura if cob > p["factor_sobrestock"] * ps["meta"])
        else:
            excedido = 0
        if not con_base:
            r["alerta_sobrestock"] = "Sin base de consumo"
        elif observado < p["semana_sobrestock"]:
            r["alerta_sobrestock"] = "Pendiente de observación"
        elif excedido >= p["semana_sobrestock"]:
            r["alerta_sobrestock"] = "Revisar sobrestock (4/4 semanas)"
        else:
            r["alerta_sobrestock"] = "Sin alerta"

        # Bloque 5 — Regla 4
        inicio_episodio = p["corte"] - timedelta(days=p["ventana_episodio"] - 1)
        r["episodio"] = sum(1 for m in movimiento_de(sku)
                            if m["tipo"] == "Episodio de quiebre"
                            and inicio_episodio <= m["fecha"] <= p["corte"])
        r["dias_sin_existencia"] = sum(m["dias_quiebre"] for m in movimiento_de(sku))
        venta_canje = sum(m["demanda"] for m in movimiento_de(sku)
                          if m["tipo"] in ("Venta", "Salida por canje"))
        r["no_atendida"] = sum(m["demanda"] for m in movimiento_de(sku)
                               if m["tipo"] == "Demanda no atendida")
        demanda_total = venta_canje + r["no_atendida"]
        if ps["registro_completo"] != "Sí":
            r["servicio"] = "No disponible"
        elif demanda_total == 0:
            r["servicio"] = "Sin demanda registrada"
        else:
            r["servicio"] = 1 - r["no_atendida"] / demanda_total
        if r["episodio"] >= p["umbral_quiebre"]:
            r["alerta_quiebre"] = "Alerta antiquiebres"
        elif es_numero(r["servicio"]) and r["servicio"] < p["servicio_min"]:
            r["alerta_quiebre"] = "Alerta antiquiebres"
        else:
            r["alerta_quiebre"] = "Sin alerta"

        # Bloque 6 — indicadores financieros y Regla 5
        costo = prod["costo"] if es_numero(prod["costo"]) else None
        precio = prod["precio"] if es_numero(prod["precio"]) else None
        r["margen"] = (precio - costo) / precio if (costo is not None and precio) else "No disponible"
        r["costo_disponible"] = costo is not None
        if costo is not None:
            existencia_inicio = existencia_a(sku, p["inicio"], estricto=True)
            unidad_vendida = sum(m["demanda"] for m in movimiento_de(sku) if m["tipo"] == "Venta")
            r["inventario_inicio_costo"] = existencia_inicio * costo
            r["inventario_final_costo"] = r["fisica_lote"] * costo
            r["costo_venta"] = unidad_vendida * costo
        else:
            r["inventario_inicio_costo"] = r["inventario_final_costo"] = r["costo_venta"] = 0

        situacion = prod["situacion"]
        if situacion == "No aplica (fuera del alcance declarado)":
            r["regla5"] = "No aplica"
        elif situacion == "No evaluado":
            r["regla5"] = "No evaluado"
        elif not (es_numero(prod["pmcm"]) and es_numero(prod["pmvc"])):
            r["regla5"] = "Pendiente de verificación normativa"
        elif p["corte"] < p["vigencia"]:
            r["regla5"] = "No evaluado: régimen no vigente a la fecha de corte"
        elif prod["costo"] > prod["pmcm"] or prod["precio"] > prod["pmvc"]:
            r["regla5"] = "Diferencia por revisar antes de la transacción"
        else:
            r["regla5"] = "Sin diferencias frente a los topes cargados"

        resultado[sku] = r

    # Bloque 6b — DOH financiero y rotación por clase ABC
    clase_resultado = OrderedDict()
    for clase, umbral in umbral_clase.items():
        lista_sku = [s for s, prod in producto_por_sku.items() if prod["abc"] == clase]
        sin_costo = sum(1 for s in lista_sku if not resultado[s]["costo_disponible"])
        if sin_costo > 0:
            doh = evaluacion = rotacion = "No disponible"
        else:
            inventario_promedio = sum(resultado[s]["inventario_inicio_costo"]
                                      + resultado[s]["inventario_final_costo"] for s in lista_sku) / 2
            costo_venta = sum(resultado[s]["costo_venta"] for s in lista_sku)
            if costo_venta == 0:
                doh = evaluacion = rotacion = "No disponible"
            else:
                doh = inventario_promedio / (costo_venta / p["ventana"])
                evaluacion = ("Dentro del umbral inicial" if doh <= umbral
                              else "Por encima del umbral inicial")
                rotacion = costo_venta / inventario_promedio
        clase_resultado[clase] = {"doh": doh, "evaluacion": evaluacion, "rotacion": rotacion}

    # Bloque 7 — resultado obtenido de cada escenario (según la regla que evalúa)
    campo_escenario = {1: "alerta_reposicion", 2: "alerta_reposicion", 3: "cobertura",
                       4: "alerta_fefo", 5: "alerta_fefo", 6: "alerta_fefo",
                       7: "alerta_devolucion", 8: "pi", 9: "alerta_sobrestock",
                       10: "alerta_quiebre", 11: "margen", 12: "regla5"}
    for esc in lista_escenario:
        esc["obtenido"] = resultado[esc["sku"]][campo_escenario[esc["numero"]]]
        esc["coincide"] = valores_iguales(esc["obtenido"], esc["esperado"])

    # Hoja 4 — alerta vigente vinculada a cada registro de la bitácora
    for bit in lista_bitacora:
        r = resultado.get(bit["sku"])
        if r is None:
            bit["alerta"] = "SKU no válido"
        elif bit["regla"].startswith("Regla 1"):
            bit["alerta"] = r["alerta_reposicion"]
        elif bit["regla"].startswith("Regla 2"):
            bit["alerta"] = (r["alerta_devolucion"] if "devolución" in bit["descripcion"].lower()
                             else r["alerta_fefo"])
        elif bit["regla"].startswith("Regla 3"):
            bit["alerta"] = r["alerta_sobrestock"]
        elif bit["regla"].startswith("Regla 4"):
            bit["alerta"] = r["alerta_quiebre"]
        elif bit["regla"].startswith("Regla 5"):
            bit["alerta"] = r["regla5"]
        else:
            bit["alerta"] = r["margen"]

    # Bloque 8 — controles técnicos (los de errores se evalúan sobre el libro calculado)
    lista_sku_maestro = [prod["sku"] for prod in lista_producto]
    control = OrderedDict()
    control["Productos en el maestro (Hoja 1)"] = sum(1 for s in lista_sku_maestro if s)
    control["SKU duplicados en el maestro"] = sum(1 for s in lista_sku_maestro
                                                  if lista_sku_maestro.count(s) > 1)
    control["Lotes con SKU no válido"] = sum(1 for l in lista_lote if l["sku"] not in conjunto_sku)
    control["Lotes con fecha de vencimiento no válida"] = sum(1 for l in lista_lote
                                                              if l["vencimiento"] is None)
    control["Movimientos con validación distinta de «OK»"] = sum(1 for m in lista_movimiento
                                                                 if m["validacion"] != "OK")
    control["SKU no conciliados entre Hoja 1 y Hoja 2"] = sum(1 for r in resultado.values()
                                                              if r["conciliacion"] != "Conciliado")
    control["Escenarios que coinciden"] = sum(1 for e in lista_escenario if e["coincide"])
    control["Unidades utilizables mayores que las físicas (lotes)"] = sum(
        1 for l in lista_lote if l["utilizable"] > l["fisica"])

    return resultado, clase_resultado, lista_escenario, lista_bitacora, control


# ---------------------------------------------------------------------------
# Comparación con los valores del libro
# ---------------------------------------------------------------------------
def contar_error(hoja, fila_inicio, fila_fin, col_inicio, col_fin):
    return sum(1 for fila in hoja.iter_rows(min_row=fila_inicio, max_row=fila_fin,
                                            min_col=col_inicio, max_col=col_fin, values_only=True)
               for valor in fila if es_texto_error(valor))


def comparar(libro, recalculo):
    resultado, clase_resultado, lista_escenario, lista_bitacora, control = recalculo
    hoja = libro[HOJA_INDICADOR]
    lista_comparacion = []

    def agregar(grupo, referencia, sku, calculado, valor_libro):
        lista_comparacion.append({
            "grupo": grupo, "celda": referencia, "sku": sku,
            "calculado": calculado, "libro": valor_libro,
            "coincide": valores_iguales(calculado, valor_libro),
        })

    def celda(fila, columna):
        c = hoja.cell(fila, columna)
        return c.coordinate, c.value

    for indice, (sku, r) in enumerate(resultado.items()):
        con_base = r["demanda_ventana"] > 0

        fila = FILA_REGLA1 + indice
        for columna, clave in ((2, "demanda_ventana"), (3, "d")):
            agregar("Demanda diaria d", celda(fila, columna)[0], sku, r[clave], celda(fila, columna)[1])
        if con_base:
            agregar("Stock de seguridad SS", celda(fila, 5)[0], sku, r["ss"], celda(fila, 5)[1])
            agregar("Punto de pedido ROP", celda(fila, 6)[0], sku, r["rop"], celda(fila, 6)[1])
            agregar("Cantidad orientativa Q_f", celda(fila, 17)[0], sku, r["q_f"], celda(fila, 17)[1])
        for columna, clave in ((7, "fisica_lote"), (8, "utilizable")):
            agregar("Existencias físicas y utilizables", celda(fila, columna)[0], sku, r[clave],
                    celda(fila, columna)[1])
        for columna, clave in ((9, "fisica_mov"), (10, "conciliacion")):
            agregar("Conciliación Hoja 1 – Hoja 2", celda(fila, columna)[0], sku, r[clave],
                    celda(fila, columna)[1])
        agregar("Posición de inventario PI", celda(fila, 13)[0], sku, r["pi"], celda(fila, 13)[1])
        for columna, clave in ((14, "cobertura"), (15, "alerta_reposicion")):
            agregar("Cobertura y alerta de reposición", celda(fila, columna)[0], sku, r[clave],
                    celda(fila, columna)[1])

        fila = FILA_REGLA2 + indice
        for columna, clave in ((8, "alerta_fefo"), (11, "alerta_devolucion")):
            agregar("Semáforo FEFO y devolución", celda(fila, columna)[0], sku, r[clave],
                    celda(fila, columna)[1])

        fila = FILA_REGLA3 + indice
        agregar("Sobrestock", celda(fila, 13)[0], sku, r["alerta_sobrestock"], celda(fila, 13)[1])

        fila = FILA_REGLA4 + indice
        for columna, clave in ((2, "episodio"), (3, "dias_sin_existencia"), (6, "no_atendida"),
                               (8, "servicio"), (9, "alerta_quiebre")):
            agregar("Quiebres y servicio", celda(fila, columna)[0], sku, r[clave],
                    celda(fila, columna)[1])

        fila = FILA_FINANCIERO + indice
        agregar("Margen, DOH y rotación", celda(fila, 5)[0], sku, r["margen"], celda(fila, 5)[1])
        agregar("Verificación de precios (Regla 5)", celda(fila, 13)[0], sku, r["regla5"],
                celda(fila, 13)[1])

    # Por clase ABC: si el DOH es calculable se comparan DOH, evaluación y rotación.
    # Si la clase tiene costos incompletos, los tres valores son «No disponible» por la
    # misma causa, por lo que se compara una sola vez (el DOH) para no contar tres veces
    # la misma condición.
    for indice, (clase, cr) in enumerate(clase_resultado.items()):
        fila = FILA_CLASE[0] + indice
        if es_numero(cr["doh"]):
            lista_columna = ((6, "doh"), (8, "evaluacion"), (9, "rotacion"))
        else:
            lista_columna = ((6, "doh"),)
        for columna, clave in lista_columna:
            agregar("Margen, DOH y rotación", celda(fila, columna)[0], "Clase " + str(clase),
                    cr[clave], celda(fila, columna)[1])

    for indice, bit in enumerate(lista_bitacora):
        c = libro[HOJA_DECISION].cell(FILA_BITACORA[0] + indice, 6)
        agregar("Bitácora, escenarios y controles", "Hoja 4!" + c.coordinate, bit["sku"],
                bit["alerta"], c.value)

    for indice, esc in enumerate(lista_escenario):
        fila = FILA_ESCENARIO[0] + indice
        agregar("Bitácora, escenarios y controles", celda(fila, 7)[0], esc["sku"], esc["obtenido"],
                celda(fila, 7)[1])

    # Controles: los de errores se cuentan directamente sobre los valores del libro.
    hoja_producto, hoja_movimiento = libro[HOJA_PRODUCTO], libro[HOJA_MOVIMIENTO]
    control_error = OrderedDict([
        ("Celdas con error en Hoja 1", contar_error(hoja_producto, 6, 54, 1, 16)),
        ("Celdas con error en Hoja 2", contar_error(hoja_movimiento, 6, 204, 1, 19)),
        ("Celdas con error en Hoja 3 (bloques 1–7)", contar_error(hoja, 20, 176, 1, 17)),
        ("Celdas con error en Hoja 4", contar_error(libro[HOJA_DECISION], 6, 40, 1, 14)),
    ])
    todo_control = OrderedDict(control)
    todo_control.update(control_error)
    for fila in range(FILA_CONTROL[0], FILA_CONTROL[1] + 1):
        nombre = hoja.cell(fila, 1).value
        if nombre in todo_control:
            agregar("Bitácora, escenarios y controles", celda(fila, 2)[0], "—",
                    todo_control[nombre], celda(fila, 2)[1])
        else:
            raise ErrorLibro("Control no reconocido en la fila {} del bloque 8: {}".format(fila, nombre))

    return lista_comparacion



# ---------------------------------------------------------------------------
# Resultado de la verificación
# ---------------------------------------------------------------------------
ORDEN_GRUPO = [
    "Demanda diaria d", "Stock de seguridad SS", "Punto de pedido ROP",
    "Existencias físicas y utilizables", "Conciliación Hoja 1 – Hoja 2",
    "Posición de inventario PI", "Cobertura y alerta de reposición", "Cantidad orientativa Q_f",
    "Semáforo FEFO y devolución", "Sobrestock", "Quiebres y servicio",
    "Margen, DOH y rotación", "Verificación de precios (Regla 5)",
    "Bitácora, escenarios y controles",
]


@dataclass
class ResumenGrupo:
    grupo: str
    total: int
    coincidente: int

    @property
    def discrepancia(self):
        return self.total - self.coincidente


@dataclass
class ResultadoVerificacion:
    nombre_archivo: str
    fecha_ejecucion: datetime
    lista_comparacion: list
    lista_resumen: list = field(default_factory=list)

    @property
    def total(self):
        return len(self.lista_comparacion)

    @property
    def coincidente(self):
        return sum(1 for c in self.lista_comparacion if c["coincide"])

    @property
    def discrepancia(self):
        return self.total - self.coincidente

    @property
    def lista_discrepancia(self):
        return [c for c in self.lista_comparacion if not c["coincide"]]

    @property
    def superado(self):
        return self.total > 0 and self.discrepancia == 0


def validar_estructura(libro):
    """Comprueba que el libro tenga las cuatro hojas y valores calculados."""
    hoja_faltante = [nombre for nombre in (HOJA_PRODUCTO, HOJA_MOVIMIENTO, HOJA_INDICADOR, HOJA_DECISION)
                     if nombre not in libro.sheetnames]
    if hoja_faltante:
        raise ErrorLibro("El archivo no corresponde al libro de la prueba de concepto. "
                         "Faltan las hojas: " + ", ".join(hoja_faltante) + ".")
    if libro[HOJA_INDICADOR].cell(FILA_REGLA1, 3).value is None:
        raise ErrorLibro("El archivo no contiene valores calculados. Ábralo en Excel o "
                         "LibreOffice, deje que se recalcule y guárdelo antes de verificarlo.")


def verificar_libro(ruta_archivo, nombre_archivo=None):
    """Ejecuta la verificación completa y devuelve un ResultadoVerificacion."""
    try:
        libro = openpyxl.load_workbook(ruta_archivo, data_only=True)
    except (OSError, KeyError, ValueError, zipfile.BadZipFile, InvalidFileException) as error:
        raise ErrorLibro("No se pudo abrir el archivo como libro de Excel (.xlsx): {}".format(error)) from error

    validar_estructura(libro)
    try:
        entrada = leer_entrada(libro)
        recalculo = recalcular(entrada)
        lista_comparacion = comparar(libro, recalculo)
    except (KeyError, TypeError, AttributeError) as error:
        raise ErrorLibro("El libro no tiene la estructura esperada (celda o dato faltante): "
                         "{}".format(error)) from error

    lista_resumen = []
    for grupo in ORDEN_GRUPO:
        lista_grupo = [c for c in lista_comparacion if c["grupo"] == grupo]
        lista_resumen.append(ResumenGrupo(grupo, len(lista_grupo),
                                          sum(1 for c in lista_grupo if c["coincide"])))

    nombre = nombre_archivo or str(ruta_archivo).replace("\\", "/").split("/")[-1]
    return ResultadoVerificacion(nombre, datetime.now(), lista_comparacion, lista_resumen)
