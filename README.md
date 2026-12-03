# Verificador de la prueba de concepto del modelo D→R→A

Herramienta sencilla de verificación técnica, desarrollada como material complementario del
Trabajo Final de Investigación Aplicada (TFIA) de la **Maestría Profesional en Tecnologías de
Información y Comunicación para la Gestión Organizacional** de la **Universidad de Costa Rica**.

**Trabajo:** *Propuesta de un modelo basado en inteligencia de datos para la optimización de la
gestión operativa en farmacias PYME costarricenses en un entorno regulatorio de precios controlados.*
**Autora:** Yuvania Castillo Potosme
**Relación con el documento:** sección 4.14 (*Prueba de concepto técnica del modelo con datos
sintéticos*) y Apéndice M (*Protocolo de la prueba de concepto técnica*).

---

## 1. Propósito

El TFIA propone el modelo **D→R→A (Dato → Regla → Acción)**, que integra indicadores, reglas de
decisión y responsables para apoyar la gestión de inventario, reposición, vencimientos y
cumplimiento normativo en farmacias PYME. Para comprobar que el diseño puede ejecutarse, se
construyó un libro de cálculo de cuatro hojas (`PRUEBA_CONCEPTO_MODELO_DRA_20_PRODUCTOS.xlsx`)
con 20 productos ficticios, 26 lotes y 199 movimientos sintéticos.

Este repositorio contiene el programa que **verifica de forma independiente** ese libro. El
programa recalcula en Python todos los indicadores y alertas del modelo, a partir únicamente de
los datos de entrada del libro, y compara cada resultado con el valor obtenido por las fórmulas
de la hoja de cálculo. Si ambos procedimientos, desarrollados por separado, producen los mismos
valores, existe evidencia de que las fórmulas del libro implementan correctamente las
definiciones del modelo.

La herramienta se publica para que el director del TFIA, el tribunal examinador y cualquier
persona lectora puedan reproducir la verificación.

## 2. Alcance y limitaciones

- Se trata de una **verificación técnica**: comprueba que las fórmulas hacen lo que el diseño
  define. **No constituye una validación** de la utilidad del modelo en un entorno real, ni
  demuestra efectos sobre pérdidas, quiebres de inventario, rentabilidad o nivel de servicio.
- Todos los datos del libro son **sintéticos** y se crearon con fines académicos. No
  corresponden a la organización estudiada ni a pacientes, personal o proveedores reales, y no
  contienen información que permita identificar a la organización.
- La Regla 5 (verificación de precios) se comprueba solo en su rama condicional, porque el libro
  no incluye topes oficiales cargados.
- El programa está diseñado específicamente para la estructura del libro de la prueba de
  concepto; no es un sistema de gestión de inventarios.

## 3. Funcionamiento

1. **Lectura de entradas.** Se leen solo las celdas de entrada del libro: maestro de productos,
   lotes, movimientos, parámetros generales y por SKU, resultados esperados de los escenarios y
   registros de la bitácora. No se utiliza ningún resultado de fórmula para el cálculo.
2. **Recálculo independiente.** Se aplican en Python las definiciones de las secciones 4.5 y 4.6
   del TFIA (Tabla M2 del Apéndice M):
   - **Regla 1. Reposición a tiempo:** demanda diaria, stock de seguridad (SS), punto de pedido
     (ROP), posición de inventario (PI), cobertura, alerta de reposición y cantidad orientativa.
   - **Conciliación** entre las existencias por lote y las reconstruidas desde los movimientos.
   - **Regla 2. Control FEFO y devolución comercial:** semáforo por días al vencimiento y alerta
     por fecha límite de devolución.
   - **Regla 3. Prevención del sobrestock:** cobertura en cuatro cierres semanales.
   - **Regla 4. Prevención de quiebres:** episodios, días sin existencias, demanda no atendida y
     nivel de servicio.
   - **Indicadores financieros:** margen por producto; DOH y rotación por clase ABC.
   - **Regla 5. Verificación de precios** (condicional).
   - **Escenarios, bitácora y controles técnicos** del libro.
3. **Comparación.** Cada valor recalculado se compara con el del libro (tolerancia numérica de
   una millonésima; los textos deben ser idénticos).
4. **Resultados.** Se generan dos archivos:
   - `salida_verificacion.txt`: resumen por indicador, total y lista de discrepancias.
   - `detalle_comparaciones.csv`: una fila por comparación, con la celda del libro, el valor
     recalculado, el valor del libro y el resultado.

## 4. Resultados con el libro de la prueba de concepto

| Indicador o regla | Comparaciones |
|---|---:|
| Demanda diaria d | 40 |
| Stock de seguridad SS | 19 |
| Punto de pedido ROP | 19 |
| Existencias físicas y utilizables | 40 |
| Conciliación Hoja 1 – Hoja 2 | 40 |
| Posición de inventario PI | 20 |
| Cobertura y alerta de reposición | 40 |
| Cantidad orientativa Q_f | 19 |
| Semáforo FEFO y devolución | 40 |
| Sobrestock | 20 |
| Quiebres y servicio | 100 |
| Margen, DOH y rotación | 27 |
| Verificación de precios (Regla 5) | 20 |
| Bitácora, escenarios y controles | 34 |
| **Total** | **478** |

Las 478 comparaciones coinciden (0 discrepancias). SS, ROP y Q_f se comparan en 19 productos
porque uno de ellos (SKU-003) no tiene base de consumo por diseño del escenario. En el grupo
«Margen, DOH y rotación» se comparan el margen de los 20 productos y, por clase ABC, el DOH, su
evaluación frente al umbral y la rotación; en la clase C, cuyos costos están incompletos por diseño
del escenario (SKU-011), los tres valores son «No disponible» por la misma causa y se comparan una
sola vez.

Para comprobar que la verificación no coincide por defecto, se alteraron entradas en copias del
libro sin recalcularlo (pruebas de sensibilidad P1 y P2 del Apéndice M). En ambos casos el
programa detectó las discrepancias y obtuvo los valores esperados (ROP = 66 en P1 y diferencia
de conciliación de −5 unidades en P2).

## 5. Requisitos e instalación

- Python 3.9 o superior, con Tkinter (incluido en el instalador oficial de Python para Windows y
  macOS; en Linux: `sudo apt install python3-tk`).
- Biblioteca `openpyxl`.

```bash
git clone https://github.com/Yuvania/verificador-prueba-concepto-dra.git
cd verificador-prueba-concepto-dra
pip install -r requirements.txt
```

## 6. Uso

### 6.1 Aplicación de escritorio

```bash
python main.py
```

1. Seleccionar **«Seleccionar Excel…»** y elegir el archivo `.xlsx`.
2. Presionar **«Verificar»**.
3. Revisar el resumen por indicador y la pestaña **«Detalle de comparaciones»**; las
   discrepancias, si existen, se muestran en rojo.
4. Presionar **«Guardar resultados (TXT y CSV)…»** y elegir la carpeta de destino.

### 6.2 Línea de comandos

```bash
python verificar_consola.py ejemplo/PRUEBA_CONCEPTO_MODELO_DRA_20_PRODUCTOS.xlsx --salida resultados
```

El programa devuelve el código 0 si todas las comparaciones coinciden y 1 si existen
discrepancias o el archivo no es válido.

> **Nota.** El libro debe estar guardado después de recalcularse en Excel o LibreOffice Calc,
> porque la verificación compara contra los valores calculados por las fórmulas.

## 7. Estructura del proyecto

El código sigue el patrón **Modelo–Vista–Controlador (MVC)**:

```
main.py                         Punto de entrada de la aplicación de escritorio
verificar_consola.py            Versión de línea de comandos
modelo/
  verificacion.py               Lectura de entradas, recálculo independiente y comparación
  reporte.py                    Generación de los archivos TXT y CSV
vista/
  ventana_principal.py          Interfaz gráfica (Tkinter)
controlador/
  verificacion_controlador.py   Coordinación entre la vista y el modelo
tests/
  test_verificacion.py          Pruebas automáticas (pytest)
ejemplo/
  PRUEBA_CONCEPTO_MODELO_DRA_20_PRODUCTOS.xlsx   Libro de la prueba de concepto (datos sintéticos)
```

## 8. Pruebas automáticas

```bash
pip install pytest
python -m pytest
```

Las pruebas comprueban que el libro de ejemplo produce 478 coincidencias, que el programa
detecta entradas alteradas sin recalcular (pruebas P1 y P2), que rechaza archivos que no
corresponden al libro y que genera correctamente los archivos TXT y CSV.

## 9. Referencia

Castillo Potosme, Y. (2026). *Propuesta de un modelo basado en inteligencia de datos para la
optimización de la gestión operativa en farmacias PYME costarricenses en un entorno regulatorio
de precios controlados* [Trabajo final de investigación aplicada, Maestría Profesional en
Tecnologías de Información y Comunicación para la Gestión Organizacional]. Universidad de Costa Rica.
