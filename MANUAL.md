# Manual Operativo — ETL-PROGRAMAS-SNIES

Guía operativa para usuarios finales y administradores de la herramienta de normalización, validación y tipificación del reporte de programas académicos del SNIES.

Para una presentación general, requisitos e instalación, consulte [README.md](README.md).

---

## Contenido

1. [Introducción](#1-introducción)
2. [Descripción general del sistema](#2-descripción-general-del-sistema)
3. [Preparación del entorno](#3-preparación-del-entorno)
4. [Interfaz de línea de comandos](#4-interfaz-de-línea-de-comandos)
5. [Módulos funcionales](#5-módulos-funcionales)
6. [Flujos de uso](#6-flujos-de-uso)
7. [Productos generados](#7-productos-generados)
8. [Referencia de mensajes](#8-referencia-de-mensajes)
9. [Contrato de esquema y tipos](#9-contrato-de-esquema-y-tipos)
10. [Consideraciones funcionales y limitaciones](#10-consideraciones-funcionales-y-limitaciones)
11. [Buenas prácticas](#11-buenas-prácticas)
12. [Glosario](#12-glosario)

---

## 1. Introducción

### 1.1 Alcance

El presente manual describe la operación de ETL-PROGRAMAS-SNIES: su preparación, ejecución, interpretación de resultados y atención de incidencias. Documenta el comportamiento vigente de la herramienta, de modo que su operación no requiera consultar el código fuente.

### 1.2 Destinatarios

| Perfil | Uso principal del manual |
|---|---|
| Usuario final | Ejecutar la herramienta, interpretar los resultados y revisar las filas excluidas (secciones 4, 6, 7 y 8). |
| Administrador | Instalar, programar y mantener la herramienta; gestionar cambios del reporte (secciones 3, 6, 9, 10 y 11). |

### 1.3 Terminología

El manual emplea de forma consistente los siguientes términos (definiciones ampliadas en la sección 12):

| Término | Significado |
|---|---|
| **Fuente** | Archivo `Fuentes/Programas.xlsx`, entrada de la herramienta. |
| **Salida** | Archivo `Salidas/Programas.xlsx`, resultado normalizado y tipificado. |
| **Archivo de revisión** | Archivo `Revision/Revision Programas.xlsx`, con las filas excluidas. |
| **Código SNIES** | Valor de la columna `CODIGO_SNIES_DEL_PROGRAMA`, clave de cada programa. |
| **Alerta** | Anomalía de validación que no interrumpe el procesamiento; se contabiliza y se recapitula al final. |
| **Error** | Condición que impide procesar o actualizar los archivos; produce el código de salida 1. |
| **Advertencia** | Mensaje de nivel `WARNING` sobre una condición operativa que no se contabiliza como alerta. |

---

## 2. Descripción general del sistema

### 2.1 Entradas y salidas

```
 ENTRADA                       PROCESAMIENTO                    SALIDAS
 Fuentes/Programas.xlsx  ───►  Scripts/etl_programas.py  ───►   Salidas/Programas.xlsx
                                                          ───►   Revision/Revision Programas.xlsx
                                                          ───►   Logs/etl_AAAA-MM-DD_HH-MM-SS.log
```

### 2.2 Flujo funcional

El procesamiento se ejecuta de forma secuencial. La falla en una etapa de carácter bloqueante (error) detiene el procesamiento del archivo sin modificar ninguna salida vigente.

| N.º | Etapa | Resultado |
|---|---|---|
| 1 | Localización de la fuente | Archivo `.xlsx` identificado en `Fuentes/`. |
| 2 | Lectura y selección de hoja | Datos crudos de la hoja de programas. |
| 3 | Depuración de filas | Sin pies de página ni filas intermedias vacías. |
| 4 | Normalización y validación de encabezados | Encabezados normalizados y contrastados con el esquema. |
| 5 | Control de la clave | Filas válidas y filas excluidas. |
| 6 | Tipificación y validación de rangos | Columnas con tipo de dato correcto y alertas de rango. |
| 7 | Normalización de valores de texto | Texto uniforme. |
| 8 | Control de reducción de filas | Confirmación de que la fuente no está truncada. |
| 9 | Exportación atómica y verificación | Salida y archivo de revisión actualizados y verificados. |

---

## 3. Preparación del entorno

### 3.1 Requisitos

| Elemento | Requisito |
|---|---|
| Python | 3.11 o superior (validado con 3.14.6). |
| Sistema operativo | Windows (validado en Windows 11). |
| Dependencias | `pandas`, `openpyxl`, `python-calamine`, `xlsxwriter` y `rich`, con las versiones fijadas en `requirements.txt`. |
| Permisos | Lectura en `Fuentes/`; lectura y escritura en `Salidas/`, `Revision/` y `Logs/` (o en la carpeta del proyecto, para que se creen). |

### 3.2 Instalación

```powershell
cd <ruta>\ETL-PROGRAMAS-SNIES
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

El entorno virtual es opcional pero recomendado, para aislar las versiones de las dependencias.

### 3.3 Verificación de la instalación

```powershell
python Scripts\etl_programas.py --help
```

Si falta una dependencia, el script lo informa y finaliza con código 1:

```
[ERROR] Falta la librería 'rich'.
Instala las dependencias con: pip install -r "<ruta>\requirements.txt"
```

Si la versión de Python es inferior a 3.11, finaliza con el mensaje `[ERROR] Se requiere Python 3.11+. Versión actual: ...`.

### 3.4 Estructura de carpetas

| Carpeta o archivo | Función | Gestión |
|---|---|---|
| `Scripts/etl_programas.py` | Herramienta. | Manual. |
| `Fuentes/` | Contiene el reporte de entrada. Debe existir antes de ejecutar. | Manual. |
| `Salidas/` | Contiene la salida. | Automática (se crea al exportar). |
| `Revision/` | Contiene el archivo de revisión. | Automática (se crea al exportar). |
| `Logs/` | Contiene el log de cada ejecución. | Automática (se crea al iniciar). |
| `requirements.txt` | Dependencias con versiones fijas. | Manual. |

Las rutas se calculan respecto de la ubicación del script; el proyecto puede trasladarse a otra carpeta sin modificaciones.

---

## 4. Interfaz de línea de comandos

### 4.1 Sintaxis

```powershell
python Scripts\etl_programas.py [--dry-run] [--file NOMBRE] [--strict] [--force] [-v]
```

### 4.2 Opciones

| Opción | Comportamiento |
|---|---|
| `--dry-run` | Ejecuta todas las etapas, incluidas las validaciones y el control de reducción de filas, sin escribir la salida ni el archivo de revisión. El log se genera igualmente. El banner inicial y el resultado final indican el modo. |
| `--file NOMBRE` | Procesa solo el archivo indicado. Acepta el nombre del archivo en `Fuentes/` o el nombre estándar `Programas.xlsx`, sin distinguir mayúsculas. Si no coincide con ninguna fuente disponible, finaliza con error (código 1). |
| `--strict` | Las salidas se escriben igualmente, pero el código de salida es 1 si existe al menos una alerta de validación. |
| `--force` | Permite exportar cuando las filas caen más de un 10 % respecto de la salida vigente. La condición se registra como alerta. |
| `-v`, `--verbose` | Agrega al detalle de consola: lista de encabezados renombrados, columnas excluidas de la normalización de valores con su criterio, vista previa de las filas eliminadas al final, cantidad de celdas de hora releídas y el campo `Detalle columnas` en el resumen. |
| `-h`, `--help` | Muestra la ayuda y finaliza. |

Las opciones son combinables (por ejemplo, `--dry-run --strict -v`).

### 4.3 Códigos de salida

| Código | Condición |
|---|---|
| `0` | Proceso completado sin errores. Las alertas no alteran el código, salvo con `--strict`. |
| `1` | Error de procesamiento, dependencias o versión de Python no satisfechas, carpeta `Fuentes/` o archivo fuente inexistentes, `--file` sin coincidencias, o alertas en modo `--strict`. |
| `2` | Argumentos inválidos. El proceso finaliza antes de iniciar el log. |
| `130` | Cancelación por el usuario (`Ctrl+C`). El temporal de exportación se elimina y la salida vigente permanece intacta. |

### 4.4 Elementos de la consola

La consola presenta los siguientes elementos, en el orden en que aparecen durante una ejecución:

| Elemento | Descripción |
|---|---|
| Banner inicial | Línea con el título `ETL — Programas` (blanco) o `ETL — Programas (DRY-RUN)` (amarillo). |
| Ruta del log | Mensaje informativo con la ruta del log de la ejecución. Si no puede crearse, se emite una advertencia y la ejecución continúa sin log. |
| Separador del archivo | Línea con el nombre del archivo en procesamiento. |
| Líneas de registro | Formato `[HH:MM:SS] NIVEL mensaje`. La hora se muestra cuando cambia respecto de la línea anterior. Niveles: `INFO` (progreso), `WARNING` (alertas y advertencias) y `ERROR` (fallos). Cada línea se separa de la siguiente por una línea en blanco. |
| Indicadores de estado | Mensajes transitorios con indicador animado durante las fases prolongadas: `Abriendo 'Programas.xlsx'...`, `Leyendo 'Programas.xlsx' — hoja '...'...` y `Exportando a '...'...`. Desaparecen al finalizar la fase. |
| Barra de progreso | `Normalizando valores`, con barra, avance `n/N` y la columna en proceso. Es transitoria: desaparece al finalizar la etapa. |
| Tabla de resumen | Campos del archivo procesado (véase 4.5). |
| Recapitulación de alertas | Lista numerada de todas las alertas de validación de la ejecución. Solo se presenta si existen alertas. |
| Banner de resultado | Línea final con el estado de la ejecución (véase 4.6). |

### 4.5 Tabla de resumen

| Campo | Descripción |
|---|---|
| `Nombre fuente` | Solo si el nombre del archivo difiere del estándar. |
| `Filas exportadas` | Filas escritas en la salida. |
| `Filas excluidas` | Solo si existen. Total, con desglose: código SNIES inválido, repetido y repetido con diferencias. |
| `Filas vacías omitidas` | Solo si existen. Filas intermedias totalmente vacías. |
| `Columnas exportadas` | Columnas de la salida. |
| `Detalle columnas` | Solo con `--verbose`. Primeras 10 columnas y cantidad restante. |
| `Headers renombrados` | Encabezados cuyo texto original difiere del normalizado. |
| `Celdas normalizadas` | Celdas de texto modificadas en la normalización de valores. |
| `Tipos validados` | Columnas del contrato de tipos que lo cumplen, sobre el total presente (`X de 13`). |
| `Tipos convertidos` | Columnas convertidas desde texto a su tipo. |
| `Alertas de validación` | Cantidad de alertas del archivo (resaltado si es mayor que cero). |
| `Archivo de salida` | Ruta de la salida. En `--dry-run` indica `(no escrito — dry-run)`. |
| `Tamaño` | Tamaño de la salida. No se presenta en `--dry-run`. |
| `Archivo de revisión` | Ruta del archivo de revisión y, fuera de `--dry-run`, su cantidad de filas. |
| `Tiempo transcurrido` | Duración del procesamiento del archivo. |

### 4.6 Resultado final

| Banner | Color | Condición | Código |
|---|---|---|---|
| `PROCESO COMPLETADO` | Verde | Sin errores ni alertas. | 0 |
| `PROCESO COMPLETADO CON ALERTAS` | Amarillo | Sin errores y con alertas. | 0 |
| `DRY-RUN COMPLETADO — sin archivos escritos` (con `· N alerta(s)` si existen) | Amarillo | Simulación sin errores. | 0 |
| `PROCESO COMPLETADO CON ERRORES` | Rojo | Al menos un fallo en el procesamiento. | 1 |
| `PROCESO FALLIDO — N alerta(s) en modo --strict` | Rojo | Existen alertas con `--strict`. Se indica si los archivos se escribieron. | 1 |

### 4.7 Log de la ejecución

- **Ubicación y nombre:** `Logs/etl_AAAA-MM-DD_HH-MM-SS.log`. Si dos ejecuciones inician en el mismo segundo, la segunda agrega el sufijo `_2`.
- **Formato:** texto UTF-8; cada línea incluye fecha y hora, nivel y mensaje.
- **Contenido:** línea de inicio con los parámetros de la ejecución y las versiones de Python y pandas; los mensajes de proceso; el resumen del archivo; la recapitulación de alertas; el resultado y el código de salida.
- **Retención:** se conservan los 10 logs más recientes. Los anteriores se eliminan al iniciar cada ejecución. Solo se eliminan archivos con el patrón de nombre de la herramienta.
- **Salida redirigida:** si la consola no puede representar un carácter, lo sustituye por `?` únicamente en pantalla; el log conserva el texto íntegro.

---

## 5. Módulos funcionales

### 5.1 Localización de la fuente

La herramienta busca en `Fuentes/` un archivo cuyo nombre sin extensión sea `Programas` (sin distinguir mayúsculas) y cuya extensión sea `.xlsx`. Los demás archivos de la carpeta se ignoran.

| Situación | Comportamiento |
|---|---|
| Archivo encontrado con nombre estándar | Se procesa. |
| Nombre con diferencias de mayúsculas | Se procesa con una advertencia que indica el nombre estándar. |
| Varios archivos coincidentes | Se procesa el primero, con una advertencia que los enumera. |
| Solo existe un archivo con otra extensión | Advertencia: solo se acepta `.xlsx`; el archivo se omite y se produce el error de fuente no encontrada. |
| No existe ningún archivo coincidente | Error y código de salida 1. |
| No existe la carpeta `Fuentes/` | Error y código de salida 1. |

### 5.2 Lectura y selección de hoja

- Si el libro tiene una única hoja, se utiliza esa hoja.
- Si tiene varias, se selecciona la primera cuyos encabezados contengan el texto `INSTITUCI` (sin distinguir mayúsculas); las demás se descartan y se informan.
- Si ninguna lo contiene, se utiliza la hoja con más columnas y se emite una advertencia.

La primera fila de la hoja debe contener los encabezados. Los valores se leen en su forma original, sin que se renombren encabezados duplicados o vacíos, para validarlos con exactitud.

Las celdas con formato de fecha y valor serial menor que 1 (por ejemplo, un valor espurio que Excel muestra como 29/12/1899) se releen con un lector alternativo para conservar su valor exacto.

Una falla de lectura (archivo corrupto, protegido o ilegible) produce el error `No se pudo leer '<archivo>': ...`.

### 5.3 Depuración de filas

| Tipo de fila | Tratamiento |
|---|---|
| **Pie de página.** Filas al final de la hoja vacías o con dos celdas o menos con valor (por ejemplo, `NOTA: ...`). | Se eliminan. La depuración se detiene al encontrar la primera fila con datos. Se informa la cantidad (`Filas no válidas eliminadas del final: N.`). |
| **Filas intermedias totalmente vacías.** Todas sus celdas vacías o con solo espacios. | Se omiten y se informan con su fila de Excel. No se excluyen como código vacío ni se contabilizan como alertas. Se reportan en el campo `Filas vacías omitidas`. |

### 5.4 Normalización y validación de encabezados

**Normalización.** Cada encabezado se transforma en cinco pasos:

1. Cualquier secuencia de espacios en blanco (incluidos espacios no separables, saltos de línea y tabuladores) se reduce a un espacio.
2. Se eliminan los espacios al inicio y al final.
3. Se convierte a mayúsculas.
4. Se eliminan las tildes y diacríticos, conservando la `Ñ`.
5. Los espacios se sustituyen por `_` y se eliminan los caracteres que no sean `A-Z`, `0-9`, `_` o `Ñ`.

Los encabezados vacíos se denominan `SIN_NOMBRE_<letra de columna>` (por ejemplo, `SIN_NOMBRE_D` para un encabezado vacío en la columna D).

**Validación.**

| Condición | Resultado |
|---|---|
| Dos encabezados producen el mismo nombre normalizado | **Error:** `Tras normalizar los headers se generaron columnas duplicadas...`. |
| Faltan columnas del esquema | **Error** que detalla las columnas faltantes. Incluye las columnas no reconocidas con su letra de columna y, cuando es inequívoco, posibles renombres. |
| Columnas no previstas en el esquema | **Alerta.** Las columnas se exportan. |
| Columnas esperadas en distinto orden | **Alerta.** |

Si faltan más de la mitad de las columnas, el mensaje sugiere verificar que se trate de la hoja de programas y que la fila 1 contenga los encabezados. En los demás casos sugiere actualizar el esquema si el reporte oficial cambió (véase 6.6).

### 5.5 Control de la clave (código SNIES)

**Códigos inválidos.** Una fila se excluye si su código SNIES no es un entero positivo válido. Se admiten enteros expresados como número o como texto, con un cero decimal opcional (`102`, `'102'`, `102.0`, `'103.0'`, `'103,0'`) y de hasta 15 dígitos.

| Motivo | Condición | Ejemplo |
|---|---|---|
| Vacío | Celda vacía o solo espacios. | (vacío) |
| Cero | Valor igual a 0. | `0` |
| Negativo | Valor menor que 0. | `-5` |
| Decimal | Número no entero. | `1.5` |
| Texto (no numérico) | Contenido no numérico. | `abc` |
| Formato no válido | Ceros a la izquierda, separador de miles o más de 15 dígitos. | `0123`, `1.000` |

**Códigos repetidos.** De cada código repetido se conserva la **primera aparición** y se excluyen las demás. Las variantes de un mismo código (`102`, `'102'`, `102.0`) se consideran el mismo código. Cada fila excluida se compara con la conservada, tras normalizar texto y tipos (por ejemplo, `Activa ` equivale a `ACTIVA` y `'7'` a `7`):

| Motivo | Condición | Tratamiento |
|---|---|---|
| Repetido idéntico | No difiere de la fila conservada. | Se excluye. |
| Repetido con diferencias | Difiere en una o más columnas. | Se excluye, se indican las columnas que difieren y se emite una alerta adicional, porque la fila excluida podría ser la correcta. |

Si ninguna fila conserva un código válido, el procesamiento termina con error.

### 5.6 Tipificación y validación de rangos

La herramienta convierte a su tipo las 13 columnas del contrato de tipos (sección 9), incluidas las que la fuente entrega como texto.

| Tipo | Valores admitidos |
|---|---|
| Entero | Entero sin ceros a la izquierda y de hasta 15 dígitos (`'1101'`, `103.0`, `'103,0'`). |
| Número | Entero o decimal. En texto, el separador decimal es la coma (`'8,5'`). |
| Fecha | Fecha de Excel o texto en formato `dd/mm/aaaa`. Una fecha a medianoche se almacena como fecha, sin hora; una fecha con hora conserva la hora. |

**Reglas de conversión:**

- La conversión es **total por columna**: si un solo valor no es convertible, la columna completa se conserva como viene en la fuente y se emite una alerta que identifica los valores, con su fila de Excel y código SNIES.
- Las celdas con solo espacios se tratan como vacías.
- `CODIGO_ANTERIOR_ICFES` se conserva como texto de forma deliberada, dado que puede superar los 15 dígitos.

**Rangos plausibles.** Los valores fuera de rango generan una alerta y se conservan sin cambios:

| Columna | Rango plausible |
|---|---|
| `FECHA_DE_RESOLUCION`, `FECHA_EJECUTORIA`, `FECHA_DE_REGISTRO_EN_SNIES` | Desde 01/01/1950 hasta la fecha de ejecución. |
| `VIGENCIA_TRANSITORIA` | Desde 01/01/1950, sin límite superior. |
| `VIGENCIA_AÑOS` | De 0 a 50. |
| `COSTO_MATRICULA_ESTUD_NUEVOS` | Mayor o igual a 0. |

Las fechas anteriores a 1950 corresponden habitualmente a valores numéricos (0, 1, ...) escritos en celdas con formato de fecha. Las fechas anteriores a 1900 se conservan con su valor original; Excel no representa estas fechas y puede mostrarlas como `####`.

### 5.7 Normalización de valores de texto

Se aplica a las celdas de texto de las columnas no excluidas: mayúsculas, eliminación de tildes (conservando la `Ñ`), colapso de espacios en blanco y recorte. Los números, fechas y celdas vacías conservan su tipo original.

Quedan excluidas de esta etapa (14 columnas en el esquema vigente) las de códigos, identificadores, números, costos y fechas:

- Por prefijo: `CODIGO_`, `ID_`, `NUMERO_`, `FECHA_`, `COSTO_`.
- Por nombre exacto: `ID`, `VIGENCIA_AÑOS`, `VIGENCIA_TRANSITORIA`, `REGISTRO_UNICO` y `RESOLUCION_DE_APROBACION`.

Si una columna de texto no excluida es predominantemente numérica (más del 80 % de sus valores), se emite una advertencia para evaluar su exclusión.

### 5.8 Control de reducción de filas

Antes de exportar, se compara el número de filas a exportar con el de la salida vigente (`Salidas/Programas.xlsx`).

| Condición | Resultado |
|---|---|
| No existe salida vigente o no puede leerse | No se aplica el control. |
| La caída es menor o igual al 10 % | Continúa. |
| La caída supera el 10 % | **Error:** el archivo no se actualiza y la salida vigente se conserva. |
| La caída supera el 10 % con `--force` | Se exporta y se emite una alerta con ambos conteos. |

El control se evalúa también en `--dry-run`. Su propósito es impedir que una descarga incompleta del reporte, que conserva el esquema y supera las demás validaciones, reemplace una salida válida.

### 5.9 Exportación y verificación

**Formato de la salida.** Un libro de una única hoja denominada `Sheet1`, sin estilos, filtros ni paneles inmovilizados.

- Las fechas se escriben con formato `DD/MM/AAAA`; las que incluyen hora, con `DD/MM/AAAA HH:MM:SS`.
- Los textos se escriben siempre como texto: un valor que comience por `=` no se interpreta como fórmula, ni uno con forma de dirección web como hipervínculo.

**Escritura atómica.** Cada archivo se exporta en tres pasos:

1. Se escribe en un archivo temporal de la misma carpeta (`Programas.tmp.xlsx` o `Revision Programas.tmp.xlsx`).
2. Se verifica el archivo temporal:
   - Nombre y orden de los encabezados.
   - Cantidad de filas.
   - Valores y orden de la columna `CODIGO_SNIES_DEL_PROGRAMA`.
3. Solo si la verificación es satisfactoria, reemplaza al destino.

Ante cualquier falla, o ante una cancelación con `Ctrl+C`, el temporal se elimina y el destino vigente permanece intacto.

**Archivo bloqueado.** Antes de escribir, la herramienta comprueba que la salida y el archivo de revisión puedan modificarse. Si alguno está abierto en Excel, finaliza con error sin modificar ninguno.

**Secuencia.** La salida y el archivo de revisión se exportan en secuencia. Si falla la exportación del segundo, el primero ya habrá sido reemplazado; el error se informa en consola y log.

### 5.10 Archivo de revisión

Contiene las filas excluidas por código inválido o repetido. Se escribe en cada ejecución, aun cuando no existan filas excluidas, para que siempre corresponda a la última ejecución.

| Columna | Contenido |
|---|---|
| `FILA_EXCEL` | Fila de la fuente en la que se encuentra el registro. |
| `MOTIVO_EXCLUSION` | `Vacío`, `Cero`, `Negativo`, `Decimal`, `Texto (no numérico)`, `Formato no válido (...)`, `Repetido idéntico (se conserva la fila N)` o `Repetido con diferencias (se conserva la fila N)`. |
| `COLUMNAS_CON_DIFERENCIAS` | Solo en repetidos con diferencias: columnas que difieren de la fila conservada. |
| Columnas de la fuente (39) | Valores tal como vienen en la fuente, sin tipificar ni normalizar, con los encabezados normalizados. |

---

## 6. Flujos de uso

### 6.1 Actualización estándar del reporte

1. Descargue el reporte de la consulta pública de programas del SNIES (<https://hecaa.mineducacion.gov.co/consultaspublicas/programas>) y cópielo a `Fuentes/` con el nombre `Programas.xlsx`, reemplazando el anterior.
2. Cierre en Excel `Salidas/Programas.xlsx` y `Revision/Revision Programas.xlsx`.
3. Abra una terminal en la carpeta del proyecto.
4. Ejecute:

   ```powershell
   python Scripts\etl_programas.py
   ```

5. Espere el banner final y verifique:
   - `PROCESO COMPLETADO` o `PROCESO COMPLETADO CON ALERTAS`: la salida está actualizada.
   - `PROCESO COMPLETADO CON ERRORES`: revise el mensaje `FALLO`; la salida vigente no se modificó (véase 6.8).
6. Revise la recapitulación de alertas (véase 6.3).
7. Consulte el archivo de revisión (véase 6.4).
8. Utilice `Salidas/Programas.xlsx`.

### 6.2 Simulación previa

Para anticipar el resultado sin modificar archivos:

```powershell
python Scripts\etl_programas.py --dry-run
```

Ejecuta todas las validaciones, incluido el control de reducción de filas, y muestra el resumen, las alertas y el banner `DRY-RUN COMPLETADO`. Es recomendable ante cada nueva versión del reporte.

### 6.3 Interpretación de alertas

Cada alerta de la recapitulación identifica la columna, la naturaleza de la anomalía y, cuando corresponde, los valores con su fila de Excel y código SNIES. Los mensajes muestran hasta cinco ejemplos; el resto se indica como `(+N más)`.

Ejemplo:

```
Alertas de validación (1)
  1.    FECHA_EJECUTORIA: 1 valor(es) fuera del rango plausible (01/01/1950 a 15/06/2030),
        se conservan sin cambios: 27/06/2035 (fila 12,577, SNIES 1451).
```

| Tipo de alerta | Interpretación | Acción recomendada |
|---|---|---|
| Valor fuera del rango plausible | El dato de la fuente es atípico. No se modifica. | Verificar el registro en el SNIES y corregir en origen si procede. |
| Valor no convertible | La columna se conserva como en la fuente. | Identificar el valor indicado y corregirlo en origen. |
| Columnas fuera del esquema | El reporte incorporó columnas nuevas. | Evaluar su incorporación al esquema (véase 6.6). |
| Orden de columnas distinto | El reporte cambió el orden de las columnas. | Verificar que no existan otros cambios en el reporte. |
| Códigos excluidos o repetidos | Hay filas en el archivo de revisión. | Consultar el archivo (véase 6.4). |
| Reducción de filas con `--force` | Se exportó una fuente con menos filas. | Confirmar que la reducción es legítima. |

Las alertas por valores atípicos persisten en cada ejecución mientras el dato no se corrija en el reporte de origen.

### 6.4 Revisión de filas excluidas

1. Abra `Revision/Revision Programas.xlsx`. Si no contiene filas, no existen exclusiones.
2. Para cada fila, ubique el registro en la fuente mediante `FILA_EXCEL`.
3. Actúe según `MOTIVO_EXCLUSION`:

| Motivo | Acción |
|---|---|
| Vacío, Cero, Negativo, Decimal, Texto, Formato no válido | Corrija el código en el reporte de origen y vuelva a ejecutar. Hasta entonces, el programa no figura en la salida. |
| Repetido idéntico | Sin acción: la fila conservada contiene la misma información. |
| Repetido con diferencias | Compare las columnas indicadas en `COLUMNAS_CON_DIFERENCIAS` con la fila conservada (`se conserva la fila N`). Si la fila excluida es la correcta, corrija la fuente de modo que sea la primera aparición y vuelva a ejecutar. |

### 6.5 Reducción legítima del número de filas

Cuando el reporte reduce su número de filas más de un 10 % por una causa legítima (por ejemplo, depuración del catálogo):

1. Confirme que la descarga está completa y que la reducción es esperada.
2. Ejecute:

   ```powershell
   python Scripts\etl_programas.py --force
   ```

3. Verifique que la alerta con los conteos aparezca en la recapitulación.

### 6.6 Cambio de esquema del reporte

Si el reporte oficial modifica sus columnas:

1. Ejecute con `--dry-run` y revise el mensaje de esquema.
2. Si faltan columnas, el mensaje enumera las faltantes, las no reconocidas (con su letra de columna) y, cuando es inequívoco, el posible renombre.
3. Si el cambio es legítimo, actualice `EXPECTED_COLUMNS` en `Scripts/etl_programas.py` y, si el cambio afecta una columna numérica, de fecha o de código, la configuración de tipos del script.
4. Repita la simulación y valide los resultados antes de la ejecución definitiva.

### 6.7 Ejecución programada

1. Configure en el Programador de tareas de Windows una acción que ejecute el intérprete de Python con el script como argumento:

   | Campo | Valor |
   |---|---|
   | Programa | Ruta completa de `python.exe` (o del intérprete del entorno virtual) |
   | Argumentos | `"<ruta>\ETL-PROGRAMAS-SNIES\Scripts\etl_programas.py"` |

2. **No utilice `--strict`.** Las alertas por valores atípicos de la fuente hacen que termine siempre con código 1.
3. Evalúe el resultado mediante el código de salida: `0` es satisfactorio; `1` indica error que requiere atención.
4. Programe la tarea de modo que no se solape con otra ejecución.
5. Consulte el log más reciente de `Logs/` ante cualquier anomalía.

### 6.8 Atención de fallos

| Resultado | Procedimiento |
|---|---|
| `PROCESO COMPLETADO CON ERRORES` | Lea el mensaje `FALLO` de la consola o del log. La salida vigente no se modificó. Aplique la acción de la sección 8.2. |
| Cierre abrupto del proceso | Repita la ejecución. Un archivo temporal residual (`*.tmp.xlsx` en `Salidas/` o `Revision/`) se sobrescribe en la ejecución siguiente y puede eliminarse manualmente. |
| Fallo en la exportación del archivo de revisión tras exportar la salida | La salida ya fue actualizada. Resuelva la causa (por ejemplo, cierre el archivo en Excel) y repita la ejecución para regenerar el archivo de revisión. |

---

## 7. Productos generados

| Producto | Descripción |
|---|---|
| `Salidas/Programas.xlsx` | Hoja `Sheet1` con las 39 columnas normalizadas y tipificadas, más las columnas adicionales del reporte, si existen. Se reemplaza en cada ejecución satisfactoria. |
| `Revision/Revision Programas.xlsx` | Hoja `Sheet1` con las filas excluidas (véase 5.10). Contiene 3 columnas de control más las columnas de la fuente. Se reemplaza en cada ejecución satisfactoria. |
| `Logs/etl_AAAA-MM-DD_HH-MM-SS.log` | Registro de la ejecución (véase 4.7). |

Los productos de una ejecución con error de procesamiento no se actualizan. En `--dry-run` no se escribe la salida ni el archivo de revisión.

---

## 8. Referencia de mensajes

### 8.1 Alertas de validación

Se contabilizan, se recapitulan al final y determinan el resultado con `--strict`.

| Mensaje (inicio) | Significado |
|---|---|
| `N columna(s) fuera del esquema esperado (se exportan igualmente)` | El reporte contiene columnas no previstas. |
| `Las columnas esperadas no siguen el orden de EXPECTED_COLUMNS.` | Las columnas del esquema se encuentran en distinto orden. |
| `CODIGO_SNIES_DEL_PROGRAMA: N fila(s) excluida(s) por código <motivo>` | Filas excluidas por código inválido. |
| `CODIGO_SNIES_DEL_PROGRAMA: N código(s) repetido(s), M fila(s) excluida(s)` | Filas excluidas por código repetido, con el desglose entre idénticas y con diferencias. |
| `CODIGO_SNIES_DEL_PROGRAMA: N fila(s) repetida(s) excluida(s) con valores distintos a la conservada` | Repetidos con diferencias; requieren verificación. |
| `<COLUMNA> se conserva como viene en la fuente: N valor(es) no convertible(s) a <tipo>` | Una columna del contrato de tipos no pudo convertirse. |
| `<COLUMNA>: N valor(es) fuera del rango plausible (<límites>), se conservan sin cambios` | Valores atípicos. |
| `La fuente tiene N fila(s) frente a M de la salida anterior ...; se exporta igualmente por --force.` | Reducción de filas autorizada con `--force`. |

### 8.2 Errores

Detienen el procesamiento del archivo; la salida vigente no se modifica. Código de salida 1.

| Mensaje (inicio) | Causa | Acción |
|---|---|---|
| `No se encontró la carpeta de fuentes` | No existe `Fuentes/`. | Crear la carpeta y copiar el reporte. |
| `No se encontró el archivo fuente en ...` | No existe `Programas.xlsx` en `Fuentes/`. | Copiar el reporte con el nombre y la extensión correctos. |
| `El archivo '<nombre>' no se encontró entre las fuentes disponibles.` | `--file` no coincide con ninguna fuente. | Corregir el nombre o ejecutar sin `--file`. |
| `No se pudo leer '<archivo>': ...` | Archivo corrupto, protegido o ilegible. | Descargar nuevamente el reporte y verificar que abra en Excel. |
| `La hoja '<hoja>' de '<archivo>' está vacía.` | La hoja seleccionada no contiene datos. | Verificar el contenido del reporte. |
| `El archivo '<archivo>' no tiene columnas reconocibles.` / `no contiene filas de datos.` | Reporte vacío o sin estructura. | Verificar el contenido del reporte. |
| `Tras normalizar los headers se generaron columnas duplicadas` | Dos encabezados producen el mismo nombre normalizado. | Corregir los encabezados en el reporte. |
| `'<archivo>' (hoja '<hoja>') no cumple el esquema esperado: faltan N de 39 columna(s)` | Faltan columnas del esquema. | Véase 6.6. |
| `ninguna fila tiene un CODIGO_SNIES_DEL_PROGRAMA válido (entero positivo)` | Ningún registro tiene código válido. | Verificar que la hoja y la columna sean las correctas. |
| `La fuente tiene N fila(s) frente a M de la salida anterior ... Posible fuente truncada` | Caída de filas superior al 10 %. | Véase 6.5. |
| `No se pudo escribir '<archivo>'. Si el archivo está abierto en Excel, ciérrelo y vuelva a ejecutar.` | El destino está en uso. | Cerrar el archivo y repetir. |
| `Error al exportar '<archivo>': ...` | Falla durante la escritura. | Verificar permisos y espacio en disco. |
| `No se pudo crear la carpeta de salida '<carpeta>'` | Sin permisos para crear la carpeta. | Verificar permisos. |
| `Verificación fallida ...` | La salida generada no coincide con los datos procesados. | Repetir la ejecución; si persiste, conservar el log y escalar el caso. |
| `FALLO INESPERADO — ...` | Error no previsto; se registra el detalle técnico. | Conservar el log y escalar el caso. |

### 8.3 Advertencias

Mensajes de nivel `WARNING` que no se contabilizan como alertas de validación.

| Mensaje (inicio) | Significado |
|---|---|
| `Archivo encontrado como '<nombre>'. El nombre estándar sugerido es 'Programas.xlsx'.` | El nombre difiere del estándar; se procesa igualmente. |
| `Se encontraron múltiples archivos que coinciden con ...` | Se procesa el primero. |
| `Se encontró un archivo '<nombre>' pero con extensión incorrecta` | Solo se acepta `.xlsx`. |
| `No se identificó la hoja por headers. Se usará '<hoja>' (mayor número de columnas).` | La hoja de programas no se identificó por sus encabezados. |
| `Columna(s) predominantemente numérica(s) no excluidas de la normalización` | Una columna de texto contiene mayoritariamente números; evaluar su exclusión. |
| `No se pudo crear el archivo de log en ...` | La ejecución continúa sin log. |

### 8.4 Mensajes informativos

| Mensaje (inicio) | Significado |
|---|---|
| `Hoja seleccionada: '<hoja>'. Hojas descartadas: [...]` | Hoja de programas identificada. |
| `N fila(s) × M columna(s) leídas de la hoja '<hoja>'.` | Datos leídos, sin contar el encabezado. |
| `Filas no válidas eliminadas del final: N.` | Pies de página depurados. |
| `Filas vacías intermedias omitidas: N (filas ...)` | Filas en blanco omitidas, con su fila de Excel. |
| `Headers renombrados: N.` | Encabezados modificados por la normalización. |
| `<COLUMNA>: N celda(s) con solo espacios tratadas como vacías.` | Celdas en blanco de una columna tipificada. |
| `Tipos validados: X de Y columna(s). Convertidas desde texto: ...` | Resultado de la tipificación. |
| `Columnas excluidas de normalización de valores: N.` | Columnas de código, número o fecha no normalizadas. |
| `Valores normalizados: N celda(s) modificada(s) en X de Y columna(s).` | Resultado de la normalización de valores. |
| `Reemplazando '<archivo>'...` / `Creando '<archivo>'...` | Inicio de la exportación. |
| `Verificación OK — N columna(s) y M fila(s) confirmadas en '<archivo>'.` | Verificación satisfactoria. |
| `Escrito: <ruta>` | Archivo actualizado. |
| `Dry-run: '<salida>' y '<revisión>' no se escribirán.` | Modo simulación. |

---

## 9. Contrato de esquema y tipos

El reporte debe contener las siguientes 39 columnas, cuyos encabezados se normalizan según 5.4. Las columnas se esperan en este orden.

**Tipo** indica el tipo de dato de la salida. **Valores de texto** indica si se aplica la normalización de valores (5.7).

| N.º | Columna | Tipo | Valores de texto | Rango plausible |
|---|---|---|---|---|
| 1 | `CODIGO_INSTITUCION_PADRE` | Entero | No normaliza | — |
| 2 | `CODIGO_INSTITUCION` | Entero | No normaliza | — |
| 3 | `NOMBRE_INSTITUCION` | Texto | Normaliza | — |
| 4 | `ESTADO_INSTITUCION` | Texto | Normaliza | — |
| 5 | `CARACTER_ACADEMICO` | Texto | Normaliza | — |
| 6 | `SECTOR` | Texto | Normaliza | — |
| 7 | `REGISTRO_UNICO` | Entero | No normaliza | — |
| 8 | `CODIGO_SNIES_DEL_PROGRAMA` (clave) | Entero | No normaliza | Entero positivo, único |
| 9 | `CODIGO_ANTERIOR_ICFES` | Texto | No normaliza | — |
| 10 | `NOMBRE_DEL_PROGRAMA` | Texto | Normaliza | — |
| 11 | `TITULO_OTORGADO` | Texto | Normaliza | — |
| 12 | `ESTADO_PROGRAMA` | Texto | Normaliza | — |
| 13 | `JUSTIFICACION` | Texto | Normaliza | — |
| 14 | `JUSTIFICACION_DETALLADA` | Texto | Normaliza | — |
| 15 | `RECONOCIMIENTO_DEL_MINISTERIO` | Texto | Normaliza | — |
| 16 | `RESOLUCION_DE_APROBACION` | Entero | No normaliza | — |
| 17 | `FECHA_DE_RESOLUCION` | Fecha | No normaliza | 01/01/1950 a fecha de ejecución |
| 18 | `FECHA_EJECUTORIA` | Fecha | No normaliza | 01/01/1950 a fecha de ejecución |
| 19 | `VIGENCIA_AÑOS` | Número | No normaliza | 0 a 50 |
| 20 | `FECHA_DE_REGISTRO_EN_SNIES` | Fecha | No normaliza | 01/01/1950 a fecha de ejecución |
| 21 | `CINE_F_2013_AC_CAMPO_AMPLIO` | Texto | Normaliza | — |
| 22 | `CINE_F_2013_AC_CAMPO_ESPECIFIC` | Texto | Normaliza | — |
| 23 | `CINE_F_2013_AC_CAMPO_DETALLADO` | Texto | Normaliza | — |
| 24 | `AREA_DE_CONOCIMIENTO` | Texto | Normaliza | — |
| 25 | `NUCLEO_BASICO_DEL_CONOCIMIENTO` | Texto | Normaliza | — |
| 26 | `NIVEL_ACADEMICO` | Texto | Normaliza | — |
| 27 | `NIVEL_DE_FORMACION` | Texto | Normaliza | — |
| 28 | `MODALIDAD` | Texto | Normaliza | — |
| 29 | `NUMERO_CREDITOS` | Entero | No normaliza | — |
| 30 | `NUMERO_PERIODOS_DE_DURACION` | Entero | No normaliza | — |
| 31 | `PERIODICIDAD` | Texto | Normaliza | — |
| 32 | `SE_OFRECE_POR_CICLOS_PROPEDEUT` | Texto | Normaliza | — |
| 33 | `PERIODICIDAD_ADMISIONES` | Texto | Normaliza | — |
| 34 | `PROGRAMA_EN_CONVENIO` | Texto | Normaliza | — |
| 35 | `DEPARTAMENTO_OFERTA_PROGRAMA` | Texto | Normaliza | — |
| 36 | `MUNICIPIO_OFERTA_PROGRAMA` | Texto | Normaliza | — |
| 37 | `COSTO_MATRICULA_ESTUD_NUEVOS` | Número | No normaliza | Mayor o igual a 0 |
| 38 | `VIGENCIA_TRANSITORIA` | Fecha | No normaliza | Desde 01/01/1950 |
| 39 | `OBSERVACION_DECRETO_117423` | Texto | Normaliza | — |

---

## 10. Consideraciones funcionales y limitaciones

### 10.1 Consideraciones funcionales

- La fuente nunca se modifica.
- Cada ejecución regenera íntegramente la salida y el archivo de revisión; no existe procesamiento incremental.
- Los valores atípicos no se corrigen automáticamente: se conservan y se alertan, para que su corrección se realice en el origen.
- La clave de cada programa es el código SNIES. Ante códigos repetidos se conserva la primera aparición, independientemente del contenido de las demás.
- Las columnas adicionales del reporte se alertan y se exportan sin tipificar. Sus valores de texto se normalizan, salvo que el nombre de la columna coincida con un criterio de exclusión (véase 5.7).

### 10.2 Limitaciones

| Limitación | Detalle |
|---|---|
| Formato de entrada | Solo archivos `.xlsx`. |
| Fuente única | Procesa únicamente `Programas.xlsx`. |
| Estructura de la fuente | Los encabezados deben encontrarse en la fila 1 de la hoja de programas y corresponder al esquema de 39 columnas. |
| Fechas en texto | Solo se reconoce el formato `dd/mm/aaaa`. |
| Decimales en texto | Solo se reconoce la coma como separador decimal. El punto decimal en texto y el separador de miles no se reconocen. |
| Códigos | Enteros de hasta 15 dígitos, sin ceros a la izquierda. |
| Tipificación | Es total por columna: un solo valor no convertible deja la columna sin tipificar. |
| Fechas anteriores a 1900 | Se conservan, pero Excel no las representa y puede mostrarlas como `####`. |
| Ejecución simultánea | No admitida: las instancias comparten el archivo temporal de exportación. |
| Archivos abiertos | Un archivo de destino abierto en Excel impide la actualización. |
| Atomicidad | Cada archivo se reemplaza de forma atómica; la salida y el archivo de revisión se exportan en secuencia. |
| Entorno validado | Windows 11 con Python 3.14.6. |
| Parámetros | Los umbrales, rangos y el esquema están definidos en el script; su modificación requiere editarlo y validar la herramienta. |

---

## 11. Buenas prácticas

1. **Simular antes de ejecutar.** Utilice `--dry-run` ante cada nueva versión del reporte.
2. **Conservar el reporte original.** Mantenga una copia de cada reporte descargado, al margen de la carpeta `Fuentes/`.
3. **Revisar el archivo de revisión tras cada ejecución.** Una exclusión implica que un programa no figura en la salida.
4. **Atender las alertas en el origen.** La herramienta no corrige los datos atípicos; su persistencia se debe a la fuente.
5. **No editar la salida manualmente.** Se regenera en cada ejecución; las modificaciones se pierden.
6. **Cerrar los archivos antes de ejecutar.** Evita el error de archivo en uso.
7. **Utilizar `--force` solo tras verificar la causa de la reducción de filas.**
8. **Programar sin `--strict` y supervisar el código de salida.**
9. **Evitar ejecuciones simultáneas.**
10. **Conservar los logs ante incidencias.** Se rotan automáticamente (10 más recientes); copie el log relevante antes de nuevas ejecuciones.
11. **Fijar las versiones de las dependencias.** Utilice siempre `requirements.txt`, preferentemente en un entorno virtual.
12. **Validar cualquier modificación del script.** Tras editar el esquema o los parámetros, ejecute `--dry-run` y compare los resultados antes de la ejecución definitiva.

---

## 12. Glosario

| Término | Definición |
|---|---|
| **SNIES** | Sistema Nacional de Información de la Educación Superior. |
| **Fuente** | Archivo de entrada `Fuentes/Programas.xlsx`. |
| **Salida** | Archivo normalizado y tipificado `Salidas/Programas.xlsx`. |
| **Archivo de revisión** | Archivo `Revision/Revision Programas.xlsx` con las filas excluidas y su motivo. |
| **Código SNIES** | Identificador del programa, en la columna `CODIGO_SNIES_DEL_PROGRAMA`; clave del registro. |
| **Normalización** | Transformación de textos a un formato uniforme (mayúsculas, sin tildes, espacios colapsados, conservando la `Ñ`). |
| **Tipificación** | Conversión de una columna a su tipo de dato (entero, número o fecha). |
| **Alerta** | Anomalía de validación que no interrumpe el procesamiento. |
| **Error** | Condición que impide procesar o actualizar los archivos; produce el código de salida 1. |
| **Advertencia** | Mensaje `WARNING` sobre una condición operativa que no se contabiliza como alerta. |
| **Escritura atómica** | Exportación a un archivo temporal, verificado antes de reemplazar el destino, de modo que este nunca queda incompleto. |
| **Fila de Excel** | Número de fila en la fuente, contando el encabezado como fila 1. |
| **Simulación (`--dry-run`)** | Ejecución completa sin escritura de la salida ni del archivo de revisión. |
