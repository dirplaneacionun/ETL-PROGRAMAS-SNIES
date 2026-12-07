# ETL-PROGRAMAS-SNIES

**Normalización, validación y tipificación del reporte de programas académicos del SNIES**

ETL-PROGRAMAS-SNIES es una herramienta de línea de comandos que transforma el reporte de programas del Sistema Nacional de Información de la Educación Superior (SNIES) en un archivo normalizado, tipificado y validado, apto para su consumo por procesos analíticos y de integración de datos. Documenta, además, las filas excluidas y las anomalías detectadas en la fuente.

Documentación complementaria: [MANUAL.md](MANUAL.md) (guía operativa completa para usuarios y administradores).

---

## Contenido

1. [Propósito](#1-propósito)
2. [Capacidades](#2-capacidades)
3. [Arquitectura y flujo funcional](#3-arquitectura-y-flujo-funcional)
4. [Requisitos](#4-requisitos)
5. [Instalación](#5-instalación)
6. [Estructura del proyecto](#6-estructura-del-proyecto)
7. [Configuración](#7-configuración)
8. [Ejecución](#8-ejecución)
9. [Guía de uso](#9-guía-de-uso)
10. [Productos generados](#10-productos-generados)
11. [Reglas de validación](#11-reglas-de-validación)
12. [Consideraciones operativas](#12-consideraciones-operativas)
13. [Solución de problemas](#13-solución-de-problemas)
14. [Preguntas frecuentes](#14-preguntas-frecuentes)

---

## 1. Propósito

El reporte de programas del SNIES se publica como un libro de Excel con encabezados descriptivos, textos con formato heterogéneo y columnas numéricas y de fecha que, en ocasiones, se entregan como texto. La herramienta produce, a partir de ese reporte, un archivo con las siguientes garantías:

- Encabezados con nomenclatura uniforme (mayúsculas, sin tildes, sin espacios).
- Valores de texto normalizados de forma consistente.
- Columnas numéricas y de fecha con su tipo de dato correcto.
- Un único registro por código SNIES de programa, con código válido.
- Trazabilidad de todo registro excluido y de toda anomalía detectada.

**Fuente oficial de los datos.** El archivo `Programas.xlsx` se descarga de la consulta pública de programas del SNIES, del Ministerio de Educación Nacional:

<https://hecaa.mineducacion.gov.co/consultaspublicas/programas>

## 2. Capacidades

| Capacidad | Descripción |
|---|---|
| Normalización de encabezados | Convierte los encabezados a mayúsculas, sin tildes (conservando la `Ñ`), con espacios sustituidos por `_` y sin caracteres especiales. |
| Normalización de valores | Aplica mayúsculas, eliminación de tildes (conservando la `Ñ`), colapso de espacios y recorte a las columnas de texto. |
| Validación de esquema | Verifica que el reporte contenga las 39 columnas esperadas; interrumpe el procesamiento si faltan columnas y alerta ante columnas nuevas o de orden distinto. |
| Control de la clave | Excluye las filas con código SNIES inválido (vacío, cero, negativo, decimal, texto o formato no válido) y conserva la primera aparición de cada código repetido. |
| Tipificación | Convierte a entero, número o fecha las 13 columnas del contrato de tipos, incluidas las entregadas como texto, sin pérdida de información. |
| Validación de rangos | Alerta de valores fuera del rango plausible (por ejemplo, fechas anteriores a 1950 o futuras) indicando fila de Excel y código SNIES. Los valores no se modifican. |
| Archivo de revisión | Conserva, tal como vienen en la fuente, las filas excluidas con su fila de Excel, motivo y columnas con diferencias. |
| Protección ante fuentes truncadas | Aborta la actualización si el número de filas cae más de un 10 % respecto de la salida vigente. |
| Escritura atómica y verificada | Exporta a un archivo temporal, verifica su contenido y solo entonces reemplaza el destino; ante cualquier falla, la salida vigente permanece intacta. |
| Registro de ejecución | Genera un log por ejecución y conserva los 10 más recientes. |
| Modos de operación | Simulación (`--dry-run`), modo estricto (`--strict`), modo detallado (`--verbose`) y forzado (`--force`). |

## 3. Arquitectura y flujo funcional

La herramienta se implementa como un único script (`Scripts/etl_programas.py`) que ejecuta un flujo secuencial de etapas sobre la fuente:

```
Fuentes/Programas.xlsx
        │
        ▼
 [1] Localización de la fuente
 [2] Lectura y selección de hoja
 [3] Depuración de filas (pies de página y filas vacías)
 [4] Normalización y validación de encabezados
 [5] Control de la clave (inválidos y repetidos)
 [6] Tipificación y validación de rangos
 [7] Normalización de valores de texto
 [8] Control de reducción de filas
 [9] Exportación atómica y verificación
        │
        ├──► Salidas/Programas.xlsx
        ├──► Revision/Revision Programas.xlsx
        └──► Logs/etl_AAAA-MM-DD_HH-MM-SS.log
```

| Etapa | Función |
|---|---|
| 1. Localización | Busca en `Fuentes/` el archivo `.xlsx` cuyo nombre (sin extensión) sea `Programas`, sin distinguir mayúsculas. |
| 2. Lectura | Selecciona la hoja de programas y lee las celdas conservando sus valores originales. |
| 3. Depuración | Elimina los pies de página al final de la hoja y omite las filas intermedias totalmente vacías. |
| 4. Encabezados | Normaliza los encabezados y los contrasta con el esquema esperado. |
| 5. Clave | Separa las filas con código SNIES inválido o repetido hacia el archivo de revisión. |
| 6. Tipificación | Convierte las columnas del contrato de tipos y alerta de valores fuera de rango. |
| 7. Valores | Normaliza el texto de las columnas no excluidas de esta etapa. |
| 8. Control de reducción | Compara el número de filas con el de la salida vigente. |
| 9. Exportación | Escribe, verifica y reemplaza los archivos de salida y de revisión. |

## 4. Requisitos

### Entorno

| Elemento | Requisito |
|---|---|
| Intérprete | Python 3.11 o superior (validado con Python 3.14.6) |
| Sistema operativo | Windows (validado en Windows 11) |
| Aplicaciones | Microsoft Excel u otro lector de `.xlsx` para consultar los resultados (no es requisito de ejecución) |

### Dependencias

Las versiones se fijan en `requirements.txt`.

| Paquete | Versión | Uso |
|---|---|---|
| `pandas` | 3.0.3 | Lectura, transformación y escritura de datos tabulares |
| `openpyxl` | 3.1.5 | Verificación de la salida, relectura de celdas de hora y utilidades de columnas y fechas |
| `python-calamine` | 0.8.2 | Motor de lectura rápida de archivos `.xlsx` |
| `xlsxwriter` | 3.2.9 | Motor de escritura de archivos `.xlsx` |
| `rich` | 15.0.0 | Presentación en consola: colores, barra de progreso y tablas |

La herramienta ha sido validada con `pandas` 3.0.3 y 3.0.5.

## 5. Instalación

1. Ubique la carpeta del proyecto y ábrala en una terminal:

   ```powershell
   cd <ruta>\ETL-PROGRAMAS-SNIES
   ```

2. (Opcional, recomendado) Cree y active un entorno virtual:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. Instale las dependencias:

   ```powershell
   pip install -r requirements.txt
   ```

4. Verifique la instalación:

   ```powershell
   python Scripts\etl_programas.py --help
   ```

   Si se muestra la ayuda de la herramienta, la instalación es correcta. Ante la ausencia de una dependencia, el script informa el paquete faltante y el comando de instalación.

## 6. Estructura del proyecto

```
ETL-PROGRAMAS-SNIES/
├── Scripts/
│   └── etl_programas.py          # Herramienta (punto de entrada)
├── Fuentes/
│   └── Programas.xlsx            # Entrada: reporte de programas del SNIES
├── Salidas/
│   └── Programas.xlsx            # Salida: datos normalizados y tipificados
├── Revision/
│   └── Revision Programas.xlsx   # Filas excluidas, con su motivo
├── Logs/
│   └── etl_AAAA-MM-DD_HH-MM-SS.log   # Un log por ejecución (últimos 10)
├── requirements.txt              # Dependencias con versiones fijas
├── README.md                     # Presentación y guía de inicio
└── MANUAL.md                     # Guía operativa completa
```

| Carpeta | Gestión |
|---|---|
| `Fuentes/` | Manual. Debe existir antes de la ejecución y contener el reporte. |
| `Salidas/` | Automática. Se crea al exportar y se reescribe en cada ejecución. |
| `Revision/` | Automática. Se crea al exportar y se reescribe en cada ejecución. |
| `Logs/` | Automática. Se crea al iniciar la ejecución. |

## 7. Configuración

La herramienta **no utiliza variables de entorno ni archivos de configuración**. Su comportamiento se controla mediante:

1. **Opciones de línea de comandos** (sección 8).
2. **Parámetros fijos definidos en `Scripts/etl_programas.py`**, que solo deben modificarse con validación posterior de la herramienta:

| Parámetro | Valor vigente | Efecto |
|---|---|---|
| Rutas de trabajo | `Fuentes/`, `Salidas/`, `Revision/`, `Logs/` | Se calculan respecto de la ubicación del script; el proyecto es reubicable sin cambios. |
| Archivo fuente | `Programas.xlsx` | Nombre del archivo que se procesa. |
| `EXPECTED_COLUMNS` | 39 columnas | Esquema esperado del reporte. Debe actualizarse si el reporte oficial cambia. |
| `KEY_COLUMN` | `CODIGO_SNIES_DEL_PROGRAMA` | Columna clave del registro. |
| Umbral de reducción | 10 % | Caída máxima de filas tolerada respecto de la salida vigente. |
| Fecha mínima plausible | 01/01/1950 | Límite inferior de las columnas de fecha. |
| Rangos numéricos | `VIGENCIA_AÑOS`: 0 a 50; `COSTO_MATRICULA_ESTUD_NUEVOS`: mayor o igual a 0 | Límites de plausibilidad. |
| Logs conservados | 10 | Cantidad de archivos de log que se mantienen. |

## 8. Ejecución

```powershell
python Scripts\etl_programas.py [opciones]
```

| Opción | Descripción |
|---|---|
| `--dry-run` | Ejecuta todo el procesamiento sin escribir los archivos de salida ni de revisión. |
| `--file NOMBRE` | Procesa solo el archivo indicado (por ejemplo, `Programas.xlsx`). |
| `--strict` | Termina con código 1 si existe al menos una alerta de validación. Las salidas se escriben igualmente. |
| `--force` | Exporta aunque las filas caigan más de un 10 % respecto de la salida vigente. |
| `-v`, `--verbose` | Muestra detalles extendidos: encabezados renombrados, columnas excluidas de la normalización de valores y filas eliminadas al final. |
| `-h`, `--help` | Muestra la ayuda. |

### Códigos de salida

| Código | Significado |
|---|---|
| `0` | Proceso completado, con o sin alertas (salvo `--strict`). |
| `1` | Error en el procesamiento, requisitos no cumplidos (versión de Python o dependencias), fuente no encontrada o, en modo `--strict`, existencia de alertas. |
| `2` | Argumentos de línea de comandos inválidos. No se genera log. |
| `130` | Ejecución cancelada por el usuario (`Ctrl+C`). |

## 9. Guía de uso

Flujo recomendado para cada actualización del reporte:

1. Descargue el reporte de la [consulta pública de programas del SNIES](https://hecaa.mineducacion.gov.co/consultaspublicas/programas) y cópielo a `Fuentes/` con el nombre `Programas.xlsx`, reemplazando el anterior.
2. Cierre `Salidas/Programas.xlsx` y `Revision/Revision Programas.xlsx` si están abiertos en Excel.
3. (Recomendado) Ejecute una simulación para anticipar resultados y alertas sin modificar archivos:

   ```powershell
   python Scripts\etl_programas.py --dry-run
   ```

4. Ejecute el procesamiento:

   ```powershell
   python Scripts\etl_programas.py
   ```

5. Verifique el banner final de la consola y la recapitulación de alertas.
6. Consulte `Revision/Revision Programas.xlsx`: debe estar vacío salvo que existan códigos inválidos o repetidos.
7. Utilice `Salidas/Programas.xlsx` como insumo de los procesos posteriores.

El procedimiento detallado, la interpretación de mensajes y los escenarios especiales se describen en [MANUAL.md](MANUAL.md).

## 10. Productos generados

| Producto | Ubicación | Contenido |
|---|---|---|
| Salida | `Salidas/Programas.xlsx` | Hoja `Sheet1` con las 39 columnas normalizadas y tipificadas. Fechas con formato `DD/MM/AAAA` (`DD/MM/AAAA HH:MM:SS` cuando el valor incluye hora). |
| Archivo de revisión | `Revision/Revision Programas.xlsx` | Hoja `Sheet1` con las columnas `FILA_EXCEL`, `MOTIVO_EXCLUSION` y `COLUMNAS_CON_DIFERENCIAS`, seguidas de las 39 columnas de la fuente sin modificar. Se escribe en cada ejecución, aun sin filas excluidas. |
| Log | `Logs/etl_AAAA-MM-DD_HH-MM-SS.log` | Registro en texto UTF-8 de la ejecución: parámetros, mensajes de proceso, alertas, resumen y código de salida. |

## 11. Reglas de validación

| Regla | Resultado |
|---|---|
| Faltan columnas del esquema | **Error:** se interrumpe el procesamiento del archivo. |
| Encabezados duplicados tras la normalización | **Error:** se interrumpe el procesamiento del archivo. |
| Ninguna fila con código SNIES válido | **Error:** se interrumpe el procesamiento del archivo. |
| Columnas adicionales o en distinto orden | Alerta. Las columnas adicionales se exportan. |
| Código SNIES inválido o repetido | Alerta. Las filas se excluyen y se registran en `Revision/`. |
| Valor no convertible al tipo de su columna | Alerta. La columna completa se conserva como viene en la fuente. |
| Valor fuera del rango plausible | Alerta. El valor se conserva sin cambios. |
| Caída de filas superior al 10 % | **Error** (salvo `--force`, que emite una alerta). La salida vigente se conserva. |

Un **error** impide la actualización de los archivos del procesamiento afectado y produce el código de salida 1. Una **alerta** no interrumpe el procesamiento.

## 12. Consideraciones operativas

- **Ejecución programada.** Ejecute sin `--strict`. Las alertas originadas en valores atípicos de la fuente son recurrentes mientras el dato no se corrija en origen, por lo que `--strict` terminaría siempre con código 1.
- **Ejecución única.** No ejecute dos instancias simultáneamente: ambas utilizan el mismo archivo temporal de exportación.
- **Archivos abiertos.** Si un archivo de destino está abierto en Excel, la herramienta no lo modifica y emite un error indicando cerrarlo.
- **Duración de referencia.** Con aproximadamente 32 000 filas, entre 25 y 45 segundos, según el equipo.
- **Regeneración completa.** Cada ejecución reconstruye íntegramente la salida y el archivo de revisión a partir de la fuente; no existe procesamiento incremental.
- **Alcance de la atomicidad.** Cada archivo se reemplaza de forma atómica, pero la salida y el archivo de revisión se exportan en secuencia. Si falla la segunda exportación, la primera ya habrá sido reemplazada y el error se informa en consola y log.
- **Registro.** Los logs conservan el texto íntegro en UTF-8. Si la consola no puede representar un carácter (por ejemplo, con la salida redirigida), este se sustituye por `?` solo en la consola.

## 13. Solución de problemas

| Mensaje o síntoma | Causa | Acción |
|---|---|---|
| `Falta la librería '<paquete>'` | Dependencia no instalada. | Ejecute `pip install -r requirements.txt`. |
| `Se requiere Python 3.11+` | Versión de Python inferior a la requerida. | Instale Python 3.11 o superior. |
| `No se encontró la carpeta de fuentes` | No existe la carpeta `Fuentes/`. | Cree la carpeta y copie el reporte. |
| `No se encontró el archivo fuente en ...` | `Fuentes/` no contiene `Programas.xlsx`. | Copie el reporte con el nombre correcto y extensión `.xlsx`. |
| `no cumple el esquema esperado: faltan N de 39 columna(s)` | El reporte no corresponde al esquema o cambió su estructura. | Revise las columnas indicadas y las posibles equivalencias que informa el mensaje. Si el reporte oficial cambió, actualice `EXPECTED_COLUMNS` en el script. |
| `Posible fuente truncada` | Las filas cayeron más de un 10 % respecto de la salida vigente. | Verifique que la descarga del reporte esté completa. Si la reducción es legítima, ejecute con `--force`. |
| `Si el archivo está abierto en Excel, ciérrelo y vuelva a ejecutar` | El archivo de destino está en uso. | Cierre el archivo en Excel y repita la ejecución. |
| `Verificación fallida` | La salida generada no coincide con los datos procesados. | La salida vigente no se modificó. Repita la ejecución; si persiste, conserve el log y escale el caso. |
| Código de salida 1 con `PROCESO FALLIDO — N alerta(s) en modo --strict` | Existen alertas y se utilizó `--strict`. | Revise las alertas o ejecute sin `--strict`. |
| La consola muestra `?` en lugar de algunos caracteres | La salida redirigida no admite el carácter. | El log conserva el texto íntegro; consúltelo. |

## 14. Preguntas frecuentes

**¿Qué ocurre con las alertas de valores fuera de rango?**
Las filas se exportan sin modificar el valor. La alerta indica la columna, el valor, la fila de Excel y el código SNIES para su verificación en la fuente.

**¿Por qué una columna numérica o de fecha conserva el formato original de la fuente?**
La conversión de tipos es total por columna: si un solo valor no es convertible, la columna se conserva como viene en la fuente y se emite una alerta que identifica los valores.

**¿Se modifica el archivo de `Fuentes/`?**
No. La fuente se lee en modo de solo lectura.

**¿Qué ocurre si el procesamiento falla?**
La salida vigente se conserva intacta y no quedan archivos temporales. El error se informa en consola y en el log, y el código de salida es 1.

**¿Cómo conozco las filas excluidas?**
Consulte `Revision/Revision Programas.xlsx`. Cada fila indica su ubicación en la fuente (`FILA_EXCEL`) y el motivo de exclusión.

**¿Puedo cambiar de ubicación la carpeta del proyecto?**
Sí. Las rutas se calculan respecto del script; no se requieren cambios.

**¿Se puede procesar un archivo con otro nombre?**
La herramienta localiza el archivo cuyo nombre sin extensión es `Programas` (sin distinguir mayúsculas) con extensión `.xlsx`. Si el nombre difiere del estándar en mayúsculas o minúsculas, se procesa y se emite una advertencia.

**¿Cuánto tiempo conserva los logs?**
Los 10 más recientes; los anteriores se eliminan al iniciar una nueva ejecución.
