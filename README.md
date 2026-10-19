# Carga automatica de formularios a la hoja 2024-2025 (N-F-029)

Software en Python que lee las exportaciones **Service Report**, **Fuel Tag Log** y
**Calibration Report** (opcional),
las transforma al formato del libro `N-F-029 Maintenance, Tag and KPI Log.xlsx` y
**agrega solamente las filas nuevas** a la tabla `Table35` de la hoja `2024-2025`,
sin tocar lo ya registrado.

## Resultado de la primera carga (13/10/2026)

| Fuente | Registros | Ya cargados | Nuevos |
|---|---:|---:|---:|
| Service Report (`SRN-*`) | 251 | 223 | **28** |
| Fuel Tag Log (`FTIF-*`) | 136 | 129 | **7** |
| **Total** | 387 | 352 | **35** |

- Filas escritas: **1634 a 1668**, con `JOB CARD NUMBER` **1770 a 1804**
  (correlativo en orden de fecha y hora).
- Tabla ampliada de `A1:AC1613` a `A1:AC1668`.
- Respaldo automatico: `N-F-029 Maintenance, Tag and KPI Log.backup-20261013-095212.xlsx`
  (en el Escritorio, junto al libro original).
- Verificacion de idempotencia: una segunda ejecucion reporta **0 filas nuevas**
  (reconoce las 387 filas de origen como ya cargadas).

## Requisitos

- Python 3.10+
- Paquetes: `openpyxl` (lectura) y `pywin32` (escritura por Excel; ver motores)
- Microsoft Excel instalado (solo para el motor de escritura recomendado)

```
pip install -r requirements.txt
```

## Uso

### Interfaz grafica (ventana)

Doble clic en **`ejecutar_ventana.cmd`**, o ejecute:

```
python -m service_report --gui
```

Tambien `python -m service_report` sin argumentos abre la ventana (nunca lanza una
carga por accidente: las cargas requieren confirmacion explicita).

La ventana permite:

- Elegir Service Report, Fuel Tag Log y el libro destino (rutas iniciales del Escritorio).
- Agregar **Calibration Report** en su campo opcional. Busca automaticamente
  `calibration_report_submissions.csv` o `.xlsx` en el Escritorio y Descargas;
  si no existe, el campo queda vacio. Puede vaciarlo para cargar solo las otras dos fuentes.
- Seleccionar exportaciones `.csv` o `.xlsx`; el destino sigue siendo `.xlsx`.
- **Simular carga**: muestra que filas se agregarian sin modificar nada.
- **Cargar ahora**: pide confirmacion, crea respaldo y escribe solo las filas nuevas.
- Ver el detalle (conteos, cada fila nueva, respaldo) en el area de texto.
- Abrir la carpeta de reportes (cada carga real guarda un JSON en `reports/`).

### Linea de comandos

Simulacion (no modifica nada; muestra que se agregaria):

```
python -m service_report --dry-run
```

Carga real (crea respaldo automatico y escribe con Excel via COM):

```
python -m service_report --engine com
```

Simulacion incluyendo el CSV de calibracion:

```
python -m service_report --dry-run --calibration-report "C:\Users\usuario\Downloads\calibration_report_submissions.csv"
```

El resumen y el reporte JSON incluyen los registros de calibracion, los ya
cargados y los nuevos. Las filas de calibracion se identifican con el origen `CR`.

Opciones utiles:

| Opcion | Descripcion |
|---|---|
| `--service-report RUTA` | Ruta del export Service Report (por defecto el del Escritorio) |
| `--fuel-tag-log RUTA` | Ruta del export Fuel Tag Log (por defecto el del Escritorio) |
| `--calibration-report RUTA` | Export Calibration Report opcional (`.csv` o `.xlsx`); busca uno existente en Escritorio/Descargas |
| `--destination RUTA` | Ruta del libro N-F-029 (por defecto el del Escritorio) |
| `--engine auto\|com\|openpyxl` | Motor de escritura (`auto` usa COM si esta disponible) |
| `--dry-run` | Simula la carga sin modificar el destino |
| `--no-backup` | No crear copia de respaldo |
| `--backup-dir RUTA` | Carpeta donde dejar el respaldo |
| `--report RUTA.json` | Guardar reporte JSON con el detalle de filas cargadas |
| `--rules RUTA` | Archivo de reglas JSON alternativo (por defecto `config/rules.json`) |
| `--gui` | Abrir la interfaz grafica (ventana) |

Tambien hay accesos directos en Windows: `ejecutar_ventana.cmd` (ventana),
`ejecutar_simulacion.cmd` (simulacion) y `ejecutar_carga.cmd` (carga real por COM).

### Motores de escritura

- **com (recomendado)**: escribe a traves de Microsoft Excel. Conserva graficos (12),
  tablas dinamicas (12), validaciones de datos y todo el formato del libro. Requiere
  Excel instalado y el libro cerrado.
- **openpyxl (respaldo)**: Python puro, se puede usar si no hay Excel. **Advertencia:**
  al guardar puede perder graficos, tablas dinamicas y validaciones de datos del libro.
  Por eso la carga real usa `com`; `openpyxl` queda para pruebas o emergencias.

## Como funciona

### Lectura

- Las tres fuentes aceptan `.csv` y `.xlsx`. En CSV, la fila de cabecera contiene
  `Submission Code` y puede ser la primera fila o aparecer despues de un titulo.
  En la exportacion XLSX, el titulo y la fecha de generacion ocupan las filas 1-2;
  la cabecera esta en la **fila 4** y los datos desde la **fila 5**.
- Service Report: hoja `Form Submissions` + hoja `Detailed part description`
  (se une por `Submission Code`; 122 filas de partes para 108 envios).
- Fuel Tag Log: hoja `Form Submissions`.
- Calibration Report: hoja `Form Submissions` en XLSX, o CSV de
  `calibration_report_submissions`.
- La hoja oculta `_ChartData` se ignora.
- Si existen copias con prefijo numerico (`1791899152703...`), son identicas a las
  originales: no las use como entrada.

### Reconocimiento de lo ya cargado (sin duplicar)

- **Service Report**: se empareja por **fecha + hora de inicio + hora de fin**
  (`B` + `U` + `V` del destino). El emparejamiento respeta multiplicidad: 8 registros
  identicos en el origen consumen 8 filas del destino.
- **Fuel Tag Log**: se empareja por **numero de serie de la etiqueta** (columna `Q`
  del destino); como respaldo, por **equipo + fecha** (columna `R` + fecha `B`).
- **Calibration Report**: reconoce primero el codigo `CR-*` guardado en
  `REPORT NUMBER` (`Y`). Para las calibraciones historicas sin codigo, usa
  **medidor MER + fecha + hora**; en LFO tambien reconoce **lane/flujo + fecha +
  hora**, cuando el registro antiguo no incluye el identificador MER.
  Los envios repetidos con igual fecha, hora, medidor y contenido se omiten y se
  informan por separado. Si esa identidad tiene lecturas o descripciones distintas,
  la carga se detiene para revisar los envios sin perder informacion.
- Las filas que no encuentran pareja se consideran nuevas. Con los datos actuales:
  28 de Service Report y 7 de Fuel Tag Log en la primera carga documentada.

### Mapeo Service Report -> hoja 2024-2025

| Col. | Destino | Origen | Regla |
|---|---|---|---|
| A | Date | — | Formula `=TEXT(B,"[$-en-US]mmm-yy;@")` |
| B | TASK COMPLETION DATE2 | Date | Fecha real, formato `dd/mm/yy` |
| C | JOB CARD NUMBER | no existe | Ultimo entero + 1 (1769 -> 1770), correlativo por fecha y hora |
| D | TYPE | Occurrance | Empieza con `TAG...` o es `PRODUCT DELIVERY` -> `FMS`; lo demas -> `MAINTENANCE` |
| E | SITE / LOCATION NAME | Location | Copiar con equivalencias: `MINE MAINTENANCE` -> `WORKSHOP AREA`, `BIGTOP` -> `MINE SERVICES` |
| F, G | EQUIPMENT TYPE, FLEET NUMBER | — | Vacias |
| H | Supervisor | Supervisor | Copiar |
| I-L | Technician 1 a 4 | Technician | Separar por coma, normalizar con tabla de alias, llenar en orden |
| M | NEWMONT DEPARTMENT | Department | Copiar con equivalencias: `SCM` -> `NPI - WAREHOUSE`, `SUSTAINING CAPEX` -> `TSF-PROJECTS`, `MINE MAINTENANCE` -> `NPI - MINE MAINTENANCE`, `CAMPS` -> `NPI - CAMPS` |
| N | CONTRACTOR | Customer | Vacia (ver Decisiones) |
| O | SERVICE TYPE | Occurrance | Copiar; `FMS CONFIGURATION` y `CALIBRATION` -> `FMS CONFIGURATION, CALIBRATION, GENERAL CHECK` |
| P | TASK GROUP | Occurrance | Igual a SERVICE TYPE |
| Q | ADDITIONAL DESCRIPTION | Ocurrence Description | Copiar, sin espacios sobrantes |
| R | DESCRIPTION OF WORK CARRIED OUT | Detailed Service Description | Copiar, conservando saltos de linea |
| S | QTY | Detalle de partes | Cantidades; con varias partes: `1, 1` |
| T | PARTS USAGE | Detalle de partes | Numeros de parte separados por coma |
| U | TASK START TIME | Service Start | Hora real, formato `h:mm` |
| V | TASK FINISH TIME | Service Conclusion | Hora real, formato `h:mm` |
| W | TOTAL TIME | — | Formula `=V-U` |
| X-AC | COMPLETED, REPORT NUMBER, etc. | — | Vacias |

No pasan al destino: Id, Submission Code, Submitted By/At, Status, Assigned To,
Executed By, Condition, Scheduled Completion Date, datos del formulario,
Created/Updated, Customer, Most Likely Default Cause, Maker, Provider By,
descripcion de la parte ni Signature.

### Mapeo Fuel Tag Log -> hoja 2024-2025 (derivado de la evidencia)

El documento de requerimientos **no incluye la seccion de mapeo del Fuel Tag Log**
(solo la del Service Report). Este mapeo se derivo comparando las filas del destino
que ya provenian de ese formulario (septiembre-octubre 2026) con su origen:

| Col. | Regla |
|---|---|
| B | Fecha de `Installation Date And Time` (fecha real `dd/mm/yy`) |
| C | Correlativo (misma secuencia que Service Report) |
| D | `FMS` (el Service Type es `TAG...`) |
| E | Vacia (la practica mas reciente del destino no llena ubicacion para FT) |
| H | `Supervisor` |
| I | `Installed By`, normalizado con la tabla de alias (`RADI ROUCHON` -> `Rouchon Radi`, `MIGUEL VENEGAS` -> `Miguel Venegas`, `Andres Felipe Murcia Rivera` -> `Andres Murcia`, `troeno jay` -> `TROENO JAY`) |
| M | Vacia (igual que la practica mas reciente) |
| O = P | `TAG INSTALLATION/UPDATE/REMOVAL/REPLACEMENT` |
| Q | `Tag Serial Number` |
| R | `Equipment Id` |
| S | `#Tags` |
| T | Vacia |
| U | Hora de `Installation Date And Time` (hora real `h:mm`) |
| V | Vacia (el formulario no registra hora de fin) |
| A, W | Formulas `=TEXT(B,...)` y `=V-U`, igual que el resto |

Todo esto es configurable en `config/rules.json` (seccion `fuel_tag_log`).

### Mapeo Calibration Report -> hoja 2024-2025

El mapeo se derivo de las calibraciones existentes en el libro N-F-029. El CSV
`calibration_report_submissions` se incorpora a la misma secuencia de JOB CARD,
ordenada por fecha y hora junto con Service Report y Fuel Tag Log.

| Col. | Destino | Regla |
|---|---|---|
| A | Date | Formula mensual, igual que las otras fuentes |
| B | TASK COMPLETION DATE2 | Fecha de `Date & Time Of Calibration` |
| C | JOB CARD NUMBER | Siguiente correlativo compartido por las tres fuentes |
| D | TYPE | `MAINTENANCE` |
| E | SITE / LOCATION NAME | `LFO AREA` o `WORKSHOP AREA`, segun el lugar de calibracion |
| H | Supervisor | `Technician Or Lead`; si falta, `Supervisor` |
| I-L | Technician 1 a 4 | `Technicians`, separados y normalizados con la tabla de alias |
| M | NEWMONT DEPARTMENT | LFO: `NPI - WAREHOUSE`; Workshop: `NPI - MINE MAINTENANCE` |
| O | SERVICE TYPE | `FMS CONFIGURATION, CALIBRATION, GENERAL CHECK` |
| P | TASK GROUP | `CALIBRATION` |
| Q | ADDITIONAL DESCRIPTION | Flow computer e identificador del medidor, conservando referencias que permiten reconocerlo |
| R | DESCRIPTION OF WORK CARRIED OUT | `Calibration Description` completa y lecturas originales FMS/Prover/K-factor |
| U | TASK START TIME | Hora de `Date & Time Of Calibration` |
| Y | REPORT NUMBER | `Submission Code` (`CR-*`) para trazabilidad y reconocimiento en cargas posteriores |

F, G, N, S, T, V, W y X quedan vacias. El formulario no proporciona hora de fin
ni duracion, y su estado `DONE` no confirma por si solo que el equipo haya sido
calibrado. El resto de columnas sin un dato de origen tambien queda vacio.

## Decisiones tomadas (donde el documento esta incompleto)

El documento de requerimientos referencia "decision 1, 4 y 5" y una seccion de mapeo
del Fuel Tag Log que **no estan incluidas en el archivo**. Se resolvieron asi:

1. **CONTRACTOR (columna N)**: se deja vacia, como indica la regla del mapeo
   ("hoy se deja vacio"), aunque el origen traiga `Customer`.
2. **QTY / PARTS USAGE (S y T)**: se implementa la regla escrita (copiar cantidades y
   numeros de parte desde `Detailed part description`, unidos por `Submission Code`;
   con varias partes la cantidad va como `1, 1`). La evidencia muestra que el proceso
   manual solo lo hizo en 9 de 101 envios; si se prefiere replicar esa practica,
   basta cambiar la transformacion (o pedir el ajuste).
3. **Departamentos "otras 17"**: la evidencia de esas 17 diferencias es contradictoria
   (por ejemplo `MINE OPERATIONS` aparece mapeado a `NPI - MINE MAINTENANCE` y a
   `MINE SERVICES` en casos distintos), por lo que solo se aplican las equivalencias
   inequivocas: `SCM`, `SUSTAINING CAPEX`, `MINE MAINTENANCE` y `CAMPS`. Las demas se
   copian tal cual. Agregue mas equivalencias en `config/rules.json` si lo necesita.
4. **Ubicacion y departamento en filas del Fuel Tag Log**: se dejan vacios (practica
   mas reciente del destino, filas de octubre 2026). En septiembre se llenaron a mano
   con criterio humano, que no es derivable del formulario.
5. **Tabla de alias de tecnicos**: construida con la evidencia (Service Report viene
   limpio; Fuel Tag Log trae variantes). Es editable en `config/rules.json`.

## Pruebas

```
python -m pytest
```

- Pruebas unitarias: parseo de fechas/horas, reglas de negocio, transformaciones.
- Calibracion y formatos: lectura CSV/XLSX por cabeceras, textos multilinea,
  duplicados y conflictos, reconocimiento historico, mapeo y segunda carga sin duplicar.
- Prueba de integracion: sobre copias de los tres libros reales en un directorio
  temporal (nunca toca los originales). Verifica 28 + 7 nuevos, numeracion
  1770-1804, escritura, ampliacion de tabla, contenido celda por celda e
  idempotencia (segunda pasada = 0 filas nuevas).
- La prueba recrea el estado "antes de la carga" en la copia, por lo que puede
  repetirse aunque el libro real ya haya sido actualizado.

## Estructura

```
ServiceReport/
  config/rules.json         Reglas y tablas de equivalencia editables
  service_report/
    cli.py                  Interfaz de linea de comandos
    gui.py                  Interfaz grafica (Tkinter, sin dependencias extra)
    sources.py              Lectura de exportaciones CSV/XLSX y libro destino
    dedupe.py               Reconocimiento de filas ya cargadas
    normalize.py            Alias, equivalencias, reglas de negocio
    transform.py            Transformacion origen -> fila destino
    planner.py              Plan de carga (nuevas, orden, correlativo)
    writers.py              Motores de escritura (COM y openpyxl)
    report.py               Resumen por consola/ventana y reporte JSON
    parsing.py              Utilidades de fechas/horas/valores
  tests/                    Pruebas unitarias e integracion
  reports/                  Reportes JSON de cada carga
  ejecutar_ventana.cmd      Acceso directo a la ventana
  ejecutar_simulacion.cmd   Acceso directo a --dry-run
  ejecutar_carga.cmd        Acceso directo a la carga real (COM)
```

## Notas operativas

- Cierre el libro destino en Excel antes de una carga real.
- Cada carga real deja un respaldo con fecha/hora junto al libro (o en `--backup-dir`).
- Si termina la carga y en Excel las columnas `A` y `W` no muestran nada, presione
  `F9` (recalcular): las formulas quedan escritas y Excel las evalua al abrir.
  En Calibration Report, `W` queda vacia porque no existe hora final.
- Las filas nuevas quedan dentro de la tabla (se amplia su rango). Las validaciones
  de datos existentes (listas en P/Q) siguen cubriendo las filas registradas; si
  desea dropdowns tambien en las filas nuevas, arrastre el formato de una fila valida.
- Los decimales ocultos del `JOB CARD NUMBER` (formato `0`) en filas antiguas no se
  tocan: la regla solo aplica a las filas nuevas.
