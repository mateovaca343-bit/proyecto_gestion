# Sistema de Gestión Documental y Activos de Información

Aplicación de escritorio (Python + Tkinter) que centraliza los documentos de la
Dirección en una base de datos, les asigna un **código único (COD)**, mantiene
la **matriz documental** en Excel y permite levantar la **Matriz de Activos de
Información y Evaluación de Riesgos** (formato M23.P02.IG03-IO01-MAT-01-F01)
a partir de esos mismos documentos.

## Inicio rápido

```bash
pip install openpyxl pillow pypdf
python gui.py
```

Tkinter viene incluido con Python en Windows y macOS. En Linux puede requerir
`sudo apt install python3-tk` (Debian/Ubuntu) o `sudo dnf install python3-tkinter` (Fedora).

La primera vez se crean solos la base de datos (`gestor_documental.db`) y la
carpeta `storage/`. La matriz de activos se crea al abrir su pestaña (el
programa pregunta antes).

## Qué hace

La ventana principal tiene cuatro pestañas:

| Pestaña | Para qué sirve |
|---|---|
| **Registrar documento** | Incorpora un archivo, genera su COD, lo renombra y lo guarda en la carpeta destino. También permite generar solo el código (sin archivo). |
| **Documentos** | Busca, abre y elimina documentos registrados. Exporta la matriz documental en Excel. |
| **Activos de información** | Matriz de activos (hoja 1) y análisis, evaluación y tratamiento de riesgos (hoja 2). |
| **Catálogos** | Agrega o elimina valores de los catálogos (unidad, área, fase, tipo de documento, etc.). |

### Código del documento (COD)

```
UNIDAD-ÁREA-DEPARTAMENTO-TIPO_PROYECTO-PROYECTO-FASE-DISCIPLINA-TIPO_DOCUMENTO-AÑO-MES-SECUENCIAL-ESTADO
Ejemplo: MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1
```

- **Secuencial**: se calcula solo. Aumenta con cada documento nuevo del mismo
  grupo (unidad…disciplina, año y mes) y se reinicia cada mes.
- **Nueva versión**: hereda las 11 primeras partes del documento original y
  solo cambia el ESTADO.
- **Número del ESTADO**: indica el ciclo de aprobación (B1 → R1 → A1 → B2 → R2 → A2).
  Solo sube después de un "Aprobado".
- **Obsolescencia automática**: al aprobar una versión nueva, la aprobada
  anterior pasa a Obsoleto (A1 → O1) y su archivo se renombra.
- Si el archivo ya trae un COD en su nombre o en el título del PDF, se detecta
  y se precargan los campos (`codigo_parser.py`).
- En los PDF, el título interno (`/Title`) se reemplaza por el COD.

### Matriz de activos de información

Cada documento registrado es un activo de información. En la pestaña
*1. Identificación y propiedad* se elige el documento de la base de datos y
se llenan solos:

| Campo de la matriz | Origen en la base de datos |
|---|---|
| Unidad de negocio | Nombre del catálogo `unidad` |
| Dirección / Departamento / Área | Nombres de `area` y `departamento` |
| Código de activo | COD del documento |
| Descripción | Observación del documento |

También se proponen el **tipo de activo** (según el Tipo AI del documento) y el
**nombre**. El resto se completa a mano:

- **Valoración C/I/D**: se responden 12 preguntas. La confidencialidad, la
  integridad, la disponibilidad, el total, la clasificación y la importancia
  se calculan solos con `catalogos.json`.
- **Continuidad, acceso y ubicación**: campos de texto libre.
- **Riesgos (hoja 2)**: una fila por activo con amenaza, vulnerabilidad,
  probabilidad, impacto y tratamiento. El nivel de riesgo actual y el residual
  se calculan con `catalogos_riesgos.json`.

Un documento solo puede tener una fila en la matriz. Como el COD cambia con
cada versión, la lista *Activos registrados* indica si cada fila está al día:

- **Sí**: coincide con la base de datos.
- **Actualizar**: hay una versión más reciente o cambió la observación. Use
  **Sincronizar con base de datos** (actualiza también la hoja 2).
- **No**: el documento ya no existe en la base. La fila se conserva.

## Estructura del proyecto

```
gui.py                     Ventana principal (punto de entrada)
main.py                    Versión de consola (solo gestión documental)
app_activos.py             Pestaña de la matriz de activos (PanelActivos); también se ejecuta sola
integracion.py             Puente base de datos → matriz de activos
db.py                      Base SQLite: catálogos, secuencial, COD, versiones, registro
config.py                  Rutas, columnas de la matriz y catálogos iniciales
ajustes.py                 Preferencias del usuario (carpetas y rutas recordadas)
codigo_parser.py           Detección de un COD existente y sugerencia del tipo de documento
pdf_metadata.py            Lectura y escritura de metadatos de PDF
excel_matriz.py            Exporta la matriz documental (Excel)
activos_core.py            Cálculos y lectura/escritura de la hoja 1 de activos
riesgos_core.py            Lectura/escritura de la hoja 2 (riesgos)
generar_matriz_activos.py  Crea el Excel de activos vacío con el formato oficial
catalogos.json             Tipos de activo, procesos, RTO y tablas de valoración C/I/D
catalogos_riesgos.json     Escalas de probabilidad, impacto, niveles y tratamiento
logo.png                   (opcional) Logo del encabezado de la matriz de activos
```

Archivos que se generan al usar el programa:

```
gestor_documental.db             Base de datos (fuente de verdad de los documentos)
storage/                         Carpeta destino por defecto de los archivos codificados
matriz_documental.xlsx           Matriz documental (se reconstruye desde la base)
Matriz_Activos_Informacion.xlsx  Matriz de activos y riesgos
ajustes_usuario.json             Preferencias guardadas
```

## Configuración

- **Catálogos documentales**: se editan desde la pestaña *Catálogos*. Los
  valores iniciales están en `config.py` (`CATALOGOS_SEMILLA`) y solo se usan
  si la base está vacía. Los códigos que forman parte del COD solo admiten
  letras y números.
- **Catálogos de activos y riesgos**: edite `catalogos.json` y
  `catalogos_riesgos.json`. Los valores de riesgos son de ejemplo y deben
  reemplazarse por las escalas oficiales.
- **Carpetas**: la carpeta destino de los archivos y la de la matriz documental
  se cambian desde la interfaz. La ruta de la matriz de activos se cambia con
  *Examinar…* o *Nueva…*. Todas se recuerdan entre sesiones.

Para crear una matriz de activos vacía desde la consola:

```bash
python generar_matriz_activos.py -o MiMatriz.xlsx --filas 300
```

## Problemas frecuentes

- **"Archivo en uso" al guardar**: cierre el Excel e intente de nuevo.
- **No aparece un documento recién registrado en la matriz de activos**: vuelva
  a la pestaña o pulse ↻ junto al selector de documento.
- **Hoja 2 convertida**: los libros creados con la versión anterior (bloques
  de 3 filas por activo) se convierten solos al formato de una fila por código.
  Antes se guarda un respaldo `*_respaldo_AAAAMMDD_HHMMSS.xlsx`.

## Contribuir

1. Mantenga la lógica en los módulos `*_core.py`, `db.py` e `integracion.py`,
   y la interfaz en `gui.py` y `app_activos.py`.
2. Antes de cambiar la estructura del COD o las columnas de las matrices,
   revise `config.py`, `activos_core.CAMPOS` y `riesgos_core.CAMPOS_RIESGO`.
3. Pruebe los cambios con una copia de `gestor_documental.db` y de las matrices,
   nunca con los archivos de producción.
