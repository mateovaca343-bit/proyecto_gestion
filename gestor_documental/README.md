# Sistema de Gestión Documental

Centraliza la información de archivos institucionales mediante:

- **Base de datos** SQLite (`gestor_documental.db`) — fuente de verdad.
- **Matriz documental en Excel** (`matriz_documental.xlsx`) — con
  encabezado institucional, tabla nativa de Excel (filtros desplegables
  por columna y filas con bandas alternadas), reconstruida automáticamente
  desde la base de datos cada vez que se registra un documento.
- **Aplicación en Python** — dos formas de usarla, ambas comparten la
  misma base de datos y catálogos:
  - `gui.py` — **interfaz gráfica de escritorio** (Tkinter): formulario
    con menús desplegables, selector de archivo, y una tabla de
    documentos registrados.
  - `main.py` — menú de consola (texto), útil para servidores sin
    entorno gráfico o para automatizar.
- **Carpeta de archivos codificados** — cada archivo incorporado se
  guarda ahí renombrado con su código único (COD). Por defecto es
  `storage/` dentro del proyecto, pero **se puede elegir cualquier
  carpeta** (botón "Cambiar carpeta..." en la interfaz gráfica, o la
  pregunta "Carpeta destino" en la consola) y el sistema recuerda la
  última que usaste para la próxima vez (se guarda en
  `ajustes_usuario.json`).

## 1. Instalación

```bash
pip install -r requirements.txt
```

(`openpyxl` y `pypdf`; el resto usa librería estándar de Python 3.
Tkinter —para la interfaz gráfica— viene incluido con Python en Windows
y macOS. En Linux, si `python3 gui.py` da error de que no existe el
módulo `tkinter`, instala el paquete del sistema:
`sudo apt install python3-tk` en Debian/Ubuntu, o
`sudo dnf install python3-tkinter` en Fedora.)

## 2. Ejecución

**Interfaz gráfica:**
```bash
python3 gui.py
```
Se abre una ventana con tres pestañas: **Registrar documento**,
**Documentos** y **Catálogos**. Al elegir un archivo PDF con el botón
"Examinar...", el análisis automático y las sugerencias de metadatos
(descritos en la sección 4) se aplican igual que en la consola,
mostrando el código que se va a generar en tiempo real a medida que
completas los campos. Doble clic sobre un documento en la pestaña
"Documentos" abre su archivo con el programa por defecto del sistema.

**Consola:**
```bash
python3 main.py
```

## 3. Esquema de codificación

Columnas de la matriz, en este orden:

```
N.º | UNIDAD | ÁREA | DEPARTAMENTO | TIPO DE PROYECTO | PROYECTO | FASE |
DISCIPLINA | TIPO DOCUMENTO | AÑO | MES | SECUENCIAL | ESTADO | COD |
CLASIFICACIÓN | TIPO AI | SOLICITANTE | FECHA | OBSERVACIÓN
```

El **COD** se construye automáticamente concatenando con guiones:

```
UNIDAD-ÁREA-DEPARTAMENTO-TIPO_PROYECTO-PROYECTO-FASE-DISCIPLINA-
TIPO_DOCUMENTO-AÑO-MES-SECUENCIAL-ESTADO
```

Ejemplo:
`MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1`

- **AÑO**: 2 dígitos (26 = 2026).
- **SECUENCIAL**: 3 dígitos (001, 002, ...).
- **ESTADO** (A1, A2, B1, C1, IFC...) reemplaza al antiguo campo VERSIÓN.
  **Cada documento registrado obtiene siempre un secuencial nuevo**
  dentro de su grupo — no hay reutilización de secuencial entre estados
  o revisiones; cada ESTADO que se registre genera su propio COD.
- El **grupo** sobre el que se calcula el siguiente secuencial es:
  UNIDAD + ÁREA + DEPARTAMENTO + TIPO DE PROYECTO + PROYECTO + FASE +
  DISCIPLINA + TIPO DOCUMENTO + AÑO (el MES no forma parte del grupo).

CLASIFICACIÓN, TIPO AI, SOLICITANTE, FECHA y OBSERVACIÓN son columnas
informativas adicionales que **no** forman parte del COD.

## 4. Registrar un documento

1. Se indica la **ruta del archivo** a incorporar.
2. El sistema **analiza el archivo** automáticamente: nombre, tamaño y
   fecha de modificación.
3. Si el archivo es un **PDF**, además se leen automáticamente sus
   **metadatos** (Título, Autor, Asunto, Palabras clave, Fecha de
   creación) con la librería `pypdf`, y se muestran en pantalla. Un PDF
   sin metadatos, dañado o cifrado simplemente no aporta sugerencias —
   el registro sigue normal, sin errores.
4. Con esa información (metadatos del PDF si existen, o nombre/fecha del
   archivo si no) el sistema **sugiere automáticamente**:
   - **TIPO DOCUMENTO** — buscando palabras clave ("informe", "acta",
     "oficio"...) en el nombre del archivo, el título, el asunto, las
     palabras clave y el texto de la primera página.
   - **AÑO / MES** — priorizando la fecha de creación del PDF sobre la
     fecha de modificación del archivo.
   - **SOLICITANTE** — a partir del Autor del PDF.
   - **FECHA** — a partir de la fecha de creación del PDF.
   - **OBSERVACIÓN** — a partir del Título o Asunto del PDF.

   Todas estas sugerencias se muestran entre corchetes `[...]`; basta con
   presionar ENTER para aceptarlas, o escribir un valor distinto para
   corregirlas.
5. UNIDAD, ÁREA, DEPARTAMENTO, TIPO DE PROYECTO, PROYECTO, FASE,
   DISCIPLINA, TIPO DOCUMENTO, ESTADO, CLASIFICACIÓN y TIPO AI se
   seleccionan **siempre desde catálogos cerrados** (no se digita texto
   libre, aunque haya una sugerencia). Si un valor no existe aún, se
   puede agregar al catálogo desde la opción "0".
6. Antes de confirmar, se elige (o se acepta la carpeta recordada de la
   última vez) la **carpeta donde se va a guardar el archivo codificado**
   — en la interfaz gráfica con el botón "Cambiar carpeta...", en la
   consola respondiendo la pregunta "Carpeta destino".
7. El sistema calcula el siguiente SECUENCIAL para el grupo, construye
   el COD, y tras confirmar guarda el archivo en la carpeta elegida,
   renombrado con su COD. **Si el archivo es un PDF, además reescribe
   internamente su propiedad "Título"** (el metadato `/Title`, visible
   en "Propiedades del documento" en cualquier lector de PDF) con el
   COD generado — el resto de metadatos originales del PDF (Autor,
   Asunto, Palabras clave, Fecha de creación) se conservan sin tocar. Si
   el archivo no es PDF, o el PDF está dañado/cifrado y no se puede
   reescribir, se copia tal cual, sin modificar metadatos (nunca se
   bloquea el registro por esto). Finalmente guarda el registro en la
   base de datos y **actualiza automáticamente la matriz Excel**.

## 5. Estructura de archivos

```
gestor_documental/
├── gui.py                 # Interfaz gráfica de escritorio (Tkinter)
├── main.py                # Menú y flujo de la aplicación de consola
├── db.py                  # Base de datos, catálogos, secuencial y código
├── excel_matriz.py        # Encabezado institucional + tabla Excel con filtros
├── pdf_metadata.py        # Lectura y reescritura de metadatos de archivos PDF
├── ajustes.py              # Recuerda la última carpeta destino elegida
├── config.py               # Catálogos semilla (editables en producción) y rutas
├── requirements.txt
├── storage/               # Archivos digitales registrados (nombrados por COD)
├── gestor_documental.db   # Se crea al ejecutar por primera vez
└── matriz_documental.xlsx # Se crea/actualiza al registrar o exportar
```

## 6. Catálogos institucionales

Los catálogos (UNIDAD, ÁREA, DEPARTAMENTO, TIPO DE PROYECTO, PROYECTO,
FASE, DISCIPLINA, TIPO DOCUMENTO, ESTADO, CLASIFICACIÓN, TIPO AI) están
precargados con valores de ejemplo razonables — **revísalos y ajústalos
a los oficiales de la institución antes de producción**, especialmente:

- `proyecto`: solo tiene el código "000" (General). Debe completarse con
  el catálogo real de proyectos.
- `estado`: los códigos A1/A2/B1/C1/IFC/IFR son un supuesto de trabajo
  (estados típicos de control documental de ingeniería); ajústalos a la
  nomenclatura oficial si es distinta.
- `fase` y `disciplina`: catálogos de ejemplo, a completar.

Se editan en `config.py` (diccionario `CATALOGOS_SEMILLA`, solo tiene
efecto antes del primer uso — ver nota abajo) o en caliente desde el
menú **"3. Gestionar catálogos"** de la consola, la pestaña
**"Catálogos"** de la interfaz gráfica, o el botón **"+"** junto a cada
campo al momento de registrar un documento.

> **Nota:** una vez que ya ejecutaste el programa y tienes documentos
> registrados, editar `CATALOGOS_SEMILLA` en `config.py` **no tiene
> efecto** — los catálogos solo se siembran la primera vez que se crea
> `gestor_documental.db`. Para agregar valores después de ese punto,
> usa siempre el menú de catálogos (consola o interfaz gráfica) o el
> botón "+"/opción "0" al registrar; nunca borres la base de datos para
> "resembrar" catálogos, porque eso borra también todos los documentos
> ya registrados.

## 7. La matriz Excel

Cada vez que se exporta, `matriz_documental.xlsx` se reconstruye por
completo desde la base de datos (fuente de verdad), con:

- Fila 1-2: encabezado institucional combinado (título y subtítulo).
- Fila 3: encabezados de columna.
- Una **Tabla nativa de Excel** sobre encabezados + datos → esto activa
  los filtros desplegables en cada columna y las bandas alternadas de
  color, igual que en el formato de referencia.
