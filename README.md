# Asistente de Carga Automática de Planillas en Excel (`proyecto_planillas`)

Aplicación de escritorio en Python con interfaz gráfica (`Tkinter`) diseñada para automatizar la transcripción de datos desde fotografías de planillas físicas hacia libros de Excel (`.xlsx`) complejos y de gran tamaño, utilizando **Visión Artificial y salida estructurada** mediante la API de **Google AI Studio (Gemini)**.

> **Nota de diseño:** El caso de uso base de este repositorio está configurado para **Certificados de Escrutinio Electoral de Tucumán** (categorías `CONCEJAL`, `INTENDENTE`, `LEGISLADOR`, `GOBERNADOR`), pero su arquitectura es **100 % adaptable a cualquier libro de Excel engorroso** (inventarios, remitos, control de asistencia, relevamientos, etc.) modificando únicamente el esquema de extracción y los identificadores de fila/columna en `src/cargador_actas.py`.

## Características principales

* **Lectura inteligente con salida estructurada (JSON estricto):** Utiliza `Pydantic` junto con el SDK oficial `google-genai` para garantizar que la IA devuelva los datos tipados y validados sin texto libre ni errores de formato.
* **Respeto estricto de la estructura del Excel:** Localiza la fila destino mediante un identificador clave (en este caso, `N° DE MESA`) y vuelca los datos sin alterar el orden original de filas, agrupamientos ni celdas combinadas.
* **Creación e inserción dinámica en hojas:**
  * Si la pestaña correspondiente a la categoría no existe, la crea clonando la estructura base y limpiando valores previos.
  * Si un código de columna (ej. lista/partido) no existe en la pestaña activa, lo inserta automáticamente en **orden numérico ascendente** solo en esa hoja, heredando estilos y ancho de columna.
* **Confirmación previa del identificador de fila:** Permite confirmar o ingresar manualmente el número de mesa antes de procesar el lote para evitar errores ante caligrafía tachada o poco legible.
* **Procesamiento en paralelo y tolerancia a fallos:** Analiza hasta 4 imágenes en simultáneo (`ThreadPoolExecutor`), incluye cronómetro en vivo, botón de detención segura con guardado parcial, botón dinámico **Reintentar** para fotos fallidas y aviso sonoro al finalizar.

## Arquitectura del repositorio

```text
proyecto_planillas/
├── src/
│   └── cargador_actas.py        # Código fuente principal (Interfaz Tkinter + IA + OpenPyXL)
├── tests/
│   └── test_logica_excel.py     # Pruebas unitarias de lógica Excel (sin consumo de API)
├── clave_api.txt                # Clave de API local del usuario (ignorado en Git)
├── requirements.txt             # Dependencias de Python
├── .gitignore                   # Exclusiones (claves, build/, dist/, *.spec, *.exe, planillas reales)
└── README.md                    # Documentación del proyecto
```

## Si no tenés Python instalado (y dependencias previas)

Si todavía no tenés Python instalado en la computadora o querés asegurarte de tener todo lo necesario **antes** de ejecutar `pip install -r requirements.txt`, seguí estos pasos según tu sistema:

### 1. Instalar Python (versión 3.10 o superior, ideal 3.11 o 3.12)

* **En Windows (10 / 11):**
  1. Descargá el instalador oficial de Python desde [python.org/downloads](https://www.python.org/downloads/).
  2. Ejecutá el instalador y, en la primera pantalla, **marcá obligatoriamente la casilla `"Add python.exe to PATH"`** antes de tocar *Install Now*.
  3. Verificá que quede seleccionada la opción **`tcl/tk and IDLE`** (necesaria para que funcione la interfaz gráfica `tkinter`).
  4. Abrí una nueva ventana de `cmd` o PowerShell y comprobá la instalación con:

     ```cmd
     python --version
     pip --version
     ```

* **En Linux (Debian / Ubuntu):**
  Instalá Python 3, `pip` y el paquete de soporte gráfico `tkinter` desde el sistema antes de usar `pip`:

  ```bash
  sudo apt update
  sudo apt install -y python3 python3-pip python3-venv python3-tk
  ```

* **En macOS:**
  Instalá Python desde [python.org](https://www.python.org/downloads/) o mediante Homebrew (`brew install python-tk`).

### 2. Dependencias previas recomendadas antes de `pip install -r requirements.txt`

* **`pip` y herramientas base actualizadas:** antes de instalar los paquetes del proyecto, conviene actualizar `pip`, `setuptools` y `wheel` para evitar fallos al compilar o descargar ruedas:

  ```cmd
  python -m pip install --upgrade pip setuptools wheel
  ```

* **Entorno virtual (opcional pero recomendado):** para mantener aisladas las librerías del proyecto en tu equipo:

  ```cmd
  python -m venv .venv
  .venv\Scripts\activate
  ```

  *(En Linux/macOS se activa con `source .venv/bin/activate`).*

* **Clave de API de Google AI Studio:** necesitás una API Key válida generada en [Google AI Studio](https://aistudio.google.com/).

## Configuración y dependencias del proyecto

### 1. Clave de API en `clave_api.txt`

1. Creá o editá el archivo **`clave_api.txt`** en la raíz de `proyecto_planillas` (o en la misma carpeta donde pongas el `.exe`).
2. Pegá adentro **únicamente tu clave de API de Google AI Studio** (en una sola línea, sin espacios ni comillas).
3. El archivo `clave_api.txt` está incluido en `.gitignore`, por lo que **no se subirá al repositorio de GitHub** y cada usuario debe poner su propia clave ahí.

*(Alternativa: también podés definir la variable de entorno `GEMINI_API_KEY` o escribir/pegar la clave directamente en el **Paso 1** de la ventana).*

### 2. Modelos de Google AI Studio utilizados

El sistema implementa una cadena de respaldo automático (`fallback`) en `analizar_imagen_acta()` para adaptarse a disponibilidad, latencia y límites de cuota:

1. `gemini-3.5-flash-lite` *(prioritario por velocidad y bajo costo)*
2. `gemini-3.8-flash`
3. `gemini-3.1-flash-lite`
4. `gemini-3.5-flash`
5. `gemini-4-hydrogen`

### 3. Instalar dependencias desde `requirements.txt`

Desde la carpeta raíz `proyecto_planillas`, ejecutá:

```cmd
pip install -r requirements.txt
```

Paquetes incluidos en `requirements.txt`:

* `google-genai` — Cliente oficial para invocar los modelos multimodales de Google AI Studio con salida estructurada.
* `openpyxl` — Lectura, clonación de pestañas, inserción de columnas y escritura de archivos `.xlsx`.
* `pillow` — Redimensionamiento y compresión JPEG de las fotos antes de enviarlas.
* `pydantic` — Validación del esquema JSON devuelto por el modelo.
* `pyinstaller` — Empaquetado opcional del script en un ejecutable único `.exe`.

## Comandos ordenados de pruebas, ejecución y compilación

Ejecutá todos los comandos desde la raíz `proyecto_planillas` (con `.venv` activado si creaste un entorno virtual):

### Opción A: Ejecutar pruebas unitarias (sin consumir cuota de API)

Valida en archivos temporales la escritura por identificador de fila sin reordenar filas, la clonación de hojas nuevas y la inserción de columnas faltantes en orden numérico:

```cmd
python -m unittest discover -s tests -v
```

### Opción B: Ejecutar directamente con Python

```cmd
python src/cargador_actas.py
```

### Opción C: Generar el ejecutable único (`.exe`) para Windows

Las carpetas `build/` y `dist/`, el archivo `.spec` y los binarios `.exe` están excluidos en `.gitignore` para no subir artefactos compilados al repositorio. Cada usuario puede generar su propio ejecutable corriendo:

```cmd
python -m PyInstaller -y -F -w --collect-all google.genai --collect-all pydantic src/cargador_actas.py
copy dist\cargador_actas.exe .
```

> **Nota:** Si copiás `cargador_actas.exe` a otra carpeta o PC, recordá llevar también `clave_api.txt` a esa misma carpeta (o cargar la clave en el **Paso 1** de la app).

## Guía rápida de uso

1. **Verificá la Clave de API (Paso 1):** Confirmá que se haya leído desde `clave_api.txt` o pegala en el campo de texto.
2. **Seleccioná el Libro Excel (Paso 2):** Elegí el archivo `.xlsx` destino. **Cerrá el archivo en Excel** antes de procesar fotos para que pueda guardarse sin bloqueos.
3. **Confirmá el N° de Mesa y adjuntá las fotos (Paso 3):**
   * Presioná **"Adjuntar Foto(s) de Mesa y Autocompletar"**.
   * Confirmá o escribí el número de mesa en el cuadro previo (o dejalo vacío para lectura automática desde cada foto).
   * Seleccioná las imágenes (se recomienda procesar en tandas de **3 a 4 fotos**).
4. **Revisá el registro:** Al terminar y sonar el aviso, revisá en el registro inferior las filas modificadas (`[FILAS MODIFICADAS PARA CHEQUEAR]`) antes de abrir el Excel.

## Cómo adaptar este proyecto a otro libro de Excel

El archivo `src/cargador_actas.py` contiene comentarios explícitos con las etiquetas `[ADAPTAR AQUÍ]`, `[ID DE FILA A LLENAR]`, `[ID DE FILA EN EXCEL]` y `[BÚSQUEDA DE FILA A LLENAR]` para guiar la adaptación a cualquier planilla:

1. **Esquema de extracción (`BaseModel` de Pydantic):**
   Adaptá las clases `VotoPartido` y `CertificadoEscrutinio` (y el `prompt` en `analizar_imagen_acta()`) a los campos que quieras leer de cada imagen.
2. **Identificador de fila:**
   En `_buscar_encabezado_mesa()`, `_parsear_mesa()` y `_buscar_fila_mesa()`, cambiá la búsqueda de `"MESA"` / `numero_mesa` por la columna clave que identifique cada fila en tu planilla (por ejemplo: `"ID"`, `"LEGAJO"`, `"CÓDIGO"`, `"DNI"`).
3. **Pestañas y columnas destino:**
   En `CategoriaElectoral`, `HOJAS_ESPERADAS`, `_resolver_hoja_destino()` y `extraer_codigo_columna()`, ajustá los nombres de pestañas, la pestaña base de clonación y el patrón `r"^\s*(\d+)\s*-"` al formato de encabezados de tu libro.