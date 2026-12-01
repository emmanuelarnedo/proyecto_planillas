# Asistente de Carga Automática de Planillas en Excel (`proyecto_planillas`)

Aplicación de escritorio en Python (`tkinter`) que lee imágenes mediante **Google GenAI** y vuelca los datos en libros `.xlsx` con **OpenPyXL**. Está pensada para planillas extensas y diseñada como **base adaptable** a otros libros o dominios modificando el código en `src/cargador_actas.py`.

---

## 1. Requisitos previos e instalación de Python

### Si no tenés Python instalado
1. Descargá **Python 3.10 o superior** (recomendado **3.11 o 3.12**) desde [python.org](https://www.python.org/downloads/).
2. En el instalador de Windows, **marcá `Add python.exe to PATH`** antes de continuar y dejá marcada la opción **`tcl/tk and IDLE`** (necesaria para `tkinter`).
3. Verificá en consola:
   ```cmd
   python --version
   ```

### Entorno virtual y dependencias
1. Creá y activá el entorno virtual `.venv` en la raíz del proyecto:
   ```cmd
   python -m venv .venv
   .venv\Scripts\activate
   ```
2. Actualizá `pip` e instalá las librerías de `requirements.txt`:
   ```cmd
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   ```
   * **`google-genai`**: cliente oficial para consultar los modelos de Google AI Studio.
   * **`openpyxl`**: lectura, creación de hojas, ordenamiento de filas por identificador, inserción de columnas y escritura en `.xlsx`.
   * **`pillow`**: redimensionamiento y compresión JPEG de imágenes antes del envío.
   * **`pydantic`**: validación estricta de la estructura JSON devuelta por el modelo.
   * **`pyinstaller`**: empaquetado opcional del script en un ejecutable `.exe`.

---

## 2. Configuración de la clave de API (`clave_api.txt`)

Cada usuario debe colocar **su propia clave de API de Google AI Studio** en el archivo **`clave_api.txt`** en la raíz del proyecto (o junto al `.exe` compilado):

```text
TU_CLAVE_DE_GOOGLE_AI_STUDIO
```

* `clave_api.txt` está excluido en `.gitignore` para no subir credenciales al repositorio.
* También se admite la variable de entorno `GEMINI_API_KEY` o cargarla directamente en el campo **1. Clave de API (Gemini)** de la interfaz.

---

## 3. Modelos de Google AI Studio utilizados

`analizar_imagen_acta` consulta los modelos de Gemini en orden de prioridad con salida JSON estructurada (`temperature=0.0` y esquema `CertificadoEscrutinio`):

1. `gemini-3.5-flash-lite`
2. `gemini-3.8-flash`
3. `gemini-3.1-flash-lite`
4. `gemini-3.5-flash`
5. `gemini-4-hydrogen`

Si un modelo devuelve error de disponibilidad, cuota o no encontrado (`404`, `503`, `429`), continúa automáticamente con el siguiente candidato.

---

## 4. Comandos ordenados de pruebas, ejecución y compilación

Ejecutá todos los comandos desde la raíz `proyecto_planillas` (con `.venv` activado):

### A. Ejecutar pruebas unitarias (sin gastar cuota de API)
```cmd
python -m unittest discover -s tests -v
```

### B. Ejecutar la aplicación desde el código fuente
```cmd
python src\cargador_actas.py
```

### C. Generar el ejecutable `.exe` con PyInstaller
Los directorios `build/` y `dist/`, el archivo `.spec` y los binarios `.exe` están ignorados en `.gitignore` para que no se suban al repositorio y cada usuario genere su propio ejecutable ejecutando:
```cmd
pyinstaller -F -w --collect-all google.genai --collect-all pydantic src\cargador_actas.py
```
El ejecutable resultante se genera en `dist\cargador_actas.exe`.

---

## 5. Comportamiento con hojas y ordenamiento de filas

* **Hojas faltantes por categoría:** si el libro `.xlsx` no contiene todavía una pestaña con el nombre de la categoría detectada (por ejemplo `CONCEJAL`, `LEGISLADOR`, `INTENDENTE` o `GOBERNADOR`), el programa crea automáticamente una hoja correspondiente a esa categoría a partir de la hoja base/plantilla e informa en el registro que la hoja no existía con ese nombre y que fue creada.
* **Ordenamiento de filas por identificador:** las filas de datos se ordenan de forma ascendente según el identificador de fila (`numero_mesa`, o el campo/columna ID que defina quien adapte el código), respetando encabezados y celdas combinadas.

---

## 6. Cómo adaptar este proyecto a otros libros de Excel

El código en `src/cargador_actas.py` incluye marcas `[ADAPTAR AQUÍ]`, `[ID DE FILA A LLENAR]`, `[ID DE FILA EN EXCEL]`, `[ORDENAMIENTO DE FILAS POR ID]` y `[BÚSQUEDA DE FILA A LLENAR]`:

* **Identificador de fila e ID:** reemplazá `numero_mesa` en `CertificadoEscrutinio` y ajustá `_buscar_encabezado_mesa`, `_parsear_mesa` y `_ordenar_filas_por_id` para usar el identificador de tu planilla (por ejemplo `ID`, `DNI`, `LEGAJO` o `N° DE MESA`).
* **Hojas y categorías:** modificá `CategoriaElectoral`, `HOJAS_ESPERADAS` y la hoja plantilla en `_resolver_hoja_destino` según las pestañas de tu libro.
* **Columnas y valores:** adaptá `VotoPartido`, `extraer_codigo_columna` y `_volcar_resultados_en_fila` a las columnas y datos de tu planilla.