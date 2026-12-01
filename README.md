# Asistente de Carga Automática de Planillas en Excel (`proyecto_planillas`)

Aplicación de escritorio en Python con interfaz gráfica (`Tkinter`) diseñada para automatizar la transcripción de datos desde fotografías de planillas físicas hacia libros de Excel (`.xlsx`) complejos y de gran tamaño, utilizando **Visión Artificial y salida estructurada** mediante la API de **Google AI Studio (Gemini)**.

> **Nota de diseño:** El caso de uso base de este repositorio está configurado para **Certificados de Escrutinio Electoral de Tucumán** (categorías `CONCEJAL`, `INTENDENTE`, `LEGISLADOR`, `GOBERNADOR`), pero su arquitectura es **100 % adaptable a cualquier libro de Excel engorroso** (inventarios, remitos, control de asistencia, relevamientos, etc.) modificando únicamente el esquema de extracción y los identificadores de fila/columna en `src/cargador_actas.py`.

---

## Características principales

* **Lectura inteligente con salida estructurada (JSON estricto):** Utiliza `Pydantic` junto con el SDK oficial `google-genai` para garantizar que la IA devuelva los datos tipados y validados sin texto libre ni errores de formato.
* **Respeto estricto de la estructura del Excel:** Localiza la fila destino mediante un identificador clave (en este caso, `N° DE MESA`) y vuelca los datos sin alterar el orden original de filas, agrupamientos ni celdas combinadas.
* **Creación e inserción dinámica en hojas:**
  * Si la pestaña correspondiente a la categoría no existe, la crea clonando la estructura base y limpiando valores previos.
  * Si un código de columna (ej. lista/partido) no existe en la pestaña activa, lo inserta automáticamente en **orden numérico ascendente** solo en esa hoja, heredando estilos y ancho de columna.
* **Confirmación previa del identificador de fila:** Permite confirmar o ingresar manualmente el número de mesa antes de procesar el lote para evitar errores ante caligrafía tachada o poco legible.
* **Procesamiento en paralelo y tolerancia a fallos:** Analiza hasta 4 imágenes en simultáneo (`ThreadPoolExecutor`), incluye cronómetro en vivo, botón de detención segura con guardado parcial, botón dinámico **Reintentar** para fotos fallidas y aviso sonoro al finalizar.

---

## Arquitectura del repositorio

```text
proyecto_planillas/
├── src/
│   └── cargador_actas.py        # Código fuente principal (Interfaz Tkinter + IA + OpenPyXL)
├── tests/
│   ├── generar_excel_prueba.py  # Script auxiliar para generar planillas de prueba
│   └── datos_ejemplo/           # Carpeta local para pruebas (ignorada en Git)
├── clave_api.txt.example        # Plantilla de ejemplo para la API Key
├── requirements.txt             # Dependencias de Python
├── .gitignore                   # Exclusiones de seguridad (claves, .exe, planillas reales)
└── README.md                    # Documentación del proyecto
```

---

## Requisitos previos e instalación

### 1. Entorno base
* **Sistema operativo:** Windows 10 / 11 (compatible también con Linux y macOS ejecutando desde Python).
* **Python:** **Versión 3.10 o superior** (recomendado Python 3.11 o 3.12).
  * *Importante en Windows:* Durante la instalación de Python, marcar la casilla **"Add Python to PATH"** y asegurarse de mantener activada la opción **"tcl/tk and IDLE"** (necesaria para `tkinter`).
* **Clave de API de Google AI Studio:** Obtener una API Key desde [Google AI Studio](https://aistudio.google.com/).

### 2. Modelos de Google AI Studio utilizados
El sistema implementa una cadena de respaldo automático (`fallback`) en `analizar_imagen_acta()` para garantizar disponibilidad y velocidad ante límites de cuota (`429`) o saturación (`503`):
1. `gemini-3.5-flash-lite` *(prioritario por velocidad y bajo costo)*
2. `gemini-3.8-flash`
3. `gemini-3.1-flash-lite`
4. `gemini-3.5-flash`
5. `gemini-4-hydrogen`

### 3. Configuración de la clave de API (`clave_api.txt`)
1. Copiá o renombrá el archivo `clave_api.txt.example` a **`clave_api.txt`** en la raíz del proyecto (o en la misma carpeta donde ubiques el ejecutable `.exe`).
2. Abrí `clave_api.txt` y pegá únicamente tu clave de Google AI Studio (sin espacios ni comillas).
3. *(Alternativa)* También podés definir la variable de entorno `GEMINI_API_KEY` o pegarla directamente en el **Paso 1** de la interfaz gráfica al abrir el programa.

### 4. Instalación de dependencias
Abrí una terminal (`cmd` o PowerShell) dentro de la carpeta `proyecto_planillas` y ejecutá:

```bash
pip install -r requirements.txt
```

Las dependencias incluidas en `requirements.txt` son:
* `google-genai` — Comunicación con los modelos multimodales de Google AI Studio.
* `openpyxl` — Manipulación de libros `.xlsx`, estilos, clonación de pestañas e inserción de columnas.
* `pillow` — Optimización y redimensionamiento JPEG de imágenes antes del envío a la API.
* `pydantic` — Validación del esquema de datos estructurado.
* `pyinstaller` — Empaquetado opcional en un ejecutable único (`.exe`).

---

## Ejecución y compilación

### Opción A: Ejecutar directamente con Python
Desde la raíz de `proyecto_planillas`:

```bash
python src/cargador_actas.py
```

### Opción B: Compilar a ejecutable único (`.exe`) para Windows
Para distribuir el programa en una PC sin necesidad de abrir la consola cada vez:

```cmd
cd proyecto_planillas
python -m PyInstaller -y -F -w --collect-all google.genai --collect-all pydantic src/cargador_actas.py
copy dist\cargador_actas.exe .
```

> **Nota:** Si movés `cargador_actas.exe` al Escritorio o a otra carpeta, recordá llevar también el archivo `clave_api.txt` a esa misma ubicación (o ingresar la clave manualmente en la ventana).

---

## Guía rápida de uso

1. **Verificá la Clave de API (Paso 1):** Confirmá que se haya cargado automáticamente desde `clave_api.txt` o pegala en el campo correspondiente.
2. **Seleccioná el Libro Excel (Paso 2):** Elegí el archivo `.xlsx` destino. **Asegurate de tener el archivo cerrado en Excel** antes de procesar fotos para evitar errores de permisos al guardar.
3. **Confirmá el N° de Mesa y adjuntá las fotos (Paso 3):**
   * Presioná **"Adjuntar Foto(s) de Mesa y Autocompletar"**.
   * Confirmá o escribí el número de mesa en el cuadro previo (o dejalo vacío para detección automática por imagen).
   * Seleccioná las imágenes (se recomienda procesar en tandas de **3 a 4 fotos**).
4. **Revisá el registro:** Al escuchar la alerta sonora de finalización, verificá en el panel inferior las filas modificadas (`[FILAS MODIFICADAS PARA CHEQUEAR]`) antes de abrir el Excel.

---

## Cómo adaptar este proyecto a otro libro de Excel

Si querés reutilizar esta base para automatizar otro tipo de planilla masiva (por ejemplo: carga de remitos por código de producto, planillas de stock, relevamientos técnicos o actas administrativas), solo necesitás ajustar tres secciones dentro de `src/cargador_actas.py`:

1. **Definir los campos a extraer (`BaseModel` de Pydantic):**
   Modificá las clases `VotoPartido` y `CertificadoEscrutinio` para describir los campos de tu documento (por ejemplo: `codigo_articulo`, `cantidad`, `numero_remito`, `deposito`) y actualizá el `prompt` dentro de `analizar_imagen_acta()`.
2. **Cambiar el identificador de búsqueda de fila:**
   En `_buscar_encabezado_mesa()` y `aplicar_en_workbook()`, reemplazá la búsqueda de `"MESA"` / `numero_mesa` por la columna clave de tu planilla (por ejemplo: `"LEGAJO"`, `"ID"`, `"CÓDIGO"`, `"DNI"`).
3. **Ajustar el mapeo de columnas destino:**
   En `extraer_codigo_columna()` y `mapear_columnas_partidos()`, adaptá la expresión regular `r"^\s*(\d+)\s*-"` al formato de los encabezados de tus columnas (por código numérico, texto exacto o prefijo).
```

*(Recordá también actualizar la línea `archivo_clave = base_dir / "api_key.txt"` en `src/cargador_actas.py` para que busque `clave_api.txt` como prioridad).* ¿Querés que te pase ahora los scripts sugeridos para la carpeta `tests/` (`generar_excel_prueba.py` y los tests unitarios)?