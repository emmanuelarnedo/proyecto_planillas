from concurrent.futures import ThreadPoolExecutor, as_completed
from copy import copy
import io
import os
import re
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Callable, Literal
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk

from google import genai
from google.genai import types
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from PIL import Image
from pydantic import BaseModel, Field

if os.name == "nt":
    import winsound


# ==============================================================================
# CONFIGURACIÓN GENERAL Y CONSTANTES DE DOMINIO
# [ADAPTAR AQUÍ]:
# - Cambiá MENSAJE_BIENVENIDA por el texto inicial que quieras mostrar.
# - Cambiá CategoriaElectoral y HOJAS_ESPERADAS si tu Excel usa otras
#   pestañas (por ejemplo: ("ENERO", "FEBRERO") o ("SUCURSAL_NORTE", ...)).
# ==============================================================================
MENSAJE_BIENVENIDA = "Listo para cargar planillas. Seleccioná clave, Excel y fotos."
CategoriaElectoral = Literal["GOBERNADOR", "LEGISLADOR", "INTENDENTE", "CONCEJAL"]
HOJAS_ESPERADAS = ("CONCEJAL", "INTENDENTE", "LEGISLADOR", "GOBERNADOR")

FUENTE_UI = "Segoe UI"
TEXTO_BTN_FOTOS = "Adjuntar Foto(s) de Mesa y Autocompletar"
TEXTO_BTN_DETENER = "Detener y guardar avance"
PATRON_NO_DIGITOS = r"[^\d]"
PAD_SECCION_X = 14
PAD_SECCION_Y = 6


def reproducir_alerta_suave():
    """Emite un aviso sonoro suave al finalizar sin bloquear la interfaz."""
    def _sonar():
        try:
            if os.name == "nt":
                winsound.Beep(523, 130)
                time.sleep(0.06)
                winsound.Beep(659, 170)
            elif sys.platform == "darwin":
                subprocess.Popen(
                    ["afplay", "/System/Library/Sounds/Glass.aiff"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
            elif sys.platform.startswith("linux"):
                subprocess.Popen(
                    ["canberra-gtk-play", "-i", "complete"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
        except Exception:
            pass

    threading.Thread(target=_sonar, daemon=True).start()


def formatear_cronometro(segundos: float) -> str:
    total_decimas = max(0, int(segundos * 10))
    decimas = total_decimas % 10
    total_seg = total_decimas // 10
    minutos = total_seg // 60
    seg = total_seg % 60
    return f"{minutos:02d}:{seg:02d}.{decimas}"


# ==============================================================================
# 1. ESQUEMA DE DATOS ESTRICTO PARA LA IA (JSON / PYDANTIC)
# [ADAPTAR AQUÍ]:
# Si adaptás el programa a otro tipo de planilla (remitos, stock, asistencia,
# etc.), modificá estos modelos Pydantic para reflejar:
# 1) Qué hoja/categoría identifica la imagen o documento.
# 2) Cuál es el identificador de fila a llenar (ej. numero_mesa -> codigo_item,
#    legajo, dni, nro_remito).
# 3) Qué columnas/valores se extraen y se vuelcan por fila.
# ==============================================================================
class VotoPartido(BaseModel):
    codigo_lista: int = Field(
        description="Número o código de lista del partido (ej. 830, 831, 929)"
    )
    nombre_partido: str = Field(
        description="Nombre del partido tal como figura en la planilla"
    )
    votos: int = Field(
        description="Cantidad de votos manuscritos en la columna VOTOS OBTENIDOS. Si está vacío o con guion, poner 0"
    )


class CertificadoEscrutinio(BaseModel):
    categoria: CategoriaElectoral = Field(
        description=(
            "Categoría electoral en mayúsculas que figura en el título de la planilla: "
            "GOBERNADOR, LEGISLADOR, INTENDENTE o CONCEJAL"
        )
    )
    # [ID DE FILA A LLENAR]: este campo identifica qué fila del Excel se va a completar.
    numero_mesa: int = Field(
        description="Número de mesa manuscrito o impreso (ej. 1878)"
    )
    escuela: str = Field(
        default="", description="Nombre de la escuela si es legible"
    )
    total_votantes: int | None = Field(
        default=None, description="Cantidad de ciudadanos que han votado"
    )
    total_sobres: int | None = Field(
        default=None, description="Cantidad de sobres utilizados en la urna"
    )
    votos_blanco: int | None = Field(
        default=None, description="Cantidad de votos en blanco"
    )
    votos_nulos: int | None = Field(
        default=None, description="Cantidad de votos nulos"
    )
    resultados: list[VotoPartido] = Field(
        description="Lista de todos los partidos de la tabla con sus votos"
    )


# ==============================================================================
# 2. PREPROCESAMIENTO DE IMAGEN, LECTURA CON IA Y ESCRITURA EN EXCEL
# ==============================================================================
def preparar_imagen_jpeg(ruta_imagen: str, max_lado: int = 1280) -> bytes:
    """Convierte y redimensiona la imagen para agilizar subida y lectura."""
    # [ADAPTAR AQUÍ]: subí max_lado (ej. 1600) o quality si los textos/números
    # de tu planilla son muy pequeños y requieren mayor detalle visual.
    with Image.open(ruta_imagen) as img:
        img = img.convert("RGB")
        ancho, alto = img.size
        mayor = max(ancho, alto)
        if mayor > max_lado:
            escala = max_lado / mayor
            nuevo_tam = (max(1, int(ancho * escala)), max(1, int(alto * escala)))
            img = img.resize(nuevo_tam, Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=75, optimize=True)
        return buf.getvalue()


def _es_error_reintentable_modelo(exc: Exception) -> bool:
    texto_err = str(exc)
    codigos = ("404", "NOT_FOUND", "503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED")
    return any(codigo in texto_err for codigo in codigos)


def analizar_imagen_acta(
    client: genai.Client, ruta_imagen: str, mesa_forzada: int | None = None
) -> CertificadoEscrutinio:
    """Envía la foto redimensionada a Gemini Vision probando modelos rápidos hasta Hydrogen."""
    img_bytes = preparar_imagen_jpeg(ruta_imagen)

    # [ID DE FILA MANUAL]: si el usuario confirmó/ingresó el identificador previamente,
    # se le indica al modelo que use ese valor exacto y luego se reafirma en `datos`.
    instruccion_mesa = (
        f"2. El número de MESA ya fue verificado manualmente: usá exactamente {mesa_forzada}.\n"
        if mesa_forzada is not None
        else "2. El número de MESA.\n"
    )

    # [ADAPTAR AQUÍ]: ajustá el prompt y el esquema response_schema si extraés
    # otro tipo de planilla o formulario.
    prompt = (
        "Analizá esta foto de un Certificado de Escrutinio Electoral de Tucumán. "
        "Extraé con máxima precisión:\n"
        "1. La categoría electoral en mayúsculas del título de la planilla "
        "(debe ser exactamente GOBERNADOR, LEGISLADOR, INTENDENTE o CONCEJAL).\n"
        f"{instruccion_mesa}"
        "3. Para cada fila de partido político, su código numérico de lista y el número manuscrito en 'VOTOS OBTENIDOS'. "
        "Si el casillero de votos de un partido está vacío, tachado o tiene una raya, asigná 0. "
        "No confundas los números de la columna de votos con la columna 'EN LETRAS' ni con firmas al pie."
    )

    # [ADAPTAR AQUÍ]: orden de fallback de modelos de Google AI Studio.
    modelos_candidatos = [
        "gemini-3.5-flash-lite",
        "gemini-3.8-flash",
        "gemini-3.1-flash-lite",
        "gemini-3.5-flash",
        "gemini-4-hydrogen",
    ]

    ultimo_error: Exception | None = None
    for modelo in modelos_candidatos:
        try:
            response = client.models.generate_content(
                model=modelo,
                contents=[
                    types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"),
                    prompt,
                ],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=CertificadoEscrutinio,
                    temperature=0.0,
                ),
            )
            datos = CertificadoEscrutinio.model_validate_json(response.text)
            if mesa_forzada is not None:
                datos.numero_mesa = mesa_forzada
            return datos
        except Exception as e:
            ultimo_error = e
            if _es_error_reintentable_modelo(e):
                continue
            raise

    assert ultimo_error is not None
    raise ultimo_error


def inspeccionar_hojas_excel(ruta_excel: str) -> list[str]:
    """Devuelve los nombres de hojas del libro de forma segura."""
    wb = openpyxl.load_workbook(ruta_excel, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def extraer_codigo_columna(header_val) -> int | None:
    """Extrae el código numérico inicial de un encabezado como '830 - Frente de todos...'."""
    # [ADAPTAR AQUÍ]: si en tu Excel los encabezados de columna no empiezan con
    # '<numero> - ...', cambiá esta expresión regular o la lógica de mapeo.
    if header_val is None:
        return None
    match = re.match(r"^\s*(\d+)\s*-", str(header_val))
    return int(match.group(1)) if match else None


def obtener_hoja_categoria(wb: openpyxl.Workbook, categoria: str):
    """Busca la hoja correspondiente a la categoría (ej. CONCEJAL, INTENDENTE, LEGISLADOR, GOBERNADOR)."""
    objetivo = categoria.strip().upper()
    for nombre_hoja in wb.sheetnames:
        if nombre_hoja.strip().upper() == objetivo:
            return wb[nombre_hoja]
    return None


def _buscar_encabezado_mesa(ws) -> tuple[int | None, int | None]:
    """Localiza fila y columna del identificador de fila (por defecto 'MESA')."""
    # [ID DE FILA EN EXCEL]: si tu planilla identifica cada fila con 'ID',
    # 'LEGAJO', 'DNI', 'CÓDIGO' o 'MESA', ajustá el rango de búsqueda y el
    # texto buscado aquí.
    for r in range(1, 20):
        for c in range(1, 10):
            val = str(ws.cell(r, c).value or "").strip().upper()
            if "MESA" in val:
                return r, c
    return None, None


def _parsear_mesa(val_mesa) -> int | None:
    """Convierte el identificador de fila de la celda a entero para comparar y ordenar."""
    # [ID DE FILA EN EXCEL]: si tu identificador de fila es alfanumérico o tiene
    # otro formato (ID, DNI, legajo), adaptá esta función para devolver la clave
    # de ordenamiento/comparación correspondiente.
    if val_mesa is None:
        return None
    try:
        return int(float(str(val_mesa).strip()))
    except ValueError:
        return None


def _copiar_estilo_celda(origen, destino):
    if origen and origen.has_style:
        destino.font = copy(origen.font)
        destino.fill = copy(origen.fill)
        destino.border = copy(origen.border)
        destino.alignment = copy(origen.alignment)
        destino.number_format = origen.number_format


def _ordenar_filas_por_id(ws, fila_encabezados: int, col_id: int) -> None:
    """Ordena las filas de datos de forma ascendente según el identificador de fila (numero_mesa / ID)."""
    # [ORDENAMIENTO DE FILAS POR ID]: ordena el bloque de filas de datos por el
    # identificador numérico de fila (ej. número de mesa o ID) sin alterar el
    # encabezado ni tocar celdas combinadas (MergedCell).
    inicio_fila = fila_encabezados + 1
    fin_fila = ws.max_row
    if fin_fila <= inicio_fila:
        return

    filas_con_id: list[tuple[int, int, list[tuple[object, object]]]] = []
    filas_sin_id: list[tuple[int, list[tuple[object, object]]]] = []

    for r in range(inicio_fila, fin_fila + 1):
        snapshot = [
            (ws.cell(r, c).value, ws.cell(r, c))
            for c in range(1, ws.max_column + 1)
        ]
        id_val = _parsear_mesa(ws.cell(r, col_id).value)
        if id_val is not None:
            filas_con_id.append((id_val, r, snapshot))
        else:
            filas_sin_id.append((r, snapshot))

    if not filas_con_id:
        return

    filas_con_id.sort(key=lambda item: (item[0], item[1]))
    filas_ordenadas = [snap for _, _, snap in filas_con_id] + [
        snap for _, snap in filas_sin_id
    ]

    for offset, snapshot in enumerate(filas_ordenadas):
        fila_actual = inicio_fila + offset
        for c, (valor, celda_orig) in enumerate(snapshot, start=1):
            celda_dest = ws.cell(fila_actual, c)
            if not isinstance(celda_dest, MergedCell):
                celda_dest.value = valor
                if not isinstance(celda_orig, MergedCell):
                    _copiar_estilo_celda(celda_orig, celda_dest)


def clonar_hoja_desde_base(
    wb: openpyxl.Workbook, ws_base, nombre_nueva_hoja: str
):
    """Copia estructura, encabezados e identificadores de ws_base limpiando votos previos."""
    ws_nueva = wb.copy_worksheet(ws_base)
    ws_nueva.title = nombre_nueva_hoja

    fila_enc, col_mesa = _buscar_encabezado_mesa(ws_nueva)
    if fila_enc and col_mesa:
        for c in range(col_mesa + 1, ws_nueva.max_column + 1):
            for r in range(fila_enc + 1, ws_nueva.max_row + 1):
                celda_voto = ws_nueva.cell(r, c)
                if not isinstance(celda_voto, MergedCell):
                    celda_voto.value = None
        _ordenar_filas_por_id(ws_nueva, fila_enc, col_mesa)

    return ws_nueva


def mapear_columnas_partidos(ws, fila_enc: int, col_mesa: int) -> dict[int, int]:
    """Mapea los códigos de lista existentes en los encabezados de la hoja."""
    mapa: dict[int, int] = {}
    for c in range(col_mesa + 1, ws.max_column + 1):
        codigo = extraer_codigo_columna(ws.cell(fila_enc, c).value)
        if codigo is not None:
            mapa[codigo] = c
    return mapa


def _calcular_posicion_insercion(
    columnas_actuales: list[tuple[int, int]], col_mesa: int, codigo_nuevo: int
) -> int:
    for cod_ex, col_ex in columnas_actuales:
        if codigo_nuevo < cod_ex:
            return col_ex
    if columnas_actuales:
        return columnas_actuales[-1][1] + 1
    return col_mesa + 1


def _aplicar_formato_columna_insertada(
    ws,
    fila_enc: int,
    col_mesa: int,
    pos_insercion_col: int,
    col_ref: int | None,
    codigo_nuevo: int,
    nombre_partido: str,
) -> None:
    enc_ref = ws.cell(fila_enc, col_ref) if col_ref else ws.cell(fila_enc, col_mesa)
    cel_enc = ws.cell(fila_enc, pos_insercion_col)
    if not isinstance(cel_enc, MergedCell):
        _copiar_estilo_celda(enc_ref, cel_enc)
        nombre_limpio = nombre_partido.strip()
        cel_enc.value = (
            f"{codigo_nuevo} - {nombre_limpio}" if nombre_limpio else str(codigo_nuevo)
        )

    for r in range(fila_enc + 1, ws.max_row + 1):
        cel_v = ws.cell(r, pos_insercion_col)
        if not isinstance(cel_v, MergedCell):
            cel_v.value = None
            if col_ref:
                _copiar_estilo_celda(ws.cell(r, col_ref), cel_v)

    if col_ref:
        letra_ref = get_column_letter(col_ref)
        letra_nueva = get_column_letter(pos_insercion_col)
        ancho_ref = ws.column_dimensions[letra_ref].width
        if ancho_ref:
            ws.column_dimensions[letra_nueva].width = ancho_ref


def _insertar_columna_partido_en_orden(
    ws,
    fila_enc: int,
    col_mesa: int,
    codigo_nuevo: int,
    nombre_partido: str,
) -> int:
    """Inserta una columna nueva para codigo_nuevo en orden numérico dentro de ws."""
    columnas_actuales = sorted(
        mapear_columnas_partidos(ws, fila_enc, col_mesa).items(),
        key=lambda par: par[0],
    )
    pos_insercion_col = _calcular_posicion_insercion(
        columnas_actuales, col_mesa, codigo_nuevo
    )

    if pos_insercion_col <= ws.max_column:
        ws.insert_cols(pos_insercion_col, amount=1)

    col_ref = None
    if columnas_actuales:
        col_ref = columnas_actuales[0][1]
        if col_ref >= pos_insercion_col:
            col_ref += 1

    _aplicar_formato_columna_insertada(
        ws, fila_enc, col_mesa, pos_insercion_col, col_ref, codigo_nuevo, nombre_partido
    )
    return pos_insercion_col


def asegurar_columnas_partidos_en_hoja(
    ws,
    fila_enc: int,
    col_mesa: int,
    resultados: list[VotoPartido],
    emit_log: Callable[[str], None] | None = None,
) -> tuple[dict[int, int], list[str]]:
    """Garantiza que los códigos de partidos de esta planilla existan en orden numérico solo en ws."""
    # [ADAPTAR AQUÍ]: si no querés que se agreguen columnas nuevas automáticamente
    # en otro libro, podés omitir la inserción y devolver solo `mapear_columnas_partidos`.
    mapa = mapear_columnas_partidos(ws, fila_enc, col_mesa)
    insertadas: list[str] = []

    vistos: set[int] = set()
    for item in resultados:
        cod = item.codigo_lista
        if cod in vistos or cod in mapa:
            continue
        vistos.add(cod)
        _insertar_columna_partido_en_orden(ws, fila_enc, col_mesa, cod, item.nombre_partido)
        mapa = mapear_columnas_partidos(ws, fila_enc, col_mesa)
        etiqueta = (
            f"{cod} - {item.nombre_partido.strip()}" if item.nombre_partido.strip() else str(cod)
        )
        insertadas.append(etiqueta)

    if insertadas and emit_log:
        emit_log(
            f"   [COLUMNAS INSERTADAS] Solo en hoja '{ws.title}' se agregaron en orden numérico: {', '.join(insertadas)}."
        )

    return mapa, insertadas


def _resolver_hoja_destino(
    wb: openpyxl.Workbook,
    categoria_limpia: str,
    emit_log: Callable[[str], None] | None,
):
    ws = obtener_hoja_categoria(wb, categoria_limpia)
    if ws is not None:
        return ws, False, None

    # [ADAPTAR AQUÍ]: cambiá "CONCEJAL" por el nombre de la pestaña plantilla
    # de tu libro si la hoja de categoría todavía no existe.
    ws_base = obtener_hoja_categoria(wb, "CONCEJAL")
    if ws_base is None and wb.sheetnames:
        ws_base = wb[wb.sheetnames[0]]
    if ws_base is None:
        return (
            None,
            False,
            f"No existe la hoja '{categoria_limpia}' ni una hoja base para copiar.",
        )

    ws_creada = clonar_hoja_desde_base(wb, ws_base, categoria_limpia)
    if emit_log:
        emit_log(
            f"   [HOJA CREADA] El libro no tenía una hoja con el nombre '{categoria_limpia}'; "
            f"se creó una hoja correspondiente a '{categoria_limpia}' a partir de '{ws_base.title}'."
        )
    return ws_creada, True, None


def _buscar_fila_mesa(ws, fila_encabezados: int, col_mesa: int, numero_mesa: int) -> int | None:
    # [BÚSQUEDA DE FILA A LLENAR]: recorre las filas de datos hasta encontrar la
    # fila cuyo identificador (número de mesa / ID) coincide con el extraído/confirmado.
    for r in range(fila_encabezados + 1, ws.max_row + 1):
        num_mesa_fila = _parsear_mesa(ws.cell(r, col_mesa).value)
        if num_mesa_fila is not None and num_mesa_fila == numero_mesa:
            return r
    return None


def _volcar_resultados_en_fila(
    ws, fila_destino: int, mapa_columnas: dict[int, int], resultados: list[VotoPartido]
) -> tuple[list[str], list[str]]:
    modificaciones: list[str] = []
    no_encontrados: list[str] = []

    for item in resultados:
        col_dest = mapa_columnas.get(item.codigo_lista)
        if col_dest:
            celda_dest = ws.cell(fila_destino, col_dest)
            if not isinstance(celda_dest, MergedCell):
                celda_dest.value = item.votos
                modificaciones.append(f"L{item.codigo_lista}={item.votos}")
        elif item.votos > 0:
            no_encontrados.append(f"{item.codigo_lista} ({item.votos} votos)")

    return modificaciones, no_encontrados


def aplicar_en_workbook(
    wb: openpyxl.Workbook,
    datos: CertificadoEscrutinio,
    emit_log: Callable[[str], None] | None = None,
) -> tuple[bool, str, dict | None]:
    """Aplica los datos sobre un Workbook abierto ordenando filas por identificador."""
    categoria_limpia = datos.categoria.strip().upper()
    ws, hoja_creada, error_hoja = _resolver_hoja_destino(wb, categoria_limpia, emit_log)
    if ws is None:
        return False, error_hoja or "No se pudo resolver la hoja destino.", None

    fila_encabezados, col_mesa = _buscar_encabezado_mesa(ws)
    if not fila_encabezados or not col_mesa:
        return (
            False,
            f"Hoja {ws.title}: No se encontró la columna 'N° DE MESA'.",
            None,
        )

    _ordenar_filas_por_id(ws, fila_encabezados, col_mesa)

    mapa_columnas, cols_insertadas = asegurar_columnas_partidos_en_hoja(
        ws, fila_encabezados, col_mesa, datos.resultados, emit_log=emit_log
    )

    fila_destino = _buscar_fila_mesa(ws, fila_encabezados, col_mesa, datos.numero_mesa)
    if fila_destino is None:
        return (
            False,
            f"Hoja {ws.title}: La Mesa N° {datos.numero_mesa} no existe en esta pestaña.",
            None,
        )

    modificaciones, no_encontrados = _volcar_resultados_en_fila(
        ws, fila_destino, mapa_columnas, datos.resultados
    )
    if not modificaciones:
        return (
            False,
            f"Hoja {ws.title} | Mesa {datos.numero_mesa} (Fila {fila_destino}): Ningún código de partido coincidió. "
            f"Listas detectadas con votos: {', '.join(no_encontrados)}",
            None,
        )

    if emit_log:
        emit_log(
            f"   [FILA MODIFICADA] Hoja '{ws.title}' | Mesa {datos.numero_mesa} -> Fila {fila_destino} "
            f"({len(modificaciones)} columnas: {', '.join(modificaciones)})"
        )

    resumen = (
        f"Hoja {ws.title} -> Mesa {datos.numero_mesa} -> Fila {fila_destino}: "
        f"{len(modificaciones)} columnas modificadas ({', '.join(modificaciones)})."
    )
    if no_encontrados:
        resumen += (
            f"\n   [Aviso] Listas con votos que no figuran en {ws.title}: "
            f"{', '.join(no_encontrados)}"
        )

    info_fila = {
        "hoja": ws.title,
        "mesa": datos.numero_mesa,
        "fila": fila_destino,
        "columnas": modificaciones,
        "columnas_insertadas": cols_insertadas,
        "hoja_creada": hoja_creada,
    }
    return True, resumen, info_fila


# ==============================================================================
# 3. INTERFAZ GRÁFICA INTERACTIVA (TKINTER)
# ==============================================================================
class AppEscrutinio:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Asistente de Planillas Electorales")
        self.root.geometry("780x670")
        self.root.minsize(720, 600)
        self.root.configure(bg="#f4f6f9")

        self.ruta_excel = tk.StringVar(value="")
        self.api_key = tk.StringVar(value=self._cargar_api_key_inicial())
        # [ID DE FILA MANUAL EN UI]: almacena el identificador ingresado/confirmado
        # antes de procesar el lote; si queda vacío, se lee automáticamente por documento.
        self.mesa_manual = tk.StringVar(value="")
        self.mostrar_clave = tk.BooleanVar(value=False)
        self.evento_detener = threading.Event()
        self.fotos_fallidas: list[str] = []
        self._mesa_lote_actual: int | None = None
        self._generacion_lote = 0
        self._cronometro_activo = False
        self._inicio_crono = 0.0
        self._cronometro_job: str | None = None

        self._configurar_estilos()
        self._construir_ui()
        self._mostrar_mensaje_bienvenida()

    def _cargar_api_key_inicial(self) -> str:
        """Carga la API Key desde entorno o desde clave_api.txt / api_key.txt."""
        env_key = os.environ.get("GEMINI_API_KEY", "").strip()
        if env_key:
            return env_key

        if getattr(sys, "frozen", False):
            base_dir = Path(sys.executable).resolve().parent
        else:
            raiz_repo = Path(__file__).resolve().parent.parent
            carpeta_script = Path(__file__).resolve().parent
            tiene_en_raiz = (raiz_repo / "clave_api.txt").exists() or (
                raiz_repo / "api_key.txt"
            ).exists()
            base_dir = raiz_repo if tiene_en_raiz else carpeta_script

        for nombre_archivo in ("clave_api.txt", "api_key.txt"):
            archivo_clave = base_dir / nombre_archivo
            if archivo_clave.exists():
                try:
                    contenido = archivo_clave.read_text(encoding="utf-8").strip()
                    if contenido:
                        return contenido
                except OSError:
                    return ""
        return ""

    def _configurar_estilos(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

    def _construir_ui(self):
        header = tk.Frame(self.root, bg="#1e293b", padx=16, pady=12)
        header.pack(fill="x")

        title_box = tk.Frame(header, bg="#1e293b")
        title_box.pack(side="left", fill="x", expand=True)

        tk.Label(
            title_box,
            text="Carga Automática de Planillas Electorales",
            bg="#1e293b",
            fg="#ffffff",
            font=(FUENTE_UI, 13, "bold"),
            anchor="w",
        ).pack(fill="x")

        tk.Label(
            title_box,
            text="Completa por número de mesa y ordena filas por identificador",
            bg="#1e293b",
            fg="#cbd5e1",
            font=(FUENTE_UI, 9),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        right_hdr = tk.Frame(header, bg="#1e293b")
        right_hdr.pack(side="right")

        self.lbl_crono = tk.Label(
            right_hdr,
            text="⏱ 00:00.0",
            bg="#0f172a",
            fg="#38bdf8",
            font=("Consolas", 10, "bold"),
            padx=10,
            pady=4,
        )
        self.lbl_crono.pack(side="left", padx=(0, 8))

        self.btn_recargar = tk.Button(
            right_hdr,
            text="↻ Recargar",
            command=self.recargar_ventana,
            bg="#334155",
            activebackground="#475569",
            fg="#ffffff",
            activeforeground="#ffffff",
            font=(FUENTE_UI, 9, "bold"),
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_recargar.pack(side="left", padx=(0, 8))

        self.lbl_badge = tk.Label(
            right_hdr,
            text="● Listo",
            bg="#0f766e",
            fg="#ffffff",
            font=(FUENTE_UI, 9, "bold"),
            padx=10,
            pady=4,
        )
        self.lbl_badge.pack(side="left")

        frame_api = tk.LabelFrame(
            self.root,
            text="1. Clave de API (Gemini)",
            bg="#ffffff",
            fg="#0f172a",
            font=(FUENTE_UI, 9, "bold"),
            padx=12,
            pady=8,
        )
        frame_api.pack(fill="x", padx=PAD_SECCION_X, pady=PAD_SECCION_Y)

        self.entry_api = tk.Entry(
            frame_api,
            textvariable=self.api_key,
            show="*",
            width=54,
            font=("Consolas", 9),
            relief="solid",
            bd=1,
        )
        self.entry_api.pack(side="left", padx=(0, 8), ipady=3)

        tk.Button(
            frame_api,
            text="Mostrar",
            command=self._toggle_clave,
            bg="#e2e8f0",
            fg="#0f172a",
            font=(FUENTE_UI, 8, "bold"),
            relief="flat",
            padx=8,
            pady=3,
            cursor="hand2",
        ).pack(side="left")

        tk.Label(
            frame_api,
            text="Se conserva al recargar",
            bg="#ffffff",
            fg="#64748b",
            font=(FUENTE_UI, 8),
        ).pack(side="right")

        frame_excel = tk.LabelFrame(
            self.root,
            text="2. Libro único de Excel (.xlsx)",
            bg="#ffffff",
            fg="#0f172a",
            font=(FUENTE_UI, 9, "bold"),
            padx=12,
            pady=8,
        )
        frame_excel.pack(fill="x", padx=PAD_SECCION_X, pady=PAD_SECCION_Y)

        fila_excel_top = tk.Frame(frame_excel, bg="#ffffff")
        fila_excel_top.pack(fill="x")

        tk.Button(
            fila_excel_top,
            text="Seleccionar Libro Excel",
            command=self.seleccionar_excel,
            bg="#1d4ed8",
            activebackground="#1e40af",
            fg="white",
            activeforeground="white",
            font=(FUENTE_UI, 9, "bold"),
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
        ).pack(side="left")

        self.lbl_excel = tk.Label(
            fila_excel_top,
            text="Ningún libro seleccionado",
            bg="#ffffff",
            fg="#64748b",
            font=(FUENTE_UI, 9),
            anchor="w",
        )
        self.lbl_excel.pack(side="left", padx=10, fill="x", expand=True)

        self.btn_abrir_carpeta = tk.Button(
            fila_excel_top,
            text="Abrir carpeta",
            command=self.abrir_carpeta_excel,
            bg="#f1f5f9",
            fg="#334155",
            font=(FUENTE_UI, 8, "bold"),
            relief="flat",
            padx=8,
            pady=4,
            state="disabled",
            cursor="hand2",
        )
        self.btn_abrir_carpeta.pack(side="right")

        self.lbl_hojas = tk.Label(
            frame_excel,
            text="Hojas detectadas: —",
            bg="#ffffff",
            fg="#475569",
            font=(FUENTE_UI, 8),
            anchor="w",
        )
        self.lbl_hojas.pack(fill="x", pady=(6, 0))

        frame_fotos = tk.LabelFrame(
            self.root,
            text="3. Cargar fotos de actas / certificados",
            bg="#ffffff",
            fg="#0f172a",
            font=(FUENTE_UI, 9, "bold"),
            padx=12,
            pady=10,
        )
        frame_fotos.pack(fill="x", padx=PAD_SECCION_X, pady=PAD_SECCION_Y)

        mesa_row = tk.Frame(frame_fotos, bg="#ffffff")
        mesa_row.pack(fill="x", pady=(0, 8))

        tk.Label(
            mesa_row,
            text="N° de mesa:",
            bg="#ffffff",
            fg="#0f172a",
            font=(FUENTE_UI, 9, "bold"),
        ).pack(side="left")

        self.entry_mesa = tk.Entry(
            mesa_row,
            textvariable=self.mesa_manual,
            width=12,
            font=("Consolas", 9, "bold"),
            relief="solid",
            bd=1,
        )
        self.entry_mesa.pack(side="left", padx=(8, 10), ipady=3)

        tk.Label(
            mesa_row,
            text="Se te consultará qué mesa corresponde antes de cargar las fotos.",
            bg="#ffffff",
            fg="#64748b",
            font=(FUENTE_UI, 8),
        ).pack(side="left")

        botones_row = tk.Frame(frame_fotos, bg="#ffffff")
        botones_row.pack(fill="x")

        self.btn_fotos = tk.Button(
            botones_row,
            text=TEXTO_BTN_FOTOS,
            command=self.seleccionar_y_procesar_fotos,
            bg="#15803d",
            activebackground="#166534",
            fg="white",
            activeforeground="white",
            font=(FUENTE_UI, 10, "bold"),
            relief="flat",
            padx=14,
            pady=8,
            cursor="hand2",
        )
        self.btn_fotos.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_reintentar = tk.Button(
            botones_row,
            text="Reintentar",
            command=self.reintentar_fotos_fallidas,
            bg="#d97706",
            activebackground="#b45309",
            disabledforeground="#fde68a",
            fg="white",
            activeforeground="white",
            font=(FUENTE_UI, 9, "bold"),
            relief="flat",
            padx=12,
            pady=8,
            cursor="hand2",
        )

        self.btn_detener = tk.Button(
            botones_row,
            text=TEXTO_BTN_DETENER,
            command=self.solicitar_detencion,
            bg="#b91c1c",
            activebackground="#991b1b",
            disabledforeground="#fca5a5",
            fg="white",
            activeforeground="white",
            font=(FUENTE_UI, 9, "bold"),
            relief="flat",
            padx=12,
            pady=8,
            state="disabled",
            cursor="hand2",
        )
        self.btn_detener.pack(side="right")

        prog_row = tk.Frame(frame_fotos, bg="#ffffff")
        prog_row.pack(fill="x", pady=(8, 0))

        self.progress = ttk.Progressbar(
            prog_row, mode="determinate", maximum=100, value=0
        )
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.lbl_progreso = tk.Label(
            prog_row,
            text="0 / 0",
            bg="#ffffff",
            fg="#475569",
            font=("Consolas", 8, "bold"),
        )
        self.lbl_progreso.pack(side="right")

        frame_log = tk.LabelFrame(
            self.root,
            text="Registro de carga y modificaciones",
            bg="#ffffff",
            fg="#0f172a",
            font=(FUENTE_UI, 9, "bold"),
            padx=12,
            pady=8,
        )
        frame_log.pack(fill="both", expand=True, padx=14, pady=(6, 12))

        log_toolbar = tk.Frame(frame_log, bg="#ffffff")
        log_toolbar.pack(fill="x", pady=(0, 4))

        tk.Label(
            log_toolbar,
            text="Asegurate de tener el Excel cerrado al cargar fotos.",
            bg="#ffffff",
            fg="#64748b",
            font=(FUENTE_UI, 8),
        ).pack(side="left")

        tk.Button(
            log_toolbar,
            text="Limpiar registro",
            command=self.limpiar_log,
            bg="#f1f5f9",
            fg="#334155",
            font=(FUENTE_UI, 8, "bold"),
            relief="flat",
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side="right")

        self.txt_log = scrolledtext.ScrolledText(
            frame_log,
            height=11,
            font=("Consolas", 9),
            bg="#0f172a",
            fg="#e2e8f0",
            insertbackground="#ffffff",
            state="disabled",
            relief="flat",
            padx=8,
            pady=8,
        )
        self.txt_log.pack(fill="both", expand=True)

    def _parsear_entrada_mesa(self, texto: str, mensaje_error: str) -> tuple[bool, int | None]:
        limpio = texto.strip()
        if not limpio:
            return True, None
        digitos = re.sub(PATRON_NO_DIGITOS, "", limpio)
        if not digitos or digitos != limpio:
            messagebox.showwarning("Número de mesa inválido", mensaje_error)
            return False, None
        return True, int(digitos)

    def _consultar_y_confirmar_mesa(self) -> tuple[bool, int | None]:
        """Pregunta y/o confirma el número de mesa antes de cargar las fotos."""
        actual = self.mesa_manual.get().strip()
        if actual:
            ok_actual, mesa_actual = self._parsear_entrada_mesa(
                actual,
                "El número de mesa ingresado no es válido (usá solo dígitos o dejalo vacío).",
            )
            if not ok_actual:
                return False, None
            if mesa_actual is not None:
                respuesta = messagebox.askyesnocancel(
                    "Confirmar número de mesa",
                    f"Vas a cargar fotos para la Mesa N° {mesa_actual}.\n\n"
                    f"• 'Sí': confirmar Mesa {mesa_actual} y elegir fotos.\n"
                    "• 'No': escribir otro número de mesa.\n"
                    "• 'Cancelar': cancelar la carga.",
                )
                if respuesta is None:
                    return False, None
                if respuesta is True:
                    self.mesa_manual.set(str(mesa_actual))
                    return True, mesa_actual

        entrada = simpledialog.askstring(
            "Número de mesa de las fotos",
            "¿De qué número de mesa se tratan las fotos?\n"
            "(Ingresá el número de mesa, o dejá vacío y presioná Aceptar para leerlo automáticamente de cada foto)",
            initialvalue=re.sub(PATRON_NO_DIGITOS, "", actual),
            parent=self.root,
        )
        if entrada is None:
            return False, None

        ok_entrada, mesa_num = self._parsear_entrada_mesa(
            entrada,
            "Ingresá un número de mesa válido (solo dígitos, ej. 1816) o dejalo vacío.",
        )
        if not ok_entrada:
            return False, None

        self.mesa_manual.set(str(mesa_num) if mesa_num is not None else "")
        return True, mesa_num

    def _mostrar_boton_reintentar(self, mostrar: bool):
        if mostrar:
            self.btn_reintentar.config(state="normal")
            self.btn_reintentar.pack(side="left", padx=(0, 8))
        else:
            self.btn_reintentar.pack_forget()

    def _mostrar_mensaje_bienvenida(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.insert(tk.END, MENSAJE_BIENVENIDA + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state="disabled")

    def _iniciar_cronometro(self, gen: int):
        self._detener_cronometro()
        self._inicio_crono = time.perf_counter()
        self._cronometro_activo = True
        self._tick_cronometro(gen)

    def _tick_cronometro(self, gen: int):
        if not self._cronometro_activo or gen != self._generacion_lote:
            return
        transcurrido = time.perf_counter() - self._inicio_crono
        self.lbl_crono.config(text=f"⏱ {formatear_cronometro(transcurrido)}")
        self._cronometro_job = self.root.after(100, lambda g=gen: self._tick_cronometro(g))

    def _detener_cronometro(self) -> float:
        self._cronometro_activo = False
        if self._cronometro_job is not None:
            try:
                self.root.after_cancel(self._cronometro_job)
            except Exception:
                pass
            self._cronometro_job = None
        if self._inicio_crono > 0:
            elapsed = time.perf_counter() - self._inicio_crono
            self.lbl_crono.config(text=f"⏱ {formatear_cronometro(elapsed)}")
            return elapsed
        return 0.0

    def recargar_ventana(self):
        self._generacion_lote += 1
        self.evento_detener.set()
        self._detener_cronometro()
        self._inicio_crono = 0.0
        self.lbl_crono.config(text="⏱ 00:00.0")
        self.fotos_fallidas.clear()
        self._mesa_lote_actual = None
        self.mesa_manual.set("")
        self._mostrar_boton_reintentar(False)
        self.ruta_excel.set("")
        self.lbl_excel.config(text="Ningún libro seleccionado", fg="#64748b")
        self.lbl_hojas.config(text="Hojas detectadas: —", fg="#475569")
        self.btn_abrir_carpeta.config(state="disabled")
        self.progress.config(maximum=100, value=0)
        self.lbl_progreso.config(text="0 / 0")
        self.btn_fotos.config(state="normal", text=TEXTO_BTN_FOTOS)
        self.btn_detener.config(state="disabled", text=TEXTO_BTN_DETENER)
        self._set_estado("Listo", "#0f766e")
        self._mostrar_mensaje_bienvenida()

    def _toggle_clave(self):
        actual = not self.mostrar_clave.get()
        self.mostrar_clave.set(actual)
        self.entry_api.config(show="" if actual else "*")

    def _set_estado(self, texto: str, color_bg: str):
        self.lbl_badge.config(text=f"● {texto}", bg=color_bg)

    def log(self, mensaje: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert(tk.END, mensaje + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.configure(state="disabled")

    def _log_seguro(self, gen: int, mensaje: str):
        if gen == self._generacion_lote:
            self.log(mensaje)

    def limpiar_log(self):
        self._mostrar_mensaje_bienvenida()

    def solicitar_detencion(self):
        if not self.evento_detener.is_set():
            self.evento_detener.set()
            self.btn_detener.config(state="disabled", text="Deteniendo...")
            self._set_estado("Deteniendo", "#b91c1c")
            self.log(
                "\n[DETENCIÓN SOLICITADA] Se frenarán nuevas fotos y se guardará lo ya cargado..."
            )

    def abrir_carpeta_excel(self):
        ruta = self.ruta_excel.get()
        if not ruta:
            return
        carpeta = str(Path(ruta).resolve().parent)
        try:
            if sys.platform.startswith("linux"):
                subprocess.Popen(["xdg-open", carpeta])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", carpeta])
            elif os.name == "nt":
                os.startfile(carpeta)  # type: ignore[attr-defined]
        except Exception as e:
            self.log(f"[AVISO] No se pudo abrir la carpeta: {e}")

    def _actualizar_resumen_hojas(self, archivo: str):
        try:
            hojas = inspeccionar_hojas_excel(archivo)
            hojas_upper = {h.strip().upper() for h in hojas}
            faltantes = [h for h in HOJAS_ESPERADAS if h not in hojas_upper]
            texto_hojas = "Hojas en el libro: " + (", ".join(hojas) if hojas else "ninguna")
            if faltantes:
                texto_hojas += f"  |  Faltan: {', '.join(faltantes)}"
                self.lbl_hojas.config(text=texto_hojas, fg="#b45309")
            else:
                texto_hojas += "  |  Todas las categorías listas"
                self.lbl_hojas.config(text=texto_hojas, fg="#15803d")
        except Exception as e:
            self.lbl_hojas.config(text=f"No se pudieron leer las hojas: {e}", fg="#b91c1c")

    def seleccionar_excel(self):
        archivo = filedialog.askopenfilename(
            title="Seleccioná el libro de Excel a completar",
            filetypes=[("Libros de Excel", "*.xlsx")],
        )
        if not archivo:
            return

        self.ruta_excel.set(archivo)
        self.lbl_excel.config(text=Path(archivo).name, fg="#0f172a")
        self.btn_abrir_carpeta.config(state="normal")
        self.log(f"[LIBRO SELECCIONADO] {archivo}")
        self._actualizar_resumen_hojas(archivo)

    def _iniciar_lote_en_hilo(
        self,
        rutas_fotos: list[str],
        es_reintento: bool = False,
        mesa_forzada: int | None = None,
    ):
        self._generacion_lote += 1
        gen = self._generacion_lote
        self._mesa_lote_actual = mesa_forzada
        self.evento_detener.clear()
        self._mostrar_boton_reintentar(False)
        total = len(rutas_fotos)
        self.progress.config(maximum=total, value=0)
        self.lbl_progreso.config(text=f"0 / {total}")
        self._set_estado("Procesando", "#b45309")
        self.btn_fotos.config(state="disabled", text="Procesando fotos... por favor esperá")
        self.btn_detener.config(state="normal", text=TEXTO_BTN_DETENER)
        self._iniciar_cronometro(gen)

        hilo = threading.Thread(
            target=self._procesar_lote,
            args=(list(rutas_fotos), es_reintento, gen, mesa_forzada),
            daemon=True,
        )
        hilo.start()

    def seleccionar_y_procesar_fotos(self):
        if not self.api_key.get().strip():
            messagebox.showwarning("Falta API Key", "Ingresá tu clave de API de Gemini en el paso 1.")
            return

        if not self.ruta_excel.get():
            messagebox.showwarning(
                "Falta Excel", "Primero seleccioná el libro de Excel que querés completar."
            )
            return

        ok_mesa, mesa_forzada = self._consultar_y_confirmar_mesa()
        if not ok_mesa:
            return

        rutas_fotos = filedialog.askopenfilenames(
            title="Seleccioná una o más fotos de planillas",
            filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.webp")],
        )
        if not rutas_fotos:
            return

        self._iniciar_lote_en_hilo(
            list(rutas_fotos), es_reintento=False, mesa_forzada=mesa_forzada
        )

    def reintentar_fotos_fallidas(self):
        if not self.fotos_fallidas:
            return
        if not self.api_key.get().strip():
            messagebox.showwarning("Falta API Key", "Ingresá tu clave de API de Gemini en el paso 1.")
            return
        if not self.ruta_excel.get():
            messagebox.showwarning(
                "Falta Excel", "Primero seleccioná el libro de Excel que querés completar."
            )
            return

        ok_mesa, mesa_ui = self._consultar_y_confirmar_mesa()
        if not ok_mesa:
            return
        mesa_efectiva = mesa_ui if mesa_ui is not None else self._mesa_lote_actual

        pendientes = list(self.fotos_fallidas)
        self.fotos_fallidas.clear()
        self._iniciar_lote_en_hilo(pendientes, es_reintento=True, mesa_forzada=mesa_efectiva)

    def _leer_fotos_en_paralelo(
        self,
        client: genai.Client,
        rutas_fotos: list[str],
        gen: int,
        mesa_forzada: int | None,
        fallidas_lote: list[str],
    ) -> tuple[dict[str, CertificadoEscrutinio | Exception], bool]:
        resultados_ia: dict[str, CertificadoEscrutinio | Exception] = {}
        detenido = False
        # [ADAPTAR AQUÍ]: límite de hilos concurrentes hacia la API (máx. 4).
        max_workers = min(4, max(1, len(rutas_fotos)))

        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            futuros = {}
            for foto in rutas_fotos:
                if self.evento_detener.is_set() or gen != self._generacion_lote:
                    detenido = True
                    break
                futuros[pool.submit(analizar_imagen_acta, client, foto, mesa_forzada)] = foto

            for futuro in as_completed(futuros):
                if gen != self._generacion_lote:
                    return resultados_ia, True
                foto = futuros[futuro]
                nombre_foto = Path(foto).name
                try:
                    resultados_ia[foto] = futuro.result()
                    self.root.after(0, self._log_seguro, gen, f"[LEÍDA] {nombre_foto}")
                except Exception as e:
                    resultados_ia[foto] = e
                    fallidas_lote.append(foto)
                    self.root.after(
                        0, self._log_seguro, gen, f"[ERROR] Falló lectura de {nombre_foto}: {e}"
                    )

        return resultados_ia, detenido

    def _aplicar_una_foto_en_wb(
        self,
        wb: openpyxl.Workbook,
        foto: str,
        res: CertificadoEscrutinio | Exception | None,
        gen: int,
        mesa_forzada: int | None,
        fallidas_lote: list[str],
        filas_modificadas: list[dict],
    ) -> tuple[bool, bool]:
        nombre_foto = Path(foto).name
        if isinstance(res, Exception) or res is None:
            return False, True

        if mesa_forzada is not None:
            res.numero_mesa = mesa_forzada

        def _emit_log_foto(msg_log: str) -> None:
            self.root.after(0, self._log_seguro, gen, msg_log)

        ok, msg, info_fila = aplicar_en_workbook(
            wb,
            res,
            emit_log=_emit_log_foto,
        )
        if ok:
            if info_fila:
                filas_modificadas.append(info_fila)
            self.root.after(0, self._log_seguro, gen, f"[OK] {nombre_foto} -> {msg}")
            return True, False

        fallidas_lote.append(foto)
        self.root.after(0, self._log_seguro, gen, f"[REVISAR] {nombre_foto} -> {msg}")
        return False, True

    def _guardar_cambios_excel(
        self,
        wb: openpyxl.Workbook,
        excel_path: str,
        planillas_aplicadas: int,
        filas_modificadas: list[dict],
        detenido_por_usuario: bool,
        gen: int,
    ) -> None:
        if planillas_aplicadas <= 0:
            self.root.after(
                0,
                self._log_seguro,
                gen,
                "[SIN CAMBIOS] No hubo columnas nuevas para guardar en el Excel.",
            )
            return

        self.root.after(
            0,
            self._log_seguro,
            gen,
            f"[GUARDANDO] Escribiendo {planillas_aplicadas} planilla(s) en {Path(excel_path).name}...",
        )
        wb.save(excel_path)
        estado_guardado = "PARCIAL" if detenido_por_usuario else "COMPLETO"
        self.root.after(
            0,
            self._log_seguro,
            gen,
            f"[GUARDADO {estado_guardado}] Se guardaron {planillas_aplicadas} planilla(s) en {Path(excel_path).name}.",
        )
        if filas_modificadas:
            resumen_filas = " | ".join(
                f"Hoja {f['hoja']} -> Fila {f['fila']} (Mesa {f['mesa']})"
                for f in filas_modificadas
            )
            self.root.after(
                0,
                self._log_seguro,
                gen,
                f"[FILAS MODIFICADAS PARA CHEQUEAR] {resumen_filas}",
            )
        self.root.after(
            0,
            lambda p=excel_path, g=gen: (
                g == self._generacion_lote and self._actualizar_resumen_hojas(p)
            ),
        )

    def _aplicar_resultados_en_excel(
        self,
        excel_path: str,
        rutas_fotos: list[str],
        resultados_ia: dict[str, CertificadoEscrutinio | Exception],
        gen: int,
        mesa_forzada: int | None,
        detenido_por_usuario: bool,
        fallidas_lote: list[str],
    ) -> bool:
        total = len(rutas_fotos)
        hubo_fallo = False
        completadas = 0
        planillas_aplicadas = 0
        filas_modificadas: list[dict] = []

        self.root.after(0, self._log_seguro, gen, "[EXCEL] Abriendo libro y aplicando cambios...")
        wb = openpyxl.load_workbook(excel_path)
        try:
            for foto in rutas_fotos:
                if gen != self._generacion_lote:
                    return False
                if foto not in resultados_ia:
                    continue

                aplicada, fallo_foto = self._aplicar_una_foto_en_wb(
                    wb,
                    foto,
                    resultados_ia.get(foto),
                    gen,
                    mesa_forzada,
                    fallidas_lote,
                    filas_modificadas,
                )
                if aplicada:
                    planillas_aplicadas += 1
                if fallo_foto:
                    hubo_fallo = True

                completadas += 1
                self.root.after(
                    0,
                    lambda v=completadas, g=gen: (
                        g == self._generacion_lote
                        and (
                            self.progress.config(value=v),
                            self.lbl_progreso.config(text=f"{v} / {total}"),
                        )
                    ),
                )

            if gen != self._generacion_lote:
                return False

            self._guardar_cambios_excel(
                wb,
                excel_path,
                planillas_aplicadas,
                filas_modificadas,
                detenido_por_usuario,
                gen,
            )
            return hubo_fallo
        except PermissionError:
            for foto in rutas_fotos:
                if foto not in fallidas_lote:
                    fallidas_lote.append(foto)
            self.root.after(
                0,
                self._log_seguro,
                gen,
                f"[ERROR] Cerrá el archivo Excel antes de guardar ({Path(excel_path).name} está abierto).",
            )
            return True
        finally:
            wb.close()

    def _calcular_estado_final(
        self, detenido_por_usuario: bool, hubo_fallo: bool, tiene_fallidas: bool
    ) -> tuple[str, str]:
        if detenido_por_usuario:
            return ("Detenido", "#b91c1c")
        if hubo_fallo or tiene_fallidas:
            return ("Revisar", "#b45309")
        return ("Listo", "#0f766e")

    def _finalizar_ui_lote(
        self, gen: int, detenido_por_usuario: bool, hubo_fallo: bool, tiene_fallidas: bool
    ) -> None:
        if gen != self._generacion_lote:
            return
        duracion = self._detener_cronometro()
        self.log(f"[TIEMPO TOTAL] {formatear_cronometro(duracion)} — Ya podés abrir el Excel.")
        if tiene_fallidas:
            self._mostrar_boton_reintentar(True)
            self.log(
                f"[REINTENTAR] Hubo {len(self.fotos_fallidas)} foto(s) con error. "
                "Presioná el botón 'Reintentar' en el punto 3 para volver a procesarlas."
            )
        else:
            self._mostrar_boton_reintentar(False)

        self.btn_fotos.config(state="normal", text=TEXTO_BTN_FOTOS)
        self.btn_detener.config(state="disabled", text=TEXTO_BTN_DETENER)
        estado_texto, color_estado = self._calcular_estado_final(
            detenido_por_usuario, hubo_fallo, tiene_fallidas
        )
        self._set_estado(estado_texto, color_estado)
        reproducir_alerta_suave()

    def _procesar_lote(
        self,
        rutas_fotos: list[str],
        es_reintento: bool,
        gen: int,
        mesa_forzada: int | None = None,
    ):
        total = len(rutas_fotos)
        hubo_fallo = False
        detenido_por_usuario = False
        fallidas_lote: list[str] = []
        lote_vigente = True

        try:
            if gen != self._generacion_lote:
                lote_vigente = False
                return

            client = genai.Client(api_key=self.api_key.get().strip())
            excel_path = self.ruta_excel.get()
            etiqueta_lote = "Reintentando" if es_reintento else "Analizando"
            aviso_mesa = (
                f" | Mesa confirmada: {mesa_forzada}"
                if mesa_forzada is not None
                else " | Mesa: automática por foto"
            )
            self.root.after(
                0,
                self._log_seguro,
                gen,
                f"\n[INICIO] {etiqueta_lote} {total} foto(s) en paralelo{aviso_mesa}...",
            )

            resultados_ia, detenido_lectura = self._leer_fotos_en_paralelo(
                client, rutas_fotos, gen, mesa_forzada, fallidas_lote
            )
            if gen != self._generacion_lote:
                lote_vigente = False
                return

            detenido_por_usuario = detenido_lectura or self.evento_detener.is_set()
            hubo_fallo = self._aplicar_resultados_en_excel(
                excel_path,
                rutas_fotos,
                resultados_ia,
                gen,
                mesa_forzada,
                detenido_por_usuario,
                fallidas_lote,
            )
        except Exception as e:
            hubo_fallo = True
            for foto in rutas_fotos:
                if foto not in fallidas_lote:
                    fallidas_lote.append(foto)
            self.root.after(0, self._log_seguro, gen, f"[ERROR GENERAL] {e}")
        finally:
            if lote_vigente and gen == self._generacion_lote:
                self.fotos_fallidas = list(dict.fromkeys(fallidas_lote))
                tiene_fallidas = len(self.fotos_fallidas) > 0
                self.root.after(
                    0,
                    self._finalizar_ui_lote,
                    gen,
                    detenido_por_usuario,
                    hubo_fallo,
                    tiene_fallidas,
                )


if __name__ == "__main__":
    root = tk.Tk()
    app = AppEscrutinio(root)
    root.mainloop()