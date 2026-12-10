from __future__ import annotations

from collections import defaultdict
import html
from io import StringIO
import json
from pathlib import Path
import re
import shutil
import tempfile
import traceback
from typing import Callable, Iterable

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
import pandas as pd

# ==========================================================
# 1. RUTAS POR DEFECTO Y CONSTANTES
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

PATRON_EXCEL_SEMANAL = "DA_WLAN*.xls*"
PLANTILLA_WORD_DEFECTO = DATA_DIR / "plantilla_semanal.docx"
WORD_RESULTADO_DEFECTO = OUTPUT_DIR / "WLAN_semanal.docx"
ARCHIVO_DESCRIPCIONES_DEFECTO = DATA_DIR / "descripciones_alarmas.json"

MARCADOR_INICIO = "[[INICIO_ALARMA]]"
MARCADOR_TABLA = "{{TABLA_ALARMA}}"
MARCADOR_FIN = "[[FIN_ALARMA]]"

COLOR_AZUL = "D9EAF7"
COLOR_BORDE = "B7C9D6"
CAMPO_NAME = "Name"
CAMPO_MO = "MO Name"
CAMPO_LOCATION = "Location Info"
FUENTE_TABLA = "Arial"
TAMANO_TABLA = 9

ELEMENTOS_TICKET_PERMITIDOS = (
    "access point (ap)",
    "lanswitch",
    "ups wifi",
)

COLUMNAS_LS = [
    "Name",
    "Alarm Source",
    "First Occurred (NT)",
    "Location Information",
    "Last Occurred (NT)",
]

COLUMNAS_AP = [
    "Last Occurred (NT)",
    "Name",
    "Alarm Source",
    "MO Name",
    "First Occurred (NT)",
]

CLAVES_CONOCIDAS = {
    "elemento",
    "element",
    "tipoelemento",
    "numero",
    "ticket",
    "id",
    "number",
    "titulo",
    "asunto",
    "descripcion",
    "title",
    "name",
    "alarmsource",
    "firstoccurrednt",
    "locationinformation",
    "lastoccurrednt",
    "moname",
    "locationinfo",
    "severity",
    "alarmid",
    "generatedtime",
    "clearedtime",
    "netype",
    "occurrencetimes",
}

# ==========================================================
# 2. UTILIDADES DE TEXTO, LECTURA EXCEL Y NORMALIZACIÓN
# ==========================================================


def _notificar(callback: Callable[[str], None] | None, mensaje: str) -> None:
    print(mensaje)
    if callback is not None:
        callback(mensaje)


def _normalizar_texto(val: object) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _clave_col(nombre: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(nombre).lower())


def normalizar_nombre(nombre: object) -> str:
    return _normalizar_texto(nombre).rstrip(":").strip().casefold()


def limpiar_nombre_visible(nombre: object) -> str:
    return _normalizar_texto(nombre).rstrip(":").strip()


def _encabezados_unicos(encabezados: Iterable[object]) -> list[str]:
    usados: dict[str, int] = {}
    resultado: list[str] = []
    for idx, val in enumerate(encabezados, start=1):
        base = _normalizar_texto(val) or f"Campo_{idx}"
        cnt = usados.get(base.casefold(), 0) + 1
        usados[base.casefold()] = cnt
        resultado.append(base if cnt == 1 else f"{base}_{cnt}")
    return resultado


def _extraer_dataframe_con_encabezado(df_raw: pd.DataFrame) -> pd.DataFrame | None:
    mejor_df: pd.DataFrame | None = None
    mejor_puntaje = -1
    max_filas = min(20, len(df_raw))

    for fila_idx in range(max_filas):
        valores = [_normalizar_texto(x) for x in df_raw.iloc[fila_idx].tolist()]
        no_vacios = [v for v in valores if v]
        if len(no_vacios) < 2:
            continue

        puntaje = sum(1 for v in valores if _clave_col(v) in CLAVES_CONOCIDAS)
        if puntaje >= 1 and puntaje > mejor_puntaje:
            df_sub = df_raw.iloc[fila_idx + 1 :].copy()
            df_sub.columns = _encabezados_unicos(valores)
            df_sub = df_sub[
                df_sub.apply(lambda fila: any(_normalizar_texto(c) for c in fila), axis=1)
            ]
            if not df_sub.empty:
                mejor_puntaje = puntaje
                mejor_df = df_sub

    return mejor_df


def _leer_tabla_xls(
    ruta_archivo: str | Path,
    hoja_preferida: str | None = None,
) -> pd.DataFrame:
    """
    Lee archivos .xls/.xlsx (incluyendo .xls disfrazados de .xlsx), HTML o CSV/TSV,
    detectando automáticamente la fila de encabezados real.
    """
    ruta = Path(ruta_archivo)
    if not ruta.exists() or not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")

    contenido_bytes = ruta.read_bytes()
    if contenido_bytes.startswith(b"PK\x03\x04"):
        motores = ["openpyxl", "xlrd"]
    elif contenido_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        motores = ["xlrd", "openpyxl"]
    elif ruta.suffix.lower() == ".xlsx":
        motores = ["openpyxl", "xlrd"]
    else:
        motores = ["xlrd", "openpyxl"]

    ultimo_error: Exception | None = None
    for motor in motores:
        try:
            xls = pd.ExcelFile(ruta, engine=motor)
            hojas = list(xls.sheet_names)
            if hoja_preferida and hoja_preferida in hojas:
                ordenadas = [hoja_preferida] + [h for h in hojas if h != hoja_preferida]
            else:
                ordenadas = hojas

            for hoja in ordenadas:
                df_raw = pd.read_excel(
                    ruta, sheet_name=hoja, header=None, dtype=str, engine=motor
                ).fillna("")
                df_limpio = _extraer_dataframe_con_encabezado(df_raw)
                if df_limpio is not None:
                    return df_limpio

            for hoja in ordenadas:
                df_hoja = pd.read_excel(
                    ruta, sheet_name=hoja, header=0, dtype=str, engine=motor
                ).fillna("")
                if not df_hoja.empty:
                    df_hoja.columns = _encabezados_unicos(df_hoja.columns)
                    return df_hoja
        except Exception as exc:
            ultimo_error = exc

    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            texto = contenido_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        texto = contenido_bytes.decode("utf-8", errors="replace")

    if "<table" in texto.lower():
        try:
            tablas = pd.read_html(StringIO(texto))
            for tbl in tablas:
                df_html = _extraer_dataframe_con_encabezado(tbl.fillna(""))
                if df_html is not None:
                    return df_html
            if tablas:
                df_fallback = tablas[0].fillna("")
                df_fallback.columns = _encabezados_unicos(df_fallback.columns)
                return df_fallback
        except Exception:
            pass

    for sep in ("\t", ";", ","):
        try:
            df_sep = pd.read_csv(StringIO(texto), sep=sep, header=0, dtype=str)
            if len(df_sep.columns) >= 2:
                df_sep.columns = _encabezados_unicos(df_sep.columns)
                return df_sep.fillna("")
        except Exception:
            continue

    if isinstance(ultimo_error, ImportError):
        raise ImportError(
            "Falta 'xlrd' o 'openpyxl' para leer archivos Excel. "
            "Instálalas con: py -m pip install xlrd openpyxl"
        ) from ultimo_error

    raise ValueError(f"No se pudo interpretar el contenido de: {ruta}")


def _resolver_columna(df: pd.DataFrame, candidatas: Iterable[str]) -> str | None:
    mapa = {_clave_col(str(col)): str(col) for col in df.columns}
    for cand in candidatas:
        clave = _clave_col(cand)
        if clave in mapa:
            return mapa[clave]
    return None


def resolver_excel_semanal(
    ruta_excel: str | Path | None = None,
    directorio_datos: str | Path = DATA_DIR,
) -> Path:
    if ruta_excel is not None:
        ruta = Path(ruta_excel).resolve()
        if not ruta.exists() or not ruta.is_file():
            raise FileNotFoundError(f"No se encontró el archivo Excel: {ruta}")
        return ruta

    carpeta = Path(directorio_datos)
    if not carpeta.exists():
        raise FileNotFoundError(f"No existe la carpeta de datos: {carpeta}")

    coincidencias = sorted(
        p.resolve()
        for p in carpeta.glob(PATRON_EXCEL_SEMANAL)
        if p.is_file() and not p.name.startswith("~$")
    )
    if not coincidencias:
        raise FileNotFoundError(
            f"No se encontró ningún archivo que empiece con 'DA_WLAN' en: {carpeta}"
        )
    if len(coincidencias) > 1:
        nombres = ", ".join(p.name for p in coincidencias)
        raise ValueError(
            f"Se encontraron múltiples archivos 'DA_WLAN' en {carpeta}: {nombres}. "
            "Especifica ruta_excel."
        )
    return coincidencias[0]


def cargar_descripciones(
    archivo_descripciones: Path | None = ARCHIVO_DESCRIPCIONES_DEFECTO,
) -> dict[str, str]:
    if archivo_descripciones is None or not Path(archivo_descripciones).exists():
        return {}
    with open(archivo_descripciones, "r", encoding="utf-8") as archivo:
        descripciones = json.load(archivo)
    if not isinstance(descripciones, dict):
        raise ValueError("El JSON de descripciones debe contener un objeto clave: descripción.")
    return {str(k): ("" if v is None else str(v)) for k, v in descripciones.items()}


def obtener_descripcion(descripciones: dict[str, str], nombre_alarma: str) -> str:
    clave_buscada = normalizar_nombre(nombre_alarma)
    for nombre, descripcion in descripciones.items():
        if normalizar_nombre(nombre) == clave_buscada:
            return descripcion
    return ""


# ==========================================================
# 3. EXTRACCIÓN DE TICKETS Y ALARMAS ACTIVAS (LS / AP)
# ==========================================================


def extraer_tickets(
    ruta_ticket: str | Path,
    es_semanal: bool,
    progreso_cb: Callable[[str], None] | None = None,
) -> list[tuple[str, str]]:
    """
    Filtra por columna 'Elemento' ('Access Point (AP)', 'LANSWITCH', 'UPS WIFI')
    normalizando mayúsculas/minúsculas y evitando duplicados.
    Retorna lista de tuplas (Numero, Titulo).
    """
    df = _leer_tabla_xls(ruta_ticket)
    col_elem = _resolver_columna(df, ["Elemento", "Element", "Tipo Elemento"])
    col_num = _resolver_columna(df, ["Número", "Numero", "Ticket", "ID", "Number"])
    col_tit = _resolver_columna(df, ["Título", "Titulo", "Asunto", "Descripcion", "Title"])

    if not col_elem or not col_num or not col_tit:
        raise ValueError(
            f"Faltan columnas esperadas (Elemento, Numero, Titulo) en {Path(ruta_ticket).name}. "
            f"Encontradas: {list(df.columns)}"
        )

    vistos: set[tuple[str, str]] = set()
    filas_filtradas: list[tuple[str, str]] = []

    for _, fila in df.iterrows():
        elem_norm = _normalizar_texto(fila[col_elem]).lower()
        if elem_norm not in ELEMENTOS_TICKET_PERMITIDOS:
            continue
        numero = _normalizar_texto(fila[col_num])
        titulo = _normalizar_texto(fila[col_tit])
        if not numero and not titulo:
            continue
        par = (numero, titulo)
        if par not in vistos:
            vistos.add(par)
            filas_filtradas.append(par)

    tipo_txt = "semanales" if es_semanal else "históricos"
    _notificar(
        progreso_cb,
        f"Tickets {tipo_txt} filtrados ({Path(ruta_ticket).name}): {len(filas_filtradas)} registro(s).",
    )
    return filas_filtradas


def extraer_columnas_ordenadas(
    ruta_xls: str | Path,
    columnas_objetivo: list[str],
    etiqueta: str,
    progreso_cb: Callable[[str], None] | None = None,
) -> tuple[list[str], list[list[str]]]:
    """Extrae únicamente las columnas indicadas en el orden exacto solicitado."""
    df = _leer_tabla_xls(ruta_xls)
    cols_resueltas: list[tuple[str, str]] = []
    faltantes: list[str] = []

    for col_obj in columnas_objetivo:
        hallada = _resolver_columna(df, [col_obj])
        if hallada:
            cols_resueltas.append((col_obj, hallada))
        else:
            faltantes.append(col_obj)

    if faltantes:
        raise ValueError(
            f"En {etiqueta} ({Path(ruta_xls).name}) no se encontraron las columnas: {faltantes}. "
            f"Columnas disponibles: {list(df.columns)}"
        )

    filas: list[list[str]] = []
    for _, fila in df.iterrows():
        valores = [_normalizar_texto(fila[col_real]) for _, col_real in cols_resueltas]
        if any(valores):
            filas.append(valores)

    _notificar(progreso_cb, f"{etiqueta} ({Path(ruta_xls).name}): {len(filas)} fila(s) extraídas.")
    return columnas_objetivo, filas


# ==========================================================
# 4. ANÁLISIS DE ALARMAS DA_WLAN* Y CONSTRUCCIÓN WORD
# ==========================================================


def analizar_excel_semanal(
    ruta_excel_original: Path,
    descripciones: dict[str, str] | None = None,
    progreso_cb: Callable[[str], None] | None = None,
) -> dict[str, dict]:
    df = _leer_tabla_xls(ruta_excel_original, hoja_preferida="Detalles Alarmas")

    col_name = _resolver_columna(df, [CAMPO_NAME])
    col_mo = _resolver_columna(df, [CAMPO_MO])
    col_loc = _resolver_columna(df, [CAMPO_LOCATION, "Location Information"])

    if not col_name or not col_mo or not col_loc:
        raise ValueError(
            f"Faltan columnas requeridas (Name, MO Name, Location Info) en '{ruta_excel_original.name}'. "
            f"Encontradas: {list(df.columns)}"
        )

    nombres_canonicos_json = {
        normalizar_nombre(k): limpiar_nombre_visible(k)
        for k in (descripciones or {})
    }

    agrupado_por_clave: dict[str, dict] = {}
    for _, fila in df.iterrows():
        nombre_limpio = limpiar_nombre_visible(fila[col_name])
        if not nombre_limpio:
            continue
        clave = normalizar_nombre(nombre_limpio)
        if clave not in agrupado_por_clave:
            nombre_mostrar = nombres_canonicos_json.get(clave, nombre_limpio)
            agrupado_por_clave[clave] = {
                "nombre": nombre_mostrar,
                "conteos": defaultdict(int),
                "total": 0,
            }

        equipo = _normalizar_texto(fila[col_mo])
        ubicacion = _normalizar_texto(fila[col_loc])
        agrupado_por_clave[clave]["conteos"][(equipo, ubicacion)] += 1
        agrupado_por_clave[clave]["total"] += 1

    if not agrupado_por_clave:
        raise ValueError("No se encontraron alarmas válidas en el Excel DA_WLAN.")

    alarmas: dict[str, dict] = {}
    for _, datos in sorted(
        agrupado_por_clave.items(), key=lambda item: item[1]["nombre"].casefold()
    ):
        alarmas[datos["nombre"]] = datos

    _notificar(progreso_cb, f"Alarmas detectadas en {ruta_excel_original.name}: {len(alarmas)}")
    return alarmas


def _obtener_texto(elemento) -> str:
    return "".join(nodo.text or "" for nodo in elemento.iter(qn("w:t"))).strip()


def _es_parrafo(elemento) -> bool:
    return elemento.tag == qn("w:p")


def _aplicar_fondo(celda, color_hex: str) -> None:
    propiedades = celda._tc.get_or_add_tcPr()
    sombreado = propiedades.find(qn("w:shd"))
    if sombreado is None:
        sombreado = OxmlElement("w:shd")
        propiedades.append(sombreado)
    sombreado.set(qn("w:val"), "clear")
    sombreado.set(qn("w:color"), "auto")
    sombreado.set(qn("w:fill"), color_hex)


def _aplicar_bordes(tabla, color_hex: str = COLOR_BORDE) -> None:
    propiedades = tabla._tbl.tblPr
    bordes = propiedades.find(qn("w:tblBorders"))
    if bordes is None:
        bordes = OxmlElement("w:tblBorders")
        propiedades.append(bordes)
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borde = bordes.find(qn(f"w:{lado}"))
        if borde is None:
            borde = OxmlElement(f"w:{lado}")
            bordes.append(borde)
        borde.set(qn("w:val"), "single")
        borde.set(qn("w:sz"), "4")
        borde.set(qn("w:color"), color_hex)


def _escribir_celda(
    celda,
    texto: object,
    negrita: bool = False,
    centrado: bool = False,
    sangria: bool = False,
) -> None:
    celda.text = ""
    celda.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = celda.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centrado else WD_ALIGN_PARAGRAPH.LEFT
    if sangria:
        p.paragraph_format.left_indent = Pt(18)
    run = p.add_run(html.unescape(_normalizar_texto(texto)))
    run.font.name = FUENTE_TABLA
    run.font.size = Pt(TAMANO_TABLA)
    run.bold = negrita


def _crear_tabla_alarma_word(documento: Document, datos: dict):
    conteos = datos["conteos"]
    total = datos["total"]
    grupos: dict[str, list[tuple[str, int]]] = defaultdict(list)
    for (equipo, location), cantidad in conteos.items():
        grupos[equipo].append((location, cantidad))

    tabla = documento.add_table(rows=1, cols=2)
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = True
    try:
        tabla.style = "Table Grid"
    except KeyError:
        pass

    for idx, titulo in enumerate(("MO Name", "Cantidad")):
        celda = tabla.rows[0].cells[idx]
        _escribir_celda(celda, titulo, negrita=True, centrado=True)
        _aplicar_fondo(celda, COLOR_AZUL)

    for equipo in sorted(grupos, key=lambda val: val.casefold()):
        ubicaciones = sorted(grupos[equipo], key=lambda elem: elem[0].casefold())
        subtotal = sum(cant for _, cant in ubicaciones)

        celdas_eq = tabla.add_row().cells
        _escribir_celda(celdas_eq[0], equipo, negrita=True)
        _escribir_celda(celdas_eq[1], subtotal, negrita=True, centrado=True)
        for c in celdas_eq:
            _aplicar_fondo(c, COLOR_AZUL)

        for location, cantidad in ubicaciones:
            celdas_loc = tabla.add_row().cells
            _escribir_celda(celdas_loc[0], location, sangria=True)
            _escribir_celda(celdas_loc[1], cantidad, centrado=True)

    celdas_tot = tabla.add_row().cells
    _escribir_celda(celdas_tot[0], "Total general", negrita=True)
    _escribir_celda(celdas_tot[1], total, negrita=True, centrado=True)
    for c in celdas_tot:
        _aplicar_fondo(c, COLOR_AZUL)

    _aplicar_bordes(tabla)
    return tabla


def _crear_parrafo_xml(
    documento: Document,
    texto: str = "",
    estilo=None,
    negrita: bool = False,
):
    parrafo = documento.add_paragraph()
    if estilo is not None:
        parrafo.style = estilo
    if texto:
        run = parrafo.add_run(texto)
        run.bold = negrita
        run.font.name = FUENTE_TABLA
    elemento = parrafo._p
    elemento.getparent().remove(elemento)
    return elemento


def _obtener_bloques_alarmas(documento: Document) -> list[dict]:
    bloques = []
    inicio = None
    for elemento in list(documento.element.body):
        if not _es_parrafo(elemento):
            continue
        texto = _obtener_texto(elemento)
        if texto == MARCADOR_INICIO:
            if inicio is not None:
                raise ValueError("Hay marcadores [[INICIO_ALARMA]] anidados.")
            inicio = elemento
        elif texto == MARCADOR_FIN:
            if inicio is None:
                raise ValueError("Hay [[FIN_ALARMA]] sin [[INICIO_ALARMA]].")
            bloques.append({"inicio": inicio, "fin": elemento})
            inicio = None
    if inicio is not None:
        raise ValueError("Hay un bloque de alarma sin [[FIN_ALARMA]].")
    return bloques


def _obtener_nombre_bloque(bloque: dict) -> str:
    elem = bloque["inicio"].getnext()
    while elem is not None and elem is not bloque["fin"]:
        if _es_parrafo(elem):
            texto = _obtener_texto(elem)
            if texto and texto != MARCADOR_TABLA:
                return texto.rstrip(":").strip()
        elem = elem.getnext()
    raise ValueError("No se pudo identificar el nombre de una alarma en un bloque.")


def _obtener_marcador_tabla(bloque: dict):
    elem = bloque["inicio"].getnext()
    while elem is not None and elem is not bloque["fin"]:
        if _es_parrafo(elem) and _obtener_texto(elem) == MARCADOR_TABLA:
            return elem
        elem = elem.getnext()
    raise ValueError("No se encontró {{TABLA_ALARMA}} dentro de un bloque.")


def _actualizar_descripcion_bloque(
    documento: Document, bloque: dict, descripcion_texto: str
) -> None:
    elem = bloque["inicio"].getnext()
    marcador_tbl = _obtener_marcador_tabla(bloque)
    parrafos_antes = []
    while elem is not None and elem is not marcador_tbl:
        if _es_parrafo(elem):
            parrafos_antes.append(elem)
        elem = elem.getnext()
    if len(parrafos_antes) >= 2:
        Paragraph(parrafos_antes[1], documento).text = descripcion_texto


def _actualizar_bloque_existente(documento: Document, bloque: dict, datos: dict) -> None:
    marcador_tbl = _obtener_marcador_tabla(bloque)
    elem = marcador_tbl.getnext()
    while elem is not None and elem is not bloque["fin"]:
        siguiente = elem.getnext()
        elem.getparent().remove(elem)
        elem = siguiente
    tabla = _crear_tabla_alarma_word(documento, datos)
    tbl_xml = tabla._tbl
    tbl_xml.getparent().remove(tbl_xml)
    bloque["fin"].addprevious(tbl_xml)


def _eliminar_bloque(bloque: dict) -> None:
    elem = bloque["inicio"]
    while elem is not None:
        siguiente = elem.getnext()
        elem.getparent().remove(elem)
        if elem is bloque["fin"]:
            break
        elem = siguiente


def _obtener_estilo_encabezado(documento: Document, bloques: list[dict]):
    for bloque in bloques:
        elem = bloque["inicio"].getnext()
        while elem is not None and elem is not bloque["fin"]:
            if _es_parrafo(elem):
                texto = _obtener_texto(elem)
                if texto and texto != MARCADOR_TABLA:
                    return Paragraph(elem, documento).style
            elem = elem.getnext()
    return documento.styles["Normal"]


def _obtener_referencia_nuevas(documento: Document):
    encabezado_huawei = None
    encabezado_nokia = None
    for elem in list(documento.element.body):
        if not _es_parrafo(elem):
            continue
        norm = normalizar_nombre(_obtener_texto(elem))
        if norm == "1.2.1 huawei":
            encabezado_huawei = elem
        elif norm == "1.2.2 nokia":
            encabezado_nokia = elem
            break
    if encabezado_huawei is None:
        return None
    actual = encabezado_huawei.getnext()
    while actual is not None and actual is not encabezado_nokia:
        if _es_parrafo(actual) and _obtener_texto(actual) == MARCADOR_INICIO:
            return actual
        actual = actual.getnext()
    return encabezado_nokia


def _insertar_bloque_nuevo(
    documento: Document,
    referencia,
    nombre: str,
    datos: dict,
    estilo_encabezado,
    descripcion_texto: str,
) -> None:
    referencia.addprevious(_crear_parrafo_xml(documento, MARCADOR_INICIO))
    referencia.addprevious(
        _crear_parrafo_xml(
            documento, f"{nombre}:", estilo=estilo_encabezado, negrita=True
        )
    )
    referencia.addprevious(_crear_parrafo_xml(documento, descripcion_texto))
    referencia.addprevious(_crear_parrafo_xml(documento, MARCADOR_TABLA))
    tabla = _crear_tabla_alarma_word(documento, datos)
    tbl_xml = tabla._tbl
    tbl_xml.getparent().remove(tbl_xml)
    referencia.addprevious(tbl_xml)
    referencia.addprevious(_crear_parrafo_xml(documento, MARCADOR_FIN))
    referencia.addprevious(_crear_parrafo_xml(documento, ""))


def _actualizar_bloques_alarmas_semanales(
    documento: Document,
    alarmas: dict[str, dict],
    descripciones: dict[str, str],
    progreso_cb: Callable[[str], None] | None = None,
) -> None:
    bloques = _obtener_bloques_alarmas(documento)
    if not bloques:
        return

    estilo_encabezado = _obtener_estilo_encabezado(documento, bloques)
    alarmas_word: dict[str, dict] = {}
    for bloque in bloques:
        nombre = _obtener_nombre_bloque(bloque)
        alarmas_word[normalizar_nombre(nombre)] = {"nombre": nombre, "bloque": bloque}

    alarmas_actuales = {normalizar_nombre(n): n for n in alarmas}

    for clave, info in alarmas_word.items():
        if clave in alarmas_actuales:
            nombre_act = alarmas_actuales[clave]
            _actualizar_descripcion_bloque(
                documento, info["bloque"], obtener_descripcion(descripciones, nombre_act)
            )
            _actualizar_bloque_existente(documento, info["bloque"], alarmas[nombre_act])
        else:
            _eliminar_bloque(info["bloque"])

    nuevas = [
        (nombre, datos)
        for nombre, datos in alarmas.items()
        if normalizar_nombre(nombre) not in alarmas_word
    ]
    if nuevas:
        referencia = _obtener_referencia_nuevas(documento)
        if referencia is not None:
            for nombre, datos in nuevas:
                _insertar_bloque_nuevo(
                    documento,
                    referencia,
                    nombre,
                    datos,
                    estilo_encabezado,
                    obtener_descripcion(descripciones, nombre),
                )

    marcadores_alarma = {MARCADOR_INICIO, MARCADOR_TABLA, MARCADOR_FIN}
    for elem in list(documento.element.body):
        if _es_parrafo(elem) and _obtener_texto(elem) in marcadores_alarma:
            elem.getparent().remove(elem)

    _notificar(progreso_cb, "Bloques de alarmas semanales actualizados en Word.")


# ==========================================================
# 5. TABLAS DE TICKETS Y ALARMAS ACTIVAS EN WORD
# ==========================================================


def _estilo_celda(cell, texto: str, es_encabezado: bool = False) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(html.unescape(texto))
    run.font.name = "Arial"
    run.font.size = Pt(9.5 if not es_encabezado else 10)
    run.bold = es_encabezado
    if es_encabezado:
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "1F4E78")
        tcPr.append(shd)


def _insertar_tabla_despues_de_parrafo(
    doc: Document, parrafo_ref, encabezados: list[str], filas: list[list[str]]
) -> None:
    tabla = doc.add_table(rows=1 + len(filas), cols=len(encabezados))
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    try:
        tabla.style = "Table Grid"
    except KeyError:
        pass
    _aplicar_bordes_tabla(tabla) if "_aplicar_bordes_tabla" in globals() else _aplicar_bordes(tabla)
    for c_idx, h_texto in enumerate(encabezados):
        _estilo_celda(tabla.cell(0, c_idx), h_texto, es_encabezado=True)
    for r_idx, fila in enumerate(filas, start=1):
        for c_idx, val in enumerate(fila):
            _estilo_celda(tabla.cell(r_idx, c_idx), val, es_encabezado=False)
    parrafo_ref._p.addnext(tabla._tbl)


def _insertar_texto_arial_12_despues(doc: Document, parrafo_ref, texto: str) -> None:
    nuevo_p = doc.add_paragraph()
    nuevo_p.paragraph_format.space_before = Pt(4)
    nuevo_p.paragraph_format.space_after = Pt(4)
    run = nuevo_p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(12)
    parrafo_ref._p.addnext(nuevo_p._p)


def _reemplazar_seccion_marcadores(
    doc: Document,
    marcador_inicio: str,
    marcador_fin: str,
    placeholder_tabla: str,
    encabezados: list[str] | None,
    filas: list[list[str]] | None,
    texto_vacio_arial_12: str | None = None,
) -> None:
    parrafos = list(doc.paragraphs)
    idx_inicio = next((i for i, p in enumerate(parrafos) if marcador_inicio in p.text), None)
    idx_fin = next((i for i, p in enumerate(parrafos) if marcador_fin in p.text), None)
    if idx_inicio is None or idx_fin is None or idx_fin < idx_inicio:
        return

    parrafo_placeholder = None
    for i in range(idx_inicio, idx_fin + 1):
        if placeholder_tabla in parrafos[i].text:
            parrafo_placeholder = parrafos[i]
            break

    if parrafo_placeholder is not None:
        if filas and encabezados:
            _insertar_tabla_despues_de_parrafo(doc, parrafo_placeholder, encabezados, filas)
            parrafo_placeholder._element.getparent().remove(parrafo_placeholder._element)
        elif texto_vacio_arial_12 is not None:
            _insertar_texto_arial_12_despues(doc, parrafo_placeholder, texto_vacio_arial_12)
            parrafo_placeholder._element.getparent().remove(parrafo_placeholder._element)
        else:
            parrafo_placeholder.text = ""

    for p in (parrafos[idx_inicio], parrafos[idx_fin]):
        if p._element.getparent() is not None:
            p._element.getparent().remove(p._element)


def _limpiar_marcadores_restantes(doc: Document) -> None:
    marcadores = [
        "[[TICKET_SEMANA_INICIO]]",
        "[[TICKET_SEMANA_FIN]]",
        "{{TABLA_SEMANA}}",
        "[[TICKET_HISTORICO_INICIO]]",
        "[[TICKET_HISTORICO_FIN]]",
        "{{TABLA_HISTORICO}}",
        "[[INICIO_LS]]",
        "[[FIN_LS]]",
        "{{TABLA_LS}}",
        "[[INICIO_AP]]",
        "[[FIN_AP]]",
        "{{TABLA_AP}}",
    ]
    for p in list(doc.paragraphs):
        texto = p.text
        if any(m in texto for m in marcadores):
            nuevo = texto
            for m in marcadores:
                nuevo = nuevo.replace(m, "")
            if nuevo.strip():
                p.text = nuevo.strip()
            elif p._element.getparent() is not None:
                p._element.getparent().remove(p._element)


# ==========================================================
# 6. ORQUESTADOR PRINCIPAL
# ==========================================================


def generar_informe(
    ruta_excel: str | Path | None = None,
    ruta_plantilla: str | Path | None = None,
    archivo_descripciones: str | Path | None = None,
    ruta_salida: str | Path | None = None,
    progreso_cb: Callable[[str], None] | None = None,
    ruta_ticket_sem: str | Path | None = None,
    ruta_ticket_hist: str | Path | None = None,
    ruta_new_current: str | Path | None = None,
    ruta_current_alarms: str | Path | None = None,
) -> Path:
    """
    Genera el informe semanal en Word a partir de DA_WLAN*, plantilla_semanal.docx,
    descripciones_alarmas.json, ticket_sem, ticket_hist, NewCurrent* y CurrentAlarms*.
    """
    excel_semanal = resolver_excel_semanal(ruta_excel)
    plantilla = Path(ruta_plantilla) if ruta_plantilla else PLANTILLA_WORD_DEFECTO
    json_path = Path(archivo_descripciones) if archivo_descripciones else ARCHIVO_DESCRIPCIONES_DEFECTO
    salida = Path(ruta_salida) if ruta_salida else WORD_RESULTADO_DEFECTO
    salida.parent.mkdir(parents=True, exist_ok=True)

    descripciones = cargar_descripciones(json_path)

    tmp_dir = Path(tempfile.mkdtemp(prefix="wlan_semanal_"))
    try:
        _notificar(progreso_cb, f"Procesando Excel semanal: {excel_semanal.name}")
        alarmas = analizar_excel_semanal(
            excel_semanal, descripciones=descripciones, progreso_cb=progreso_cb
        )

        doc = Document(str(plantilla)) if plantilla.exists() else Document()
        _actualizar_bloques_alarmas_semanales(
            doc, alarmas=alarmas, descripciones=descripciones, progreso_cb=progreso_cb
        )

        if ruta_ticket_sem:
            tickets_sem = extraer_tickets(
                ruta_ticket_sem, es_semanal=True, progreso_cb=progreso_cb
            )
            if tickets_sem:
                _reemplazar_seccion_marcadores(
                    doc,
                    "[[TICKET_SEMANA_INICIO]]",
                    "[[TICKET_SEMANA_FIN]]",
                    "{{TABLA_SEMANA}}",
                    ["Numero", "Titulo"],
                    [[n, t] for n, t in tickets_sem],
                )
            else:
                _reemplazar_seccion_marcadores(
                    doc,
                    "[[TICKET_SEMANA_INICIO]]",
                    "[[TICKET_SEMANA_FIN]]",
                    "{{TABLA_SEMANA}}",
                    None,
                    None,
                    texto_vacio_arial_12="No hay tickets en la semana",
                )

        if ruta_ticket_hist:
            tickets_hist = extraer_tickets(
                ruta_ticket_hist, es_semanal=False, progreso_cb=progreso_cb
            )
            if tickets_hist:
                _reemplazar_seccion_marcadores(
                    doc,
                    "[[TICKET_HISTORICO_INICIO]]",
                    "[[TICKET_HISTORICO_FIN]]",
                    "{{TABLA_HISTORICO}}",
                    ["Numero", "Titulo"],
                    [[n, t] for n, t in tickets_hist],
                )
            else:
                _reemplazar_seccion_marcadores(
                    doc,
                    "[[TICKET_HISTORICO_INICIO]]",
                    "[[TICKET_HISTORICO_FIN]]",
                    "{{TABLA_HISTORICO}}",
                    None,
                    None,
                    texto_vacio_arial_12="No hay tickets en la semana",
                )

        if ruta_new_current:
            h_ls, filas_ls = extraer_columnas_ordenadas(
                ruta_new_current,
                COLUMNAS_LS,
                "Alarmas activas LS",
                progreso_cb=progreso_cb,
            )
            _reemplazar_seccion_marcadores(
                doc,
                "[[INICIO_LS]]",
                "[[FIN_LS]]",
                "{{TABLA_LS}}",
                h_ls,
                filas_ls,
            )

        if ruta_current_alarms:
            h_ap, filas_ap = extraer_columnas_ordenadas(
                ruta_current_alarms,
                COLUMNAS_AP,
                "Alarmas activas AP",
                progreso_cb=progreso_cb,
            )
            _reemplazar_seccion_marcadores(
                doc,
                "[[INICIO_AP]]",
                "[[FIN_AP]]",
                "{{TABLA_AP}}",
                h_ap,
                filas_ap,
            )

        _limpiar_marcadores_restantes(doc)

        temporal_docx = tmp_dir / "resultado_semanal_tmp.docx"
        doc.save(str(temporal_docx))
        shutil.copy2(temporal_docx, salida)
        _notificar(progreso_cb, f"Informe semanal guardado en: {salida}")
        return salida
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    try:
        generar_informe()
    except Exception as error:
        print(f"\n[ERROR] No se pudo completar el informe semanal: {error}")
        traceback.print_exc()