from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Callable, Iterable
import json
import re
import shutil
import tempfile
import traceback

import win32com.client as win32

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


# ==========================================================
# 1. RUTAS POR DEFECTO Y CONSTANTES GLOBALES
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

PLANTILLA_MENSUAL_DEFECTO = DATA_DIR / "plantilla_mensual.docx"
JSON_DESCRIPCIONES_DEFECTO = DATA_DIR / "descripciones_alarmas.json"
WORD_SALIDA_DEFECTO = OUTPUT_DIR / "WLAN_mensual.docx"

HOJA_DETALLES = "Detalles Alarmas"
FILA_ENCABEZADOS = 4
FILA_INICIO_DATOS = 5

CAMPO_NAME = "Name"
CAMPO_MO = "MO Name"
CAMPO_LOCATION = "Location Info"

# Constantes COM de Microsoft Excel
XL_UP = -4162
XL_TO_LEFT = -4159
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_DATA_FIELD = 4
XL_COUNT = -4112
XL_COMPACT_ROW = 0
XL_SHEET_VERY_HIDDEN = 2
XL_OPENXML_WORKBOOK = 51

# Marcadores de la plantilla mensual Word
MARCADOR_ZONA_INICIO = "[[INICIO]]"
MARCADOR_ZONA_FIN = "[[FIN]]"

MARCADOR_BLOQUE_INICIO = "[[INICIO_ALARMA]]"
MARCADOR_BLOQUE_TABLA = "{{TABLA_ALARMA}}"
MARCADOR_BLOQUE_FIN = "[[FIN_ALARMA]]"

# Estilos visuales de tabla (homologados con generar_informe.py)
COLOR_AZUL = "D9EAF7"
COLOR_BORDE = "B7C9D6"
FUENTE_TABLA = "Arial"
TAMANO_TABLA = 9
TAMANO_TITULO_ALARMA = 12


# ==========================================================
# 2. UTILIDADES DE VALIDACIÓN Y NORMALIZACIÓN
# ==========================================================

def _notificar(
    callback: Callable[[str], None] | None,
    mensaje: str,
) -> None:
    """Envía mensajes de progreso tanto a consola como a un callback (futura GUI)."""
    print(mensaje)
    if callback is not None:
        callback(mensaje)


def normalizar_nombre_clave(nombre: str) -> str:
    """Normaliza nombres de alarmas para comparaciones sin sensibilidad a mayúsculas."""
    return str(nombre).strip().rstrip(":").strip().casefold()


def normalizar_encabezados(encabezados: Iterable) -> list[str]:
    """Limpia y garantiza nombres únicos para los encabezados de la fila 4."""
    usados: set[str] = set()
    resultado: list[str] = []

    for indice, valor in enumerate(encabezados, start=1):
        if valor is None or str(valor).strip() == "":
            nombre = f"Campo_{indice}"
        else:
            nombre = str(valor).strip()

        nombre_base = nombre
        contador = 2
        while nombre.casefold() in usados:
            nombre = f"{nombre_base}_{contador}"
            contador += 1

        usados.add(nombre.casefold())
        resultado.append(nombre)

    return resultado


def nombre_hoja_seguro(nombre: str, usados: set[str]) -> str:
    """Genera un nombre de pestaña válido y único en Excel (máximo 31 caracteres)."""
    limpio = re.sub(r'[\[\]:*?/\\]', "_", str(nombre)).strip().strip("'")
    if not limpio:
        limpio = "Alarma"

    limpio = limpio[:31]
    base = limpio
    contador = 2

    while limpio.casefold() in usados:
        sufijo = f"_{contador}"
        limpio = f"{base[:31 - len(sufijo)]}{sufijo}"
        contador += 1

    usados.add(limpio.casefold())
    return limpio


def resolver_archivos_excel(
    rutas_excel: Iterable[str | Path] | None = None,
    directorio_datos: str | Path = DATA_DIR,
) -> list[Path]:
    """
    Resuelve y valida la lista de archivos Excel DA_WLAN de entrada.
    Si rutas_excel es None, busca automáticamente DA_WLAN_*.xls* en data/.
    """
    if rutas_excel is None:
        carpeta = Path(directorio_datos)
        if not carpeta.exists():
            raise FileNotFoundError(
                f"No existe la carpeta de datos: {carpeta}"
            )
        candidatos = sorted(
            p for p in carpeta.glob("DA_WLAN_*.xls*")
            if p.is_file() and not p.name.startswith("~$")
        )
    else:
        candidatos = [Path(ruta) for ruta in rutas_excel]

    if not candidatos:
        raise FileNotFoundError(
            "No se encontraron archivos Excel DA_WLAN para procesar."
        )

    archivos_validados: list[Path] = []
    vistos: set[Path] = set()

    for ruta in candidatos:
        ruta_resuelta = ruta.resolve()
        if not ruta_resuelta.exists() or not ruta_resuelta.is_file():
            raise FileNotFoundError(
                f"No se encontró el archivo Excel: {ruta}"
            )
        if ruta_resuelta.suffix.lower() not in {".xls", ".xlsx"}:
            raise ValueError(
                f"Formato de archivo no soportado ({ruta.name}). Se esperaba .xls o .xlsx."
            )
        if ruta_resuelta not in vistos:
            vistos.add(ruta_resuelta)
            archivos_validados.append(ruta_resuelta)

    return archivos_validados


def validar_archivos_auxiliares(
    ruta_plantilla: Path,
    ruta_json: Path,
) -> None:
    """Comprueba que existan la plantilla Word y el catálogo JSON antes de iniciar."""
    if not ruta_plantilla.exists() or not ruta_plantilla.is_file():
        raise FileNotFoundError(
            f"No se encontró la plantilla mensual Word: {ruta_plantilla}"
        )
    if not ruta_json.exists() or not ruta_json.is_file():
        raise FileNotFoundError(
            f"No se encontró el archivo de descripciones JSON: {ruta_json}"
        )


# ==========================================================
# 3. LECTURA Y CONSOLIDACIÓN DE EXCEL (SIN TOCAR ORIGINALES)
# ==========================================================

def leer_registros_excel_com(
    excel_app,
    ruta_excel: Path,
) -> tuple[list[str], list[tuple]]:
    """
    Abre un archivo DA_WLAN en modo solo lectura mediante Excel COM,
    valida la hoja 'Detalles Alarmas' y extrae encabezados y filas de datos.
    """
    libro = None
    try:
        libro = excel_app.Workbooks.Open(
            str(ruta_excel),
            UpdateLinks=0,
            ReadOnly=True,
        )

        nombres_hojas = {hoja.Name: hoja for hoja in libro.Worksheets}
        if HOJA_DETALLES not in nombres_hojas:
            raise ValueError(
                f"El archivo '{ruta_excel.name}' no contiene la hoja '{HOJA_DETALLES}'."
            )

        hoja = nombres_hojas[HOJA_DETALLES]

        ultima_fila = hoja.Cells(hoja.Rows.Count, 4).End(XL_UP).Row
        ultima_columna = hoja.Cells(FILA_ENCABEZADOS, hoja.Columns.Count).End(XL_TO_LEFT).Column

        if ultima_columna < 4:
            raise ValueError(
                f"El archivo '{ruta_excel.name}' no tiene encabezados válidos en la fila {FILA_ENCABEZADOS}."
            )

        rango_encabezados = hoja.Range(
            hoja.Cells(FILA_ENCABEZADOS, 1),
            hoja.Cells(FILA_ENCABEZADOS, ultima_columna),
        ).Value

        encabezados_crudos = (
            rango_encabezados[0]
            if isinstance(rango_encabezados, tuple)
            else (rango_encabezados,)
        )
        encabezados = normalizar_encabezados(encabezados_crudos)

        columnas_idx = {nombre.casefold(): i for i, nombre in enumerate(encabezados)}
        for campo_req in (CAMPO_NAME, CAMPO_MO, CAMPO_LOCATION):
            if campo_req.casefold() not in columnas_idx:
                raise ValueError(
                    f"Falta la columna '{campo_req}' en '{ruta_excel.name}'."
                )

        if ultima_fila < FILA_INICIO_DATOS:
            return encabezados, []

        rango_datos = hoja.Range(
            hoja.Cells(FILA_INICIO_DATOS, 1),
            hoja.Cells(ultima_fila, ultima_columna),
        ).Value

        if rango_datos is None:
            filas: list[tuple] = []
        elif ultima_fila == FILA_INICIO_DATOS:
            filas = [tuple(rango_datos)]
        else:
            filas = [tuple(fila) for fila in rango_datos]

        return encabezados, filas

    finally:
        if libro is not None:
            libro.Close(SaveChanges=False)


def consolidar_archivos_excel(
    archivos_excel: list[Path],
    carpeta_temporal: Path,
    progreso_cb: Callable[[str], None] | None = None,
) -> tuple[list[str], list[tuple], Path]:
    """
    Lee todos los Excel DA_WLAN seleccionados, verifica compatibilidad de columnas,
    reúne todos los registros y guarda un Excel consolidado temporal.
    """
    excel_app = None
    libro_consolidado = None

    encabezados_maestros: list[str] | None = None
    registros_consolidados: list[tuple] = []

    ruta_consolidado = carpeta_temporal / "consolidado_mensual_temporal.xlsx"

    try:
        excel_app = win32.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_app.DisplayAlerts = False

        for indice, ruta_excel in enumerate(archivos_excel, start=1):
            _notificar(
                progreso_cb,
                f"[{indice}/{len(archivos_excel)}] Leyendo: {ruta_excel.name}",
            )
            encabezados, filas = leer_registros_excel_com(excel_app, ruta_excel)

            if encabezados_maestros is None:
                encabezados_maestros = encabezados
            elif [c.casefold() for c in encabezados] != [
                c.casefold() for c in encabezados_maestros
            ]:
                raise ValueError(
                    f"La estructura de columnas de '{ruta_excel.name}' no coincide "
                    f"con el primer archivo procesado ('{archivos_excel[0].name}')."
                )

            registros_consolidados.extend(filas)
            _notificar(
                progreso_cb,
                f"   -> {len(filas)} filas leídas (acumulado: {len(registros_consolidados)})",
            )

        if encabezados_maestros is None or not registros_consolidados:
            raise ValueError(
                "No se encontraron registros de alarmas en los archivos Excel seleccionados."
            )

        libro_consolidado = excel_app.Workbooks.Add()
        while libro_consolidado.Worksheets.Count > 1:
            libro_consolidado.Worksheets(libro_consolidado.Worksheets.Count).Delete()

        hoja_destino = libro_consolidado.Worksheets(1)
        hoja_destino.Name = HOJA_DETALLES

        num_columnas = len(encabezados_maestros)
        hoja_destino.Range(
            hoja_destino.Cells(FILA_ENCABEZADOS, 1),
            hoja_destino.Cells(FILA_ENCABEZADOS, num_columnas),
        ).Value = (tuple(encabezados_maestros),)

        hoja_destino.Range(
            hoja_destino.Cells(FILA_INICIO_DATOS, 1),
            hoja_destino.Cells(
                FILA_INICIO_DATOS + len(registros_consolidados) - 1,
                num_columnas,
            ),
        ).Value = tuple(registros_consolidados)

        libro_consolidado.SaveAs(
            str(ruta_consolidado),
            FileFormat=XL_OPENXML_WORKBOOK,
        )

        return encabezados_maestros, registros_consolidados, ruta_consolidado

    finally:
        if libro_consolidado is not None:
            libro_consolidado.Close(SaveChanges=False)
        if excel_app is not None:
            excel_app.Quit()


def agrupar_alarmas_mensuales(
    encabezados: list[str],
    registros: list[tuple],
    descripciones: dict[str, str],
) -> dict[str, dict]:
    """
    Agrupa los registros consolidados por alarma (sin duplicar entre semanas),
    cuenta 1 incidencia por fila válida según (MO Name, Location Info) y
    ordena las alarmas alfabéticamente.
    """
    columnas = {nombre.casefold(): idx for idx, nombre in enumerate(encabezados)}
    idx_name = columnas[CAMPO_NAME.casefold()]
    idx_mo = columnas[CAMPO_MO.casefold()]
    idx_location = columnas[CAMPO_LOCATION.casefold()]

    nombres_canonicos_json = {
        normalizar_nombre_clave(k): k.strip().rstrip(":").strip()
        for k in descripciones
    }

    agrupado_por_clave: dict[str, dict] = {}

    for fila in registros:
        valor_name = fila[idx_name]
        if valor_name is None:
            continue

        nombre_raw = str(valor_name).strip()
        if not nombre_raw:
            continue

        clave = normalizar_nombre_clave(nombre_raw)

        if clave not in agrupado_por_clave:
            nombre_mostrar = nombres_canonicos_json.get(clave, nombre_raw)
            agrupado_por_clave[clave] = {
                "nombre": nombre_mostrar,
                "filas": [],
                "conteos": defaultdict(int),
                "total": 0,
            }

        valor_mo = fila[idx_mo]
        valor_loc = fila[idx_location]

        equipo = str(valor_mo).strip() if valor_mo is not None else ""
        location = str(valor_loc).strip() if valor_loc is not None else ""

        agrupado_por_clave[clave]["filas"].append(fila)
        agrupado_por_clave[clave]["conteos"][(equipo, location)] += 1
        agrupado_por_clave[clave]["total"] += 1

    if not agrupado_por_clave:
        raise ValueError(
            "No se detectaron alarmas válidas tras consolidar los archivos Excel."
        )

    alarmas_ordenadas: dict[str, dict] = {}
    for _, datos in sorted(
        agrupado_por_clave.items(),
        key=lambda item: item[1]["nombre"].casefold(),
    ):
        alarmas_ordenadas[datos["nombre"]] = datos

    return alarmas_ordenadas


def generar_pivots_temporales(
    ruta_consolidado: Path,
    encabezados: list[str],
    alarmas: dict[str, dict],
    carpeta_temporal: Path,
    progreso_cb: Callable[[str], None] | None = None,
) -> Path:
    """
    Genera en la carpeta temporal el libro auxiliar con hojas de datos y
    tablas dinámicas nativas de Excel para cada alarma consolidada del mes.
    """
    excel_app = None
    libro = None

    ruta_pivots = carpeta_temporal / "pivots_mensual_temporal.xlsx"
    columnas = {nombre.casefold(): idx for idx, nombre in enumerate(encabezados)}
    idx_location = columnas[CAMPO_LOCATION.casefold()]

    encabezados_pivot = encabezados.copy()
    encabezados_pivot[idx_location] = "Location Info Rows"
    encabezados_pivot.append("Location Info")
    columna_auxiliar = len(encabezados_pivot)

    try:
        excel_app = win32.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_app.DisplayAlerts = False

        libro = excel_app.Workbooks.Open(
            str(ruta_consolidado),
            UpdateLinks=0,
        )

        nombres_hojas_usados = {
            hoja.Name.casefold() for hoja in libro.Worksheets
        }

        for numero, (nombre_alarma, datos_alarma) in enumerate(
            alarmas.items(),
            start=1,
        ):
            filas = datos_alarma["filas"]

            hoja_datos = libro.Worksheets.Add()
            hoja_datos.Name = f"Datos_{numero:03d}"

            hoja_datos.Range(
                hoja_datos.Cells(FILA_ENCABEZADOS, 1),
                hoja_datos.Cells(FILA_ENCABEZADOS, columna_auxiliar),
            ).Value = (tuple(encabezados_pivot),)

            datos_excel = [
                tuple(list(registro) + [registro[idx_location]])
                for registro in filas
            ]

            ultima_fila_datos = FILA_ENCABEZADOS + len(datos_excel)
            hoja_datos.Range(
                hoja_datos.Cells(FILA_INICIO_DATOS, 1),
                hoja_datos.Cells(ultima_fila_datos, columna_auxiliar),
            ).Value = tuple(datos_excel)

            hoja_pivot = libro.Worksheets.Add()
            nombre_pestana = nombre_hoja_seguro(
                nombre_alarma,
                nombres_hojas_usados,
            )
            hoja_pivot.Name = nombre_pestana

            direccion = (
                f"'[{ruta_consolidado.name}]{hoja_datos.Name}'!"
                f"R{FILA_ENCABEZADOS}C1:R{ultima_fila_datos}C{columna_auxiliar}"
            )

            cache = libro.PivotCaches().Create(
                SourceType=XL_DATABASE,
                SourceData=direccion,
            )
            pivot = cache.CreatePivotTable(
                TableDestination=hoja_pivot.Range("A3"),
                TableName=f"Pivot_{numero:03d}",
            )

            campo_mo = pivot.PivotFields(CAMPO_MO)
            campo_mo.Orientation = XL_ROW_FIELD
            campo_mo.Position = 1

            campo_location = pivot.PivotFields("Location Info Rows")
            campo_location.Orientation = XL_ROW_FIELD
            campo_location.Position = 2

            campo_cantidad = pivot.PivotFields("Location Info")
            campo_cantidad.Orientation = XL_DATA_FIELD
            campo_cantidad.Function = XL_COUNT

            pivot.RowAxisLayout(XL_COMPACT_ROW)
            campo_mo.Subtotals = (False,) * 12
            pivot.RefreshTable()
            hoja_pivot.Columns.AutoFit()

            hoja_datos.Visible = XL_SHEET_VERY_HIDDEN
            _notificar(
                progreso_cb,
                f"   -> Tabla dinámica temporal generada: {nombre_alarma} ({datos_alarma['total']})",
            )

        libro.SaveAs(
            str(ruta_pivots),
            FileFormat=XL_OPENXML_WORKBOOK,
        )
        return ruta_pivots

    finally:
        if libro is not None:
            libro.Close(SaveChanges=False)
        if excel_app is not None:
            excel_app.Quit()


# ==========================================================
# 4. DESCRIPCIONES JSON (SOLO LECTURA)
# ==========================================================

def cargar_descripciones(ruta_json: Path) -> dict[str, str]:
    """Carga el catálogo JSON de descripciones sin modificarlo."""
    with open(ruta_json, "r", encoding="utf-8") as archivo:
        contenido = json.load(archivo)

    if not isinstance(contenido, dict):
        raise ValueError(
            "El archivo descripciones_alarmas.json debe contener un objeto JSON (clave: descripción)."
        )

    return {str(k): ("" if v is None else str(v)) for k, v in contenido.items()}


def obtener_descripcion(
    descripciones: dict[str, str],
    nombre_alarma: str,
) -> str:
    """Obtiene la descripción de una alarma o cadena vacía si no existe."""
    clave_buscada = normalizar_nombre_clave(nombre_alarma)
    for nombre, descripcion in descripciones.items():
        if normalizar_nombre_clave(nombre) == clave_buscada:
            return descripcion
    return ""


# ==========================================================
# 5. MANIPULACIÓN SEGURA DE PLANTILLA WORD MENSUAL
# ==========================================================

def obtener_texto_xml(elemento) -> str:
    return "".join(
        nodo.text or ""
        for nodo in elemento.iter(qn("w:t"))
    ).strip()


def es_parrafo_xml(elemento) -> bool:
    return elemento.tag == qn("w:p")


def localizar_zona_mensual(documento: Document):
    """
    Localiza exactamente un marcador [[INICIO]] y un marcador [[FIN]]
    en el cuerpo del documento Word.
    """
    inicio_el = None
    fin_el = None

    for elemento in list(documento.element.body):
        if not es_parrafo_xml(elemento):
            continue

        texto = obtener_texto_xml(elemento)

        if texto == MARCADOR_ZONA_INICIO:
            if inicio_el is not None:
                raise ValueError(
                    f"Se encontró más de un marcador '{MARCADOR_ZONA_INICIO}' en la plantilla."
                )
            inicio_el = elemento

        elif texto == MARCADOR_ZONA_FIN:
            if inicio_el is None:
                raise ValueError(
                    f"Se encontró '{MARCADOR_ZONA_FIN}' antes de '{MARCADOR_ZONA_INICIO}'."
                )
            if fin_el is not None:
                raise ValueError(
                    f"Se encontró más de un marcador '{MARCADOR_ZONA_FIN}' en la plantilla."
                )
            fin_el = elemento

    if inicio_el is None or fin_el is None:
        raise ValueError(
            f"La plantilla Word debe contener ambos marcadores: "
            f"'{MARCADOR_ZONA_INICIO}' y '{MARCADOR_ZONA_FIN}'."
        )

    return inicio_el, fin_el


def limpiar_contenido_entre_marcadores(inicio_el, fin_el) -> None:
    """
    Elimina exclusivamente los elementos XML ubicados entre [[INICIO]] y [[FIN]].
    No altera nada fuera de esa zona.
    """
    actual = inicio_el.getnext()
    while actual is not None and actual is not fin_el:
        siguiente = actual.getnext()
        actual.getparent().remove(actual)
        actual = siguiente


def aplicar_fondo_celda(celda, color_hex: str) -> None:
    propiedades = celda._tc.get_or_add_tcPr()
    sombreado = propiedades.find(qn("w:shd"))
    if sombreado is None:
        sombreado = OxmlElement("w:shd")
        propiedades.append(sombreado)
    sombreado.set(qn("w:fill"), color_hex)


def escribir_celda(
    celda,
    texto: str | int,
    negrita: bool = False,
    centrado: bool = False,
    sangria: bool = False,
) -> None:
    celda.text = str(texto)
    celda.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for parrafo in celda.paragraphs:
        parrafo.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if centrado else WD_ALIGN_PARAGRAPH.LEFT
        )
        if sangria:
            parrafo.paragraph_format.left_indent = Pt(18)

        for run in parrafo.runs:
            run.font.name = FUENTE_TABLA
            run.font.size = Pt(TAMANO_TABLA)
            run.font.bold = negrita


def aplicar_bordes_tabla(tabla) -> None:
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
        borde.set(qn("w:color"), COLOR_BORDE)


def crear_tabla_alarma_word(documento: Document, datos_alarma: dict):
    """Construye la tabla Word con el desglose mensual por MO Name y Location Info."""
    conteos = datos_alarma["conteos"]
    total = datos_alarma["total"]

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

    for indice, titulo in enumerate(("MO Name", "Cantidad")):
        celda = tabla.rows[0].cells[indice]
        escribir_celda(celda, titulo, negrita=True, centrado=True)
        aplicar_fondo_celda(celda, COLOR_AZUL)

    for equipo in sorted(grupos, key=lambda val: val.casefold()):
        ubicaciones = sorted(
            grupos[equipo],
            key=lambda elem: elem[0].casefold(),
        )
        subtotal = sum(cant for _, cant in ubicaciones)

        celdas_equipo = tabla.add_row().cells
        escribir_celda(celdas_equipo[0], equipo, negrita=True)
        escribir_celda(celdas_equipo[1], subtotal, negrita=True, centrado=True)
        for celda in celdas_equipo:
            aplicar_fondo_celda(celda, COLOR_AZUL)

        for location, cantidad in ubicaciones:
            celdas_loc = tabla.add_row().cells
            escribir_celda(celdas_loc[0], location, sangria=True)
            escribir_celda(celdas_loc[1], cantidad, centrado=True)

    celdas_total = tabla.add_row().cells
    escribir_celda(celdas_total[0], "Total General", negrita=True)
    escribir_celda(celdas_total[1], total, negrita=True, centrado=True)
    for celda in celdas_total:
        aplicar_fondo_celda(celda, COLOR_AZUL)

    aplicar_bordes_tabla(tabla)
    return tabla


def crear_parrafo_xml(
    documento: Document,
    texto: str = "",
    negrita: bool = False,
    tamano_pt: int | None = None,
):
    parrafo = documento.add_paragraph()
    if texto:
        run = parrafo.add_run(texto)
        run.bold = negrita
        if tamano_pt is not None:
            run.font.size = Pt(tamano_pt)

    elemento = parrafo._p
    elemento.getparent().remove(elemento)
    return elemento


def insertar_bloque_alarma_mensual(
    documento: Document,
    referencia_fin_zona,
    nombre_alarma: str,
    descripcion_texto: str,
    datos_alarma: dict,
) -> None:
    """
    Inserta un bloque estructurado con marcadores internos antes de [[FIN]]:
      [[INICIO_ALARMA]]
      Nombre de la alarma:
      Descripción
      {{TABLA_ALARMA}}
      <Tabla>
      [[FIN_ALARMA]]
    """
    referencia_fin_zona.addprevious(
        crear_parrafo_xml(documento, MARCADOR_BLOQUE_INICIO)
    )

    referencia_fin_zona.addprevious(
        crear_parrafo_xml(
            documento,
            f"{nombre_alarma}:",
            negrita=True,
            tamano_pt=TAMANO_TITULO_ALARMA,
        )
    )

    referencia_fin_zona.addprevious(
        crear_parrafo_xml(documento, descripcion_texto)
    )

    referencia_fin_zona.addprevious(
        crear_parrafo_xml(documento, MARCADOR_BLOQUE_TABLA)
    )

    tabla = crear_tabla_alarma_word(documento, datos_alarma)
    tabla_xml = tabla._tbl
    tabla_xml.getparent().remove(tabla_xml)
    referencia_fin_zona.addprevious(tabla_xml)

    referencia_fin_zona.addprevious(
        crear_parrafo_xml(documento, MARCADOR_BLOQUE_FIN)
    )

    referencia_fin_zona.addprevious(crear_parrafo_xml(documento, ""))


def eliminar_todos_los_marcadores(documento: Document) -> None:
    """Elimina todos los marcadores de zona y de bloque antes de guardar el Word final."""
    marcadores = {
        MARCADOR_ZONA_INICIO,
        MARCADOR_ZONA_FIN,
        MARCADOR_BLOQUE_INICIO,
        MARCADOR_BLOQUE_TABLA,
        MARCADOR_BLOQUE_FIN,
    }
    for elemento in list(documento.element.body):
        if es_parrafo_xml(elemento) and obtener_texto_xml(elemento) in marcadores:
            elemento.getparent().remove(elemento)


def construir_word_mensual(
    ruta_plantilla: Path,
    alarmas: dict[str, dict],
    descripciones: dict[str, str],
    ruta_word_temporal: Path,
    progreso_cb: Callable[[str], None] | None = None,
) -> Path:
    """
    Abre la plantilla mensual, reemplaza únicamente la zona entre [[INICIO]] y [[FIN]],
    inserta los bloques de alarmas ordenados alfabéticamente y limpia los marcadores.
    """
    documento = Document(str(ruta_plantilla))

    inicio_zona, fin_zona = localizar_zona_mensual(documento)
    limpiar_contenido_entre_marcadores(inicio_zona, fin_zona)

    for nombre_alarma, datos_alarma in alarmas.items():
        descripcion = obtener_descripcion(descripciones, nombre_alarma)
        insertar_bloque_alarma_mensual(
            documento=documento,
            referencia_fin_zona=fin_zona,
            nombre_alarma=nombre_alarma,
            descripcion_texto=descripcion,
            datos_alarma=datos_alarma,
        )
        _notificar(
            progreso_cb,
            f"   -> Bloque Word insertado: {nombre_alarma} ({datos_alarma['total']} incidencias)",
        )

    eliminar_todos_los_marcadores(documento)
    documento.save(str(ruta_word_temporal))
    return ruta_word_temporal


# ==========================================================
# 6. ORQUESTADOR PRINCIPAL (PREPARADO PARA FUTURA GUI)
# ==========================================================

def generar_informe_mensual(
    rutas_excel: Iterable[str | Path] | None = None,
    ruta_plantilla: str | Path | None = None,
    ruta_json: str | Path | None = None,
    ruta_salida: str | Path | None = None,
    progreso_cb: Callable[[str], None] | None = None,
) -> Path:
    """
    Ejecuta el flujo completo de generación del informe mensual WLAN.

    Parámetros pensados para reutilización directa desde una GUI:
      - rutas_excel: Lista de rutas a los DA_WLAN semanales. Si es None, busca en data/.
      - ruta_plantilla: Ruta a plantilla_mensual.docx.
      - ruta_json: Ruta a descripciones_alarmas.json.
      - ruta_salida: Ruta final del Word (por defecto output/WLAN_mensual.docx).
      - progreso_cb: Función opcional callback(str) para mostrar logs en una interfaz.
    """
    plantilla_path = (
        Path(ruta_plantilla).resolve()
        if ruta_plantilla is not None
        else PLANTILLA_MENSUAL_DEFECTO.resolve()
    )
    json_path = (
        Path(ruta_json).resolve()
        if ruta_json is not None
        else JSON_DESCRIPCIONES_DEFECTO.resolve()
    )
    salida_path = (
        Path(ruta_salida).resolve()
        if ruta_salida is not None
        else WORD_SALIDA_DEFECTO.resolve()
    )

    _notificar(progreso_cb, "==============================================")
    _notificar(progreso_cb, "GENERACIÓN DE INFORME MENSUAL WLAN")
    _notificar(progreso_cb, "==============================================")

    archivos_excel = resolver_archivos_excel(rutas_excel)
    validar_archivos_auxiliares(plantilla_path, json_path)

    _notificar(
        progreso_cb,
        f"Archivos Excel seleccionados ({len(archivos_excel)}):",
    )
    for archivo in archivos_excel:
        _notificar(progreso_cb, f" - {archivo.name}")

    descripciones = cargar_descripciones(json_path)

    with tempfile.TemporaryDirectory(prefix="wlan_mensual_") as dir_temp_str:
        carpeta_temporal = Path(dir_temp_str)

        _notificar(progreso_cb, "\n[1/4] Consolidando archivos Excel semanales...")
        encabezados, registros, ruta_consolidado = consolidar_archivos_excel(
            archivos_excel=archivos_excel,
            carpeta_temporal=carpeta_temporal,
            progreso_cb=progreso_cb,
        )

        _notificar(progreso_cb, "\n[2/4] Agrupando incidencias mensuales por alarma...")
        alarmas = agrupar_alarmas_mensuales(
            encabezados=encabezados,
            registros=registros,
            descripciones=descripciones,
        )
        _notificar(
            progreso_cb,
            f"Total de tipos de alarma únicos en el mes: {len(alarmas)}",
        )

        _notificar(progreso_cb, "\n[3/4] Generando tablas dinámicas temporales en Excel...")
        generar_pivots_temporales(
            ruta_consolidado=ruta_consolidado,
            encabezados=encabezados,
            alarmas=alarmas,
            carpeta_temporal=carpeta_temporal,
            progreso_cb=progreso_cb,
        )

        _notificar(progreso_cb, "\n[4/4] Generando documento Word mensual...")
        ruta_word_temporal = carpeta_temporal / "WLAN_mensual_borrador.docx"
        construir_word_mensual(
            ruta_plantilla=plantilla_path,
            alarmas=alarmas,
            descripciones=descripciones,
            ruta_word_temporal=ruta_word_temporal,
            progreso_cb=progreso_cb,
        )

        salida_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ruta_word_temporal, salida_path)

    _notificar(progreso_cb, "\n==============================================")
    _notificar(progreso_cb, f"INFORME MENSUAL GENERADO: {salida_path}")
    _notificar(progreso_cb, "Archivos temporales eliminados correctamente.")
    _notificar(progreso_cb, "==============================================")

    return salida_path


# ==========================================================
# 7. PUNTO DE ENTRADA POR CONSOLA
# ==========================================================

if __name__ == "__main__":
    try:
        generar_informe_mensual()
    except Exception as error:
        print(f"\n[ERROR] No se pudo completar el informe mensual: {error}")
        traceback.print_exc()