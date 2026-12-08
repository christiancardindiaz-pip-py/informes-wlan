from pathlib import Path
from collections import defaultdict
from typing import Callable
import shutil
import tempfile
import traceback
import re
import json

import win32com.client as win32

from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


# ==========================================================
# 1. RUTAS POR DEFECTO Y CONSTANTES
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

PATRON_EXCEL_SEMANAL = "DA_WLAN_*.xls*"
PLANTILLA_WORD_DEFECTO = DATA_DIR / "plantilla_semanal.docx"
WORD_RESULTADO_DEFECTO = OUTPUT_DIR / "WLAN_semanal.docx"
ARCHIVO_DESCRIPCIONES_DEFECTO = DATA_DIR / "descripciones_alarmas.json"


# ==========================================================
# 2. CONSTANTES DE EXCEL
# ==========================================================

XL_UP = -4162
XL_TO_LEFT = -4159
XL_DATABASE = 1

XL_ROW_FIELD = 1
XL_DATA_FIELD = 4

XL_COUNT = -4112
XL_COMPACT_ROW = 0

XL_SHEET_VERY_HIDDEN = 2
XL_OPENXML_WORKBOOK = 51


# ==========================================================
# 3. CONFIGURACIÓN DE WORD
# ==========================================================

MARCADOR_INICIO = "[[INICIO_ALARMA]]"
MARCADOR_TABLA = "{{TABLA_ALARMA}}"
MARCADOR_FIN = "[[FIN_ALARMA]]"

COLOR_AZUL = "D9EAF7"

CAMPO_NAME = "Name"
CAMPO_MO = "MO Name"
CAMPO_LOCATION = "Location Info"

FUENTE_TABLA = "Arial"
TAMANO_TABLA = 9


# ==========================================================
# 4. FUNCIONES AUXILIARES DE EXCEL Y RUTAS
# ==========================================================

def _notificar(
    callback: Callable[[str], None] | None,
    mensaje: str,
) -> None:
    """Envía mensajes a consola y, si existe, a un callback (futura GUI)."""
    print(mensaje)
    if callback is not None:
        callback(mensaje)


def resolver_excel_semanal(
    ruta_excel: str | Path | None = None,
    directorio_datos: str | Path = DATA_DIR,
) -> Path:
    """
    Resuelve el archivo Excel semanal DA_WLAN_*.
    - Si se pasa ruta_excel explícitamente, valida que exista.
    - Si es None, busca en data/ archivos que empiecen por DA_WLAN_.
    """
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
            f"No se encontró ningún archivo que empiece con 'DA_WLAN_' en: {carpeta}"
        )

    if len(coincidencias) > 1:
        nombres = ", ".join(p.name for p in coincidencias)
        raise ValueError(
            f"Se encontraron múltiples archivos 'DA_WLAN_' en {carpeta}: {nombres}. "
            "Deja solo uno en data/ o especifica ruta_excel."
        )

    return coincidencias[0]


def normalizar_nombre(nombre):
    """Normaliza nombres de alarmas para comparaciones y agrupaciones sin mayúsculas ni ':' final."""
    return (
        str(nombre)
        .strip()
        .rstrip(":")
        .strip()
        .casefold()
    )


def limpiar_nombre_visible(nombre):
    """Limpia espacios sobrantes y ':' final conservando el texto legible."""
    return str(nombre).strip().rstrip(":").strip()


def cargar_descripciones(archivo_descripciones: Path = ARCHIVO_DESCRIPCIONES_DEFECTO):

    if not archivo_descripciones.exists():

        raise FileNotFoundError(
            f"No se encontró el archivo: {archivo_descripciones}"
        )

    with open(
        archivo_descripciones,
        "r",
        encoding="utf-8"
    ) as archivo:

        descripciones = json.load(archivo)

    if not isinstance(descripciones, dict):

        raise ValueError(
            "El JSON debe contener un objeto con alarmas y descripciones."
        )

    return descripciones


def obtener_descripcion(descripciones, nombre_alarma):
    clave_buscada = normalizar_nombre(nombre_alarma)

    for nombre, descripcion in descripciones.items():
        if normalizar_nombre(nombre) == clave_buscada:
            return descripcion

    return ""


def normalizar_encabezados(encabezados):

    usados = set()
    resultado = []

    for indice, valor in enumerate(encabezados, start=1):

        if valor is None or str(valor).strip() == "":
            nombre = f"Campo_{indice}"
        else:
            nombre = str(valor).strip()

        nombre_original = nombre
        contador = 2

        while nombre.casefold() in usados:

            nombre = f"{nombre_original}_{contador}"
            contador += 1

        usados.add(nombre.casefold())
        resultado.append(nombre)

    return resultado


def nombre_hoja_seguro(nombre, usados):

    nombre = re.sub(
        r'[\[\]:*?/\\]',
        '_',
        str(nombre)
    )

    nombre = nombre.strip().strip("'")

    if not nombre:
        nombre = "Alarma"

    nombre = nombre[:31]

    nombre_original = nombre
    contador = 2

    while nombre.casefold() in usados:

        sufijo = f"_{contador}"

        nombre = (
            nombre_original[:31 - len(sufijo)]
            + sufijo
        )

        contador += 1

    usados.add(nombre.casefold())

    return nombre


# ==========================================================
# 5. LEER EXCEL Y PROCESAR TABLAS DINÁMICAS (TEMPORALES)
# ==========================================================

def analizar_excel_semanal(
    ruta_excel_original: Path,
    carpeta_temporal: Path,
    descripciones: dict | None = None,
    progreso_cb: Callable[[str], None] | None = None,
):
    """
    Lee el Excel semanal DA_WLAN_* sin modificar el original, normaliza y agrupa
    las alarmas igual que el mensual, genera tablas dinámicas en un archivo
    temporal dentro de carpeta_temporal (nunca en output/) y devuelve el
    diccionario de alarmas agrupadas ordenado alfabéticamente.
    """
    excel = None
    libro = None

    alarmas = {}
    excel_temporal = carpeta_temporal / "entrada_temporal.xlsx"
    excel_pivots_temp = carpeta_temporal / "pivots_semanal_temporal.xlsx"

    try:
        shutil.copy2(
            ruta_excel_original,
            excel_temporal
        )

        excel = win32.DispatchEx(
            "Excel.Application"
        )

        excel.Visible = False
        excel.DisplayAlerts = False

        libro = excel.Workbooks.Open(
            str(excel_temporal),
            UpdateLinks=0
        )

        hoja_original = libro.Worksheets(
            "Detalles Alarmas"
        )

        ultima_fila = hoja_original.Cells(
            hoja_original.Rows.Count,
            4
        ).End(XL_UP).Row

        ultima_columna = hoja_original.Cells(
            4,
            hoja_original.Columns.Count
        ).End(XL_TO_LEFT).Column

        _notificar(progreso_cb, "\n======================================")
        _notificar(progreso_cb, "LECTURA DEL EXCEL SEMANAL")
        _notificar(progreso_cb, "======================================")
        _notificar(progreso_cb, f"Archivo: {ruta_excel_original.name}")
        _notificar(progreso_cb, f"Última fila: {ultima_fila}")
        _notificar(progreso_cb, f"Última columna: {ultima_columna}")

        if ultima_fila < 5:

            raise ValueError(
                "La hoja Detalles Alarmas no contiene registros."
            )

        encabezados_originales = hoja_original.Range(
            hoja_original.Cells(4, 1),
            hoja_original.Cells(4, ultima_columna)
        ).Value[0]

        encabezados = normalizar_encabezados(
            encabezados_originales
        )

        hoja_original.Range(
            hoja_original.Cells(4, 1),
            hoja_original.Cells(4, ultima_columna)
        ).Value = (tuple(encabezados),)

        columnas = {
            nombre.casefold(): indice
            for indice, nombre in enumerate(encabezados)
        }

        for campo in (
            CAMPO_NAME,
            CAMPO_MO,
            CAMPO_LOCATION
        ):

            if campo.casefold() not in columnas:

                raise ValueError(
                    f"No se encontró la columna: {campo}"
                )

        indice_name = columnas[CAMPO_NAME.casefold()]
        indice_mo = columnas[CAMPO_MO.casefold()]
        indice_location = columnas[CAMPO_LOCATION.casefold()]

        registros = hoja_original.Range(
            hoja_original.Cells(5, 1),
            hoja_original.Cells(
                ultima_fila,
                ultima_columna
            )
        ).Value

        nombres_canonicos_json = {
            normalizar_nombre(k): limpiar_nombre_visible(k)
            for k in (descripciones or {})
        }

        agrupado_por_clave = {}

        for registro in registros:

            nombre_alarma = registro[indice_name]

            if nombre_alarma is None:
                continue

            nombre_limpio = limpiar_nombre_visible(nombre_alarma)

            if not nombre_limpio:
                continue

            clave = normalizar_nombre(nombre_limpio)

            if clave not in agrupado_por_clave:

                nombre_mostrar = nombres_canonicos_json.get(
                    clave,
                    nombre_limpio
                )

                agrupado_por_clave[clave] = {
                    "nombre": nombre_mostrar,
                    "filas": [],
                    "conteos": defaultdict(int),
                    "total": 0
                }

            equipo = registro[indice_mo]
            location = registro[indice_location]

            equipo = (
                str(equipo).strip()
                if equipo is not None
                else ""
            )

            location = (
                str(location).strip()
                if location is not None
                else ""
            )

            agrupado_por_clave[clave]["filas"].append(
                registro
            )

            agrupado_por_clave[clave]["conteos"][
                (equipo, location)
            ] += 1

            agrupado_por_clave[clave]["total"] += 1

        if not agrupado_por_clave:

            raise ValueError(
                "No se encontraron alarmas en el Excel."
            )

        for _, datos in sorted(
            agrupado_por_clave.items(),
            key=lambda item: item[1]["nombre"].casefold()
        ):
            alarmas[datos["nombre"]] = datos

        _notificar(progreso_cb, "\nALARMAS DETECTADAS (NORMALIZADAS):")

        for nombre, datos in alarmas.items():

            _notificar(
                progreso_cb,
                f"{nombre}: {datos['total']} registros"
            )

        _notificar(
            progreso_cb,
            f"\nTotal de alarmas: {len(alarmas)}"
        )

        encabezados_pivot = encabezados.copy()

        encabezados_pivot[indice_location] = (
            "Location Info Rows"
        )

        encabezados_pivot.append("Location Info")

        columna_auxiliar = ultima_columna + 1

        nombres_hojas_usados = {
            hoja.Name.casefold()
            for hoja in libro.Worksheets
        }

        for numero, (nombre_alarma, datos_alarma) in enumerate(
            alarmas.items(),
            start=1
        ):

            filas = datos_alarma["filas"]

            hoja_datos = libro.Worksheets.Add()

            hoja_datos.Name = f"Datos_{numero:03d}"

            hoja_datos.Range(
                hoja_datos.Cells(4, 1),
                hoja_datos.Cells(
                    4,
                    columna_auxiliar
                )
            ).Value = (tuple(encabezados_pivot),)

            datos_excel = []

            for registro in filas:

                fila = list(registro)

                fila.append(
                    registro[indice_location]
                )

                datos_excel.append(
                    tuple(fila)
                )

            hoja_datos.Range(
                hoja_datos.Cells(5, 1),
                hoja_datos.Cells(
                    4 + len(datos_excel),
                    columna_auxiliar
                )
            ).Value = tuple(datos_excel)

            hoja_pivot = libro.Worksheets.Add()

            nombre_pestana = nombre_hoja_seguro(
                nombre_alarma,
                nombres_hojas_usados
            )

            hoja_pivot.Name = nombre_pestana

            ultima_fila_datos = 4 + len(datos_excel)

            direccion = (
                f"'[{excel_temporal.name}]"
                f"{hoja_datos.Name}'!"
                f"R4C1:R{ultima_fila_datos}"
                f"C{columna_auxiliar}"
            )

            cache = libro.PivotCaches().Create(
                SourceType=XL_DATABASE,
                SourceData=direccion
            )

            pivot = cache.CreatePivotTable(
                TableDestination=hoja_pivot.Range("A3"),
                TableName=f"Pivot_{numero:03d}"
            )

            campo_mo = pivot.PivotFields("MO Name")

            campo_mo.Orientation = XL_ROW_FIELD
            campo_mo.Position = 1

            campo_location = pivot.PivotFields(
                "Location Info Rows"
            )

            campo_location.Orientation = XL_ROW_FIELD
            campo_location.Position = 2

            campo_cantidad = pivot.PivotFields(
                "Location Info"
            )

            campo_cantidad.Orientation = XL_DATA_FIELD
            campo_cantidad.Function = XL_COUNT

            pivot.RowAxisLayout(XL_COMPACT_ROW)

            campo_mo.Subtotals = (False,) * 12

            pivot.RefreshTable()

            hoja_pivot.Columns.AutoFit()

            hoja_datos.Visible = XL_SHEET_VERY_HIDDEN

        libro.SaveAs(
            str(excel_pivots_temp),
            FileFormat=XL_OPENXML_WORKBOOK
        )

        return alarmas

    finally:

        if libro is not None:
            libro.Close(SaveChanges=False)

        if excel is not None:
            excel.Quit()


# ==========================================================
# 6. FUNCIONES AUXILIARES DE WORD
# ==========================================================

def obtener_texto(elemento):

    return "".join(
        nodo.text or ""
        for nodo in elemento.iter(qn("w:t"))
    ).strip()


def es_parrafo(elemento):

    return elemento.tag == qn("w:p")


# ==========================================================
# 7. IDENTIFICAR BLOQUES DE ALARMAS
# ==========================================================

def obtener_bloques_alarmas(documento):

    elementos = list(documento.element.body)

    bloques = []

    inicio = None

    for elemento in elementos:

        if not es_parrafo(elemento):
            continue

        texto = obtener_texto(elemento)

        if texto == MARCADOR_INICIO:

            if inicio is not None:

                raise ValueError(
                    "Hay marcadores de inicio anidados."
                )

            inicio = elemento

        elif texto == MARCADOR_FIN:

            if inicio is None:

                raise ValueError(
                    "Hay un marcador de cierre sin inicio."
                )

            bloques.append({
                "inicio": inicio,
                "fin": elemento
            })

            inicio = None

    if inicio is not None:

        raise ValueError(
            "Hay un bloque de alarma sin marcador de cierre."
        )

    return bloques


def obtener_nombre_bloque(bloque):

    elemento = bloque["inicio"].getnext()

    while elemento is not None:

        if elemento is bloque["fin"]:
            break

        if es_parrafo(elemento):

            texto = obtener_texto(elemento)

            if texto and texto != MARCADOR_TABLA:

                return texto.rstrip(":").strip()

        elemento = elemento.getnext()

    raise ValueError(
        "No se pudo identificar el nombre de una alarma."
    )


def obtener_marcador_tabla(bloque):

    elemento = bloque["inicio"].getnext()

    while elemento is not None:

        if elemento is bloque["fin"]:
            break

        if (
            es_parrafo(elemento)
            and obtener_texto(elemento) == MARCADOR_TABLA
        ):

            return elemento

        elemento = elemento.getnext()

    raise ValueError(
        "No se encontró el marcador de tabla."
    )


def actualizar_descripcion_bloque(
    documento,
    bloque,
    descripcion_texto
):
    elemento = bloque["inicio"].getnext()

    parrafos = []

    while elemento is not None and elemento is not bloque["fin"]:

        if es_parrafo(elemento):
            texto = obtener_texto(elemento)

            if texto == MARCADOR_TABLA:
                break

            parrafos.append(elemento)

            if len(parrafos) == 2:
                parrafo = Paragraph(elemento, documento)
                parrafo.text = descripcion_texto
                return

        elemento = elemento.getnext()

    raise ValueError(
        "No se encontró el párrafo de descripción de la alarma."
    )


# ==========================================================
# 8. FORMATO DE TABLAS WORD
# ==========================================================

def aplicar_fondo(celda, color):

    propiedades = celda._tc.get_or_add_tcPr()

    sombreado = propiedades.find(qn("w:shd"))

    if sombreado is None:

        sombreado = OxmlElement("w:shd")

        propiedades.append(sombreado)

    sombreado.set(qn("w:fill"), color)


def escribir_celda(
    celda,
    texto,
    negrita=False,
    centrado=False,
    sangria=False
):

    celda.text = str(texto)

    celda.vertical_alignment = (
        WD_CELL_VERTICAL_ALIGNMENT.CENTER
    )

    for parrafo in celda.paragraphs:

        if centrado:

            parrafo.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
            )

        else:

            parrafo.alignment = (
                WD_ALIGN_PARAGRAPH.LEFT
            )

        if sangria:

            parrafo.paragraph_format.left_indent = Pt(18)

        for run in parrafo.runs:

            run.font.name = FUENTE_TABLA
            run.font.size = Pt(TAMANO_TABLA)
            run.font.bold = negrita


def aplicar_bordes(tabla):

    propiedades = tabla._tbl.tblPr

    bordes = propiedades.find(qn("w:tblBorders"))

    if bordes is None:

        bordes = OxmlElement("w:tblBorders")

        propiedades.append(bordes)

    for lado in (
        "top",
        "left",
        "bottom",
        "right",
        "insideH",
        "insideV"
    ):

        borde = bordes.find(qn(f"w:{lado}"))

        if borde is None:

            borde = OxmlElement(f"w:{lado}")

            bordes.append(borde)

        borde.set(qn("w:val"), "single")
        borde.set(qn("w:sz"), "4")
        borde.set(qn("w:color"), "B7C9D6")


# ==========================================================
# 9. CREAR TABLA WORD
# ==========================================================

def crear_tabla_word(documento, datos):

    conteos = datos["conteos"]
    total = datos["total"]

    grupos = defaultdict(list)

    for (equipo, location), cantidad in conteos.items():

        grupos[equipo].append(
            (location, cantidad)
        )

    tabla = documento.add_table(
        rows=1,
        cols=2
    )

    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = True

    try:
        tabla.style = "Table Grid"
    except KeyError:
        pass

    encabezados = [
        "MO Name",
        "Cantidad"
    ]

    for indice, titulo in enumerate(encabezados):

        celda = tabla.rows[0].cells[indice]

        escribir_celda(
            celda,
            titulo,
            negrita=True,
            centrado=True
        )

        aplicar_fondo(celda, COLOR_AZUL)

    for equipo in sorted(
        grupos,
        key=lambda valor: valor.casefold()
    ):

        ubicaciones = sorted(
            grupos[equipo],
            key=lambda elemento: elemento[0].casefold()
        )

        subtotal = sum(
            cantidad
            for _, cantidad in ubicaciones
        )

        celdas = tabla.add_row().cells

        escribir_celda(
            celdas[0],
            equipo,
            negrita=True
        )

        escribir_celda(
            celdas[1],
            subtotal,
            negrita=True,
            centrado=True
        )

        for celda in celdas:
            aplicar_fondo(celda, COLOR_AZUL)

        for location, cantidad in ubicaciones:

            celdas = tabla.add_row().cells

            escribir_celda(
                celdas[0],
                location,
                sangria=True
            )

            escribir_celda(
                celdas[1],
                cantidad,
                centrado=True
            )

    celdas = tabla.add_row().cells

    escribir_celda(
        celdas[0],
        "Total general",
        negrita=True
    )

    escribir_celda(
        celdas[1],
        total,
        negrita=True,
        centrado=True
    )

    for celda in celdas:
        aplicar_fondo(celda, COLOR_AZUL)

    aplicar_bordes(tabla)

    return tabla


# ==========================================================
# 10. ACTUALIZAR TABLA DE ALARMA EXISTENTE
# ==========================================================

def actualizar_bloque(documento, bloque, datos):

    marcador_tabla = obtener_marcador_tabla(bloque)

    marcador_fin = bloque["fin"]

    elemento = marcador_tabla.getnext()

    while elemento is not None and elemento is not marcador_fin:

        siguiente = elemento.getnext()

        elemento.getparent().remove(elemento)

        elemento = siguiente

    tabla = crear_tabla_word(
        documento,
        datos
    )

    tabla_xml = tabla._tbl

    tabla_xml.getparent().remove(tabla_xml)

    marcador_fin.addprevious(tabla_xml)


# ==========================================================
# 11. ELIMINAR BLOQUE DE ALARMA
# ==========================================================

def eliminar_bloque(bloque):

    inicio = bloque["inicio"]
    fin = bloque["fin"]

    elemento = inicio

    while elemento is not None:

        siguiente = elemento.getnext()

        elemento.getparent().remove(elemento)

        if elemento is fin:
            break

        elemento = siguiente


# ==========================================================
# 12. CREAR BLOQUE DE ALARMA NUEVA
# ==========================================================

def crear_parrafo_xml(
    documento,
    texto="",
    estilo=None,
    negrita=False
):

    parrafo = documento.add_paragraph()

    if estilo is not None:
        parrafo.style = estilo

    if texto:

        run = parrafo.add_run(texto)

        run.bold = negrita

    elemento = parrafo._p

    elemento.getparent().remove(elemento)

    return elemento


def insertar_bloque_nuevo(
    documento,
    referencia,
    nombre,
    datos,
    estilo_encabezado,
    descripcion_texto
):

    marcador_inicio = crear_parrafo_xml(
        documento,
        MARCADOR_INICIO
    )

    referencia.addprevious(marcador_inicio)

    encabezado = crear_parrafo_xml(
        documento,
        f"{nombre}:",
        estilo=estilo_encabezado,
        negrita=True
    )

    referencia.addprevious(encabezado)

    descripcion = crear_parrafo_xml(
        documento,
        descripcion_texto
    )

    referencia.addprevious(descripcion)

    marcador_tabla = crear_parrafo_xml(
        documento,
        MARCADOR_TABLA
    )

    referencia.addprevious(marcador_tabla)

    tabla = crear_tabla_word(
        documento,
        datos
    )

    tabla_xml = tabla._tbl

    tabla_xml.getparent().remove(tabla_xml)

    referencia.addprevious(tabla_xml)

    marcador_fin = crear_parrafo_xml(
        documento,
        MARCADOR_FIN
    )

    referencia.addprevious(marcador_fin)


# ==========================================================
# 13. OBTENER ESTILO DE ENCABEZADO
# ==========================================================

def obtener_estilo_encabezado(documento, bloques):

    for bloque in bloques:

        elemento = bloque["inicio"].getnext()

        while elemento is not None:

            if elemento is bloque["fin"]:
                break

            if es_parrafo(elemento):

                texto = obtener_texto(elemento)

                if texto and texto != MARCADOR_TABLA:

                    parrafo = Paragraph(
                        elemento,
                        documento
                    )

                    return parrafo.style

            elemento = elemento.getnext()

    return documento.styles["Normal"]


# ==========================================================
# 14. ENCONTRAR LUGAR PARA ALARMAS NUEVAS
# ==========================================================


def obtener_referencia_nuevas(documento):

    encabezado_huawei = None
    encabezado_nokia = None

    for elemento in list(documento.element.body):

        if not es_parrafo(elemento):
            continue

        texto = obtener_texto(elemento)
        texto_normalizado = normalizar_nombre(texto)

        if texto_normalizado == "1.2.1 huawei":
            encabezado_huawei = elemento

        elif texto_normalizado == "1.2.2 nokia":
            encabezado_nokia = elemento
            break

    if encabezado_huawei is None:
        raise ValueError(
            "No se encontró el encabezado 1.2.1 Huawei."
        )

    if encabezado_nokia is None:
        raise ValueError(
            "No se encontró el encabezado 1.2.2 Nokia."
        )

    elemento = encabezado_huawei.getnext()

    while elemento is not None and elemento is not encabezado_nokia:

        if es_parrafo(elemento):

            if obtener_texto(elemento) == MARCADOR_INICIO:
                return elemento

        elemento = elemento.getnext()

    return encabezado_nokia


# ==========================================================
# 15. ACTUALIZAR WORD CON LAS ALARMAS ACTUALES
# ==========================================================


def actualizar_word(
    alarmas,
    ruta_plantilla: Path = PLANTILLA_WORD_DEFECTO,
    archivo_descripciones: Path = ARCHIVO_DESCRIPCIONES_DEFECTO,
    ruta_salida_final: Path = WORD_RESULTADO_DEFECTO,
    carpeta_temporal: Path | None = None,
    descripciones: dict | None = None,
    progreso_cb: Callable[[str], None] | None = None,
):

    if not ruta_plantilla.exists():

        raise FileNotFoundError(
            f"No se encontró la plantilla: {ruta_plantilla}"
        )

    if descripciones is None:
        descripciones = cargar_descripciones(archivo_descripciones)

    documento = Document(str(ruta_plantilla))

    bloques = obtener_bloques_alarmas(documento)

    estilo_encabezado = obtener_estilo_encabezado(
        documento,
        bloques
    )

    alarmas_word = {}

    for bloque in bloques:

        nombre = obtener_nombre_bloque(bloque)

        clave = normalizar_nombre(nombre)

        if clave in alarmas_word:

            raise ValueError(
                f"Hay dos bloques para la alarma: {nombre}"
            )

        alarmas_word[clave] = {
            "nombre": nombre,
            "bloque": bloque
        }

    alarmas_actuales = {
        normalizar_nombre(nombre): nombre
        for nombre in alarmas
    }

    actualizar = []
    eliminar = []
    nuevas = []

    for clave, informacion in alarmas_word.items():

        if clave in alarmas_actuales:

            nombre_actual = alarmas_actuales[clave]

            actualizar.append(
                (
                    informacion["bloque"],
                    nombre_actual,
                    alarmas[nombre_actual]
                )
            )

        else:

            eliminar.append(
                informacion["bloque"]
            )

    for nombre, datos in alarmas.items():

        clave = normalizar_nombre(nombre)

        if clave not in alarmas_word:

            nuevas.append(
                (nombre, datos)
            )

    _notificar(progreso_cb, "\n======================================")
    _notificar(progreso_cb, "ACTUALIZACIÓN DEL WORD")
    _notificar(progreso_cb, "======================================")
    _notificar(progreso_cb, f"Alarmas actuales: {len(alarmas)}")
    _notificar(progreso_cb, f"Alarmas a actualizar: {len(actualizar)}")
    _notificar(progreso_cb, f"Alarmas nuevas: {len(nuevas)}")
    _notificar(progreso_cb, f"Alarmas a eliminar: {len(eliminar)}")

    for bloque, nombre, datos in actualizar:

        descripcion_texto = obtener_descripcion(
            descripciones,
            nombre
        )

        actualizar_descripcion_bloque(
            documento,
            bloque,
            descripcion_texto
        )

        actualizar_bloque(
            documento,
            bloque,
            datos
        )

        _notificar(progreso_cb, f"Actualizada: {nombre}")

    for bloque in eliminar:

        nombre = obtener_nombre_bloque(bloque)

        eliminar_bloque(bloque)

        _notificar(progreso_cb, f"Eliminada: {nombre}")

    if nuevas:

        referencia = obtener_referencia_nuevas(
            documento
        )

        for nombre, datos in nuevas:

            descripcion_texto = obtener_descripcion(
                descripciones,
                nombre
            )

            insertar_bloque_nuevo(
                documento,
                referencia,
                nombre,
                datos,
                estilo_encabezado,
                descripcion_texto
            )

            _notificar(progreso_cb, f"Nueva alarma añadida: {nombre}")

    marcadores = (
        MARCADOR_INICIO,
        MARCADOR_TABLA,
        MARCADOR_FIN
    )

    for elemento in list(documento.element.body):

        if (
            es_parrafo(elemento)
            and obtener_texto(elemento) in marcadores
        ):

            elemento.getparent().remove(elemento)

    ruta_salida_final.parent.mkdir(parents=True, exist_ok=True)

    if carpeta_temporal is not None:
        borrador_temp = carpeta_temporal / "WLAN_semanal_borrador.docx"
        documento.save(str(borrador_temp))
        shutil.copy2(borrador_temp, ruta_salida_final)
    else:
        documento.save(str(ruta_salida_final))

    _notificar(progreso_cb, "\nDocumento Word generado correctamente.")


# ==========================================================
# 16. PROCESO PRINCIPAL UNIFICADO (PREPARADO PARA GUI)
# ==========================================================

def generar_informe(
    ruta_excel: str | Path | None = None,
    ruta_plantilla: str | Path | None = None,
    archivo_descripciones: str | Path | None = None,
    ruta_salida: str | Path | None = None,
    progreso_cb: Callable[[str], None] | None = None,
) -> Path:

    plantilla = (
        Path(ruta_plantilla).resolve()
        if ruta_plantilla is not None
        else PLANTILLA_WORD_DEFECTO.resolve()
    )
    json_desc = (
        Path(archivo_descripciones).resolve()
        if archivo_descripciones is not None
        else ARCHIVO_DESCRIPCIONES_DEFECTO.resolve()
    )
    salida = (
        Path(ruta_salida).resolve()
        if ruta_salida is not None
        else WORD_RESULTADO_DEFECTO.resolve()
    )

    _notificar(progreso_cb, "\n")
    _notificar(progreso_cb, "########################################")
    _notificar(progreso_cb, "# GENERACIÓN DEL INFORME WLAN SEMANAL #")
    _notificar(progreso_cb, "########################################")

    excel_semanal = resolver_excel_semanal(ruta_excel)
    descripciones = cargar_descripciones(json_desc)

    with tempfile.TemporaryDirectory(prefix="wlan_semanal_") as tmp_dir:
        carpeta_temporal = Path(tmp_dir)
        alarmas = analizar_excel_semanal(
            ruta_excel_original=excel_semanal,
            carpeta_temporal=carpeta_temporal,
            descripciones=descripciones,
            progreso_cb=progreso_cb,
        )
        actualizar_word(
            alarmas=alarmas,
            ruta_plantilla=plantilla,
            archivo_descripciones=json_desc,
            ruta_salida_final=salida,
            carpeta_temporal=carpeta_temporal,
            descripciones=descripciones,
            progreso_cb=progreso_cb,
        )

    _notificar(progreso_cb, "\n########################################")
    _notificar(progreso_cb, "# PROCESO COMPLETADO CORRECTAMENTE    #")
    _notificar(progreso_cb, "########################################")
    _notificar(progreso_cb, "\nArchivo generado en output:")
    _notificar(progreso_cb, f"Word: {salida}")

    return salida


# ==========================================================
# 17. EJECUCIÓN
# ==========================================================

if __name__ == "__main__":

    try:
        generar_informe()

    except Exception:

        print("\nSE PRODUJO UN ERROR:")

        traceback.print_exc()