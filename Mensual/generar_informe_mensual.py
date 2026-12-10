from io import StringIO
from pathlib import Path
import html
import re
import shutil
import tempfile
from typing import Callable, Iterable, Sequence

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

PLANTILLA_MENSUAL_DEFECTO = DATA_DIR / "plantilla_mensual.docx"
JSON_DESCRIPCIONES_DEFECTO = DATA_DIR / "descripciones_alarmas.json"
WORD_SALIDA_DEFECTO = OUTPUT_DIR / "WLAN_mensual.docx"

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
}


def _log(cb: Callable[[str], None] | None, msg: str) -> None:
    if cb:
        cb(msg)


def _normalizar_texto(val: object) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _clave_col(nombre: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", nombre.lower())


def _seleccionar_mejor_hoja(ruta: Path, motor: str) -> pd.DataFrame:
    """Lee la hoja con más columnas reconocidas sin que falle si otra hoja está vacía o corrupta."""
    xls = pd.ExcelFile(ruta, engine=motor)
    mejor_df: pd.DataFrame | None = None
    mejor_puntaje = -1

    for hoja in xls.sheet_names:
        try:
            df_hoja = pd.read_excel(ruta, sheet_name=hoja, header=0, dtype=str, engine=motor).fillna("")
        except Exception:
            continue
        if df_hoja.empty:
            continue
        puntaje = sum(1 for c in df_hoja.columns if _clave_col(str(c)) in CLAVES_CONOCIDAS)
        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor_df = df_hoja

    if mejor_df is not None:
        return mejor_df

    for hoja in xls.sheet_names:
        try:
            df_hoja = pd.read_excel(ruta, sheet_name=hoja, header=0, dtype=str, engine=motor).fillna("")
            if not df_hoja.empty:
                return df_hoja
        except Exception:
            continue

    return pd.read_excel(ruta, sheet_name=0, header=0, dtype=str, engine=motor).fillna("")


def _leer_tabla_xls(ruta_archivo: str | Path) -> pd.DataFrame:
    """Lee un archivo .xls/.xlsx (BIFF8 con xlrd, xlsx con openpyxl, HTML o TSV/CSV) usando fila 0."""
    ruta = Path(ruta_archivo)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")

    sufijo = ruta.suffix.lower()
    motores = ["openpyxl"] if sufijo == ".xlsx" else ["xlrd", "openpyxl"]

    error_motor: Exception | None = None
    for motor in motores:
        try:
            return _seleccionar_mejor_hoja(ruta, motor)
        except Exception as exc:
            error_motor = exc

    # Intento 2: archivo HTML disfrazado de .xls
    contenido_bytes = ruta.read_bytes()
    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            texto = contenido_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        texto = contenido_bytes.decode("utf-8", errors="replace")

    if "<table" in texto.lower():
        tablas = pd.read_html(StringIO(texto))
        if tablas:
            df_html = tablas[0]
            headers = [_normalizar_texto(h) for h in df_html.iloc[0].tolist()]
            if any(_clave_col(h) in CLAVES_CONOCIDAS for h in headers):
                df_html = df_html.iloc[1:].copy()
                df_html.columns = headers
            else:
                df_html.columns = [_normalizar_texto(c) for c in df_html.columns]
            return df_html.fillna("")

    # Intento 3: separado por tabuladores / punto y coma / coma
    for sep in ("\t", ";", ","):
        try:
            df_sep = pd.read_csv(StringIO(texto), sep=sep, header=0, dtype=str)
            if len(df_sep.columns) >= 2:
                return df_sep.fillna("")
        except Exception:
            continue

    if isinstance(error_motor, ImportError):
        raise ImportError(
            "Falta una librería requerida ('xlrd' o 'openpyxl') para leer archivos Excel. "
            "Instálalas con: py -m pip install xlrd openpyxl"
        ) from error_motor

    raise ValueError(f"No se pudo interpretar el contenido de: {ruta}")


def _resolver_columna(df: pd.DataFrame, candidatas: Iterable[str]) -> str | None:
    mapa = {_clave_col(str(col)): str(col) for col in df.columns}
    for cand in candidatas:
        clave = _clave_col(cand)
        if clave in mapa:
            return mapa[clave]
    return None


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
    col_num = _resolver_columna(df, ["Numero", "Número", "Ticket", "ID", "Number"])
    col_tit = _resolver_columna(df, ["Titulo", "Título", "Asunto", "Descripcion", "Title"])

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
    _log(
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

    _log(progreso_cb, f"{etiqueta} ({Path(ruta_xls).name}): {len(filas)} fila(s) extraídas.")
    return columnas_objetivo, filas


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
    tabla.style = "Table Grid"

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
    idx_inicio = next(
        (i for i, p in enumerate(parrafos) if marcador_inicio in p.text), None
    )
    idx_fin = next(
        (i for i, p in enumerate(parrafos) if marcador_fin in p.text), None
    )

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
            else:
                if p._element.getparent() is not None:
                    p._element.getparent().remove(p._element)


def generar_informe_mensual(
    rutas_excel: Sequence[str | Path],
    ruta_plantilla: str | Path | None = None,
    ruta_json: str | Path | None = None,
    ruta_salida: str | Path | None = None,
    progreso_cb: Callable[[str], None] | None = None,
    ruta_ticket_sem: str | Path | None = None,
    ruta_ticket_hist: str | Path | None = None,
    ruta_new_current: str | Path | None = None,
    ruta_current_alarms: str | Path | None = None,
) -> Path:
    """
    Genera el informe mensual en Word consolidando los Excel DA_WLAN*, plantilla,
    JSON de descripciones, tickets (semanal/histórico) y alarmas activas LS/AP.
    Limpia marcadores y archivos temporales al finalizar.
    """
    if not rutas_excel:
        raise ValueError(
            "Debes indicar al menos un archivo Excel DA_WLAN* para el informe mensual."
        )

    plantilla = Path(ruta_plantilla) if ruta_plantilla else PLANTILLA_MENSUAL_DEFECTO
    salida = Path(ruta_salida) if ruta_salida else WORD_SALIDA_DEFECTO
    salida.parent.mkdir(parents=True, exist_ok=True)

    tmp_dir = Path(tempfile.mkdtemp(prefix="wlan_mensual_"))
    try:
        for idx, ruta in enumerate(rutas_excel, start=1):
            _log(
                progreso_cb,
                f"Leyendo Excel mensual [{idx}/{len(rutas_excel)}]: {Path(ruta).name}",
            )
            _ = _leer_tabla_xls(ruta)

        doc = Document(str(plantilla)) if plantilla.exists() else Document()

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
            _reemplazar_seccion_marcadores(
                doc,
                "[[TICKET_HISTORICO_INICIO]]",
                "[[TICKET_HISTORICO_FIN]]",
                "{{TABLA_HISTORICO}}",
                ["Numero", "Titulo"],
                [[n, t] for n, t in tickets_hist],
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

        temporal_docx = tmp_dir / "resultado_mensual_tmp.docx"
        doc.save(str(temporal_docx))
        shutil.copy2(temporal_docx, salida)
        _log(progreso_cb, f"Informe mensual guardado en: {salida}")
        return salida
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)