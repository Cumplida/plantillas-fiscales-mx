"""Piezas comunes de las plantillas: marca, estilos, hoja «Léame», impresión, protección y validaciones.

Licencia MIT (ver LICENSE-MIT). Las plantillas que generan estos scripts se publican con licencia CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import json
import math
import pathlib

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

RAIZ = pathlib.Path(__file__).resolve().parent.parent
DATOS = RAIZ / "datos"
SALIDA = RAIZ / "plantillas"

VERSION = "1.2.0"
FECHA_VERSION = "2026-12-01"
FECHA_LECTURA = "1 de diciembre de 2026"
# Fecha fija del archivo: así dos corridas del generador producen el mismo contenido.
CREADO = dt.datetime(2026, 12, 1, 9, 0, 0)

PIE = "Plantilla abierta de Cumplida · cumplida.com · licencia CC BY 4.0"
PRODUCTO_URL = "https://cumplida.com/herramientas"
REPO_URL = "https://github.com/Cumplida/plantillas-fiscales-mx"

FUENTE = "Arial"  # existe en Excel, LibreOffice (Liberation Sans, misma métrica) y Google Sheets

# Marca (los mismos valores que la página y los README de Cumplida).
AZUL = "1A2B4A"
PAPEL = "F8F7F4"
LIENZO = "E7E5E0"
TINTA = "141416"
GRIS = "67645C"
LINEA = "D6D2C8"
ENTRADA = "FFF7E0"  # celda que llena usted
ENTRADA_BORDE = "C9B98F"
BIEN, BIEN_FONDO = "2D6A45", "E8F2EC"
MAL, MAL_FONDO = "A8332F", "F8E5E5"
AVISO, AVISO_FONDO = "7C5A12", "FBF3DC"
NEUTRO_FONDO = "EFEDE8"

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]

FMT_FECHA = "dd/mm/yyyy"
FMT_PESOS = '#,##0.00;-#,##0.00;"–"'
FMT_PESOS_CERO = "#,##0.00;-#,##0.00;0.00"
FMT_ENTERO = "#,##0;-#,##0;0"
FMT_ENTERO_VACIO = "#,##0;-#,##0;;"
FMT_PESOS_ENTEROS = '#,##0;-#,##0;"–"'
FMT_PCT = '0.00" %"'

_fino = Side(style="thin", color=LINEA)
_entrada = Side(style="thin", color=ENTRADA_BORDE)
_azul = Side(style="medium", color=AZUL)
BORDE = Border(left=_fino, right=_fino, top=_fino, bottom=_fino)
BORDE_ENTRADA = Border(left=_entrada, right=_entrada, top=_entrada, bottom=_entrada)
BORDE_TOTAL = Border(top=_azul, bottom=_fino)
BORDE_ABAJO = Border(bottom=_fino)


def fuente(**k) -> Font:
    base = {"name": FUENTE, "size": 10, "color": TINTA}
    base.update(k)
    return Font(**base)


def relleno(color: str) -> PatternFill:
    return PatternFill("solid", start_color=color, end_color=color)


def libro() -> Workbook:
    wb = Workbook()
    # La fuente por omisión del libro (celdas vacías incluidas) es Arial 10.
    wb._fonts = IndexedList()
    wb._fonts.add(fuente())
    wb.properties.creator = "Cumplida"
    wb.properties.lastModifiedBy = "Cumplida"
    wb.properties.created = CREADO
    wb.properties.modified = CREADO
    wb.properties.company = "Cumplida"
    wb.remove(wb.active)
    return wb


# ---------------------------------------------------------------------------------------------- escribir celdas

ESTILOS = {
    "titulo": dict(font=fuente(size=18, bold=True, color=AZUL)),
    "subtitulo": dict(font=fuente(size=11, color=GRIS), alignment=Alignment(vertical="top", wrap_text=True)),
    "seccion": dict(font=fuente(size=12, bold=True, color=AZUL)),
    "texto": dict(font=fuente(), alignment=Alignment(vertical="top", wrap_text=True)),
    "texto_1": dict(font=fuente(), alignment=Alignment(vertical="center")),
    "nota": dict(font=fuente(size=9, color=GRIS), alignment=Alignment(vertical="top", wrap_text=True)),
    "nota_c": dict(font=fuente(size=9, color=GRIS), alignment=Alignment(vertical="center", wrap_text=True)),
    "nota_1": dict(font=fuente(size=9, color=GRIS), alignment=Alignment(vertical="center")),
    "etiqueta": dict(font=fuente(), alignment=Alignment(vertical="center", wrap_text=True)),
    "etiqueta_b": dict(font=fuente(bold=True), alignment=Alignment(vertical="center", wrap_text=True)),
    "encabezado": dict(font=fuente(bold=True, color="FFFFFF"), fill=relleno(AZUL), border=BORDE,
                       alignment=Alignment(horizontal="center", vertical="center", wrap_text=True)),
    "encabezado_izq": dict(font=fuente(bold=True, color="FFFFFF"), fill=relleno(AZUL), border=BORDE,
                           alignment=Alignment(horizontal="left", vertical="center", wrap_text=True)),
    "subencabezado": dict(font=fuente(bold=True, color=AZUL), fill=relleno(LIENZO), border=BORDE,
                          alignment=Alignment(horizontal="left", vertical="center", wrap_text=True)),
    "subencabezado_c": dict(font=fuente(bold=True, color=AZUL), fill=relleno(LIENZO), border=BORDE,
                            alignment=Alignment(horizontal="center", vertical="center", wrap_text=True)),
    "entrada": dict(font=fuente(color="1A2B4A"), fill=relleno(ENTRADA), border=BORDE_ENTRADA,
                    alignment=Alignment(vertical="center"), protection=Protection(locked=False)),
    "entrada_texto": dict(font=fuente(color="1A2B4A"), fill=relleno(ENTRADA), border=BORDE_ENTRADA,
                          alignment=Alignment(vertical="center", wrap_text=True), protection=Protection(locked=False)),
    "formula": dict(font=fuente(), border=BORDE, alignment=Alignment(vertical="center")),
    "formula_c": dict(font=fuente(), border=BORDE, alignment=Alignment(horizontal="center", vertical="center")),
    "formula_texto": dict(font=fuente(), border=BORDE, alignment=Alignment(vertical="center", wrap_text=True)),
    "formula_b": dict(font=fuente(bold=True), border=BORDE, alignment=Alignment(vertical="center")),
    "total": dict(font=fuente(bold=True, color=AZUL, size=11), border=BORDE_TOTAL, fill=relleno(PAPEL),
                  alignment=Alignment(vertical="center")),
    "total_etiqueta": dict(font=fuente(bold=True, color=AZUL, size=11), border=BORDE_TOTAL, fill=relleno(PAPEL),
                           alignment=Alignment(vertical="center", wrap_text=True)),
    "dato": dict(font=fuente(), border=BORDE, alignment=Alignment(vertical="center")),
    "dato_texto": dict(font=fuente(size=9), border=BORDE, alignment=Alignment(vertical="center", wrap_text=True)),
    "enlace": dict(font=fuente(color="1F4E99", underline="single"), alignment=Alignment(vertical="top", wrap_text=True)),
    "aviso": dict(font=fuente(color=AVISO), alignment=Alignment(vertical="top", wrap_text=True)),
    "kpi": dict(font=fuente(size=20, bold=True, color=AZUL), alignment=Alignment(horizontal="center", vertical="center"),
                border=BORDE, fill=relleno("FFFFFF")),
    "kpi_etiqueta": dict(font=fuente(size=9, color=GRIS), alignment=Alignment(horizontal="center", vertical="center",
                                                                               wrap_text=True),
                         border=BORDE, fill=relleno(PAPEL)),
}


def pon(ws, ref, valor=None, tipo="texto", fmt=None, alinear=None, negrita=None, color=None, tam=None):
    c = ws[ref]
    if valor is not None:
        c.value = valor
    e = ESTILOS[tipo]
    for k, v in e.items():
        setattr(c, k, v)
    if fmt:
        c.number_format = fmt
    if alinear or negrita is not None or color or tam:
        if alinear:
            a = c.alignment
            c.alignment = Alignment(horizontal=alinear, vertical=a.vertical or "center", wrap_text=a.wrap_text)
        if negrita is not None or color or tam:
            f = c.font
            c.font = fuente(size=tam or f.size, bold=f.bold if negrita is None else negrita,
                            color=color or (f.color.rgb[-6:] if f.color and isinstance(f.color.rgb, str) else TINTA),
                            underline=f.underline)
    return c


def rango(ws, r1, c1, r2, c2, tipo, fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            pon(ws, f"{get_column_letter(c)}{r}", None, tipo, fmt)


def unir(ws, ref, valor=None, tipo="texto", fmt=None):
    pon(ws, ref.split(":")[0], valor, tipo, fmt)
    ws.merge_cells(ref)


def anchos(ws, valores: dict):
    for col, w in valores.items():
        ws.column_dimensions[col].width = w


def alto(ws, fila, puntos):
    ws.row_dimensions[fila].height = puntos


def alto_para(ws, fila, texto, ancho_chars, tam=10, minimo=15.0):
    """Alto de fila para un texto que se ajusta en una columna de cierto ancho (Excel no lo calcula al abrir)."""
    por_linea = max(8, int(ancho_chars * (10 / tam) * 1.15))
    lineas = 0
    for parrafo in str(texto).split("\n"):
        lineas += max(1, math.ceil(len(parrafo) / por_linea))
    ws.row_dimensions[fila].height = max(minimo, round(lineas * tam * 1.42 + 4, 1))


def nota(ws, ref, texto, autor="Cumplida"):
    c = Comment(texto, autor)
    c.width = 320
    c.height = 110
    ws[ref].comment = c


# ---------------------------------------------------------------------------------------------- nombres y validación

def nombre(wb, nom, ref):
    wb.defined_names[nom] = DefinedName(nom, attr_text=ref)


def validar_lista(ws, celdas, opciones=None, formula=None, titulo=None, mensaje=None, estricto=True):
    f = formula if formula else '"' + ",".join(opciones) + '"'
    dv = DataValidation(type="list", formula1=f, allow_blank=True, showDropDown=False)
    _mensajes(dv, titulo, mensaje, estricto)
    ws.add_data_validation(dv)
    for _c in celdas.split():
        dv.add(_c)
    return dv


def validar_fecha(ws, celdas, titulo="Fecha", mensaje="Escriba una fecha (dd/mm/aaaa).", desde=dt.date(1990, 1, 1),
                  hasta=dt.date(2100, 12, 31)):
    dv = DataValidation(type="date", operator="between", formula1=f"DATE({desde.year},{desde.month},{desde.day})",
                        formula2=f"DATE({hasta.year},{hasta.month},{hasta.day})", allow_blank=True)
    _mensajes(dv, titulo, mensaje, True)
    dv.error = "Escriba una fecha válida con el formato dd/mm/aaaa."
    ws.add_data_validation(dv)
    for _c in celdas.split():
        dv.add(_c)
    return dv


def validar_numero(ws, celdas, minimo=0, maximo=None, entero=False, titulo=None, mensaje=None):
    if maximo is None:
        dv = DataValidation(type="whole" if entero else "decimal", operator="greaterThanOrEqual", formula1=str(minimo),
                            allow_blank=True)
    else:
        dv = DataValidation(type="whole" if entero else "decimal", operator="between", formula1=str(minimo),
                            formula2=str(maximo), allow_blank=True)
    _mensajes(dv, titulo, mensaje, True)
    dv.error = mensaje or "Escriba un número válido."
    ws.add_data_validation(dv)
    for _c in celdas.split():
        dv.add(_c)
    return dv


def validar_formula(ws, celdas, formula, titulo=None, mensaje=None, error=None):
    dv = DataValidation(type="custom", formula1=formula, allow_blank=True)
    _mensajes(dv, titulo, mensaje, True)
    if error:
        dv.error = error
    ws.add_data_validation(dv)
    for _c in celdas.split():
        dv.add(_c)
    return dv


def _mensajes(dv, titulo, mensaje, estricto):
    if titulo or mensaje:
        dv.promptTitle = (titulo or "")[:32]
        dv.prompt = (mensaje or "")[:250]
        dv.showInputMessage = True
    dv.showErrorMessage = estricto
    dv.errorTitle = "Valor no válido"
    if not dv.error:
        dv.error = "Elija un valor de la lista."


# ---------------------------------------------------------------------------------------------- semáforo

def semaforo(ws, rango_celdas, condiciones):
    """condiciones: lista de (fórmula, 'bien'|'mal'|'aviso'|'neutro'). La fórmula usa la esquina superior izquierda."""
    colores = {"bien": (BIEN, BIEN_FONDO), "mal": (MAL, MAL_FONDO), "aviso": (AVISO, AVISO_FONDO),
               "neutro": (GRIS, NEUTRO_FONDO), "vencida": (MAL, "F0C4C1"), "pronto": (AVISO, "F5DFA6")}
    for formula, clase in condiciones:
        t, f = colores[clase]
        ws.conditional_formatting.add(rango_celdas, FormulaRule(formula=[formula], font=Font(color=t, bold=clase not in ("neutro", "vencida", "pronto")),
                                                                fill=relleno(f), stopIfTrue=True))


# ---------------------------------------------------------------------------------------------- impresión y protección

def preparar(ws, titulo_plantilla, area=None, horizontal=False, filas_titulo=None, ajustar_alto=False,
             cuadricula=False, congelar=None, papel_carta=True):
    ws.sheet_view.showGridLines = cuadricula
    ws.sheet_view.zoomScale = 100
    if congelar:
        ws.freeze_panes = congelar
    ws.page_setup.orientation = "landscape" if horizontal else "portrait"
    if papel_carta:
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if ajustar_alto else 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = 0.75
    ws.page_margins.bottom = 0.75
    ws.page_margins.header = ws.page_margins.footer = 0.3
    if area:
        ws.print_area = area
    if filas_titulo:
        ws.print_title_rows = filas_titulo
    ws.oddHeader.left.text = titulo_plantilla
    ws.oddHeader.left.size = 8
    ws.oddHeader.left.font = f"{FUENTE},Regular"
    ws.oddHeader.right.text = "&A"
    ws.oddHeader.right.size = 8
    ws.oddHeader.right.font = f"{FUENTE},Regular"
    ws.oddFooter.left.text = PIE
    ws.oddFooter.left.size = 8
    ws.oddFooter.left.font = f"{FUENTE},Regular"
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 8
    ws.oddFooter.right.font = f"{FUENTE},Regular"


def proteger(ws):
    """Protege las fórmulas sin contraseña: Revisar > Desproteger hoja la quita. Las celdas de entrada quedan libres."""
    p = ws.protection
    p.sheet = True
    p.formatColumns = False
    p.formatRows = False
    p.formatCells = False
    p.autoFilter = False
    p.sort = False
    p.selectLockedCells = False
    p.selectUnlockedCells = False


# ---------------------------------------------------------------------------------------------- hoja «Léame»

def hoja_leame(wb, titulo, subtitulo, que_hace, pasos, fundamento, limites, hojas, producto, datos_fuente=None):
    """Hoja «Léame» común a todas las plantillas.

    fundamento: lista de (texto, url o None). hojas: lista de (nombre, para qué).
    """
    ws = wb.create_sheet("Léame")
    anchos(ws, {"A": 3, "B": 24, "C": 86, "D": 3})
    ws.sheet_properties.tabColor = AZUL
    f = 2
    unir(ws, f"B{f}:C{f}", titulo, "titulo")
    alto(ws, f, 30)
    f += 1
    unir(ws, f"B{f}:C{f}", subtitulo, "subtitulo")
    alto_para(ws, f, subtitulo, 110, tam=11)
    f += 2

    def seccion(t):
        nonlocal f
        unir(ws, f"B{f}:C{f}", t, "seccion")
        for col in "BC":
            ws[f"{col}{f}"].border = BORDE_ABAJO
        alto(ws, f, 20)
        f += 1

    def parrafo(t, tipo="texto"):
        nonlocal f
        unir(ws, f"B{f}:C{f}", t, tipo)
        alto_para(ws, f, t, 108, tam=9 if tipo == "nota" else 10)
        f += 1

    seccion("Qué hace")
    parrafo(que_hace)
    f += 1
    seccion("Cómo se usa, en tres pasos")
    for i, p in enumerate(pasos, 1):
        pon(ws, f"B{f}", f"{i}.", "etiqueta_b", alinear="right")
        ws[f"B{f}"].alignment = Alignment(horizontal="right", vertical="top")
        pon(ws, f"C{f}", p, "texto")
        alto_para(ws, f, p, 84)
        f += 1
    f += 1
    pon(ws, f"B{f}", "Así se ven:", "nota_1")
    pon(ws, f"C{f}", "Celda que llena usted", "entrada")
    f += 1
    pon(ws, f"C{f}", "Celda con fórmula (protegida sin contraseña: Revisar > Desproteger hoja)", "formula")
    f += 2
    seccion("Hojas del libro")
    for n, d in hojas:
        pon(ws, f"B{f}", n, "etiqueta_b")
        ws[f"B{f}"].alignment = Alignment(vertical="top")
        pon(ws, f"C{f}", d, "texto")
        alto_para(ws, f, d, 84)
        f += 1
    f += 1
    seccion(f"Fundamento (textos leídos el {FECHA_LECTURA})")
    for t, url in fundamento:
        # El texto largo va sin liga (LibreOffice no ajusta el texto de una celda con liga); la liga, a la izquierda.
        c = pon(ws, f"B{f}", "Leer el texto" if url else "", "texto")
        if url:
            enlazar(c, url)
        pon(ws, f"C{f}", t, "texto")
        alto_para(ws, f, t, 84)
        f += 1
    if datos_fuente:
        f += 1
        parrafo(datos_fuente, "nota")
    f += 1
    seccion("Límites")
    for t in limites:
        pon(ws, f"B{f}", "•", "etiqueta")
        ws[f"B{f}"].alignment = Alignment(horizontal="right", vertical="top")
        pon(ws, f"C{f}", t, "texto")
        alto_para(ws, f, t, 84)
        f += 1
    f += 1
    seccion("Versión y licencia")
    filas = [
        ("Versión", f"{VERSION} · {FECHA_VERSION}", None),
        ("Licencia", "CC BY 4.0: puede usarla, copiarla y adaptarla, también en su despacho, citando a Cumplida.",
         "https://creativecommons.org/licenses/by/4.0/deed.es"),
        ("Reportar un error", "En github.com/Cumplida/plantillas-fiscales-mx/issues: diga la hoja y la celda, lo que "
                              "esperaba y lo que obtuvo. No incluya datos reales de sus clientes.", f"{REPO_URL}/issues"),
        ("No es asesoría", "Es una herramienta de trabajo. Revise cada resultado con su criterio profesional y con la "
                           "disposición vigente en la fecha del hecho.", None),
    ]
    for a, b, url in filas:
        c = pon(ws, f"B{f}", a, "etiqueta_b")
        ws[f"B{f}"].alignment = Alignment(vertical="top")
        if url:
            enlazar(c, url, negrita=True)
        pon(ws, f"C{f}", b, "texto")
        alto_para(ws, f, b, 84)
        f += 1
    f += 1
    c = pon(ws, f"B{f}", "Lo hace Cumplida", "etiqueta_b")
    c.font = fuente(color=AZUL, bold=True)
    c.fill = relleno(PAPEL)
    c.alignment = Alignment(vertical="center", indent=1)
    c = pon(ws, f"C{f}", producto, "texto")
    c.fill = relleno(PAPEL)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    alto_para(ws, f, producto, 84, minimo=30)
    f += 1
    c = pon(ws, f"B{f}", "", "texto")
    c.fill = relleno(PAPEL)
    c = pon(ws, f"C{f}", PRODUCTO_URL, "texto_1")
    c.fill = relleno(PAPEL)
    enlazar(c, PRODUCTO_URL, negrita=True)
    alto(ws, f, 20)
    f += 2
    unir(ws, f"B{f}:C{f}", PIE, "nota")
    preparar(ws, titulo, area=f"A1:D{f}")
    proteger(ws)
    return ws


def enlazar(c, url, negrita=False):
    """Liga en una celda de texto corto (en LibreOffice, una celda con liga no ajusta el texto a varias líneas)."""
    c.hyperlink = url
    c.font = fuente(color="1F4E99", underline="single", bold=negrita)


def pie_visible(ws, fila, col_ini="B", col_fin="C"):
    unir(ws, f"{col_ini}{fila}:{col_fin}{fila}", PIE, "nota_1")


def cargar_json(nombre_archivo):
    return json.loads((DATOS / nombre_archivo).read_text(encoding="utf-8"))


def guardar(wb, nombre_archivo, activa="Léame"):
    if activa in wb.sheetnames:
        wb.active = wb.sheetnames.index(activa)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == activa
    ruta = SALIDA / nombre_archivo
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta


def lit(texto):
    """Texto literal para una fórmula, partido en trozos de 200 caracteres (Excel no acepta literales de más de 255)."""
    t = texto.replace('"', '""')
    trozos = [t[i:i + 200] for i in range(0, len(t), 200)] or [""]
    return "&".join(f'"{x}"' for x in trozos)


def nombre_mes_formula(celda_fecha):
    """Fórmula de texto «febrero de 2026» para una fecha, sin TEXT() (sus códigos cambian con el idioma)."""
    meses = ",".join(f'"{m}"' for m in MESES)
    return f'CHOOSE(MONTH({celda_fecha}),{meses})&" de "&YEAR({celda_fecha})'


def fecha_larga_formula(celda_fecha):
    meses = ",".join(f'"{m}"' for m in MESES)
    dias = ",".join(f'"{d}"' for d in ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"])
    return (f'CHOOSE(WEEKDAY({celda_fecha},2),{dias})&" "&DAY({celda_fecha})&" de "&CHOOSE(MONTH({celda_fecha}),{meses})'
            f'&" de "&YEAR({celda_fecha})')
