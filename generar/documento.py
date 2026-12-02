"""Piezas comunes de los formatos de Word: página, estilos, campos por llenar, recuadro de instrucciones y pie.

Licencia MIT (ver LICENSE-MIT). Los formatos generados: CC BY 4.0.
"""

from __future__ import annotations

import re

from comun import CREADO, PIE, PRODUCTO_URL, SALIDA, VERSION
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

AZUL = RGBColor(0x1A, 0x2B, 0x4A)
GRIS = RGBColor(0x67, 0x64, 0x5C)
FUENTE = "Arial"
CAMPO = "FFF7E0"  # mismo crema de las celdas que llena usted en Excel


def nuevo(titulo, asunto):
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)  # carta
    sec.left_margin = sec.right_margin = Cm(2.3)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    st = doc.styles["Normal"]
    st.font.name = FUENTE
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FUENTE)
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.line_spacing = 1.15
    for nombre, tam in (("Heading 1", 16), ("Heading 2", 12), ("Title", 20)):
        h = doc.styles[nombre]
        h.font.name = FUENTE
        h.font.size = Pt(tam)
        h.font.bold = True
        h.font.color.rgb = AZUL
        rpr = h.element.get_or_add_rPr()
        fuentes = rpr.find(qn("w:rFonts"))
        if fuentes is None:
            fuentes = OxmlElement("w:rFonts")
            rpr.append(fuentes)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            fuentes.set(qn(a), FUENTE)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if fuentes.get(qn(a)) is not None:
                del fuentes.attrib[qn(a)]
        h.paragraph_format.space_before = Pt(12 if nombre == "Heading 2" else 0)
        h.paragraph_format.space_after = Pt(6)
    cp = doc.core_properties
    cp.title = titulo
    cp.subject = asunto
    cp.author = "Cumplida"
    cp.last_modified_by = "Cumplida"
    cp.comments = f"{PIE} · versión {VERSION} · {PRODUCTO_URL}"
    cp.created = CREADO
    cp.modified = CREADO
    cp.revision = 1
    _pie(doc)
    return doc


def _campo_de_pagina(parrafo, instruccion):
    run = parrafo.add_run()
    for tipo, texto in (("begin", None), (None, instruccion), ("separate", None), (None, "1"), ("end", None)):
        if tipo:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tipo)
            run._r.append(el)
        elif texto == instruccion:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {instruccion} "
            run._r.append(el)
        else:
            el = OxmlElement("w:t")
            el.text = texto
            run._r.append(el)
    run.font.size = Pt(8)
    run.font.color.rgb = GRIS


def _pie(doc):
    p = doc.sections[0].footer.paragraphs[0]
    p.text = ""
    r = p.add_run(PIE + "   ·   página ")
    r.font.size = Pt(8)
    r.font.color.rgb = GRIS
    _campo_de_pagina(p, "PAGE")
    r = p.add_run(" de ")
    r.font.size = Pt(8)
    r.font.color.rgb = GRIS
    _campo_de_pagina(p, "NUMPAGES")


def sombrear(run, color=CAMPO):
    rpr = run._r.get_or_add_rPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    rpr.append(shd)


def texto(p, contenido, negrita=False, tam=None, color=None):
    """Agrega texto a un párrafo; lo que va entre corchetes [así] es un campo por llenar y se sombrea."""
    for trozo in re.split(r"(\[[^\]]+\])", contenido):
        if not trozo:
            continue
        r = p.add_run(trozo)
        r.bold = negrita
        if tam:
            r.font.size = Pt(tam)
        if color is not None:
            r.font.color.rgb = color
        if trozo.startswith("["):
            sombrear(r)
    return p


def parrafo(doc, contenido, negrita=False, tam=None, color=None, alinear=None, despues=None, estilo=None):
    p = doc.add_paragraph(style=estilo)
    texto(p, contenido, negrita, tam, color)
    if alinear == "derecha":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alinear == "centro":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alinear == "justificar":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if despues is not None:
        p.paragraph_format.space_after = Pt(despues)
    return p


def _bordes_celda(celda, color="C9B98F"):
    tcpr = celda._tc.get_or_add_tcPr()
    bordes = OxmlElement("w:tcBorders")
    for lado in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{lado}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "6")
        b.set(qn("w:color"), color)
        bordes.append(b)
    tcpr.append(bordes)


def fondo_celda(celda, color):
    tcpr = celda._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcpr.append(shd)


def instrucciones(doc, lineas):
    """Recuadro crema con las instrucciones del formato; se borra antes de enviarlo."""
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.cell(0, 0)
    fondo_celda(c, "FBF3DC")
    _bordes_celda(c)
    p = c.paragraphs[0]
    texto(p, "Cómo usar este formato (borre este recuadro antes de enviarlo)", negrita=True, tam=9.5, color=AZUL)
    for ln in lineas:
        q = c.add_paragraph()
        q.paragraph_format.space_after = Pt(2)
        texto(q, "•  " + ln, tam=9)
    q = c.add_paragraph()
    texto(q, f"Formato abierto de Cumplida, versión {VERSION}, licencia CC BY 4.0. Cumplida es software fiscal para "
             f"despachos contables de México: {PRODUCTO_URL}", tam=8, color=GRIS)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def tabla(doc, encabezados, filas, anchos_cm, tam=9.5):
    t = doc.add_table(rows=1, cols=len(encabezados))
    t.style = doc.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(encabezados):
        c = t.rows[0].cells[i]
        fondo_celda(c, "1A2B4A")
        p = c.paragraphs[0]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(tam)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for fila in filas:
        celdas = t.add_row().cells
        for i, v in enumerate(fila):
            p = celdas[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            texto(p, v, tam=tam)
    for fila in t.rows:
        for i, w in enumerate(anchos_cm):
            fila.cells[i].width = Cm(w)
    # Encabezado que se repite si la tabla pasa de página
    trpr = t.rows[0]._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trpr.append(el)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def guardar(doc, nombre_archivo):
    ruta = SALIDA / nombre_archivo
    doc.save(ruta)
    return ruta
