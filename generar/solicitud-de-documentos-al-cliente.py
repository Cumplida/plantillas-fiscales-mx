"""Genera plantillas/solicitud-de-documentos-al-cliente.docx: carta del despacho para pedir los documentos del mes,
de la anual o de un alta, con su lista para marcar.

    python3 generar/solicitud-de-documentos-al-cliente.py

Licencia MIT (ver LICENSE-MIT). El formato generado: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from documento import AZUL, GRIS, guardar, instrucciones, nuevo, parrafo, tabla
from docx.shared import Pt

ARCHIVO = "solicitud-de-documentos-al-cliente.docx"
TITULO = "Solicitud de documentos al cliente"
C = "☐"


def construir():
    doc = nuevo(TITULO, "Formato del despacho para pedir al cliente los documentos del mes, de la anual o de un alta")
    instrucciones(doc, [
        "Reemplace los campos sombreados [entre corchetes] y borre las filas que no apliquen a este cliente.",
        "Envíela al inicio de cada mes, o antes de la anual o de un trámite, con la fecha límite para recibir los "
        "documentos.",
        "Pida al cliente que marque lo que envía y que diga «no aplica» en lo que no tiene: así se sabe que no falta nada.",
    ])
    for t in ("[Nombre del despacho]", "[Domicilio del despacho]", "[Teléfono] · [correo electrónico]"):
        parrafo(doc, t, alinear="derecha", despues=0, tam=9.5, color=GRIS)
    parrafo(doc, "")
    parrafo(doc, "[Ciudad], a [fecha]", alinear="derecha")
    for t in ("[Nombre o razón social del cliente]", "RFC: [RFC del cliente]", "Atención: [nombre de la persona de contacto]"):
        parrafo(doc, t, despues=0, negrita=t.startswith("[Nombre"))
    parrafo(doc, "")
    parrafo(doc, "Asunto: documentos para [la contabilidad y las declaraciones de / la declaración anual de / el trámite de] "
                 "[periodo]", negrita=True, color=AZUL)
    parrafo(doc, "Estimado(a) [nombre]:")
    parrafo(doc, "Para preparar [la contabilidad y las declaraciones de / la declaración anual de / el trámite de] [periodo], le "
                 "pedimos los documentos de la lista. Marque lo que nos envía y escriba «no aplica» en lo que no tenga; así "
                 "sabremos que no falta nada.", alinear="justificar")
    p = parrafo(doc, "Le pedimos recibirlos a más tardar el [fecha límite], para presentar sus declaraciones a tiempo.",
                negrita=True)

    doc.add_heading("Documentos del mes", level=2)
    tabla(doc, ["", "Documento", "Detalle", "Formato"], [
        (C, "Estados de cuenta bancarios", "Todas las cuentas a su nombre, del mes completo", "PDF del banco"),
        (C, "Estados de cuenta de tarjetas de crédito", "Las que use para gastos del negocio", "PDF"),
        (C, "Facturas (CFDI) de gastos que no le llegaron por correo", "O la lista de proveedores para pedírselas", "XML y PDF"),
        (C, "Comprobantes de gastos pagados en efectivo", "Recibos y notas, aunque no tengan factura", "Foto o PDF"),
        (C, "Cobros o ventas sin factura", "Relación con fecha, cliente e importe", "Excel"),
        (C, "Nómina: incidencias del mes", "Altas, bajas, faltas, horas extra, vacaciones y bonos", "Excel o correo"),
        (C, "Contratos nuevos", "Arrendamiento, servicios, préstamos o compras grandes", "PDF"),
        (C, "Cambios en su negocio", "Domicilio, sucursal, actividad, socios o representante", "Correo"),
        (C, "[Otro documento]", "[Detalle]", "[Formato]"),
    ], [1.0, 6.2, 6.8, 2.9])

    doc.add_heading("Para la declaración anual (sólo si aplica)", level=2)
    tabla(doc, ["", "Documento", "Detalle", "Formato"], [
        (C, "Constancias de retenciones", "De sueldos, honorarios, arrendamiento o intereses", "PDF o XML"),
        (C, "Estados de cuenta de inversiones", "De todo el año, con sus constancias de intereses", "PDF"),
        (C, "Facturas de gastos personales", "Médicos, colegiaturas, intereses hipotecarios u otros, para revisar si se "
                                             "pueden deducir", "XML y PDF"),
        (C, "Compras o ventas de bienes", "Escrituras, avalúos o facturas de inmuebles, vehículos o acciones", "PDF"),
        (C, "Otros ingresos del año", "Herencias, donativos, premios, préstamos recibidos o ingresos del extranjero", "Correo"),
    ], [1.0, 6.2, 6.8, 2.9])

    doc.add_heading("Datos generales (la primera vez, o si cambiaron)", level=2)
    tabla(doc, ["", "Documento", "Detalle", "Formato"], [
        (C, "Constancia de situación fiscal", "Reciente, descargada del portal del SAT", "PDF"),
        (C, "Identificación oficial", "Del contribuyente o de su representante legal", "PDF"),
        (C, "Comprobante de domicilio", "De los últimos tres meses", "PDF"),
        (C, "Acta constitutiva y poderes", "Sólo personas morales, con sus modificaciones", "PDF"),
    ], [1.0, 6.2, 6.8, 2.9])

    p = parrafo(doc, "No envíe por correo su e.firma ni su contraseña del SAT. Si el despacho las necesita, se las pedirá por el "
                     "medio seguro que acordamos.", negrita=True, tam=9.5)
    doc.add_heading("Cómo enviarlos", level=2)
    parrafo(doc, "Por [correo electrónico / carpeta compartida / portal del despacho]: [dirección o liga]. Si tiene dudas, "
                 "llame o escriba a [nombre], al [teléfono].")
    parrafo(doc, "Gracias por su apoyo.")
    parrafo(doc, "")
    parrafo(doc, "Atentamente,", despues=24)
    for t in ("[Nombre de quien firma]", "[Cargo]", "[Nombre del despacho]"):
        parrafo(doc, t, despues=0)
    return doc


def guardar_documento():
    return guardar(construir(), ARCHIVO)


if __name__ == "__main__":
    print(guardar_documento())
