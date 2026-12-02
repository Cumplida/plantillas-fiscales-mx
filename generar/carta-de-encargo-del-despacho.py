"""Genera plantillas/carta-de-encargo-del-despacho.docx: carta con la que el despacho confirma al cliente qué servicios
presta, qué no incluye, qué necesita de él, honorarios, comunicación, vigencia y firmas.

    python3 generar/carta-de-encargo-del-despacho.py

Es un formato de trabajo: no cita leyes ni sustituye la revisión de un abogado. Licencia MIT (ver LICENSE-MIT). El
formato generado: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from documento import AZUL, GRIS, fondo_celda, guardar, instrucciones, nuevo, parrafo, texto
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Cm, Pt

ARCHIVO = "carta-de-encargo-del-despacho.docx"
TITULO = "Carta de encargo del despacho"
C = "☐"


def seccion(doc, n, titulo):
    doc.add_heading(f"{n}. {titulo}", level=2)


def lista(doc, items, casilla=True):
    for it in items:
        p = parrafo(doc, f"{C}  {it}" if casilla else f"•  {it}", despues=2)
        p.paragraph_format.left_indent = Cm(0.5)


def construir():
    doc = nuevo(TITULO, "Formato del despacho para confirmar por escrito los servicios, honorarios y responsabilidades")
    instrucciones(doc, [
        "Reemplace los campos sombreados [entre corchetes], marque los servicios que sí presta y borre lo que no aplique.",
        "Es un formato de trabajo, no un contrato revisado por un abogado: antes de usarlo, revíselo con su asesor legal y "
        "ajústelo a su despacho.",
        "Imprima dos tantos: uno para el cliente y otro, firmado, para el expediente.",
    ])
    p = doc.add_heading("Carta de encargo de servicios contables y fiscales", level=1)
    parrafo(doc, "[Ciudad], a [fecha]", alinear="derecha")
    for t in ("[Nombre o razón social del cliente]", "RFC: [RFC del cliente]", "[Domicilio del cliente]", "Presente"):
        parrafo(doc, t, despues=0, negrita=t.startswith("[Nombre"))
    parrafo(doc, "")
    parrafo(doc, "Esta carta confirma los términos en que [Nombre del despacho] (el despacho) prestará sus servicios a [Nombre "
                 "o razón social del cliente] (el cliente). Si está de acuerdo, fírmela y devuélvanos un tanto.",
            alinear="justificar")

    seccion(doc, 1, "Servicios que incluye")
    parrafo(doc, "Marque los que presta el despacho a este cliente:", tam=9.5, color=GRIS)
    lista(doc, [
        "Contabilidad mensual: registro, conciliaciones bancarias, balanza de comprobación y estados financieros.",
        "Cálculo y presentación de los pagos provisionales mensuales de ISR y de IVA.",
        "Declaración informativa de operaciones con terceros (DIOT).",
        "Envío de la contabilidad electrónica.",
        "Nómina: cálculo, recibos de nómina (CFDI) y cuotas de seguridad social.",
        "Declaración anual.",
        "Revisión mensual de la opinión de cumplimiento, del buzón tributario y de la vigencia de la e.firma.",
        "Otros: [describa].",
    ])
    seccion(doc, 2, "Servicios que no incluye")
    parrafo(doc, "Se cotizan aparte, por escrito, cuando el cliente los pida:", tam=9.5, color=GRIS)
    lista(doc, [
        "Atención de revisiones, requerimientos, cartas invitación o visitas de cualquier autoridad.",
        "Recursos, juicios u otros medios de defensa.",
        "Regularización de periodos anteriores al [mes y año de inicio].",
        "Dictámenes, auditorías, estudios de precios de transferencia y avalúos.",
        "Trámites ante otras dependencias o ante bancos.",
    ], casilla=False)
    seccion(doc, 3, "Lo que entrega el cliente")
    lista(doc, [
        "La información de cada mes (estados de cuenta, facturas, nómina y movimientos) a más tardar el día [5] del mes "
        "siguiente, por [correo / carpeta compartida / portal].",
        "Información completa y verdadera: el despacho trabaja con lo que recibe y avisa por escrito lo que falte o no cuadre.",
        "Aviso oportuno de cualquier cambio: domicilio, actividad, socios, cuentas bancarias, empleados o contratos.",
        "El pago de las contribuciones que resulten, con la línea de captura que le envíe el despacho.",
    ], casilla=False)
    parrafo(doc, "Si la información llega tarde, el despacho lo avisará por escrito y dirá qué consecuencias tiene para la "
                 "presentación de las declaraciones.", alinear="justificar")
    seccion(doc, 4, "Honorarios")
    lista(doc, [
        "Iguala mensual: $[monto] más IVA, pagadera dentro de los primeros [cinco] días de cada mes por [transferencia].",
        "Declaración anual: $[monto] más IVA, pagadera al presentarla.",
        "Servicios adicionales: según la cotización que el cliente acepte por escrito.",
        "Los honorarios se revisan [cada enero / si cambia el volumen de operaciones o de empleados].",
    ], casilla=False)
    seccion(doc, 5, "Comunicación y entregables")
    lista(doc, [
        "Responsable del despacho: [nombre], [correo], [teléfono].",
        "Contacto del cliente: [nombre], [correo], [teléfono].",
        "El despacho envía el acuse de cada declaración y su línea de captura a [correo] dentro de los [dos] días hábiles "
        "siguientes a su presentación.",
        "Los estados financieros del mes se entregan a más tardar el día [20] del mes siguiente.",
    ], casilla=False)
    seccion(doc, 6, "e.firma y contraseñas")
    parrafo(doc, "El cliente decide si comparte con el despacho su e.firma o su contraseña del SAT. Si lo hace, el despacho las "
                 "guarda [describa cómo: bóveda cifrada, equipo dedicado] y sólo las usa para los servicios de esta carta. El "
                 "cliente puede revocarlas cuando quiera; al terminar esta carta, el despacho las devuelve o las borra y lo "
                 "confirma por escrito.", alinear="justificar")
    seccion(doc, 7, "Confidencialidad y datos personales")
    parrafo(doc, "El despacho guarda en reserva la información del cliente y la usa sólo para prestar estos servicios. El "
                 "tratamiento de los datos personales se rige por el aviso de privacidad del despacho: [liga o anexo].",
            alinear="justificar")
    seccion(doc, 8, "Vigencia y terminación")
    parrafo(doc, "Esta carta rige a partir del [fecha de inicio] por tiempo [indefinido / hasta el fecha]. Cualquiera de las "
                 "partes puede darla por terminada con aviso por escrito de [treinta] días naturales. Al terminar, el despacho "
                 "entrega al cliente [la contabilidad, los papeles de trabajo y los acuses] y queda pagado lo devengado hasta "
                 "esa fecha.", alinear="justificar")
    parrafo(doc, "")
    t = doc.add_table(rows=5, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    filas = [("Por el despacho", "El cliente"), ("", ""), ("[Nombre]", "[Nombre del cliente o su representante]"),
             ("[Cargo]", "[Cargo]"), ("Fecha: [fecha]", "Fecha: [fecha]")]
    for i, (a, b) in enumerate(filas):
        for j, v in enumerate((a, b)):
            celda = t.cell(i, j)
            celda.width = Cm(8.4)
            p = celda.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            if i == 1:
                p.paragraph_format.space_before = Pt(30)
                texto(p, "_______________________________")
            else:
                texto(p, v, negrita=i == 0, color=AZUL if i == 0 else None)
    return doc


def guardar_documento():
    return guardar(construir(), ARCHIVO)


if __name__ == "__main__":
    print(guardar_documento())
