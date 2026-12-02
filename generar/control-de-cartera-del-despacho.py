"""Genera plantillas/control-de-cartera-del-despacho.xlsx: clientes, obligaciones del mes, vencimientos con semáforo,
e.firma y opinión de cumplimiento por vencer, y un tablero de resumen.

    python3 generar/control-de-cartera-del-despacho.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_ENTERO, FMT_FECHA, MESES, MESES_CORTOS, PAPEL, alto, alto_para, anchos, fuente, guardar,
                   hoja_leame, libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo, unir,
                   validar_fecha, validar_formula, validar_lista, validar_numero)
from inhabiles import ANIO_FINAL, ANIO_INICIAL, tabla
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter

ARCHIVO = "control-de-cartera-del-despacho.xlsx"
TITULO = "Control de cartera del despacho"
NC = 60  # clientes
C0 = 7  # primera fila de clientes en «Clientes»
M0 = 8  # primera fila de «Mensuales»
OBLIG = ["ISR mensual", "IVA mensual", "DIOT"]
MESCOL = [get_column_letter(6 + i) for i in range(12)]  # F a Q en «Mensuales»
FMT_FECHA_O_VACIO = "dd/mm/yyyy;;"

# Guía por régimen (catálogo c_RegimenFiscal del Anexo 20, leído en la biblioteca de Cumplida el 1 de diciembre de 2026).
# clave -> descripción del catálogo, persona, ISR, IVA, DIOT, anual, fundamento
GUIA = [
    ("601-M", "601 General de Ley Personas Morales", "Moral", "Sí", "Sí", "Sí", "Sí",
     "ISR: LISR 14 (día 17). IVA: LIVA 5-D (día 17). DIOT: LIVA 32, fr. VIII (día 17). Anual: LISR 76, fr. V (tres meses)."),
    ("605-F", "605 Sueldos y Salarios e Ingresos Asimilados a Salarios", "Física", "No", "No", "No", "No",
     "Sin pagos mensuales propios. Anual: márquela «Sí» en el cliente si está obligado a presentarla (LISR 150)."),
    ("606-F", "606 Arrendamiento", "Física", "Sí", "Sí", "Sí", "Sí",
     "ISR: LISR 116 (mensual o trimestral, día 17). IVA y DIOT: márquelos «No» si sólo renta casa habitación. Anual: LISR 150 (abril)."),
    ("612-F", "612 Personas Físicas con Actividades Empresariales y Profesionales", "Física", "Sí", "Sí", "Sí", "Sí",
     "ISR: LISR 106 (día 17). IVA: LIVA 5-D. DIOT: LIVA 32, fr. VIII. Anual: LISR 150 (abril)."),
    ("616-F", "616 Sin obligaciones fiscales", "Física", "No", "No", "No", "No", "Sin obligaciones periódicas."),
    ("626-F", "626 Régimen Simplificado de Confianza", "Física", "Sí", "Sí", "Sí", "Sí",
     "ISR: LISR 113-E (día 17). IVA: LIVA 5-D. DIOT: LIVA 32, fr. VIII. Anual: LISR 113-F (abril)."),
    ("626-M", "626 Régimen Simplificado de Confianza", "Moral", "", "Sí", "Sí", "",
     "IVA: LIVA 5-D. DIOT: LIVA 32, fr. VIII. ISR y anual de una persona moral en este régimen: defínalos en el cliente."),
]
REGIMENES = sorted({g[1] for g in GUIA})
EQUIPO = ["Ana Ruiz", "Luis Pérez", "Marta Gil"]
SENTIDOS = ["Positiva", "Negativa", "Sin consultar"]

_DIC = "0123456789ABCDEFGHIJKLMN&OPQRSTUVWXYZ Ñ"


def rfc_inventado(base):
    """RFC inventado con su dígito verificador (algoritmo de rfc-mx)."""
    doce = base if len(base) == 12 else " " + base
    suma = sum(_DIC.index(c) * (13 - i) for i, c in enumerate(doce))
    r = suma % 11
    return base + ("0" if r == 0 else ("A" if 11 - r == 10 else str(11 - r)))


# Clientes de ejemplo (inventados): clave, nombre, base del RFC, régimen, responsable, ajustes ISR/IVA/DIOT/anual,
# vence e.firma, sentido de la opinión, fecha de la opinión, meses presentados (1 a 10 en 2026), notas
D = dt.date
CLIENTES = [
    ("C001", "Comercializadora Ejemplo, S.A. de C.V.", "ZZZ991231AB", 0, 0, ("", "", "", ""), D(2028, 3, 14), "Positiva", D(2026, 11, 20), 10, ""),
    ("C002", "Servicios Profesionales Modelo, S.C.", "ZZZ050101K2", 0, 1, ("", "", "", ""), D(2026, 12, 4), "Positiva", D(2026, 10, 2), 10, "Renovar e.firma"),
    ("C003", "Laura Ejemplo Ortiz", "ZZZL800101A1", 3, 0, ("", "", "", ""), D(2029, 6, 30), "Positiva", D(2026, 11, 28), 10, ""),
    ("C004", "Roberto Muestra Díaz", "ZZZR750615B2", 2, 2, ("", "No", "No", ""), D(2027, 2, 10), "Negativa", D(2026, 11, 15), 9, "Casa habitación"),
    ("C005", "Taller Ficticio, S.A. de C.V.", "ZZZ100315C3", 0, 1, ("", "", "", ""), D(2026, 10, 15), "Sin consultar", None, 8, "e.firma vencida"),
    ("C006", "Ana Inventada Ruiz", "ZZZA900220D4", 5, 2, ("", "", "", ""), D(2028, 9, 1), "Positiva", D(2026, 11, 3), 10, ""),
    ("C007", "Distribuidora Demo, S.A.", "ZZZ151120E5", 6, 0, ("Sí", "", "", "Sí"), D(2027, 7, 19), "Positiva", D(2026, 9, 1), 10, "RESICO PM"),
    ("C008", "Pedro Supuesto León", "ZZZP850505F6", 1, 1, ("", "", "", "Sí"), D(2030, 1, 22), "Sin consultar", None, 0, "Sólo anual"),
    ("C009", "Consultoría Patrón, S.C.", "ZZZ200707G7", 0, 2, ("", "", "", ""), D(2027, 11, 30), "Positiva", D(2026, 11, 25), 10, ""),
    ("C010", "Elena Prueba Soto", "ZZZE700909H8", 3, 0, ("", "", "", ""), D(2026, 12, 28), "Positiva", D(2026, 11, 10), 10, ""),
    ("C011", "Grupo Simulado, S.A. de C.V.", "ZZZ121212J9", 0, 2, ("", "", "", ""), D(2028, 4, 4), "Positiva", D(2026, 11, 30), 9, ""),
    ("C012", "Mario Hipotético Vega", "ZZZM650303K1", 4, 1, ("", "", "", ""), None, "Sin consultar", None, 0, "Sin obligaciones"),
]
REG_POR_INDICE = ["601 General de Ley Personas Morales", "605 Sueldos y Salarios e Ingresos Asimilados a Salarios",
                  "606 Arrendamiento", "612 Personas Físicas con Actividades Empresariales y Profesionales",
                  "616 Sin obligaciones fiscales", "626 Régimen Simplificado de Confianza",
                  "626 Régimen Simplificado de Confianza"]
EJERCICIO = 2026


def presentacion_ejemplo(vence, k, cliente_idx):
    """Fecha inventada de presentación: unos días antes del vencimiento; una presentada tarde."""
    if cliente_idx == 3 and k == 8:  # Roberto: septiembre, presentada tarde
        return vence + dt.timedelta(days=6)
    return vence - dt.timedelta(days=(cliente_idx * 3 + k) % 9 + 1)


def construir():
    dias, datos_inh = tabla()
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "La cartera del despacho en un libro: sus clientes con su régimen y su responsable, las declaraciones del mes con "
        "su vencimiento y su semáforo, la e.firma y la opinión de cumplimiento por vencer, y un tablero que lo resume.",
        "Lleva el control de los clientes del despacho. De cada cliente toma el RFC (de ahí sabe si es persona física o "
        "moral), el régimen y el responsable, y sugiere qué declaraciones se controlan (pago provisional de ISR, IVA, "
        "DIOT y anual) según el régimen; usted ajusta cada cliente. Calcula el vencimiento de cada mes (el día 17 del mes "
        "siguiente, prorrogado al día hábil siguiente con los días inhábiles del SAT) y pinta de rojo lo vencido sin "
        "presentar, de ámbar lo que vence pronto y de verde lo presentado. Avisa de las e.firmas que vencen y de las "
        "opiniones de cumplimiento negativas o viejas.",
        [
            "En «Clientes», borre los ejemplos y escriba los suyos: clave, nombre, RFC, régimen y responsable; la fecha "
            "de vencimiento de la e.firma y el sentido y la fecha de la última opinión de cumplimiento. Los nombres del "
            "equipo van en «Datos».",
            "En «Mensuales», al presentar cada declaración escriba la fecha de presentación en el mes que corresponde "
            "(o «N/A» si ese mes no aplica). En «Anual», la fecha de la anual.",
            "Abra «Tablero»: elija el ejercicio y vea lo vencido, lo que vence pronto, las e.firmas y las opiniones por "
            "atender, por mes y por responsable.",
        ],
        [
            ("CFF 12, vigente desde el 1 de enero de 2022: si el último día del plazo es inhábil, se prorroga al siguiente "
             "día hábil; en plazos para declarar y pagar, las vacaciones del SAT cuentan como hábiles.",
             "https://cumplida.com/biblioteca/ley/cff/12?fecha=2026-12-01"),
            ("Día 17 del mes siguiente: LISR 14 (personas morales), 106 (actividad empresarial y profesional), 113-E "
             "(RESICO de personas físicas) y 116 (arrendamiento); LIVA 5-D (IVA) y 32, fracción VIII (DIOT).",
             "https://cumplida.com/biblioteca/ley/liva/32?fecha=2026-12-01"),
            ("Anual: LISR 76, fracción V (personas morales, dentro de los tres meses siguientes al cierre del ejercicio); "
             "LISR 150 y 113-F (personas físicas, en abril del año siguiente).",
             "https://cumplida.com/biblioteca/ley/lisr/150?fecha=2026-12-01"),
            ("CFF 17-D: el certificado de la e.firma tiene una vigencia máxima de cuatro años desde su expedición.",
             "https://cumplida.com/biblioteca/ley/cff/17-D?fecha=2026-12-01"),
            ("Catálogo c_RegimenFiscal de los catálogos del CFDI 4.0 (Anexo 20), versión del 1 de octubre de 2026.",
             "https://cumplida.com/biblioteca"),
        ],
        [
            "La guía por régimen es una sugerencia para empezar: cada cliente tiene sus propias obligaciones (su "
            "constancia de situación fiscal manda). Ajuste las columnas ISR, IVA, DIOT y Anual de cada cliente.",
            f"Trae los días inhábiles del SAT de {ANIO_INICIAL} a 2026; para 2027 y {ANIO_FINAL} sólo descuenta sábados, "
            "domingos y los días del artículo 12 del CFF. Agregue en «Datos» los que publique el SAT.",
            "No considera los días adicionales que un decreto de facilidades da a ciertas personas físicas según su RFC, "
            "ni pagos trimestrales, bimestrales o semestrales: todo se controla por mes.",
            "Cada cuántos días renueva el despacho la opinión de cumplimiento es un criterio interno que usted fija en "
            "«Tablero»; no es un plazo legal.",
            f"Hasta {NC} clientes por libro.",
        ],
        [
            ("Tablero", "El ejercicio, la fecha de corte y el resumen: lo vencido, lo que vence pronto, e.firmas y "
                        "opiniones, por mes y por responsable."),
            ("Clientes", "Los clientes con su régimen, responsable, obligaciones, e.firma y opinión de cumplimiento."),
            ("Mensuales", "Pago provisional de ISR, IVA y DIOT de cada cliente, mes por mes, con su semáforo."),
            ("Anual", "La declaración anual de cada cliente con su fecha límite."),
            ("Datos", "Vencimientos del ejercicio, guía por régimen, días inhábiles y el equipo del despacho."),
        ],
        "Cumplida lleva este control sola: con la e.firma de cada cliente descarga del SAT sus declaraciones y acuses, "
        "sabe qué se presentó y qué no, vigila la e.firma, la opinión de cumplimiento y el buzón, y le avisa antes de "
        "que algo venza. Conózcala en cumplida.com/herramientas.",
    )
    tab = wb.create_sheet("Tablero")
    cli = wb.create_sheet("Clientes")
    men = wb.create_sheet("Mensuales")
    anu = wb.create_sheet("Anual")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    # Una sola columna de secciones, de arriba abajo: se lee e imprime en vertical.
    anchos(dat, {"A": 2, "B": 12, "C": 40, "D": 12, "E": 7, "F": 7, "G": 7, "H": 7, "I": 58, "J": 2})
    unir(dat, "B2:I2", "Datos del control", "titulo")
    alto(dat, 2, 30)
    unir(dat, "B4:I4", "Vencimientos de las declaraciones mensuales", "seccion")
    unir(dat, "B5:I5", '="Ejercicio "&Ejercicio&". Día 17 del mes siguiente, prorrogado al día hábil siguiente si es inhábil '
                       '(CFF 12). Cambie el ejercicio en «Tablero»."', "nota_1")
    for col, t in zip("BCD", ["Periodo", "Día 17 del mes siguiente", "Vence"]):
        pon(dat, f"{col}6", t, "encabezado")
    for m in range(1, 13):
        r = 6 + m
        pon(dat, f"B{r}", MESES[m - 1].capitalize(), "formula")
        pon(dat, f"C{r}", f"=DATE(Ejercicio,{m + 1},17)", "formula_c", FMT_FECHA)
        pon(dat, f"D{r}", f"=WORKDAY.INTL(C{r}-1,1,1,InhDecl)", "formula_b", FMT_FECHA)
        dat[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center")
    nombre(wb, "VenceMes", "Datos!$D$7:$D$18")
    for r, et, fx in ((20, "Anual PM", "=DATE(Ejercicio+1,3,31)"), (21, "Anual PF", "=DATE(Ejercicio+1,4,30)")):
        pon(dat, f"B{r}", et, "formula")
        pon(dat, f"C{r}", fx, "formula_c", FMT_FECHA)
        pon(dat, f"D{r}", f"=WORKDAY.INTL(C{r}-1,1,1,InhDecl)", "formula_b", FMT_FECHA)
        dat[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center")
    unir(dat, "E20:I21", "Personas morales: dentro de los tres meses siguientes al cierre del ejercicio (LISR 76, fr. V). "
                         "Personas físicas: en abril del año siguiente (LISR 150 y 113-F).", "nota_c")
    nombre(wb, "VenceAnualPM", "Datos!$D$20")
    nombre(wb, "VenceAnualPF", "Datos!$D$21")

    g0 = 23
    unir(dat, f"B{g0}:I{g0}", "Guía por régimen (sugerencia; cada cliente se ajusta en «Clientes»)", "seccion")
    for col, t in zip("BCDEFGHI", ["Clave", "Régimen (catálogo c_RegimenFiscal)", "Persona", "ISR", "IVA", "DIOT", "Anual",
                                   "Fundamento"]):
        pon(dat, f"{col}{g0 + 1}", t, "encabezado" if col not in "CI" else "encabezado_izq")
    for i, g in enumerate(GUIA):
        r = g0 + 2 + i
        for col, v in zip("BCDEFGHI", g):
            pon(dat, f"{col}{r}", v, "dato_texto" if col in "CI" else "dato")
            if col in "DEFGH":
                dat[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")
        alto_para(dat, r, g[7], 62, tam=9, minimo=18)
    fg = g0 + 1 + len(GUIA)
    for n, col in (("GuiaClave", "B"), ("GuiaISR", "E"), ("GuiaIVA", "F"), ("GuiaDIOT", "G"), ("GuiaAnual", "H")):
        nombre(wb, n, f"Datos!${col}${g0 + 2}:${col}${fg}")

    l0 = fg + 2
    unir(dat, f"B{l0}:I{l0}", "Listas", "seccion")
    pon(dat, f"C{l0 + 1}", "Regímenes", "encabezado_izq")
    for i, rg in enumerate(REGIMENES):
        pon(dat, f"C{l0 + 2 + i}", rg, "dato_texto")
    nombre(wb, "Regimenes", f"Datos!$C${l0 + 2}:$C${l0 + 1 + len(REGIMENES)}")
    unir(dat, f"E{l0 + 1}:G{l0 + 1}", "Opinión", "encabezado")
    for k, s in enumerate(SENTIDOS):
        unir(dat, f"E{l0 + 2 + k}:G{l0 + 2 + k}", s, "dato")
    nombre(wb, "Sentidos", f"Datos!$E${l0 + 2}:$E${l0 + 1 + len(SENTIDOS)}")
    pon(dat, f"I{l0 + 1}", "Equipo del despacho (escriba aquí sus nombres)", "encabezado_izq")
    for k in range(8):
        pon(dat, f"I{l0 + 2 + k}", EQUIPO[k] if k < len(EQUIPO) else None, "entrada")
    nombre(wb, "Equipo", f"Datos!$I${l0 + 2}:$I${l0 + 9}")

    d0 = l0 + 12
    unir(dat, f"B{d0}:I{d0}", "Días que no se cuentan para declarar", "seccion")
    unir(dat, f"B{d0 + 1}:I{d0 + 1}", f"Lunes a viernes: los del CFF 12 ({ANIO_INICIAL} a {ANIO_FINAL}) y los días inhábiles del "
                                      f"SAT ({ANIO_INICIAL} a 2026, regla 2.1.6). Las vacaciones del SAT no están porque para "
                                      "declarar y pagar son días hábiles (CFF 12). Agregue al final los que publique el SAT.",
         "nota")
    alto(dat, d0 + 1, 26)
    pon(dat, f"B{d0 + 2}", "Fecha", "encabezado")
    unir(dat, f"C{d0 + 2}:I{d0 + 2}", "Motivo", "encabezado_izq")
    r = d0 + 3
    ini_inh = r
    for d in dias:
        if not d["cuenta_en_declaraciones"]:
            continue
        pon(dat, f"B{r}", d["fecha"], "dato", FMT_FECHA)
        unir(dat, f"C{r}:I{r}", f"{d['motivo']} · {d['fundamento']}", "dato")
        dat[f"C{r}"].font = fuente(size=8)
        r += 1
    for k in range(10):
        pon(dat, f"B{r}", None, "entrada", FMT_FECHA)
        unir(dat, f"C{r}:I{r}", "Agregado por usted" if k == 0 else None, "entrada")
        r += 1
    validar_fecha(dat, f"B{r - 10}:B{r - 1}")
    nombre(wb, "InhDecl", f"Datos!$B${ini_inh}:$B${r - 1}")
    preparar(dat, TITULO, area=f"A1:J{r - 1}", filas_titulo=None)
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Tablero
    anchos(tab, {"A": 2, "B": 27, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 2})
    unir(tab, "B2:H2", "Tablero del despacho", "titulo")
    alto(tab, 2, 30)
    unir(tab, "B3:H3", '="Ejercicio "&Ejercicio&" · corte al "&DAY(Corte)&"/"&MONTH(Corte)&"/"&YEAR(Corte)&IF(Tablero!$C$7="","'
                       ' (hoy)","")', "subtitulo")
    unir(tab, "B5:H5", "Ajustes", "seccion")
    ajustes = [
        (6, "Ejercicio que se controla", EJERCICIO, "0", "Año de los periodos: enero a diciembre. Las fechas de vencimiento "
                                                         "se recalculan solas."),
        (7, "Fecha de corte", None, FMT_FECHA, "Vacía: hoy. Escriba una fecha para ver cómo estaba la cartera ese día."),
        (8, "Días de aviso: declaraciones", 5, "0", "Lo que vence en estos días o menos se pinta de ámbar."),
        (9, "Días de aviso: e.firma", 30, "0", "Una e.firma que vence en estos días o menos se marca «Por vencer»."),
        (10, "Renovar la opinión cada (días)", 30, "0", "Criterio interno del despacho, no un plazo legal: una opinión de "
                                                        "cumplimiento más vieja se marca «Por renovar»."),
    ]
    for r, et, v, fmt, txt in ajustes:
        pon(tab, f"B{r}", et, "etiqueta")
        pon(tab, f"C{r}", v, "entrada", fmt)
        unir(tab, f"D{r}:H{r}", txt, "nota_c")
        alto(tab, r, 22)
    validar_numero(tab, "C6", ANIO_INICIAL, ANIO_FINAL - 1, entero=True, titulo="Ejercicio",
                   mensaje=f"Un año de {ANIO_INICIAL} a {ANIO_FINAL - 1}.")
    validar_fecha(tab, "C7")
    validar_numero(tab, "C8:C10", 0, 365, entero=True, titulo="Días", mensaje="Número de días, de 0 a 365.")
    nombre(wb, "Ejercicio", "Tablero!$C$6")
    pon(tab, "J7", "=IF(ISNUMBER(C7),INT(C7),TODAY())", "nota_1", FMT_FECHA)
    tab["J7"].font = fuente(size=8, color="FFFFFF")
    nombre(wb, "Corte", "Tablero!$J$7")
    nombre(wb, "AvisoDecl", "Tablero!$C$8")
    nombre(wb, "AvisoFirma", "Tablero!$C$9")
    nombre(wb, "RenovarOpinion", "Tablero!$C$10")

    rg_cli = lambda col: f"Clientes!${col}${C0}:${col}${C0 + NC - 1}"  # noqa: E731
    rg_men = lambda col: f"Mensuales!${col}${M0}:${col}${M0 + 3 * NC - 1}"  # noqa: E731
    unir(tab, "B12:H12", "Hoy", "seccion")
    kpis = [
        ("B", "Clientes", f'=COUNTIF({rg_cli("D")},"?*")', None),
        ("C", "Declaraciones vencidas sin presentar", f"=SUM({rg_men('R')})", "mal"),
        ("D", '="Vencen en "&AvisoDecl&" días o menos"', f"=SUM({rg_men('S')})", "aviso"),
        ("E", "Presentadas tarde", f"=SUM({rg_men('U')})", None),
        ("F", "e.firmas vencidas o por vencer", f'=COUNTIF({rg_cli("O")},"Vencida")+COUNTIF({rg_cli("O")},"Por vencer")', "mal"),
        ("G", "Opiniones negativas o por renovar", f'=COUNTIF({rg_cli("R")},"Negativa")+COUNTIF({rg_cli("R")},"Por renovar")', "mal"),
        ("H", "Anuales vencidas o por vencer", f'=COUNTIF(Anual!$I${C0}:$I${C0 + NC - 1},"Vencida")+COUNTIF(Anual!$I${C0}:$I${C0 + NC - 1},"Por vencer")', "aviso"),
    ]
    for col, et, fx, clase in kpis:
        pon(tab, f"{col}13", et, "kpi_etiqueta")
        pon(tab, f"{col}14", fx, "kpi", FMT_ENTERO)
        if clase:
            semaforo(tab, f"{col}14", [(f"{col}14>0", clase)])
    alto(tab, 13, 40)
    alto(tab, 14, 40)
    pos = '(COUNTIF(VenceMes,"<"&Corte)+1)'
    vence_pos = f"INDEX(VenceMes,{pos})"
    unir(tab, "B15:H15",
         f'=IF({pos}>12,"",'
         f'"Próximo vencimiento: "&DAY({vence_pos})&"/"&MONTH({vence_pos})&"/"&YEAR({vence_pos})'
         f'&" (periodo de "&LOWER(INDEX(Datos!$B$7:$B$18,{pos}))&"): faltan "&INDEX($G$19:$G$30,{pos})&" declaraciones por presentar.")',
         "texto_1")
    tab["B15"].font = fuente(bold=True, color=AZUL)
    alto(tab, 15, 24)

    unir(tab, "B17:H17", "Por mes", "seccion")
    for col, t in zip("BCDEFGH", ["Periodo", "Vence", "Aplican", "Presentadas", "N/A", "Pendientes", "Vencidas"]):
        pon(tab, f"{col}18", t, "encabezado")
    for m in range(12):
        r = 19 + m
        mc = MESCOL[m]
        pon(tab, f"B{r}", MESES[m].capitalize(), "formula")
        pon(tab, f"C{r}", f"=INDEX(VenceMes,{m + 1})", "formula_c", FMT_FECHA)
        pon(tab, f"D{r}", f'=COUNTIF({rg_men("E")},"Sí")', "formula_c", FMT_ENTERO)
        pon(tab, f"E{r}", f'=SUMPRODUCT(({rg_men("E")}="Sí")*ISNUMBER({rg_men(mc)}))', "formula_c", FMT_ENTERO)
        pon(tab, f"F{r}", f'=SUMPRODUCT(({rg_men("E")}="Sí")*({rg_men(mc)}="N/A"))', "formula_c", FMT_ENTERO)
        pon(tab, f"G{r}", f"=D{r}-E{r}-F{r}", "formula_c", FMT_ENTERO)
        pon(tab, f"H{r}", f"=IF(C{r}<Corte,G{r},0)", "formula_c", FMT_ENTERO)
    semaforo(tab, "H19:H30", [("H19>0", "mal")])
    semaforo(tab, "G19:G30", [("AND(G19>0,$C19>=$J$7,$C19-$J$7<=$C$8)", "aviso")])

    unir(tab, "B32:H32", "Por responsable", "seccion")
    for col, t in zip("BCDEFGH", ["Responsable", "Clientes", "Vencidas", "Por vencer", "Presentadas tarde", "e.firmas",
                                  "Opiniones"]):
        pon(tab, f"{col}33", t, "encabezado")
    for k in range(8):
        r = 34 + k
        pon(tab, f"B{r}", f'=IF(INDEX(Equipo,{k + 1})="","",INDEX(Equipo,{k + 1}))', "formula")
        ok = f'B{r}<>""'
        pon(tab, f"C{r}", f'=IF({ok},COUNTIFS({rg_cli("G")},B{r},{rg_cli("D")},"?*"),"")', "formula_c", FMT_ENTERO)
        pon(tab, f"D{r}", f'=IF({ok},SUMIF({rg_men("C")},B{r},{rg_men("R")}),"")', "formula_c", FMT_ENTERO)
        pon(tab, f"E{r}", f'=IF({ok},SUMIF({rg_men("C")},B{r},{rg_men("S")}),"")', "formula_c", FMT_ENTERO)
        pon(tab, f"F{r}", f'=IF({ok},SUMIF({rg_men("C")},B{r},{rg_men("U")}),"")', "formula_c", FMT_ENTERO)
        pon(tab, f"G{r}", f'=IF({ok},COUNTIFS({rg_cli("G")},B{r},{rg_cli("O")},"Vencida")+COUNTIFS({rg_cli("G")},B{r},{rg_cli("O")},"Por vencer"),"")',
            "formula_c", FMT_ENTERO)
        pon(tab, f"H{r}", f'=IF({ok},COUNTIFS({rg_cli("G")},B{r},{rg_cli("R")},"Negativa")+COUNTIFS({rg_cli("G")},B{r},{rg_cli("R")},"Por renovar"),"")',
            "formula_c", FMT_ENTERO)
    semaforo(tab, "D34:D41", [("N(D34)>0", "mal")])
    semaforo(tab, "E34:E41", [("N(E34)>0", "aviso")])

    unir(tab, "B43:H43", "Clientes con declaraciones vencidas", "seccion")
    for col, t in zip("BCDEFGH", ["Clave", "Cliente", "", "", "Responsable", "Vencidas", "Por vencer"]):
        if t:
            pon(tab, f"{col}44", t, "encabezado")
    tab.merge_cells("C44:E44")
    rg_x = rg_cli("Y")
    for k in range(12):
        r = 45 + k
        idx = f"MATCH({k + 1},{rg_x},0)"
        ok = f"MAX({rg_x})>={k + 1}"
        pon(tab, f"B{r}", f'=IF({ok},INDEX({rg_cli("B")},{idx}),"")', "formula")
        unir(tab, f"C{r}:E{r}", f'=IF({ok},INDEX({rg_cli("C")},{idx}),"")', "formula")
        pon(tab, f"F{r}", f'=IF({ok},INDEX({rg_cli("G")},{idx}),"")', "formula")
        pon(tab, f"G{r}", f'=IF({ok},INDEX({rg_cli("W")},{idx}),"")', "formula_c", FMT_ENTERO)
        pon(tab, f"H{r}", f'=IF({ok},INDEX({rg_cli("X")},{idx}),"")', "formula_c", FMT_ENTERO)
    unir(tab, "B57:H57", '=IF(MAX(' + rg_x + ')=0,"Ningún cliente con declaraciones vencidas.",IF(MAX(' + rg_x + ')>12,"Se muestran 12 de "&MAX(' + rg_x + ')&".",""))', "nota_1")
    c = tab["B59"]
    unir(tab, "B59:H59", "Cumplida hace este control sola, con los acuses que descarga del SAT de cada cliente: "
                         "cumplida.com/herramientas", "texto_1")
    tab["B59"].font = fuente(color=AZUL, bold=True)
    tab["B59"].fill = relleno(PAPEL)
    alto(tab, 59, 24)
    pie_visible(tab, 60, "B", "H")
    preparar(tab, TITULO, area="A1:I60", ajustar_alto=True)
    proteger(tab)

    # ------------------------------------------------------------------------------------------------ Clientes
    cols = {"A": 5, "B": 7, "C": 30, "D": 15, "E": 8, "F": 40, "G": 12, "H": 6, "I": 6, "J": 6, "K": 6, "L": 20,
            "M": 11, "N": 7, "O": 11, "P": 12, "Q": 11, "R": 12, "S": 22, "T": 6, "U": 6, "V": 6, "W": 8, "X": 8,
            "Y": 6, "Z": 8}
    anchos(cli, cols)
    unir(cli, "A1:S1", "Clientes", "titulo")
    alto(cli, 1, 30)
    unir(cli, "A2:S2", "Celdas color crema: lo que llena usted. En ISR, IVA, DIOT y Anual deje vacío para usar la guía por "
                       "régimen o escriba «Sí» o «No» para ajustar al cliente.", "subtitulo")
    alto(cli, 2, 30)
    grupos = [("A4:G4", "Cliente"), ("H4:L4", "Declaraciones que se controlan"), ("M4:O4", "e.firma"),
              ("P4:R4", "Opinión de cumplimiento"), ("T4:Z4", "Uso interno")]
    for rg, t in grupos:
        unir(cli, rg, t, "subencabezado_c")
    enc = ["N.º", "Clave", "Nombre o razón social", "RFC", "Persona", "Régimen", "Responsable", "ISR", "IVA", "DIOT",
           "Anual", "Se controlan", "Vence", "Días", "Estado", "Sentido", "Fecha", "Estado", "Notas", "ISR", "IVA", "DIOT",
           "Vencidas", "Por vencer", "Lista", "Anual"]
    for i, t in enumerate(enc):
        col = get_column_letter(1 + i)
        if col == "S":
            pon(cli, f"S6", t, "encabezado")
            continue
        pon(cli, f"{col}6", t, "encabezado")
    # Columnas internas: T ISR, U IVA, V DIOT, W vencidas, X por vencer, Y orden en la lista de vencidas, Z anual
    enc_int = {"T": "ISR", "U": "IVA", "V": "DIOT", "W": "Vencidas", "X": "Por vencer", "Y": "Lista", "Z": "Anual"}
    for col, t in enc_int.items():
        pon(cli, f"{col}6", t, "subencabezado_c")
    alto(cli, 6, 30)
    for i in range(NC):
        r = C0 + i
        ej = CLIENTES[i] if i < len(CLIENTES) else None
        pon(cli, f"A{r}", i + 1, "formula_c", FMT_ENTERO)
        cli[f"A{r}"].font = fuente(size=9, color="67645C")
        pon(cli, f"B{r}", ej[0] if ej else None, "entrada")
        pon(cli, f"C{r}", ej[1] if ej else None, "entrada")
        pon(cli, f"D{r}", rfc_inventado(ej[2]) if ej else None, "entrada", "@")
        pon(cli, f"E{r}", f'=IF(LEN(TRIM(D{r}))=13,"Física",IF(LEN(TRIM(D{r}))=12,"Moral",IF(D{r}="","","¿RFC?")))', "formula_c")
        pon(cli, f"F{r}", REG_POR_INDICE[ej[3]] if ej else None, "entrada_texto")
        cli[f"F{r}"].font = fuente(size=9, color="1A2B4A")
        pon(cli, f"G{r}", EQUIPO[ej[4]] if ej else None, "entrada")
        for j, col in enumerate("HIJK"):
            pon(cli, f"{col}{r}", (ej[5][j] or None) if ej else None, "entrada")
            cli[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")
        clave_guia = f'LEFT(F{r},3)&"-"&IF(E{r}="Moral","M","F")'
        for col_ef, col_aj, guia in (("T", "H", "GuiaISR"), ("U", "I", "GuiaIVA"), ("V", "J", "GuiaDIOT"), ("Z", "K", "GuiaAnual")):
            pon(cli, f"{col_ef}{r}", f'=IF(D{r}="","",IF({col_aj}{r}<>"",{col_aj}{r},IF(ISNUMBER(MATCH({clave_guia},GuiaClave,0)),'
                                     f'INDEX({guia},MATCH({clave_guia},GuiaClave,0)),"")))', "formula_c")
        pon(cli, f"L{r}", f'=IF(D{r}="","",IF(OR(T{r}="",U{r}="",V{r}="",Z{r}=""),"Defina las obligaciones",'
                          f'IF(T{r}="Sí","ISR · ","")&IF(U{r}="Sí","IVA · ","")&IF(V{r}="Sí","DIOT · ","")&IF(Z{r}="Sí","Anual","")))',
            "formula_texto")
        cli[f"L{r}"].font = fuente(size=9)
        pon(cli, f"M{r}", ej[6] if ej else None, "entrada", FMT_FECHA)
        pon(cli, f"N{r}", f'=IF(ISNUMBER(M{r}),M{r}-Corte,"")', "formula_c", "0")
        pon(cli, f"O{r}", f'=IF(D{r}="","",IF(NOT(ISNUMBER(M{r})),"Sin fecha",IF(M{r}<Corte,"Vencida",'
                          f'IF(M{r}-Corte<=AvisoFirma,"Por vencer","Vigente"))))', "formula_c")
        pon(cli, f"P{r}", ej[7] if ej else None, "entrada")
        pon(cli, f"Q{r}", ej[8] if ej else None, "entrada", FMT_FECHA)
        pon(cli, f"R{r}", f'=IF(D{r}="","",IF(OR(P{r}="",P{r}="Sin consultar"),"Sin consultar",IF(P{r}="Negativa","Negativa",'
                          f'IF(NOT(ISNUMBER(Q{r})),"Sin fecha",IF(Corte-Q{r}>RenovarOpinion,"Por renovar","Positiva")))))', "formula_c")
        pon(cli, f"S{r}", ej[10] if ej else None, "entrada_texto")
        m_ini = M0 + 3 * i
        pon(cli, f"W{r}", f"=SUM(Mensuales!R{m_ini}:R{m_ini + 2})", "formula_c", FMT_ENTERO)
        pon(cli, f"X{r}", f"=SUM(Mensuales!S{m_ini}:S{m_ini + 2})", "formula_c", FMT_ENTERO)
        pon(cli, f"Y{r}", f"=IF(W{r}>0,1,0)" if i == 0 else f"=Y{r - 1}+IF(W{r}>0,1,0)", "formula_c", FMT_ENTERO)
        for col in "TUVWXYZ":
            cli[f"{col}{r}"].font = fuente(size=8, color="67645C")
    fin_cli = C0 + NC - 1
    validar_lista(cli, f"F{C0}:F{fin_cli}", formula="Regimenes", titulo="Régimen", mensaje="Elija el régimen del catálogo.")
    validar_lista(cli, f"G{C0}:G{fin_cli}", formula="Equipo", titulo="Responsable",
                  mensaje="Elija de la lista; los nombres se escriben en «Datos».")
    validar_lista(cli, f"H{C0}:K{fin_cli}", ["Sí", "No"], titulo="Ajuste", mensaje="Vacío: lo que dice la guía por régimen. Sí o No: su ajuste.")
    validar_fecha(cli, f"M{C0}:M{fin_cli} Q{C0}:Q{fin_cli}")
    validar_lista(cli, f"P{C0}:P{fin_cli}", formula="Sentidos", titulo="Opinión", mensaje="Sentido de la última opinión de cumplimiento.")
    validar_formula(cli, f"B{C0}:B{fin_cli}", f"COUNTIF($B${C0}:$B${fin_cli},B{C0})=1", titulo="Clave",
                    mensaje="Una clave corta y única por cliente.", error="Esa clave ya existe: use una distinta.")
    semaforo(cli, f"O{C0}:O{fin_cli}", [(f'O{C0}="Vencida"', "mal"), (f'O{C0}="Por vencer"', "aviso"), (f'O{C0}="Vigente"', "bien"),
                                        (f'O{C0}="Sin fecha"', "neutro")])
    semaforo(cli, f"R{C0}:R{fin_cli}", [(f'R{C0}="Negativa"', "mal"), (f'R{C0}="Por renovar"', "aviso"), (f'R{C0}="Positiva"', "bien"),
                                        (f'OR(R{C0}="Sin consultar",R{C0}="Sin fecha")', "neutro")])
    semaforo(cli, f"L{C0}:L{fin_cli}", [(f'L{C0}="Defina las obligaciones"', "aviso")])
    semaforo(cli, f"E{C0}:E{fin_cli}", [(f'E{C0}="¿RFC?"', "mal")])
    for r in range(C0, C0 + len(CLIENTES)):
        alto(cli, r, 26)
    nombre(wb, "CliClave", f"Clientes!$B${C0}:$B${fin_cli}")
    preparar(cli, TITULO, area=f"A1:S{C0 + 29}", horizontal=True, filas_titulo="4:6", congelar=f"D{C0}")
    proteger(cli)

    # ------------------------------------------------------------------------------------------------ Mensuales
    anchos(men, {"A": 7, "B": 28, "C": 12, "D": 11, "E": 9, **{c: 9.5 for c in MESCOL}, "R": 9.5, "S": 9.5, "T": 10.5, "U": 8})
    unir(men, "A1:U1", '="Declaraciones mensuales del ejercicio "&Ejercicio', "titulo")
    alto(men, 1, 30)
    unir(men, "A2:U2", "Escriba la fecha en que presentó cada declaración, o «N/A» si ese mes no aplica. Rojo: vencida sin "
                       "presentar. Ámbar: vence pronto, o se presentó después del vencimiento. Verde: presentada a tiempo. "
                       "Gris: no se controla para ese cliente.", "subtitulo")
    alto(men, 2, 30)
    pon(men, "A3", "Corte", "nota_1")
    pon(men, "B3", "=Corte", "nota_1", FMT_FECHA)
    men["B3"].alignment = Alignment(horizontal="left", vertical="center")
    pon(men, "C3", "Aviso (días)", "nota_1")
    pon(men, "D3", "=AvisoDecl", "nota_1", "0")
    for i, mc in enumerate(MESCOL):
        pon(men, f"{mc}5", f"=INDEX(VenceMes,{i + 1})", "subencabezado_c", "dd/mm")
        pon(men, f"{mc}6", MESES_CORTOS[i], "encabezado")
    unir(men, "A5:E5", "Vence →", "subencabezado")
    men["A5"].alignment = Alignment(horizontal="right", vertical="center")
    for col, t in zip("ABCDE", ["Clave", "Cliente", "Responsable", "Obligación", "Se controla"]):
        pon(men, f"{col}6", t, "encabezado")
    for col, t in zip("RSTU", ["Vencidas", "Por vencer", "Presentadas", "Tarde"]):
        pon(men, f"{col}6", t, "encabezado")
    unir(men, "R5:U5", "Conteo", "subencabezado_c")
    alto(men, 6, 28)
    for i in range(NC):
        rc = C0 + i
        ej = CLIENTES[i] if i < len(CLIENTES) else None
        for j, ob in enumerate(OBLIG):
            r = M0 + 3 * i + j
            hay = f'Clientes!$D${rc}<>""'
            pon(men, f"A{r}", f'=IF({hay},Clientes!$B${rc},"")', "formula")
            pon(men, f"B{r}", f'=IF({hay},Clientes!$C${rc},"")', "formula_texto")
            pon(men, f"C{r}", f'=IF({hay},Clientes!$G${rc},"")', "formula")
            pon(men, f"D{r}", f'=IF({hay},"{ob}","")', "formula")
            col_ef = "TUV"[j]
            pon(men, f"E{r}", f'=IF({hay},IF(Clientes!${col_ef}${rc}="","Definir",Clientes!${col_ef}${rc}),"")', "formula_c")
            for col in "ABCD":
                men[f"{col}{r}"].font = fuente(size=9)
            for k, mc in enumerate(MESCOL):
                v = None
                if ej and k < ej[9]:
                    aplica = _efectiva(ej, j)
                    if aplica == "Sí":
                        vence = _vence_ejemplo(k)
                        v = presentacion_ejemplo(vence, k, i)
                pon(men, f"{mc}{r}", v, "entrada", "dd/mm")
                men[f"{mc}{r}"].alignment = Alignment(horizontal="center", vertical="center")
            fila = f"F{r}:Q{r}"
            pon(men, f"R{r}", f'=SUMPRODUCT(($E{r}="Sí")*({fila}="")*($F$5:$Q$5<Corte))', "formula_c", FMT_ENTERO)
            pon(men, f"S{r}", f'=SUMPRODUCT(($E{r}="Sí")*({fila}="")*($F$5:$Q$5>=Corte)*($F$5:$Q$5-Corte<=AvisoDecl))',
                "formula_c", FMT_ENTERO)
            pon(men, f"T{r}", f"=SUMPRODUCT(ISNUMBER({fila})*1)", "formula_c", FMT_ENTERO)
            pon(men, f"U{r}", f'=SUMPRODUCT(($E{r}="Sí")*ISNUMBER({fila})*({fila}>$F$5:$Q$5))', "formula_c", FMT_ENTERO)
            if j == 2:
                for col in "ABCDEFGHIJKLMNOPQRSTU":
                    c = men[f"{col}{r}"]
                    b = c.border
                    c.border = Border(left=b.left, right=b.right, top=b.top, bottom=Side(style="thin", color="1A2B4A"))
    fin_m = M0 + 3 * NC - 1
    validar_formula(men, f"F{M0}:Q{fin_m}", f'OR(ISNUMBER(F{M0}),F{M0}="N/A")', titulo="Presentación",
                    mensaje="La fecha en que se presentó (dd/mm/aaaa) o N/A.", error="Escriba una fecha o N/A.")
    p0 = f"F{M0}"
    semaforo(men, f"F{M0}:Q{fin_m}", [
        (f'$E{M0}<>"Sí"', "neutro"),
        (f'{p0}="N/A"', "neutro"),
        (f"AND(ISNUMBER({p0}),{p0}>F$5)", "aviso"),
        (f"ISNUMBER({p0})", "bien"),
        (f"F$5<$B$3", "vencida"),  # llega aquí sólo una celda vacía (las de arriba atrapan fecha y N/A)
        (f"AND(F$5>=$B$3,F$5-$B$3<=$D$3)", "pronto"),
    ])
    semaforo(men, f"R{M0}:R{fin_m}", [(f"R{M0}>0", "mal")])
    semaforo(men, f"S{M0}:S{fin_m}", [(f"S{M0}>0", "aviso")])
    semaforo(men, f"E{M0}:E{fin_m}", [(f'E{M0}="Definir"', "aviso")])
    preparar(men, TITULO, area=f"A1:U{M0 + 3 * 15 - 1}", horizontal=True, filas_titulo="5:6", congelar=f"F{M0}")
    men.auto_filter.ref = f"A6:U{fin_m}"
    proteger(men)

    # ------------------------------------------------------------------------------------------------ Anual
    anchos(anu, {"A": 2, "B": 8, "C": 32, "D": 13, "E": 9, "F": 9, "G": 12, "H": 13, "I": 13, "J": 9, "K": 2})
    unir(anu, "B1:J1", '="Declaración anual del ejercicio "&Ejercicio', "titulo")
    alto(anu, 1, 30)
    unir(anu, "B2:J2", '="Se presenta en "&(Ejercicio+1)&". Personas morales: a más tardar el "&DAY(VenceAnualPM)&"/"&MONTH(VenceAnualPM)'
                       '&"/"&YEAR(VenceAnualPM)&" (LISR 76, fr. V). Personas físicas: a más tardar el "&DAY(VenceAnualPF)&"/"'
                       '&MONTH(VenceAnualPF)&"/"&YEAR(VenceAnualPF)&" (LISR 150), con la prórroga del CFF 12 ya aplicada."',
         "subtitulo")
    alto(anu, 2, 30)
    for col, t in zip("BCDEFGHIJ", ["Clave", "Cliente", "Responsable", "Persona", "Se controla", "Fecha límite",
                                     "Presentada el", "Estado", "Días"]):
        pon(anu, f"{col}6", t, "encabezado")
    alto(anu, 6, 28)
    for i in range(NC):
        r = C0 + i
        hay = f'Clientes!$D${r}<>""'
        pon(anu, f"B{r}", f'=IF({hay},Clientes!$B${r},"")', "formula")
        pon(anu, f"C{r}", f'=IF({hay},Clientes!$C${r},"")', "formula_texto")
        pon(anu, f"D{r}", f'=IF({hay},Clientes!$G${r},"")', "formula")
        pon(anu, f"E{r}", f'=IF({hay},Clientes!$E${r},"")', "formula_c")
        pon(anu, f"F{r}", f'=IF({hay},IF(Clientes!$Z${r}="","Definir",Clientes!$Z${r}),"")', "formula_c")
        pon(anu, f"G{r}", f'=IF(F{r}="Sí",IF(E{r}="Moral",VenceAnualPM,VenceAnualPF),"")', "formula_c", FMT_FECHA)
        pon(anu, f"H{r}", None, "entrada", FMT_FECHA)
        pon(anu, f"I{r}", f'=IF(F{r}<>"Sí",IF(F{r}="","",IF(F{r}="Definir","Definir","No aplica")),IF(ISNUMBER(H{r}),'
                          f'IF(H{r}>G{r},"Tarde","Presentada"),IF(G{r}<Corte,"Vencida",IF(G{r}-Corte<=AvisoDecl,"Por vencer","Pendiente"))))',
            "formula_c")
        pon(anu, f"J{r}", f'=IF(AND(F{r}="Sí",NOT(ISNUMBER(H{r}))),G{r}-Corte,"")', "formula_c", "0")
        for col in "BCD":
            anu[f"{col}{r}"].font = fuente(size=9)
    fin_a = C0 + NC - 1
    validar_fecha(anu, f"H{C0}:H{fin_a}")
    semaforo(anu, f"I{C0}:I{fin_a}", [(f'I{C0}="Vencida"', "mal"), (f'OR(I{C0}="Por vencer",I{C0}="Tarde",I{C0}="Definir")', "aviso"),
                                      (f'I{C0}="Presentada"', "bien"), (f'I{C0}="No aplica"', "neutro")])
    preparar(anu, TITULO, area=f"A1:K{C0 + 29}", filas_titulo="6:6", congelar=f"D{C0}")
    proteger(anu)
    return wb


def _efectiva(ej, j):
    reg = REG_POR_INDICE[ej[3]]
    persona = "M" if len(ej[2]) == 11 else "F"
    clave = reg[:3] + "-" + persona
    ajuste = ej[5][j]
    if ajuste:
        return ajuste
    g = next((x for x in GUIA if x[0] == clave), None)
    return g[3 + j] if g else ""


def _vence_ejemplo(k):
    """Vencimiento del mes k (0 = enero) del ejercicio de ejemplo, sólo para inventar fechas de presentación."""
    dias, _ = tabla()
    inh = {d["fecha"] for d in dias if d["cuenta_en_declaraciones"]}
    a, m = (EJERCICIO, k + 2) if k < 11 else (EJERCICIO + 1, 1)
    f = dt.date(a, m, 17)
    while f.weekday() >= 5 or f in inh:
        f += dt.timedelta(days=1)
    return f


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO, activa="Léame"))
