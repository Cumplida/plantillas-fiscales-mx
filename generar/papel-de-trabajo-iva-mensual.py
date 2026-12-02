"""Genera plantillas/papel-de-trabajo-iva-mensual.xlsx: IVA mensual en flujo de efectivo, los doce meses del ejercicio.

    python3 generar/papel-de-trabajo-iva-mensual.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_PESOS, FMT_PESOS_ENTEROS, MESES, MESES_CORTOS, PAPEL, alto, alto_para, anchos, fuente, guardar, hoja_leame,
                   libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo, unir, validar_lista,
                   validar_numero)
from openpyxl.utils import get_column_letter

ARCHIVO = "papel-de-trabajo-iva-mensual.xlsx"
TITULO = "Papel de trabajo del IVA mensual"
COLS = [get_column_letter(4 + i) for i in range(12)]  # D a O
TOT = "P"
FMT_PROP = "0.0000"

# Filas de captura: clave -> (fila, concepto, fundamento)
CAPTURA = {
    "g16": (12, "Valor de los actos a la tasa del 16 % efectivamente cobrados", "LIVA 1 y 1-B"),
    "iva16": (13, "IVA trasladado cobrado según sus CFDI (opcional: si lo deja vacío, se calcula el 16 %)", "LIVA 1"),
    "g0": (14, "Valor de los actos a la tasa del 0 % efectivamente cobrados", "LIVA 2-A y 1-B"),
    "ex": (15, "Valor de los actos exentos efectivamente cobrados", "LIVA 5, fr. V"),
    "acr_g": (17, "IVA pagado de gastos e inversiones usados sólo en actos gravados (16 % o 0 %)", "LIVA 5, fr. III y V, a) y d)"),
    "acr_e": (18, "IVA pagado de gastos e inversiones usados sólo en actos exentos", "LIVA 5, fr. V, b) y d)"),
    "acr_i": (19, "IVA pagado de gastos e inversiones de uso indistinto", "LIVA 5, fr. V, c) y d) num. 3"),
    "ret_ent": (20, "IVA que usted retuvo y enteró en la declaración anterior (se acredita en ésta)", "LIVA 5, fr. IV"),
    "ret_cli": (22, "IVA que le retuvieron sus clientes en el mes", "LIVA 1 y 5-D"),
    "ret_ter": (23, "IVA que usted retuvo a terceros en el mes (por enterar)", "LIVA 1-A"),
    "devol": (25, "Saldo a favor cuya devolución solicita en el mes", "LIVA 6"),
}
SUBTITULOS = {11: "A. Actos o actividades efectivamente cobrados en el mes (valor sin IVA)",
              16: "B. IVA que le trasladaron y que efectivamente pagó en el mes",
              21: "C. Retenciones de IVA", 24: "D. Devolución"}

# Ejemplo inventado: una sociedad que cobra servicios al 16 %, exporta algo al 0 % y renta una casa habitación (exenta).
EJEMPLO = {
    "g16": [185000, 172500, 210300, 160000, 198700, 205000, 176800, 189900, 201000, 215600, 0, 0],
    "iva16": [None] * 12,
    "g0": [0, 15000, 0, 0, 22000, 0, 0, 18000, 0, 0, 0, 0],
    "ex": [12000, 12000, 12000, 12000, 12000, 12000, 12000, 12000, 12000, 12000, 0, 0],
    "acr_g": [14200, 12650, 41800, 11900, 13700, 15100, 12400, 13900, 14600, 16200, 0, 0],
    "acr_e": [480, 480, 480, 480, 480, 480, 480, 480, 480, 480, 0, 0],
    "acr_i": [6400, 5900, 7100, 5600, 6200, 6800, 5900, 6300, 6600, 7000, 0, 0],
    "ret_ent": [0, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 0, 0],
    "ret_cli": [4200, 3800, 5100, 3900, 4600, 4900, 4100, 4400, 4700, 5200, 0, 0],
    "ret_ter": [1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 1066.67, 0, 0],
    "devol": [0] * 12,
}
SALDO_INICIAL = 3500


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "El IVA de los doce meses en flujo de efectivo: trasladado cobrado, acreditable pagado, proporción por actos "
        "exentos, retenciones y saldo a favor que pasa de un mes a otro, con el fundamento en cada renglón.",
        "Determina el IVA de cada mes como lo pide el artículo 5-D de la LIVA: el impuesto de los actos efectivamente "
        "cobrados en el mes, menos el IVA acreditable efectivamente pagado, menos el IVA que le retuvieron. Cuando hay "
        "actos exentos, acredita el IVA de uso indistinto en la proporción del mes (LIVA 5, fracción V, inciso c). "
        "Aplica el saldo a favor de meses anteriores contra el impuesto a cargo y lleva el remanente al mes siguiente "
        "(LIVA 6), y suma lo que usted retuvo a terceros para el total a pagar. Imprima el papel de cualquier mes desde "
        "la hoja «Papel del mes».",
        [
            "En «Captura», escriba los datos generales y, por mes, lo cobrado (valor sin IVA) por tasa, el IVA que pagó "
            "según su destino, las retenciones y, si la pide, la devolución.",
            "En «Resultado» vea los doce meses: proporción, IVA acreditable, IVA a cargo, saldo a favor aplicado y "
            "remanente, y el total a pagar ajustado a pesos.",
            "En «Papel del mes» elija el mes para imprimirlo con su fundamento y las firmas de quien elaboró y revisó.",
        ],
        [
            ("LIVA 1, vigente desde el 1 de enero de 2020: tasa del 16 %, traslado, pago de la diferencia y disminución "
             "del IVA retenido.", "https://cumplida.com/biblioteca/ley/liva/1?fecha=2026-12-01"),
            ("LIVA 1-B, vigente desde el 1 de enero de 2003: cuándo se consideran efectivamente cobradas las "
             "contraprestaciones.", "https://cumplida.com/biblioteca/ley/liva/1-B?fecha=2026-12-01"),
            ("LIVA 5, vigente desde el 1 de enero de 2022: requisitos del acreditamiento (efectivamente pagado, IVA "
             "retenido y enterado) y proporción cuando hay actos por los que no se paga el impuesto.",
             "https://cumplida.com/biblioteca/ley/liva/5?fecha=2026-12-01"),
            ("LIVA 5-C: conceptos que no se incluyen en los valores para calcular la proporción.",
             "https://cumplida.com/biblioteca/ley/liva/5-C?fecha=2026-12-01"),
            ("LIVA 5-D, vigente desde el 1 de enero de 2022: cálculo mensual y pago a más tardar el día 17 del mes "
             "siguiente.", "https://cumplida.com/biblioteca/ley/liva/5-D?fecha=2026-12-01"),
            ("LIVA 6, vigente desde el 1 de enero de 2020: el saldo a favor se acredita en los meses siguientes hasta "
             "agotarlo o se pide en devolución, por el total.", "https://cumplida.com/biblioteca/ley/liva/6?fecha=2026-12-01"),
            ("LIVA 1-A (retención) y 2-A (tasa del 0 %); CFF 17-A, último párrafo (proporciones hasta el diezmilésimo) "
             "y CFF 20 (ajuste a pesos para pagar).", "https://cumplida.com/biblioteca/ley/liva/1-A?fecha=2026-12-01"),
        ],
        [
            "Usted decide qué es efectivamente cobrado y pagado, qué IVA cumple los requisitos para acreditarse y el "
            "destino de cada gasto: la plantilla no lo revisa. Tampoco excluye los conceptos del artículo 5-C: capture "
            "los valores ya depurados.",
            "Sólo la tasa general del 16 % y la del 0 %. No calcula estímulos (región fronteriza), importaciones, IVA "
            "de periodos preoperativos ni el ajuste de inversiones por cambio de destino.",
            "La proporción es la del mes (LIVA 5, fracción V, inciso c), truncada al diezmilésimo; si en el mes no hay "
            "actos exentos, es 1. No actualiza el saldo a favor ni calcula la compensación contra otros impuestos.",
            "Los descuentos, devoluciones y bonificaciones recibidos u otorgados se capturan ya netos en sus renglones.",
        ],
        [
            ("Captura", "Los datos generales y los importes de cada mes."),
            ("Resultado", "El cálculo de los doce meses y el total del ejercicio."),
            ("Papel del mes", "Un mes, en vertical y con su fundamento, listo para imprimir y firmar."),
            ("Datos", "La tasa del impuesto y las disposiciones leídas, con su vigencia y su liga."),
        ],
        "Cumplida arma este papel de trabajo sola con los CFDI que descarga del SAT cada día, lo concilia contra la "
        "declaración presentada y le dice qué IVA no cuadra. Conózcala en cumplida.com/herramientas.",
    )
    cap = wb.create_sheet("Captura")
    res = wb.create_sheet("Resultado")
    pap = wb.create_sheet("Papel del mes")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    anchos(dat, {"A": 2, "B": 22, "C": 58, "D": 16, "E": 50})
    unir(dat, "B2:E2", "Datos y fundamento", "titulo")
    alto(dat, 2, 30)
    pon(dat, "B4", "Tasa general del IVA", "etiqueta_b")
    pon(dat, "C4", 0.16, "dato", "0%")
    unir(dat, "D4:E4", "LIVA 1, segundo párrafo: «la tasa del 16%». Vigente desde el 1 de enero de 2020.", "nota")
    nombre(wb, "TasaGeneral", "Datos!$C$4")
    for col, t in zip("BCDE", ["Disposición", "Qué dice (resumen)", "Vigente desde", "Texto leído el 1 de diciembre de 2026"]):
        pon(dat, f"{col}6", t, "encabezado" if col != "C" else "encabezado_izq")
    fund = [
        ("LIVA 1", "Tasa del 16 %; el IVA no forma parte del valor; se paga la diferencia entre el impuesto a cargo y el "
                   "acreditable, y se disminuye el IVA retenido.", "2020-01-01", "liva/1"),
        ("LIVA 1-A", "Supuestos en que se retiene el IVA que se traslada.", "2021-09-01", "liva/1-A"),
        ("LIVA 1-B", "Las contraprestaciones se consideran efectivamente cobradas al recibirse en efectivo, bienes o "
                     "servicios, o al quedar satisfecho el interés del acreedor; reglas para cheques y otros títulos.",
         "2003-01-01", "liva/1-B"),
        ("LIVA 2-A", "Actos a los que se aplica la tasa del 0 %.", "2022-01-01", "liva/2-A"),
        ("LIVA 5", "Requisitos del acreditamiento: estrictamente indispensable, trasladado y en CFDI, efectivamente "
                   "pagado en el mes, retención enterada; proporción cuando hay actos por los que no se paga el impuesto.",
         "2022-01-01", "liva/5"),
        ("LIVA 5-C", "Conceptos que no se incluyen en los valores para calcular la proporción.", "2014-01-01", "liva/5-C"),
        ("LIVA 5-D", "El impuesto se calcula por mes y se paga a más tardar el día 17 del mes siguiente; el pago es la "
                     "diferencia entre el impuesto de las actividades del mes y el acreditable, menos lo retenido.",
         "2022-01-01", "liva/5-D"),
        ("LIVA 6", "El saldo a favor se acredita contra el impuesto a cargo de los meses siguientes hasta agotarlo, o se "
                   "pide en devolución por el total; lo que se pide en devolución ya no se acredita.", "2020-01-01", "liva/6"),
        ("CFF 17-A", "Las operaciones para determinar factores o proporciones se calculan hasta el diezmilésimo (último "
                     "párrafo).", "1983-01-01", "cff/17-A"),
        ("CFF 20", "Para pagar, de 1 a 50 centavos se ajusta a la unidad anterior y de 51 a 99 a la siguiente.",
         "2024-01-01", "cff/20"),
    ]
    for i, (d, q, v, url) in enumerate(fund):
        r = 7 + i
        pon(dat, f"B{r}", d, "dato")
        pon(dat, f"C{r}", q, "dato_texto")
        pon(dat, f"D{r}", v, "dato")
        c = pon(dat, f"E{r}", f"cumplida.com/biblioteca/ley/{url}", "dato_texto")
        c.hyperlink = f"https://cumplida.com/biblioteca/ley/{url}?fecha=2026-12-01"
        alto_para(dat, r, q, 60, tam=9, minimo=18)
    pon(dat, "B20", "Meses", "encabezado_izq")
    for i, m in enumerate(MESES):
        pon(dat, f"B{21 + i}", m.capitalize(), "dato")
    nombre(wb, "NombresMes", "Datos!$B$21:$B$32")
    preparar(dat, TITULO, area=f"A1:E{7 + len(fund)}")
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 50, "C": 16, **{c: 11.5 for c in COLS}, TOT: 2})
    unir(cap, "B2:O2", TITULO + " · captura", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:O3", "Celdas color crema: lo que llena usted. Importes en pesos con centavos; deje en blanco lo que no "
                       "aplique.", "subtitulo")
    generales = [(5, "Contribuyente", "Comercializadora Ejemplo, S.A. de C.V.", "D5:I5"),
                 (6, "RFC", "ZZZ991231AB2", "D6:F6"), (7, "Ejercicio", 2026, "D7:D7"),
                 (8, "Saldo a favor de IVA pendiente de acreditar al iniciar el ejercicio (sin devolución pedida)",
                  SALDO_INICIAL, "D8:E8")]
    for r, et, v, rg in generales:
        unir(cap, f"B{r}:C{r}", et, "etiqueta")
        if ":" in rg and rg.split(":")[0] != rg.split(":")[1]:
            unir(cap, rg, v, "entrada", FMT_PESOS if r == 8 else ("0" if r == 7 else None))
            for cc in range(ord(rg[0]) + 1, ord(rg.split(":")[1][0]) + 1):
                cap[f"{chr(cc)}{r}"].fill = relleno("FFF7E0")
        else:
            pon(cap, rg.split(":")[0], v, "entrada", "0")
    alto(cap, 8, 26)
    validar_numero(cap, "D7", 2000, 2100, entero=True, titulo="Ejercicio", mensaje="Año del ejercicio (AAAA).")
    validar_numero(cap, "D8", 0, None, titulo="Saldo a favor", mensaje="Saldo a favor de periodos anteriores, en pesos.")
    pon(cap, "B10", "Concepto", "encabezado_izq")
    pon(cap, "C10", "Fundamento", "encabezado")
    for i, c in enumerate(COLS):
        pon(cap, f"{c}10", MESES_CORTOS[i], "encabezado")
    alto(cap, 10, 22)
    for r, t in SUBTITULOS.items():
        unir(cap, f"B{r}:O{r}", t, "subencabezado")
    for k, (r, concepto, fundamento) in CAPTURA.items():
        pon(cap, f"B{r}", concepto, "formula_texto")
        pon(cap, f"C{r}", fundamento, "formula_texto")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        for i, c in enumerate(COLS):
            pon(cap, f"{c}{r}", EJEMPLO[k][i] if EJEMPLO[k][i] else None, "entrada", FMT_PESOS)
        alto(cap, r, 27)
    validar_numero(cap, " ".join(f"D{r}:O{r}" for r, _, _ in CAPTURA.values()), 0, None, titulo="Importe",
                   mensaje="Un importe en pesos, de 0 en adelante.")
    pie_visible(cap, 27, "B", "O")
    nombre(wb, "Contribuyente", "Captura!$D$5")
    nombre(wb, "RFCContribuyente", "Captura!$D$6")
    nombre(wb, "Ejercicio", "Captura!$D$7")
    nombre(wb, "SaldoInicial", "Captura!$D$8")
    preparar(cap, TITULO, area="A1:P27", horizontal=True, congelar="D11")
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Resultado
    anchos(res, {"A": 2, "B": 50, "C": 16, **{c: 11.5 for c in COLS}, TOT: 13, "Q": 2})
    unir(res, "B2:P2", TITULO + " · resultado", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:P3", '=Contribuyente&" · "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    pon(res, "B5", "Concepto", "encabezado_izq")
    pon(res, "C5", "Fundamento", "encabezado")
    for i, c in enumerate(COLS):
        pon(res, f"{c}5", MESES_CORTOS[i], "encabezado")
    pon(res, f"{TOT}5", "Ejercicio", "encabezado")
    alto(res, 5, 22)

    def k(clave, c):
        return f"Captura!{c}{CAPTURA[clave][0]}"

    filas = [
        # fila, concepto, fundamento, fórmula(c, anterior), formato, ¿se suma en el ejercicio?, estilo
        (6, "IVA trasladado efectivamente cobrado", "LIVA 1 y 1-B",
         lambda c, p: f'=IF({k("iva16", c)}="",ROUND({k("g16", c)}*TasaGeneral,2),{k("iva16", c)})', FMT_PESOS, True, "formula"),
        (7, "Proporción de acreditamiento del mes", "LIVA 5, fr. V, c); CFF 17-A",
         lambda c, p: f'=IF(N({k("ex", c)})=0,1,TRUNC((N({k("g16", c)})+N({k("g0", c)}))/(N({k("g16", c)})+N({k("g0", c)})+N({k("ex", c)})),4))',
         FMT_PROP, False, "formula"),
        (8, "IVA acreditable de uso sólo en actos gravados", "LIVA 5, fr. V, a)", lambda c, p: f'=N({k("acr_g", c)})', FMT_PESOS, True, "formula"),
        (9, "IVA acreditable de uso indistinto (por la proporción)", "LIVA 5, fr. V, c)",
         lambda c, p: f'=ROUND(N({k("acr_i", c)})*{c}7,2)', FMT_PESOS, True, "formula"),
        (10, "IVA retenido y enterado que se acredita", "LIVA 5, fr. IV", lambda c, p: f'=N({k("ret_ent", c)})', FMT_PESOS, True, "formula"),
        (11, "IVA acreditable del mes", "LIVA 5", lambda c, p: f"={c}8+{c}9+{c}10", FMT_PESOS, True, "formula_b"),
        (12, "IVA no acreditable (informativo)", "LIVA 5, fr. V, b) y c)",
         lambda c, p: f'=N({k("acr_e", c)})+N({k("acr_i", c)})-{c}9', FMT_PESOS, True, "formula"),
        (13, "IVA que le retuvieron sus clientes", "LIVA 1 y 5-D", lambda c, p: f'=N({k("ret_cli", c)})', FMT_PESOS, True, "formula"),
        (14, "Resultado del mes antes de saldos a favor (+ a cargo, − a favor)", "LIVA 5-D",
         lambda c, p: f"={c}6-{c}11-{c}13", FMT_PESOS, True, "formula_b"),
        (15, "Saldo a favor de meses anteriores disponible", "LIVA 6",
         lambda c, p: "=SaldoInicial" if p is None else f"={p}20", FMT_PESOS, False, "formula"),
        (16, "Saldo a favor que se acredita en el mes", "LIVA 6",
         lambda c, p: f"=IF({c}14>0,MIN({c}14,MAX({c}15,0)),0)", FMT_PESOS, True, "formula"),
        (17, "IVA a cargo del mes", "LIVA 5-D", lambda c, p: f"=MAX({c}14,0)-{c}16", FMT_PESOS, True, "formula_b"),
        (18, "Saldo a favor que se genera en el mes", "LIVA 6", lambda c, p: f"=MAX(-{c}14,0)", FMT_PESOS, True, "formula"),
        (19, "Devolución solicitada", "LIVA 6", lambda c, p: f'=N({k("devol", c)})', FMT_PESOS, True, "formula"),
        (20, "Saldo a favor por acreditar al cierre del mes", "LIVA 6",
         lambda c, p: f"={c}15-{c}16+{c}18-{c}19", FMT_PESOS, False, "formula_b"),
        (21, "IVA retenido a terceros por enterar", "LIVA 1-A", lambda c, p: f'=N({k("ret_ter", c)})', FMT_PESOS, True, "formula"),
        (22, "IVA a cargo a pagar, ajustado a pesos", "CFF 20",
         lambda c, p: f"=IF(MOD(ROUND({c}17*100,0),100)>=51,QUOTIENT(ROUND({c}17*100,0),100)+1,QUOTIENT(ROUND({c}17*100,0),100))",
         FMT_PESOS_ENTEROS, True, "formula"),
        (23, "Retenciones de IVA a enterar, ajustadas a pesos", "CFF 20",
         lambda c, p: f"=IF(MOD(ROUND({c}21*100,0),100)>=51,QUOTIENT(ROUND({c}21*100,0),100)+1,QUOTIENT(ROUND({c}21*100,0),100))",
         FMT_PESOS_ENTEROS, True, "formula"),
        (24, "Total a pagar en la declaración del mes", "LIVA 5-D", lambda c, p: f"={c}22+{c}23", FMT_PESOS_ENTEROS, True, "total"),
    ]
    for r, concepto, fundamento, fx, fmt, suma, estilo in filas:
        pon(res, f"B{r}", concepto, "total_etiqueta" if estilo == "total" else "formula_texto")
        pon(res, f"C{r}", fundamento, "formula_texto")
        res[f"C{r}"].font = fuente(size=8, color="67645C")
        prev = None
        for c in COLS:
            pon(res, f"{c}{r}", fx(c, prev), estilo, fmt)
            prev = c
        if suma:
            pon(res, f"{TOT}{r}", f"=SUM(D{r}:O{r})", "total" if estilo == "total" else "formula_b", fmt)
        else:
            pon(res, f"{TOT}{r}", "=O20" if r == 20 else "", "formula_b", fmt)
        alto(res, r, 27)
    for r in (11, 14, 17, 20, 24):
        for c in ["B", "C"] + COLS + [TOT]:
            if r != 24:
                res[f"{c}{r}"].fill = relleno(PAPEL)
    semaforo(res, "D20:O20", [("D20<0", "mal")])
    semaforo(res, "D14:O14", [("D14<0", "bien")])
    unir(res, "B26:P26", '=IF(COUNTIF(D20:O20,"<0")>0,' + lit(
        "Hay un mes en que la devolución solicitada es mayor que el saldo a favor disponible (renglón 20 en rojo): "
        "revise la captura. La devolución se pide por el total del saldo (LIVA 6).") + ',"")', "aviso")
    unir(res, "B27:P27", lit("Un resultado negativo en el renglón 14 es saldo a favor del mes: no se acredita en el mismo "
                             "mes, sino en los siguientes (LIVA 6), salvo que pida su devolución."), "nota")
    res["B27"].value = "=" + res["B27"].value
    pie_visible(res, 29, "B", "P")
    preparar(res, TITULO, area="A1:Q29", horizontal=True, congelar="D6")
    proteger(res)

    # ------------------------------------------------------------------------------------------------ Papel del mes
    anchos(pap, {"A": 2, "B": 6, "C": 54, "D": 16, "E": 26, "F": 2})
    unir(pap, "B2:E2", "Papel de trabajo del IVA del mes", "titulo")
    alto(pap, 2, 30)
    pon(pap, "C4", "Mes que se imprime", "etiqueta_b")
    pon(pap, "D4", MESES[0].capitalize(), "entrada")
    validar_lista(pap, "D4", formula="NombresMes", titulo="Mes", mensaje="Elija el mes que quiere imprimir.")
    pon(pap, "E4", "=MATCH(D4,NombresMes,0)", "nota_1", '"mes "0')
    nombre(wb, "MesPapel", "'Papel del mes'!$E$4")
    unir(pap, "B5:E5", '=Contribuyente&" · RFC "&RFCContribuyente&" · "&LOWER(\'Papel del mes\'!D4)&" de "&Ejercicio', "subtitulo")
    alto(pap, 5, 20)
    for col, t in zip("BCDE", ["", "Concepto", "Importe", "Fundamento"]):
        pon(pap, f"{col}7", t, "encabezado" if col != "C" else "encabezado_izq")

    def v(fila):
        return f"=INDEX(Resultado!$D${fila}:$O${fila},MesPapel)"

    def vc(clave):
        return f"=INDEX(Captura!$D${CAPTURA[clave][0]}:$O${CAPTURA[clave][0]},MesPapel)"

    lineas = [
        ("A", "IVA trasladado", None, None, None),
        ("", "Valor de los actos a la tasa del 16 % cobrados", vc("g16"), FMT_PESOS, "LIVA 1 y 1-B"),
        ("", "Valor de los actos a la tasa del 0 % cobrados", vc("g0"), FMT_PESOS, "LIVA 2-A y 1-B"),
        ("", "Valor de los actos exentos cobrados", vc("ex"), FMT_PESOS, "LIVA 5, fr. V"),
        ("", "IVA trasladado efectivamente cobrado", v(6), FMT_PESOS, "LIVA 1 y 1-B"),
        ("B", "IVA acreditable", None, None, None),
        ("", "Proporción del mes (actos gravados y al 0 % entre actos totales)", v(7), FMT_PROP, "LIVA 5, fr. V, c); CFF 17-A"),
        ("", "IVA de uso sólo en actos gravados", v(8), FMT_PESOS, "LIVA 5, fr. V, a)"),
        ("", "IVA de uso indistinto pagado", vc("acr_i"), FMT_PESOS, "LIVA 5, fr. V, c)"),
        ("", "IVA de uso indistinto acreditable (por la proporción)", v(9), FMT_PESOS, "LIVA 5, fr. V, c)"),
        ("", "IVA retenido y enterado que se acredita", v(10), FMT_PESOS, "LIVA 5, fr. IV"),
        ("", "IVA acreditable del mes", v(11), FMT_PESOS, "LIVA 5"),
        ("", "IVA no acreditable (informativo)", v(12), FMT_PESOS, "LIVA 5, fr. V, b) y c)"),
        ("C", "Determinación", None, None, None),
        ("", "IVA trasladado cobrado", v(6), FMT_PESOS, "LIVA 5-D"),
        ("", "Menos: IVA acreditable", v(11), FMT_PESOS, "LIVA 5-D"),
        ("", "Menos: IVA que le retuvieron sus clientes", v(13), FMT_PESOS, "LIVA 1 y 5-D"),
        ("", "Resultado del mes (+ a cargo, − a favor)", v(14), FMT_PESOS, "LIVA 5-D"),
        ("D", "Saldo a favor", None, None, None),
        ("", "Saldo a favor de meses anteriores disponible", v(15), FMT_PESOS, "LIVA 6"),
        ("", "Saldo a favor que se acredita en el mes", v(16), FMT_PESOS, "LIVA 6"),
        ("", "Saldo a favor que se genera en el mes", v(18), FMT_PESOS, "LIVA 6"),
        ("", "Devolución solicitada", v(19), FMT_PESOS, "LIVA 6"),
        ("", "Saldo a favor por acreditar al cierre", v(20), FMT_PESOS, "LIVA 6"),
        ("E", "A pagar", None, None, None),
        ("", "IVA a cargo del mes", v(17), FMT_PESOS, "LIVA 5-D"),
        ("", "IVA retenido a terceros por enterar", v(21), FMT_PESOS, "LIVA 1-A"),
        ("", "IVA a cargo, ajustado a pesos", v(22), "#,##0", "CFF 20"),
        ("", "Retenciones de IVA, ajustadas a pesos", v(23), "#,##0", "CFF 20"),
        ("", "Total a pagar", v(24), "#,##0", "LIVA 5-D: a más tardar el día 17 del mes siguiente"),
    ]
    r = 8
    for letra, concepto, fx, fmt, fundamento in lineas:
        if fx is None:
            pon(pap, f"B{r}", letra, "subencabezado_c")
            unir(pap, f"C{r}:E{r}", concepto, "subencabezado")
        else:
            total = concepto.startswith("Total")
            pon(pap, f"B{r}", "", "formula")
            pon(pap, f"C{r}", concepto, "total_etiqueta" if total else "formula_texto")
            pon(pap, f"D{r}", fx, "total" if total else "formula", fmt)
            pon(pap, f"E{r}", fundamento, "formula_texto")
            pap[f"E{r}"].font = fuente(size=8, color="67645C")
        alto(pap, r, 20)
        r += 1
    r += 2
    for i, t in enumerate(["Elaboró", "Revisó"]):
        col = "C" if i == 0 else "E"
        pon(pap, f"{col}{r}", "", "texto")
        pap[f"{col}{r}"].border = __import__("openpyxl").styles.Border(bottom=__import__("openpyxl").styles.Side(style="thin", color=AZUL))
        pon(pap, f"{col}{r + 1}", f"{t}: nombre, firma y fecha", "nota_1")
    alto(pap, r, 34)
    pie_visible(pap, r + 3, "B", "E")
    preparar(pap, TITULO, area=f"A1:F{r + 3}", ajustar_alto=True)
    proteger(pap)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
