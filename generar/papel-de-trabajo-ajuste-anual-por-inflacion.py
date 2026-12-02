"""Genera plantillas/papel-de-trabajo-ajuste-anual-por-inflacion.xlsx: ajuste anual por inflación (LISR 44 a 46).

    python3 generar/papel-de-trabajo-ajuste-anual-por-inflacion.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

import inpc as I  # noqa: E402
from comun import (AZUL, FECHA_LECTURA, FMT_PESOS, MESES_CORTOS, PAPEL, alto, anchos, fuente, guardar, hoja_leame,  # noqa: E402
                   libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo, unir, validar_lista,
                   validar_numero)
from openpyxl.styles import Border, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

ARCHIVO = "papel-de-trabajo-ajuste-anual-por-inflacion.xlsx"
TITULO = "Papel de trabajo del ajuste anual por inflación"
EJERCICIO = 2026
COLS = [get_column_letter(4 + i) for i in range(12)]  # D a O
N_CON = 10
FECHA_LEY = "2026-12-31"
R_CRED = 14  # primera fila de créditos en «Captura»
R_DEU = R_CRED + N_CON + 3


def ley(art):
    return f"https://cumplida.com/biblioteca/ley/lisr/{art}?fecha={FECHA_LEY}"


# Ejemplo inventado: saldos al último día de cada mes, sin los intereses devengados en el mes.
CREDITOS = [
    ("Bancos (depósitos en cuentas de cheques)", "LISR 45, 1er. párr.",
     [420000, 385000, 512000, 468000, 530500, 610000, 575000, 498000, 520000, 605000, 640000, 710000]),
    ("Clientes (desde que se acumula el ingreso hasta que se cobra)", "LISR 45, penúltimo párr.",
     [1250000, 1310000, 1185000, 1402000, 1366000, 1290000, 1455000, 1510000, 1388000, 1420000, 1475000, 1530000]),
    ("Inversiones en instrumentos de deuda", "LISR 45, 1er. párr.",
     [800000, 800000, 800000, 850000, 850000, 850000, 900000, 900000, 900000, 950000, 950000, 950000]),
    ("Préstamos a empresas no relacionadas", "LISR 45, 1er. párr.",
     [150000, 150000, 140000, 130000, 120000, 110000, 100000, 90000, 80000, 70000, 60000, 50000]),
]
DEUDAS = [
    ("Proveedores", "LISR 46, 4o. párr., fr. I",
     [980000, 1012000, 955000, 1088000, 1043000, 1001000, 1120000, 1150000, 1076000, 1098000, 1134000, 1180000]),
    ("Préstamo bancario", "LISR 46, 4o. párr., fr. II",
     [1500000, 1460000, 1420000, 1380000, 1340000, 1300000, 1260000, 1220000, 1180000, 1140000, 1100000, 1060000]),
    ("Contribuciones causadas por pagar", "LISR 46, 1er. párr.",
     [185000, 172000, 196000, 181000, 188000, 179000, 201000, 207000, 193000, 199000, 205000, 214000]),
    ("Acreedores diversos", "LISR 46, 1er. párr.",
     [95000, 88000, 102000, 97000, 91000, 99000, 104000, 96000, 93000, 101000, 98000, 105000]),
]


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "El ajuste anual por inflación de una persona moral: saldo promedio anual de créditos y de deudas, factor de "
        "ajuste anual con el INPC y ajuste acumulable o deducible, que pasa al papel de trabajo de la anual.",
        "Suma los saldos al último día de cada mes de sus créditos y de sus deudas (sin los intereses devengados en el "
        "mes), los divide entre los meses del ejercicio para obtener cada saldo promedio anual y multiplica la diferencia "
        "por el factor de ajuste anual: el INPC del último mes del ejercicio entre el del último mes del ejercicio "
        "anterior, menos la unidad (LISR 44). Si las deudas son mayores, el resultado es ajuste acumulable; si lo son los "
        "créditos, deducible. Las listas de qué es y qué no es crédito o deuda están en los artículos 45 y 46, y la "
        "plantilla las resume junto a la captura.",
        [
            "En «Captura», escriba el ejercicio, el primer mes si el ejercicio empezó después de enero, y los saldos al "
            "último día de cada mes de cada crédito y de cada deuda.",
            "Si falta el INPC del último mes del ejercicio (el de diciembre de 2026 se publica en enero de 2027), "
            "escríbalo en «Captura», INPC que no trae la hoja «INPC».",
            "En «Resultado» está el papel de trabajo listo para imprimir y firmar, con el ajuste que pasa a la anual.",
        ],
        [
            ("LISR 44, vigente al 31 de diciembre de 2026: saldo promedio anual, ajuste acumulable o deducible, factor de "
             "ajuste anual y ejercicios menores de doce meses.", ley(44)),
            ("LISR 45: qué se considera crédito y qué no (personas físicas sin actividad empresarial, socios, "
             "funcionarios y empleados, pagos provisionales, acciones, efectivo en caja, saldos a favor).", ley(45)),
            ("LISR 46: qué se considera deuda y qué no (partidas no deducibles, deudas que excedan el límite de "
             "capitalización, intereses no deducibles) y cuándo se contrae.", ley(46)),
            ("LISR 16, primer párrafo: el ajuste anual por inflación acumulable es ingreso; LISR 25, fr. VIII: el "
             "deducible es deducción.", ley(16)),
            ("CFF 17-A, último párrafo: los factores se calculan hasta el diezmilésimo.",
             f"https://cumplida.com/biblioteca/ley/cff/17-A?fecha={FECHA_LEY}"),
        ],
        [
            "Usted decide qué saldos son créditos o deudas conforme a los artículos 45 y 46: la plantilla suma lo que "
            "usted captura. Los créditos y deudas en moneda extranjera se valúan a la paridad del primer día del mes "
            "(LISR 44, último párrafo): capture el saldo ya valuado.",
            "El factor de ajuste anual es el INPC del último mes del ejercicio entre el del último mes del ejercicio "
            "anterior, menos la unidad (LISR 44, fr. III); se trunca o redondea al diezmilésimo según lo elija (CFF 17-A, "
            "último párrafo).",
            "No calcula la cancelación del ajuste por créditos o deudas cancelados (LISR 45 y 46, en los términos del "
            "Reglamento), ni el ajuste de los integrantes del sistema financiero.",
        ],
        [
            ("Captura", "Datos generales y los saldos mensuales de créditos y deudas."),
            ("Resultado", "Saldos promedio, factor de ajuste anual y ajuste acumulable o deducible, con firmas."),
            ("INPC", "Los INPC publicados en el DOF y los que agregue usted."),
        ],
        "Cumplida concilia todos los días los CFDI y las declaraciones de cada cliente y le avisa cuando una cifra de la "
        "anual no cuadra con lo que el SAT ya tiene. Conózcala en cumplida.com/herramientas.",
        datos_fuente=f"Los INPC vienen de la biblioteca abierta recargos-y-actualizacion de Cumplida (publicados en el DOF). "
                     f"Los artículos se leyeron el {FECHA_LECTURA} en la Biblioteca fiscal de Cumplida, en su texto "
                     "vigente al 31 de diciembre de 2026.",
    )
    cap = wb.create_sheet("Captura")
    res = wb.create_sheet("Resultado")

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 40, "C": 16, **{c: 11 for c in COLS}, "P": 2})
    unir(cap, "B2:O2", TITULO + " · captura", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:O3", "Celdas color crema: lo que llena usted. Saldos al último día de cada mes, sin los intereses que se "
                       "devengan en el mes (LISR 44, fr. I). Los datos de ejemplo son inventados.", "subtitulo")
    alto(cap, 3, 30)
    gen = [(5, "Contribuyente", "Comercializadora Ejemplo, S.A. de C.V.", None), (6, "RFC", "ZZZ991231AB2", None),
           (7, "Ejercicio", EJERCICIO, "0"), (8, "Primer mes del ejercicio (1 si empezó en enero)", 1, "0")]
    for r, et, v, fmt in gen:
        pon(cap, f"B{r}", et, "etiqueta")
        unir(cap, f"C{r}:D{r}", v, "entrada", fmt)
    validar_numero(cap, "C7", 2018, 2100, entero=True, titulo="Ejercicio", mensaje="Año del ejercicio (AAAA).")
    validar_numero(cap, "C8", 1, 12, entero=True, titulo="Primer mes", mensaje="Mes en que empezó el ejercicio, de 1 a 12.")
    pon(cap, "B9", "Factores hasta el diezmilésimo", "etiqueta")
    unir(cap, "C9:D9", I.REDONDEO[0], "entrada")
    validar_lista(cap, "C9", I.REDONDEO, titulo="Factor", mensaje="CFF 17-A, último párrafo: truncar o redondear al cuarto decimal.")
    for nom, ref in (("Contribuyente", "$C$5"), ("RFCContribuyente", "$C$6"), ("Ejercicio", "$C$7"), ("PrimerMes", "$C$8"),
                     ("Diezmilesimo", "$C$9")):
        nombre(wb, nom, f"Captura!{ref}")
    unir(cap, "F5:O9", "No son créditos (LISR 45): los de personas físicas que no vengan de su actividad empresarial a la "
                       "vista o a menos de un mes; los de socios o accionistas personas físicas o residentes en el "
                       "extranjero; los de funcionarios y empleados; los pagos provisionales y estímulos; las acciones; el "
                       "efectivo en caja; los ingresos que se acumulan al cobrarse. No son deudas (LISR 46): las que vienen "
                       "de partidas no deducibles (LISR 28, fr. I, VIII y IX) ni las que excedan el límite de la fr. XXVII "
                       "o generen intereses no deducibles de la fr. XXXII.", "nota")
    for bloque, r0, datos, letra in (("A. Créditos (LISR 45)", R_CRED, CREDITOS, "C"), ("B. Deudas (LISR 46)", R_DEU, DEUDAS, "D")):
        pon(cap, f"B{r0 - 2}", bloque, "seccion")
        pon(cap, f"B{r0 - 1}", "Concepto", "encabezado_izq")
        pon(cap, f"C{r0 - 1}", "Fundamento", "encabezado")
        for i, c in enumerate(COLS):
            pon(cap, f"{c}{r0 - 1}", MESES_CORTOS[i], "encabezado")
        for k in range(N_CON):
            r = r0 + k
            d = datos[k] if k < len(datos) else (None, None, [None] * 12)
            pon(cap, f"B{r}", d[0], "entrada_texto")
            pon(cap, f"C{r}", d[1], "entrada_texto")
            cap[f"C{r}"].font = fuente(size=8, color="1A2B4A")
            for i, c in enumerate(COLS):
                pon(cap, f"{c}{r}", d[2][i], "entrada", FMT_PESOS)
            alto(cap, r, 20)
        validar_numero(cap, f"D{r0}:O{r0 + N_CON - 1}", 0, None, titulo="Saldo", mensaje="Saldo al último día del mes, en pesos.")
        rt = r0 + N_CON
        pon(cap, f"B{rt}", "Total del mes", "total_etiqueta")
        pon(cap, f"C{rt}", "", "total")
        for c in COLS:
            pon(cap, f"{c}{rt}", f"=SUM({c}{r0}:{c}{rt - 1})", "total", '#,##0;-#,##0;"–"')
    sig, captura_inpc = I.bloque_captura(cap, R_DEU + N_CON + 3, "B")
    pie_visible(cap, sig + 1, "B", "O")
    preparar(cap, TITULO, area=f"A1:P{sig + 1}", horizontal=True, congelar="D5")
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Resultado
    anchos(res, {"A": 2, "B": 26, "C": 17, "D": 17, "E": 3, "F": 40, "G": 2})
    unir(res, "B2:F2", "Ajuste anual por inflación", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:F3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    alto(res, 3, 20)
    for col, t in zip("BCD", ["Mes", "Saldo de créditos", "Saldo de deudas"]):
        pon(res, f"{col}5", t, "encabezado")
    unir(res, "F5:F5", "Fundamento y notas", "encabezado_izq")
    tc, td = R_CRED + N_CON, R_DEU + N_CON
    for i, c in enumerate(COLS):
        r = 6 + i
        dentro = f"{i + 1}>=PrimerMes"
        pon(res, f"B{r}", MESES_CORTOS[i], "formula_c")
        pon(res, f"C{r}", f"=IF({dentro},Captura!{c}{tc},0)", "formula", FMT_PESOS)
        pon(res, f"D{r}", f"=IF({dentro},Captura!{c}{td},0)", "formula", FMT_PESOS)
    unir(res, "F6:F17", "Saldo al último día de cada mes del ejercicio, sin los intereses que se devengan en el mes "
                        "(LISR 44, fr. I, segundo párrafo). Los meses anteriores al primer mes del ejercicio no cuentan.", "nota")
    filas = [
        (18, "Suma de los saldos", "=SUM(C6:C17)", "=SUM(D6:D17)", "LISR 44, fr. I", FMT_PESOS, "formula_b"),
        (19, "Meses del ejercicio", "=13-PrimerMes", "=13-PrimerMes", "LISR 44, fr. I", "0", "formula"),
        (20, "Saldo promedio anual", "=ROUND(C18/C19,2)", "=ROUND(D18/D19,2)", "LISR 44, fr. I", FMT_PESOS, "total"),
    ]
    for r, et, fc, fd, fu, fmt, est in filas:
        pon(res, f"B{r}", et, "total_etiqueta" if est == "total" else "formula_texto")
        pon(res, f"C{r}", fc, est, fmt)
        pon(res, f"D{r}", fd, est, fmt)
        pon(res, f"F{r}", fu, "formula_texto")
        res[f"F{r}"].font = fuente(size=8, color="67645C")
        alto(res, r, 22)
    # factor
    m_fin, m_ini = "(Ejercicio*12+11)", "(Ejercicio*12+PrimerMes-2)"
    pon(res, "B22", "Factor de ajuste anual", "seccion")
    datos_f = [
        (23, '="INPC de "&' + I.mes_texto(m_fin) + '&" (último mes del ejercicio)"', f"={I.valor(m_fin)}", "0.000;-0.000;\"falta\""),
        (24, '="INPC de "&' + I.mes_texto(m_ini) + '&IF(PrimerMes=1," (último mes del ejercicio anterior)"," (mes anterior al primero del ejercicio)")',
         f"={I.valor(m_ini)}", "0.000;-0.000;\"falta\""),
        (25, "Factor de ajuste anual: cociente menos la unidad", f'=IF(OR(D23=0,D24=0),"",{I.ajustar("D23/D24-1")})', "0.0000"),
    ]
    for r, et, fx, fmt in datos_f:
        unir(res, f"B{r}:C{r}", et, "formula_texto")
        pon(res, f"D{r}", fx, "formula_b" if r == 25 else "formula", fmt)
        alto(res, r, 22)
    pon(res, "F23", "LISR 44, fr. III, primer párrafo", "formula_texto")
    pon(res, "F24", "=IF(PrimerMes=1,\"LISR 44, fr. III, primer párrafo\",\"LISR 44, fr. III, segundo párrafo\")", "formula_texto")
    pon(res, "F25", '=Diezmilesimo&" (CFF 17-A, último párrafo)"', "formula_texto")
    for r in (23, 24, 25):
        res[f"F{r}"].font = fuente(size=8, color="67645C")
    # resultado
    pon(res, "B27", "Ajuste anual por inflación", "seccion")
    datos_r = [
        (28, "Diferencia entre los saldos promedio", "=ABS(D20-C20)", "LISR 44, fr. II", FMT_PESOS, "formula"),
        (29, "Ajuste anual por inflación acumulable (deudas mayores que créditos)",
         '=IF(AND(ISNUMBER(D25),D20>C20),ROUND((D20-C20)*D25,2),0)', "LISR 44, fr. II, 1er. párr.; LISR 16", FMT_PESOS, "total"),
        (30, "Ajuste anual por inflación deducible (créditos mayores que deudas)",
         '=IF(AND(ISNUMBER(D25),C20>D20),ROUND((C20-D20)*D25,2),0)', "LISR 44, fr. II, 2o. párr.; LISR 25, fr. VIII", FMT_PESOS, "total"),
    ]
    for r, et, fx, fu, fmt, est in datos_r:
        unir(res, f"B{r}:C{r}", et, "total_etiqueta" if est == "total" else "formula_texto")
        pon(res, f"D{r}", fx, est, fmt)
        pon(res, f"F{r}", fu, "formula_texto")
        res[f"F{r}"].font = fuente(size=8, color="67645C")
        alto(res, r, 30)
    unir(res, "B32:F32", '=IF(D25="",' + lit("Falta el INPC del último mes del ejercicio o el del mes de comparación: "
                                              "escríbalo en «Captura», INPC que no trae la hoja «INPC». El de diciembre de "
                                              "2026 lo publica el INEGI en el DOF en enero de 2027. Mientras falte, el "
                                              "ajuste no se calcula.") + ',IF(D25<0,' + lit(
        "El factor de ajuste anual resultó negativo (el INPC bajó en el ejercicio): revise el tratamiento con su criterio.")
        + ',""))', "aviso")
    alto(res, 32, 44)
    unir(res, "B33:F33", "El ajuste acumulable pasa a los ingresos acumulables del papel de trabajo de la anual y el "
                         "deducible a las deducciones autorizadas. No forma parte de los ingresos nominales del coeficiente "
                         "de utilidad (LISR 14).", "nota")
    alto(res, 33, 30)
    semaforo(res, "D29:D30", [("D29>0", "aviso")])
    rf = 36
    linea = Border(bottom=Side(style="thin", color=AZUL))
    for col, t in (("B", "Elaboró"), ("F", "Revisó")):
        pon(res, f"{col}{rf + 1}", f"{t}: nombre, firma y fecha", "nota_1")
    for col in ("B", "C", "D", "F"):
        res[f"{col}{rf}"].border = linea
    alto(res, rf, 34)
    unir(res, f"B{rf + 3}:F{rf + 3}", "Membrete del despacho: _______________________________________________", "nota_1")
    pie_visible(res, rf + 5, "B", "F")
    preparar(res, TITULO, area=f"A1:G{rf + 5}", ajustar_alto=True)
    proteger(res)
    res.sheet_properties.tabColor = AZUL
    for c in ("C20", "D20"):
        res[c].fill = relleno(PAPEL)

    I.hoja_inpc(wb, TITULO, captura_inpc)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
