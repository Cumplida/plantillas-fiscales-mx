"""Genera plantillas/papel-de-trabajo-anual-personas-morales.xlsx: declaración anual de una persona moral del régimen
general (Título II de la LISR), ejercicio 2026.

    python3 generar/papel-de-trabajo-anual-personas-morales.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

import inpc as I  # noqa: E402
from comun import (AZUL, FECHA_LECTURA, FMT_FECHA, FMT_PESOS, FMT_PESOS_ENTEROS, PAPEL, alto, alto_para, anchos,  # noqa: E402
                   enlazar, fuente, guardar, hoja_leame, libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno,
                   semaforo, unir, validar_fecha, validar_lista, validar_numero)
from openpyxl.styles import Border, Side  # noqa: E402

ARCHIVO = "papel-de-trabajo-anual-personas-morales.xlsx"
TITULO = "Papel de trabajo de la anual de personas morales"
EJERCICIO = 2026
FECHA_LEY = "2026-12-31"
REFORMA = "https://cumplida.com/reforma-fiscal-2027"
N_PER = 10
N_MOV = 8
TIPOS_CUFIN = ["Dividendo percibido de persona moral residente en México", "Dividendo pagado de la CUFIN",
               "Utilidad distribuida por reducción de capital, de la CUFIN"]
TIPOS_CUCA = ["Aportación de capital pagada", "Prima neta por suscripción de acciones", "Reducción de capital reembolsada"]
SI_NO = ["Sí", "No"]
LINEA = Border(bottom=Side(style="thin", color=AZUL))


def ley(ref):
    ley_, art = ref.split()
    return f"https://cumplida.com/biblioteca/ley/{ley_.lower()}/{art}?fecha={FECHA_LEY}"


# Captura: (nombre, etiqueta, fundamento, valor de ejemplo). Secciones con None.
CAPTURA = [
    (None, "A. Ingresos acumulables del ejercicio", None, None),
    ("IngVentas", "Ventas y servicios, netos de devoluciones, descuentos y bonificaciones", "LISR 16 y 17", 18450000),
    ("IngIntereses", "Intereses devengados a favor, sin ajuste alguno", "LISR 18, fr. IX", 85000),
    ("IngGanancia", "Ganancia por enajenación de activos fijos y terrenos", "LISR 18, fr. IV", 42000),
    ("IngOtros", "Otros ingresos acumulables", "LISR 16 y 18", 60000),
    ("IngAjuste", "Ajuste anual por inflación acumulable (del papel del ajuste anual)", "LISR 18, fr. X; 44", None),
    (None, "B. Deducciones autorizadas (capture sólo lo deducible: sin las partidas del artículo 28)", None, None),
    ("DedCosto", "Costo de lo vendido", "LISR 25, fr. II", 11200000),
    ("DedGastos", "Gastos netos de descuentos, bonificaciones o devoluciones", "LISR 25, fr. III", 4850000),
    ("DedInversiones", "Deducción de inversiones actualizada (del papel de la depreciación fiscal)", "LISR 25, fr. IV; 31", 912495.02),
    ("DedIncobrables", "Créditos incobrables y pérdidas por caso fortuito, fuerza mayor o enajenación", "LISR 25, fr. V", None),
    ("DedIMSS", "Cuotas patronales pagadas al IMSS", "LISR 25, fr. VI", 620000),
    ("DedIntereses", "Intereses devengados a cargo, sin ajuste alguno", "LISR 25, fr. VII", 165000),
    ("DedAjuste", "Ajuste anual por inflación deducible (del papel del ajuste anual)", "LISR 25, fr. VIII; 44", None),
    ("DedOtras", "Otras deducciones autorizadas", "LISR 25", None),
    (None, "C. Participación de los trabajadores en las utilidades y anticipos", None, None),
    ("PTUPagada", "PTU pagada en el ejercicio", "LISR 9, fr. I", 120000),
    ("Anticipos", "Anticipos y rendimientos distribuidos a sus miembros (sólo LISR 94, fr. II)", "LISR 14, fr. I", None),
    (None, "D. Partidas no deducibles (para la base de la PTU, la conciliación y la CUFIN)", None, None),
    ("Exentos", "Pagos que a la vez son ingresos exentos para el trabajador (total pagado)", "LISR 28, fr. XXX", 380000),
    ("NoDisminuyeron", "¿Las prestaciones exentas no disminuyeron respecto del ejercicio anterior?", "LISR 28, fr. XXX", "Sí"),
    ("NoDeducibles", "Otras partidas no deducibles, sin el ISR del ejercicio ni las de LISR 28, fr. VIII y IX", "LISR 77, fr. II", 95000),
    ("PctPTU", "Por ciento de la PTU que fijó la Comisión Nacional (escríbalo de su resolución)", "LFT 117 y 120", None),
    (None, "E. Pagos provisionales y retenciones del ejercicio", None, None),
    ("PagosProv", "Pagos provisionales del ejercicio efectivamente enterados", "LISR 14, 1er. párr.", 250000),
    ("Retenciones", "ISR que le retuvieron las instituciones del sistema financiero por intereses", "LISR 54; 14, fr. III", 1850),
]
# Conciliación: (nombre, etiqueta, fórmula fija o None si se captura, valor de ejemplo)
CONCILIACION = [
    ("ConUtilidad", "Utilidad (o pérdida, con signo menos) contable neta del ejercicio", None, 593400),
    (None, "Más: ingresos fiscales no contables", None, None),
    ("ConAjusteAcum", "Ajuste anual por inflación acumulable", "=N(IngAjuste)", None),
    ("ConIngFisc", "Otros ingresos acumulables no registrados como ingreso contable", None, None),
    (None, "Más: deducciones contables no fiscales", None, None),
    ("ConISR", "ISR del ejercicio y diferido registrados en resultados", None, 210000),
    ("ConDepCont", "Depreciación y amortización contables", None, 590000),
    ("ConNoDed", "Partidas no deducibles (del bloque D de «Captura»)", "=NoDedXXX+N(NoDeducibles)", None),
    ("ConPTUCont", "PTU registrada en resultados del ejercicio", None, 135000),
    ("ConDedCont", "Otras deducciones contables no fiscales", None, None),
    (None, "Menos: deducciones fiscales no contables", None, None),
    ("ConDepFisc", "Deducción de inversiones fiscal actualizada", "=N(DedInversiones)", None),
    ("ConAjusteDed", "Ajuste anual por inflación deducible", "=N(DedAjuste)", None),
    ("ConDedFisc", "Otras deducciones fiscales no contables", None, None),
    (None, "Menos: ingresos contables no fiscales", None, None),
    ("ConDividendos", "Dividendos de personas morales residentes en México", None, None),
    ("ConIngCont", "Otros ingresos contables no acumulables", None, None),
]
# Pérdidas de ejercicios anteriores: (ejercicio de origen, pérdida histórica, remanente actualizado, fecha de última actualización)
PERDIDAS = [(2015, 90000, None, None), (2022, 420000, 180000, dt.date(2025, 6, 30)), (2023, 250000, None, None)]
CUFIN_EJ = (2350000, dt.date(2025, 12, 31), [(TIPOS_CUFIN[1], 5, 400000), (TIPOS_CUFIN[0], 9, 60000)])
CUCA_EJ = (1500000, dt.date(2025, 12, 31), [(TIPOS_CUCA[0], 3, 250000)])


def firmas(ws, r, col1="B", col2="D"):
    for col, t in ((col1, "Elaboró"), (col2, "Revisó")):
        ws[f"{col}{r}"].border = LINEA
        pon(ws, f"{col}{r + 1}", f"{t}: nombre, firma y fecha", "nota_1")
    ws[f"{chr(ord(col2) + 1)}{r}"].border = LINEA
    alto(ws, r, 34)
    return r + 2


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "La anual de una persona moral del régimen general, ejercicio 2026 (se presenta a más tardar el 31 de marzo de "
        "2027): utilidad o pérdida fiscal, pérdidas de ejercicios anteriores actualizadas, resultado fiscal, ISR a cargo o a "
        "favor, coeficiente de utilidad, conciliación contable-fiscal, base de la PTU y movimientos de la CUFIN y la CUCA.",
        "Determina el ISR del ejercicio como lo pide el artículo 9 de la LISR: a los ingresos acumulables les resta las "
        "deducciones autorizadas y la PTU pagada; a la utilidad fiscal le disminuye las pérdidas de ejercicios anteriores "
        "actualizadas (LISR 57) y aplica la tasa del 30 % al resultado fiscal. Acredita los pagos provisionales y las "
        "retenciones y dice el saldo a cargo o a favor. Calcula el coeficiente de utilidad de los pagos provisionales del "
        "ejercicio siguiente (LISR 14), concilia la utilidad contable con la fiscal, determina la renta gravable de la PTU "
        "(LISR 9, últimos párrafos) y actualiza la CUFIN y la CUCA con sus movimientos (LISR 77 y 78). El ajuste anual por "
        "inflación y la deducción de inversiones vienen de sus propios papeles de trabajo, que también son plantillas "
        "abiertas de Cumplida.",
        [
            "En «Captura», escriba los ingresos acumulables, las deducciones autorizadas, la PTU pagada, las partidas no "
            "deducibles, los pagos provisionales, la conciliación, la CUFIN y la CUCA; en «Pérdidas», las pérdidas de "
            "ejercicios anteriores pendientes, de la más antigua a la más reciente.",
            "En «Resultado» está el ISR del ejercicio y el coeficiente de utilidad; en «Conciliación», «PTU» y «CUFIN y "
            "CUCA», cada papel con su fundamento.",
            "Imprima cada hoja con el membrete del despacho y las firmas de quien elaboró y revisó.",
        ],
        [
            ("LISR 9, vigente al 31 de diciembre de 2026: tasa del 30 %, utilidad fiscal, pérdidas, plazo de tres meses y "
             "renta gravable de la PTU.", ley("LISR 9")),
            ("LISR 14: coeficiente de utilidad (utilidad fiscal entre ingresos nominales, sin el ajuste acumulable) y pagos "
             "provisionales a cuenta del impuesto del ejercicio.", ley("LISR 14")),
            ("LISR 16, 17 y 18: ingresos acumulables; los dividendos de personas morales residentes en México no se "
             "acumulan.", ley("LISR 18")),
            ("LISR 25: deducciones autorizadas; LISR 28, fr. XXX: no deducible de los pagos exentos para el trabajador "
             "(factor 0.53 o 0.47).", ley("LISR 25")),
            ("LISR 31 y 44: deducción de inversiones y ajuste anual por inflación (en sus propios papeles de trabajo).",
             ley("LISR 44")),
            ("LISR 57: pérdida fiscal, diez ejercicios para disminuirla y su actualización en dos tramos.", ley("LISR 57")),
            ("LISR 77, en su texto vigente hasta el 31 de diciembre de 2026: CUFIN, utilidad fiscal neta y su "
             "actualización.", ley("LISR 77")),
            ("LISR 78, en su texto vigente hasta el 31 de diciembre de 2026: cuenta de capital de aportación y su "
             "actualización.", ley("LISR 78")),
            ("LFT 117 y 120: los trabajadores participan con el por ciento que fija la Comisión Nacional; la utilidad es "
             "la renta gravable de la LISR.", "https://cumplida.com/biblioteca/ley/lft/120?fecha=2026-12-31"),
            ("LISR 6, fr. II: el factor de actualización es el INPC del mes más reciente del periodo entre el del mes más "
             "antiguo (jurisprudencias 2a./J. 29/2000 y 2a./J. 30/2000 de la Segunda Sala, registros 192103 y 192102). "
             "Cada actualización nombra su periodo: pérdidas, LISR 57; CUFIN, LISR 77; CUCA, LISR 78.", ley("LISR 6")),
            ("CFF 17-A (factor 1 si resulta menor; factores y coeficientes hasta el diezmilésimo, último párrafo) y CFF 20 "
             "(ajuste a pesos para pagar).", ley("CFF 17-A")),
            ("Reforma de 2027 (artículos 78-A a 78-E de la LISR y otros cambios): rige desde el 1 de enero de 2027 y no "
             "se aplica al ejercicio 2026. La biblioteca no tiene texto de esos artículos al 31 de diciembre de 2026.", REFORMA),
        ],
        [
            "Los límites nuevos a deducciones y pérdidas de los artículos 78-A a 78-E de la LISR entran en vigor en 2027: "
            "esta plantilla no los aplica al ejercicio 2026. Qué cambia: cumplida.com/reforma-fiscal-2027.",
            "Los índices del factor: el artículo 6, fracción II, de la LISR da el factor (INPC del mes más reciente del "
            "periodo entre el del mes más antiguo) y cada artículo nombra su periodo. Pérdidas (LISR 57): diciembre entre "
            "julio del ejercicio en que ocurrió; después, junio del ejercicio en que se aplica entre el mes de la última "
            "actualización. CUFIN (LISR 77) y CUCA (LISR 78): del mes de la última actualización al del movimiento y al "
            "cierre. El primer párrafo del CFF 17-A (INPC del mes anterior) no da el factor de estas actualizaciones (2a./J. "
            "29/2000 y 2a./J. 30/2000). Hasta la versión 1.2.0 la plantilla ofrecía ese criterio como opción; ya no.",
            "Ganancia por enajenación de activos fijos (renglón de «Captura»): la LISR la acumula (artículo 18, fracción "
            "IV) y, por separado, deja deducir en el año de la venta la parte aún no deducida del bien (artículo 31, sexto "
            "párrafo). La hoja de depreciación de estas plantillas ya deduce esa parte aún no deducida del activo vendido, "
            "y su total entra en «Deducción de inversiones». Si la ganancia que usted captura ya resta ese saldo pendiente "
            "(precio menos monto pendiente de deducir), quítelo de la deducción de inversiones; si deja la deducción como "
            "sale de la hoja, no lo reste otra vez al calcular la ganancia. Restarlo en los dos lugares lo deduce dos "
            "veces. Los automóviles parcialmente deducibles no deducen esa parte (LISR 31, penúltimo párrafo).",
            "Si la PTU pagada es mayor que la diferencia entre ingresos y deducciones, la utilidad fiscal es cero y el "
            "excedente no genera pérdida: el artículo 57 sólo incrementa con la PTU la pérdida que resulta de deducciones "
            "mayores que los ingresos. El coeficiente usa la utilidad fiscal del artículo 9, fracción I (después de la PTU).",
            "Las pérdidas se aplican de la más antigua a la más reciente, hasta agotar la utilidad fiscal (el artículo 57 "
            "pierde lo que pudo disminuirse y no se disminuyó). Una pérdida de más de diez ejercicios no se aplica. El "
            "ejercicio de origen se toma de doce meses.",
            "La base de la PTU es la renta gravable del artículo 9: ingresos acumulables menos deducciones autorizadas, "
            "sin restar la PTU pagada ni las pérdidas, y restando lo no deducible de la fracción XXX del artículo 28. El "
            "por ciento de la Comisión Nacional no está en la biblioteca: escríbalo usted.",
            "La utilidad fiscal neta resta del resultado fiscal el ISR del ejercicio, las partidas no deducibles que usted "
            "capture más las de la fracción XXX, y el monto del artículo 10, fracción II, si lo escribe; si es negativa, "
            "disminuye la CUFIN. No calcula la utilidad distribuida por reducción de capital (LISR 78, fracciones I y II), "
            "el ISR de dividendos que no vienen de la CUFIN (LISR 10) ni la UFIN negativa de ejercicios anteriores.",
            "Usted decide qué es acumulable y qué es deducible (LISR 16 a 28): la plantilla suma lo que captura. No "
            "calcula estímulos, el régimen opcional de grupos, los regímenes fiscales preferentes ni la conciliación del "
            "IVA.",
        ],
        [
            ("Captura", "Ingresos, deducciones, PTU, no deducibles, pagos, conciliación, CUFIN, CUCA y los INPC que falten."),
            ("Pérdidas", "Pérdidas de ejercicios anteriores: actualización, aplicación y remanente."),
            ("Resultado", "Utilidad fiscal, resultado fiscal, ISR a cargo o a favor y coeficiente de utilidad."),
            ("Conciliación", "De la utilidad contable a la fiscal, con la diferencia a la vista."),
            ("PTU", "Renta gravable para la participación de los trabajadores."),
            ("CUFIN y CUCA", "Movimientos del ejercicio, actualizaciones y saldos al cierre."),
            ("INPC", "Los INPC publicados en el DOF y los que agregue usted."),
        ],
        "Cumplida descarga del SAT los CFDI y las declaraciones de cada cliente, arma la anual y le dice qué ingreso o "
        "deducción no cuadra antes de presentarla. Conózcala en cumplida.com/herramientas.",
        datos_fuente=f"Los INPC vienen de la biblioteca abierta recargos-y-actualizacion de Cumplida (publicados en el DOF). "
                     f"Los artículos se leyeron el {FECHA_LECTURA} en la Biblioteca fiscal de Cumplida, en su texto "
                     "vigente al 31 de diciembre de 2026.",
    )
    cap = wb.create_sheet("Captura")
    per = wb.create_sheet("Pérdidas")
    res = wb.create_sheet("Resultado")
    con = wb.create_sheet("Conciliación")
    ptu = wb.create_sheet("PTU")
    cuf = wb.create_sheet("CUFIN y CUCA")

    # ================================================================================================ Captura
    anchos(cap, {"A": 2, "B": 62, "C": 20, "D": 17, "E": 3, "F": 2})
    unir(cap, "B2:D2", TITULO + " · captura", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:D3", "Celdas color crema: lo que llena usted. Importes en pesos con centavos; deje en blanco lo que no "
                       "aplique. Los datos de ejemplo son inventados: bórrelos y escriba los suyos.", "subtitulo")
    alto(cap, 3, 30)
    for r, et, v, fmt in ((5, "Contribuyente", "Comercializadora Ejemplo, S.A. de C.V.", None), (6, "RFC", "ZZZ991231AB2", None),
                          (7, "Ejercicio", EJERCICIO, "0")):
        pon(cap, f"B{r}", et, "etiqueta")
        unir(cap, f"C{r}:D{r}", v, "entrada", fmt)
    validar_numero(cap, "C7", 2018, 2100, entero=True, titulo="Ejercicio", mensaje="Año del ejercicio (AAAA).")
    nombre(wb, "Contribuyente", "Captura!$C$5")
    nombre(wb, "RFCContribuyente", "Captura!$C$6")
    nombre(wb, "Ejercicio", "Captura!$C$7")
    I.captura_criterios(wb, cap, 8, col_etq="B", col_val="C", union_val="D")
    unir(cap, "B10:D10", "Los límites de los artículos 78-A a 78-E de la LISR rigen desde 2027: no se aplican al ejercicio "
                         "2026. Vea qué cambia en cumplida.com/reforma-fiscal-2027.", "aviso")
    alto(cap, 10, 30)
    r = 12
    pon(cap, f"B{r}", "Concepto", "encabezado_izq")
    pon(cap, f"C{r}", "Fundamento", "encabezado")
    pon(cap, f"D{r}", "Importe", "encabezado")
    r += 1
    for nom, et, fu, v in CAPTURA:
        if nom is None:
            unir(cap, f"B{r}:D{r}", et, "subencabezado")
            alto(cap, r, 21)
            r += 1
            continue
        pon(cap, f"B{r}", et, "formula_texto")
        pon(cap, f"C{r}", fu, "formula_texto")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        if nom == "NoDisminuyeron":
            pon(cap, f"D{r}", v, "entrada")
            validar_lista(cap, f"D{r}", SI_NO, titulo="Prestaciones exentas",
                          mensaje="Sí: no disminuyeron respecto del ejercicio anterior (factor 0.47). No: factor 0.53.")
        elif nom == "PctPTU":
            pon(cap, f"D{r}", v, "entrada", "0.00%")
            validar_numero(cap, f"D{r}", 0, 1, titulo="Por ciento de la PTU", mensaje="El por ciento de la resolución vigente de la Comisión Nacional.")
        else:
            pon(cap, f"D{r}", v if v else None, "entrada", FMT_PESOS)
            validar_numero(cap, f"D{r}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
        nombre(wb, nom, f"Captura!$D${r}")
        alto(cap, r, 24)
        r += 1
    # lo no deducible de la fr. XXX, a la vista
    pon(cap, f"B{r}", "No deducible de los pagos exentos (factor 0.47 o 0.53)", "formula_texto")
    pon(cap, f"C{r}", "LISR 28, fr. XXX", "formula_texto")
    cap[f"C{r}"].font = fuente(size=8, color="67645C")
    pon(cap, f"D{r}", '=ROUND(N(Exentos)*IF(NoDisminuyeron="Sí",0.47,0.53),2)', "formula_b", FMT_PESOS)
    nombre(wb, "NoDedXXX", f"Captura!$D${r}")
    alto(cap, r, 24)
    r += 2
    # conciliación (captura)
    unir(cap, f"B{r}:D{r}", "F. Conciliación entre el resultado contable y el fiscal", "subencabezado")
    r += 1
    for nom, et, fx, v in CONCILIACION:
        if nom is None:
            pon(cap, f"B{r}", et, "etiqueta_b")
            alto(cap, r, 20)
            r += 1
            continue
        pon(cap, f"B{r}", et, "formula_texto")
        if fx:
            pon(cap, f"D{r}", fx, "formula", FMT_PESOS)
            pon(cap, f"C{r}", "se toma de arriba", "formula_texto")
        else:
            pon(cap, f"D{r}", v, "entrada", FMT_PESOS)
            pon(cap, f"C{r}", "contabilidad", "formula_texto")
            if nom != "ConUtilidad":
                validar_numero(cap, f"D{r}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        nombre(wb, nom, f"Captura!$D${r}")
        alto(cap, r, 22)
        r += 1
    r += 1
    # CUFIN y CUCA (captura)
    for cuenta, tipos, ej, prefijo, fund in (("G. Cuenta de utilidad fiscal neta (CUFIN)", TIPOS_CUFIN, CUFIN_EJ, "Cufin", "LISR 77"),
                                             ("H. Cuenta de capital de aportación (CUCA)", TIPOS_CUCA, CUCA_EJ, "Cuca", "LISR 78")):
        unir(cap, f"B{r}:D{r}", cuenta, "subencabezado")
        r += 1
        pon(cap, f"B{r}", "Saldo al último día del ejercicio anterior, ya actualizado", "formula_texto")
        pon(cap, f"C{r}", fund, "formula_texto")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        pon(cap, f"D{r}", ej[0], "entrada", FMT_PESOS)
        validar_numero(cap, f"D{r}", 0, None, titulo="Saldo", mensaje="Saldo de la cuenta, en pesos.")
        nombre(wb, f"{prefijo}Saldo", f"Captura!$D${r}")
        r += 1
        pon(cap, f"B{r}", "Fecha (cualquier día del mes) de su última actualización", "formula_texto")
        pon(cap, f"C{r}", fund, "formula_texto")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        pon(cap, f"D{r}", ej[1], "entrada", FMT_FECHA)
        validar_fecha(cap, f"D{r}")
        nombre(wb, f"{prefijo}Fecha", f"Captura!$D${r}")
        r += 1
        if prefijo == "Cufin":
            pon(cap, f"B{r}", "Monto que se resta de la utilidad fiscal neta (LISR 10, fr. II), si lo hay", "formula_texto")
            pon(cap, f"C{r}", "LISR 77, 1er. párr.", "formula_texto")
            cap[f"C{r}"].font = fuente(size=8, color="67645C")
            pon(cap, f"D{r}", None, "entrada", FMT_PESOS)
            validar_numero(cap, f"D{r}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
            nombre(wb, "Cufin10", f"Captura!$D${r}")
            r += 1
        for col, t in zip("BCD", ["Movimiento del ejercicio, en orden de fecha", "Mes (1 a 12)", "Importe"]):
            pon(cap, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
        r += 1
        r_mov = r
        for k in range(N_MOV):
            m = ej[2][k] if k < len(ej[2]) else (None, None, None)
            pon(cap, f"B{r}", m[0], "entrada")
            pon(cap, f"C{r}", m[1], "entrada", "0")
            pon(cap, f"D{r}", m[2], "entrada", FMT_PESOS)
            r += 1
        validar_lista(cap, f"B{r_mov}:B{r - 1}", tipos, titulo="Movimiento", mensaje="Elija el tipo de movimiento.")
        validar_numero(cap, f"C{r_mov}:C{r - 1}", 1, 12, entero=True, titulo="Mes", mensaje="Mes del movimiento, de 1 a 12.")
        validar_numero(cap, f"D{r_mov}:D{r - 1}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
        nombre(wb, f"{prefijo}Mov", f"Captura!$B${r_mov}")
        if prefijo == "Cufin":
            r_cufin = r_mov
        else:
            r_cuca = r_mov
        r += 1
    sig, captura_inpc = I.bloque_captura(cap, r, "B")
    pie_visible(cap, sig + 1, "B", "D")
    preparar(cap, TITULO, area=f"A1:F{sig + 1}", filas_titulo="12:12")
    proteger(cap)

    # ================================================================================================ Pérdidas
    anchos(per, {"A": 2, "B": 9, "C": 15, "D": 15, "E": 12, "F": 8, "G": 15, "H": 15, "I": 9, "J": 9, "K": 8, "L": 15,
                 "M": 15, "N": 15, "O": 30, "P": 2, "Q": 8, "R": 8, "S": 8})
    unir(per, "B2:O2", "Pérdidas fiscales de ejercicios anteriores", "titulo")
    alto(per, 2, 30)
    unir(per, "B3:O3", '=Contribuyente&" · "&RFCContribuyente&" · ejercicio "&Ejercicio&" · índices: "&CriterioINPC', "subtitulo")
    unir(per, "B4:O4", "Escriba las pérdidas pendientes de la más antigua a la más reciente. Si ya aplicó parte de una, "
                       "escriba el remanente ya actualizado y la fecha de su última actualización; si no, deje esas dos "
                       "celdas vacías y la plantilla la actualiza desde la segunda mitad de su ejercicio (LISR 57).", "nota")
    alto(per, 4, 30)
    for a, b, t in (("B", "E", "Captura"), ("F", "H", "Al cierre de su ejercicio"), ("I", "L", "A la primera mitad del ejercicio"),
                    ("M", "O", "Aplicación")):
        unir(per, f"{a}6:{b}6", t, "subencabezado_c")
    heads = {"B": "Ejercicio de origen", "C": "Pérdida histórica", "D": "Remanente ya actualizado (opcional)",
             "E": "Fecha de su última actualización", "F": "Factor jul.–dic.", "G": "Pérdida actualizada al cierre",
             "H": "Base por actualizar", "I": "INPC antiguo", "J": "INPC reciente", "K": "Factor", "L": "Pérdida actualizada",
             "M": "Aplicada en el ejercicio", "N": "Remanente para el siguiente ejercicio", "O": "Observación",
             "Q": "Mes últ. act.", "R": "¿Vigente?", "S": "Mes 1a. mitad"}
    for col, t in heads.items():
        pon(per, f"{col}7", t, "encabezado")
    unir(per, "Q6:S6", "Auxiliares", "subencabezado_c")
    alto(per, 7, 42)
    P0 = 8
    for k in range(N_PER):
        rr = P0 + k
        e = PERDIDAS[k] if k < len(PERDIDAS) else (None, None, None, None)
        pon(per, f"B{rr}", e[0], "entrada", "0")
        pon(per, f"C{rr}", e[1], "entrada", FMT_PESOS)
        pon(per, f"D{rr}", e[2], "entrada", FMT_PESOS)
        pon(per, f"E{rr}", e[3], "entrada", FMT_FECHA)
        vac = f'OR(B{rr}="",C{rr}="")'

        def f(expr):
            return f'=IF({vac},"",{expr})'
        jul, dic = f"(B{rr}*12+6)", f"(B{rr}*12+11)"
        pon(per, f"R{rr}", f(f"IF(AND(B{rr}<Ejercicio,Ejercicio-B{rr}<=10),1,0)"), "formula", "0")
        pon(per, f"F{rr}", f(f'IF(ISNUMBER(D{rr}),"",IF(OR({I.valor(jul)}=0,{I.valor(dic)}=0),"",MAX(1,{I.ajustar(f"{I.valor(dic)}/{I.valor(jul)}")})))'),
            "formula", "0.0000")
        pon(per, f"G{rr}", f(f'IF(ISNUMBER(D{rr}),"",IF(ISNUMBER(F{rr}),ROUND(C{rr}*F{rr},2),""))'), "formula", FMT_PESOS)
        pon(per, f"H{rr}", f(f'IF(ISNUMBER(D{rr}),D{rr},G{rr})'), "formula", FMT_PESOS)
        pon(per, f"Q{rr}", f(f'IF(ISNUMBER(D{rr}),IF(ISNUMBER(E{rr}),YEAR(E{rr})*12+MONTH(E{rr})-1,""),B{rr}*12+11)'), "formula", "0")
        pon(per, f"S{rr}", f("Ejercicio*12+5"), "formula", "0")
        pon(per, f"I{rr}", f(f'IF(OR(R{rr}=0,Q{rr}=""),"",{I.valor(f"Q{rr}")})'), "formula", "0.000;-0.000;\"falta\"")
        pon(per, f"J{rr}", f(f'IF(R{rr}=0,"",{I.valor(f"S{rr}")})'), "formula", "0.000;-0.000;\"falta\"")
        pon(per, f"K{rr}", f(f'IF(OR(R{rr}=0,N(I{rr})=0,N(J{rr})=0),"",MAX(1,{I.ajustar(f"J{rr}/I{rr}")}))'), "formula", "0.0000")
        pon(per, f"L{rr}", f(f'IF(AND(ISNUMBER(K{rr}),ISNUMBER(H{rr})),ROUND(H{rr}*K{rr},2),0)'), "formula_b", FMT_PESOS)
        previas = f"SUM(M${P0}:M{rr - 1})" if k else "0"
        pon(per, f"M{rr}", f(f"IF(R{rr}=1,MIN(L{rr},MAX(0,UtilidadFiscal-{previas})),0)"), "formula", FMT_PESOS)
        pon(per, f"N{rr}", f(f"IF(R{rr}=1,L{rr}-M{rr},0)"), "formula", FMT_PESOS)
        obs = (f'IF(B{rr}>=Ejercicio,"El ejercicio de origen debe ser anterior. ","")'
               f'&IF(AND(B{rr}<Ejercicio,Ejercicio-B{rr}>10),"Venció: más de diez ejercicios (LISR 57). ","")'
               f'&IF(AND(ISNUMBER(D{rr}),NOT(ISNUMBER(E{rr}))),"Escriba la fecha de la última actualización. ","")'
               f'&IF(AND(R{rr}=1,NOT(ISNUMBER(D{rr})),F{rr}=""),"Falta el INPC de julio o diciembre de "&B{rr}&". ","")'
               f'&IF(AND(R{rr}=1,Q{rr}<>"",N(I{rr})=0),"Falta el INPC de "&{I.mes_texto(f"Q{rr}")}&". ","")'
               f'&IF(AND(R{rr}=1,N(J{rr})=0),"Falta el INPC de "&{I.mes_texto(f"S{rr}")}&". ","")')
        pon(per, f"O{rr}", f(obs), "formula_texto")
        per[f"O{rr}"].font = fuente(size=8)
        for col in "QRS":
            per[f"{col}{rr}"].font = fuente(size=8, color="67645C")
        alto(per, rr, 28)
    pf = P0 + N_PER - 1
    validar_numero(per, f"B{P0}:B{pf}", 1990, 2100, entero=True, titulo="Ejercicio", mensaje="Ejercicio en que ocurrió la pérdida.")
    validar_numero(per, f"C{P0}:D{pf}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
    validar_fecha(per, f"E{P0}:E{pf}")
    rt = pf + 1
    unir(per, f"B{rt}:K{rt}", "Totales", "total_etiqueta")
    for col in "LMN":
        pon(per, f"{col}{rt}", f"=SUM({col}{P0}:{col}{pf})", "total", FMT_PESOS)
    pon(per, f"O{rt}", "", "total")
    nombre(wb, "PerdidasAplicadas", f"Pérdidas!$M${rt}")
    semaforo(per, f"O{P0}:O{pf}", [(f'ISNUMBER(SEARCH("Falta",O{P0}))', "mal"), (f'ISNUMBER(SEARCH("Venció",O{P0}))', "neutro")])
    unir(per, f"B{rt + 2}:O{rt + 2}", "Primer tramo: del primer mes de la segunda mitad del ejercicio en que ocurrió (julio) al "
                                      "último mes de ese ejercicio. Segundo tramo: del mes en que se actualizó por última vez "
                                      "al último mes de la primera mitad del ejercicio en que se aplica (junio). Factor menor "
                                      "que 1 = 1 (CFF 17-A).", "nota")
    alto(per, rt + 2, 30)
    pie_visible(per, rt + 4, "B", "O")
    preparar(per, TITULO, area=f"A1:O{rt + 4}", horizontal=True, filas_titulo="6:7", congelar="C8")
    proteger(per)

    # ================================================================================================ Resultado
    anchos(res, {"A": 2, "B": 58, "C": 22, "D": 17, "E": 2})
    unir(res, "B2:D2", "ISR del ejercicio de la persona moral", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:D3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    alto(res, 3, 20)
    for col, t in zip("BCD", ["Concepto", "Fundamento", "Importe"]):
        pon(res, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    filas = [
        ("1. Ingresos acumulables", None, None, None),
        ("Ventas y servicios netos", "=N(IngVentas)", "LISR 16 y 17", "formula"),
        ("Intereses devengados a favor", "=N(IngIntereses)", "LISR 18, fr. IX", "formula"),
        ("Ganancia por enajenación de activos fijos", "=N(IngGanancia)", "LISR 18, fr. IV", "formula"),
        ("Otros ingresos acumulables", "=N(IngOtros)", "LISR 16 y 18", "formula"),
        ("Ajuste anual por inflación acumulable", "=N(IngAjuste)", "LISR 18, fr. X", "formula"),
        ("Total de ingresos acumulables", "=SUM(D7:D11)", "LISR 9, fr. I", "total"),
        ("2. Deducciones autorizadas", None, None, None),
        ("Costo de lo vendido", "=N(DedCosto)", "LISR 25, fr. II", "formula"),
        ("Gastos netos", "=N(DedGastos)", "LISR 25, fr. III", "formula"),
        ("Deducción de inversiones actualizada", "=N(DedInversiones)", "LISR 25, fr. IV; 31", "formula"),
        ("Créditos incobrables y pérdidas", "=N(DedIncobrables)", "LISR 25, fr. V", "formula"),
        ("Cuotas patronales al IMSS", "=N(DedIMSS)", "LISR 25, fr. VI", "formula"),
        ("Intereses devengados a cargo", "=N(DedIntereses)", "LISR 25, fr. VII", "formula"),
        ("Ajuste anual por inflación deducible", "=N(DedAjuste)", "LISR 25, fr. VIII", "formula"),
        ("Otras deducciones autorizadas", "=N(DedOtras)", "LISR 25", "formula"),
        ("Total de deducciones autorizadas", "=SUM(D14:D21)", "LISR 9, fr. I", "total"),
        ("3. Utilidad o pérdida fiscal", None, None, None),
        ("Ingresos acumulables menos deducciones autorizadas", "=D12-D22", "LISR 9, fr. I; 57", "formula_b"),
        ("PTU pagada en el ejercicio", "=N(PTUPagada)", "LISR 9, fr. I", "formula"),
        ("Utilidad fiscal", "=IF(D24>=0,MAX(0,D24-D25),0)", "LISR 9, fr. I", "total"),
        ("Pérdida fiscal del ejercicio (se disminuye en los diez siguientes)", "=IF(D24<0,-D24+D25,0)", "LISR 57", "formula_b"),
        ("4. Resultado fiscal e impuesto", None, None, None),
        ("Pérdidas fiscales de ejercicios anteriores aplicadas (de «Pérdidas»)", "=PerdidasAplicadas", "LISR 9, fr. II; 57", "formula"),
        ("Resultado fiscal", "=MAX(0,D26-D29)", "LISR 9", "total"),
        ("Tasa", 0.30, "LISR 9, 1er. párr.", "tasa"),
        ("ISR del ejercicio", "=ROUND(D30*D31,2)", "LISR 9, 1er. párr.", "total"),
        ("Pagos provisionales efectuados", "=N(PagosProv)", "LISR 14, 1er. párr.", "formula"),
        ("ISR retenido por intereses", "=N(Retenciones)", "LISR 54; 14, fr. III", "formula"),
        ("ISR a cargo (+) o saldo a favor (−)", "=D32-D33-D34", "LISR 9 y 14", "formula_b"),
        ("ISR a cargo, ajustado a pesos para pagar", "=IF(D35>0,IF(MOD(ROUND(D35*100,0),100)>=51,QUOTIENT(ROUND(D35*100,0),100)+1,QUOTIENT(ROUND(D35*100,0),100)),0)",
         "CFF 20", "pesos"),
        ("Saldo a favor", "=IF(D35<0,-D35,0)", "LISR 9 y 14", "total"),
        ("5. Coeficiente de utilidad para los pagos provisionales del ejercicio siguiente", None, None, None),
        ("Ingresos nominales: acumulables sin el ajuste anual por inflación acumulable", "=D12-D11", "LISR 14, penúltimo párr.", "formula"),
        ("Utilidad fiscal (o pérdida, con signo menos) más anticipos a miembros", "=D26-D27+N(Anticipos)", "LISR 14, fr. I", "formula"),
        ("Coeficiente de utilidad", f'=IF(AND(D39>0,D40>0),{I.ajustar("D40/D39")},"")', "LISR 14, fr. I; CFF 17-A", "coef"),
    ]
    r = 6
    for et, fx, fu, est in filas:
        if fx is None:
            unir(res, f"B{r}:D{r}", et, "subencabezado")
            alto(res, r, 21)
        else:
            total = est == "total"
            pon(res, f"B{r}", et, "total_etiqueta" if total else "formula_texto")
            pon(res, f"C{r}", fu, "total" if total else "formula_texto")
            if not total:
                res[f"C{r}"].font = fuente(size=8, color="67645C")
            fmt = {"tasa": "0%", "pesos": FMT_PESOS_ENTEROS, "coef": "0.0000"}.get(est, FMT_PESOS)
            estilo = {"tasa": "formula", "pesos": "total", "coef": "total"}.get(est, est)
            pon(res, f"D{r}", fx, estilo, fmt)
            alto(res, r, 24)
        r += 1
    nombre(wb, "UtilidadFiscal", "Resultado!$D$26")
    nombre(wb, "ResultadoFiscal", "Resultado!$D$30")
    nombre(wb, "ISREjercicio", "Resultado!$D$32")
    nombre(wb, "IngresosAcumulables", "Resultado!$D$12")
    nombre(wb, "DeduccionesAutorizadas", "Resultado!$D$22")
    semaforo(res, "D37", [("D37>0", "bien")])
    semaforo(res, "D27", [("D27>0", "aviso")])
    unir(res, f"B{r}:D{r}", '=IF(AND(D41="",D39>0),' + lit(
        "No resulta coeficiente de utilidad: aplique el del último ejercicio de doce meses que lo tenga, sin que sea "
        "anterior en más de cinco años (LISR 14, fr. I, cuarto párrafo).") + ',"")', "aviso")
    alto(res, r, 30)
    r += 1
    unir(res, f"B{r}:D{r}", "Plazo: dentro de los tres meses siguientes al cierre del ejercicio (LISR 9 y 76, fr. V). "
                            "Los límites de los artículos 78-A a 78-E rigen desde 2027 y no se aplican a este ejercicio: "
                            "cumplida.com/reforma-fiscal-2027.", "nota")
    alto(res, r, 30)
    r += 2
    r = firmas(res, r, "B", "C")
    unir(res, f"B{r}:D{r}", "Membrete del despacho: _______________________________________________", "nota_1")
    pie_visible(res, r + 2, "B", "D")
    preparar(res, TITULO, area=f"A1:E{r + 2}", ajustar_alto=True)
    proteger(res)
    res.sheet_properties.tabColor = AZUL

    # ================================================================================================ Conciliación
    anchos(con, {"A": 2, "B": 62, "C": 17, "D": 17, "E": 2})
    unir(con, "B2:D2", "Conciliación entre el resultado contable y el fiscal", "titulo")
    alto(con, 2, 30)
    unir(con, "B3:D3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    for col, t in zip("BCD", ["Concepto", "Parcial", "Importe"]):
        pon(con, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    r = 6
    grupo_ini = None
    sumas = []
    for nom, et, fx, v in CONCILIACION:
        if nom == "ConUtilidad":
            pon(con, f"B{r}", et, "formula_texto")
            pon(con, f"C{r}", "", "formula")
            pon(con, f"D{r}", "=N(ConUtilidad)", "formula_b", FMT_PESOS)
            sumas.append(("+", f"D{r}"))
            r += 1
            continue
        if nom is None:
            if grupo_ini:
                pon(con, f"D{grupo_ini[0]}", f"=SUM(C{grupo_ini[0] + 1}:C{r - 1})", "formula_b", FMT_PESOS)
            pon(con, f"B{r}", et, "etiqueta_b")
            pon(con, f"C{r}", "", "formula")
            grupo_ini = (r, "-" if et.startswith("Menos") else "+")
            sumas.append((grupo_ini[1], f"D{r}"))
            r += 1
            continue
        pon(con, f"B{r}", "    " + et, "formula_texto")
        pon(con, f"C{r}", f"=N({nom})", "formula", FMT_PESOS)
        pon(con, f"D{r}", "", "formula")
        alto(con, r, 22)
        r += 1
    pon(con, f"D{grupo_ini[0]}", f"=SUM(C{grupo_ini[0] + 1}:C{r - 1})", "formula_b", FMT_PESOS)
    expr = "".join(f"{s}{ref}" for s, ref in sumas).lstrip("+")
    pon(con, f"B{r}", "Utilidad o pérdida fiscal antes de PTU, según la conciliación", "total_etiqueta")
    pon(con, f"C{r}", "", "total")
    pon(con, f"D{r}", f"={expr}", "total", FMT_PESOS)
    rc = r
    r += 1
    pon(con, f"B{r}", "Ingresos acumulables menos deducciones autorizadas, según «Resultado»", "formula_texto")
    pon(con, f"C{r}", "", "formula")
    pon(con, f"D{r}", "=Resultado!D24", "formula", FMT_PESOS)
    r += 1
    pon(con, f"B{r}", "Diferencia por explicar", "etiqueta_b")
    pon(con, f"C{r}", "", "formula")
    pon(con, f"D{r}", f"=ROUND(D{rc}-D{rc + 1},2)", "formula_b", FMT_PESOS)
    semaforo(con, f"D{r}", [(f"ABS(D{r})<0.005", "bien"), (f"ABS(D{r})>=0.005", "mal")])
    nombre(wb, "DiferenciaConciliacion", f"Conciliación!$D${r}")
    r += 1
    unir(con, f"B{r}:D{r}", f'=IF(ABS(D{r - 1})>=0.005,{lit("La conciliación no cuadra: una partida falta o sobra en la captura contable o en la fiscal.")},'
                            f'{lit("La conciliación cuadra con el cálculo fiscal.")})', "aviso")
    r += 2
    r = firmas(con, r, "B", "C")
    pie_visible(con, r + 1, "B", "D")
    preparar(con, TITULO, area=f"A1:E{r + 1}", ajustar_alto=True)
    proteger(con)

    # ================================================================================================ PTU
    anchos(ptu, {"A": 2, "B": 58, "C": 22, "D": 17, "E": 2})
    unir(ptu, "B2:D2", "Renta gravable para la PTU", "titulo")
    alto(ptu, 2, 30)
    unir(ptu, "B3:D3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    for col, t in zip("BCD", ["Concepto", "Fundamento", "Importe"]):
        pon(ptu, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    filas = [
        ("Ingresos acumulables", "=IngresosAcumulables", "LISR 9, últimos párrs.", "formula"),
        ("Menos: deducciones autorizadas", "=DeduccionesAutorizadas", "LISR 9, últimos párrs.", "formula"),
        ("Menos: lo no deducible de los pagos exentos para el trabajador", "=NoDedXXX", "LISR 9, último párr.; 28, fr. XXX", "formula"),
        ("Renta gravable (base de la PTU)", "=MAX(0,D6-D7-D8)", "LISR 9; LFT 120", "total"),
        ("Por ciento que fijó la Comisión Nacional", '=IF(ISNUMBER(PctPTU),PctPTU,"")', "LFT 117", "pct"),
        ("PTU por repartir", '=IF(ISNUMBER(D10),ROUND(D9*D10,2),"")', "LFT 117 y 120", "total"),
    ]
    r = 6
    for et, fx, fu, est in filas:
        total = est == "total"
        pon(ptu, f"B{r}", et, "total_etiqueta" if total else "formula_texto")
        pon(ptu, f"C{r}", fu, "total" if total else "formula_texto")
        if not total:
            ptu[f"C{r}"].font = fuente(size=8, color="67645C")
        pon(ptu, f"D{r}", fx, "formula" if est == "pct" else est, "0.00%" if est == "pct" else FMT_PESOS)
        alto(ptu, r, 24)
        r += 1
    unir(ptu, "B13:D13", '=IF(D10="",' + lit("Escriba en «Captura» el por ciento de la resolución vigente de la Comisión "
                                             "Nacional para la PTU: la biblioteca no lo trae.") + ',"")', "aviso")
    unir(ptu, "B14:D14", "La renta gravable no resta la PTU pagada ni las pérdidas de ejercicios anteriores (LISR 9, "
                         "penúltimo párrafo) y sí resta lo no deducible de la fracción XXX del artículo 28 (último "
                         "párrafo). El reparto entre los trabajadores (LFT 123 y siguientes) no se calcula aquí.", "nota")
    alto(ptu, 14, 40)
    r = firmas(ptu, 17, "B", "C")
    pie_visible(ptu, r + 1, "B", "D")
    preparar(ptu, TITULO, area=f"A1:E{r + 1}", ajustar_alto=True)
    proteger(ptu)

    # ================================================================================================ CUFIN y CUCA
    anchos(cuf, {"A": 2, "B": 34, "C": 7, "D": 10, "E": 10, "F": 8, "G": 15, "H": 15, "I": 15, "J": 2, "K": 8, "L": 14})
    unir(cuf, "B2:I2", "CUFIN y CUCA del ejercicio", "titulo")
    alto(cuf, 2, 30)
    unir(cuf, "B3:I3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio&" · índices: "&CriterioINPC', "subtitulo")
    r = 5

    def cadena(r, titulo, prefijo, r_mov, negativos):
        unir(cuf, f"B{r}:I{r}", titulo, "seccion")
        r += 1
        for col, t in zip("BCDEFGHI", ["Movimiento", "Mes", "INPC antiguo", "INPC reciente", "Factor", "Saldo actualizado",
                                       "Movimiento", "Saldo después"]):
            pon(cuf, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
        pon(cuf, f"K{r}", "Mes act.", "encabezado")
        pon(cuf, f"L{r}", "Saldo (aux.)", "encabezado")
        alto(cuf, r, 30)
        r += 1
        r0 = r
        pon(cuf, f"B{r}", "Saldo al inicio, actualizado a su última actualización", "formula_texto")
        pon(cuf, f"L{r}", f"=N({prefijo}Saldo)", "formula", FMT_PESOS)
        pon(cuf, f"I{r}", f"=L{r}", "formula_b", FMT_PESOS)
        pon(cuf, f"K{r}", f'=IF(ISNUMBER({prefijo}Fecha),YEAR({prefijo}Fecha)*12+MONTH({prefijo}Fecha)-1,Ejercicio*12-1)', "formula", "0")
        for col in "CDEFGH":
            pon(cuf, f"{col}{r}", "", "formula")
        r += 1
        for k in range(N_MOV + 1):
            fin = k == N_MOV
            if fin:
                tipo, mes = '"Actualización al cierre del ejercicio"', "12"
                vacio = "FALSE"
            else:
                tipo = f"INDEX(Captura!$B${r_mov}:$B${r_mov + N_MOV - 1},{k + 1})"
                mes = f"INDEX(Captura!$C${r_mov}:$C${r_mov + N_MOV - 1},{k + 1})"
                monto = f"N(INDEX(Captura!$D${r_mov}:$D${r_mov + N_MOV - 1},{k + 1}))"
                vacio = f'OR({tipo}="",NOT(ISNUMBER({mes})))'
            ms = f"(Ejercicio*12+{mes}-1)"
            ant = f"K{r - 1}"
            pon(cuf, f"B{r}", f'=IF({vacio},"",{tipo})', "formula_texto")
            cuf[f"B{r}"].font = fuente(size=8)
            pon(cuf, f"C{r}", f'=IF({vacio},"",{mes})', "formula_c", "0")
            pon(cuf, f"D{r}", f'=IF({vacio},"",{I.valor(f"{ant}")})', "formula", "0.000;-0.000;\"falta\"")
            pon(cuf, f"E{r}", f'=IF({vacio},"",{I.valor(f"{ms}")})', "formula", "0.000;-0.000;\"falta\"")
            pon(cuf, f"F{r}", f'=IF({vacio},"",IF(OR(D{r}=0,E{r}=0),"",MAX(1,{I.ajustar(f"E{r}/D{r}")})))', "formula", "0.0000")
            pon(cuf, f"G{r}", f'=IF({vacio},"",IF(AND(ISNUMBER(F{r}),ISNUMBER(L{r - 1})),ROUND(L{r - 1}*F{r},2),""))', "formula", FMT_PESOS)
            if fin:
                pon(cuf, f"H{r}", "", "formula")
                pon(cuf, f"I{r}", f'=G{r}', "formula_b", FMT_PESOS)
                pon(cuf, f"L{r}", f'=G{r}', "formula", FMT_PESOS)
            else:
                signo = f'IF(OR({",".join(f"{tipo}={chr(34)}{t}{chr(34)}" for t in negativos)}),-1,1)'
                pon(cuf, f"H{r}", f'=IF({vacio},"",{signo}*{monto})', "formula", FMT_PESOS)
                pon(cuf, f"I{r}", f'=IF({vacio},"",IF(ISNUMBER(G{r}),G{r}+H{r},""))', "formula", FMT_PESOS)
                pon(cuf, f"L{r}", f'=IF({vacio},L{r - 1},I{r})', "formula", FMT_PESOS)
            pon(cuf, f"K{r}", f"=IF({vacio},{ant},{ms})", "formula", "0")
            cuf[f"K{r}"].font = fuente(size=8, color="67645C")
            cuf[f"L{r}"].font = fuente(size=8, color="67645C")
            alto(cuf, r, 20)
            r += 1
        return r, r - 1, r0

    r, fin_cufin, ini_cufin = cadena(r, "Cuenta de utilidad fiscal neta (LISR 77)", "Cufin", r_cufin, TIPOS_CUFIN[1:])
    # utilidad fiscal neta
    filas_u = [
        ("Resultado fiscal del ejercicio", "=ResultadoFiscal"),
        ("Menos: ISR del ejercicio (LISR 9)", "=ISREjercicio"),
        ("Menos: partidas no deducibles (sin LISR 28, fr. VIII y IX, ni la PTU)", "=NoDedXXX+N(NoDeducibles)"),
        ("Menos: monto del LISR 10, fr. II", "=N(Cufin10)"),
        ("Utilidad fiscal neta del ejercicio (negativa: disminuye la cuenta)", None),
    ]
    ru = r
    for i, (et, fx) in enumerate(filas_u):
        unir(cuf, f"B{r}:H{r}", et, "formula_texto" if fx else "total_etiqueta")
        pon(cuf, f"I{r}", fx if fx else f"=I{ru}-I{ru + 1}-I{ru + 2}-I{ru + 3}", "formula" if fx else "total", FMT_PESOS)
        alto(cuf, r, 20)
        r += 1
    unir(cuf, f"B{r}:H{r}", "Saldo de la CUFIN al cierre del ejercicio", "total_etiqueta")
    pon(cuf, f"I{r}", f'=IF(ISNUMBER(I{fin_cufin}),MAX(0,I{fin_cufin}+I{r - 1}),"")', "total", FMT_PESOS)
    r += 1
    unir(cuf, f"B{r}:H{r}", "Diferencia negativa pendiente de disminuir en ejercicios siguientes (LISR 77, 5o. párr.)", "formula_texto")
    pon(cuf, f"I{r}", f'=IF(ISNUMBER(I{fin_cufin}),MAX(0,-(I{fin_cufin}+I{r - 2})),"")', "formula", FMT_PESOS)
    r += 2
    r, fin_cuca, ini_cuca = cadena(r, "Cuenta de capital de aportación (LISR 78)", "Cuca", r_cuca, TIPOS_CUCA[2:])
    unir(cuf, f"B{r}:H{r}", "Saldo de la CUCA al cierre del ejercicio", "total_etiqueta")
    pon(cuf, f"I{r}", f"=I{fin_cuca}", "total", FMT_PESOS)
    r += 1
    rango = f"I{ini_cufin}:I{fin_cufin} I{ini_cuca}:I{fin_cuca}"
    unir(cuf, f"B{r}:I{r}", f'=IF(OR(NOT(ISNUMBER(I{fin_cufin})),NOT(ISNUMBER(I{fin_cuca}))),'
                            + lit("Falta un INPC para actualizar una cuenta (el de diciembre de 2026 se publica en el DOF en "
                                  "enero de 2027): escríbalo en «Captura».") + ',"")', "aviso")
    alto(cuf, r, 30)
    r += 1
    unir(cuf, f"B{r}:I{r}", "Cada saldo se actualiza desde el mes de su última actualización hasta el mes del movimiento y, al "
                            "final, hasta el último mes del ejercicio (LISR 77, segundo párrafo, y 78). Escriba los "
                            "movimientos en orden de fecha.", "nota")
    alto(cuf, r, 30)
    semaforo(cuf, rango.split()[0], [(f"AND(ISNUMBER(I{ini_cufin}),I{ini_cufin}<0)", "mal")])
    r += 2
    r = firmas(cuf, r, "B", "G")
    pie_visible(cuf, r + 1, "B", "I")
    preparar(cuf, TITULO, area=f"A1:I{r + 1}", ajustar_alto=True)
    proteger(cuf)

    I.hoja_inpc(wb, TITULO, captura_inpc)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
