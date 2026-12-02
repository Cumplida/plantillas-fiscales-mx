"""Genera plantillas/recargos-y-actualizacion.xlsx: actualización (CFF 17-A) y recargos (CFF 21), paso a paso.

    python3 generar/recargos-y-actualizacion.py

Mismo cálculo y mismos datos que la biblioteca recargos-y-actualizacion (https://github.com/Cumplida/recargos-y-actualizacion):
INPC del DOF y tasas de la Ley de Ingresos de cada año, cotejados ahí. Licencia MIT (ver LICENSE-MIT). La plantilla
generada: CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_FECHA, FMT_ENTERO, FMT_ENTERO_VACIO, FMT_PESOS_CERO, enlazar, MESES, PAPEL, alto, alto_para, anchos, cargar_json,
                   fuente, guardar, hoja_leame, libro, lit, nombre, nombre_mes_formula, pie_visible, pon, preparar,
                   proteger, relleno, semaforo, unir, validar_fecha, validar_lista, validar_numero)

ARCHIVO = "recargos-y-actualizacion.xlsx"
TITULO = "Recargos y actualización"
REDONDEO = ["Truncar al diezmilésimo", "Redondear al diezmilésimo"]
N_INPC_EXTRA = 6
N_TASA_EXTRA = 4
MESES_MAX = 60
FMT_PCT2 = '0.00" %"'
FMT_FACTOR = "0.0000"


def construir():
    inpc = cargar_json("inpc.json")
    tasas = cargar_json("tasas-de-recargos.json")
    regs = inpc["registros"]
    primero, ultimo = regs[0]["mes"], inpc["ultimo_mes"]

    def mes_largo(m):
        return f"{MESES[int(m[5:7]) - 1]} de {m[:4]}"

    anios_tasa = [t["anio"] for t in tasas["registros"]]
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "Calcule la actualización y los recargos de una contribución pagada tarde, con el INPC y las tasas incluidos y "
        "cada paso a la vista.",
        "Actualiza el monto de una contribución desde el mes en que debió pagarse hasta el mes en que se paga, con el "
        "factor del artículo 17-A del CFF (INPC del mes anterior al más reciente entre el del mes anterior al más "
        "antiguo, hasta el diezmilésimo), y calcula los recargos del artículo 21 sumando la tasa de cada mes o fracción "
        "de mora, hasta cinco años. Da el importe a pagar ajustado a pesos (CFF 20) y muestra de dónde sale cada número: "
        "los INPC con su publicación en el DOF y las tasas con la Ley de Ingresos de cada año.",
        [
            "En la hoja «Captura», escriba el monto, la fecha en que debió pagarse y la fecha en que se paga.",
            "Si el INPC o la tasa de un año todavía no estaban publicados en esta versión y ya lo están, agréguelos en "
            "las secciones 2 y 3 con su fuente. Nunca se estiman.",
            "En la hoja «Cálculo» está el importe a pagar y el paso a paso; en «Detalle de recargos», cada mes de mora "
            "con su tasa.",
        ],
        [
            ("CFF, artículo 17-A: factor de actualización, último INPC publicado si falta el del periodo, factor 1 si "
             "el cociente es menor y operaciones hasta el diezmilésimo.",
             "https://cumplida.com/biblioteca/ley/cff/17-A?fecha=2026-12-01"),
            ("CFF, artículo 21, vigente desde el 1 de enero de 2022 (DOF del 12 de noviembre de 2021): recargos por cada "
             "mes o fracción, tasa de la Ley de Ingresos incrementada en 50 % y redondeada a centésimas, hasta cinco "
             "años.", "https://cumplida.com/biblioteca/ley/cff/21?fecha=2026-12-01"),
            ("CFF, artículo 20, vigente desde el 1 de enero de 2024: para pagar, de 1 a 50 centavos se ajusta a la "
             "unidad anterior y de 51 a 99 a la siguiente.", "https://cumplida.com/biblioteca/ley/cff/20?fecha=2026-12-01"),
            (f"INPC de {mes_largo(primero)} a {mes_largo(ultimo)}, publicados por el INEGI en el DOF; tasas de prórroga de "
             f"la Ley de Ingresos de {anios_tasa[0]} a {anios_tasa[-1]}. Cada valor lleva su liga al DOF en la hoja «Datos».",
             None),
        ],
        [
            f"Trae los INPC de {mes_largo(primero)} a {mes_largo(ultimo)} (consultados el {inpc['fecha_de_consulta']}) y las "
            f"tasas de {anios_tasa[0]} a {anios_tasa[-1]}. Un mes o un año fuera de eso se agrega en «Captura»; si falta el "
            "INPC más antiguo, la plantilla lo dice y no calcula.",
            "Calcula hasta 60 meses de recargos (el límite de cinco años del artículo 21). No calcula los casos del "
            "artículo 67 del CFF, en que se causan por más tiempo.",
            "No calcula pagos parciales ni aplica pagos a cuenta, la reducción de recargos por autocorrección, multas, "
            "gastos de ejecución ni la indemnización por cheque devuelto.",
            "El factor se trunca al diezmilésimo como lo hace la biblioteca de Cumplida; si su criterio es redondear, "
            "cámbielo en «Captura».",
        ],
        [
            ("Captura", "El monto y las fechas; los INPC y las tasas que agregue usted."),
            ("Cálculo", "El importe a pagar, el paso a paso con su fundamento y los avisos."),
            ("Detalle de recargos", "Cada mes o fracción de mora, del 1 al 60, con su año y su tasa."),
            ("Datos", "Los INPC del DOF y las tasas de la Ley de Ingresos, con la liga a cada publicación."),
        ],
        "Cumplida calcula la actualización y los recargos de cada declaración que se presenta tarde, con los acuses "
        "del SAT, y le dice cuánto cuesta cada mes de atraso. Conózcala en cumplida.com/herramientas.",
        datos_fuente="Los INPC y las tasas vienen de la biblioteca abierta recargos-y-actualizacion de Cumplida "
                     "(github.com/Cumplida/recargos-y-actualizacion), cotejados valor por valor contra su nota en el DOF.",
    )
    cap = wb.create_sheet("Captura")
    cal = wb.create_sheet("Cálculo")
    det = wb.create_sheet("Detalle de recargos")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    anchos(dat, {"A": 10, "B": 12, "C": 11, "D": 12, "E": 40, "F": 3, "G": 8, "H": 11, "I": 11, "J": 48})
    unir(dat, "A1:E1", "INPC mensual (base 2a. quincena de julio de 2018 = 100)", "seccion")
    unir(dat, "A2:E2", f"Fuente: INEGI, publicado en el DOF. Consultado y cotejado el {inpc['fecha_de_consulta']}. "
                       "github.com/Cumplida/recargos-y-actualizacion", "nota")
    alto(dat, 2, 26)
    for col, t in zip("ABCDE", ["Clave", "Mes", "INPC", "DOF", "Publicación"]):
        pon(dat, f"{col}4", t, "encabezado")
    for i, r in enumerate(regs):
        f = 5 + i
        a, m = int(r["mes"][:4]), int(r["mes"][5:7])
        pon(dat, f"A{f}", a * 100 + m, "dato", "0")
        pon(dat, f"B{f}", f"{MESES[m - 1][:3]} {a}", "dato")
        pon(dat, f"C{f}", float(r["valor"]), "dato", "0.000")
        pon(dat, f"D{f}", dt.date.fromisoformat(r["dof"]), "dato", FMT_FECHA)
        c = pon(dat, f"E{f}", "Nota del DOF " + r["url"].split("codigo=")[-1].split("&")[0], "dato")
        enlazar(c, r["url"])
    fin_inpc = 4 + len(regs)
    nombre(wb, "INPCClave", f"Datos!$A$5:$A${fin_inpc}")
    nombre(wb, "INPCValor", f"Datos!$C$5:$C${fin_inpc}")
    unir(dat, "G1:J1", "Tasas mensuales de recargos (CFF 21)", "seccion")
    unir(dat, "G2:J2", "La tasa de mora es la de prórroga de la Ley de Ingresos incrementada en 50 % y redondeada a "
                       f"centésimas (CFF 21). Consultado el {tasas['fecha_de_consulta']}.", "nota")
    for col, t in zip("GHIJ", ["Año", "Prórroga", "Mora", "Disposición"]):
        pon(dat, f"{col}4", t, "encabezado")
    for i, t in enumerate(tasas["registros"]):
        f = 5 + i
        pon(dat, f"G{f}", t["anio"], "dato", "0")
        pon(dat, f"H{f}", float(t["tasa_de_prorroga"]), "dato", FMT_PCT2)
        pon(dat, f"I{f}", f"=ROUND(TRUNC(ROUND(H{f}*1000,0)*3/2)/10,0)/100", "formula", FMT_PCT2)
        c = pon(dat, f"J{f}", f"{t['disposicion'].replace('Ley de Ingresos de la Federación para el Ejercicio Fiscal de', 'LIF')} (DOF del {t['dof']})", "dato")
        enlazar(c, t["url"])
        c.font = fuente(size=8, color="1F4E99", underline="single")
    fin_t = 4 + len(tasas["registros"])
    # INPC y tasas que agrega usted (desde «Captura»)
    f = fin_t + 2
    unir(dat, f"G{f}:J{f}", "Agregados por usted en «Captura»", "subencabezado")
    pon(dat, f"G{f + 1}", "Clave", "encabezado")
    pon(dat, f"H{f + 1}", "INPC", "encabezado")
    pon(dat, f"I{f + 1}", "Año", "encabezado")
    pon(dat, f"J{f + 1}", "Tasa de mora", "encabezado_izq")
    ini_x = f + 2
    for k in range(max(N_INPC_EXTRA, N_TASA_EXTRA)):
        r = ini_x + k
        if k < N_INPC_EXTRA:
            rc = 15 + k
            pon(dat, f"G{r}", f'=IF(AND(ISNUMBER(Captura!C{rc}),ISNUMBER(Captura!D{rc}),ISNUMBER(Captura!E{rc})),'
                              f'Captura!C{rc}*100+Captura!D{rc},0)', "formula", "0;-0;;")
            pon(dat, f"H{r}", f"=IF(G{r}>0,Captura!E{rc},0)", "formula", "0.000;-0.000;;")
        if k < N_TASA_EXTRA:
            rc = 25 + k
            pon(dat, f"I{r}", f'=IF(AND(ISNUMBER(Captura!C{rc}),ISNUMBER(Captura!E{rc})),Captura!C{rc},0)', "formula", "0;-0;;")
            pon(dat, f"J{r}", f"=IF(I{r}>0,ROUND(TRUNC(ROUND(Captura!E{rc}*1000,0)*3/2)/10,0)/100,0)", "formula", '0.00" %";;')
    nombre(wb, "XClave", f"Datos!$G${ini_x}:$G${ini_x + N_INPC_EXTRA - 1}")
    nombre(wb, "XValor", f"Datos!$H${ini_x}:$H${ini_x + N_INPC_EXTRA - 1}")
    nombre(wb, "XAnio", f"Datos!$I${ini_x}:$I${ini_x + N_TASA_EXTRA - 1}")
    nombre(wb, "XTasa", f"Datos!$J${ini_x}:$J${ini_x + N_TASA_EXTRA - 1}")
    nombre(wb, "TAnio", f"Datos!$G$5:$G${fin_t}")
    nombre(wb, "TMora", f"Datos!$I$5:$I${fin_t}")
    nombre(wb, "TFuente", f"Datos!$J$5:$J${fin_t}")
    preparar(dat, TITULO, area=f"A1:J{fin_inpc}", filas_titulo="4:4", congelar="A5")
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 34, "C": 11, "D": 9, "E": 13, "F": 50, "G": 2})
    unir(cap, "B2:F2", TITULO, "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:F3", "Llene las celdas color crema. El resultado está en la hoja «Cálculo».", "subtitulo")
    unir(cap, "B5:F5", "1. La contribución", "seccion")
    filas = [
        (6, "Concepto (opcional)", "ISR, pago provisional de enero de 2026", None, "Para identificar el cálculo al imprimirlo."),
        (7, "Monto de la contribución", 10000, FMT_PESOS_CERO, "En pesos, sin actualización ni recargos."),
        (8, "Fecha límite de pago", dt.date(2026, 2, 17), FMT_FECHA, "El día en que debió pagarse."),
        (9, "Fecha de pago", dt.date(2026, 11, 20), FMT_FECHA, "El día en que se paga o se pagará."),
        (10, "Factor de actualización", REDONDEO[0], None,
         "El CFF pide calcularlo hasta el diezmilésimo; la plantilla trunca, como la biblioteca de Cumplida."),
    ]
    for r, et, v, fmt, txt in filas:
        pon(cap, f"B{r}", et, "etiqueta")
        unir(cap, f"C{r}:E{r}", v, "entrada" if r != 6 else "entrada_texto", fmt)
        for col in "DE":
            cap[f"{col}{r}"].fill = relleno("FFF7E0")
        pon(cap, f"F{r}", txt, "nota_c")
        alto_para(cap, r, txt, 52, tam=9, minimo=20)
    validar_numero(cap, "C7", 0, 999999999999, titulo="Monto", mensaje="Un monto en pesos, de 0 en adelante, con hasta dos decimales.")
    validar_fecha(cap, "C8 C9", desde=dt.date(2000, 1, 1), hasta=dt.date(2100, 12, 31))
    validar_lista(cap, "C10", REDONDEO, titulo="Factor", mensaje="Truncar (como la biblioteca de Cumplida) o redondear.")
    unir(cap, "B12:F12", "2. INPC publicados después de esta versión (opcional)", "seccion")
    unir(cap, "B13:F13", f"La plantilla trae los INPC hasta {mes_largo(ultimo)}. Si necesita uno posterior y ya se publicó en "
                         "el DOF, escríbalo con sus tres decimales. Si no se ha publicado, déjelo vacío: el artículo 17-A "
                         "manda usar el último publicado.", "nota")
    alto(cap, 13, 38)
    for col, t in zip("BCDEF", ["", "Año", "Mes", "INPC", "Fuente (DOF del…)"]):
        if t:
            pon(cap, f"{col}14", t, "encabezado" if col != "F" else "encabezado_izq")
    for k in range(N_INPC_EXTRA):
        r = 15 + k
        pon(cap, f"B{r}", f"INPC adicional {k + 1}", "nota_1")
        pon(cap, f"C{r}", None, "entrada", "0")
        pon(cap, f"D{r}", None, "entrada", "0")
        pon(cap, f"E{r}", None, "entrada", "0.000")
        pon(cap, f"F{r}", None, "entrada_texto")
    validar_numero(cap, f"C15:C{14 + N_INPC_EXTRA}", 2018, 2100, entero=True, titulo="Año", mensaje="Año del INPC (AAAA).")
    validar_numero(cap, f"D15:D{14 + N_INPC_EXTRA}", 1, 12, entero=True, titulo="Mes", mensaje="Mes del INPC, de 1 a 12.")
    validar_numero(cap, f"E15:E{14 + N_INPC_EXTRA}", 1, 1000, titulo="INPC", mensaje="El INPC con sus tres decimales.")
    r0 = 15 + N_INPC_EXTRA + 1
    unir(cap, f"B{r0}:F{r0}", "3. Tasas de recargos de años que no trae la plantilla (opcional)", "seccion")
    unir(cap, f"B{r0 + 1}:F{r0 + 1}", f"La plantilla trae las tasas de {anios_tasa[0]} a {anios_tasa[-1]}. Para otro año, "
                                      "escriba la tasa mensual de prórroga que fija la Ley de Ingresos de ese año (por "
                                      "ejemplo 1.38); la de mora se calcula sola.", "nota")
    alto(cap, r0 + 1, 26)
    for col, t in zip("CDEF", ["Año", "", "Prórroga (%)", "Fuente (Ley de Ingresos, artículo y DOF)"]):
        if t:
            pon(cap, f"{col}24", t, "encabezado" if col != "F" else "encabezado_izq")
    for k in range(N_TASA_EXTRA):
        r = 25 + k
        pon(cap, f"B{r}", f"Tasa adicional {k + 1}", "nota_1")
        pon(cap, f"C{r}", None, "entrada", "0")
        pon(cap, f"E{r}", None, "entrada", FMT_PCT2)
        pon(cap, f"F{r}", None, "entrada_texto")
    validar_numero(cap, f"C25:C{24 + N_TASA_EXTRA}", 1990, 2100, entero=True, titulo="Año", mensaje="Año de la tasa (AAAA).")
    validar_numero(cap, f"E25:E{24 + N_TASA_EXTRA}", 0, 10, titulo="Tasa de prórroga", mensaje="Tasa mensual en por ciento, por ejemplo 1.38.")
    fin_cap = 25 + N_TASA_EXTRA
    pie_visible(cap, fin_cap + 1, "B", "F")
    nombre(wb, "Monto", "Captura!$C$7")
    nombre(wb, "FechaLimite", "Captura!$C$8")
    nombre(wb, "FechaPago", "Captura!$C$9")
    nombre(wb, "Redondeo", "Captura!$C$10")
    preparar(cap, TITULO, area=f"A1:G{fin_cap + 1}")
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Detalle
    anchos(det, {"A": 2, "B": 8, "C": 12, "D": 12, "E": 8, "F": 11, "G": 12, "H": 10, "I": 2})
    unir(det, "B2:H2", "Detalle de recargos", "titulo")
    alto(det, 2, 30)
    unir(det, "B3:H3", "Un renglón por mes o fracción de mora desde el día siguiente a la fecha límite (CFF 21). Se "
                       "cuentan hasta 60 (cinco años).", "nota")
    alto(det, 3, 26)
    for col, t in zip("BCDEFGH", ["Mes", "Desde", "Hasta", "Año", "Tasa", "Centésimas", "Falta tasa"]):
        pon(det, f"{col}5", t, "encabezado")
    for k in range(1, MESES_MAX + 1):
        r = 5 + k
        inc = f"AND(EsValido,{k}<=MesesRec)"
        pon(det, f"B{r}", f'=IF({inc},{k},"")', "formula_c", FMT_ENTERO)
        pon(det, f"C{r}", f'=IF({inc},EDATE(FechaLimite,{k - 1})+1,"")', "formula", FMT_FECHA)
        pon(det, f"D{r}", f'=IF({inc},EDATE(FechaLimite,{k}),"")', "formula", FMT_FECHA)
        pon(det, f"E{r}", f'=IF({inc},YEAR(C{r}),"")', "formula_c", "0")
        pon(det, f"F{r}", f'=IF({inc},IF(ISNUMBER(MATCH(E{r},XAnio,0)),INDEX(XTasa,MATCH(E{r},XAnio,0)),'
                          f'IF(ISNUMBER(MATCH(E{r},TAnio,0)),INDEX(TMora,MATCH(E{r},TAnio,0)),"")),"")', "formula", FMT_PCT2)
        pon(det, f"G{r}", f'=IF(AND({inc},ISNUMBER(F{r})),ROUND(F{r}*100,0),0)', "formula", FMT_ENTERO_VACIO)
        pon(det, f"H{r}", f'=IF(AND({inc},NOT(ISNUMBER(F{r}))),1,0)', "formula_c", FMT_ENTERO_VACIO)
    fin_det = 5 + MESES_MAX
    pon(det, f"E{fin_det + 1}", "Suma", "total_etiqueta")
    pon(det, f"F{fin_det + 1}", f"=SUM(G6:G{fin_det})/100", "total", FMT_PCT2)
    pie_visible(det, fin_det + 3, "B", "H")
    nombre(wb, "DetAnio", f"'Detalle de recargos'!$E$6:$E${fin_det}")
    nombre(wb, "DetCent", f"'Detalle de recargos'!$G$6:$G${fin_det}")
    nombre(wb, "DetFalta", f"'Detalle de recargos'!$H$6:$H${fin_det}")
    preparar(det, TITULO, area=f"A1:I{fin_det + 3}", filas_titulo="5:5", congelar="A6")
    proteger(det)

    # ------------------------------------------------------------------------------------------------ Cálculo
    anchos(cal, {"A": 2, "B": 42, "C": 19, "D": 16, "E": 46, "F": 2})
    unir(cal, "B2:E2", "Cálculo de la actualización y los recargos", "titulo")
    alto(cal, 2, 30)
    unir(cal, "B3:E3", '=IF(Captura!C6="","Contribución",Captura!C6)&" · pagada el "&IF(ISNUMBER(FechaPago),'
                       'DAY(FechaPago)&"/"&MONTH(FechaPago)&"/"&YEAR(FechaPago),"—")', "subtitulo")
    # Auxiliares (abajo, a la vista): fila → (etiqueta, fórmula, formato)
    A0 = 44
    unir(cal, f"B{A0}:E{A0}", "Datos intermedios (los usan las fórmulas de arriba)", "seccion")
    aux = {
        "Entrada": ('¿Están el monto y las dos fechas?', '=AND(ISNUMBER(Monto),ISNUMBER(FechaLimite),ISNUMBER(FechaPago))', None),
        "ClaveLim": ("Clave del mes de la fecha límite", "=IF(C{Entrada},YEAR(FechaLimite)*100+MONTH(FechaLimite),0)", "0"),
        "ClavePago": ("Clave del mes de pago", "=IF(C{Entrada},YEAR(FechaPago)*100+MONTH(FechaPago),0)", "0"),
        "ClaveAnt": ("Clave del INPC más antiguo (mes anterior al de la fecha límite)",
                     "=IF(C{Entrada},YEAR(DATE(YEAR(FechaLimite),MONTH(FechaLimite)-1,1))*100+MONTH(DATE(YEAR(FechaLimite),MONTH(FechaLimite)-1,1)),0)", "0"),
        "ClaveRec": ("Clave del INPC más reciente pedido (mes anterior al de pago)",
                     "=IF(C{Entrada},YEAR(DATE(YEAR(FechaPago),MONTH(FechaPago)-1,1))*100+MONTH(DATE(YEAR(FechaPago),MONTH(FechaPago)-1,1)),0)", "0"),
        "HayAct": ("¿Hay actualización?", "=AND(C{Entrada},FechaPago>FechaLimite,C{ClavePago}<>C{ClaveLim})", None),
        "Ant": ("INPC más antiguo", '=IF(ISNUMBER(MATCH(C{ClaveAnt},XClave,0)),INDEX(XValor,MATCH(C{ClaveAnt},XClave,0)),'
                                   'IF(ISNUMBER(MATCH(C{ClaveAnt},INPCClave,0)),INDEX(INPCValor,MATCH(C{ClaveAnt},INPCClave,0)),""))', "0.000"),
        "ClaveUsada": ("Clave del INPC más reciente usado",
                       '=IF(ISNUMBER(MATCH(C{ClaveRec},XClave,0)),C{ClaveRec},IF(ISNUMBER(MATCH(C{ClaveRec},INPCClave,0)),C{ClaveRec},'
                       'MAX(IF(ISNUMBER(MATCH(C{ClaveRec},INPCClave,1)),INDEX(INPCClave,MATCH(C{ClaveRec},INPCClave,1)),0),'
                       'SUMPRODUCT(MAX((XClave<=C{ClaveRec})*XClave)))))', "0"),
        "Rec": ("INPC más reciente", '=IF(ISNUMBER(MATCH(C{ClaveUsada},XClave,0)),INDEX(XValor,MATCH(C{ClaveUsada},XClave,0)),'
                                    'IF(ISNUMBER(MATCH(C{ClaveUsada},INPCClave,0)),INDEX(INPCValor,MATCH(C{ClaveUsada},INPCClave,0)),""))', "0.000"),
        "FactorEnt": ("Factor en diezmilésimos",
                      '=IF(NOT(C{HayAct}),10000,IF(OR(C{Ant}="",C{Rec}=""),10000,MAX(10000,IF(Redondeo="' + REDONDEO[1] + '",'
                      'QUOTIENT(ROUND(C{Rec}*1000,0)*20000+ROUND(C{Ant}*1000,0),2*ROUND(C{Ant}*1000,0)),'
                      'QUOTIENT(ROUND(C{Rec}*1000,0)*10000,ROUND(C{Ant}*1000,0))))))', "0"),
        "Cent": ("Monto en centavos", "=IF(C{Entrada},ROUND(Monto*100,0),0)", "0"),
        "ActCent": ("Monto actualizado en centavos", "=QUOTIENT(C{Cent}*C{FactorEnt}*2+10000,20000)", "0"),
        "Transc": ("Meses o fracción transcurridos",
                   "=IF(NOT(C{Entrada}),0,IF(FechaPago<=FechaLimite,0,IF(EDATE(FechaLimite,(YEAR(FechaPago-1)-YEAR(FechaLimite))*12+MONTH(FechaPago-1)-MONTH(FechaLimite))>FechaPago-1,"
                   "(YEAR(FechaPago-1)-YEAR(FechaLimite))*12+MONTH(FechaPago-1)-MONTH(FechaLimite),"
                   "(YEAR(FechaPago-1)-YEAR(FechaLimite))*12+MONTH(FechaPago-1)-MONTH(FechaLimite)+1)))", "0"),
        "MesesRec": ("Meses con recargos (hasta 60)", f"=MIN(C{{Transc}},{MESES_MAX})", "0"),
        "SumaCent": ("Suma de tasas en centésimas de punto", "=SUM(DetCent)", "0"),
        "FaltaTasa": ("Primer año sin tasa", '=IF(SUM(DetFalta)=0,"",INDEX(DetAnio,MATCH(1,DetFalta,0)))', "0"),
        "RecCent": ("Recargos en centavos", "=QUOTIENT(C{ActCent}*C{SumaCent}*2+10000,20000)", "0"),
        "Error": ("Lo que impide calcular",
                  '=IF(NOT(C{Entrada}),"Escriba el monto y las dos fechas en «Captura».",IF(AND(C{HayAct},C{Ant}=""),'
                  '"No hay INPC de "&' + nombre_mes_formula("DATE(INT(C{ClaveAnt}/100),MOD(C{ClaveAnt},100),1)") + '&'
                  + lit(f" en los datos (van de {mes_largo(primero)} a {mes_largo(ultimo)}). Agréguelo en «Captura» con su "
                        "fuente; no se estima.") + ',IF(C{FaltaTasa}<>"","No hay tasa de recargos para "&C{FaltaTasa}&'
                  + lit(f" en los datos (hay de {anios_tasa[0]} a {anios_tasa[-1]}). Agréguela en «Captura» con la de la "
                        "Ley de Ingresos de ese año; no se estima.") + ',"")))', None),
    }
    filas_aux = {k: A0 + 1 + i for i, k in enumerate(aux)}
    for k, (et, fx, fmt) in aux.items():
        r = filas_aux[k]
        pon(cal, f"B{r}", et, "etiqueta")
        cal[f"B{r}"].font = fuente(size=9, color="67645C")
        pon(cal, f"C{r}", fx.format(**filas_aux), "formula", fmt)
        cal[f"C{r}"].font = fuente(size=9)
    fa = filas_aux
    nombre(wb, "EsValido", f"Cálculo!$C${fa['Entrada']}")
    nombre(wb, "MesesRec", f"Cálculo!$C${fa['MesesRec']}")
    ok = f'Cálculo!$C${fa["Error"]}=""'
    C = lambda k: f"$C${fa[k]}"  # noqa: E731

    def pesos(c):
        return f"IF(MOD({c},100)>=51,QUOTIENT({c},100)+1,QUOTIENT({c},100))"

    # Resultado
    unir(cal, "B5:E5", f'=IF({C("Error")}<>"",{C("Error")},"")', "aviso")
    cal["B5"].font = fuente(bold=True, color="A8332F")
    alto(cal, 5, 30)
    for col, t in zip("BCDE", ["Concepto", "Importe", "A pagar (CFF 20)", "De dónde sale"]):
        pon(cal, f"{col}6", t, "encabezado" if col in "CD" else "encabezado_izq")
    res = [
        (7, "Contribución", f"{C('Cent')}/100", pesos(C("Cent")), "El monto capturado."),
        (8, "Actualización", f"({C('ActCent')}-{C('Cent')})/100", pesos(f"({C('ActCent')}-{C('Cent')})"),
         "Monto por el factor de actualización, menos el monto (paso 8)."),
        (9, "Recargos", f"{C('RecCent')}/100", pesos(C("RecCent")),
         "Monto actualizado por la suma de las tasas de cada mes de mora (paso 12)."),
    ]
    for r, et, imp, ap, txt in res:
        pon(cal, f"B{r}", et, "formula")
        pon(cal, f"C{r}", f'=IF({ok},{imp},"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"D{r}", f'=IF({ok},{ap},"")', "formula", "#,##0")
        pon(cal, f"E{r}", txt, "formula_texto")
        cal[f"E{r}"].font = fuente(size=9)
        alto(cal, r, 24)
    pon(cal, "B10", "Total", "total_etiqueta")
    pon(cal, "C10", f'=IF({ok},({C("ActCent")}+{C("RecCent")})/100,"")', "total", FMT_PESOS_CERO)
    pon(cal, "D10", f'=IF({ok},SUM(D7:D9),"")', "total", "#,##0")
    pon(cal, "E10", "La columna «A pagar» ajusta cada concepto a pesos.", "total_etiqueta")
    cal["E10"].font = fuente(size=9, color=AZUL)
    alto(cal, 10, 24)

    unir(cal, "B12:E12", "Paso a paso", "seccion")
    alto(cal, 12, 22)
    fecha_txt = lambda c: f'DAY({c})&"/"&MONTH({c})&"/"&YEAR({c})'  # noqa: E731
    mes_de_clave = lambda k: nombre_mes_formula(f"DATE(INT({C(k)}/100),MOD({C(k)},100),1)")  # noqa: E731
    fuente_de = lambda kc: (f'IF(ISNUMBER(MATCH({C(kc)},XClave,0)),"Agregado por usted en «Captura»",'  # noqa: E731
                            f'"DOF del "&{fecha_txt("INDEX(Datos!$D$5:$D$" + str(fin_inpc) + ",MATCH(" + C(kc) + ",INPCClave,0))")})')
    pasos = [
        ("1. Mes en que debió pagarse", f'=IF(EsValido,{nombre_mes_formula("FechaLimite")},"")', None,
         "Desde ese mes se actualiza (CFF 21, primer párrafo)."),
        ("2. Mes en que se paga", f'=IF(EsValido,{nombre_mes_formula("FechaPago")},"")', None,
         "Hasta ese mes se actualiza."),
        ("3. ¿Hay actualización?", f'=IF(NOT(EsValido),"",IF(FechaPago<=FechaLimite,"No: se paga a tiempo",'
                                   f'IF({C("HayAct")},"Sí","No: se paga en el mismo mes")))', None,
         "No se actualiza por fracciones de mes (CFF 17-A)."),
        ("4. INPC del mes anterior al más antiguo", f'=IF(AND({C("HayAct")},{C("Ant")}<>""),{C("Ant")},"")', "0.000",
         f'=IF(AND({C("HayAct")},{C("Ant")}<>""),"INPC de "&{mes_de_clave("ClaveAnt")}&" · "&{fuente_de("ClaveAnt")},"")'),
        ("5. INPC del mes anterior al más reciente", f'=IF(AND({C("HayAct")},{C("Rec")}<>""),{C("Rec")},"")', "0.000",
         f'=IF(AND({C("HayAct")},{C("Rec")}<>""),"INPC de "&{mes_de_clave("ClaveUsada")}&" · "&{fuente_de("ClaveUsada")}'
         f'&IF({C("ClaveUsada")}<>{C("ClaveRec")}," (el último publicado: CFF 17-A)",""),"")'),
        ("6. Cociente de los INPC", f'=IF(AND({ok},{C("HayAct")}),{C("Rec")}/{C("Ant")},"")', "0.000000",
         "INPC del paso 5 entre INPC del paso 4."),
        ("7. Factor de actualización", f'=IF({ok},{C("FactorEnt")}/10000,"")', FMT_FACTOR,
         '=IF(Redondeo="' + REDONDEO[1] + '","Redondeado","Truncado")&" al diezmilésimo; si el cociente es menor que 1, el factor es 1 (CFF 17-A)."'),
        ("8. Monto actualizado", f'=IF({ok},{C("ActCent")}/100,"")', FMT_PESOS_CERO, "Monto por el factor, a centavos."),
        ("9. Meses o fracción de mora", f'=IF({ok},{C("Transc")},"")', "0",
         "Desde el día siguiente a la fecha límite; cada mes o fracción cuenta (CFF 21)."),
        ("10. Meses con recargos", f'=IF({ok},{C("MesesRec")},"")', "0", "Hasta cinco años: 60 meses (CFF 21)."),
        ("11. Suma de las tasas mensuales", f'=IF({ok},{C("SumaCent")}/100,"")', FMT_PCT2,
         "La tasa de cada mes según su año (tabla de abajo y hoja «Detalle de recargos»)."),
        ("12. Recargos", f'=IF({ok},{C("RecCent")}/100,"")', FMT_PESOS_CERO, "Monto actualizado por la suma de tasas."),
    ]
    for i, (et, fx, fmt, txt) in enumerate(pasos):
        r = 13 + i
        pon(cal, f"B{r}", et, "etiqueta")
        pon(cal, f"C{r}", fx, "formula_b", fmt)
        unir(cal, f"D{r}:E{r}", txt, "nota_c")
        alto(cal, r, 24)
    r = 13 + len(pasos) + 1  # 26
    unir(cal, f"B{r}:E{r}", "Tasas por año", "seccion")
    for col, t in zip("BCDE", ["Año", "Meses", "Tasa mensual", "Fuente"]):
        pon(cal, f"{col}{r + 1}", t, "encabezado" if col != "E" else "encabezado_izq")
    for k in range(6):
        rr = r + 2 + k
        y = f"(YEAR(FechaLimite+1)+{k})"
        hay = f"AND({ok},COUNTIFS(DetAnio,{y},'Detalle de recargos'!$B$6:$B${fin_det},\">0\")>0)"
        pon(cal, f"B{rr}", f'=IF({hay},{y},"")', "formula_c", "0")
        pon(cal, f"C{rr}", f'=IF({hay},COUNTIFS(DetAnio,{y},\'Detalle de recargos\'!$B$6:$B${fin_det},">0"),"")', "formula_c", "0")
        pon(cal, f"D{rr}", f'=IF({hay},INDEX(\'Detalle de recargos\'!$F$6:$F${fin_det},MATCH({y},DetAnio,0)),"")', "formula_c", FMT_PCT2)
        pon(cal, f"E{rr}", f'=IF({hay},IF(ISNUMBER(MATCH({y},XAnio,0)),"Agregada por usted en «Captura»",'
                           f'INDEX(TFuente,MATCH({y},TAnio,0))),"")', "formula_texto")
        cal[f"E{rr}"].font = fuente(size=9)
        alto(cal, rr, 26)
    av = r + 9  # 35
    unir(cal, f"B{av}:E{av}", "Avisos", "seccion")
    avisos = [
        '=IF(AND(EsValido,FechaPago<=FechaLimite),"El pago se hace a más tardar en la fecha límite: no hay actualización ni recargos.","")',
        f'=IF(AND(EsValido,FechaPago>FechaLimite,NOT({C("HayAct")})),' + lit(
            "El pago se hace en el mismo mes en que vencía: no hay actualización, porque no se actualiza por fracciones "
            "de mes (CFF, artículo 17-A, primer párrafo). Sí hay recargos por la fracción de mes.") + ',"")',
        f'=IF(AND({ok},{C("HayAct")},{C("ClaveUsada")}<>{C("ClaveRec")}),"El INPC de "&{mes_de_clave("ClaveRec")}&' + lit(
            " no está en los datos. Si el INEGI todavía no lo publica, el artículo 17-A, segundo párrafo, manda usar el "
            "último publicado, que es el que se usó. Si ya se publicó, agréguelo en «Captura» y el resultado cambiará.")
        + ',"")',
        f'=IF(AND({ok},{C("HayAct")},{C("Rec")}<{C("Ant")}),' + lit(
            "El INPC más reciente es menor que el más antiguo: el factor es 1 (CFF, artículo 17-A, quinto párrafo).") + ',"")',
        f'=IF(AND({ok},{C("Transc")}>{MESES_MAX}),"Transcurrieron "&{C("Transc")}&' + lit(
            " meses o fracción; los recargos se causan hasta por cinco años (CFF, artículo 21, segundo párrafo): se "
            "cuentan los primeros 60 meses desde el vencimiento.") + ',"")',
    ]
    for k, fx in enumerate(avisos):
        unir(cal, f"B{av + 1 + k}:E{av + 1 + k}", fx, "aviso")
        alto(cal, av + 1 + k, 22)
    assert av + 1 + len(avisos) < A0, (av, A0)
    pie_visible(cal, A0 - 1, "B", "E")
    unir(cal, f"B{av + 1 + len(avisos)}:E{av + 1 + len(avisos)}",
         f'=IF(SUMPRODUCT(--(LEN(B{av + 1}:B{av + len(avisos)})>0))=0,"Sin avisos para este cálculo.","")', "nota_1")
    preparar(cal, TITULO, area=f"A1:F{A0 - 1}", ajustar_alto=True)
    proteger(cal)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
