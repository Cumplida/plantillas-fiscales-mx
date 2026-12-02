"""Genera plantillas/isr-sueldos-y-salarios.xlsx: retención del ISR de sueldos (LISR 96) con el subsidio para el empleo.

    python3 generar/isr-sueldos-y-salarios.py

Tarifas del Anexo 8 de la RMF para 2026 (diaria, de 7, 10 y 15 días y mensual) y subsidio para el empleo de 2026, tal cual
de datos-fiscales-mx (https://github.com/Cumplida/datos-fiscales-mx), con su liga al DOF. Mismo cálculo que la
biblioteca calculadoras-de-nomina-mx (https://github.com/Cumplida/calculadoras-de-nomina-mx), cuyos casos prueban esta
plantilla. Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_PESOS_CERO, MESES, PAPEL, alto, alto_para, anchos, cargar_json, enlazar, fuente, guardar,
                   hoja_leame, libro, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo, unir, validar_lista,
                   validar_numero)

ARCHIVO = "isr-sueldos-y-salarios.xlsx"
TITULO = "ISR de sueldos y salarios"
EJERCICIO = 2026
FILAS = 40
INICIO = 9  # primera fila de captura
# Orden de los periodos (clave 1 a 5) y sus días; el nombre de la tarifa en datos-fiscales-mx.
PERIODOS = [("Diario", 1, "diaria"), ("Semanal", 7, "semanal"), ("Decenal", 10, "decenal"), ("Quincenal", 15, "quincenal"),
            ("Mensual", 0, "mensual")]
SI_NO = ["No", "Sí"]
# Ejemplo inventado: (referencia, periodo, mes, ingreso, sólo salario mínimo)
EJEMPLO = [
    ("Ejemplo A", "Mensual", 11, 10000, "No"),
    ("Ejemplo B", "Mensual", 11, 15000, "No"),
    ("Ejemplo C", "Mensual", 1, 8000, "No"),
    ("Ejemplo D", "Quincenal", 11, 5000, "No"),
    ("Ejemplo E", "Semanal", 6, 2000, "No"),
    ("Ejemplo F", "Decenal", 9, 3500, "No"),
    ("Ejemplo G", "Diario", 3, 300, "No"),
    ("Ejemplo H", "Mensual", 4, 9451.20, "Sí"),
]
URL_LISR96 = "https://cumplida.com/biblioteca/ley/lisr/96?fecha=2026-12-01"
URL_RMF = "https://cumplida.com/biblioteca/ley/rmf/3.12.2?fecha=2026-12-01"


def construir():
    tarifas = cargar_json("tarifas-isr.json")
    subsidio = cargar_json("subsidio-para-el-empleo.json")
    url_anexo = next(r["url"] for r in tarifas["registros"] if r["ejercicio"] == EJERCICIO)
    url_sub = subsidio["registros"][0]["url"]
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "Calcule la retención del ISR de cada pago de sueldo, mensual, quincenal, decenal, semanal o diario, con la tarifa "
        "de 2026 y el subsidio para el empleo, y vea cada paso con su fundamento.",
        "Para cada pago que capture, busca el renglón de la tarifa de su periodo (Anexo 8 de la RMF para 2026), calcula el "
        "impuesto marginal sobre el excedente del límite inferior y le suma la cuota fija; resta el subsidio para el empleo "
        "del decreto vigente (la UMA mensual por 15.02 %, o 15.59 % en enero de 2026, para quien en el mes gana hasta "
        "11,492.66 pesos; en periodos menores a un mes, esa cantidad entre 30.4 por los días del periodo) y da el ISR a "
        "retener y, si el subsidio excede al impuesto, la diferencia que no se entrega. La hoja «Paso a paso» desglosa el "
        "renglón que usted elija.",
        [
            "En la hoja «Captura», escriba un renglón por pago: el periodo, el mes en que se paga y el ingreso gravado del "
            "periodo (sueldo y percepciones gravadas, sin lo exento).",
            "Marque «Sí» en la última columna sólo si la persona percibe únicamente el salario mínimo: el artículo 96 dice "
            "que entonces no se retiene.",
            "Lea la retención en «Cálculo» y, para ver un renglón paso a paso con su fundamento, escriba su número en "
            "«Paso a paso».",
        ],
        [
            ("LISR, artículo 96, texto vigente desde el 1 de enero de 2014 (DOF del 11 de diciembre de 2013): retención "
             "mensual sobre la totalidad de los ingresos del mes con la tarifa; no se retiene a quien en el mes únicamente "
             "percibe un salario mínimo general.", URL_LISR96),
            ("RMF para 2026, regla 3.12.2: cuando el cálculo deba hacerse por periodos, se aplican las tarifas "
             "correspondientes del Anexo 8.", URL_RMF),
            ("Anexo 8 de la RMF para 2026, rubro B (DOF del 28 de diciembre de 2025): tarifas para pagos de 1, 7, 10 y 15 "
             "días y mensual, correspondientes a 2026.", url_anexo),
            ("Decreto que otorga el subsidio para el empleo, artículo Segundo y artículo Segundo transitorio, texto vigente "
             "desde el 1 de enero de 2026 (DOF del 31 de diciembre de 2025): 15.02 % de la UMA mensual (15.59 % en enero "
             "de 2026), tope de 11,492.66 pesos de ingreso mensual, periodos menores a un mes entre 30.4 por los días, "
             "sin exceder la cantidad mensual; lo que exceda al impuesto no se entrega.", url_sub),
        ],
        [
            "Sólo 2026. La tarifa del Anexo 8 y el subsidio para el empleo de 2027 todavía no se publican en el DOF: no se "
            "suponen.",
            "Escriba el ingreso ya gravado: la plantilla no separa la parte exenta de cada percepción (aguinaldo, prima "
            "vacacional, PTU, horas extra) ni descuenta el impuesto local a los salarios.",
            "Para un pago semanal, decenal o quincenal, el tope del subsidio se mide con el ingreso del periodo llevado a "
            "mes (entre los días, por 30.4); el decreto mide el ingreso del mes de calendario, así que el ajuste fino se "
            "hace con el total del mes.",
            "No hace el ajuste mensual de los pagos del mes, el cálculo anual del artículo 97, ni la retención de los pagos "
            "por separación (artículo 95).",
        ],
        [
            ("Captura", f"Hasta {FILAS} pagos: referencia, periodo, mes, ingreso gravado y si sólo percibe el salario mínimo."),
            ("Cálculo", "Un renglón por pago: tarifa, impuesto, subsidio, ISR a retener y subsidio no entregado; totales."),
            ("Paso a paso", "El renglón que usted elija, paso por paso, con el artículo de cada paso."),
            ("Datos", "Las cinco tarifas del Anexo 8 de 2026 y el subsidio de enero y de febrero a diciembre, con su liga al DOF."),
        ],
        "Cumplida descarga del SAT los CFDI de nómina de los clientes del despacho y los cruza con lo retenido y lo "
        "declarado cada mes. Conózcala en cumplida.com/herramientas.",
        datos_fuente="Las tarifas y el subsidio vienen de datos-fiscales-mx de Cumplida (github.com/Cumplida/datos-fiscales-mx), "
                     "leídos del DOF. Los casos de prueba son los de calculadoras-de-nomina-mx "
                     "(github.com/Cumplida/calculadoras-de-nomina-mx).",
    )
    cap = wb.create_sheet("Captura")
    cal = wb.create_sheet("Cálculo")
    pap = wb.create_sheet("Paso a paso")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    anchos(dat, {"A": 12, "B": 7, "C": 9, "D": 13, "E": 13, "F": 12, "G": 9, "H": 3, "I": 12, "J": 9, "K": 9, "L": 12,
                 "M": 13, "N": 12, "O": 40})
    unir(dat, "A1:G1", f"Tarifas del ISR de {EJERCICIO} (Anexo 8 de la RMF, rubro B)", "seccion")
    unir(dat, "A2:G2", f"Fuente: DOF del 28 de diciembre de 2025. Copiadas de datos-fiscales-mx (consulta del "
                       f"{tarifas['fecha_de_consulta']}).", "nota")
    alto(dat, 2, 26)
    for col, t in zip("ABCDEFG", ["Periodo", "Clave", "Renglón", "Límite inferior", "Límite superior", "Cuota fija", "%"]):
        pon(dat, f"{col}4", t, "encabezado")
    f = 5
    for clave, (nom, _dias, tarifa) in enumerate(PERIODOS, 1):
        filas = sorted((r for r in tarifas["registros"] if r["ejercicio"] == EJERCICIO and r["tarifa"] == tarifa),
                       key=lambda r: r["renglon"])
        assert len(filas) == 11, (tarifa, len(filas))
        for r in filas:
            pon(dat, f"A{f}", nom, "dato")
            pon(dat, f"B{f}", clave, "dato", "0")
            pon(dat, f"C{f}", r["renglon"], "dato", "0")
            pon(dat, f"D{f}", float(r["limite_inferior_mxn"]), "dato", FMT_PESOS_CERO)
            pon(dat, f"E{f}", float(r["limite_superior_mxn"]) if r["limite_superior_mxn"] else "En adelante", "dato",
                FMT_PESOS_CERO)
            pon(dat, f"F{f}", float(r["cuota_fija_mxn"]), "dato", FMT_PESOS_CERO)
            pon(dat, f"G{f}", float(r["tasa_excedente_pct"]), "dato", "0.00")
            f += 1
    fin_t = f - 1
    nombre(wb, "TClave", f"Datos!$B$5:$B${fin_t}")
    nombre(wb, "TRen", f"Datos!$C$5:$C${fin_t}")
    nombre(wb, "TLI", f"Datos!$D$5:$D${fin_t}")
    nombre(wb, "TCF", f"Datos!$F$5:$F${fin_t}")
    nombre(wb, "TPct", f"Datos!$G$5:$G${fin_t}")
    # Periodos
    unir(dat, "I1:L1", "Periodos", "seccion")
    for col, t in zip("IJ", ["Periodo", "Días"]):
        pon(dat, f"{col}4", t, "encabezado")
    for k, (nom, dias, _t) in enumerate(PERIODOS):
        pon(dat, f"I{5 + k}", nom, "dato")
        pon(dat, f"J{5 + k}", dias, "dato", '0;-0;"mes"')
    nombre(wb, "PerNombre", f"Datos!$I$5:$I${4 + len(PERIODOS)}")
    nombre(wb, "PerDias", f"Datos!$J$5:$J${4 + len(PERIODOS)}")
    # Subsidio
    s0 = 13
    unir(dat, f"I{s0}:O{s0}", f"Subsidio para el empleo de {EJERCICIO}", "seccion")
    unir(dat, f"I{s0 + 1}:O{s0 + 1}", "Decreto que otorga el subsidio para el empleo, artículo Segundo y Segundo transitorio "
                                      "(DOF del 31 de diciembre de 2025). Mensual = UMA mensual × porcentaje.", "nota")
    alto(dat, s0 + 1, 26)
    for col, t in zip("IJKLMNO", ["Desde el mes", "Hasta", "%", "UMA mensual", "Tope mensual", "Mensual", "Fuente"]):
        pon(dat, f"{col}{s0 + 3}", t, "encabezado")
    for k, r in enumerate(subsidio["registros"]):
        fila = s0 + 4 + k
        pon(dat, f"I{fila}", int(r["vigente_desde"][5:7]), "dato", "0")
        pon(dat, f"J{fila}", int(r["vigente_hasta"][5:7]), "dato", "0")
        pon(dat, f"K{fila}", float(r["porcentaje_de_la_uma_mensual"]), "dato", "0.00")
        pon(dat, f"L{fila}", float(r["uma_mensual_mxn"]), "dato", FMT_PESOS_CERO)
        pon(dat, f"M{fila}", float(r["ingreso_mensual_maximo_mxn"]), "dato", FMT_PESOS_CERO)
        pon(dat, f"N{fila}", f"=ROUND(L{fila}*K{fila}/100,2)", "formula", FMT_PESOS_CERO)
        c = pon(dat, f"O{fila}", f"Decreto, DOF del {r['fecha_de_publicacion']} · UMA {r['uma_del_anio']}", "dato")
        enlazar(c, r["url"])
    fin_s = s0 + 3 + len(subsidio["registros"])
    nombre(wb, "SMes", f"Datos!$I${s0 + 4}:$I${fin_s}")
    nombre(wb, "SPct", f"Datos!$K${s0 + 4}:$K${fin_s}")
    nombre(wb, "SUma", f"Datos!$L${s0 + 4}:$L${fin_s}")
    nombre(wb, "STope", f"Datos!$M${s0 + 4}:$M${fin_s}")
    preparar(dat, TITULO, area=f"A1:O{fin_t}", filas_titulo="4:4", congelar="A5", horizontal=True)
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 6, "C": 30, "D": 13, "E": 12, "F": 16, "G": 13, "H": 2})
    unir(cap, "B2:G2", TITULO, "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:G3", f"Ejercicio {EJERCICIO}. Llene las celdas color crema; el resultado está en «Cálculo».", "subtitulo")
    unir(cap, "B5:G5", "Pagos de sueldo", "seccion")
    unir(cap, "B6:G6", "Ingreso gravado: sueldo y percepciones gravadas del periodo, sin la parte exenta. Mes de pago: "
                       "el subsidio de enero de 2026 es distinto al de febrero a diciembre. Datos de ejemplo inventados: "
                       "bórrelos y escriba los suyos.", "nota")
    alto(cap, 6, 38)
    for col, t in zip("BCDEFG", ["Núm.", "Referencia (opcional)", "Periodo", "Mes de pago", "Ingreso gravado del periodo",
                                 "¿Sólo salario mínimo?"]):
        pon(cap, f"{col}8", t, "encabezado")
    alto(cap, 8, 32)
    for k in range(FILAS):
        r = INICIO + k
        ej = EJEMPLO[k] if k < len(EJEMPLO) else (None, None, None, None, None)
        pon(cap, f"B{r}", k + 1, "formula_c", "0")
        pon(cap, f"C{r}", ej[0], "entrada_texto")
        pon(cap, f"D{r}", ej[1], "entrada")
        pon(cap, f"E{r}", ej[2], "entrada", "0")
        pon(cap, f"F{r}", ej[3], "entrada", FMT_PESOS_CERO)
        pon(cap, f"G{r}", ej[4], "entrada")
    fin_c = INICIO + FILAS - 1
    validar_lista(cap, f"D{INICIO}:D{fin_c}", [p[0] for p in PERIODOS][::-1], titulo="Periodo",
                  mensaje="Mensual, quincenal (15 días), decenal (10), semanal (7) o diario.")
    validar_numero(cap, f"E{INICIO}:E{fin_c}", 1, 12, entero=True, titulo="Mes de pago", mensaje="Mes del pago, de 1 a 12.")
    validar_numero(cap, f"F{INICIO}:F{fin_c}", 0, 999999999, titulo="Ingreso", mensaje="Pesos del periodo, de 0 en adelante.")
    validar_lista(cap, f"G{INICIO}:G{fin_c}", SI_NO, titulo="Salario mínimo",
                  mensaje="«Sí» sólo si percibe únicamente el salario mínimo (no se retiene).")
    pie_visible(cap, fin_c + 2, "B", "G")
    preparar(cap, TITULO, area=f"A1:H{fin_c + 2}", filas_titulo="8:8", congelar="A9")
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Cálculo
    cols = ["Núm.", "Referencia", "Periodo", "Ingreso", "Renglón", "Límite inferior", "Excedente", "%",
            "Impuesto marginal", "Cuota fija", "ISR según tarifa", "Ingreso del mes", "Subsidio", "ISR a retener",
            "Subsidio no entregado", "Clave", "Días", "Fila de subsidio", "Aviso"]
    letras = "BCDEFGHIJKLMNOPQRST"
    anchos(cal, dict(zip(letras, [5, 18, 10, 12, 8, 12, 11, 6, 11, 10, 11, 12, 10, 12, 11, 6, 5, 8, 34])) | {"A": 2, "U": 2})
    unir(cal, "B2:O2", f"Retención del ISR de sueldos, {EJERCICIO}", "titulo")
    alto(cal, 2, 30)
    unir(cal, "B3:O3", "ISR según tarifa del Anexo 8 menos subsidio para el empleo (LISR 96; regla 3.12.2; decreto del "
                       "subsidio). Las columnas Q a S son auxiliares.", "subtitulo")
    for col, t in zip(letras, cols):
        pon(cal, f"{col}8", t, "encabezado")
    alto(cal, 8, 32)
    for k in range(FILAS):
        r, rc = INICIO + k, INICIO + k
        ok = f'AND(ISNUMBER(Captura!F{rc}),ISNUMBER(MATCH(Captura!D{rc},PerNombre,0)),ISNUMBER(Captura!E{rc}))'
        q, rr, s = f"Q{r}", f"R{r}", f"S{r}"
        sm = f'Captura!G{rc}="Sí"'
        pon(cal, f"B{r}", k + 1, "formula_c", "0")
        pon(cal, f"C{r}", f'=IF(Captura!C{rc}="","",Captura!C{rc})', "formula_texto")
        pon(cal, f"D{r}", f'=IF({ok},Captura!D{rc},"")', "formula")
        pon(cal, f"E{r}", f'=IF({ok},ROUND(Captura!F{rc},2),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"F{r}", f'=IF(AND({ok},NOT({sm})),SUMPRODUCT((TClave={q})*(TLI<=E{r})),"")', "formula_c", '0;-0;"–"')
        val = f"AND({ok},NOT({sm}),N(F{r})>0)"
        pon(cal, f"G{r}", f'=IF({val},SUMIFS(TLI,TClave,{q},TRen,F{r}),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"H{r}", f'=IF({val},E{r}-G{r},"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"I{r}", f'=IF({val},SUMIFS(TPct,TClave,{q},TRen,F{r}),"")', "formula", "0.00")
        pon(cal, f"J{r}", f'=IF({val},ROUND(H{r}*I{r}/100,2),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"K{r}", f'=IF({val},SUMIFS(TCF,TClave,{q},TRen,F{r}),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"L{r}", f'=IF({ok},IF({val},J{r}+K{r},0),"")', "formula_b", FMT_PESOS_CERO)
        pon(cal, f"M{r}", f'=IF(AND({ok},NOT({sm})),IF({rr}=0,E{r},ROUND(E{r}/{rr}*30.4,2)),"")', "formula", FMT_PESOS_CERO)
        exacto = f"INDEX(SUma,{s})*INDEX(SPct,{s})/100"
        monto = f"IF({rr}=0,ROUND({exacto},2),MIN(ROUND({exacto}*{rr}/30.4,2),ROUND({exacto},2)))"
        pon(cal, f"N{r}", f'=IF(AND({ok},NOT({sm})),IF(M{r}<=INDEX(STope,{s}),{monto},0),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"O{r}", f'=IF({ok},IF({sm},0,MAX(0,L{r}-N{r})),"")', "total", FMT_PESOS_CERO)
        pon(cal, f"P{r}", f'=IF(AND({ok},NOT({sm})),MAX(0,N{r}-L{r}),"")', "formula", FMT_PESOS_CERO)
        pon(cal, f"Q{r}", f'=IF({ok},MATCH(Captura!D{rc},PerNombre,0),0)', "formula_c", "0")
        pon(cal, f"R{r}", f'=IF({ok},INDEX(PerDias,Q{r}),0)', "formula_c", "0")
        pon(cal, f"S{r}", f'=IF({ok},MATCH(Captura!E{rc},SMes,1),1)', "formula_c", "0")
        pon(cal, f"T{r}", f'=IF(AND(Captura!F{rc}<>"",NOT({ok})),"Falta el periodo, el mes o el ingreso",'
                          f'IF(AND({ok},{sm}),"Sólo salario mínimo: no se retiene (LISR 96)",'
                          f'IF(AND({ok},N(P{r})>0),"El subsidio excede al impuesto: la diferencia no se entrega","")))',
            "formula_texto")
        cal[f"T{r}"].font = fuente(size=8)
    fin = INICIO + FILAS - 1
    pon(cal, f"D{fin + 1}", "Totales", "total_etiqueta")
    for col in "ELNOP":
        pon(cal, f"{col}{fin + 1}", f"=SUM({col}{INICIO}:{col}{fin})", "total", FMT_PESOS_CERO)
    semaforo(cal, f"O{INICIO}:O{fin}", [(f'AND(ISNUMBER(O{INICIO}),O{INICIO}=0,ISNUMBER(L{INICIO}))', "neutro")])
    for col in "QRS":
        for rr_ in range(INICIO, fin + 1):
            cal[f"{col}{rr_}"].font = fuente(size=8, color="67645C")
    pie_visible(cal, fin + 3, "B", "O")
    # Resumen arriba
    unir(cal, "B5:D5", "Pagos calculados", "kpi_etiqueta")
    unir(cal, "B6:D6", f'=COUNT(O{INICIO}:O{fin})', "kpi")
    unir(cal, "F5:H5", "ISR según tarifa", "kpi_etiqueta")
    unir(cal, "F6:H6", f"=L{fin + 1}", "kpi", FMT_PESOS_CERO)
    unir(cal, "J5:L5", "Subsidio aplicado", "kpi_etiqueta")
    unir(cal, "J6:L6", f"=L{fin + 1}-O{fin + 1}", "kpi", FMT_PESOS_CERO)
    unir(cal, "N5:P5", "ISR a retener", "kpi_etiqueta")
    unir(cal, "N6:P6", f"=O{fin + 1}", "kpi", FMT_PESOS_CERO)
    alto(cal, 6, 34)
    preparar(cal, TITULO, area=f"A1:U{fin + 3}", filas_titulo="8:8", congelar="D9", horizontal=True)
    proteger(cal)

    # ------------------------------------------------------------------------------------------------ Paso a paso
    anchos(pap, {"A": 2, "B": 40, "C": 16, "D": 56, "E": 2})
    unir(pap, "B2:D2", "Paso a paso de un pago", "titulo")
    alto(pap, 2, 30)
    pon(pap, "B4", "Número de renglón de la captura", "etiqueta_b")
    pon(pap, "C4", 1, "entrada", "0")
    validar_numero(pap, "C4", 1, FILAS, entero=True, titulo="Renglón", mensaje=f"Del 1 al {FILAS}, como en «Captura».")
    fila = f"(C4+{INICIO - 1})"

    def de(col):
        return f"INDEX(Cálculo!${col}$1:${col}${fin},{fila})"

    meses = ",".join('"' + m + '"' for m in MESES)
    pon(pap, "D4", f'=IF(ISNUMBER({de("O")}),{de("C")}&" · "&{de("D")}&" · "&CHOOSE(INDEX(Captura!$E$1:$E${fin},{fila}),{meses}),'
                   '"Ese renglón no tiene un pago completo en «Captura».")', "nota_c")
    alto(pap, 4, 22)
    for col, t in zip("BCD", ["Paso", "Importe", "De dónde sale"]):
        pon(pap, f"{col}6", t, "encabezado" if col == "C" else "encabezado_izq")
    pasos = [
        ("1. Ingreso gravado del periodo", de("E"), FMT_PESOS_CERO, "LISR 96: la retención se calcula sobre los ingresos del periodo; usted escribe sólo la parte gravada."),
        ("2. Renglón de la tarifa", de("F"), "0", f'="Tarifa "&IF({de("D")}="Mensual","mensual",IF({de("D")}="Diario","diaria","de "&{de("R")}&" días"))&" de {EJERCICIO} (Anexo 8, rubro B; regla 3.12.2)."'),
        ("3. Límite inferior", de("G"), FMT_PESOS_CERO, "Del renglón en que cae el ingreso (Anexo 8)."),
        ("4. Excedente sobre el límite inferior", de("H"), FMT_PESOS_CERO, "Paso 1 menos paso 3."),
        ("5. Por ciento sobre el excedente", de("I"), '0.00" %"', "Del mismo renglón (Anexo 8)."),
        ("6. Impuesto marginal", de("J"), FMT_PESOS_CERO, "Paso 4 por paso 5, a centavos."),
        ("7. Cuota fija", de("K"), FMT_PESOS_CERO, "Del mismo renglón (Anexo 8)."),
        ("8. ISR según tarifa", de("L"), FMT_PESOS_CERO, "Paso 6 más paso 7 (LISR 96)."),
        ("9. Ingreso del mes para el tope del subsidio", de("M"), FMT_PESOS_CERO, f'=IF({de("R")}=0,"El ingreso mensual.","Ingreso entre "&{de("R")}&" días por 30.4: estimación del mes (el decreto mide el mes de calendario).")'),
        ("10. Subsidio para el empleo", de("N"), FMT_PESOS_CERO, f'=IF(N({de("N")})=0,"Sin subsidio: el ingreso del mes excede de 11,492.66 pesos (decreto, artículo Segundo).","UMA mensual por "&INDEX(SPct,{de("S")})&" %"&IF({de("R")}=0,"",", entre 30.4 por "&{de("R")}&" días")&" (decreto, artículo Segundo"&IF({de("S")}=1," y Segundo transitorio: enero de 2026","")&").")'),
        ("11. ISR a retener", de("O"), FMT_PESOS_CERO, "Paso 8 menos paso 10, sin bajar de cero (LISR 96; decreto, artículo Segundo)."),
        ("12. Subsidio no entregado", de("P"), FMT_PESOS_CERO, "Lo que el subsidio excede al impuesto: no se entrega ni se aplica después."),
    ]
    for i, (et, fx, fmt, txt) in enumerate(pasos):
        r = 7 + i
        pon(pap, f"B{r}", et, "etiqueta")
        pon(pap, f"C{r}", f'=IF(ISNUMBER({de("O")}),IF(ISNUMBER({fx}),{fx},""),"")', "formula_b", fmt)
        pon(pap, f"D{r}", txt, "nota_c")
        alto_para(pap, r, txt if not txt.startswith("=") else "x" * 110, 56, tam=9, minimo=22)
    r = 7 + len(pasos) + 1
    unir(pap, f"B{r}:D{r}", f'=IF(INDEX(Captura!$G$1:$G${fin},{fila})="Sí","La persona percibe únicamente el salario mínimo: '
                             f'no se retiene (LISR, artículo 96, primer párrafo).","")', "aviso")
    unir(pap, f"B{r + 1}:D{r + 1}", "Cálculo con los datos que usted escribe; no sustituye la revisión de su contador.", "nota")
    c = pon(pap, f"B{r + 2}", "LISR, artículo 96", "texto_1")
    enlazar(c, URL_LISR96)
    c = pon(pap, f"C{r + 2}", "Anexo 8", "texto_1")
    enlazar(c, url_anexo)
    c = pon(pap, f"D{r + 2}", "Decreto del subsidio para el empleo", "texto_1")
    enlazar(c, url_sub)
    pie_visible(pap, r + 4, "B", "D")
    preparar(pap, TITULO, area=f"A1:E{r + 4}", ajustar_alto=True)
    proteger(pap)
    for ws in (cap, pap):
        ws.sheet_properties.tabColor = "C9B98F"
    _ = (AZUL, PAPEL, relleno)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
