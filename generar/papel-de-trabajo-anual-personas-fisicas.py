"""Genera plantillas/papel-de-trabajo-anual-personas-fisicas.xlsx: declaración anual de una persona física (LISR 152),
ejercicio 2026, y el cálculo anual del RESICO de personas físicas (LISR 113-F) aparte.

    python3 generar/papel-de-trabajo-anual-personas-fisicas.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FECHA_LECTURA, FMT_PESOS, FMT_PESOS_ENTEROS, alto, anchos, cargar_json, enlazar, fuente,  # noqa: E402
                   guardar, hoja_leame, libro, lit, nombre, pie_visible, pon, preparar, proteger, semaforo, unir,
                   validar_lista, validar_numero)
from openpyxl.styles import Border, Side  # noqa: E402

ARCHIVO = "papel-de-trabajo-anual-personas-fisicas.xlsx"
TITULO = "Papel de trabajo de la anual de personas físicas"
EJERCICIO = 2026
FECHA_LEY = "2026-12-31"
SI_NO = ["Sí", "No"]
# Decreto que compila diversos beneficios fiscales (DOF del 26 de diciembre de 2013), artículo 1.10, leído en la biblioteca.
COLEGIATURAS = [("Preescolar", 14200), ("Primaria", 12900), ("Secundaria", 19900), ("Profesional técnico", 17100),
                ("Bachillerato o su equivalente", 24500)]
TOPE_185 = 152000  # LISR 185, fr. I
FACTOR_DIV = 1.4286  # LISR 140, primer párrafo
LINEA = Border(bottom=Side(style="thin", color=AZUL))
N_ALUMNOS = 5


def ley(ref):
    ley_, art = ref.split()
    return f"https://cumplida.com/biblioteca/ley/{ley_.lower()}/{art}?fecha={FECHA_LEY}"


# (nombre, etiqueta, fundamento, ejemplo, tipo) — tipo: pesos, sino, texto. Secciones con nombre None.
CAPTURA = [
    (None, "A. Sueldos y salarios (Capítulo I)", None, None, None),
    ("SueGravados", "Ingresos gravados del ejercicio (de las constancias de sueldos)", "LISR 94 y 152", 480000, "pesos"),
    ("SueExentos", "Ingresos exentos del ejercicio (cuentan para el tope del 15 %)", "LISR 93; 151, último párr.", 25000, "pesos"),
    ("SueRetenido", "ISR retenido por los patrones", "LISR 96; 152, fr. I", 78500, "pesos"),
    (None, "B. Actividades empresariales y profesionales (Capítulo II, Sección I)", None, None, None),
    ("EmpIngresos", "Ingresos acumulables del ejercicio", "LISR 109", 620000, "pesos"),
    ("EmpDeducciones", "Deducciones autorizadas del ejercicio", "LISR 109", 210000, "pesos"),
    ("EmpPTU", "PTU pagada en el ejercicio", "LISR 109", None, "pesos"),
    ("EmpPerdidas", "Pérdidas fiscales de ejercicios anteriores pendientes, ya actualizadas", "LISR 109, fr. I", None, "pesos"),
    ("EmpPagos", "Pagos provisionales efectuados", "LISR 106; 152, fr. I", 61000, "pesos"),
    ("EmpRetenido", "ISR que le retuvieron personas morales (10 %)", "LISR 106; 152, fr. I", 32000, "pesos"),
    (None, "C. Arrendamiento de inmuebles (Capítulo III)", None, None, None),
    ("ArrIngresos", "Ingresos cobrados en el ejercicio", "LISR 114", 216000, "pesos"),
    ("ArrOpcion", "¿Opta por la deducción del 35 % de los ingresos?", "LISR 115, penúltimo párr.", "Sí", "sino"),
    ("ArrPredial", "Impuesto predial del ejercicio de los inmuebles", "LISR 115, fr. I", 6800, "pesos"),
    ("ArrReales", "Si no opta: las demás deducciones de las fracciones I a VI (sin el predial)", "LISR 115, fr. I a VI", None, "pesos"),
    ("ArrPagos", "Pagos provisionales efectuados", "LISR 116; 152, fr. I", 9500, "pesos"),
    ("ArrRetenido", "ISR que le retuvieron personas morales (10 %)", "LISR 116; 152, fr. I", None, "pesos"),
    (None, "D. Intereses (Capítulo VI), según las constancias", None, None, None),
    ("IntReales", "Intereses reales del ejercicio", "LISR 134", 4200, "pesos"),
    ("IntPerdida", "Pérdida por intereses del ejercicio (ajuste mayor que los intereses)", "LISR 134, 5o. párr.", None, "pesos"),
    ("IntRetenido", "ISR retenido por intereses", "LISR 135; 152, fr. I", 1100, "pesos"),
    (None, "E. Dividendos (Capítulo VIII)", None, None, None),
    ("DivPercibidos", "Dividendos o utilidades percibidos (sin restar la retención del 10 %)", "LISR 140, 1er. párr.", 50000, "pesos"),
    ("DivAcredita", "¿Acumula el ISR que pagó la sociedad para acreditarlo (con su constancia)?", "LISR 140, 1er. párr.", "Sí", "sino"),
    (None, "F. Para los topes", None, None, None),
    ("OtrosExentos", "Otros ingresos por los que no se paga el impuesto, que usted cuente en el 15 %", "LISR 151, último párr.", None, "pesos"),
    ("IngAnterior", "Ingresos acumulables del ejercicio anterior, antes de deducciones personales", "LISR 151, fr. III", 1150000, "pesos"),
    (None, "G. Deducciones personales (LISR 151), pagadas en el ejercicio", None, None, None),
    ("DpMedicos", "Honorarios médicos, dentales, de psicología y nutrición, y gastos hospitalarios", "LISR 151, fr. I", 38000, "pesos"),
    ("DpIncapacidad", "Gastos por incapacidad o discapacidad con certificado (sin tope global)", "LISR 151, fr. I, 2o. párr.", None, "pesos"),
    ("DpFunerales", "Gastos de funerales", "LISR 151, fr. II", None, "pesos"),
    ("DpDonativos", "Donativos a donatarias autorizadas y entidades del artículo 82", "LISR 151, fr. III", 5000, "pesos"),
    ("DpDonGob", "Donativos a la Federación, entidades federativas, municipios y sus organismos", "LISR 151, fr. III", None, "pesos"),
    ("DpHipotecarios", "Intereses reales de créditos hipotecarios (de la constancia del banco)", "LISR 151, fr. IV", 22000, "pesos"),
    ("DpRetiro", "Aportaciones complementarias y voluntarias de retiro (su propio tope)", "LISR 151, fr. V", 30000, "pesos"),
    ("DpGMM", "Primas de seguros de gastos médicos", "LISR 151, fr. VI", 18500, "pesos"),
    ("DpTransporte", "Transportación escolar obligatoria", "LISR 151, fr. VII", None, "pesos"),
    ("DpImpLocal", "Impuesto local sobre salarios (tasa no mayor del 5 %)", "LISR 151, fr. VIII", None, "pesos"),
    ("Dp185", "Depósitos en cuentas especiales para el ahorro y primas de planes de retiro", "LISR 185", None, "pesos"),
]
ALUMNOS = [("Alumno 1 (ejemplo)", "Primaria", 45000), ("Alumno 2 (ejemplo)", "Secundaria", 52000)]
RESICO_EJ = (1450000, 21800, 2400)  # ingresos cobrados, ISR mensual pagado, ISR retenido


def construir():
    tarifas = cargar_json("tarifas-isr.json")
    anual = [t for t in tarifas["registros"] if t["tarifa"] == "anual" and t["ejercicio"] == EJERCICIO]
    uma = next(u for u in cargar_json("uma.json")["registros"] if u["anio"] == EJERCICIO)
    resico = [t for t in cargar_json("tarifa-resico-personas-fisicas-anual.json")["registros"] if t["ejercicio"] == EJERCICIO]
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "La anual de una persona física, ejercicio 2026 (se presenta en abril de 2027): sueldos, actividad empresarial y "
        "profesional, arrendamiento, intereses reales y dividendos; deducciones personales con su tope; tarifa del "
        "artículo 152, pagos provisionales y retenciones, y saldo a cargo o a favor. El RESICO, aparte.",
        "Suma los ingresos de cada capítulo después de sus deducciones (LISR 152): sueldos gravados, utilidad gravable de "
        "la actividad empresarial y profesional (LISR 109), arrendamiento con la deducción opcional del 35 % o con las "
        "reales (LISR 115), intereses reales (LISR 134) y dividendos con el ISR de la sociedad si se acredita (LISR 140). "
        "Resta las deducciones personales con el tope de cinco UMA anuales o el 15 % de los ingresos (LISR 151), las que "
        "van aparte (aportaciones de retiro, gastos por incapacidad, colegiaturas y cuentas especiales para el ahorro), "
        "aplica la tarifa anual de 2026 y acredita los pagos provisionales, las retenciones y el ISR de los dividendos. "
        "La hoja «RESICO» calcula el impuesto anual del artículo 113-F para quien tributa en ese régimen.",
        [
            "En «Captura», escriba los ingresos, deducciones, pagos y retenciones de cada capítulo (de sus constancias y "
            "declaraciones), las deducciones personales y las colegiaturas.",
            "En «Resultado» está el cálculo con la tarifa del artículo 152 y el saldo a cargo o a favor, listo para "
            "imprimir y firmar.",
            "Si el contribuyente tributa en el RESICO, use la hoja «RESICO» para su anual del artículo 113-F.",
        ],
        [
            ("LISR 152, vigente al 31 de diciembre de 2026: suma de capítulos, deducciones del 151, tarifa anual, "
             "acreditamientos y devolución sólo de lo pagado o retenido. La tarifa se publicó como imagen: se toma del "
             "Anexo 8 de la RMF para 2026.", ley("LISR 152")),
            ("LISR 151: deducciones personales, sus requisitos y el tope de cinco UMA anuales o el 15 % del total de los "
             "ingresos, incluidos los exentos.", ley("LISR 151")),
            ("LISR 109 (utilidad gravable de actividades empresariales y profesionales), 106 (retención del 10 %) y 115 y "
             "116 (deducciones del arrendamiento, opción del 35 % y retención del 10 %).", ley("LISR 109")),
            ("LISR 134 y 135 (intereses reales, pérdida y retención) y 140 (dividendos: acumulación, factor de 1.4286 y "
             "acreditamiento).", ley("LISR 140")),
            ("Decreto de desindexación del salario mínimo (DOF del 27 de enero de 2016), artículo tercero transitorio: "
             "las menciones al salario mínimo como unidad de cuenta, base o medida para determinar la cuantía de las "
             "obligaciones y supuestos de las leyes se entienden referidas a la UMA. Por eso los topes de funerales "
             "(LISR 151, fr. II) y de aportaciones de retiro (fr. V), escritos en salarios mínimos elevados al año, se "
             "calculan con la UMA anual.", "https://dof.gob.mx/nota_to_doc.php?codnota=5423663"),
            ("LISR 185: cuentas especiales para el ahorro, hasta $152,000 en el año.", ley("LISR 185")),
            ("Decreto que compila diversos beneficios fiscales (DOF del 26 de diciembre de 2013), artículos 1.8 y 1.10: "
             "colegiaturas con su límite anual por nivel, fuera del tope del artículo 151.",
             "https://dof.gob.mx/nota_to_doc.php?codnota=5328028"),
            ("LISR 113-E y 113-F, en su texto vigente hasta el 31 de diciembre de 2026: RESICO de personas físicas, "
             "tabla anual sobre los ingresos cobrados sin deducción alguna.", ley("LISR 113-F")),
        ],
        [
            "Los topes usan la UMA anual vigente al 31 de diciembre del ejercicio (la ley no dice cuál: es el criterio de "
            "la plantilla). Funerales: hasta una UMA anual (LISR 151, fr. II). Aportaciones de retiro: hasta el 10 % de "
            "los ingresos acumulables sin exceder de cinco UMA anuales (fr. V). La ley los escribe en salarios mínimos "
            "generales del área geográfica elevados al año, pero el tercero transitorio del decreto de desindexación (DOF "
            "del 27 de enero de 2016) manda leer ese salario mínimo, usado como medida, como UMA; lo mismo vale para el "
            "límite de ingresos del dependiente de la fracción I, que usted revisa. Ambos topes se aplican al total "
            "capturado.",
            "Base del 15 % (LISR 151, último párrafo: «el total de los ingresos del contribuyente, incluyendo aquéllos por "
            "los que no se pague el impuesto»). La plantilla suma: sueldos gravados y exentos; los ingresos de la actividad "
            "empresarial y profesional antes de deducciones; las rentas cobradas antes de deducciones; los intereses "
            "reales (no los nominales); los dividendos percibidos y, si se acumula, el ISR que pagó la sociedad; y lo que "
            "usted escriba en «Otros ingresos» (por ejemplo, otros exentos o ingresos de capítulos que la plantilla no "
            "calcula, como enajenación de bienes, premios o ingresos del extranjero). Tomar los intereses reales y sumar el "
            "ISR de los dividendos es criterio de la plantilla, no texto de la ley: si usted sostiene otra base, ajústela "
            "con «Otros ingresos». El límite de los donativos se calcula con los ingresos del ejercicio anterior que usted "
            "escriba.",
            "Un resultado negativo del arrendamiento no se resta de otros capítulos. La pérdida por intereses se resta del "
            "arrendamiento y de los dividendos (no de sueldos ni de la actividad empresarial, LISR 134); lo que sobre queda "
            "para los cinco ejercicios siguientes y la plantilla no lo arrastra. Las pérdidas de la actividad empresarial "
            "se capturan ya actualizadas (LISR 109).",
            "El ISR que pagó la sociedad por los dividendos se acredita, pero si el impuesto resulta menor que lo "
            "acreditable sólo se devuelve o compensa lo efectivamente pagado o retenido (LISR 152).",
            "Usted decide qué es deducible y si cumple los requisitos (CFDI, medio de pago, parentesco, ingresos del "
            "dependiente): la plantilla aplica los topes. No calcula ganancias por enajenación, premios, ingresos del "
            "extranjero ni el subsidio para el empleo. Desde el 1 de enero de 2027 cambian varias reglas "
            "(cumplida.com/reforma-fiscal-2027): esta plantilla es para el ejercicio 2026.",
        ],
        [
            ("Captura", "Ingresos, deducciones, pagos y retenciones por capítulo; deducciones personales y colegiaturas."),
            ("Resultado", "Base gravable, ISR con la tarifa anual, acreditamientos y saldo, con firmas."),
            ("RESICO", "Anual del artículo 113-F para quien tributa en el RESICO de personas físicas."),
            ("Datos", "Tarifa anual de 2026, UMA, tabla del RESICO y límites de colegiaturas, con su fuente."),
        ],
        "Cumplida prepara la anual de cada cliente con sus constancias, CFDI y pagos descargados del SAT y le dice qué "
        "deducción personal no tiene comprobante o medio de pago válido. Conózcala en cumplida.com/herramientas.",
        datos_fuente=f"La tarifa anual, la UMA y la tabla del RESICO vienen de la biblioteca abierta "
                     f"datos-fiscales-mx de Cumplida, cotejados contra su publicación en el DOF. Los artículos se leyeron el "
                     f"{FECHA_LECTURA} en la Biblioteca fiscal de Cumplida, en su texto vigente al 31 de diciembre de 2026.",
    )
    cap = wb.create_sheet("Captura")
    res = wb.create_sheet("Resultado")
    rsc = wb.create_sheet("RESICO")
    dat = wb.create_sheet("Datos")

    # ================================================================================================ Datos
    anchos(dat, {"A": 2, "B": 34, "C": 16, "D": 16, "E": 16, "F": 12, "G": 2})
    unir(dat, "B2:F2", "Datos y su fuente", "titulo")
    alto(dat, 2, 30)
    pon(dat, "B4", f"Tarifa anual del ISR del ejercicio {EJERCICIO} (LISR 152)", "seccion")
    c = pon(dat, "B5", "Anexo 8 de la RMF para 2026 (DOF del 28 de diciembre de 2025)", "nota_1")
    enlazar(c, anual[0]["url"])
    for col, t in zip("BCDEF", ["Renglón", "Límite inferior", "Límite superior", "Cuota fija", "% excedente"]):
        pon(dat, f"{col}6", t, "encabezado")
    for i, t in enumerate(anual):
        r = 7 + i
        pon(dat, f"B{r}", t["renglon"], "dato", "0")
        pon(dat, f"C{r}", float(t["limite_inferior_mxn"]), "dato", FMT_PESOS)
        pon(dat, f"D{r}", float(t["limite_superior_mxn"]) if t["limite_superior_mxn"] else "En adelante", "dato", FMT_PESOS)
        pon(dat, f"E{r}", float(t["cuota_fija_mxn"]), "dato", FMT_PESOS)
        pon(dat, f"F{r}", float(t["tasa_excedente_pct"]) / 100, "dato", "0.00%")
    ft = 6 + len(anual)
    nombre(wb, "TarLI", f"Datos!$C$7:$C${ft}")
    nombre(wb, "TarCuota", f"Datos!$E$7:$E${ft}")
    nombre(wb, "TarPct", f"Datos!$F$7:$F${ft}")
    r = ft + 2
    pon(dat, f"B{r}", "Valores del ejercicio", "seccion")
    r += 1
    vals = [("UMA anual vigente al 31 de diciembre de 2026", float(uma["anual_mxn"]), "UMAAnual", uma["url"],
             f"INEGI, DOF del {uma['fecha_de_publicacion']}"),
            ("Factor para el ISR de los dividendos", FACTOR_DIV, "FactorDiv", ley("LISR 140"), "LISR 140, 1er. párr."),
            ("Tasa del artículo 9 para el ISR de los dividendos", 0.30, "TasaPM", ley("LISR 9"), "LISR 9 y 140"),
            ("Tope de las cuentas especiales para el ahorro", TOPE_185, "Tope185", ley("LISR 185"), "LISR 185, fr. I")]
    for et, v, nom, url, fu in vals:
        pon(dat, f"B{r}", et, "dato_texto")
        pon(dat, f"C{r}", v, "dato", "0.0000" if nom == "FactorDiv" else ("0%" if nom == "TasaPM" else FMT_PESOS))
        cc = pon(dat, f"D{r}", fu, "dato_texto")
        enlazar(cc, url)
        cc.font = fuente(size=8, color="1F4E99", underline="single")
        dat.merge_cells(f"D{r}:F{r}")
        nombre(wb, nom, f"Datos!$C${r}")
        alto(dat, r, 24)
        r += 1
    r += 1
    pon(dat, f"B{r}", "Colegiaturas: límite anual por alumno", "seccion")
    r += 1
    c = pon(dat, f"B{r}", "Decreto que compila diversos beneficios fiscales, art. 1.10 (DOF del 26 de diciembre de 2013)", "nota_1")
    enlazar(c, "https://dof.gob.mx/nota_to_doc.php?codnota=5328028")
    r += 1
    r0c = r
    for niv, tope in COLEGIATURAS:
        pon(dat, f"B{r}", niv, "dato")
        pon(dat, f"C{r}", tope, "dato", FMT_PESOS)
        r += 1
    nombre(wb, "ColNivel", f"Datos!$B${r0c}:$B${r - 1}")
    nombre(wb, "ColTope", f"Datos!$C${r0c}:$C${r - 1}")
    r += 1
    pon(dat, f"B{r}", f"Tabla anual del RESICO de personas físicas {EJERCICIO} (LISR 113-F)", "seccion")
    r += 1
    c = pon(dat, f"B{r}", "LISR 113-F, texto vigente hasta el 31 de diciembre de 2026 (DOF del 12 de noviembre de 2021)", "nota_1")
    enlazar(c, resico[0]["url"])
    r += 1
    for col, t in zip("BC", ["Ingresos anuales hasta", "Tasa"]):
        pon(dat, f"{col}{r}", t, "encabezado")
    r += 1
    r0r = r
    for t in resico:
        pon(dat, f"B{r}", float(t["ingresos_anuales_hasta_mxn"]), "dato", FMT_PESOS)
        pon(dat, f"C{r}", float(t["tasa_pct"]) / 100, "dato", "0.00%")
        r += 1
    nombre(wb, "ResHasta", f"Datos!$B${r0r}:$B${r - 1}")
    nombre(wb, "ResTasa", f"Datos!$C${r0r}:$C${r - 1}")
    preparar(dat, TITULO, area=f"A1:G{r}")
    proteger(dat)

    # ================================================================================================ Captura
    anchos(cap, {"A": 2, "B": 64, "C": 22, "D": 17, "E": 2})
    unir(cap, "B2:D2", TITULO + " · captura", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:D3", "Celdas color crema: lo que llena usted. Importes del ejercicio en pesos; deje en blanco lo que no "
                       "aplique. Los datos de ejemplo son inventados: bórrelos y escriba los suyos.", "subtitulo")
    alto(cap, 3, 30)
    for r, et, v, fmt in ((5, "Contribuyente", "Contribuyente Ejemplo", None), (6, "RFC", "ZZZZ800101AB1", None),
                          (7, "Ejercicio", EJERCICIO, "0")):
        pon(cap, f"B{r}", et, "etiqueta")
        unir(cap, f"C{r}:D{r}", v, "entrada", fmt)
    validar_numero(cap, "C7", 2026, 2026, entero=True, titulo="Ejercicio",
                   mensaje="Esta plantilla es del ejercicio 2026: su tarifa y su UMA son las de 2026.")
    nombre(wb, "Contribuyente", "Captura!$C$5")
    nombre(wb, "RFCContribuyente", "Captura!$C$6")
    nombre(wb, "Ejercicio", "Captura!$C$7")
    r = 9
    for col, t in zip("BCD", ["Concepto", "Fundamento", "Importe"]):
        pon(cap, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
    r += 1
    for nom, et, fu, v, tipo in CAPTURA:
        if nom is None:
            unir(cap, f"B{r}:D{r}", et, "subencabezado")
            alto(cap, r, 21)
            r += 1
            continue
        pon(cap, f"B{r}", et, "formula_texto")
        pon(cap, f"C{r}", fu, "formula_texto")
        cap[f"C{r}"].font = fuente(size=8, color="67645C")
        if tipo == "sino":
            pon(cap, f"D{r}", v, "entrada")
            validar_lista(cap, f"D{r}", SI_NO, titulo="Sí o no", mensaje="Elija Sí o No.")
        else:
            pon(cap, f"D{r}", v, "entrada", FMT_PESOS)
            validar_numero(cap, f"D{r}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
        nombre(wb, nom, f"Captura!$D${r}")
        alto(cap, r, 24)
        r += 1
    r += 1
    unir(cap, f"B{r}:D{r}", "H. Colegiaturas (Decreto que compila diversos beneficios fiscales, artículos 1.8 y 1.10)", "subencabezado")
    r += 1
    for col, t in zip("BCD", ["Alumno (un renglón por persona; si cambió de nivel, el de límite mayor)", "Nivel", "Pagado por enseñanza"]):
        pon(cap, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
    alto(cap, r, 30)
    r += 1
    ra = r
    for k in range(N_ALUMNOS):
        a = ALUMNOS[k] if k < len(ALUMNOS) else (None, None, None)
        pon(cap, f"B{r}", a[0], "entrada_texto")
        pon(cap, f"C{r}", a[1], "entrada")
        pon(cap, f"D{r}", a[2], "entrada", FMT_PESOS)
        r += 1
    validar_lista(cap, f"C{ra}:C{r - 1}", formula="ColNivel", titulo="Nivel", mensaje="Nivel educativo del alumno.")
    validar_numero(cap, f"D{ra}:D{r - 1}", 0, None, titulo="Importe", mensaje="Sólo la enseñanza: sin inscripción ni reinscripción.")
    nombre(wb, "ColAlumno", f"Captura!$B${ra}:$B${r - 1}")
    nombre(wb, "ColNivelCap", f"Captura!$C${ra}:$C${r - 1}")
    nombre(wb, "ColPagado", f"Captura!$D${ra}:$D${r - 1}")
    pie_visible(cap, r + 1, "B", "D")
    preparar(cap, TITULO, area=f"A1:E{r + 1}", filas_titulo="9:9")
    proteger(cap)

    # ================================================================================================ Resultado
    anchos(res, {"A": 2, "B": 60, "C": 22, "D": 17, "E": 2})
    unir(res, "B2:D2", "ISR del ejercicio de la persona física", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:D3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    alto(res, 3, 20)
    for col, t in zip("BCD", ["Concepto", "Fundamento", "Importe"]):
        pon(res, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    filas = [
        ("1. Ingresos por capítulo, después de sus deducciones", None, None, None),
        ("Sueldos y salarios: ingresos gravados", "=N(SueGravados)", "LISR 94 y 152", "formula"),                         # 7
        ("Actividad empresarial y profesional: ingresos menos deducciones", "=N(EmpIngresos)-N(EmpDeducciones)", "LISR 109", "formula"),  # 8
        ("Menos: PTU pagada y pérdidas de ejercicios anteriores aplicadas",
         "=IF(D8>0,MIN(D8,N(EmpPTU)+N(EmpPerdidas)),0)", "LISR 109", "formula"),                                           # 9
        ("Utilidad gravable de la actividad empresarial y profesional", "=MAX(0,D8-D9)", "LISR 109", "formula_b"),       # 10
        ("Arrendamiento: ingresos", "=N(ArrIngresos)", "LISR 114", "formula"),                                            # 11
        ("Menos: deducciones del arrendamiento (35 % y predial, o las reales)",
         '=IF(ArrOpcion="Sí",ROUND(D11*0.35,2)+N(ArrPredial),N(ArrPredial)+N(ArrReales))', "LISR 115", "formula"),          # 12
        ("Arrendamiento después de deducciones (un negativo no se resta de otros capítulos)", "=MAX(0,D11-D12)", "LISR 115 y 152", "formula_b"),  # 13
        ("Intereses reales", "=N(IntReales)", "LISR 134", "formula"),                                                     # 14
        ("Dividendos percibidos", "=N(DivPercibidos)", "LISR 140", "formula"),                                            # 15
        ("ISR pagado por la sociedad que se acumula (dividendo × 1.4286 × 30 %)",
         '=IF(DivAcredita="Sí",ROUND(D15*FactorDiv*TasaPM,2),0)', "LISR 140, 1er. párr.", "formula"),                       # 16
        ("Menos: pérdida por intereses aplicada contra arrendamiento, intereses y dividendos",
         "=MIN(N(IntPerdida),D13+D14+D15+D16)", "LISR 134, 5o. párr.", "formula"),                                          # 17
        ("Suma de ingresos acumulables", "=D7+D10+D13+D14+D15+D16-D17", "LISR 152, 1er. párr.", "total"),                   # 18
        ("2. Deducciones personales", None, None, None),
        ("Honorarios médicos, dentales, psicología, nutrición y hospitalarios", "=N(DpMedicos)", "LISR 151, fr. I", "formula"),  # 20
        ("Funerales (hasta una UMA anual: transitorio 3o. de la desindexación, DOF 27-01-2016)", "=MIN(N(DpFunerales),ROUND(UMAAnual,2))", "LISR 151, fr. II", "formula"),  # 21
        ("Donativos (hasta el 7 % de los ingresos del ejercicio anterior; a gobiernos, hasta el 4 %)",
         "=MIN(MIN(N(DpDonGob),ROUND(N(IngAnterior)*0.04,2))+N(DpDonativos),ROUND(N(IngAnterior)*0.07,2))", "LISR 151, fr. III", "formula"),  # 22
        ("Intereses reales hipotecarios", "=N(DpHipotecarios)", "LISR 151, fr. IV", "formula"),                         # 23
        ("Primas de seguros de gastos médicos", "=N(DpGMM)", "LISR 151, fr. VI", "formula"),                             # 24
        ("Transportación escolar", "=N(DpTransporte)", "LISR 151, fr. VII", "formula"),                                   # 25
        ("Impuesto local sobre salarios", "=N(DpImpLocal)", "LISR 151, fr. VIII", "formula"),                             # 26
        ("Suma de las deducciones sujetas al tope", "=SUM(D20:D26)", "LISR 151", "formula_b"),                           # 27
        ("Total de ingresos, incluidos los exentos (para el 15 %)",
         "=D7+N(SueExentos)+N(EmpIngresos)+D11+D14+D15+D16+N(OtrosExentos)", "LISR 151, último párr.", "formula"),          # 28
        ("Tope: el menor entre cinco UMA anuales y el 15 % del total de ingresos",
         "=MIN(ROUND(5*UMAAnual,2),ROUND(D28*0.15,2))", "LISR 151, último párr.", "formula"),                               # 29
        ("Deducciones personales sujetas al tope que se aplican", "=MIN(D27,D29)", "LISR 151, último párr.", "formula_b"),  # 30
        ("Gastos por incapacidad o discapacidad (sin tope global)", "=N(DpIncapacidad)", "LISR 151, fr. I, 2o. párr.", "formula"),  # 31
        ("Aportaciones de retiro (10 % de los ingresos acumulables, máximo cinco UMA anuales: transitorio 3o. de la desindexación)",
         "=MIN(N(DpRetiro),ROUND(D18*0.1,2),ROUND(5*UMAAnual,2))", "LISR 151, fr. V", "formula"),                     # 32
        ("Total de deducciones personales", "=D30+D31+D32", "LISR 151 y 152", "total"),                                  # 33
        ("3. Base gravable e impuesto", None, None, None),
        ("Ingresos acumulables menos deducciones personales", "=MAX(0,D18-D33)", "LISR 152, 1er. párr.", "formula"),   # 35
        ("Menos: colegiaturas (límite por alumno y nivel)",
         "=MIN(D35," + "+".join(
             f"MIN(N(INDEX(ColPagado,{k + 1})),IFERROR(INDEX(ColTope,MATCH(INDEX(ColNivelCap,{k + 1}),ColNivel,0)),0))"
             for k in range(N_ALUMNOS)) + ")", "Decreto, arts. 1.8 y 1.10", "formula"),                                    # 36
        ("Menos: cuentas especiales para el ahorro (hasta $152,000)", "=MIN(MAX(0,D35-D36),N(Dp185),Tope185)", "LISR 185, fr. I", "formula"),  # 37
        ("Base gravable", "=MAX(0,D35-D36-D37)", "LISR 152", "total"),                                                   # 38
        ("Límite inferior del renglón de la tarifa", '=IF(D38<=0,0,IFERROR(INDEX(TarLI,MATCH(D38,TarLI,1)),0))', "Anexo 8, RMF 2026", "formula"),  # 39
        ("Excedente sobre el límite inferior", "=D38-D39", "LISR 152", "formula"),                                       # 40
        ("Por ciento sobre el excedente", '=IF(D38<=0,0,IFERROR(INDEX(TarPct,MATCH(D38,TarLI,1)),0))', "Anexo 8, RMF 2026", "pct"),  # 41
        ("Impuesto marginal", "=ROUND(D40*D41,2)", "LISR 152", "formula"),                                                # 42
        ("Cuota fija", '=IF(D38<=0,0,IFERROR(INDEX(TarCuota,MATCH(D38,TarLI,1)),0))', "Anexo 8, RMF 2026", "formula"),             # 43
        ("ISR del ejercicio", "=D42+D43", "LISR 152", "total"),                                                           # 44
        ("4. Acreditamientos", None, None, None),
        ("ISR retenido por sueldos", "=N(SueRetenido)", "LISR 96; 152, fr. I", "formula"),                               # 46
        ("Pagos provisionales y retenciones de la actividad empresarial", "=N(EmpPagos)+N(EmpRetenido)", "LISR 106; 152, fr. I", "formula"),  # 47
        ("Pagos provisionales y retenciones del arrendamiento", "=N(ArrPagos)+N(ArrRetenido)", "LISR 116; 152, fr. I", "formula"),  # 48
        ("ISR retenido por intereses", "=N(IntRetenido)", "LISR 135; 152, fr. I", "formula"),                            # 49
        ("ISR pagado por la sociedad por los dividendos", "=D16", "LISR 140; 152, fr. II", "formula"),                    # 50
        ("Total acreditable", "=SUM(D46:D50)", "LISR 152", "formula_b"),                                                  # 51
        ("5. Saldo", None, None, None),
        ("ISR a cargo", "=MAX(0,D44-D51)", "LISR 152", "total"),                                                          # 53
        ("ISR a cargo, ajustado a pesos para pagar",
         "=IF(MOD(ROUND(D53*100,0),100)>=51,QUOTIENT(ROUND(D53*100,0),100)+1,QUOTIENT(ROUND(D53*100,0),100))", "CFF 20", "pesos"),  # 54
        ("Saldo a favor: lo pagado o retenido que excede el impuesto", "=IF(D44<D51,MIN(D51-D44,SUM(D46:D49)),0)",
         "LISR 152", "total"),                                                                           # 55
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
            fmt = {"pct": "0.00%", "pesos": FMT_PESOS_ENTEROS}.get(est, FMT_PESOS)
            pon(res, f"D{r}", fx, {"pct": "formula", "pesos": "total"}.get(est, est), fmt)
            alto(res, r, 30 if len(et) > 62 else 24)
        r += 1
    semaforo(res, "D55", [("D55>0", "bien")])
    unir(res, f"B{r}:D{r}", '=IF(AND(D44<D51,D51-D44>SUM(D46:D49)),' + lit(
        "Parte de lo acreditable es el ISR que pagó la sociedad por los dividendos: esa parte no se devuelve ni se compensa "
        "(LISR 152, penúltimo párrafo).") + ',"")', "aviso")
    alto(res, r, 30)
    r += 1
    unir(res, f"B{r}:D{r}", '=IF(D17<N(IntPerdida),' + lit("La pérdida por intereses es mayor que lo que puede disminuir este "
                                                            "ejercicio: el resto se aplica en los cinco siguientes (LISR 134).")
         + ',"")', "aviso")
    r += 1
    unir(res, f"B{r}:D{r}", "Plazo: en el mes de abril del año siguiente (LISR 150). Desde 2027 cambian varias reglas "
                            "(cumplida.com/reforma-fiscal-2027): este papel es del ejercicio 2026.", "nota")
    alto(res, r, 30)
    r += 2
    for col, t in (("B", "Elaboró"), ("C", "Revisó")):
        res[f"{col}{r}"].border = LINEA
        pon(res, f"{col}{r + 1}", f"{t}: nombre, firma y fecha", "nota_1")
    res[f"D{r}"].border = LINEA
    alto(res, r, 34)
    r += 3
    unir(res, f"B{r}:D{r}", "Membrete del despacho: _______________________________________________", "nota_1")
    pie_visible(res, r + 2, "B", "D")
    preparar(res, TITULO, area=f"A1:E{r + 2}", ajustar_alto=False)
    res.page_setup.fitToHeight = 2
    proteger(res)
    res.sheet_properties.tabColor = AZUL

    # ================================================================================================ RESICO
    anchos(rsc, {"A": 2, "B": 60, "C": 22, "D": 17, "E": 2})
    unir(rsc, "B2:D2", "Anual del RESICO de personas físicas", "titulo")
    alto(rsc, 2, 30)
    unir(rsc, "B3:D3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    for col, t in zip("BCD", ["Concepto", "Fundamento", "Importe"]):
        pon(rsc, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    filas = [
        ("Ingresos del ejercicio amparados por CFDI efectivamente cobrados, sin IVA", None, "LISR 113-F", RESICO_EJ[0]),  # 6
        ("ISR pagado en las declaraciones mensuales", None, "LISR 113-E y 113-F", RESICO_EJ[1]),                        # 7
        ("ISR que le retuvieron personas morales", None, "LISR 113-F (113-J)", RESICO_EJ[2]),                            # 8
        ("Tasa de la tabla anual para esos ingresos", '=IF(D6<=0,0,IF(D6>MAX(ResHasta),"",INDEX(ResTasa,COUNTIF(ResHasta,"<"&D6)+1)))',
         "LISR 113-F, tabla anual", None),                                                                               # 9
        ("ISR anual: ingresos por la tasa, sin deducción alguna", '=IF(ISNUMBER(D9),ROUND(D6*D9,2),"")', "LISR 113-F", None),  # 10
        ("Menos: pagos mensuales y retenciones", "=N(D7)+N(D8)", "LISR 113-F, 2o. párr.", None),                         # 11
        ("ISR a cargo", '=IF(ISNUMBER(D10),MAX(0,D10-D11),"")', "LISR 113-F", None),                                      # 12
        ("ISR a cargo, ajustado a pesos para pagar",
         '=IF(ISNUMBER(D12),IF(MOD(ROUND(D12*100,0),100)>=51,QUOTIENT(ROUND(D12*100,0),100)+1,QUOTIENT(ROUND(D12*100,0),100)),"")', "CFF 20", None),  # 13
        ("Saldo a favor", '=IF(ISNUMBER(D10),MAX(0,D11-D10),"")', "LISR 113-F", None),                                     # 14
    ]
    r = 6
    for et, fx, fu, v in filas:
        total = r in (10, 12, 14)
        pon(rsc, f"B{r}", et, "total_etiqueta" if total else "formula_texto")
        pon(rsc, f"C{r}", fu, "total" if total else "formula_texto")
        if not total:
            rsc[f"C{r}"].font = fuente(size=8, color="67645C")
        if fx is None:
            pon(rsc, f"D{r}", v, "entrada", FMT_PESOS)
            validar_numero(rsc, f"D{r}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
        else:
            fmt = "0.00%" if r == 9 else (FMT_PESOS_ENTEROS if r == 13 else FMT_PESOS)
            pon(rsc, f"D{r}", fx, "total" if total or r == 13 else "formula", fmt)
        alto(rsc, r, 24)
        r += 1
    unir(rsc, "B16:D16", '=IF(D6>3500000,' + lit("Los ingresos exceden de tres millones quinientos mil pesos: desde ese momento "
                                                 "no le son aplicables las disposiciones del RESICO (LISR 113-E). Revise el "
                                                 "régimen antes de usar este cálculo.") + ',"")', "aviso")
    alto(rsc, 16, 30)
    unir(rsc, "B17:D17", "Celdas color crema: lo que llena usted. La tasa es la del renglón de la tabla anual que contiene el "
                         "total de los ingresos y se aplica al total, sin deducciones (LISR 113-F). El RESICO no suma sus "
                         "ingresos a los del artículo 152 ni aplica deducciones personales; si además tiene sueldos, su "
                         "anual de sueldos va en «Resultado».", "nota")
    alto(rsc, 17, 44)
    for col, t in (("B", "Elaboró"), ("C", "Revisó")):
        rsc[f"{col}20"].border = LINEA
        pon(rsc, f"{col}21", f"{t}: nombre, firma y fecha", "nota_1")
    rsc["D20"].border = LINEA
    alto(rsc, 20, 34)
    pie_visible(rsc, 23, "B", "D")
    preparar(rsc, TITULO, area="A1:E23", ajustar_alto=True)
    proteger(rsc)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
