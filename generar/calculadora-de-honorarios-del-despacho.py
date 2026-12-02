"""Genera plantillas/calculadora-de-honorarios-del-despacho.xlsx: cuánto cobrar a cada cliente según su carga de trabajo.

    python3 generar/calculadora-de-honorarios-del-despacho.py

No es una plantilla fiscal: es de gestión del despacho. No trae cifras de mercado; los costos, tiempos y márgenes los
escribe el despacho, y el ejemplo está rotulado como ejemplo. Licencia MIT (ver LICENSE-MIT). La plantilla: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_PESOS, FMT_PESOS_ENTEROS, alto, anchos, fuente, guardar, hoja_leame, libro, lit,  # noqa: E402
                   nombre, pie_visible, pon, preparar, proteger, semaforo, unir, validar_lista, validar_numero)

ARCHIVO = "calculadora-de-honorarios-del-despacho.xlsx"
TITULO = "Calculadora de honorarios del despacho"
N_EQ = 10
N_GASTO = 8
N_CLI = 40
N_TOP = 10
SI_NO = ["Sí", "No"]
REGIMENES = ["601 General de Ley Personas Morales", "603 Personas Morales con Fines no Lucrativos",
             "605 Sueldos y Salarios", "606 Arrendamiento", "612 Actividades Empresariales y Profesionales",
             "625 Plataformas Tecnológicas", "626 RESICO de personas físicas", "626 RESICO de personas morales", "Otro"]
# Ejemplo rotulado: lo que el despacho escribiría. No son cifras de mercado.
EQUIPO = [("Contador titular", 60000, 160, 0.60), ("Contador senior", 32000, 176, 0.80), ("Auxiliar contable", 16000, 176, 0.85),
          ("Auxiliar contable", 16000, 176, 0.85), ("Encargado de nómina", 22000, 176, 0.80)]
GASTOS = [("Renta de la oficina", 18000), ("Programas y suscripciones", 9500), ("Servicios, internet y teléfono", 4200),
          ("Capacitación y otros", 3500)]
# Tareas: (clave, tarea, unidad, minutos de ejemplo, columna de «Clientes» que la activa o None)
TAREAS = [
    ("Base", "Atención, revisión y comunicación con el cliente", "minutos por cliente al mes", 90, None),
    ("CFDI", "Revisión y registro de CFDI emitidos y recibidos", "minutos por cada 100 CFDI al mes", 120, "CFDI"),
    ("Trab", "Nómina: cálculo, timbrado y recibos", "minutos por trabajador al mes", 12, "Trab"),
    ("ISR", "Pago provisional o definitivo de ISR", "minutos por declaración", 60, "ISR"),
    ("IVA", "IVA mensual y DIOT", "minutos por declaración", 75, "IVA"),
    ("Ret", "Retenciones de ISR e IVA", "minutos por declaración", 30, "Ret"),
    ("ContE", "Contabilidad electrónica: catálogo y balanza", "minutos al mes", 45, "ContE"),
    ("IMSS", "Cuotas obrero-patronales (IMSS e INFONAVIT)", "minutos al mes", 60, "IMSS"),
    ("Est", "Impuesto estatal sobre nóminas", "minutos al mes", 20, "Est"),
    ("Anual", "Declaración anual (el tiempo del año se reparte en 12 meses)", "minutos al año", 480, "Anual"),
]
FACTORES = [("601 General de Ley Personas Morales", 1.30), ("603 Personas Morales con Fines no Lucrativos", 1.10),
            ("605 Sueldos y Salarios", 0.60), ("606 Arrendamiento", 0.80), ("612 Actividades Empresariales y Profesionales", 1.00),
            ("625 Plataformas Tecnológicas", 0.80), ("626 RESICO de personas físicas", 0.70), ("626 RESICO de personas morales", 1.10),
            ("Otro", 1.00)]
# Clientes de ejemplo: nombre, régimen, CFDI/mes, trabajadores, ISR, IVA, Ret, ContE, IMSS, Est, Anual, horas extra, honorario
CLIENTES = [
    ("Cliente de ejemplo A, S.A. de C.V.", REGIMENES[0], 850, 24, "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", 2, 14500),
    ("Cliente de ejemplo B, S.C.", REGIMENES[0], 120, 6, "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", 0, 7500),
    ("Cliente de ejemplo C (médico)", REGIMENES[4], 60, 1, "Sí", "Sí", "Sí", "Sí", "Sí", "No", "Sí", 0, 3200),
    ("Cliente de ejemplo D (arrendador)", REGIMENES[3], 12, 0, "Sí", "Sí", "No", "No", "No", "No", "Sí", 0, 1500),
    ("Cliente de ejemplo E (RESICO)", REGIMENES[6], 45, 0, "Sí", "Sí", "No", "No", "No", "No", "Sí", 0, 1200),
    ("Cliente de ejemplo F, S.A. de C.V.", REGIMENES[0], 2400, 60, "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", 6, 18000),
    ("Cliente de ejemplo G (comercio)", REGIMENES[4], 380, 4, "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", 1, 3800),
    ("Cliente de ejemplo H, A.C.", REGIMENES[1], 90, 3, "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", "Sí", 0, 3500),
]
FLAGS = ["ISR", "IVA", "Ret", "ContE", "IMSS", "Est", "Anual"]


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "Cuánto le cuesta al despacho atender a cada cliente según su carga de trabajo y cuánto debería cobrarle con el "
        "margen que usted fije; el tablero de la cartera dice qué clientes cuestan más de lo que pagan.",
        "Calcula el costo de una hora productiva del despacho (sueldos y cargas del equipo más gastos fijos, entre las "
        "horas que el equipo dedica a clientes), estima las horas de cada cliente con los tiempos por tarea que usted "
        "escribe (CFDI al mes, trabajadores en nómina, declaraciones y obligaciones, anual) y el factor de complejidad de "
        "su régimen, y propone el honorario mensual que cubre el costo con su margen. Compara con lo que cada cliente "
        "paga hoy y ordena la cartera de la mayor pérdida a la menor.",
        [
            "En «Despacho», escriba el costo mensual de cada persona del equipo, sus horas, la parte de su tiempo que dedica "
            "a clientes, los gastos fijos y el margen que quiere.",
            "En «Tareas», ajuste los minutos de cada tarea y el factor de cada régimen a como trabaja su despacho.",
            "En «Clientes», escriba cada cliente con su carga y su honorario actual; el «Tablero» dice quién cuesta más de "
            "lo que paga y cuánto debería cobrarle.",
        ],
        [
            ("No es una plantilla fiscal: es de gestión. No usa ninguna disposición ni cifra oficial; todo lo escribe el "
             "despacho.", None),
            ("Precio sugerido = costo ÷ (1 − margen). Con un margen del 30 %, un costo de $1,000 da un precio de $1,428.57: "
             "el 30 % del precio es utilidad.", None),
        ],
        [
            "Los tiempos, factores, costos y márgenes del ejemplo están rotulados como ejemplo y no son cifras de mercado ni "
            "una recomendación: reemplácelos por los de su despacho, medidos con su propia experiencia.",
            "El tiempo de la anual se reparte en doce meses. Las horas adicionales del cliente (juntas, requerimientos, "
            "trámites) se suman tal cual, sin factor de régimen.",
            "No considera impuestos sobre los honorarios (IVA) ni costos de cobranza o financieros.",
        ],
        [
            ("Despacho", "Equipo, gastos fijos, costo por hora productiva y margen."),
            ("Tareas", "Minutos por tarea y factor de complejidad por régimen."),
            ("Clientes", "Carga de cada cliente, horas, costo, precio sugerido y diferencia contra lo que paga."),
            ("Tablero", "Resumen de la cartera y los clientes que cuestan más de lo que pagan, para imprimir."),
        ],
        "Cumplida le quita al despacho el trabajo que más horas consume: descarga y concilia los CFDI y las declaraciones de "
        "cada cliente todos los días. Conózcala en cumplida.com/herramientas.",
    )
    des = wb.create_sheet("Despacho")
    tar = wb.create_sheet("Tareas")
    cli = wb.create_sheet("Clientes")
    tab = wb.create_sheet("Tablero")

    # ================================================================================================ Despacho
    anchos(des, {"A": 2, "B": 34, "C": 16, "D": 14, "E": 14, "F": 16, "G": 2})
    unir(des, "B2:F2", "Costo del despacho por hora productiva", "titulo")
    alto(des, 2, 30)
    unir(des, "B3:F3", "Celdas color crema: lo que llena usted. EJEMPLO: las cifras de ejemplo son inventadas, no son de "
                       "mercado; reemplácelas por las de su despacho.", "aviso")
    alto(des, 3, 30)
    pon(des, "B5", "Nombre del despacho", "etiqueta")
    pon(des, "C5", "Despacho de ejemplo", "entrada")
    des.merge_cells("C5:F5")
    nombre(wb, "Despacho", "Despacho!$C$5")
    pon(des, "B7", "Equipo", "seccion")
    for col, t in zip("BCDEF", ["Puesto", "Costo mensual (sueldo, cargas y prestaciones)", "Horas disponibles al mes",
                                "% del tiempo para clientes", "Horas productivas al mes"]):
        pon(des, f"{col}8", t, "encabezado" if col != "B" else "encabezado_izq")
    alto(des, 8, 42)
    for k in range(N_EQ):
        r = 9 + k
        e = EQUIPO[k] if k < len(EQUIPO) else (None, None, None, None)
        pon(des, f"B{r}", e[0], "entrada_texto")
        pon(des, f"C{r}", e[1], "entrada", FMT_PESOS)
        pon(des, f"D{r}", e[2], "entrada", "0")
        pon(des, f"E{r}", e[3], "entrada", "0%")
        pon(des, f"F{r}", f"=ROUND(N(D{r})*N(E{r}),2)", "formula", "#,##0.0;;")
    fe = 8 + N_EQ
    validar_numero(des, f"C9:C{fe}", 0, None, titulo="Costo", mensaje="Costo mensual total de la persona, en pesos.")
    validar_numero(des, f"D9:D{fe}", 0, 744, titulo="Horas", mensaje="Horas que trabaja al mes.")
    validar_numero(des, f"E9:E{fe}", 0, 1, titulo="% para clientes", mensaje="Parte de su tiempo que dedica a trabajo de clientes.")
    r = fe + 1
    pon(des, f"B{r}", "Total del equipo", "total_etiqueta")
    pon(des, f"C{r}", f"=SUM(C9:C{fe})", "total", FMT_PESOS)
    pon(des, f"D{r}", f"=SUM(D9:D{fe})", "total", "#,##0")
    pon(des, f"E{r}", "", "total")
    pon(des, f"F{r}", f"=SUM(F9:F{fe})", "total", "#,##0.0")
    rteq = r
    r += 2
    pon(des, f"B{r}", "Gastos fijos mensuales", "seccion")
    r += 1
    for col, t in zip("BC", ["Concepto", "Importe mensual"]):
        pon(des, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
    r += 1
    rg0 = r
    for k in range(N_GASTO):
        g = GASTOS[k] if k < len(GASTOS) else (None, None)
        pon(des, f"B{r}", g[0], "entrada_texto")
        pon(des, f"C{r}", g[1], "entrada", FMT_PESOS)
        r += 1
    validar_numero(des, f"C{rg0}:C{r - 1}", 0, None, titulo="Gasto", mensaje="Gasto mensual en pesos.")
    pon(des, f"B{r}", "Total de gastos fijos", "total_etiqueta")
    pon(des, f"C{r}", f"=SUM(C{rg0}:C{r - 1})", "total", FMT_PESOS)
    rtg = r
    r += 2
    pon(des, f"B{r}", "Costo por hora y margen", "seccion")
    r += 1
    filas = [
        ("Costo mensual del despacho", f"=C{rteq}+C{rtg}", FMT_PESOS, "formula", "CostoMensual"),
        ("Horas productivas al mes", f"=F{rteq}", "#,##0.0", "formula", "HorasProductivas"),
        ("Costo por hora productiva", f'=IF(F{rteq}>0,ROUND((C{rteq}+C{rtg})/F{rteq},2),0)', FMT_PESOS, "total", "CostoHora"),
        ("Margen deseado sobre el precio (EJEMPLO)", 0.30, "0%", "entrada", "Margen"),
        ("Honorario mensual mínimo por cliente (EJEMPLO; vacío = sin mínimo)", 1500, FMT_PESOS, "entrada", "Minimo"),
    ]
    for et, v, fmt, est, nom in filas:
        unir(des, f"B{r}:D{r}", et, "total_etiqueta" if est == "total" else "etiqueta")
        pon(des, f"E{r}", "", "texto")
        pon(des, f"F{r}", v, est, fmt)
        nombre(wb, nom, f"Despacho!$F${r}")
        alto(des, r, 22)
        r += 1
    validar_numero(des, f"F{r - 2}", 0, 0.95, titulo="Margen", mensaje="Parte del precio que quiere como utilidad (0 a 95 %).")
    validar_numero(des, f"F{r - 1}", 0, None, titulo="Mínimo", mensaje="Honorario mínimo mensual en pesos.")
    pie_visible(des, r + 1, "B", "F")
    preparar(des, TITULO, area=f"A1:G{r + 1}", ajustar_alto=True)
    proteger(des)

    # ================================================================================================ Tareas
    anchos(tar, {"A": 2, "B": 50, "C": 32, "D": 13, "E": 2})
    unir(tar, "B2:D2", "Tiempos por tarea y complejidad por régimen", "titulo")
    alto(tar, 2, 30)
    unir(tar, "B3:D3", "EJEMPLO: los minutos y factores son inventados para mostrar cómo se llena; mídalos en su despacho "
                       "y escríbalos aquí.", "aviso")
    alto(tar, 3, 30)
    for col, t in zip("BCD", ["Tarea", "Unidad", "Minutos"]):
        pon(tar, f"{col}5", t, "encabezado" if col != "D" else "encabezado")
    for i, (clave, t, u, mins, _) in enumerate(TAREAS):
        r = 6 + i
        pon(tar, f"B{r}", t, "formula_texto")
        pon(tar, f"C{r}", u, "formula_texto")
        tar[f"C{r}"].font = fuente(size=9, color="67645C")
        pon(tar, f"D{r}", mins, "entrada", "#,##0")
        nombre(wb, f"Min{clave}", f"Tareas!$D${r}")
        alto(tar, r, 22)
    ft = 5 + len(TAREAS)
    validar_numero(tar, f"D6:D{ft}", 0, None, titulo="Minutos", mensaje="Minutos de la tarea por unidad.")
    r = ft + 2
    for col, t in zip("BCD", ["Régimen", "", "Factor"]):
        pon(tar, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
    r += 1
    rf0 = r
    for reg, fac in FACTORES:
        pon(tar, f"B{r}", reg, "formula_texto")
        pon(tar, f"C{r}", "1 = carga normal; más de 1, más compleja", "formula_texto")
        tar[f"C{r}"].font = fuente(size=8, color="67645C")
        pon(tar, f"D{r}", fac, "entrada", "0.00")
        r += 1
    validar_numero(tar, f"D{rf0}:D{r - 1}", 0, 10, titulo="Factor", mensaje="Multiplicador de los minutos para ese régimen.")
    nombre(wb, "RegNombre", f"Tareas!$B${rf0}:$B${r - 1}")
    nombre(wb, "RegFactor", f"Tareas!$D${rf0}:$D${r - 1}")
    pie_visible(tar, r + 1, "B", "D")
    preparar(tar, TITULO, area=f"A1:E{r + 1}", ajustar_alto=True)
    proteger(tar)

    # ================================================================================================ Clientes
    cols_cap = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"]
    anchos(cli, {"A": 2, "B": 30, "C": 26, "D": 8, "E": 8, **{c: 6 for c in "FGHIJKL"}, "M": 8, "N": 12, "O": 8, "P": 12,
                 "Q": 12, "R": 12, "S": 22, "T": 2, "U": 6})
    unir(cli, "B2:S2", "Clientes: carga, costo y honorario", "titulo")
    alto(cli, 2, 30)
    unir(cli, "B3:S3", '="Costo por hora productiva: $"&FIXED(CostoHora,2)&" · margen: "&ROUND(Margen*100,1)&" %"&'
                       '" · los clientes de ejemplo son inventados: bórrelos y escriba los suyos."', "subtitulo")
    unir(cli, "B5:N5", "Captura", "subencabezado_c")
    unir(cli, "O5:S5", "Cálculo", "subencabezado_c")
    heads = ["Cliente", "Régimen", "CFDI al mes", "Trabaja-dores", "ISR", "IVA y DIOT", "Reten-ciones", "Cont. elec.",
             "IMSS", "Estatal", "Anual", "Horas extra al mes", "Honorario actual", "Horas al mes", "Costo mensual",
             "Precio sugerido", "Diferencia (paga − cuesta)", "Estado"]
    for col, t in zip(cols_cap + ["O", "P", "Q", "R", "S"], heads):
        pon(cli, f"{col}6", t, "encabezado")
    pon(cli, "U6", "Orden", "encabezado")
    alto(cli, 6, 44)
    C0 = 7
    for k in range(N_CLI):
        r = C0 + k
        e = CLIENTES[k] if k < len(CLIENTES) else (None,) * 13
        for i, col in enumerate(cols_cap):
            fmt = {2: "#,##0", 3: "#,##0", 11: "0.0", 12: FMT_PESOS}.get(i)
            pon(cli, f"{col}{r}", e[i], "entrada_texto" if i in (0, 1) else "entrada", fmt)
        vac = f'B{r}=""'
        flags = "+".join(f'IF({col}{r}="Sí",{"MinAnual/12" if f == "Anual" else "Min" + f},0)'
                         for col, f in zip("FGHIJKL", FLAGS))
        minutos = (f"(MinBase+N(D{r})/100*MinCFDI+N(E{r})*MinTrab+{flags})"
                   f"*IFERROR(INDEX(RegFactor,MATCH(C{r},RegNombre,0)),1)")
        pon(cli, f"O{r}", f'=IF({vac},"",ROUND({minutos}/60+N(M{r}),2))', "formula", "#,##0.0")
        pon(cli, f"P{r}", f'=IF({vac},"",ROUND(O{r}*CostoHora,2))', "formula", FMT_PESOS)
        pon(cli, f"Q{r}", f'=IF({vac},"",MAX(N(Minimo),ROUND(P{r}/(1-Margen),2)))', "formula_b", FMT_PESOS)
        pon(cli, f"R{r}", f'=IF({vac},"",N(N{r})-P{r})', "formula", FMT_PESOS)
        pon(cli, f"S{r}", f'=IF({vac},"",IF(N(N{r})<P{r},"Cuesta más de lo que paga",IF(N(N{r})<Q{r},'
                          f'"Paga menos que el precio sugerido","Cubre el precio sugerido")))', "formula_texto")
        cli[f"S{r}"].font = fuente(size=8)
        pon(cli, f"U{r}", f'=IF({vac},"",R{r}+ROW()/1000000)', "formula", "0.00;-0.00;;")
        cli[f"U{r}"].font = fuente(size=8, color="67645C")
        alto(cli, r, 22)
    fc = C0 + N_CLI - 1
    validar_lista(cli, f"C{C0}:C{fc}", formula="RegNombre", titulo="Régimen", mensaje="Régimen fiscal del cliente.")
    validar_lista(cli, f"F{C0}:L{fc}", SI_NO, titulo="¿Aplica?", mensaje="Sí si el despacho hace esa tarea para el cliente.")
    validar_numero(cli, f"D{C0}:E{fc}", 0, None, entero=True, titulo="Cantidad", mensaje="Número al mes (CFDI) o trabajadores.")
    validar_numero(cli, f"M{C0}:N{fc}", 0, None, titulo="Importe u horas", mensaje="Horas adicionales al mes u honorario mensual.")
    semaforo(cli, f"S{C0}:S{fc}", [(f'S{C0}="Cuesta más de lo que paga"', "mal"),
                                   (f'S{C0}="Paga menos que el precio sugerido"', "aviso"),
                                   (f'S{C0}="Cubre el precio sugerido"', "bien")])
    nombre(wb, "CliNombre", f"Clientes!$B${C0}:$B${fc}")
    for nom, col in (("CliHoras", "O"), ("CliCosto", "P"), ("CliPrecio", "Q"), ("CliDif", "R"), ("CliEstado", "S"),
                     ("CliOrden", "U"), ("CliHonorario", "N")):
        nombre(wb, nom, f"Clientes!${col}${C0}:${col}${fc}")
    pie_visible(cli, fc + 2, "B", "S")
    preparar(cli, TITULO, area=f"A1:S{fc + 2}", horizontal=True, filas_titulo="5:6", congelar="C7")
    proteger(cli)

    # ================================================================================================ Tablero
    anchos(tab, {"A": 2, "B": 36, "C": 15, "D": 15, "E": 15, "F": 15, "G": 2})
    unir(tab, "B2:F2", "Tablero de honorarios de la cartera", "titulo")
    alto(tab, 2, 30)
    unir(tab, "B3:F3", '=Despacho&" · costo por hora productiva $"&FIXED(CostoHora,2)&" · margen deseado "&ROUND(Margen*100,1)&" %"',
         "subtitulo")
    filas = [
        ("Clientes en la cartera", '=COUNTIF(CliNombre,"?*")', "#,##0"),
        ("Honorarios actuales al mes", "=SUM(CliHonorario)", FMT_PESOS),
        ("Costo de atenderlos al mes", "=SUM(CliCosto)", FMT_PESOS),
        ("Margen actual sobre los honorarios", '=IF(SUM(CliHonorario)>0,(SUM(CliHonorario)-SUM(CliCosto))/SUM(CliHonorario),"")', "0.0%"),
        ("Horas de clientes al mes", "=SUM(CliHoras)", "#,##0.0"),
        ("Horas productivas del equipo al mes", "=HorasProductivas", "#,##0.0"),
        ("Capacidad ocupada", '=IF(HorasProductivas>0,SUM(CliHoras)/HorasProductivas,"")', "0.0%"),
        ("Honorarios si cobrara el precio sugerido", "=SUM(CliPrecio)", FMT_PESOS),
        ("Clientes que cuestan más de lo que pagan", '=COUNTIF(CliEstado,"Cuesta más de lo que paga")', "#,##0"),
        ("Lo que esos clientes dejan de cubrir al mes", '=-SUMIF(CliDif,"<0")', FMT_PESOS),
        ("Clientes que pagan menos que el precio sugerido", '=COUNTIF(CliEstado,"Paga menos que el precio sugerido")', "#,##0"),
    ]
    r = 5
    for et, fx, fmt in filas:
        unir(tab, f"B{r}:D{r}", et, "etiqueta")
        pon(tab, f"E{r}", "", "texto")
        pon(tab, f"F{r}", fx, "formula_b", fmt)
        alto(tab, r, 20)
        r += 1
    semaforo(tab, "F13", [("F13>0", "mal")])
    semaforo(tab, "F11", [("AND(ISNUMBER(F11),F11>1)", "mal")])
    unir(tab, f"B{r}:F{r}", '=IF(AND(ISNUMBER(F11),F11>1),' + lit("Las horas estimadas de los clientes exceden las horas "
                                                                   "productivas del equipo: revise los tiempos o la capacidad.")
         + ',"")', "aviso")
    r += 2
    unir(tab, f"B{r}:F{r}", f"Los {N_TOP} clientes con la diferencia más baja (paga − cuesta), del peor al mejor", "seccion")
    r += 1
    for col, t in zip("BCDEF", ["Cliente", "Honorario actual", "Costo mensual", "Precio sugerido", "Diferencia"]):
        pon(tab, f"{col}{r}", t, "encabezado" if col != "B" else "encabezado_izq")
    r += 1
    for k in range(N_TOP):
        rr = r + k
        pos = f'MATCH(SMALL(CliOrden,{k + 1}),CliOrden,0)'
        ok = f"COUNT(CliOrden)>={k + 1}"
        pon(tab, f"B{rr}", f'=IF({ok},INDEX(CliNombre,{pos}),"")', "formula_texto")
        for col, nom in zip("CDEF", ["CliHonorario", "CliCosto", "CliPrecio", "CliDif"]):
            pon(tab, f"{col}{rr}", f'=IF({ok},INDEX({nom},{pos}),"")', "formula", FMT_PESOS)
        alto(tab, rr, 20)
    semaforo(tab, f"F{r}:F{r + N_TOP - 1}", [(f"AND(ISNUMBER(F{r}),F{r}<0)", "mal")])
    r += N_TOP + 1
    unir(tab, f"B{r}:F{r}", "Precio sugerido = costo ÷ (1 − margen), con el mínimo por cliente. Las cifras del ejemplo son "
                            "inventadas y no son de mercado.", "nota")
    alto(tab, r, 28)
    pie_visible(tab, r + 2, "B", "F")
    preparar(tab, TITULO, area=f"A1:G{r + 2}", ajustar_alto=True)
    proteger(tab)
    tab.sheet_properties.tabColor = AZUL
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
