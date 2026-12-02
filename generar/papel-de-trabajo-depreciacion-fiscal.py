"""Genera plantillas/papel-de-trabajo-depreciacion-fiscal.xlsx: deducción de inversiones del ejercicio (LISR 31 a 37).

    python3 generar/papel-de-trabajo-depreciacion-fiscal.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

import inpc as I  # noqa: E402
from comun import (AZUL, FECHA_LECTURA, FMT_FECHA, FMT_PESOS, PAPEL, alto, alto_para, anchos, fuente, guardar,  # noqa: E402
                   hoja_leame, libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo, unir,
                   validar_fecha, validar_lista, validar_numero)
from openpyxl.styles import Border, Side  # noqa: E402

ARCHIVO = "papel-de-trabajo-depreciacion-fiscal.xlsx"
TITULO = "Papel de trabajo de la depreciación fiscal"
EJERCICIO = 2026
N_ACT = 30
F0 = 14  # primera fila de activos en «Captura» y «Cálculo»
MOTIVOS = ["Enajenación", "Dejó de ser útil"]
FECHA_LEY = "2026-12-31"


def ley(art):
    return f"https://cumplida.com/biblioteca/ley/lisr/{art}?fecha={FECHA_LEY}"


# Tipo de bien, por ciento máximo, fundamento, rubro del resumen, monto máximo (LISR 36) y si es automóvil (LISR 31, penúltimo párrafo)
R_DIF, R_CONS, R_MOB, R_TRA, R_COMP, R_MAQ, R_OTR = ("Gastos y cargos diferidos", "Construcciones", "Mobiliario y equipo de oficina",
                                                     "Equipo de transporte", "Equipo de cómputo", "Maquinaria y equipo",
                                                     "Otros activos fijos")
CATALOGO = [
    ("Cargos diferidos", 5, "LISR 33, fr. I", R_DIF, 0, 0),
    ("Erogaciones en periodos preoperativos", 10, "LISR 33, fr. II", R_DIF, 0, 0),
    ("Regalías, asistencia técnica y otros gastos diferidos", 15, "LISR 33, fr. III", R_DIF, 0, 0),
    ("Construcciones", 5, "LISR 34, fr. I, b)", R_CONS, 0, 0),
    ("Construcciones: monumentos con certificado de restauración", 10, "LISR 34, fr. I, a)", R_CONS, 0, 0),
    ("Derecho de usufructo sobre un inmueble", 5, "LISR 34, fr. XV", R_CONS, 0, 0),
    ("Mobiliario y equipo de oficina", 10, "LISR 34, fr. III", R_MOB, 0, 0),
    ("Automóviles (monto máximo de $175,000)", 25, "LISR 34, fr. VI; 36, fr. II", R_TRA, 175000, 1),
    ("Automóviles eléctricos o híbridos (monto máximo de $250,000)", 25, "LISR 34, fr. VI; 36, fr. II", R_TRA, 250000, 1),
    ("Automóviles para arrendar, destinados sólo a esa actividad", 25, "LISR 34, fr. VI; 36, fr. II, 2o. párr.", R_TRA, 0, 0),
    ("Autobuses, camiones de carga, tractocamiones, montacargas y remolques", 25, "LISR 34, fr. VI", R_TRA, 0, 0),
    ("Bicicletas y motocicletas eléctricas", 25, "LISR 34, fr. XIV", R_TRA, 0, 0),
    ("Embarcaciones", 6, "LISR 34, fr. IV", R_TRA, 0, 0),
    ("Aviones de aerofumigación agrícola", 25, "LISR 34, fr. V, a)", R_TRA, 0, 0),
    ("Aviones con concesión o permiso para explotación comercial", 10, "LISR 34, fr. V, b)", R_TRA, 0, 0),
    ("Aviones sin concesión (monto máximo de $8,600,000)", 10, "LISR 34, fr. V, b); 36, fr. III", R_TRA, 8600000, 0),
    ("Equipo de cómputo (computadoras, servidores, impresoras y similares)", 30, "LISR 34, fr. VII", R_COMP, 0, 0),
    ("Dados, troqueles, moldes, matrices y herramental", 35, "LISR 34, fr. VIII", R_MAQ, 0, 0),
    ("Semovientes y vegetales", 100, "LISR 34, fr. IX", R_OTR, 0, 0),
    ("Adaptaciones para personas con discapacidad", 100, "LISR 34, fr. XII", R_OTR, 0, 0),
    ("Maquinaria para energía renovable o cogeneración eficiente", 100, "LISR 34, fr. XIII", R_MAQ, 0, 0),
    ("Ferrocarriles: bombas de suministro de combustible", 3, "LISR 34, fr. II, a)", R_OTR, 0, 0),
    ("Ferrocarriles: vías férreas", 5, "LISR 34, fr. II, b)", R_OTR, 0, 0),
    ("Ferrocarriles: carros, locomotoras, armones y autoarmones", 6, "LISR 34, fr. II, c)", R_OTR, 0, 0),
    ("Ferrocarriles: maquinaria de vías", 7, "LISR 34, fr. II, d)", R_OTR, 0, 0),
    ("Ferrocarriles: comunicación, señalización y telemando", 10, "LISR 34, fr. II, e)", R_OTR, 0, 0),
    ("Telefonía: torres y cables, excepto fibra óptica", 5, "LISR 34, fr. X, a)", R_OTR, 0, 0),
    ("Telefonía: sistemas de radio y microondas", 8, "LISR 34, fr. X, b)", R_OTR, 0, 0),
    ("Telefonía: equipo de transmisión", 10, "LISR 34, fr. X, c)", R_OTR, 0, 0),
    ("Telefonía: conmutación no electromecánica", 25, "LISR 34, fr. X, d)", R_OTR, 0, 0),
    ("Telefonía: los demás", 10, "LISR 34, fr. X, e)", R_OTR, 0, 0),
    ("Satélites: segmento en el espacio", 8, "LISR 34, fr. XI, a)", R_OTR, 0, 0),
    ("Satélites: equipo en tierra", 10, "LISR 34, fr. XI, b)", R_OTR, 0, 0),
    ("Maquinaria: electricidad, granos, azúcar, aceites, transporte marítimo", 5, "LISR 35, fr. I", R_MAQ, 0, 0),
    ("Maquinaria: metal en primer proceso, tabaco, derivados del carbón", 6, "LISR 35, fr. II", R_MAQ, 0, 0),
    ("Maquinaria: pulpa, papel y similares", 7, "LISR 35, fr. III", R_MAQ, 0, 0),
    ("Maquinaria: vehículos, metal, maquinaria, alimentos y bebidas", 8, "LISR 35, fr. IV", R_MAQ, 0, 0),
    ("Maquinaria: piel, químicos, caucho, plástico, impresión", 9, "LISR 35, fr. V", R_MAQ, 0, 0),
    ("Maquinaria: transporte eléctrico e hidrocarburos", 10, "LISR 35, fr. VI", R_MAQ, 0, 0),
    ("Maquinaria: textiles y prendas de vestir", 11, "LISR 35, fr. VII", R_MAQ, 0, 0),
    ("Maquinaria: minería, aeronaves, transporte terrestre", 12, "LISR 35, fr. VIII", R_MAQ, 0, 0),
    ("Maquinaria: transporte aéreo, telégrafos, radio y televisión", 16, "LISR 35, fr. IX", R_MAQ, 0, 0),
    ("Maquinaria: restaurantes", 20, "LISR 35, fr. X", R_MAQ, 0, 0),
    ("Maquinaria: construcción, agricultura, ganadería, silvicultura, pesca", 25, "LISR 35, fr. XI", R_MAQ, 0, 0),
    ("Maquinaria: investigación y desarrollo de tecnología en el país", 35, "LISR 35, fr. XII", R_MAQ, 0, 0),
    ("Maquinaria: componentes magnéticos y tarjetas para computación", 50, "LISR 35, fr. XIII", R_MAQ, 0, 0),
    ("Maquinaria: otras actividades no especificadas", 10, "LISR 35, fr. XIV", R_MAQ, 0, 0),
]
RUBROS = [R_DIF, R_CONS, R_MOB, R_TRA, R_COMP, R_MAQ, R_OTR]

# Ejemplo inventado: (descripción, tipo, % elegido, adquisición, inicio de uso, MOI, acumulada capturada, baja, motivo)
D = dt.date
EJEMPLO = [
    ("Edificio de oficinas", "Construcciones", None, D(2019, 3, 15), None, 2400000, None, None, None),
    ("Mobiliario de oficina", "Mobiliario y equipo de oficina", None, D(2022, 6, 10), None, 185000, None, None, None),
    ("Automóvil de la dirección", "Automóviles (monto máximo de $175,000)", None, D(2024, 2, 20), None, 520000, None, None, None),
    ("Computadoras portátiles", "Equipo de cómputo (computadoras, servidores, impresoras y similares)", None, D(2026, 4, 8),
     None, 96500, None, None, None),
    ("Camión de reparto", "Autobuses, camiones de carga, tractocamiones, montacargas y remolques", None, D(2023, 9, 1), None,
     1150000, None, None, None),
    ("Servidor (ya deducido)", "Equipo de cómputo (computadoras, servidores, impresoras y similares)", None, D(2021, 1, 15),
     None, 210000, None, None, None),
    ("Montacargas vendido en agosto", "Autobuses, camiones de carga, tractocamiones, montacargas y remolques", None,
     D(2024, 5, 12), None, 380000, None, D(2026, 8, 20), "Enajenación"),
    ("Impresora que dejó de servir", "Equipo de cómputo (computadoras, servidores, impresoras y similares)", None,
     D(2024, 7, 1), None, 58000, None, D(2026, 3, 31), "Dejó de ser útil"),
    ("Horno industrial", "Maquinaria: restaurantes", 0.15, D(2025, 11, 3), D(2025, 12, 1), 340000, None, None, None),
]


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "La deducción de inversiones del ejercicio activo por activo: por ciento máximo por tipo de bien, meses completos "
        "de uso, monto máximo de los automóviles y actualización con el INPC del último mes de la primera mitad del "
        "periodo de uso.",
        "Calcula, para cada activo, la deducción del ejercicio con el por ciento máximo de los artículos 33 a 35 de la LISR "
        "(o uno menor que usted elija), sobre el monto original de la inversión con el monto máximo del artículo 36 para "
        "automóviles y aviones. En el ejercicio en que el bien empieza a usarse se deduce por los meses completos de uso "
        "(LISR 31, primer párrafo); si se enajena o deja de ser útil, se deduce la parte aún no deducida (sexto párrafo). "
        "La deducción se actualiza con el factor desde el mes de adquisición hasta el último mes de la primera mitad del "
        "periodo de uso en el ejercicio (séptimo y octavo párrafos). El total actualizado es la deducción de inversiones "
        "que pasa al papel de trabajo de la anual.",
        [
            "En «Captura», escriba el ejercicio y, por activo, el tipo de bien, la fecha de adquisición, el monto original "
            "de la inversión y, si aplica, la fecha en que empezó a usarse, la deducción ya acumulada y la baja.",
            "En «Cálculo» revise cada activo: meses de uso, deducción histórica, INPC, factor y deducción actualizada; la "
            "columna «Observación» dice lo que falta.",
            "En «Resumen» está el total por rubro, listo para imprimir y firmar, y la cifra que pasa a la anual.",
        ],
        [
            ("LISR 31, vigente al 31 de diciembre de 2026: por cientos sobre el monto original, ejercicios irregulares, "
             "parte no deducida al enajenar o dejar de ser útil el bien, y actualización hasta el último mes de la "
             "primera mitad del periodo de uso.", ley(31)),
            ("LISR 32: qué son activo fijo, gastos y cargos diferidos y erogaciones en periodos preoperativos.", ley(32)),
            ("LISR 33: por cientos máximos de gastos y cargos diferidos y de periodos preoperativos.", ley(33)),
            ("LISR 34: por cientos máximos de activos fijos por tipo de bien.", ley(34)),
            ("LISR 35: por cientos de la maquinaria y equipo según la actividad en que se usen.", ley(35)),
            ("LISR 36, en su texto vigente hasta el 31 de diciembre de 2026: montos máximos de automóviles ($175,000; "
             "$250,000 si son eléctricos o híbridos) y de aviones ($8,600,000).", ley(36)),
            ("LISR 6, fr. II: el factor de actualización se obtiene dividiendo el INPC del mes más reciente del periodo "
             "entre el del mes más antiguo. Así lo resolvió la Segunda Sala de la SCJN para las actualizaciones de la LISR "
             "(jurisprudencias 2a./J. 29/2000 y 2a./J. 30/2000, registros 192103 y 192102, sobre los entonces "
             "artículos 7o., fr. II, y 55).", ley(6)),
            ("CFF 17-A: factor 1 si resulta menor y factores calculados hasta el diezmilésimo (último párrafo).",
             f"https://cumplida.com/biblioteca/ley/cff/17-A?fecha={FECHA_LEY}"),
        ],
        [
            "Los índices del factor: el artículo 31 nombra el periodo (del mes de adquisición al último mes de la primera "
            "mitad del periodo de uso) y el artículo 6, fracción II, de la LISR dice cómo se obtiene el factor: el INPC "
            "del mes más reciente del periodo entre el del mes más antiguo. El primer párrafo del CFF 17-A (INPC del mes "
            "anterior) es para actualizar contribuciones, aprovechamientos y devoluciones, no estos valores (2a./J. "
            "29/2000 y 2a./J. 30/2000). Hasta la versión 1.2.0 la plantilla ofrecía ese otro criterio; ya no.",
            "Meses completos de uso: si el bien empezó a usarse el día 1, ese mes cuenta; si no, se cuenta desde el mes "
            "siguiente. En el mes de la baja el bien ya no cuenta como mes completo.",
            "La deducción acumulada al inicio se calcula con el por ciento aplicado desde el primer mes completo de uso. "
            "Si usted empezó a deducir después (LISR 31, quinto párrafo) o cambió el por ciento, escriba la deducción "
            "acumulada real en «Captura».",
            "Al enajenar un activo, la plantilla deduce la parte aún no deducida (LISR 31, sexto párrafo) y no calcula la "
            "ganancia o pérdida por la enajenación. La excepción son los bienes parcialmente deducibles (penúltimo párrafo "
            "del 31 y LISR 36, fr. II): un automóvil cuyo monto original excede el máximo ($175,000, o $250,000 si es "
            "eléctrico o híbrido) deduce sólo los meses completos de uso del ejercicio. Un automóvil de monto original "
            "igual o menor que el máximo es totalmente deducible y deduce la parte aún no deducida (hasta la versión "
            "1.2.0 la plantilla lo trataba como parcialmente deducible). Si el bien dejó de ser útil, deja un peso sin "
            "deducir.",
            "No revisa si el bien es deducible (LISR 27 y 28), las reglas de casas habitación, comedores y aviones del "
            "Reglamento, la deducción inmediata ni los estímulos. Desde el 1 de enero de 2027 cambian los montos del "
            "artículo 36 (cumplida.com/reforma-fiscal-2027): esta plantilla es para el ejercicio 2026.",
        ],
        [
            ("Captura", "Datos generales, criterio del factor, activos y los INPC que falten."),
            ("Cálculo", "Un renglón por activo con cada paso a la vista."),
            ("Resumen", "Totales por rubro y la deducción que pasa a la anual, con firmas."),
            ("Catálogo", "Tipos de bien con su por ciento máximo, su fundamento y su monto máximo."),
            ("INPC", "Los INPC publicados en el DOF y los que agregue usted."),
        ],
        "Cumplida arma este papel de trabajo con los CFDI de las adquisiciones que descarga del SAT y le avisa cuando la "
        "deducción de inversiones de la declaración no cuadra. Conózcala en cumplida.com/herramientas.",
        datos_fuente=f"Los INPC vienen de la biblioteca abierta recargos-y-actualizacion de Cumplida (publicados en el DOF, "
                     f"cotejados el 1 de diciembre de 2026). Los artículos se leyeron el {FECHA_LECTURA} en la Biblioteca "
                     "fiscal de Cumplida, en su texto vigente al 31 de diciembre de 2026.",
    )
    cap = wb.create_sheet("Captura")
    cal = wb.create_sheet("Cálculo")
    res = wb.create_sheet("Resumen")
    cat = wb.create_sheet("Catálogo")

    # ------------------------------------------------------------------------------------------------ Catálogo
    anchos(cat, {"A": 2, "B": 62, "C": 10, "D": 34, "E": 24, "F": 14, "G": 6})
    unir(cat, "B2:F2", "Tipos de bien y por cientos máximos", "titulo")
    alto(cat, 2, 30)
    unir(cat, "B3:F3", f"LISR 33, 34, 35 y 36, en su texto vigente al 31 de diciembre de 2026 (leídos el {FECHA_LECTURA}).", "nota")
    for col, t in zip("BCDEFG", ["Tipo de bien", "% máximo", "Fundamento", "Rubro del resumen", "Monto máximo", "Auto"]):
        pon(cat, f"{col}5", t, "encabezado" if col != "B" else "encabezado_izq")
    for i, (n, p, fu, ru, tope, auto) in enumerate(CATALOGO):
        r = 6 + i
        pon(cat, f"B{r}", n, "dato")
        pon(cat, f"C{r}", p / 100, "dato", "0%")
        pon(cat, f"D{r}", fu, "dato")
        pon(cat, f"E{r}", ru, "dato")
        pon(cat, f"F{r}", tope or None, "dato", "#,##0;;")
        pon(cat, f"G{r}", auto, "dato", '"Sí";;"No"')
    fin_cat = 5 + len(CATALOGO)
    for nom, col in (("TipoNombre", "B"), ("TipoPct", "C"), ("TipoFund", "D"), ("TipoRubro", "E"), ("TipoTope", "F"), ("TipoAuto", "G")):
        nombre(wb, nom, f"Catálogo!${col}$6:${col}${fin_cat}")
    unir(cat, f"B{fin_cat + 2}:F{fin_cat + 2}",
         "LISR 35, último párrafo: si se dedica a dos o más actividades, se aplica el por ciento de la actividad en la que "
         "obtuvo más ingresos en el ejercicio inmediato anterior. LISR 31, cuarto párrafo: puede aplicar un por ciento "
         "menor; el elegido es obligatorio y sólo puede cambiarse en los términos de ese párrafo.", "nota")
    alto(cat, fin_cat + 2, 40)
    preparar(cat, TITULO, area=f"A1:G{fin_cat + 2}", filas_titulo="5:5")
    proteger(cat)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 5, "C": 30, "D": 44, "E": 9, "F": 12, "G": 12, "H": 15, "I": 15, "J": 12, "K": 16, "L": 2})
    unir(cap, "B2:K2", TITULO + " · captura", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:K3", "Celdas color crema: lo que llena usted. Los datos de ejemplo son inventados: bórrelos y escriba los suyos.",
         "subtitulo")
    for r, et, v, fmt in ((5, "Contribuyente", "Comercializadora Ejemplo, S.A. de C.V.", None), (6, "RFC", "ZZZ991231AB2", None),
                          (7, "Ejercicio", EJERCICIO, "0")):
        unir(cap, f"B{r}:C{r}", et, "etiqueta")
        pon(cap, f"D{r}", v, "entrada", fmt)
    validar_numero(cap, "D7", 2018, 2100, entero=True, titulo="Ejercicio", mensaje="Año del ejercicio (AAAA).")
    nombre(wb, "Contribuyente", "Captura!$D$5")
    nombre(wb, "RFCContribuyente", "Captura!$D$6")
    nombre(wb, "Ejercicio", "Captura!$D$7")
    I.captura_criterios(wb, cap, 8, col_etq="B", col_val="D", union_etq="C")
    unir(cap, "F5:K9", "Cómo se llena: el tipo de bien de la lista fija el por ciento máximo y, en automóviles y aviones, el "
                       "monto máximo. Deje en blanco el «% elegido» para usar el máximo. «Inicio de uso» sólo si empezó a "
                       "usarse después de adquirirse. «Deducción acumulada» sólo si es distinta de la que resulta de deducir "
                       "desde el primer mes completo de uso con el mismo por ciento. Baja: la fecha y el motivo.", "nota")
    heads = ["#", "Descripción del activo", "Tipo de bien", "% elegido", "Adquisición", "Inicio de uso",
             "Monto original de la inversión", "Deducción acumulada al inicio", "Fecha de baja", "Motivo de la baja"]
    for col, t in zip("BCDEFGHIJK", heads):
        pon(cap, f"{col}{F0 - 1}", t, "encabezado")
    alto(cap, F0 - 1, 40)
    for k in range(N_ACT):
        r = F0 + k
        e = EJEMPLO[k] if k < len(EJEMPLO) else (None,) * 9
        pon(cap, f"B{r}", k + 1, "formula_c")
        pon(cap, f"C{r}", e[0], "entrada_texto")
        pon(cap, f"D{r}", e[1], "entrada_texto")
        pon(cap, f"E{r}", e[2], "entrada", "0%")
        pon(cap, f"F{r}", e[3], "entrada", FMT_FECHA)
        pon(cap, f"G{r}", e[4], "entrada", FMT_FECHA)
        pon(cap, f"H{r}", e[5], "entrada", FMT_PESOS)
        pon(cap, f"I{r}", e[6], "entrada", FMT_PESOS)
        pon(cap, f"J{r}", e[7], "entrada", FMT_FECHA)
        pon(cap, f"K{r}", e[8], "entrada")
        alto(cap, r, 27)
    fin = F0 + N_ACT - 1
    validar_lista(cap, f"D{F0}:D{fin}", formula="TipoNombre", titulo="Tipo de bien", mensaje="Elija el tipo de bien del catálogo.")
    validar_lista(cap, f"K{F0}:K{fin}", MOTIVOS, titulo="Motivo de la baja", mensaje="Enajenación o dejó de ser útil.")
    validar_numero(cap, f"E{F0}:E{fin}", 0, 1, titulo="% elegido", mensaje="Un por ciento igual o menor al máximo (vacío = máximo).")
    validar_fecha(cap, f"F{F0}:G{fin} J{F0}:J{fin}")
    validar_numero(cap, f"H{F0}:I{fin}", 0, None, titulo="Importe", mensaje="Un importe en pesos, de 0 en adelante.")
    sig, captura_inpc = I.bloque_captura(cap, fin + 3, "E")
    pie_visible(cap, sig + 1, "B", "K")
    preparar(cap, TITULO, area=f"A1:L{sig + 1}", horizontal=True, filas_titulo=f"{F0 - 1}:{F0 - 1}", congelar=f"D{F0}")
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Cálculo
    anchos(cal, {"A": 2, "B": 4, "C": 26, "D": 8, "E": 8, "F": 14, "G": 7, "H": 14, "I": 14, "J": 7, "K": 14, "L": 13, "M": 13,
                 "N": 9, "O": 9, "P": 8, "Q": 14, "R": 14, "S": 34, "T": 2, **{c: 8 for c in "UVWXYZ"}, "AA": 8, "AB": 18})
    unir(cal, "B2:S2", TITULO + " · cálculo por activo", "titulo")
    alto(cal, 2, 30)
    unir(cal, "B3:S3", '=Contribuyente&" · "&RFCContribuyente&" · ejercicio "&Ejercicio&" · índices: "&CriterioINPC&" · "&Diezmilesimo',
         "subtitulo")
    unir(cal, "B4:S4", "=IF(COUNTIF(S{0}:S{1},\"*Falta el INPC*\")>0,{2},\"\")".format(
        F0, fin, lit("Falta un INPC: escríbalo en «Captura», INPC que no trae la hoja «INPC». Mientras falte, ese activo no "
                     "suma deducción actualizada.")), "aviso")
    grupos = [("B", "C", "Activo"), ("D", "F", "Monto deducible"), ("G", "I", "Antes del ejercicio"),
              ("J", "K", "Deducción histórica"), ("L", "P", "Actualización (LISR 31, 7o. y 8o. párrafos)"),
              ("Q", "S", "Resultado")]
    for a, b, t in grupos:
        unir(cal, f"{a}{F0 - 2}:{b}{F0 - 2}", t, "subencabezado_c")
    heads = {"B": "#", "C": "Descripción", "D": "% máx.", "E": "% aplic.", "F": "Monto original deducible", "G": "Meses de uso",
             "H": "Deducción acumulada", "I": "Pendiente al inicio", "J": "Meses de uso", "K": "Del ejercicio",
             "L": "Mes de adquisición", "M": "Último mes de la 1a. mitad", "N": "INPC antiguo", "O": "INPC reciente",
             "P": "Factor", "Q": "Deducción actualizada", "R": "Pendiente al cierre (histórico)", "S": "Observación",
             "U": "Mes adq.", "V": "1er mes uso", "W": "Mes baja", "X": "¿Baja en ej.?", "Y": "Inicio en ej.", "Z": "Meses en ej.",
             "AA": "Mes 1a. mitad", "AB": "Rubro"}
    for col, t in heads.items():
        pon(cal, f"{col}{F0 - 1}", t, "encabezado")
    unir(cal, f"U{F0 - 2}:AB{F0 - 2}", "Auxiliares (meses contados como año × 12 + mes − 1)", "subencabezado_c")
    alto(cal, F0 - 1, 40)
    EI, EF = "(Ejercicio*12)", "(Ejercicio*12+11)"
    for k in range(N_ACT):
        r = F0 + k
        c = lambda col: f"Captura!{col}{r}"  # noqa: E731
        vac = f'{c("H")}=""'

        def f(expr):
            return f'=IF({vac},"",{expr})'
        tipo = c("D")
        pon(cal, f"B{r}", k + 1, "formula_c")
        pon(cal, f"C{r}", f'=IF({vac},"",{c("C")}&"")', "formula_texto")
        cal[f"C{r}"].font = fuente(size=9)
        # auxiliares
        pon(cal, f"U{r}", f(f'IF(ISNUMBER({c("F")}),YEAR({c("F")})*12+MONTH({c("F")})-1,"")'), "formula", "0")
        uso = f'IF(ISNUMBER({c("G")}),{c("G")},{c("F")})'
        pon(cal, f"V{r}", f(f'IF(ISNUMBER({c("F")}),YEAR({uso})*12+MONTH({uso})-1+IF(DAY({uso})=1,0,1),"")'), "formula", "0")
        pon(cal, f"W{r}", f(f'IF(ISNUMBER({c("J")}),YEAR({c("J")})*12+MONTH({c("J")})-1,99999)'), "formula", "0")
        pon(cal, f"X{r}", f(f"IF(AND(W{r}>={EI},W{r}<={EF}),1,0)"), "formula", "0")
        pon(cal, f"Y{r}", f(f"IF(V{r}=\"\",\"\",MAX(V{r},{EI}))"), "formula", "0")
        pon(cal, f"Z{r}", f(f"IF(Y{r}=\"\",0,MAX(0,MIN({EF}+1,W{r})-Y{r}))"), "formula", "0")
        pon(cal, f"AA{r}", f(f"IF(Y{r}=\"\",\"\",Y{r}+INT(Z{r}/2)-1)"), "formula", "0")
        pon(cal, f"AB{r}", f(f"IFERROR(INDEX(TipoRubro,MATCH({tipo},TipoNombre,0)),\"\")"), "formula_texto")
        # cálculo
        pon(cal, f"D{r}", f(f"IFERROR(INDEX(TipoPct,MATCH({tipo},TipoNombre,0)),\"\")"), "formula", "0%")
        pon(cal, f"E{r}", f(f'IF(D{r}="","",IF(ISNUMBER({c("E")}),MIN({c("E")},D{r}),D{r}))'), "formula", "0%")
        tope = f"IFERROR(INDEX(TipoTope,MATCH({tipo},TipoNombre,0)),0)"
        pon(cal, f"F{r}", f(f'IF(N({tope})>0,MIN({c("H")},{tope}),{c("H")})'), "formula", FMT_PESOS)
        pon(cal, f"G{r}", f(f'IF(V{r}="",0,MAX(0,MIN({EI},W{r})-V{r}))'), "formula", "0")
        pon(cal, f"H{r}", f(f'IF(ISNUMBER({c("I")}),{c("I")},IF(E{r}="",0,MIN(F{r},ROUND(F{r}*E{r}*G{r}/12,2))))'), "formula", FMT_PESOS)
        pon(cal, f"I{r}", f(f"MAX(0,F{r}-H{r})"), "formula", FMT_PESOS)
        pon(cal, f"J{r}", f(f"IF(W{r}<{EI},0,Z{r})"), "formula", "0")
        auto = f"IFERROR(INDEX(TipoAuto,MATCH({tipo},TipoNombre,0)),0)"
        # Parcialmente deducible (LISR 36, fr. II): automóvil cuyo monto original excede el máximo. Sólo a éste el
        # penúltimo párrafo del 31 le quita la parte aún no deducida al enajenarlo; hasta la 1.2.0 se aplicaba a todo
        # automóvil, aunque su monto original fuera igual o menor que el máximo.
        parcial = f'AND({auto}=1,N({tope})>0,{c("H")}>N({tope}))'
        meses = f"MIN(I{r},ROUND(F{r}*N(E{r})*J{r}/12,2))"
        pon(cal, f"K{r}", f(f'IF(OR(W{r}<{EI},E{r}=""),0,IF(X{r}=1,IF({c("K")}="{MOTIVOS[1]}",MAX(0,I{r}-1),'
                            f'IF(AND({c("K")}="{MOTIVOS[0]}",NOT({parcial})),I{r},{meses})),{meses}))'), "formula", FMT_PESOS)
        pon(cal, f"L{r}", f(f'IF(U{r}="","",{I.mes_texto(f"U{r}")})'), "formula_texto")
        pon(cal, f"M{r}", f(f'IF(K{r}=0,"",{I.mes_texto(f"AA{r}")})'), "formula_texto")
        for col in "LM":
            cal[f"{col}{r}"].font = fuente(size=8)
        pon(cal, f"N{r}", f(f'IF(K{r}=0,"",{I.valor(f"U{r}")})'), "formula", "0.000;-0.000;\"falta\"")
        pon(cal, f"O{r}", f(f'IF(K{r}=0,"",{I.valor(f"AA{r}")})'), "formula", "0.000;-0.000;\"falta\"")
        pon(cal, f"P{r}", f(f'IF(K{r}=0,"",IF(OR(N{r}=0,O{r}=0),"",MAX(1,{I.ajustar(f"O{r}/N{r}")})))'), "formula", "0.0000")
        pon(cal, f"Q{r}", f(f"IF(ISNUMBER(P{r}),ROUND(K{r}*P{r},2),0)"), "formula_b", FMT_PESOS)
        pon(cal, f"R{r}", f(f"I{r}-K{r}"), "formula", FMT_PESOS)
        obs = (f'IF(D{r}="","Elija el tipo de bien. ","")'
               f'&IF(NOT(ISNUMBER({c("F")})),"Falta la fecha de adquisición. ","")'
               f'&IF(AND(ISNUMBER({c("E")}),D{r}<>""),IF({c("E")}>D{r},"El % elegido excede el máximo: se usa el máximo. ",""),"")'
               f'&IF(W{r}<{EI},"Dado de baja antes del ejercicio. ","")'
               f'&IF(AND(X{r}=1,{c("K")}=""),"Escriba el motivo de la baja. ","")'
               f'&IF(AND(X{r}=1,{c("K")}="{MOTIVOS[0]}",NOT({parcial})),"Enajenado: se deduce lo no deducido; la ganancia no se calcula. ","")'
               f'&IF(AND(X{r}=1,{c("K")}="{MOTIVOS[0]}",{parcial}),"Automóvil parcialmente deducible enajenado: sólo los meses de uso. ","")'
               f'&IF(AND(X{r}=1,{c("K")}="{MOTIVOS[1]}"),"Dejó de ser útil: queda un peso sin deducir. ","")'
               f'&IF(AND(K{r}>0,N{r}=0),"Falta el INPC de "&{I.mes_texto(f"U{r}")}&". ","")'
               f'&IF(AND(K{r}>0,O{r}=0),"Falta el INPC de "&{I.mes_texto(f"AA{r}")}&". ","")'
               f'&IF(AND(I{r}=0,W{r}>={EI},D{r}<>""),"Totalmente deducido. ","")'
               f'&IF(AND(N({tope})>0,{c("H")}>N({tope})),"Monto original topado (LISR 36). ","")')
        pon(cal, f"S{r}", f(obs), "formula_texto")
        cal[f"S{r}"].font = fuente(size=8)
        for col in "UVWXYZ":
            cal[f"{col}{r}"].font = fuente(size=8, color="67645C")
        cal[f"AA{r}"].font = fuente(size=8, color="67645C")
        cal[f"AB{r}"].font = fuente(size=8, color="67645C")
        alto(cal, r, 30)
    rt = fin + 1
    unir(cal, f"B{rt}:E{rt}", "Totales", "total_etiqueta")
    for col in "FHIKQR":
        pon(cal, f"{col}{rt}", f"=SUM({col}{F0}:{col}{fin})", "total", FMT_PESOS)
    for col in "GJLMNOPS":
        pon(cal, f"{col}{rt}", "", "total")
    semaforo(cal, f"S{F0}:S{fin}", [(f'ISNUMBER(SEARCH("Falta",S{F0}))', "mal")])
    pie_visible(cal, rt + 2, "B", "S")
    preparar(cal, TITULO, area=f"A1:S{rt + 2}", horizontal=True, filas_titulo=f"{F0 - 2}:{F0 - 1}", congelar=f"D{F0}")
    proteger(cal)

    # ------------------------------------------------------------------------------------------------ Resumen
    anchos(res, {"A": 2, "B": 32, "C": 16, "D": 16, "E": 16, "F": 16, "G": 2})
    unir(res, "B2:F2", "Deducción de inversiones del ejercicio", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:F3", '=Contribuyente&" · RFC "&RFCContribuyente&" · ejercicio "&Ejercicio', "subtitulo")
    alto(res, 3, 20)
    unir(res, "B4:F4", '="Índices del factor: "&CriterioINPC&" · "&Diezmilesimo&" (CFF 17-A, último párrafo)"', "nota_1")
    for col, t in zip("BCDEF", ["Rubro", "Monto original deducible", "Deducción histórica del ejercicio",
                                "Deducción actualizada del ejercicio", "Pendiente de deducir al cierre"]):
        pon(res, f"{col}6", t, "encabezado" if col != "B" else "encabezado_izq")
    alto(res, 6, 40)
    for i, ru in enumerate(RUBROS):
        r = 7 + i
        pon(res, f"B{r}", ru, "formula_texto")
        for col, src in zip("CDEF", "FKQR"):
            pon(res, f"{col}{r}", f'=SUMIF(Cálculo!$AB${F0}:$AB${fin},$B{r},Cálculo!{src}${F0}:{src}${fin})', "formula", FMT_PESOS)
        alto(res, r, 20)
    rt = 7 + len(RUBROS)
    pon(res, f"B{rt}", "Total", "total_etiqueta")
    for col in "CDEF":
        pon(res, f"{col}{rt}", f"=SUM({col}7:{col}{rt - 1})", "total", FMT_PESOS)
    alto(res, rt, 22)
    r = rt + 2
    unir(res, f"B{r}:D{r}", "Deducción de inversiones que pasa al papel de trabajo de la anual (LISR 25, fr. IV, y 31)",
         "etiqueta_b")
    pon(res, f"E{r}", f"=E{rt}", "total", FMT_PESOS)
    alto(res, r, 30)
    unir(res, f"B{r + 1}:F{r + 1}", f'=IF(Cálculo!B4<>"",{lit("Falta un INPC: el total no incluye la deducción actualizada de esos activos. Vea «Cálculo».")},"")',
         "aviso")
    unir(res, f"B{r + 2}:F{r + 2}", "La deducción actualizada es la histórica multiplicada por el factor desde el mes de "
                                    "adquisición hasta el último mes de la primera mitad del periodo de uso en el ejercicio "
                                    "(LISR 31, séptimo párrafo); el factor menor que 1 se toma como 1 (CFF 17-A).", "nota")
    alto(res, r + 2, 30)
    rf = r + 5
    linea = Border(bottom=Side(style="thin", color=AZUL))
    for col, t in (("B", "Elaboró"), ("E", "Revisó")):
        pon(res, f"{col}{rf}", "", "texto")
        res[f"{col}{rf}"].border = linea
        pon(res, f"{col}{rf + 1}", f"{t}: nombre, firma y fecha", "nota_1")
    res[f"C{rf}"].border = linea
    res[f"F{rf}"].border = linea
    alto(res, rf, 34)
    unir(res, f"B{rf + 3}:F{rf + 3}", "Membrete del despacho: _______________________________________________", "nota_1")
    pie_visible(res, rf + 5, "B", "F")
    preparar(res, TITULO, area=f"A1:G{rf + 5}", ajustar_alto=True)
    proteger(res)

    I.hoja_inpc(wb, TITULO, captura_inpc)
    for ws in (cap, cal, res):
        ws.sheet_properties.tabColor = None
    res.sheet_properties.tabColor = AZUL
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
