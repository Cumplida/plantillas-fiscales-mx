"""Genera plantillas/plazos-en-dias-habiles.xlsx: plazos fiscales en días hábiles (CFF, artículo 12).

    python3 generar/plazos-en-dias-habiles.py

Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt
import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_FECHA, FMT_ENTERO, MAL, PAPEL, ESTILOS, enlazar, alto, alto_para, anchos, fecha_larga_formula,
                   fuente, guardar, hoja_leame, libro, lit, nombre, pie_visible, pon, preparar, proteger, relleno, semaforo,
                   unir, validar_fecha, validar_lista, validar_numero)
from inhabiles import ANIO_FINAL, ANIO_INICIAL, tabla
from openpyxl.styles import Alignment

ARCHIVO = "plazos-en-dias-habiles.xlsx"
TITULO = "Plazos en días hábiles"

TIPOS = [
    "Plazo desde una notificación",
    "Sumar días hábiles a una fecha",
    "Contar días hábiles entre dos fechas",
    "Vencimiento en una fecha determinada",
    "Plazo en meses o años",
]
MODOS = ["Trámite, recurso o requerimiento", "Declaración o pago de contribuciones"]
EXTRA = 15  # días adicionales que puede agregar usted
REVISAR = 10  # fechas que puede revisar
FILAS_SALTADOS = 30
FMT_FECHA_O_VACIO = "dd/mm/yyyy;;"
ULTIMO_ANIO_SAT = 2026


def construir():
    dias, datos = tabla()
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "Cuente un plazo fiscal en días hábiles desde una fecha o una notificación, con los días inhábiles y las "
        "vacaciones del SAT incluidos, y vea qué días no se contaron y por qué.",
        "Calcula cuándo vence un plazo fijado en días hábiles (por ejemplo, los 30 días para un recurso de revocación "
        "o los 10 días de un requerimiento), cuántos días hábiles hay entre dos fechas, cuándo vence un plazo que cae "
        "en día inhábil y cuándo termina un plazo en meses o años. Descuenta sábados, domingos, los días del artículo "
        "12 del CFF y los días inhábiles y periodos de vacaciones que el SAT publica en la regla 2.1.6 de la "
        "Resolución Miscelánea Fiscal; en plazos para declarar o pagar, las vacaciones del SAT cuentan como hábiles.",
        [
            "En la hoja «Captura», elija qué quiere calcular y escriba la fecha y los días (o los meses). Elija si es "
            "un trámite o una declaración o pago.",
            "Si sabe de un día inhábil que la plantilla no trae (uno que el SAT publique después, o uno de una "
            "autoridad local), agréguelo en la sección 3.",
            "Vea en la hoja «Resultado» la fecha de vencimiento, los días entre semana que no se contaron con su "
            "motivo y los avisos. La sección 4 de «Captura» le dice si una fecha es hábil.",
        ],
        [
            ("CFF, artículo 12, vigente desde el 1 de enero de 2022 (DOF del 12 de noviembre de 2021): días que no se "
             "cuentan, vacaciones del SAT, plazos por mes o por año y prórroga al siguiente día hábil.",
             "https://cumplida.com/biblioteca/ley/cff/12?fecha=2026-12-01"),
            ("CFF, artículo 135: las notificaciones surten efectos al día hábil siguiente en que fueron hechas.",
             "https://cumplida.com/biblioteca/ley/cff/135?fecha=2026-12-01"),
            ("RMF de cada año, regla 2.1.6: días inhábiles y vacaciones generales del SAT de 2022 a 2026 (la "
             "publicación del DOF de cada día está en la hoja «Datos»).", None),
        ],
        [
            f"Trae los días inhábiles del SAT de {ANIO_INICIAL} a {ULTIMO_ANIO_SAT}. Para fechas de {ULTIMO_ANIO_SAT + 1} "
            f"y {ANIO_FINAL} sólo descuenta sábados, domingos y los días del artículo 12, y lo avisa. Antes de "
            f"{ANIO_INICIAL} o después de {ANIO_FINAL} no calcula.",
            "Al 1 de diciembre de 2026 el SAT no había publicado su segundo periodo de vacaciones de 2026: si ya se "
            "publicó, agréguelo en la sección 3 de «Captura».",
            "No considera días en que una oficina en particular cierre, la habilitación de días inhábiles ni la "
            "suspensión de plazos por fuerza mayor; tampoco las reglas propias de un tribunal o de otra ley.",
            "El cálculo de un plazo desde una notificación supone que la notificación se hizo en la fecha escrita; "
            "las notificaciones electrónicas tienen reglas propias de cuándo se tienen por hechas.",
        ],
        [
            ("Captura", "Lo que llena usted: el tipo de cálculo, la fecha, los días, los días inhábiles adicionales y las "
                        "fechas que quiera revisar."),
            ("Resultado", "La fecha de vencimiento, cómo se calculó, los avisos y la lista de días que no se contaron."),
            ("Datos", "Los días entre semana que no se cuentan, con su motivo, su fundamento y su publicación en el DOF."),
        ],
        "Cumplida cuenta estos plazos sola para cada requerimiento y cada acto que llega al buzón de sus clientes, y "
        "le avisa antes de que venzan. Conózcala en cumplida.com/herramientas.",
        datos_fuente="Los días del SAT vienen de la biblioteca abierta dias-habiles-fiscales de Cumplida "
                     "(github.com/Cumplida/dias-habiles-fiscales), cotejada contra la regla 2.1.6 de cada año.",
    )

    cap = wb.create_sheet("Captura")
    res = wb.create_sheet("Resultado")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    anchos(dat, {"A": 12, "B": 11, "C": 15, "D": 52, "E": 44, "F": 13, "G": 13, "H": 9, "I": 9, "J": 9})
    unir(dat, "A1:G1", "Días entre semana que no se cuentan en los plazos fiscales", "seccion")
    alto(dat, 1, 22)
    unir(dat, "A2:G2",
         f"Feriados: CFF, artículo 12 ({ANIO_INICIAL} a {ANIO_FINAL}). Días inhábiles y vacaciones del SAT: regla 2.1.6 de "
         f"la RMF de cada año ({ANIO_INICIAL} a {ULTIMO_ANIO_SAT}), con corte al {datos['fecha_de_corte']}. Fuente: "
         "github.com/Cumplida/dias-habiles-fiscales. Las columnas F a J las usan las fórmulas.", "nota")
    alto(dat, 2, 38)
    enc = ["Fecha", "Día", "Tipo (liga al DOF)", "Motivo", "Fundamento", "Para trámites", "Para declaraciones", "Sólo vacaciones",
           "En el periodo", "Orden"]
    for i, t in enumerate(enc):
        pon(dat, f"{'ABCDEFGHIJ'[i]}4", t, "encabezado")
    alto(dat, 4, 30)
    dias_semana = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
    f = 5
    for d in dias:
        pon(dat, f"A{f}", d["fecha"], "dato", FMT_FECHA)
        pon(dat, f"B{f}", dias_semana[d["fecha"].weekday()], "dato")
        c = pon(dat, f"C{f}", d["tipo"], "dato_texto")
        if d["url"]:  # la liga va en la celda corta: LibreOffice no ajusta el texto de una celda con liga
            enlazar(c, d["url"])
            c.font = fuente(size=9, color="1F4E99", underline="single")
        pon(dat, f"D{f}", d["motivo"], "dato_texto")
        pon(dat, f"E{f}", d["fundamento"], "dato_texto")
        pon(dat, f"F{f}", d["fecha"], "dato", FMT_FECHA_O_VACIO)
        pon(dat, f"G{f}", d["fecha"] if d["cuenta_en_declaraciones"] else 0, "dato", FMT_FECHA_O_VACIO)
        pon(dat, f"H{f}", 0 if d["cuenta_en_declaraciones"] else 1, "dato", FMT_ENTERO)
        alto(dat, f, 24 if len(d["fundamento"]) > 46 or len(d["motivo"]) > 52 else 15)
        f += 1
    primera_extra = f
    for k in range(EXTRA):
        r_cap = 20 + k
        pon(dat, f"A{f}", f'=IF(ISNUMBER(Captura!C{r_cap}),INT(Captura!C{r_cap}),0)', "dato", FMT_FECHA_O_VACIO)
        pon(dat, f"B{f}", f'=IF(A{f}>0,CHOOSE(WEEKDAY(A{f},2),"lunes","martes","miércoles","jueves","viernes","sábado","domingo"),"")', "dato")
        pon(dat, f"C{f}", f'=IF(A{f}>0,"Adicional","")', "dato_texto")
        pon(dat, f"D{f}", f'=IF(A{f}>0,IF(Captura!D{r_cap}="","Día inhábil agregado por usted",Captura!D{r_cap}),"")', "dato_texto")
        pon(dat, f"E{f}", f'=IF(A{f}>0,"Indicado por quien hace el cálculo","")', "dato_texto")
        pon(dat, f"F{f}", f"=A{f}", "dato", FMT_FECHA_O_VACIO)
        pon(dat, f"G{f}", f"=A{f}", "dato", FMT_FECHA_O_VACIO)
        pon(dat, f"H{f}", 0, "dato", FMT_ENTERO)
        f += 1
    ultima = f - 1
    for r in range(5, ultima + 1):
        pon(dat, f"I{r}", f'=IF(AND(A{r}>PerDesde,A{r}<=PerHasta,A{r}>0,OR(EsTramite,G{r}>0)),1,0)', "dato", FMT_ENTERO)
        pon(dat, f"J{r}", f"=I{r}" if r == 5 else f"=J{r - 1}+I{r}", "dato", FMT_ENTERO)
    nombre(wb, "HolTram", f"Datos!$F$5:$F${ultima}")
    nombre(wb, "HolDecl", f"Datos!$G$5:$G${ultima}")
    nombre(wb, "DiasFecha", f"Datos!$A$5:$A${ultima}")
    nombre(wb, "DiasMotivo", f"Datos!$D$5:$D${ultima}")
    nombre(wb, "DiasTipo", f"Datos!$C$5:$C${ultima}")
    nombre(wb, "DiasFund", f"Datos!$E$5:$E${ultima}")
    nombre(wb, "DiasSoloVac", f"Datos!$H$5:$H${ultima}")
    nombre(wb, "DiasOrden", f"Datos!$J$5:$J${ultima}")
    preparar(dat, TITULO, area=f"A1:G{ultima}", filas_titulo="4:4", congelar="A5")
    dat.auto_filter.ref = f"A4:G{ultima}"
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 2, "B": 40, "C": 16, "D": 16, "E": 56, "F": 2})
    unir(cap, "B2:E2", "Plazos en días hábiles", "titulo")
    alto(cap, 2, 30)
    unir(cap, "B3:E3", "Llene las celdas color crema. El resultado está en la hoja «Resultado».", "subtitulo")

    def seccion(fila, texto):
        unir(cap, f"B{fila}:E{fila}", texto, "seccion")
        alto(cap, fila, 22)

    def ayuda(fila, texto):
        unir(cap, f"D{fila}:E{fila}", texto, "nota_c")
        alto_para(cap, fila, texto, 70, tam=9, minimo=20)

    seccion(5, "1. Qué quiere calcular")
    pon(cap, "B6", "Cálculo", "etiqueta_b")
    unir(cap, "C6:D6", TIPOS[0], "entrada")
    cap["D6"].fill = relleno("FFF7E0")
    validar_lista(cap, "C6", TIPOS, titulo="Tipo de cálculo", mensaje="Elija qué quiere calcular.")
    pon(cap, "E6", "Elija de la lista.", "nota")
    seccion(8, "2. Datos del plazo")
    filas = [
        (9, "Fecha de inicio, de notificación o fecha determinada", "entrada", dt.date(2026, 3, 26), FMT_FECHA,
         "La fecha de inicio no se cuenta: el día 1 del plazo es el primer día hábil siguiente."),
        (10, "Días hábiles del plazo", "entrada", 30, "0",
         "Para «Plazo desde una notificación» y «Sumar días hábiles a una fecha»."),
        (11, "Fecha final", "entrada", None, FMT_FECHA, "Sólo para «Contar días hábiles entre dos fechas»."),
        (12, "Meses del plazo (un año son 12 meses)", "entrada", None, "0", "Sólo para «Plazo en meses o años»."),
        (13, "Tipo de plazo", "entrada", MODOS[0], None,
         "En plazos para presentar declaraciones o pagar contribuciones, las vacaciones del SAT son días hábiles (CFF 12, "
         "segundo párrafo)."),
        (14, "¿El último día se paga en un banco?", "entrada", "No", None,
         "Si el plazo para pagar en una institución de crédito vence en viernes, se prorroga al siguiente día hábil (CFF 12). "
         "Sólo para «Vencimiento en una fecha determinada»."),
    ]
    for r, etiqueta, tipo, valor, fmt, txt in filas:
        pon(cap, f"B{r}", etiqueta, "etiqueta")
        pon(cap, f"C{r}", valor, tipo, fmt)
        ayuda(r, txt)
    validar_fecha(cap, "C9 C11", desde=dt.date(ANIO_INICIAL, 1, 1), hasta=dt.date(ANIO_FINAL, 12, 31),
                  mensaje=f"Escriba una fecha entre {ANIO_INICIAL} y {ANIO_FINAL} (dd/mm/aaaa).")
    validar_numero(cap, "C10", 0, 3650, entero=True, titulo="Días hábiles", mensaje="Un número entero de días, de 0 en adelante.")
    validar_numero(cap, "C12", 1, 120, entero=True, titulo="Meses", mensaje="Un número entero de meses, de 1 a 120.")
    validar_lista(cap, "C13", MODOS, titulo="Tipo de plazo", mensaje="¿Es un trámite o una declaración o pago?")
    validar_lista(cap, "C14", ["Sí", "No"], titulo="Pago en banco")
    cap.merge_cells("C13:D13")
    seccion(16, "3. Días inhábiles adicionales (opcional)")
    unir(cap, "B17:E17",
         "Agregue los días que el SAT publique después de esta versión (por ejemplo, sus vacaciones de diciembre de "
         "2026) o los de una autoridad que deban descontarse. Sólo cuentan los de lunes a viernes.", "nota")
    alto(cap, 17, 26)
    pon(cap, "B19", "", "texto")
    pon(cap, "C19", "Fecha", "encabezado")
    unir(cap, "D19:E19", "Descripción", "encabezado_izq")
    for k in range(EXTRA):
        r = 20 + k
        pon(cap, f"B{r}", f"Día adicional {k + 1}", "nota_1")
        pon(cap, f"C{r}", None, "entrada", FMT_FECHA)
        unir(cap, f"D{r}:E{r}", None, "entrada_texto")
        cap[f"E{r}"].fill = relleno("FFF7E0")
    validar_fecha(cap, f"C20:C{19 + EXTRA}")
    r0 = 21 + EXTRA
    seccion(r0, "4. ¿Es día hábil?")
    unir(cap, f"B{r0 + 1}:E{r0 + 1}", "Escriba una fecha y vea si es hábil para el tipo de plazo elegido arriba, y por qué.",
         "nota")
    pon(cap, f"C{r0 + 2}", "Fecha", "encabezado")
    pon(cap, f"D{r0 + 2}", "¿Hábil?", "encabezado")
    pon(cap, f"E{r0 + 2}", "Motivo", "encabezado_izq")
    ejemplos = [dt.date(2026, 4, 2), dt.date(2026, 7, 22), dt.date(2026, 11, 16)]
    for k in range(REVISAR):
        r = r0 + 3 + k
        pon(cap, f"B{r}", f"Fecha {k + 1}", "nota_1")
        pon(cap, f"C{r}", ejemplos[k] if k < len(ejemplos) else None, "entrada", FMT_FECHA)
        c = f"C{r}"
        en = f"ISNUMBER(MATCH(INT({c}),DiasFecha,0))"
        idx = f"MATCH(INT({c}),DiasFecha,0)"
        es_vac = f"INDEX(DiasSoloVac,{idx})=1"
        pon(cap, f"D{r}",
            f'=IF(NOT(ISNUMBER({c})),"",IF(OR({c}<DATE({ANIO_INICIAL},1,1),{c}>=DATE({ANIO_FINAL + 1},1,1)),"—",IF(WEEKDAY({c},2)>5,"No",IF({en},IF(AND({es_vac},NOT(EsTramite)),"Sí","No"),"Sí"))))',
            "formula_c")
        pon(cap, f"E{r}",
            f'=IF(NOT(ISNUMBER({c})),"",IF(OR({c}<DATE({ANIO_INICIAL},1,1),{c}>=DATE({ANIO_FINAL + 1},1,1)),"Fuera de los datos de esta versión ({ANIO_INICIAL} a {ANIO_FINAL})",IF(WEEKDAY({c},2)=6,"Sábado (CFF 12)",IF(WEEKDAY({c},2)=7,"Domingo (CFF 12)",'
            f'IF({en},IF(AND({es_vac},NOT(EsTramite)),"Vacaciones del SAT: para declarar o pagar es día hábil (CFF 12, segundo párrafo)",'
            f'INDEX(DiasMotivo,{idx})&" ("&INDEX(DiasTipo,{idx})&")"),'
            f'IF(YEAR({c})>{ULTIMO_ANIO_SAT},"Día hábil; no hay días del SAT publicados para "&YEAR({c})&" en esta versión",'
            f'IF(AND(EsTramite,{c}>=DATE(2026,12,1),{c}<=DATE(2026,12,31)),'
            f'"Día hábil; al 1 de diciembre de 2026 el SAT no había publicado sus vacaciones de diciembre","Día hábil")))))))',
            "formula_texto")
        alto(cap, r, 27)
    semaforo(cap, f"D{r0 + 3}:D{r0 + 2 + REVISAR}", [(f'D{r0 + 3}="Sí"', "bien"), (f'D{r0 + 3}="No"', "mal")])
    validar_fecha(cap, f"C{r0 + 3}:C{r0 + 2 + REVISAR}", desde=dt.date(ANIO_INICIAL, 1, 1), hasta=dt.date(ANIO_FINAL, 12, 31))
    fin_cap = r0 + 3 + REVISAR
    pie_visible(cap, fin_cap + 1, "B", "E")
    nombre(wb, "Tipo", "Captura!$C$6")
    nombre(wb, "Fecha", "Captura!$C$9")
    nombre(wb, "Dias", "Captura!$C$10")
    nombre(wb, "FechaFinal", "Captura!$C$11")
    nombre(wb, "Meses", "Captura!$C$12")
    nombre(wb, "Modo", "Captura!$C$13")
    nombre(wb, "Banco", "Captura!$C$14")
    preparar(cap, TITULO, area=f"A1:F{fin_cap + 1}", ajustar_alto=True)
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Resultado
    anchos(res, {"A": 2, "B": 34, "C": 14, "D": 12, "E": 50, "F": 30, "G": 2})
    unir(res, "B2:F2", "Resultado", "titulo")
    alto(res, 2, 30)
    unir(res, "B3:F3", '=Tipo&" · "&Modo', "subtitulo")
    nombre(wb, "EsTramite", "Resultado!$C$30")
    # Cálculo (visible al final de la hoja; las fórmulas de arriba lo usan)
    calc = 26
    unir(res, f"B{calc}:F{calc}", "Cómo se calculó", "seccion")
    alto(res, calc, 22)
    T = "Tipo"
    tram = f'Modo="{MODOS[0]}"'

    def wd(inicio, n):
        return f"IF(EsTramite,WORKDAY.INTL({inicio},{n},1,HolTram),WORKDAY.INTL({inicio},{n},1,HolDecl))"

    filas_calc = [
        (27, "Fecha capturada", "=IF(ISNUMBER(Fecha),INT(Fecha),\"\")", FMT_FECHA,
         "La fecha de inicio, de notificación o la fecha determinada."),
        (28, "¿Fecha dentro de los datos?",
         f'=IF(NOT(ISNUMBER(Fecha)),"Falta la fecha",IF(OR(Fecha<DATE({ANIO_INICIAL},1,1),Fecha>DATE({ANIO_FINAL},12,31)),'
         f'"Fuera de los datos ({ANIO_INICIAL} a {ANIO_FINAL})","Sí"))', None, ""),
        (29, "¿Faltan datos?",
         f'=IF(C28<>"Sí",C28,IF(AND(OR({T}="{TIPOS[0]}",{T}="{TIPOS[1]}"),NOT(ISNUMBER(Dias))),"Faltan los días hábiles",'
         f'IF(AND({T}="{TIPOS[2]}",NOT(ISNUMBER(FechaFinal))),"Falta la fecha final",'
         f'IF(AND({T}="{TIPOS[2]}",ISNUMBER(FechaFinal)),IF(FechaFinal<Fecha,"La fecha final es anterior a la de inicio",'
         f'IF(FechaFinal>DATE({ANIO_FINAL},12,31),"La fecha final está fuera de los datos","No")),'
         f'IF(AND({T}="{TIPOS[4]}",NOT(ISNUMBER(Meses))),"Faltan los meses","No")))))', None, ""),
        (30, "¿Es trámite? (VERDADERO o FALSO)", f"={tram}", None, "Si no, es declaración o pago: las vacaciones del SAT cuentan como hábiles."),
        (31, "Surte efectos la notificación", f'=IF(AND(C29="No",{T}="{TIPOS[0]}"),{wd("C27", 1)},"")', FMT_FECHA,
         "El día hábil siguiente al de la notificación (CFF 135)."),
        (32, "Término sin prórroga (meses o fecha determinada)",
         f'=IF(C29<>"No","",IF({T}="{TIPOS[3]}",C27,IF({T}="{TIPOS[4]}",IF(DAY(EDATE(C27,Meses))<DAY(C27),'
         f'EOMONTH(C27,Meses)+1,EDATE(C27,Meses)),"")))', FMT_FECHA,
         "Plazo en meses: el mismo día del mes que corresponda; si ese día no existe, el primer día del mes siguiente "
         "(CFF 12), que luego se prorroga si es inhábil."),
        (33, "¿Viernes con pago en banco?",
         f'=IF(AND(C29="No",{T}="{TIPOS[3]}",Banco="Sí",ISNUMBER(C32)),IF(WEEKDAY(C32,2)=5,"Sí","No"),"No")', None,
         "Si el pago en banco vence en viernes, se prorroga al siguiente día hábil (CFF 12)."),
        (34, "Vence",
         f'=IF(C29<>"No","",IF({T}="{TIPOS[0]}",{wd("C31", "Dias")},IF({T}="{TIPOS[1]}",{wd("C27", "Dias")},'
         f'IF({T}="{TIPOS[2]}","",IF(C33="Sí",{wd("C32", 1)},{wd("C32-1", 1)})))))', FMT_FECHA,
         "Se suman los días hábiles con WORKDAY.INTL y la lista de días inhábiles de «Datos»."),
        (35, "Días hábiles entre las fechas",
         f'=IF(AND(C29="No",{T}="{TIPOS[2]}"),IF(FechaFinal=C27,0,IF(EsTramite,NETWORKDAYS.INTL(C27+1,INT(FechaFinal),1,HolTram),'
         f'NETWORKDAYS.INTL(C27+1,INT(FechaFinal),1,HolDecl))),"")', FMT_ENTERO,
         "No se cuenta la fecha de inicio; sí la final."),
        (36, "Periodo revisado: desde (excluido)",
         f'=IF(C29<>"No",0,IF(OR({T}="{TIPOS[3]}",{T}="{TIPOS[4]}"),C32-1,C27))', FMT_FECHA_O_VACIO, ""),
        (37, "Periodo revisado: hasta",
         f'=IF(C29<>"No",0,IF({T}="{TIPOS[2]}",INT(FechaFinal),IF(OR({T}="{TIPOS[3]}",{T}="{TIPOS[4]}"),C34-1,C34)))',
         FMT_FECHA_O_VACIO, ""),
    ]
    for r, et, fx, fmt, txt in filas_calc:
        pon(res, f"B{r}", et, "etiqueta")
        pon(res, f"C{r}", fx, "formula", fmt)
        unir(res, f"D{r}:F{r}", txt, "nota_c")
        alto_para(res, r, txt, 80, tam=9, minimo=17)
    nombre(wb, "PerDesde", "Resultado!$C$36")
    nombre(wb, "PerHasta", "Resultado!$C$37")

    # Resultado principal
    pon(res, "B5", '=IF(Tipo="Contar días hábiles entre dos fechas","Días hábiles","Vence el")', "etiqueta_b")
    res["B5"].font = fuente(size=12, bold=True, color=AZUL)
    unir(res, "C5:F5",
         f'=IF(C29<>"No",C29,IF(Tipo="{TIPOS[2]}",C35&IF(C35=1," día hábil"," días hábiles"),{fecha_larga_formula("C34")}))',
         "texto_1")
    res["C5"].font = fuente(size=16, bold=True, color=AZUL)
    res["C5"].fill = relleno(PAPEL)
    alto(res, 5, 32)
    semaforo(res, "C5", [('AND($C$29<>"No",$C$29<>"")', "mal")])
    detalle = [
        (7, "Fecha capturada", "=C27", FMT_FECHA),
        (8, "Surte efectos (sólo notificación)", "=C31", FMT_FECHA),
        (9, "Días hábiles del plazo", f'=IF(OR(Tipo="{TIPOS[0]}",Tipo="{TIPOS[1]}"),Dias,"")', FMT_ENTERO),
        (10, "Término antes de prórroga", "=C32", FMT_FECHA),
        (11, "Fecha de vencimiento", "=C34", FMT_FECHA),
        (12, "Días naturales desde la fecha capturada", '=IF(ISNUMBER(C34),C34-C27,IF(ISNUMBER(C35),INT(FechaFinal)-C27,""))',
         FMT_ENTERO),
        (13, "¿Se prorrogó al siguiente día hábil?",
         f'=IF(AND(ISNUMBER(C32),ISNUMBER(C34)),IF(C34<>C32,"Sí","No"),"")', None),
    ]
    for r, et, fx, fmt in detalle:
        pon(res, f"B{r}", et, "etiqueta")
        pon(res, f"C{r}", fx, "formula", fmt)
    pon(res, "D7", "Fundamento", "etiqueta_b")
    f135 = lit("CFF 135: la notificación surte efectos al día hábil siguiente; desde ahí se cuentan los días hábiles. ")
    fmes = lit("CFF 12: un plazo por mes concluye el mismo día del mes posterior; por año, el mismo día del año siguiente; "
               "si ese día no existe, el primer día del mes siguiente. ")
    fgen = lit("CFF 12: no se cuentan sábados, domingos ni los días que el artículo enumera; tampoco las vacaciones "
               "generales del SAT, salvo en plazos para declarar o pagar. Si el último día es inhábil, el plazo se "
               "prorroga al siguiente día hábil.")
    unir(res, "E7:F13", f'=IF(Tipo="{TIPOS[0]}",{f135},"")&IF(Tipo="{TIPOS[4]}",{fmes},"")&{fgen}', "texto")
    unir(res, "B15:F15", "Avisos", "seccion")
    avisos = [
        f'=IF(AND(C29="No",PerHasta>DATE({ULTIMO_ANIO_SAT},12,31)),'
        + lit(f"No hay días inhábiles ni vacaciones del SAT publicados después de {ULTIMO_ANIO_SAT} en esta versión: sólo "
              "se descontaron sábados, domingos y los días del artículo 12 del CFF. Agregue en «Captura» los que se "
              "publiquen.") + ',"")',
        '=IF(AND(C29="No",EsTramite,PerHasta>=DATE(2026,12,1),PerDesde<DATE(2026,12,31)),'
        + lit(datos["sin_datos_publicados"][0]["nota"] + " Agréguelos en la sección 3 de «Captura».") + ',"")',
        '=IF(AND(C29="No",NOT(EsTramite),SUMPRODUCT((DiasFecha>PerDesde)*(DiasFecha<=PerHasta)*(DiasSoloVac=1))>0),'
        + lit("En el periodo hay vacaciones generales del SAT; para presentar declaraciones y pagar contribuciones esos "
              "días son hábiles (CFF 12, segundo párrafo), por eso se contaron.") + ',"")',
        '=IF(C33="Sí",' + lit("El plazo vencía en viernes y el pago se hace en un banco: se prorrogó al siguiente día "
                              "hábil (CFF 12).") + ',"")',
        f'=IF(AND(C29="No",Tipo="{TIPOS[4]}",ISNUMBER(C32)),IF(DAY(EDATE(C27,Meses))<DAY(C27),"El día "&DAY(C27)&'
        + lit(" no existe en el mes en que concluiría el plazo: el término pasa al primer día del mes siguiente (CFF 12).")
        + ',""),"")',
        '=IF(C29<>"No","Revise la captura: "&C29&".","")',
    ]
    for k, fx in enumerate(avisos):
        r = 16 + k
        unir(res, f"B{r}:F{r}", fx, "aviso")
        alto(res, r, 24)
    unir(res, "B22:F22", '=IF(SUMPRODUCT(--(LEN(B16:B21)>0))=0,"Sin avisos para este cálculo.","")', "nota_1")
    # Días que no se contaron
    t0 = 39
    unir(res, f"B{t0}:F{t0}", "Días entre semana que no se contaron (además de sábados y domingos)", "seccion")
    alto(res, t0, 22)
    unir(res, f"B{t0 + 1}:F{t0 + 1}",
         '=IF(C29<>"No","",IF(MAX(DiasOrden)=0,"Ninguno en el periodo.",MAX(DiasOrden)&IF(MAX(DiasOrden)=1," día"," días")&'
         f'IF(MAX(DiasOrden)>{FILAS_SALTADOS},"; se muestran los primeros {FILAS_SALTADOS}.",".")))', "nota")
    unir(res, f"E{t0 + 2}:F{t0 + 2}", "Motivo y fundamento", "encabezado_izq")
    pon(res, f"B{t0 + 2}", "Fecha", "encabezado")
    pon(res, f"C{t0 + 2}", "Día", "encabezado")
    pon(res, f"D{t0 + 2}", "Tipo", "encabezado")
    for k in range(FILAS_SALTADOS):
        r = t0 + 3 + k
        idx = f"MATCH({k + 1},DiasOrden,0)"
        ok = f"AND($C$29=\"No\",MAX(DiasOrden)>={k + 1})"
        pon(res, f"B{r}", f"=IF({ok},INDEX(DiasFecha,{idx}),\"\")", "formula", FMT_FECHA)
        pon(res, f"C{r}", f'=IF({ok},CHOOSE(WEEKDAY(B{r},2),"lunes","martes","miércoles","jueves","viernes","sábado","domingo"),"")',
            "formula")
        pon(res, f"D{r}", f"=IF({ok},INDEX(DiasTipo,{idx}),\"\")", "formula_texto")
        unir(res, f"E{r}:F{r}", f'=IF({ok},INDEX(DiasMotivo,{idx})&" · "&INDEX(DiasFund,{idx}),"")', "formula_texto")
        res[f"E{r}"].font = fuente(size=9)
        alto(res, r, 25)
    fin = t0 + 3 + FILAS_SALTADOS
    pie_visible(res, fin + 1, "B", "F")
    preparar(res, TITULO, area=f"A1:G{fin + 1}")
    res.row_breaks.append(__import__("openpyxl").worksheet.pagebreak.Break(id=t0 - 1))
    proteger(res)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
