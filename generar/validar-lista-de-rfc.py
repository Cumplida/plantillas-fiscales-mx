"""Genera plantillas/validar-lista-de-rfc.xlsx: pegue una columna de RFC y vea cuáles no pasan y por qué.

    python3 generar/validar-lista-de-rfc.py

Mismo algoritmo y mismos mensajes que la biblioteca rfc-mx (https://github.com/Cumplida/rfc-mx), en fórmulas y sin
macros. Licencia MIT (ver LICENSE-MIT). La plantilla generada: CC BY 4.0.
"""

from __future__ import annotations

import sys

sys.path.insert(0, __import__("os").path.dirname(__file__))

from comun import (AZUL, FMT_ENTERO, PAPEL, alto, alto_para, anchos, fuente, guardar, hoja_leame, libro, lit, nombre,
                   pie_visible, pon, preparar, proteger, relleno, semaforo, unir)
from openpyxl.styles import Alignment

ARCHIVO = "validar-lista-de-rfc.xlsx"
TITULO = "Validar una lista de RFC"
N = 1000  # renglones de captura
F0 = 6  # primera fila de datos en «Captura» y «Cálculo»
LISTA_RES = 300  # renglones de la lista de «Resultado»

DICCIONARIO = "0123456789ABCDEFGHIJKLMN&OPQRSTUVWXYZ Ñ"
PERMITIDOS = "ABCDEFGHIJKLMNOPQRSTUVWXYZÑ&0123456789"
LETRAS = "ABCDEFGHIJKLMNOPQRSTUVWXYZÑ&"
HOMO = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
PALABRAS = ("BUEI BUEY CACA CACO CAGA CAGO CAKA CAKO COGE COJA COJE COJI COJO CULO FETO GUEY JOTO KACA KACO KAGA KAGO "
            "KOGE KOJO KAKA KULO MAME MAMO MEAR MEAS MEON MION MOCO MULA PEDA PEDO PENE PUTA PUTO QULO RATA RUIN").split()
GENERICOS = {
    "XAXX010101000": ("Genérico nacional", "RFC genérico nacional: operaciones con el público en general (receptor sin RFC)."),
    "XEXX010101000": ("Genérico extranjero", "RFC genérico extranjero: residentes en el extranjero sin RFC mexicano."),
}
EJEMPLOS = [
    ("XAXX010101000", "Público en general"), ("ZZZ991231AB2", "Proveedor de ejemplo, S.A."),
    ("ZZZZ991231AB4", "Persona física de ejemplo"), ("ZZZ991231AB3", "Proveedor con un error de captura"),
    ("ZZZ99123AB2", "Le falta un carácter"), ("zzzz-850615-k2a", "Escrito con guiones y minúsculas"),
    ("ZZZ991331AB2", "Mes 13"), ("ZZZ991231AB2", "Repetido"), ("ZZZZ010229AB1", "29 de febrero de 2001"),
    ("ZZZ99123!AB2", "Carácter no permitido"),
]


def formulas_fila(r):
    """Fórmulas de la fila r de «Cálculo» (columnas A a Z)."""
    o = f"Captura!B{r}"
    N_ = f"A{r}"
    L = f"B{r}"
    fis = f"D{r}"
    n = f"E{r}"
    letras, fecha, homo = f"F{r}", f"G{r}", f"H{r}"
    aa, mm, dd = f"K{r}", f"L{r}", f"M{r}"
    gen = f"Y{r}"
    car = f"C{r}>0"
    lon = f"AND(NOT({car}),{L}<>12,{L}<>13)"
    estructura = f"AND(NOT({car}),OR({L}=12,{L}=13),NOT({gen}))"
    meses = ",".join(f'"{m}"' for m in ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                        "septiembre", "octubre", "noviembre", "diciembre"])
    bis = lambda y: f"OR(AND(MOD({y},4)=0,MOD({y},100)<>0),MOD({y},400)=0)"  # noqa: E731
    quien = f'IF({fis},"nombre","nombre o razón social")'
    que = f'IF({fis},"de nacimiento","de constitución")'
    primera_mala = lambda texto, conj, pos: (  # noqa: E731
        f'100-SUMPRODUCT(MAX(ISERROR(FIND(MID({texto},{pos},1),"{conj}"))*({pos}<=LEN({texto}))*(100-{pos})))')
    malas = lambda texto, conj, pos: f'SUMPRODUCT(ISERROR(FIND(MID({texto},{pos},1),"{conj}"))*({pos}<=LEN({texto})))'  # noqa: E731
    f = {}
    f["A"] = (f'=UPPER(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({o}&"")," ",""),'
              f'"-",""),".",""),CHAR(9),""),CHAR(10),""),CHAR(13),""),CHAR(160),""))')
    f["B"] = f"=LEN({N_})"
    f["C"] = f'=IF({L}=0,0,MOD({primera_mala(N_, PERMITIDOS, "Pos30")},100))'
    f["D"] = f"={L}=13"
    f["E"] = f"=IF({fis},4,3)"
    f["F"] = f"=LEFT({N_},{n})"
    f["G"] = f"=MID({N_},{n}+1,6)"
    f["H"] = f"=MID({N_},{n}+7,3)"
    f["I"] = f'=MOD({primera_mala(letras, LETRAS, "Pos4")},100)'  # primera posición que no es letra (0 = ninguna)
    f["J"] = f'=IF(AND(LEN({fecha})=6,{malas(fecha, "0123456789", "Pos6")}=0),1,0)'
    f["K"] = f'=IF(J{r}=1,VALUE(LEFT({fecha},2)),"")'
    f["L"] = f'=IF(J{r}=1,VALUE(MID({fecha},3,2)),"")'
    f["M"] = f'=IF(J{r}=1,VALUE(RIGHT({fecha},2)),"")'
    f["N"] = (f'=IF(J{r}<>1,"",IF(OR({mm}<1,{mm}>12),0,IF({mm}=2,IF(OR({bis(f"1900+{aa}")},{bis(f"2000+{aa}")}),29,28),'
              f'CHOOSE({mm},31,28,31,30,31,30,31,31,30,31,30,31))))')
    f["O"] = (f'=IF(J{r}<>1,"",IF(OR({mm}<1,{mm}>12),"El mes «"&MID({fecha},3,2)&"» no existe (debe ir de 01 a 12).",'
              f'IF({dd}<1,"El día «"&RIGHT({fecha},2)&"» no existe.",IF({dd}>N{r},IF(AND({mm}=2,{dd}=29),'
              f'"El 29 de febrero del año «"&LEFT({fecha},2)&"» no existe: ese año no fue bisiesto.",'
              f'"El "&{dd}&" de "&CHOOSE({mm},{meses})&" no existe."),""))))')
    f["P"] = f'=MOD({primera_mala(f"LEFT({homo},2)", HOMO, "Pos4")},100)'
    f["Q"] = f'=IF(ISERROR(FIND(RIGHT({N_},1),"0123456789A")),1,0)'
    # R: ¿la estructura está bien? (sólo entonces se calcula el dígito verificador)
    f["R"] = f'=IF(AND({estructura},I{r}=0,J{r}=1,O{r}="",P{r}=0,Q{r}=0),1,0)'
    doce = f'IF({fis},LEFT({N_},12)," "&LEFT({N_},11))'
    f["S"] = (f'=IF(R{r}<>1,"",IF(MOD(SUMPRODUCT((FIND(MID({doce},Pos12,1),"{DICCIONARIO}")-1)*(14-Pos12)),11)=0,"0",'
              f'IF(11-MOD(SUMPRODUCT((FIND(MID({doce},Pos12,1),"{DICCIONARIO}")-1)*(14-Pos12)),11)=10,"A",'
              f'""&(11-MOD(SUMPRODUCT((FIND(MID({doce},Pos12,1),"{DICCIONARIO}")-1)*(14-Pos12)),11)))))')
    dv_mal = f'AND(R{r}=1,S{r}<>RIGHT({N_},1))'
    codigos = (f'IF({car},"CARACTERES, ","")&IF({lon},"LONGITUD, ","")&IF(AND({estructura},I{r}>0),"ESTRUCTURA, ","")'
               f'&IF(AND({estructura},J{r}=0),"ESTRUCTURA, ","")&IF(AND({estructura},O{r}<>""),"FECHA, ","")'
               f'&IF(AND({estructura},P{r}>0),"HOMOCLAVE, ","")&IF(AND({estructura},Q{r}=1),"DIGITO_VERIFICADOR, ","")'
               f'&IF({dv_mal},"DIGITO_VERIFICADOR, ","")')
    f["T"] = f'=IF({L}=0,"",IF(LEN({codigos})=0,"",LEFT({codigos},LEN({codigos})-2)))'
    n_car = malas(N_, PERMITIDOS, "Pos30")
    msg_car = (f'"Tiene caracteres que un RFC no usa: «"&MID({N_},C{r},1)&"» (posición "&C{r}&")"'
               f'&IF({n_car}>1," y "&({n_car}-1)&" más","")&". Sólo van letras, números, Ñ y &."')
    msg_lon = f'"Tiene "&{L}&" caracteres. El de una persona moral tiene 12 y el de una persona física, 13."'
    msg_letras = (f'"Las primeras "&{n}&" posiciones deben ser letras (las iniciales del "&{quien}&"); hay «"'
                  f'&MID({letras},I{r},1)&"» (posición "&I{r}&")."')
    msg_fecha_num = f'"Las posiciones "&({n}+1)&" a "&({n}+6)&" deben ser seis números con la fecha (AAMMDD); dice «"&{fecha}&"»."'
    msg_fecha = f'"La fecha "&{que}&" no es válida. "&O{r}'
    msg_hc = (f'"La homoclave (las dos posiciones antes de la última) sólo lleva letras sin Ñ ni & y números; hay «"'
              f'&MID({homo},P{r},1)&"» (posición "&P{r}&")."')
    msg_dvc = f'"El último carácter es el dígito verificador y sólo puede ser un número o «A»; dice «"&RIGHT({N_},1)&"»."'
    msg_dv = (f'"El dígito verificador no coincide: con los primeros "&({L}-1)&" caracteres debería ser «"&S{r}&"» y dice «"'
              f'&RIGHT({N_},1)&"». Casi siempre es un error de captura en alguna posición."')
    f["U"] = (f'=IF({L}=0,"",TRIM(IF({car},{msg_car},IF({lon},{msg_lon},IF({gen},"",'
              f'IF(I{r}>0,{msg_letras}&" ","")&IF(J{r}=0,{msg_fecha_num}&" ","")&IF(O{r}<>"",{msg_fecha}&" ","")'
              f'&IF(P{r}>0,{msg_hc}&" ","")&IF(Q{r}=1,{msg_dvc}&" ","")&IF({dv_mal},{msg_dv},""))))))')
    adv_norm = f'IF(EXACT({N_},TRIM({o}&"")),"","Se quitaron espacios, guiones o puntos, o se pasaron letras a mayúsculas. ")'
    adv_gen = (f'IF({N_}="XAXX010101000",{lit(GENERICOS["XAXX010101000"][1])}&" ",IF({N_}="XEXX010101000",'
               f'{lit(GENERICOS["XEXX010101000"][1])}&" ",""))')
    adv_o = (f'IF(AND(NOT({car}),OR({L}=12,{L}=13),NOT({gen}),OR(ISNUMBER(FIND("0",LEFT({homo},2))),ISNUMBER(FIND("O",LEFT({homo},2))))),'
             + lit("La homoclave tiene un «0» o una «O», que la tabla de homoclaves del SAT no usa. Revise que no se "
                   "haya confundido una con otra. ") + ',"")')
    adv_pal = (f'IF(AND({fis},NOT({car}),COUNTIF(Palabras,{letras})>0),"Las letras «"&{letras}&"» forman una palabra que '
               f'el SAT no asigna (cambia la última letra por X). Revise la captura. ","")')
    adv_rep = f'IF(COUNTIF($A${F0}:$A${F0 + N - 1},{N_})>1,"Aparece "&COUNTIF($A${F0}:$A${F0 + N - 1},{N_})&" veces en la lista.","")'
    f["V"] = f'=IF({L}=0,"",TRIM({adv_norm}&{adv_gen}&{adv_o}&{adv_pal}&{adv_rep}))'
    f["W"] = f'=IF({L}=0,"",IF(T{r}="",1,0))'
    f["X"] = f'=IF(W{r}=0,1,0)' if r == F0 else f'=X{r - 1}+IF(W{r}=0,1,0)'
    f["Y"] = f'=OR({N_}="XAXX010101000",{N_}="XEXX010101000")'
    f["Z"] = (f'=IF({L}=0,"",IF({gen},IF({N_}="XAXX010101000","Genérico nacional","Genérico extranjero"),'
              f'IF(OR({car},{lon}),"—",IF({fis},"Física","Moral"))))')
    return f


def construir():
    wb = libro()
    hoja_leame(
        wb, TITULO,
        "Pegue una columna de RFC (de clientes, proveedores o empleados) y vea cuáles no pasan y por qué, con su dígito "
        "verificador. Sin macros: todo son fórmulas.",
        "Revisa la forma de cada RFC: que tenga 12 caracteres (persona moral) o 13 (persona física), que las posiciones "
        "lleven letras y números donde corresponde, que la fecha exista y que el dígito verificador coincida con el "
        "que resulta de los demás caracteres. Reconoce los RFC genéricos XAXX010101000 y XEXX010101000 y avisa de las "
        "homoclaves con «0» u «O», de las letras que el SAT no asigna y de los RFC repetidos en la lista.",
        [
            "En la hoja «Captura», pegue los RFC en la columna B a partir de la fila 6 (pegar sólo valores). Si quiere, "
            "escriba en la columna C a quién corresponde cada uno.",
            "Junto a cada RFC aparece si es válido, el motivo cuando no lo es y el dígito verificador que debería tener.",
            "La hoja «Resultado» trae el resumen y la lista de los que no pasan, lista para imprimir o mandar.",
        ],
        [
            ("RFC genéricos: regla 2.7.1.23 de la RMF para 2026 (DOF del 28 de diciembre de 2025) y regla 2.7.1.21, con "
             "base en los artículos 29 y 29-A, fracción IV, del CFF.", "https://cumplida.com/biblioteca"),
            ("Estructura y dígito verificador: el algoritmo de homoclave y dígito verificador que el SAT documentó en su "
             "instructivo para generar el RFC (no se publica en el DOF). Es el mismo cálculo de la biblioteca abierta "
             "rfc-mx de Cumplida, que reproduce el ejemplo de ese instructivo.", "https://github.com/Cumplida/rfc-mx"),
        ],
        [
            "Revisa la forma, no la existencia: un RFC bien formado puede no estar inscrito o no corresponder a la "
            "persona. Para eso está la validación de RFC del SAT.",
            "Valida RFC, no CURP: una CURP (18 caracteres) sale con el motivo de longitud.",
            f"Hasta {N} RFC por libro; la lista de la hoja «Resultado» muestra los primeros {LISTA_RES} que no pasan.",
            "Cuando un RFC tiene varios caracteres no permitidos, el motivo nombra el primero y dice cuántos más hay.",
        ],
        [
            ("Captura", f"Pegue aquí los RFC (columna B, hasta {N}). A la derecha, el resultado de cada uno."),
            ("Resultado", "Resumen por motivo y la lista de los RFC que no pasan."),
            ("Cálculo", "Los pasos de la validación de cada renglón (las fórmulas que usa «Captura»)."),
            ("Datos", "El diccionario del dígito verificador, las letras que el SAT no asigna y la fuente."),
        ],
        "Cumplida valida el RFC de cada cliente y de cada proveedor de sus CFDI todos los días, y lo cruza con las "
        "listas del SAT (69 y 69-B). Conózcala en cumplida.com/herramientas.",
    )
    cap = wb.create_sheet("Captura")
    res = wb.create_sheet("Resultado")
    cal = wb.create_sheet("Cálculo")
    dat = wb.create_sheet("Datos")

    # ------------------------------------------------------------------------------------------------ Datos
    anchos(dat, {"A": 12, "B": 12, "C": 3, "D": 16, "E": 3, "F": 10, "G": 60})
    unir(dat, "A1:G1", "Datos del algoritmo", "seccion")
    alto(dat, 1, 22)
    unir(dat, "A2:G2",
         "Fuente: biblioteca abierta rfc-mx de Cumplida (github.com/Cumplida/rfc-mx, licencia MIT), versión 0.1.0, que "
         "reproduce el algoritmo del instructivo del SAT para generar el RFC. El valor de cada carácter es su posición "
         "en el diccionario, empezando en 0; el espacio completa a 12 caracteres el RFC de una persona moral.", "nota")
    alto(dat, 2, 40)
    pon(dat, "A4", "Carácter", "encabezado")
    pon(dat, "B4", "Valor", "encabezado")
    for i, ch in enumerate(DICCIONARIO):
        pon(dat, f"A{5 + i}", "(espacio)" if ch == " " else ch, "dato")
        pon(dat, f"B{5 + i}", i, "dato", FMT_ENTERO)
    pon(dat, "D4", "Letras que el SAT no asigna", "encabezado")
    alto(dat, 4, 30)
    for i, p in enumerate(PALABRAS):
        pon(dat, f"D{5 + i}", p, "dato")
    nombre(wb, "Palabras", f"Datos!$D$5:$D${4 + len(PALABRAS)}")
    pon(dat, "F4", "Posición", "encabezado")
    for i in range(30):
        pon(dat, f"F{5 + i}", i + 1, "dato", FMT_ENTERO)
    nombre(wb, "Pos30", "Datos!$F$5:$F$34")
    nombre(wb, "Pos12", "Datos!$F$5:$F$16")
    nombre(wb, "Pos6", "Datos!$F$5:$F$10")
    nombre(wb, "Pos4", "Datos!$F$5:$F$8")
    pon(dat, "G4", "Cómo se calcula el dígito verificador", "encabezado_izq")
    pasos = [
        "1. Se toman los primeros 12 caracteres (persona física) o los 11 de una persona moral con un espacio adelante.",
        "2. Cada carácter vale su posición en el diccionario (columna A y B).",
        "3. Se multiplica el valor del primer carácter por 13, el del segundo por 12, y así hasta el doceavo por 2.",
        "4. Se suman los productos y se saca el residuo de dividir la suma entre 11.",
        "5. Si el residuo es 0, el dígito es 0; si no, es 11 menos el residuo, y si eso da 10, el dígito es «A».",
    ]
    for i, p in enumerate(pasos):
        pon(dat, f"G{5 + i}", p, "dato_texto")
        alto(dat, 5 + i, 26)
    preparar(dat, TITULO, area=f"A1:G{4 + len(DICCIONARIO)}")
    proteger(dat)

    # ------------------------------------------------------------------------------------------------ Cálculo
    enc = {"A": "Normalizado", "B": "Largo", "C": "1.er carácter no permitido", "D": "¿Física?", "E": "Letras iniciales",
           "F": "Iniciales", "G": "Fecha", "H": "Homoclave y dígito", "I": "1.a posición que no es letra",
           "J": "¿Fecha en números?", "K": "AA", "L": "MM", "M": "DD", "N": "Días del mes", "O": "Motivo de fecha",
           "P": "1.a posición mala de homoclave", "Q": "¿Último carácter malo?", "R": "¿Se calcula el dígito?",
           "S": "Dígito esperado", "T": "Códigos", "U": "Motivos", "V": "Advertencias", "W": "¿Válido?",
           "X": "N.º de no válido", "Y": "¿Genérico?", "Z": "Tipo"}
    unir(cal, "A1:H1", "Cálculo de cada renglón", "seccion")
    unir(cal, "A2:N2", "Una fila por renglón de «Captura». No hace falta tocar esta hoja: está protegida sin contraseña.",
         "nota_1")
    for col, t in enc.items():
        pon(cal, f"{col}5", t, "encabezado")
    alto(cal, 5, 42)
    for col in enc:
        cal.column_dimensions[col].width = 12
    for col, w in {"A": 16, "F": 8, "G": 9, "H": 9, "O": 30, "T": 26, "U": 50, "V": 40, "Z": 14}.items():
        cal.column_dimensions[col].width = w
    for r in range(F0, F0 + N):
        for col, fx in formulas_fila(r).items():
            c = cal[f"{col}{r}"]
            c.value = fx
            c.font = fuente(size=9)
    preparar(cal, TITULO, area=f"A1:Z{F0 + 30}", horizontal=True, filas_titulo="5:5", congelar="B6")
    proteger(cal)

    # ------------------------------------------------------------------------------------------------ Captura
    anchos(cap, {"A": 6, "B": 18, "C": 26, "D": 16, "E": 17, "F": 9, "G": 60, "H": 9, "I": 44})
    unir(cap, "A1:I1", TITULO, "titulo")
    alto(cap, 1, 30)
    unir(cap, "A2:I2", "Pegue los RFC en la columna B (celdas color crema), uno por renglón, desde la fila 6. Use «Pegar "
                       "valores» para no traer formatos. Borre los ejemplos antes de pegar los suyos.", "subtitulo")
    alto(cap, 2, 30)
    unir(cap, "A3:I3", '="Capturados: "&COUNTIF(Cálculo!$B$6:$B$1005,">0")&" · Válidos: "&SUM(Cálculo!$W$6:$W$1005)'
                       '&" · No pasan: "&(COUNTIF(Cálculo!$B$6:$B$1005,">0")-SUM(Cálculo!$W$6:$W$1005))', "texto_1")
    cap["A3"].font = fuente(bold=True, color=AZUL, size=11)
    for col, t in zip("ABCDEFGHI", ["N.º", "RFC", "A quién corresponde (opcional)", "RFC normalizado", "Tipo",
                                    "¿Válido?", "Motivo", "Dígito esperado", "Advertencias"]):
        pon(cap, f"{col}5", t, "encabezado")
    alto(cap, 5, 30)
    for i in range(N):
        r = F0 + i
        pon(cap, f"A{r}", i + 1, "formula_c", FMT_ENTERO)
        cap[f"A{r}"].font = fuente(size=9, color="67645C")
        ej = EJEMPLOS[i] if i < len(EJEMPLOS) else (None, None)
        pon(cap, f"B{r}", ej[0], "entrada", "@")
        pon(cap, f"C{r}", ej[1], "entrada", "@")
        pon(cap, f"D{r}", f'=IF(Cálculo!B{r}=0,"",Cálculo!A{r})', "formula")
        pon(cap, f"E{r}", f"=Cálculo!Z{r}", "formula")
        pon(cap, f"F{r}", f'=IF(Cálculo!W{r}="","",IF(Cálculo!W{r}=1,"Sí","No"))', "formula_c")
        pon(cap, f"G{r}", f"=Cálculo!U{r}", "formula_texto")
        pon(cap, f"H{r}", f'=IF(Cálculo!S{r}="","",Cálculo!S{r})', "formula_c")
        pon(cap, f"I{r}", f"=Cálculo!V{r}", "formula_texto")
        for col in "GI":
            cap[f"{col}{r}"].font = fuente(size=9)
    for r in range(F0, F0 + len(EJEMPLOS)):
        alto(cap, r, 38)
    semaforo(cap, f"F{F0}:F{F0 + N - 1}", [(f'F{F0}="Sí"', "bien"), (f'F{F0}="No"', "mal")])
    preparar(cap, TITULO, area=f"A1:I{F0 + 39}", horizontal=True, filas_titulo="5:5", congelar="C6")
    cap.auto_filter.ref = f"A5:I{F0 + N - 1}"
    proteger(cap)

    # ------------------------------------------------------------------------------------------------ Resultado
    anchos(res, {"A": 2, "B": 10, "C": 18, "D": 28, "E": 70, "F": 2})
    unir(res, "B2:E2", "Resultado de la validación", "titulo")
    alto(res, 2, 30)
    rango_b = f"Cálculo!$B${F0}:$B${F0 + N - 1}"
    rango_w = f"Cálculo!$W${F0}:$W${F0 + N - 1}"
    rango_t = f"Cálculo!$T${F0}:$T${F0 + N - 1}"
    rango_v = f"Cálculo!$V${F0}:$V${F0 + N - 1}"
    rango_y = f"Cálculo!$Y${F0}:$Y${F0 + N - 1}"
    kpis = [
        ("B4:C4", "B5:C5", "RFC capturados", f'=COUNTIF({rango_b},">0")'),
        ("D4", "D5", "Válidos", f"=SUM({rango_w})"),
        ("E4", "E5", "No pasan", f'=COUNTIF({rango_b},">0")-SUM({rango_w})'),
    ]
    for ref_et, ref_v, et, fx in kpis:
        unir(res, ref_et, et, "kpi_etiqueta") if ":" in ref_et else pon(res, ref_et, et, "kpi_etiqueta")
        unir(res, ref_v, fx, "kpi", FMT_ENTERO) if ":" in ref_v else pon(res, ref_v, fx, "kpi", FMT_ENTERO)
    alto(res, 5, 38)
    res["E5"].font = fuente(size=20, bold=True, color="A8332F")
    unir(res, "B7:E7", "Por motivo", "seccion")
    filas = [
        ("CARACTERES", "Tiene caracteres que un RFC no usa"),
        ("LONGITUD", "No tiene 12 ni 13 caracteres"),
        ("ESTRUCTURA", "Letras o números fuera de su lugar"),
        ("FECHA", "La fecha no existe"),
        ("HOMOCLAVE", "La homoclave lleva un carácter no permitido"),
        ("DIGITO_VERIFICADOR", "El dígito verificador no coincide o no es válido"),
    ]
    pon(res, "B8", "RFC", "encabezado")
    unir(res, "C8:D8", "Código", "encabezado_izq")
    pon(res, "E8", "Qué quiere decir", "encabezado_izq")
    for i, (cod, txt) in enumerate(filas):
        r = 9 + i
        pon(res, f"B{r}", f'=COUNTIF({rango_t},"*{cod}*")', "formula_c", FMT_ENTERO)
        unir(res, f"C{r}:D{r}", cod, "formula")
        pon(res, f"E{r}", txt, "formula_texto")
    r = 9 + len(filas)
    pon(res, f"B{r}", f'=COUNTIF({rango_v},"*veces en la lista*")', "formula_c", FMT_ENTERO)
    unir(res, f"C{r}:D{r}", "Repetidos (advertencia)", "formula")
    pon(res, f"E{r}", "Renglones con un RFC que aparece más de una vez en la lista", "formula_texto")
    pon(res, f"B{r + 1}", f"=COUNTIF({rango_y},TRUE)", "formula_c", FMT_ENTERO)
    unir(res, f"C{r + 1}:D{r + 1}", "Genéricos", "formula")
    pon(res, f"E{r + 1}", "XAXX010101000 (público en general) o XEXX010101000 (extranjero)", "formula_texto")
    t0 = r + 3
    unir(res, f"B{t0}:E{t0}", "Los que no pasan", "seccion")
    alto(res, t0, 22)
    for col, t in zip("BCDE", ["Renglón", "RFC capturado", "A quién corresponde", "Motivo"]):
        pon(res, f"{col}{t0 + 1}", t, "encabezado" if col != "E" else "encabezado_izq")
    rango_x = f"Cálculo!$X${F0}:$X${F0 + N - 1}"
    for k in range(LISTA_RES):
        rr = t0 + 2 + k
        idx = f"MATCH({k + 1},{rango_x},0)"
        ok = f"MAX({rango_x})>={k + 1}"
        pon(res, f"B{rr}", f'=IF({ok},{idx},"")', "formula_c", FMT_ENTERO)
        pon(res, f"C{rr}", f'=IF({ok},INDEX(Captura!$B${F0}:$B${F0 + N - 1},{idx}),"")', "formula")
        pon(res, f"D{rr}", f'=IF({ok},INDEX(Captura!$C${F0}:$C${F0 + N - 1},{idx})&"","")', "formula_texto")
        pon(res, f"E{rr}", f'=IF({ok},INDEX(Cálculo!$U${F0}:$U${F0 + N - 1},{idx}),"")', "formula_texto")
        res[f"E{rr}"].font = fuente(size=9)
        alto(res, rr, 26)
    pie_visible(res, t0 + 2 + LISTA_RES, "B", "E")
    preparar(res, TITULO, area=f"A1:F{t0 + 2 + 20}", filas_titulo=f"{t0 + 1}:{t0 + 1}")
    proteger(res)
    return wb


if __name__ == "__main__":
    print(guardar(construir(), ARCHIVO))
