"""Piezas del INPC que comparten los papeles de trabajo anuales: la hoja «INPC», el bloque de INPC que agrega usted
en «Captura» y las fórmulas del factor de actualización.

Licencia MIT (ver LICENSE-MIT). Las plantillas que generan estos scripts se publican con licencia CC BY 4.0.
"""

from __future__ import annotations

import datetime as dt

from comun import (FMT_FECHA, MESES, alto, alto_para, anchos, cargar_json, enlazar, nombre, pon, preparar, proteger, unir,
                   validar_numero)

N_EXTRA = 10  # renglones para los INPC que no trae la hoja «INPC»
CRITERIOS = ["Meses que nombra la LISR", "Mes anterior (CFF 17-A, primer párrafo)"]
REDONDEO = ["Truncar al diezmilésimo", "Redondear al diezmilésimo"]
POR_PUBLICAR = [(2026, 11), (2026, 12)]  # los que el ejercicio 2026 necesita y aún no se publican


def mes_largo(clave):
    a, m = int(clave[:4]), int(clave[5:7])
    return f"{MESES[m - 1]} de {a}"


def datos_inpc():
    return cargar_json("inpc.json")


def bloque_captura(ws, fila, col="B"):
    """Bloque «INPC que no trae la hoja INPC» en la captura. Devuelve la fila siguiente y la primera fila de datos."""
    inpc = datos_inpc()
    c = [chr(ord(col) + i) for i in range(4)]
    unir(ws, f"{c[0]}{fila}:{c[3]}{fila}", "INPC que no trae la hoja «INPC»", "subencabezado")
    alto(ws, fila, 20)
    texto = (f"La hoja «INPC» trae los publicados en el DOF hasta {mes_largo(inpc['ultimo_mes'])}. Escriba aquí, con sus tres "
             "decimales, los que falten: los posteriores, en cuanto el INEGI los publique en el DOF, y los anteriores a julio "
             "de 2018 (base segunda quincena de julio de 2018 = 100).")
    unir(ws, f"{c[0]}{fila + 1}:{c[3]}{fila + 1}", texto, "nota")
    ancho = sum((ws.column_dimensions[x].width or 9) for x in c)
    alto_para(ws, fila + 1, texto, ancho, tam=9)
    for i, t in enumerate(["Año", "Mes", "INPC", "Publicado en el DOF el…"]):
        pon(ws, f"{c[i]}{fila + 2}", t, "encabezado")
    r0 = fila + 3
    for k in range(N_EXTRA):
        r = r0 + k
        a, m = POR_PUBLICAR[k] if k < len(POR_PUBLICAR) else (None, None)
        pon(ws, f"{c[0]}{r}", a, "entrada", "0")
        pon(ws, f"{c[1]}{r}", m, "entrada", "0")
        pon(ws, f"{c[2]}{r}", None, "entrada", "0.000")
        pon(ws, f"{c[3]}{r}", None, "entrada_texto")
    validar_numero(ws, f"{c[0]}{r0}:{c[0]}{r0 + N_EXTRA - 1}", 1990, 2100, entero=True, titulo="Año", mensaje="Año del INPC (AAAA).")
    validar_numero(ws, f"{c[1]}{r0}:{c[1]}{r0 + N_EXTRA - 1}", 1, 12, entero=True, titulo="Mes", mensaje="Mes del INPC, de 1 a 12.")
    validar_numero(ws, f"{c[2]}{r0}:{c[2]}{r0 + N_EXTRA - 1}", 1, 1000, titulo="INPC", mensaje="El INPC con sus tres decimales.")
    return r0 + N_EXTRA, (ws.title, c, r0)


def hoja_inpc(wb, titulo_plantilla, captura):
    """Hoja «INPC» con los publicados (de datos/inpc.json) y, al final, los que agregó usted en la captura."""
    hoja, c, r0 = captura
    inpc = datos_inpc()
    regs = inpc["registros"]
    ws = wb.create_sheet("INPC")
    anchos(ws, {"A": 10, "B": 12, "C": 11, "D": 12, "E": 30})
    unir(ws, "A1:E1", "INPC mensual (base 2a. quincena de julio de 2018 = 100)", "seccion")
    unir(ws, "A2:E2", f"Fuente: INEGI, publicado en el DOF; cotejado el {inpc['fecha_de_consulta']} en la biblioteca abierta "
                      "github.com/Cumplida/recargos-y-actualizacion. Al final, los que agregó usted en la captura.", "nota")
    alto(ws, 2, 38)
    for col, t in zip("ABCDE", ["Clave", "Mes", "INPC", "DOF", "Publicación"]):
        pon(ws, f"{col}4", t, "encabezado")
    for i, r in enumerate(regs):
        f = 5 + i
        a, m = int(r["mes"][:4]), int(r["mes"][5:7])
        pon(ws, f"A{f}", a * 100 + m, "dato", "0")
        pon(ws, f"B{f}", f"{MESES[m - 1][:3]} {a}", "dato")
        pon(ws, f"C{f}", float(r["valor"]), "dato", "0.000")
        pon(ws, f"D{f}", dt.date.fromisoformat(r["dof"]), "dato", FMT_FECHA)
        cc = pon(ws, f"E{f}", "Nota del DOF " + r["url"].split("codigo=")[-1].split("&")[0], "dato")
        enlazar(cc, r["url"])
    f = 5 + len(regs)
    for k in range(N_EXTRA):
        r, rc = f + k, r0 + k
        a, m, v = f"'{hoja}'!{c[0]}{rc}", f"'{hoja}'!{c[1]}{rc}", f"'{hoja}'!{c[2]}{rc}"
        pon(ws, f"A{r}", f"=IF(AND(ISNUMBER({a}),ISNUMBER({m}),ISNUMBER({v})),{a}*100+{m},0)", "formula", "0;-0;;")
        pon(ws, f"B{r}", f'=IF(A{r}>0,"agregado por usted","")', "formula")
        pon(ws, f"C{r}", f"=IF(A{r}>0,{v},0)", "formula", "0.000;-0.000;;")
        pon(ws, f"D{r}", "", "formula")
        pon(ws, f"E{r}", f"=IF(A{r}>0,{lit_ref(hoja, c[3], rc)},\"\")", "formula")
    fin = f + N_EXTRA - 1
    nombre(wb, "INPCClave", f"INPC!$A$5:$A${fin}")
    nombre(wb, "INPCValor", f"INPC!$C$5:$C${fin}")
    preparar(ws, titulo_plantilla, area=f"A1:E{fin}", filas_titulo="4:4", congelar="A5")
    proteger(ws)
    return ws


def lit_ref(hoja, col, fila):
    return f"'{hoja}'!{col}{fila}&\"\""


def clave(mserial):
    """Clave AAAAMM de un mes contado como año*12 + (mes - 1)."""
    return f"(INT(({mserial})/12)*100+MOD(({mserial}),12)+1)"


def valor(mserial):
    """INPC de un mes (0 si no está publicado ni capturado)."""
    return f"IFERROR(INDEX(INPCValor,MATCH({clave(mserial)},INPCClave,0)),0)"


def mes_texto(mserial):
    meses = ",".join(f'"{m}"' for m in MESES)
    return f'CHOOSE(MOD(({mserial}),12)+1,{meses})&" de "&INT(({mserial})/12)'


def ajustar(expr):
    """Factor hasta el diezmilésimo (CFF 17-A, último párrafo), truncado o redondeado según la captura."""
    return f'IF(Diezmilesimo="{REDONDEO[1]}",ROUND({expr},4),TRUNC({expr},4))'


def captura_criterios(wb, ws, fila, col_etq="B", col_val="D", union_etq=None, union_val=None, col_aux=None):
    """Dos renglones de captura: criterio de los INPC del factor y truncar o redondear. Define los nombres."""
    from comun import validar_lista
    filas = [(fila, "Índices del factor de actualización", CRITERIOS[0], CRITERIOS, "CriterioINPC",
              "Meses que nombra la LISR: INPC del mes final del periodo entre el del mes inicial. Mes anterior: los del "
              "mes anterior a cada uno, como el primer párrafo del CFF 17-A."),
             (fila + 1, "Factores y coeficientes hasta el diezmilésimo", REDONDEO[0], REDONDEO, "Diezmilesimo",
              "CFF 17-A, último párrafo. Truncar o redondear al cuarto decimal.")]
    for r, et, v, ops, nom, msg in filas:
        if union_etq:
            unir(ws, f"{col_etq}{r}:{union_etq}{r}", et, "etiqueta")
        else:
            pon(ws, f"{col_etq}{r}", et, "etiqueta")
        pon(ws, f"{col_val}{r}", v, "entrada")
        if union_val:
            unir(ws, f"{col_val}{r}:{union_val}{r}", v, "entrada")
        validar_lista(ws, f"{col_val}{r}", ops, titulo=et[:32], mensaje=msg)
        nombre(wb, nom, f"'{ws.title}'!${col_val}${r}")
    # Meses que se recorren los índices (0 o 1), en una celda (Google Sheets no acepta nombres con fórmula).
    col_aux = col_aux or chr(ord(col_val) + 1)
    pon(ws, f"{col_aux}{fila}", f'=IF({col_val}{fila}="{CRITERIOS[1]}",1,0)', "nota_1", ";;;")
    nombre(wb, "DesfaseINPC", f"'{ws.title}'!${col_aux}${fila}")
    return fila + 2
