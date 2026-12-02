#!/usr/bin/env python3
"""Pruebas de las fórmulas: llena cada plantilla con los casos, la recalcula con LibreOffice sin interfaz y compara.

    python3 pruebas/probar.py                 todas
    python3 pruebas/probar.py plazos rfc      sólo esas (plazos, recargos, rfc, iva, cartera, isr, depreciacion, ajuste,
                                              morales, fisicas, honorarios, word, al-dia)

Los casos esperados vienen de los `casos.json` de las bibliotecas abiertas de Cumplida (copiados en pruebas/casos/,
con los valores calculados y cotejados ahí) y, para el IVA y la cartera, de un cálculo aparte en Python
(pruebas/referencia.py). Necesita `soffice` (LibreOffice) y `openpyxl`.

Licencia MIT (ver LICENSE-MIT).
"""

from __future__ import annotations

import datetime as dt
import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

RAIZ = pathlib.Path(__file__).resolve().parent.parent
PLANTILLAS = RAIZ / "plantillas"
CASOS = RAIZ / "pruebas" / "casos"
sys.path.insert(0, str(RAIZ / "pruebas"))
sys.path.insert(0, str(RAIZ / "generar"))


def casos(nombre):
    return json.loads((CASOS / f"{nombre}.json").read_text(encoding="utf-8"))


def fecha(s):
    return dt.date.fromisoformat(s) if isinstance(s, str) else s


def como_fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and v > 0:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return None


class Banco:
    """Variantes de una plantilla: se arman, se recalculan juntas y se revisan."""

    def __init__(self, tmp: pathlib.Path):
        self.tmp = tmp
        self.pendientes = []  # (ruta, revisar)
        self.resultados = []  # (plantilla, caso, ok, detalle)

    def variante(self, archivo, nombre, entradas, revisar, plantilla):
        wb = load_workbook(PLANTILLAS / archivo)
        for (hoja, celda), valor in entradas.items():
            wb[hoja][celda].value = valor
        ruta = self.tmp / "entrada" / f"{plantilla}--{len(self.pendientes):03d}.xlsx"
        ruta.parent.mkdir(parents=True, exist_ok=True)
        wb.save(ruta)
        self.pendientes.append((ruta, nombre, revisar, plantilla))

    def correr(self):
        if not self.pendientes:
            return
        salida = self.tmp / "salida"
        perfil = self.tmp / "perfil"
        rutas = [str(p[0]) for p in self.pendientes]
        for i in range(0, len(rutas), 40):
            r = subprocess.run(["soffice", f"-env:UserInstallation=file://{perfil}", "--headless", "--calc",
                                "--convert-to", "xlsx", "--outdir", str(salida), *rutas[i:i + 40]],
                               capture_output=True, text=True, timeout=900)
            if r.returncode != 0:
                raise SystemExit(f"LibreOffice falló: {r.stderr[-500:]}")
        for ruta, nombre, revisar, plantilla in self.pendientes:
            wb = load_workbook(salida / ruta.name, data_only=True)
            try:
                errores = revisar(wb)
            except Exception as e:  # una fórmula que no da lo que se esperaba también es un rojo
                errores = [f"{type(e).__name__}: {e}"]
            self.resultados.append((plantilla, nombre, not errores, "; ".join(errores)))
        self.pendientes = []

    def anotar(self, plantilla, nombre, errores):
        self.resultados.append((plantilla, nombre, not errores, "; ".join(errores)))


def igual(errores, que, obtenido, esperado):
    if isinstance(esperado, float) or isinstance(obtenido, float):
        ok = obtenido is not None and esperado is not None and abs(float(obtenido) - float(esperado)) < 0.005
    else:
        ok = obtenido == esperado
    if not ok:
        errores.append(f"{que}: esperaba {esperado!r}, obtuvo {obtenido!r}")


def contiene(errores, que, texto, buscado):
    if buscado.lower() not in (texto or "").lower():
        errores.append(f"{que}: esperaba que contuviera «{buscado}», obtuvo «{(texto or '')[:160]}»")


def sin_errores_de_formula(wb, errores, hojas=None):
    for ws in wb.worksheets:
        if hojas and ws.title not in hojas:
            continue
        for fila in ws.iter_rows():
            for c in fila:
                if isinstance(c.value, str) and c.value.startswith("#") and c.value.rstrip("!?0/").upper() in (
                        "#VALUE", "#REF", "#NAME", "#DIV", "#N/A", "#NUM", "#NULL") or (
                        isinstance(c.value, str) and c.value in ("#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#N/A",
                                                                 "#NUM!", "Err:502", "Err:504", "Err:508", "Err:522")):
                    errores.append(f"{ws.title}!{c.coordinate} = {c.value}")
                    if len(errores) > 5:
                        return


# ------------------------------------------------------------------------------------------------------ plazos

def probar_plazos(b: Banco):
    import importlib.util
    spec = importlib.util.spec_from_file_location("plazos", RAIZ / "generar" / "plazos-en-dias-habiles.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    A, P = "plazos-en-dias-habiles.xlsx", "plazos"
    c = casos("dias-habiles-fiscales")
    modo = {"tramite": m.MODOS[0], "declaracion": m.MODOS[1], None: m.MODOS[0]}
    r_rev = 21 + m.EXTRA + 3  # primera fila de «¿Es día hábil?»
    avisos_res = [f"B{16 + k}" for k in range(6)]

    def avisos(wb):
        return " ".join(str(wb["Resultado"][x].value or "") for x in avisos_res)

    # ¿Es día hábil?: en lotes de 10 fechas por modo
    por_modo = {}
    for caso in c["es_dia_habil"]:
        if fecha(caso["fecha"]).year < 2022:
            b.anotar(P, f"{caso['nombre']}: fuera del alcance de la plantilla (2022 a 2028), se omite", [])
            continue
        por_modo.setdefault(caso.get("modo", "tramite"), []).append(caso)
    for md, lista in por_modo.items():
        for i in range(0, len(lista), m.REVISAR):
            lote = lista[i:i + m.REVISAR]
            entradas = {("Captura", "C13"): modo[md]}
            for k in range(m.REVISAR):
                entradas[("Captura", f"C{r_rev + k}")] = fecha(lote[k]["fecha"]) if k < len(lote) else None

            def revisar(wb, lote=lote):
                errs = []
                ws = wb["Captura"]
                for k, caso in enumerate(lote):
                    hab, mot = ws[f"D{r_rev + k}"].value, ws[f"E{r_rev + k}"].value or ""
                    e = []
                    igual(e, "¿hábil?", hab, "Sí" if caso["habil"] else "No")
                    for t in caso["motivos"]:
                        clave = {"sabado": "Sábado", "domingo": "Domingo", "feriado": "Feriado",
                                 "inhabil_sat": "Inhábil SAT", "vacaciones_sat": "Vacaciones SAT"}[t]
                        contiene(e, "motivo", mot, clave)
                    if "aviso_contiene" in caso:
                        contiene(e, "aviso", mot, {"segundo párrafo": "segundo párrafo", "no había publicado":
                                                   "no había publicado", "No hay datos": "no hay días del SAT"}[caso["aviso_contiene"]])
                    errs += [f"{caso['nombre']}: {x}" for x in e]
                sin_errores_de_formula(wb, errs, ["Captura"])
                return errs

            b.variante(A, f"¿Es día hábil? ({md}, {len(lote)} fechas)", entradas, revisar, P)

    def var(nombre, entradas, chequeos):
        def revisar(wb):
            errs = []
            chequeos(wb, errs)
            sin_errores_de_formula(wb, errs, ["Resultado", "Captura"])
            return errs
        b.variante(A, nombre, entradas, revisar, P)

    for caso in c["sumar"]:
        def ch(wb, errs, caso=caso):
            igual(errs, "vence", como_fecha(wb["Resultado"]["C34"].value), fecha(caso["vence"]))
            if "aviso_contiene" in caso:
                contiene(errs, "aviso", avisos(wb), caso["aviso_contiene"])
        var(f"Sumar: {caso['nombre']}", {("Captura", "C6"): m.TIPOS[1], ("Captura", "C9"): fecha(caso["desde"]),
                                          ("Captura", "C10"): caso["dias"], ("Captura", "C13"): modo[caso.get("modo")]}, ch)
    for caso in c["contar"]:
        def ch(wb, errs, caso=caso):
            igual(errs, "días", wb["Resultado"]["C35"].value, caso["dias"])
        var(f"Contar: {caso['nombre']}", {("Captura", "C6"): m.TIPOS[2], ("Captura", "C9"): fecha(caso["desde"]),
                                           ("Captura", "C11"): fecha(caso["hasta"]), ("Captura", "C13"): modo[caso.get("modo")]}, ch)
    for caso in c["notificacion"]:
        def ch(wb, errs, caso=caso):
            ws = wb["Resultado"]
            igual(errs, "surte efectos", como_fecha(ws["C31"].value), fecha(caso["surte_efectos"]))
            igual(errs, "vence", como_fecha(ws["C34"].value), fecha(caso["vence"]))
            if "saltados_entre_semana" in caso:
                lista = [como_fecha(ws[f"B{42 + k}"].value) for k in range(m.FILAS_SALTADOS)]
                lista = [x.isoformat() for x in lista if x]
                igual(errs, "días no contados", lista, caso["saltados_entre_semana"])
        var(f"Notificación: {caso['nombre']}", {("Captura", "C6"): m.TIPOS[0], ("Captura", "C9"): fecha(caso["fecha"]),
                                                 ("Captura", "C10"): caso["dias"], ("Captura", "C13"): modo[caso.get("modo")]}, ch)
    for caso in c["vencimiento_en_fecha"]:
        def ch(wb, errs, caso=caso):
            ws = wb["Resultado"]
            igual(errs, "vence", como_fecha(ws["C34"].value), fecha(caso["vence"]))
            igual(errs, "¿prorrogado?", ws["C13"].value, "Sí" if caso["prorrogado"] else "No")
        var(f"Fecha determinada: {caso['nombre']}", {
            ("Captura", "C6"): m.TIPOS[3], ("Captura", "C9"): fecha(caso["fecha"]),
            ("Captura", "C13"): modo[caso.get("modo")], ("Captura", "C14"): "Sí" if caso.get("pago_en_banco") else "No"}, ch)
    clave_meses = next(k for k in c if "meses" in k)
    for caso in c[clave_meses]:
        def ch(wb, errs, caso=caso):
            igual(errs, "vence", como_fecha(wb["Resultado"]["C34"].value), fecha(caso["vence"]))
            if "aviso_contiene" in caso:
                contiene(errs, "aviso", avisos(wb), "no existe en el mes")
        var(f"Meses: {caso['nombre']}", {("Captura", "C6"): m.TIPOS[4], ("Captura", "C9"): fecha(caso["desde"]),
                                          ("Captura", "C12"): caso["meses"], ("Captura", "C13"): modo[caso.get("modo")]}, ch)

    # Los días inhábiles entre semana de 2026 en «Datos» son los de la biblioteca
    def ch_datos(wb, errs):
        ws = wb["Datos"]
        fechas = []
        for r in range(5, ws.max_row + 1):
            d = como_fecha(ws[f"A{r}"].value)
            if d and d.year == c["inhabiles_entre_semana"]["anio"] and ws[f"C{r}"].value != "Adicional":
                fechas.append(d.isoformat())
        igual(errs, "inhábiles de 2026", fechas, c["inhabiles_entre_semana"]["fechas"])
    var("Datos: días inhábiles entre semana de 2026", {}, ch_datos)
    # Un día adicional capturado se descuenta
    var("Día adicional capturado (21/12/2026) se descuenta", {
        ("Captura", "C6"): m.TIPOS[1], ("Captura", "C9"): dt.date(2026, 12, 18), ("Captura", "C10"): 2,
        ("Captura", "C20"): dt.date(2026, 12, 21), ("Captura", "D20"): "Prueba"},
        lambda wb, errs: igual(errs, "vence", como_fecha(wb["Resultado"]["C34"].value), dt.date(2026, 12, 23)))


# ------------------------------------------------------------------------------------------------------ recargos

def probar_recargos(b: Banco):
    A, P = "recargos-y-actualizacion.xlsx", "recargos"
    c = casos("recargos-y-actualizacion")
    aux0 = 45  # primera fila de «Datos intermedios»
    claves = ["Entrada", "ClaveLim", "ClavePago", "ClaveAnt", "ClaveRec", "HayAct", "Ant", "ClaveUsada", "Rec"]
    fila = {k: aux0 + i for i, k in enumerate(claves)}

    def entradas_de(e):
        d = {("Captura", "C7"): e["monto"], ("Captura", "C8"): fecha(e["fecha_limite"]),
             ("Captura", "C9"): fecha(e["fecha_de_pago"]), ("Captura", "C10"): "Truncar al diezmilésimo"}
        for k, (mes, valor) in enumerate((e.get("inpc") or {}).items()):
            d[("Captura", f"C{15 + k}")] = int(mes[:4])
            d[("Captura", f"D{15 + k}")] = int(mes[5:7])
            d[("Captura", f"E{15 + k}")] = float(valor)
        return d

    for caso in c["calcular"]:
        def revisar(wb, caso=caso):
            ws, e = wb["Cálculo"], []
            igual(e, "error", ws["B5"].value or "", "")
            igual(e, "factor", f"{ws['C19'].value:.4f}", caso["factor"])
            if "actualizacion" in caso:
                igual(e, "actualización", ws["C8"].value, caso["actualizacion"])
            if "recargos" in caso:
                igual(e, "recargos", ws["C9"].value, caso["recargos"])
            igual(e, "tasa total", f"{ws['C23'].value:.2f}", caso["tasa_total"])
            igual(e, "meses con recargos", ws["C22"].value, caso["meses_con_recargos"])
            for k, cl in (("inpc_antiguo", "ClaveAnt"), ("inpc_reciente", "ClaveUsada")):
                if k in caso:
                    v = ws[f"C{fila[cl]}"].value
                    igual(e, k, f"{int(v) // 100}-{int(v) % 100:02d}", caso[k])
            if "a_pagar" in caso:
                ap = caso["a_pagar"]
                for celda, k in (("D7", "contribucion"), ("D8", "actualizacion"), ("D9", "recargos"), ("D10", "total")):
                    igual(e, f"a pagar: {k}", ws[celda].value, ap[k])
            if "por_anio" in caso:
                obt = []
                for r in range(28, 34):
                    if ws[f"B{r}"].value not in (None, ""):
                        obt.append([int(ws[f"B{r}"].value), int(ws[f"C{r}"].value), f"{ws[f'D{r}'].value:.2f}"])
                igual(e, "por año", obt, caso["por_anio"])
            if "aviso_contiene" in caso:
                contiene(e, "aviso", " ".join(str(ws[f"B{r}"].value or "") for r in range(36, 41)), caso["aviso_contiene"])
            if "detalle" in caso:
                d = wb["Detalle de recargos"]
                obt = [[como_fecha(d[f"C{6 + k}"].value).isoformat(), como_fecha(d[f"D{6 + k}"].value).isoformat()]
                       for k in range(len(caso["detalle"]))]
                igual(e, "detalle", obt, caso["detalle"])
            sin_errores_de_formula(wb, e)
            return e
        b.variante(A, caso["nombre"], entradas_de(caso["entrada"]), revisar, P)
    for caso in c["errores"]:
        e = caso["entrada"]
        if not isinstance(e["monto"], (int, float)) or e["monto"] < 0 or "no existe" in caso["contiene"]:
            b.anotar(P, f"Error «{caso['nombre']}»: lo impide la validación de la celda, se omite", [])
            continue
        b.variante(A, f"Error: {caso['nombre']}", entradas_de(e),
                   lambda wb, caso=caso: (lambda er: (contiene(er, "mensaje", wb["Cálculo"]["B5"].value, caso["contiene"]), er)[1])([]),
                   P)
    for caso in c["tasas_de_mora"]:
        if caso["tasa"] is None or "prorroga_hipotetica" in caso:
            continue
        b.variante(A, f"Tasa de mora {caso['anio']}", {}, lambda wb, caso=caso: (lambda er: (igual(
            er, "tasa", next(f"{wb['Datos'][f'I{r}'].value:.2f}" for r in range(5, 40)
                             if wb["Datos"][f"G{r}"].value == caso["anio"]), caso["tasa"]), er)[1])([]), P)
    hip = next(x for x in c["tasas_de_mora"] if "prorroga_hipotetica" in x)
    b.variante(A, f"Tasa agregada en «Captura» (prórroga hipotética {hip['prorroga_hipotetica']} → {hip['tasa']})",
               {("Captura", "C25"): hip["anio"], ("Captura", "E25"): float(hip["prorroga_hipotetica"])},
               lambda wb: (lambda er: (igual(er, "tasa", f"{wb['Datos']['J15'].value:.2f}" if wb['Datos']['J15'].value else None,
                                             hip["tasa"]), er)[1])([]), P)


# ------------------------------------------------------------------------------------------------------ IVA

def probar_iva(b: Banco):
    import importlib.util
    import referencia
    spec = importlib.util.spec_from_file_location("iva", RAIZ / "generar" / "papel-de-trabajo-iva-mensual.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    A, P = "papel-de-trabajo-iva-mensual.xlsx", "iva"
    claves = list(m.CAPTURA)
    escenarios = [{"nombre": "Ejemplo de la plantilla", "saldo_inicial": m.SALDO_INICIAL,
                   "meses": {str(i + 1): {k: m.EJEMPLO[k][i] for k in claves} for i in range(12)}}]
    escenarios += casos("iva")["escenarios"]
    for esc in escenarios:
        meses = [{k: (esc["meses"].get(str(i + 1), {}).get(k)) for k in claves} for i in range(12)]
        esperado = referencia.iva_ejercicio(meses, esc["saldo_inicial"])
        entradas = {("Captura", "D8"): esc["saldo_inicial"]}
        for i, col in enumerate(m.COLS):
            for k in claves:
                v = meses[i][k]
                entradas[("Captura", f"{col}{m.CAPTURA[k][0]}")] = v if v not in (None, 0) else None
        entradas[("Papel del mes", "D4")] = "Mayo"

        def revisar(wb, esperado=esperado):
            ws, e = wb["Resultado"], []
            filas = {"trasladado": 6, "proporcion": 7, "acreditable": 11, "no_acreditable": 12, "resultado": 14,
                     "disponible": 15, "aplicado": 16, "a_cargo": 17, "genera": 18, "cierre": 20, "a_pagar": 24}
            for i, col in enumerate(m.COLS):
                for k, f in filas.items():
                    obt, esp = ws[f"{col}{f}"].value, esperado[i][k]
                    if obt is None or abs(float(obt) - float(esp)) > 0.004:
                        e.append(f"{m.MESES_CORTOS[i] if hasattr(m, 'MESES_CORTOS') else i + 1} {k}: esperaba {esp}, obtuvo {obt}")
            igual(e, "total del ejercicio a pagar", ws["P24"].value, sum(x["a_pagar"] for x in esperado))
            pap = wb["Papel del mes"]
            totales = [pap[f"D{r}"].value for r in range(8, 45) if pap[f"C{r}"].value == "Total a pagar"]
            igual(e, "papel de mayo: total a pagar", totales[0] if totales else None, esperado[4]["a_pagar"])
            sin_errores_de_formula(wb, e)
            return e[:8]
        b.variante(A, esc["nombre"], entradas, revisar, P)


# ------------------------------------------------------------------------------------------------------ cartera

def probar_cartera(b: Banco):
    import importlib.util
    import referencia
    spec = importlib.util.spec_from_file_location("cartera", RAIZ / "generar" / "control-de-cartera-del-despacho.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    A, P = "control-de-cartera-del-despacho.xlsx", "cartera"
    inh = referencia.inhabiles_declaracion(RAIZ / "datos" / "inhabiles-sat.json")
    guia = {g[0]: g[3:7] for g in m.GUIA}  # la guía es un dato de entrada; la regla de abajo se aplica aparte

    def obligaciones(cl):
        persona = "M" if len(cl[2]) + 1 == 12 else "F"
        clave = m.REG_POR_INDICE[cl[3]][:3] + "-" + persona
        return [cl[5][j] or guia.get(clave, ("", "", "", ""))[j] for j in range(4)]

    for anio, corte in ((2026, dt.date(2026, 12, 1)), (2026, dt.date(2026, 11, 13)), (2027, dt.date(2027, 1, 10))):
        vence = referencia.vencimientos_mensuales(anio, inh)
        pm = referencia.vencimiento_declaracion(dt.date(anio + 1, 3, 31), inh)
        pf = referencia.vencimiento_declaracion(dt.date(anio + 1, 4, 30), inh)
        venc = por_vencer = tarde = 0
        for i, cl in enumerate(m.CLIENTES):
            ob = obligaciones(cl)
            for j in range(3):
                if ob[j] != "Sí":
                    continue
                for k in range(12):
                    presentada = None
                    if k < cl[9] and anio == m.EJERCICIO:
                        presentada = m.presentacion_ejemplo(m._vence_ejemplo(k), k, i)
                    if presentada is None:
                        venc += vence[k] < corte
                        por_vencer += corte <= vence[k] and (vence[k] - corte).days <= 5
                    else:
                        tarde += presentada > vence[k]
        firmas = sum(1 for cl in m.CLIENTES if cl[6] and (cl[6] < corte or (cl[6] - corte).days <= 30))
        opiniones = sum(1 for cl in m.CLIENTES if cl[7] == "Negativa" or (cl[7] == "Positiva" and (corte - cl[8]).days > 30))

        def revisar(wb, vence=vence, pm=pm, pf=pf, venc=venc, por_vencer=por_vencer, tarde=tarde, firmas=firmas,
                    opiniones=opiniones):
            e = []
            d = wb["Datos"]
            igual(e, "vencimientos mensuales", [como_fecha(d[f"D{7 + k}"].value) for k in range(12)], vence)
            igual(e, "anual PM", como_fecha(d["D20"].value), pm)
            igual(e, "anual PF", como_fecha(d["D21"].value), pf)
            t = wb["Tablero"]
            igual(e, "clientes", t["B14"].value, len(m.CLIENTES))
            igual(e, "vencidas sin presentar", t["C14"].value, venc)
            igual(e, "por vencer", t["D14"].value, por_vencer)
            igual(e, "presentadas tarde", t["E14"].value, tarde)
            igual(e, "e.firmas por atender", t["F14"].value, firmas)
            igual(e, "opiniones por atender", t["G14"].value, opiniones)
            igual(e, "vencidas por mes = total", sum(t[f"H{19 + k}"].value or 0 for k in range(12)), venc)
            igual(e, "vencidas por responsable = total", sum(t[f"D{34 + k}"].value or 0 for k in range(8)
                                                              if isinstance(t[f"D{34 + k}"].value, (int, float))), venc)
            sin_errores_de_formula(wb, e)
            return e
        b.variante(A, f"Ejercicio {anio}, corte al {corte.isoformat()}: vencimientos y tablero",
                   {("Tablero", "C6"): anio, ("Tablero", "C7"): corte}, revisar, P)


# ------------------------------------------------------------------------------------------------------ RFC

def probar_rfc(b: Banco):
    A, P = "validar-lista-de-rfc.xlsx", "rfc"
    c = casos("rfc-mx")
    lista = [x for x in c["rfc"] if x["entrada"].strip()]
    vacios = [x for x in c["rfc"] if not x["entrada"].strip()]
    for x in vacios:
        b.anotar(P, f"{x['nombre']}: un renglón vacío no se valida (queda en blanco), se omite", [])
    extra = [x for x, cl in zip(c["lista"]["entrada"].replace(";", "\n").split("\n"), c["lista"]["clases"] + [None] * 9)]
    extra = [(x.strip(), v) for x, v in zip([y for y in extra if y.strip()], c["lista"]["validos"])]
    extra = [(x, v) for (x, v), cl in zip(extra, c["lista"]["clases"]) if cl == "rfc"]
    entradas = {("Captura", f"B{6 + i}"): None for i in range(10)}
    for i, x in enumerate(lista):
        entradas[("Captura", f"B{6 + i}")] = x["entrada"]
        entradas[("Captura", f"C{6 + i}")] = x["nombre"]
    base = 6 + len(lista)
    for i, (x, _) in enumerate(extra):
        entradas[("Captura", f"B{base + i}")] = x
        entradas[("Captura", f"C{base + i}")] = "lista"
    tipos = {"fisica": "Física", "moral": "Moral", "generico_nacional": "Genérico nacional",
             "generico_extranjero": "Genérico extranjero", None: "—"}

    def revisar(wb):
        errs = []
        cap, cal = wb["Captura"], wb["Cálculo"]
        for i, x in enumerate(lista):
            r = 6 + i
            e = []
            igual(e, "¿válido?", cap[f"F{r}"].value, "Sí" if x["valido"] else "No")
            igual(e, "tipo", cap[f"E{r}"].value, tipos[x["tipo"]])
            cods = [s.strip() for s in (cal[f"T{r}"].value or "").split(",") if s.strip()]
            igual(e, "códigos", sorted(set(cods)), sorted(set(x["errores"])))
            if "digito_esperado" in x:
                igual(e, "dígito esperado", str(cap[f"H{r}"].value), x["digito_esperado"])
            if "mensaje" in x:
                contiene(e, "motivo", cap[f"G{r}"].value, x["mensaje"])
            if "advertencia_contiene" in x:
                contiene(e, "advertencia", cap[f"I{r}"].value, x["advertencia_contiene"])
            if "rfc" in x:
                igual(e, "normalizado", cap[f"D{r}"].value, x["rfc"])
            errs += [f"{x['nombre']}: {m}" for m in e]
        for i, (x, v) in enumerate(extra):
            igual(errs, f"lista «{x}»", cap[f"F{base + i}"].value, "Sí" if v else "No")
        # El resumen cuenta lo mismo que los renglones
        validos = sum(1 for i in range(len(lista) + len(extra)) if cap[f"F{6 + i}"].value == "Sí")
        igual(errs, "resumen: válidos", wb["Resultado"]["D5"].value, validos)
        igual(errs, "resumen: no pasan", wb["Resultado"]["E5"].value, len(lista) + len(extra) - validos)
        sin_errores_de_formula(wb, errs, ["Captura", "Resultado"])
        return errs

    b.variante(A, f"{len(lista)} RFC de rfc-mx y {len(extra)} de su lista, en una sola hoja", entradas, revisar, P)
    b.variante(A, "Los ejemplos de la plantilla, sin errores de fórmula", {},
               lambda wb: (lambda e: (sin_errores_de_formula(wb, e), e)[1])([]), P)


# ------------------------------------------------------------------------------------------------------ ISR de sueldos

def probar_isr(b: Banco):
    """Contra los casos de calculadoras-de-nomina-mx (ISR de un sueldo), todos en una sola hoja."""
    A, P = "isr-sueldos-y-salarios.xlsx", "isr"
    lista = casos("calculadoras-de-nomina-mx")["isr_sueldo"]
    nombres = {"mensual": "Mensual", "quincenal": "Quincenal", "decenal": "Decenal", "semanal": "Semanal", "diario": "Diario"}
    entradas = {}
    for k in range(40):
        for col in "CDEFG":
            entradas[("Captura", f"{col}{9 + k}")] = None
    for k, c in enumerate(lista):
        e = c["entrada"]
        r = 9 + k
        entradas[("Captura", f"C{r}")] = c["nombre"][:40]
        entradas[("Captura", f"D{r}")] = nombres[e.get("periodo", "mensual")]
        entradas[("Captura", f"E{r}")] = e.get("mes", 12)
        entradas[("Captura", f"F{r}")] = float(e["ingreso"])
        entradas[("Captura", f"G{r}")] = "Sí" if e.get("solo_salario_minimo") else "No"
    entradas[("Paso a paso", "C4")] = 2

    def revisar(wb):
        errs = []
        cal = wb["Cálculo"]
        for k, c in enumerate(lista):
            r, esp, e = 9 + k, c["esperado"], []
            sm = c["entrada"].get("solo_salario_minimo")
            igual(e, "ISR a retener", cal[f"O{r}"].value, esp["isr_a_retener"])
            igual(e, "ISR según tarifa", cal[f"L{r}"].value, esp["isr_tarifa"])
            if not sm:
                igual(e, "renglón", cal[f"F{r}"].value, esp["renglon"])
                igual(e, "subsidio", cal[f"N{r}"].value, esp["subsidio"])
                igual(e, "subsidio no entregado", cal[f"P{r}"].value, esp["subsidio_no_entregado"])
            errs += [f"{c['nombre']}: {x}" for x in e]
        igual(errs, "total a retener", cal["O49"].value, round(sum(c["esperado"]["isr_a_retener"] for c in lista), 2))
        pap = wb["Paso a paso"]
        igual(errs, "paso a paso, renglón 2: ISR a retener", pap["C17"].value, lista[1]["esperado"]["isr_a_retener"])
        igual(errs, "paso a paso, renglón 2: ISR según tarifa", pap["C14"].value, lista[1]["esperado"]["isr_tarifa"])
        sin_errores_de_formula(wb, errs)
        return errs

    b.variante(A, f"{len(lista)} casos de calculadoras-de-nomina-mx (los cinco periodos, enero, tope del subsidio, salario mínimo)",
               entradas, revisar, P)
    b.variante(A, "Los ejemplos de la plantilla, sin errores de fórmula", {},
               lambda wb: (lambda e: (sin_errores_de_formula(wb, e), e)[1])([]), P)


# ------------------------------------------------------------------------------------------------------ segunda tanda

def generador(script):
    import importlib.util
    spec = importlib.util.spec_from_file_location(script.replace("-", "_"), RAIZ / "generar" / f"{script}.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def nombres(archivo):
    """Nombre definido -> (hoja, celda) de una plantilla publicada."""
    wb = load_workbook(PLANTILLAS / archivo)
    salida = {}
    for n, d in wb.defined_names.items():
        if "!" in d.attr_text:
            hoja, ref = d.attr_text.rsplit("!", 1)
            salida[n] = (hoja.strip("'"), ref.replace("$", "").split(":")[0])
    return salida


def bloque_inpc(archivo, extra):
    """Entradas para el bloque «INPC que no trae la hoja INPC» de la captura (vacía los renglones de ejemplo)."""
    ws = load_workbook(PLANTILLAS / archivo)["Captura"]
    pos = next((c.row, c.column) for fila in ws.iter_rows() for c in fila if c.value == "INPC que no trae la hoja «INPC»")
    from openpyxl.utils import get_column_letter as L
    r0, c0 = pos[0] + 3, pos[1]
    entradas = {}
    for k in range(10):
        for j in range(3):
            entradas[("Captura", f"{L(c0 + j)}{r0 + k}")] = None
    for k, (a, m, v) in enumerate(extra):
        entradas[("Captura", f"{L(c0)}{r0 + k}")] = a
        entradas[("Captura", f"{L(c0 + 1)}{r0 + k}")] = m
        entradas[("Captura", f"{L(c0 + 2)}{r0 + k}")] = v
    return entradas


def cerca(errores, que, obtenido, esperado, tol=0.005):
    if esperado is None:
        if obtenido not in (None, ""):
            errores.append(f"{que}: esperaba vacío, obtuvo {obtenido!r}")
        return
    if not isinstance(obtenido, (int, float)) or abs(float(obtenido) - float(esperado)) > tol:
        errores.append(f"{que}: esperaba {float(esperado):.4f}, obtuvo {obtenido!r}")


def probar_depreciacion(b: Banco):
    import referencia
    m = generador("papel-de-trabajo-depreciacion-fiscal")
    I = generador("inpc")
    A, P = m.ARCHIVO, "depreciacion"
    cat = {n: (p / 100, tope, auto) for n, p, _, _, tope, auto in m.CATALOGO}
    for esc in casos("anuales")["depreciacion"]:
        red = esc.get("redondeo", I.REDONDEO[0])
        if esc.get("usar_ejemplo"):
            ej, acts = m.EJERCICIO, [dict(desc=e[0], tipo=e[1], pct=e[2], adq=e[3], uso=e[4], moi=e[5], acumulada=e[6],
                                          baja=e[7], motivo=e[8]) for e in m.EJEMPLO]
        else:
            ej = esc["ejercicio"]
            acts = [dict(a, adq=fecha(a["adq"]), uso=fecha(a["uso"]) if a.get("uso") else None,
                         baja=fecha(a["baja"]) if a.get("baja") else None) for a in esc["activos"]]
        extra = [tuple(x) for x in esc.get("inpc_extra", [])]
        inpc = referencia.inpc_tabla(RAIZ / "datos" / "inpc.json", {(a, mm): v for a, mm, v in extra})
        ref = [dict(pct_max=cat[a["tipo"]][0], pct=a.get("pct"), tope=cat[a["tipo"]][1], auto=cat[a["tipo"]][2],
                    adq=a["adq"], uso=a.get("uso"), moi=a["moi"], acumulada=a.get("acumulada"), baja=a.get("baja"),
                    motivo=a.get("motivo")) for a in acts]
        esperado = referencia.depreciacion(ref, ej, inpc, red == I.REDONDEO[1])
        entradas = {("Captura", "D7"): ej, ("Captura", "D9"): red}
        if extra or not esc.get("usar_ejemplo"):
            entradas.update(bloque_inpc(A, extra))
        if not esc.get("usar_ejemplo"):
            for k in range(m.N_ACT):
                a = acts[k] if k < len(acts) else {}
                r = m.F0 + k
                for col, clave in zip("CDEFGHIJK", ["desc", "tipo", "pct", "adq", "uso", "moi", "acumulada", "baja", "motivo"]):
                    entradas[("Captura", f"{col}{r}")] = a.get(clave)

        def revisar(wb, esperado=esperado, fijos=esc.get("deduccion_esperada", {})):
            e, ws = [], wb["Cálculo"]
            for k, v in fijos.items():  # cifra fija del caso, además del cálculo de referencia
                cerca(e, f"activo {k}: deducción histórica fija del caso", ws[f"K{m.F0 + int(k) - 1}"].value, v)
            for k, x in enumerate(esperado):
                r = m.F0 + k
                cerca(e, f"activo {k + 1}: acumulada", ws[f"H{r}"].value, x["acumulada"])
                cerca(e, f"activo {k + 1}: deducción histórica", ws[f"K{r}"].value, x["deduccion"])
                cerca(e, f"activo {k + 1}: factor", ws[f"P{r}"].value, x["factor"], 0.00005)
                cerca(e, f"activo {k + 1}: deducción actualizada", ws[f"Q{r}"].value, x["actualizada"])
            cerca(e, "total actualizado en «Resumen»", wb["Resumen"]["E14"].value, sum(x["actualizada"] for x in esperado))
            sin_errores_de_formula(wb, e)
            return e[:8]
        b.variante(A, esc["nombre"], entradas, revisar, P)
    b.variante(A, "El ejemplo de la plantilla, sin errores de fórmula", {},
               lambda wb: (lambda e: (sin_errores_de_formula(wb, e), e)[1])([]), P)


def probar_ajuste(b: Banco):
    import referencia
    m = generador("papel-de-trabajo-ajuste-anual-por-inflacion")
    I = generador("inpc")
    A, P = m.ARCHIVO, "ajuste"
    for esc in casos("anuales")["ajuste"]:
        red = esc.get("redondeo", I.REDONDEO[0])
        if esc.get("usar_ejemplo"):
            ej, pm, cred, deu = m.EJERCICIO, 1, [x[2] for x in m.CREDITOS], [x[2] for x in m.DEUDAS]
        else:
            ej, pm, cred, deu = esc["ejercicio"], esc["primer_mes"], esc["creditos"], esc["deudas"]
        extra = [tuple(x) for x in esc.get("inpc_extra", [])]
        inpc = referencia.inpc_tabla(RAIZ / "datos" / "inpc.json", {(a, mm): v for a, mm, v in extra})
        tc = [sum((c[i] or 0) for c in cred) for i in range(12)]
        td = [sum((c[i] or 0) for c in deu) for i in range(12)]
        esperado = referencia.ajuste_anual(tc, td, ej, pm, inpc, red == I.REDONDEO[1])
        entradas = {("Captura", "C7"): ej, ("Captura", "C8"): pm, ("Captura", "C9"): red}
        entradas.update(bloque_inpc(A, extra))
        if not esc.get("usar_ejemplo"):
            for r0, filas in ((m.R_CRED, cred), (m.R_DEU, deu)):
                for k in range(m.N_CON):
                    for i, col in enumerate(m.COLS):
                        entradas[("Captura", f"{col}{r0 + k}")] = filas[k][i] if k < len(filas) else None

        def revisar(wb, esperado=esperado):
            e, ws = [], wb["Resultado"]
            cerca(e, "saldo promedio de créditos", ws["C20"].value, esperado["promedio_creditos"])
            cerca(e, "saldo promedio de deudas", ws["D20"].value, esperado["promedio_deudas"])
            cerca(e, "factor de ajuste anual", ws["D25"].value, esperado["factor"], 0.00005)
            cerca(e, "ajuste acumulable", ws["D29"].value, esperado["acumulable"])
            cerca(e, "ajuste deducible", ws["D30"].value, esperado["deducible"])
            sin_errores_de_formula(wb, e)
            return e
        b.variante(A, esc["nombre"], entradas, revisar, P)
    b.variante(A, "El ejemplo de la plantilla (falta el INPC de diciembre de 2026): lo avisa y no calcula el ajuste", {},
               lambda wb: (lambda e: (contiene(e, "aviso", wb["Resultado"]["B32"].value, "Falta el INPC"),
                                      igual(e, "ajuste deducible", wb["Resultado"]["D30"].value, 0),
                                      sin_errores_de_formula(wb, e), e)[-1])([]), P)


def probar_personas_morales(b: Banco):
    import referencia
    m = generador("papel-de-trabajo-anual-personas-morales")
    I = generador("inpc")
    A, P = m.ARCHIVO, "morales"
    N = nombres(A)
    ejemplo = {nom: v for nom, _, _, v in m.CAPTURA if nom} | {nom: v for nom, _, fx, v in m.CONCILIACION if nom and not fx}
    for esc in casos("anuales")["personas_morales"]:
        red = esc.get("redondeo", I.REDONDEO[0])
        extra = [tuple(x) for x in esc.get("inpc_extra", [])]
        inpc = referencia.inpc_tabla(RAIZ / "datos" / "inpc.json", {(a, mm): v for a, mm, v in extra})
        if esc.get("usar_ejemplo"):
            cap = dict(ejemplo, CufinSaldo=m.CUFIN_EJ[0], CufinFecha=m.CUFIN_EJ[1], CucaSaldo=m.CUCA_EJ[0], CucaFecha=m.CUCA_EJ[1])
            perdidas = [{"origen": o, "historica": h, "remanente": rm, "fecha": f} for o, h, rm, f in m.PERDIDAS]
            cufin_mov, cuca_mov, ej = m.CUFIN_EJ[2], m.CUCA_EJ[2], m.EJERCICIO
        else:
            cap = {k: (fecha(v) if k.endswith("Fecha") else v) for k, v in esc["captura"].items()}
            perdidas = [dict(p, fecha=fecha(p["fecha"]) if p.get("fecha") else None) for p in esc["perdidas"]]
            cufin_mov, cuca_mov, ej = esc["cufin_mov"], esc["cuca_mov"], esc["ejercicio"]
        c = dict(cap, ejercicio=ej, redondear=red == I.REDONDEO[1],
                 perdidas=perdidas, cufin_mov=cufin_mov, cuca_mov=cuca_mov)
        esperado = referencia.anual_pm(c, inpc)
        entradas = {N["Ejercicio"]: ej, N["Diezmilesimo"]: red}
        entradas.update(bloque_inpc(A, extra))
        if not esc.get("usar_ejemplo"):
            for nom in list(ejemplo) + ["CufinSaldo", "CufinFecha", "CucaSaldo", "CucaFecha", "Cufin10"]:
                v = cap.get(nom)
                if nom == "NoDisminuyeron":
                    v = v or "Sí"
                entradas[N[nom]] = v
            for k in range(m.N_PER):
                p = perdidas[k] if k < len(perdidas) else {}
                r = 8 + k
                for col, clave in zip("BCDE", ["origen", "historica", "remanente", "fecha"]):
                    entradas[("Pérdidas", f"{col}{r}")] = p.get(clave)
            for pref, movs in (("CufinMov", cufin_mov), ("CucaMov", cuca_mov)):
                r0 = int(N[pref][1][1:])
                for k in range(m.N_MOV):
                    mv = movs[k] if k < len(movs) else (None, None, None)
                    for col, v in zip("BCD", mv):
                        entradas[("Captura", f"{col}{r0 + k}")] = v

        def revisar(wb, x=esperado, es_ejemplo=bool(esc.get("usar_ejemplo"))):
            e, ws = [], wb["Resultado"]
            for celda, clave in (("D24", "diferencia"), ("D26", "utilidad"), ("D27", "perdida"), ("D29", "aplicadas"),
                                 ("D30", "resultado"), ("D32", "isr"), ("D35", "saldo"), ("D36", "a_pesos"), ("D37", "favor")):
                cerca(e, clave, ws[celda].value, x[clave])
            cerca(e, "coeficiente", ws["D41"].value, x["coeficiente"], 0.00005)
            cerca(e, "base de la PTU", wb["PTU"]["D9"].value, x["base_ptu"])
            cerca(e, "PTU por repartir", wb["PTU"]["D11"].value, x["ptu"])
            if es_ejemplo:
                cerca(e, "diferencia de la conciliación (cero en el ejemplo)", wb["Conciliación"]["D25"].value, 0)
            else:
                cerca(e, "conciliación contra el cálculo fiscal", wb["Conciliación"]["D24"].value, x["diferencia"])
            cu = wb["CUFIN y CUCA"]
            filas = {cu[f"B{r}"].value: cu[f"I{r}"].value for r in range(5, 80) if cu[f"B{r}"].value}
            cerca(e, "utilidad fiscal neta", filas.get("Utilidad fiscal neta del ejercicio (negativa: disminuye la cuenta)"), x["ufin"])
            cerca(e, "CUFIN al cierre", filas.get("Saldo de la CUFIN al cierre del ejercicio"), x["cufin"])
            cerca(e, "CUCA al cierre", filas.get("Saldo de la CUCA al cierre del ejercicio"), x["cuca"])
            sin_errores_de_formula(wb, e)
            return e[:10]
        b.variante(A, esc["nombre"], entradas, revisar, P)


def probar_personas_fisicas(b: Banco):
    import referencia
    from decimal import Decimal
    m = generador("papel-de-trabajo-anual-personas-fisicas")
    A, P = m.ARCHIVO, "fisicas"
    N = nombres(A)
    tar = [t for t in json.loads((RAIZ / "datos" / "tarifas-isr.json").read_text(encoding="utf-8"))["registros"]
           if t["tarifa"] == "anual" and t["ejercicio"] == 2026]
    renglones = [(Decimal(t["limite_inferior_mxn"]), Decimal(t["cuota_fija_mxn"]), Decimal(t["tasa_excedente_pct"]) / 100) for t in tar]
    uma = Decimal(next(u for u in json.loads((RAIZ / "datos" / "uma.json").read_text(encoding="utf-8"))["registros"]
                       if u["anio"] == 2026)["anual_mxn"])
    topes = dict(m.COLEGIATURAS)
    ejemplo = {nom: v for nom, _, _, v, _ in m.CAPTURA if nom}
    for esc in casos("anuales")["personas_fisicas"]:
        if esc.get("usar_ejemplo"):
            cap, alumnos = ejemplo, [(n, p) for _, n, p in m.ALUMNOS]
        else:
            cap, alumnos = esc["captura"], [tuple(a) for a in esc["alumnos"]]
        esperado = referencia.anual_pf(dict(cap, alumnos=alumnos), renglones, uma, topes)
        entradas = {}
        if not esc.get("usar_ejemplo"):
            for nom in ejemplo:
                v = cap.get(nom)
                if nom in ("ArrOpcion", "DivAcredita") and v is None:
                    v = "Sí"
                entradas[N[nom]] = v
            r0 = int(N["ColAlumno"][1][1:])
            for k in range(m.N_ALUMNOS):
                a = alumnos[k] if k < len(alumnos) else (None, None)
                entradas[("Captura", f"B{r0 + k}")] = f"Alumno {k + 1}" if a[0] else None
                entradas[("Captura", f"C{r0 + k}")] = a[0]
                entradas[("Captura", f"D{r0 + k}")] = a[1]

        def revisar(wb, x=esperado, fijos=esc.get("esperado", {})):
            e, ws = [], wb["Resultado"]
            for clave, v in fijos.items():  # cifra fija del caso, además del cálculo de referencia
                cerca(e, f"{clave} (cifra fija del caso)", ws[{"funerales": "D21", "retiro": "D32"}[clave]].value, v)
            for celda, clave in (("D18", "suma"), ("D21", "funerales"), ("D32", "retiro"), ("D29", "tope"), ("D33", "personales"), ("D36", "colegiaturas"),
                                 ("D38", "base"), ("D44", "isr"), ("D51", "acreditable"), ("D53", "cargo"), ("D54", "a_pesos"),
                                 ("D55", "favor")):
                cerca(e, clave, ws[celda].value, x[clave])
            sin_errores_de_formula(wb, e)
            return e
        b.variante(A, esc["nombre"], entradas, revisar, P)
    from decimal import Decimal as D
    tabla = [(D(t["ingresos_anuales_hasta_mxn"]), D(t["tasa_pct"]) / 100)
             for t in json.loads((RAIZ / "datos" / "tarifa-resico-personas-fisicas-anual.json").read_text(encoding="utf-8"))["registros"]
             if t["ejercicio"] == 2026]
    for esc in casos("anuales")["resico"]:
        ing, pag, ret = m.RESICO_EJ if esc.get("usar_ejemplo") else (esc["ingresos"], esc["pagos"], esc["retenido"])
        x = referencia.resico_anual(ing, pag, ret, tabla)
        entradas = {} if esc.get("usar_ejemplo") else {("RESICO", "D6"): ing, ("RESICO", "D7"): pag, ("RESICO", "D8"): ret}

        def revisar(wb, x=x):
            e, ws = [], wb["RESICO"]
            if x is None:
                contiene(e, "aviso", ws["B16"].value, "tres millones quinientos mil")
                igual(e, "tasa", ws["D9"].value, None)
            else:
                cerca(e, "tasa", ws["D9"].value, x["tasa"], 0.00001)
                cerca(e, "ISR anual", ws["D10"].value, x["isr"])
                cerca(e, "a cargo", ws["D12"].value, x["cargo"])
                cerca(e, "a favor", ws["D14"].value, x["favor"])
            return e
        b.variante(A, f"RESICO: {esc['nombre']}", entradas, revisar, "resico")


def probar_honorarios(b: Banco):
    import referencia
    m = generador("calculadora-de-honorarios-del-despacho")
    A, P = m.ARCHIVO, "honorarios"
    N = nombres(A)
    for esc in casos("anuales")["honorarios"]:
        factores = dict(m.FACTORES)
        factores.update(esc.get("factores", {}))
        clientes = [{"nombre": c[0], "regimen": c[1], "cfdi": c[2], "trab": c[3],
                     "tareas": {f: c[4 + i] == "Sí" for i, f in enumerate(m.FLAGS)}, "extra": c[11], "honorario": c[12]}
                    for c in m.CLIENTES]
        if esc.get("cliente_extra"):
            clientes.append(esc["cliente_extra"])
        c = {"equipo": m.EQUIPO, "gastos": m.GASTOS, "min": {t[0]: t[3] for t in m.TAREAS}, "factores": factores,
             "margen": esc.get("margen", 0.30), "minimo": esc.get("minimo", 1500) if "minimo" in esc else 1500, "clientes": clientes}
        x = referencia.honorarios(c)
        entradas = {}
        if not esc.get("usar_ejemplo"):
            entradas[N["Margen"]] = c["margen"]
            entradas[N["Minimo"]] = c["minimo"]
            wbt = load_workbook(PLANTILLAS / A)["Tareas"]
            for r in range(1, 40):
                if wbt[f"B{r}"].value in esc.get("factores", {}):
                    entradas[("Tareas", f"D{r}")] = esc["factores"][wbt[f"B{r}"].value]
            if esc.get("cliente_extra"):
                ce, r = esc["cliente_extra"], 7 + len(m.CLIENTES)
                vals = [ce["nombre"], ce["regimen"], ce["cfdi"], ce["trab"]] + ["Sí" if ce["tareas"].get(f) else "No" for f in m.FLAGS] \
                    + [ce["extra"], ce["honorario"]]
                for col, v in zip("BCDEFGHIJKLMN", vals):
                    entradas[("Clientes", f"{col}{r}")] = v

        def revisar(wb, x=x, n=len(clientes)):
            e = []
            cerca(e, "costo por hora", wb["Despacho"][N["CostoHora"][1]].value, x["costo_hora"])
            ws = wb["Clientes"]
            for k, cl in enumerate(x["clientes"]):
                r = 7 + k
                cerca(e, f"cliente {k + 1}: horas", ws[f"O{r}"].value, cl["horas"])
                cerca(e, f"cliente {k + 1}: costo", ws[f"P{r}"].value, cl["costo"])
                cerca(e, f"cliente {k + 1}: precio sugerido", ws[f"Q{r}"].value, cl["precio"])
                cerca(e, f"cliente {k + 1}: diferencia", ws[f"R{r}"].value, cl["dif"])
            t = wb["Tablero"]
            igual(e, "clientes en la cartera", t["F5"].value, n)
            igual(e, "clientes que cuestan más de lo que pagan", t["F13"].value, sum(1 for cl in x["clientes"] if cl["dif"] < 0))
            peor = min(x["clientes"], key=lambda cl: cl["dif"])
            cerca(e, "primer renglón del tablero (el peor)", t["F20"].value, peor["dif"])
            sin_errores_de_formula(wb, e)
            return e[:8]
        b.variante(A, esc["nombre"], entradas, revisar, P)


# ------------------------------------------------------------------------------------------------------ Word

def probar_docx(b: Banco):
    """Los formatos de Word abren, traen sus campos por llenar y su pie, y LibreOffice Writer los convierte a PDF."""
    from docx import Document
    from comun import PIE
    for ruta in sorted(PLANTILLAS.glob("*.docx")):
        errs = []
        doc = Document(ruta)
        texto = "\n".join(p.text for p in doc.paragraphs)
        texto += "\n".join(c.text for t in doc.tables for f in t.rows for c in f.cells)
        campos = texto.count("[")
        if campos < 10:
            errs.append(f"sólo {campos} campos por llenar")
        if texto.count("[") != texto.count("]"):
            errs.append("corchetes sin cerrar")
        if PIE not in doc.sections[0].footer.paragraphs[0].text:
            errs.append("falta el pie de la licencia")
        if any(x in texto for x in ("artículo", "Artículo", "LISR", "CFF", "LIVA")):
            errs.append("cita una ley: el formato no debe llevar contenido legal")
        b.anotar("word", f"{ruta.name}: abre, {campos} campos, pie y sin citas legales", errs)
        perfil = b.tmp / "perfil-word"
        r = subprocess.run(["soffice", f"-env:UserInstallation=file://{perfil}", "--headless", "--convert-to", "pdf",
                            "--outdir", str(b.tmp / "word"), str(ruta)], capture_output=True, timeout=300)
        if (b.tmp / "word" / (ruta.stem + ".pdf")).exists():
            b.anotar("word", f"{ruta.name}: LibreOffice Writer lo convierte a PDF", [])
        elif os.environ.get("CI"):
            b.anotar("word", f"{ruta.name}: LibreOffice Writer lo convierte a PDF", [r.stderr.decode()[-200:] or "sin PDF"])
        else:
            b.anotar("word", f"{ruta.name}: sin LibreOffice Writer en esta máquina, la conversión se prueba en el CI", [])


# ------------------------------------------------------------------------------------------------------ al día

def probar_al_dia(b: Banco):
    """Las plantillas publicadas son las que producen los generadores de hoy (mismas fórmulas y valores)."""
    import importlib.util
    for script in sorted((RAIZ / "generar").glob("*.py")):
        if script.name in ("comun.py", "documento.py", "inhabiles.py", "inpc.py", "todo.py", "vistas.py"):
            continue
        spec = importlib.util.spec_from_file_location(script.stem.replace("-", "_"), script)
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        if not hasattr(m, "construir") or not m.ARCHIVO.endswith(".xlsx"):
            continue
        ruta = b.tmp / "al-dia" / m.ARCHIVO
        ruta.parent.mkdir(parents=True, exist_ok=True)
        m.construir().save(ruta)
        nuevo, publicado = load_workbook(ruta), load_workbook(PLANTILLAS / m.ARCHIVO)
        errs = []
        if nuevo.sheetnames != publicado.sheetnames:
            errs.append(f"hojas distintas: {nuevo.sheetnames} contra {publicado.sheetnames}")
        else:
            for hoja in nuevo.sheetnames:
                a, p = nuevo[hoja], publicado[hoja]
                for fila in a.iter_rows():
                    for c in fila:
                        if c.value != p[c.coordinate].value:
                            errs.append(f"{hoja}!{c.coordinate}")
                            break
                    if len(errs) > 3:
                        break
        b.anotar("al-dia", f"{m.ARCHIVO} igual a su generador", errs)


PRUEBAS = {"plazos": probar_plazos, "recargos": probar_recargos, "iva": probar_iva, "cartera": probar_cartera, "rfc": probar_rfc, "isr": probar_isr,
           "depreciacion": probar_depreciacion, "ajuste": probar_ajuste, "morales": probar_personas_morales,
           "fisicas": probar_personas_fisicas, "honorarios": probar_honorarios, "word": probar_docx, "al-dia": probar_al_dia}


def main():
    elegidas = sys.argv[1:] or list(PRUEBAS)
    if not shutil.which("soffice"):
        raise SystemExit("Falta LibreOffice (soffice) para recalcular las fórmulas.")
    with tempfile.TemporaryDirectory(prefix="plantillas-") as t:
        b = Banco(pathlib.Path(t))
        for nombre in elegidas:
            PRUEBAS[nombre](b)
        b.correr()
    total = len(b.resultados)
    malos = [r for r in b.resultados if not r[2]]
    por = {}
    for p, _, ok, _ in b.resultados:
        a = por.setdefault(p, [0, 0])
        a[0 if ok else 1] += 1
    for p, (bien, mal) in por.items():
        print(f"{'VERDE' if not mal else 'ROJO '}  {p:<10} {bien} de {bien + mal} casos")
    for p, n, _, d in malos:
        print(f"  ROJO  [{p}] {n}: {d[:400]}")
    print(f"{total - len(malos)} de {total} casos en verde.")
    sys.exit(1 if malos else 0)


if __name__ == "__main__":
    main()
