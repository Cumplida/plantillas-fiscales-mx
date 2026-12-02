#!/usr/bin/env python3
"""Pruebas de las fórmulas: llena cada plantilla con los casos, la recalcula con LibreOffice sin interfaz y compara.

    python3 pruebas/probar.py                 todas
    python3 pruebas/probar.py plazos rfc      sólo esas (plazos, recargos, rfc, iva, cartera, isr, al-dia)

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
        if script.name in ("comun.py", "documento.py", "inhabiles.py", "todo.py", "vistas.py"):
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
           "word": probar_docx, "al-dia": probar_al_dia}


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
