"""Cálculos de referencia, hechos aparte en Python, contra los que se comparan las fórmulas de las plantillas.

No usan nada de generar/: leen las mismas reglas de la ley y las aplican con aritmética decimal.
Licencia MIT (ver LICENSE-MIT).
"""

from __future__ import annotations

import datetime as dt
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal

TASA = Decimal("0.16")  # LIVA 1, segundo párrafo
C = Decimal("0.01")


def d(x):
    return Decimal(str(x or 0))


def a_pesos(x: Decimal) -> int:
    """CFF 20: de 1 a 50 centavos a la unidad anterior; de 51 a 99 a la siguiente."""
    cent = int((x * 100).quantize(Decimal(1), ROUND_HALF_UP))
    pesos, resto = divmod(cent, 100)
    return pesos + 1 if resto >= 51 else pesos


def iva_ejercicio(meses, saldo_inicial):
    """meses: lista de 12 dict con g16, iva16 (o None), g0, ex, acr_g, acr_e, acr_i, ret_ent, ret_cli, ret_ter, devol."""
    salida = []
    disponible = d(saldo_inicial)
    for m in meses:
        tras = (d(m["g16"]) * TASA).quantize(C, ROUND_HALF_UP) if m.get("iva16") in (None, "") else d(m["iva16"])
        g, ex = d(m["g16"]) + d(m["g0"]), d(m["ex"])
        prop = Decimal(1) if ex == 0 else (g / (g + ex)).quantize(Decimal("0.0001"), ROUND_DOWN)  # CFF 17-A
        indist = (d(m["acr_i"]) * prop).quantize(C, ROUND_HALF_UP)
        acred = d(m["acr_g"]) + indist + d(m["ret_ent"])
        resultado = tras - acred - d(m["ret_cli"])  # LIVA 5-D
        aplicado = min(resultado, max(disponible, Decimal(0))) if resultado > 0 else Decimal(0)  # LIVA 6
        cargo = max(resultado, Decimal(0)) - aplicado
        genera = max(-resultado, Decimal(0))
        cierre = disponible - aplicado + genera - d(m["devol"])
        salida.append({
            "trasladado": tras, "proporcion": prop, "acreditable": acred, "no_acreditable": d(m["acr_e"]) + d(m["acr_i"]) - indist,
            "resultado": resultado, "disponible": disponible, "aplicado": aplicado, "a_cargo": cargo, "genera": genera,
            "cierre": cierre, "a_pagar": a_pesos(cargo) + a_pesos(d(m["ret_ter"])),
        })
        disponible = cierre
    return salida


# ------------------------------------------------------------------------------------------------------ cartera

def vencimiento_declaracion(fecha: dt.date, inhabiles_declaracion: set) -> dt.date:
    """CFF 12: si el último día es inhábil (sábado, domingo o día que no se cuenta para declarar), pasa al siguiente hábil."""
    while fecha.weekday() >= 5 or fecha in inhabiles_declaracion:
        fecha += dt.timedelta(days=1)
    return fecha


def vencimientos_mensuales(anio, inhabiles_declaracion):
    """Día 17 del mes siguiente (LISR 14, 106, 113-E, 116; LIVA 5-D y 32, fr. VIII), prorrogado (CFF 12)."""
    salida = []
    for m in range(1, 13):
        a, mm = (anio, m + 1) if m < 12 else (anio + 1, 1)
        salida.append(vencimiento_declaracion(dt.date(a, mm, 17), inhabiles_declaracion))
    return salida


def _enesimo_lunes(anio, mes, n):
    d1 = dt.date(anio, mes, 1)
    return d1 + dt.timedelta(days=(7 - d1.weekday()) % 7 + 7 * (n - 1))


def inhabiles_declaracion(ruta_json, desde=2022, hasta=2028):
    """Días que no se cuentan para declarar: CFF 12, primer párrafo, y días inhábiles del SAT (sin sus vacaciones)."""
    import json
    datos = json.loads(open(ruta_json, encoding="utf-8").read())
    dias = set()
    for a in range(desde, hasta + 1):
        dias |= {dt.date(a, 1, 1), _enesimo_lunes(a, 2, 1), _enesimo_lunes(a, 3, 3), dt.date(a, 5, 1), dt.date(a, 5, 5),
                 dt.date(a, 9, 16), _enesimo_lunes(a, 11, 3), dt.date(a, 12, 25)}
    for r in datos["registros"]:
        if r["tipo"] == "vacaciones":
            continue  # CFF 12, segundo párrafo: para declarar y pagar son hábiles
        d0, d1 = dt.date.fromisoformat(r["desde"]), dt.date.fromisoformat(r["hasta"])
        while d0 <= d1:
            dias.add(d0)
            d0 += dt.timedelta(days=1)
    return dias


# ------------------------------------------------------------------------------------------------------ INPC y factores

def r2(x: Decimal) -> Decimal:
    return x.quantize(C, ROUND_HALF_UP)


def inpc_tabla(ruta_json, extra=None):
    """INPC por mes contado como año*12 + mes - 1, del DOF (datos/inpc.json) y los que se agreguen."""
    import json
    datos = json.loads(open(ruta_json, encoding="utf-8").read())
    t = {int(r["mes"][:4]) * 12 + int(r["mes"][5:7]) - 1: Decimal(r["valor"]) for r in datos["registros"]}
    for (a, m), v in (extra or {}).items():
        t.setdefault(a * 12 + m - 1, Decimal(str(v)))
    return t


def diezmilesimo(x: Decimal, redondear=False) -> Decimal:
    """CFF 17-A, último párrafo: hasta el diezmilésimo (truncado o redondeado)."""
    return x.quantize(Decimal("0.0001"), ROUND_HALF_UP if redondear else ROUND_DOWN)


def factor(inpc, reciente, antiguo, redondear=False):
    """Factor de actualización de un periodo (LISR 6, fr. II: INPC del mes más reciente del periodo entre el del mes más
    antiguo; 2a./J. 29/2000 y 2a./J. 30/2000): None si falta un INPC; 1 si resulta menor."""
    a, b = inpc.get(reciente), inpc.get(antiguo)
    if a is None or b is None:
        return None
    return max(Decimal(1), diezmilesimo(a / b, redondear))


def mes(d: dt.date) -> int:
    return d.year * 12 + d.month - 1


def a_pesos_d(x: Decimal) -> int:
    return a_pesos(x) if x > 0 else 0


# ------------------------------------------------------------------------------------------------------ depreciación

def depreciacion(activos, ejercicio, inpc, redondear=False):
    """activos: dict con pct_max, pct (o None), tope (0 = sin tope), auto, adq, uso, moi, acumulada, baja, motivo.

    LISR 31: por ciento sobre el monto original (con tope del 36), meses completos de uso en el primer ejercicio y en el
    que termina; parte no deducida al enajenar o dejar de ser útil (salvo bienes parcialmente deducibles: automóviles
    cuyo monto original excede el máximo del 36, fr. II); actualización desde el
    mes de adquisición hasta el último mes de la primera mitad del periodo de uso en el ejercicio."""
    ei, ef = ejercicio * 12, ejercicio * 12 + 11
    salida = []
    for a in activos:
        pct = Decimal(str(a["pct_max"])) if a.get("pct") is None else min(Decimal(str(a["pct"])), Decimal(str(a["pct_max"])))
        moi = Decimal(str(a["moi"]))
        tope = Decimal(str(a.get("tope") or 0))
        moid = min(moi, tope) if tope > 0 else moi
        uso = a.get("uso") or a["adq"]
        k0 = mes(uso) + (0 if uso.day == 1 else 1)
        kb = mes(a["baja"]) if a.get("baja") else 10 ** 6
        antes = max(0, min(ei, kb) - k0)
        acum = Decimal(str(a["acumulada"])) if a.get("acumulada") is not None else min(moid, r2(moid * pct * antes / 12))
        pend = max(Decimal(0), moid - acum)
        inicio = max(k0, ei)
        n = max(0, min(ef + 1, kb) - inicio)
        baja_en = ei <= kb <= ef
        por_meses = min(pend, r2(moid * pct * n / 12))
        if kb < ei:
            ded = Decimal(0)
        elif baja_en and a.get("motivo") == "Dejó de ser útil":
            ded = max(Decimal(0), pend - 1)
        elif baja_en and a.get("motivo") == "Enajenación" and not (a.get("auto") and tope > 0 and moi > tope):
            ded = pend
        else:
            ded = por_meses
        f = factor(inpc, inicio + n // 2 - 1, mes(a["adq"]), redondear) if ded > 0 else None
        salida.append({"moi_deducible": moid, "acumulada": acum, "pendiente_inicio": pend, "meses": n if kb >= ei else 0,
                       "deduccion": ded, "factor": f, "actualizada": r2(ded * f) if f is not None else Decimal(0)})
    return salida


# ------------------------------------------------------------------------------------------------------ ajuste anual

def ajuste_anual(creditos, deudas, ejercicio, primer_mes, inpc, redondear=False):
    """LISR 44: saldos promedio de los meses del ejercicio, factor de ajuste anual y ajuste acumulable o deducible."""
    meses = 13 - primer_mes
    sc = sum(Decimal(str(creditos[i] or 0)) for i in range(primer_mes - 1, 12))
    sd = sum(Decimal(str(deudas[i] or 0)) for i in range(primer_mes - 1, 12))
    pc, pd = r2(sc / meses), r2(sd / meses)
    a, b = inpc.get(ejercicio * 12 + 11), inpc.get(ejercicio * 12 + primer_mes - 2)
    f = None if a is None or b is None else diezmilesimo(a / b - 1, redondear)
    acum = r2((pd - pc) * f) if f is not None and pd > pc else Decimal(0)
    ded = r2((pc - pd) * f) if f is not None and pc > pd else Decimal(0)
    return {"promedio_creditos": pc, "promedio_deudas": pd, "factor": f, "acumulable": acum, "deducible": ded}


# ------------------------------------------------------------------------------------------------------ anual de personas morales

def _cadena(saldo, fecha_ult, movimientos, negativos, ejercicio, inpc, redondear):
    """Actualiza un saldo por cada movimiento y al cierre (LISR 77, segundo párrafo, y 78). None si falta un INPC."""
    ult = mes(fecha_ult) if fecha_ult else ejercicio * 12 - 1
    s = Decimal(str(saldo))
    for tipo, m, monto in movimientos:
        mm = ejercicio * 12 + m - 1
        f = factor(inpc, mm, ult, redondear)
        if f is None:
            return None
        s = r2(s * f) + (-1 if tipo in negativos else 1) * Decimal(str(monto))
        ult = mm
    f = factor(inpc, ejercicio * 12 + 11, ult, redondear)
    return None if f is None else r2(s * f)


def anual_pm(c, inpc):
    """Anual de persona moral del régimen general (LISR 9, 14, 57, 77, 78; LFT 120). c: dict de la captura."""
    d = lambda k: Decimal(str(c.get(k) or 0))  # noqa: E731
    ej, red = c["ejercicio"], c.get("redondear", False)
    ing = d("IngVentas") + d("IngIntereses") + d("IngGanancia") + d("IngOtros") + d("IngAjuste")
    ded = sum(d(k) for k in ("DedCosto", "DedGastos", "DedInversiones", "DedIncobrables", "DedIMSS", "DedIntereses",
                             "DedAjuste", "DedOtras"))
    dif, ptu = ing - ded, d("PTUPagada")
    utilidad = max(Decimal(0), dif - ptu) if dif >= 0 else Decimal(0)
    perdida = -dif + ptu if dif < 0 else Decimal(0)
    # pérdidas de ejercicios anteriores (LISR 57), de la más antigua a la más reciente
    aplicadas, restante, detalle = Decimal(0), utilidad, []
    for p in c.get("perdidas", []):
        origen = p["origen"]
        vigente = origen < ej and ej - origen <= 10
        if not vigente:
            detalle.append((Decimal(0), Decimal(0)))
            continue
        if p.get("remanente") is not None:
            base, ult = Decimal(str(p["remanente"])), mes(p["fecha"])
        else:
            f1 = factor(inpc, origen * 12 + 11, origen * 12 + 6, red)
            base, ult = (r2(Decimal(str(p["historica"])) * f1) if f1 else None), origen * 12 + 11
        f2 = factor(inpc, ej * 12 + 5, ult, red) if base is not None else None
        act = r2(base * f2) if f2 is not None else Decimal(0)
        ap = min(act, max(Decimal(0), restante))
        restante -= ap
        aplicadas += ap
        detalle.append((act, ap))
    resultado = max(Decimal(0), utilidad - aplicadas)
    isr = r2(resultado * Decimal("0.30"))
    saldo = isr - d("PagosProv") - d("Retenciones")
    nominales = ing - d("IngAjuste")
    util_coef = utilidad - perdida + d("Anticipos")
    coef = diezmilesimo(util_coef / nominales, red) if nominales > 0 and util_coef > 0 else None
    noded_xxx = r2(d("Exentos") * (Decimal("0.47") if c.get("NoDisminuyeron", "Sí") == "Sí" else Decimal("0.53")))
    base_ptu = max(Decimal(0), ing - ded - noded_xxx)
    ptu_rep = r2(base_ptu * Decimal(str(c["PctPTU"]))) if c.get("PctPTU") is not None else None
    ufin = resultado - isr - noded_xxx - d("NoDeducibles") - d("Cufin10")
    neg_cufin = ("Dividendo pagado de la CUFIN", "Utilidad distribuida por reducción de capital, de la CUFIN")
    cufin_act = _cadena(c.get("CufinSaldo", 0), c.get("CufinFecha"), c.get("cufin_mov", []), neg_cufin, ej, inpc, red)
    cuca = _cadena(c.get("CucaSaldo", 0), c.get("CucaFecha"), c.get("cuca_mov", []), ("Reducción de capital reembolsada",),
                   ej, inpc, red)
    return {"ingresos": ing, "deducciones": ded, "diferencia": dif, "utilidad": utilidad, "perdida": perdida,
            "aplicadas": aplicadas, "detalle_perdidas": detalle, "resultado": resultado, "isr": isr, "saldo": saldo,
            "a_pesos": a_pesos_d(saldo), "favor": -saldo if saldo < 0 else Decimal(0), "coeficiente": coef,
            "base_ptu": base_ptu, "ptu": ptu_rep, "ufin": ufin,
            "cufin": None if cufin_act is None else max(Decimal(0), cufin_act + ufin), "cuca": cuca}


# ------------------------------------------------------------------------------------------------------ anual de personas físicas

def tarifa(base: Decimal, renglones):
    """renglones: (límite inferior, cuota fija, por ciento) en orden. ISR = cuota + (base − LI) × %."""
    if base <= 0:
        return Decimal(0)
    li, cuota, pct = next((li, cu, p) for li, cu, p in reversed(renglones) if base >= li)
    return r2((base - li) * pct) + cuota


def anual_pf(c, renglones, uma_anual, topes_colegiatura):
    """Anual de persona física (LISR 152, 151, 109, 115, 134, 140, 185; Decreto, arts. 1.8 y 1.10).

    Los topes de funerales y de aportaciones de retiro (LISR 151, fr. II y V) van en UMA anuales: el tercero
    transitorio del decreto de desindexación del salario mínimo (DOF 27-01-2016) manda leer así el salario mínimo
    usado como medida."""
    d = lambda k: Decimal(str(c.get(k) or 0))  # noqa: E731
    emp = d("EmpIngresos") - d("EmpDeducciones")
    emp_menos = min(emp, d("EmpPTU") + d("EmpPerdidas")) if emp > 0 else Decimal(0)
    emp_grav = max(Decimal(0), emp - emp_menos)
    arr_ded = (r2(d("ArrIngresos") * Decimal("0.35")) + d("ArrPredial")) if c.get("ArrOpcion", "Sí") == "Sí" else d("ArrPredial") + d("ArrReales")
    arr = max(Decimal(0), d("ArrIngresos") - arr_ded)
    div_isr = r2(d("DivPercibidos") * Decimal("1.4286") * Decimal("0.30")) if c.get("DivAcredita", "Sí") == "Sí" else Decimal(0)
    perd_int = min(d("IntPerdida"), arr + d("IntReales") + d("DivPercibidos") + div_isr)
    suma = d("SueGravados") + emp_grav + arr + d("IntReales") + d("DivPercibidos") + div_isr - perd_int
    funerales = min(d("DpFunerales"), r2(uma_anual))
    donativos = min(min(d("DpDonGob"), r2(d("IngAnterior") * Decimal("0.04"))) + d("DpDonativos"), r2(d("IngAnterior") * Decimal("0.07")))
    sujetas = d("DpMedicos") + funerales + donativos + d("DpHipotecarios") + d("DpGMM") + d("DpTransporte") + d("DpImpLocal")
    total_ing = (d("SueGravados") + d("SueExentos") + d("EmpIngresos") + d("ArrIngresos") + d("IntReales") + d("DivPercibidos")
                 + div_isr + d("OtrosExentos"))
    tope = min(r2(5 * uma_anual), r2(total_ing * Decimal("0.15")))
    retiro = min(d("DpRetiro"), r2(suma * Decimal("0.1")), r2(5 * uma_anual))
    personales = min(sujetas, tope) + d("DpIncapacidad") + retiro
    base1 = max(Decimal(0), suma - personales)
    col = sum((min(Decimal(str(p)), Decimal(str(topes_colegiatura.get(n, 0)))) for n, p in c.get("alumnos", [])), Decimal(0))
    col = min(base1, col)
    a185 = min(max(Decimal(0), base1 - col), d("Dp185"), Decimal(152000))
    base = max(Decimal(0), base1 - col - a185)
    isr = tarifa(base, renglones)
    pagado = d("SueRetenido") + d("EmpPagos") + d("EmpRetenido") + d("ArrPagos") + d("ArrRetenido") + d("IntRetenido")
    acred = pagado + div_isr
    cargo = max(Decimal(0), isr - acred)
    favor = min(acred - isr, pagado) if isr < acred else Decimal(0)
    return {"suma": suma, "funerales": funerales, "retiro": retiro, "tope": tope, "personales": personales, "colegiaturas": col, "base": base, "isr": isr,
            "acreditable": acred, "cargo": cargo, "a_pesos": a_pesos_d(cargo), "favor": favor}


def resico_anual(ingresos, pagos, retenido, tabla):
    """LISR 113-F: tasa del renglón que contiene el total de ingresos, sobre el total, menos pagos y retenciones."""
    ing = Decimal(str(ingresos))
    fila = next(((h, t) for h, t in tabla if ing <= h), None)
    if fila is None:
        return None
    isr = r2(ing * fila[1])
    resto = isr - Decimal(str(pagos)) - Decimal(str(retenido))
    return {"tasa": fila[1], "isr": isr, "cargo": max(Decimal(0), resto), "favor": max(Decimal(0), -resto)}


# ------------------------------------------------------------------------------------------------------ honorarios

def honorarios(c):
    """Costo por hora productiva, horas por cliente, costo, precio sugerido = costo / (1 − margen) con mínimo."""
    D = lambda x: Decimal(str(x or 0))  # noqa: E731
    horas = sum(r2(D(h) * D(p)) for _, _, h, p in c["equipo"])
    costo = sum(D(x[1]) for x in c["equipo"]) + sum(D(g) for _, g in c["gastos"])
    hora = r2(costo / horas) if horas > 0 else Decimal(0)
    salida = []
    for cl in c["clientes"]:
        mins = D(c["min"]["Base"]) + D(cl["cfdi"]) / 100 * D(c["min"]["CFDI"]) + D(cl["trab"]) * D(c["min"]["Trab"])
        for f in ("ISR", "IVA", "Ret", "ContE", "IMSS", "Est"):
            if cl["tareas"].get(f):
                mins += D(c["min"][f])
        if cl["tareas"].get("Anual"):
            mins += D(c["min"]["Anual"]) / 12
        h = r2(mins * D(c["factores"].get(cl["regimen"], 1)) / 60 + D(cl.get("extra")))
        cst = r2(h * hora)
        precio = max(D(c.get("minimo")), r2(cst / (1 - D(c["margen"]))))
        salida.append({"horas": h, "costo": cst, "precio": precio, "dif": D(cl["honorario"]) - cst})
    return {"costo_hora": hora, "clientes": salida}
