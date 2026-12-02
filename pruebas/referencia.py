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
