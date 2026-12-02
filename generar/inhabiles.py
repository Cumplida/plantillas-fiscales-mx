"""Días de lunes a viernes que no se cuentan en los plazos fiscales, con su motivo y su fuente.

Reproduce la regla de `dias-habiles-fiscales` (https://github.com/Cumplida/dias-habiles-fiscales): los días del artículo 12,
primer párrafo, del CFF se calculan por el calendario y los del SAT (regla 2.1.6 de la RMF de cada año) vienen de
`datos/inhabiles-sat.json`, copiado de esa biblioteca con su fuente en el DOF.

Licencia MIT (ver LICENSE-MIT).
"""

from __future__ import annotations

import datetime as dt

from comun import cargar_json

FUND_ART12 = "CFF, artículo 12, primer párrafo"
ANIO_INICIAL = 2022
ANIO_FINAL = 2028  # los feriados del artículo 12 se calculan; los del SAT sólo existen donde hay datos

_TRANSMISIONES_1_DIC = {1982, 1988, 1994, 2000, 2006, 2012, 2018}


def _enesimo_lunes(anio, mes, n):
    primero = dt.date(anio, mes, 1)
    return primero + dt.timedelta(days=(7 - primero.weekday()) % 7 + 7 * (n - 1))


def feriados(anio):
    f = [
        (dt.date(anio, 1, 1), "1o. de enero"),
        (_enesimo_lunes(anio, 2, 1), "Primer lunes de febrero, en conmemoración del 5 de febrero"),
        (_enesimo_lunes(anio, 3, 3), "Tercer lunes de marzo, en conmemoración del 21 de marzo"),
        (dt.date(anio, 5, 1), "1o. de mayo"),
        (dt.date(anio, 5, 5), "5 de mayo"),
        (dt.date(anio, 9, 16), "16 de septiembre"),
        (_enesimo_lunes(anio, 11, 3), "Tercer lunes de noviembre, en conmemoración del 20 de noviembre"),
    ]
    if anio in _TRANSMISIONES_1_DIC:
        f.append((dt.date(anio, 12, 1), "1o. de diciembre, por la transmisión del Poder Ejecutivo"))
    f.append((dt.date(anio, 12, 25), "25 de diciembre"))
    return f


def tabla():
    """Lista ordenada de días entre semana inhábiles: dict(fecha, motivo, tipo, fundamento, url).

    tipo: «Feriado» (CFF 12), «Inhábil SAT» o «Vacaciones SAT». Un día con varios motivos aparece una vez, con todos.
    """
    datos = cargar_json("inhabiles-sat.json")
    dias = {}

    def agregar(d, motivo, tipo, fundamento, url=""):
        if d.weekday() >= 5:
            return
        e = dias.setdefault(d, {"fecha": d, "motivos": [], "tipos": [], "fundamentos": [], "url": ""})
        e["motivos"].append(motivo)
        e["tipos"].append(tipo)
        e["fundamentos"].append(fundamento)
        if url and not e["url"]:
            e["url"] = url

    for anio in range(ANIO_INICIAL, ANIO_FINAL + 1):
        for d, m in feriados(anio):
            agregar(d, m, "Feriado", FUND_ART12)
    for r in datos["registros"]:
        d = dt.date.fromisoformat(r["desde"])
        fin = dt.date.fromisoformat(r["hasta"])
        tipo = "Vacaciones SAT" if r["tipo"] == "vacaciones" else "Inhábil SAT"
        while d <= fin:
            agregar(d, r["descripcion"], tipo, f"{r['fundamento']} (DOF del {r['dof']})", r["url"])
            d += dt.timedelta(days=1)
    salida = []
    for d in sorted(dias):
        e = dias[d]
        # Sólo vacaciones: en plazos de declaraciones y pagos ese día sí es hábil (CFF 12, segundo párrafo).
        solo_vacaciones = all(t == "Vacaciones SAT" for t in e["tipos"])
        salida.append({
            "fecha": d,
            "motivo": "; ".join(dict.fromkeys(e["motivos"])),
            "tipo": " y ".join(dict.fromkeys(e["tipos"])),
            "fundamento": "; ".join(dict.fromkeys(e["fundamentos"])),
            "url": e["url"],
            "cuenta_en_declaraciones": not solo_vacaciones,
        })
    return salida, datos
