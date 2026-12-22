"""
Cronograma de los bonos internacionales de las provincias: qué paga cada uno y en qué fecha.

Las condiciones de cada bono se cargan a mano en BONOS (no hay una fuente oficial que las publique juntas y
bajable). Se tomaron de prospectos, avisos de pago de las provincias, Politikon Chaco y Docta.
El informe oficial que baja deuda_provincial.py da totales por año: sirve para controlar esta tabla.

    python bonos_provinciales.py      # compara contra el informe oficial y muestra lo próximo a pagar

Cada bono: provincia, código, valor nominal vigente (millones, en su moneda y ya neto de recompras), cupón anual,
pagos por año y cuotas de capital {fecha: % del valor nominal}. El interés se calcula 30/360 sobre el capital
pendiente. Las fechas son las del contrato: si caen en día no hábil, se paga el siguiente.
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

EUR_USD = 1.12          # el tipo de cambio que usa el informe oficial para los bonos en euros
TOLERANCIA = 0.03       # diferencia admitida contra el total anual oficial
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def _serie(primera: str, meses: int, porcentajes: list[float]) -> dict[str, float]:
    """Cuotas consecutivas cada `meses` meses."""
    p = pd.Timestamp(primera)
    return {f"{p + pd.DateOffset(months=meses * i):%Y-%m-%d}": x for i, x in enumerate(porcentajes)}


# Buenos Aires, canje 2021 (prospecto del 13/10/2021): 1 de marzo y 1 de septiembre
_PBA_A = _serie("2027-03-01", 6, [x for x in (3.28, 3.47, 3.79, 3.08, 3.59, 3.77, 3.94, 4.20, 4.40, 4.67, 4.83) for _ in range(2)])
_PBA_BC = _serie("2028-09-01", 6, [0.75] * 3 + [6.15] * 2 + [6.35] * 6 + [5.90] * 6 + [5.98, 5.97])
_33 = [33.0, 33.0, 34.0]
_3333 = [33.33, 33.33, 33.34]

# provincia, código, vence, valor nominal, moneda, cupón, pagos por año, cuotas de capital que faltan
BONOS = [
    ("Buenos Aires", "BA37D", "2037-09-01", 6202.149888, "USD", 6.625, 2, _PBA_A),
    ("Buenos Aires", "Euro A 2037", "2037-09-01", 236.8144, "EUR", 5.125, 2, _PBA_A),
    ("Buenos Aires", "BB37D", "2037-09-01", 777.634375, "USD", 5.875, 2, _PBA_BC),
    ("Buenos Aires", "Euro B 2037", "2037-09-01", 116.325737, "EUR", 5.125, 2, _PBA_BC),
    ("Buenos Aires", "BC37D", "2037-09-01", 153.166165, "USD", 5.25, 2, _PBA_BC),
    ("Buenos Aires", "Euro C 2037", "2037-09-01", 138.837134, "EUR", 4.5, 2, _PBA_BC),
    ("CABA", "Serie 12", "2027-06-01", 298.2, "USD", 7.5, 2, {"2027-06-01": 100}),        # saldo del informe oficial
    ("CABA", "BDC33", "2033-11-26", 600, "USD", 7.8, 2, _serie("2031-11-26", 12, _3333)),
    ("CABA", "BDC36", "2036-05-13", 500, "USD", 7.05, 2, _serie("2034-05-13", 12, _3333)),
    ("Chaco", "CH24D", "2028-02-18", 262.682262, "USD", 8.25, 2, _serie("2027-02-18", 6, [100 / 9] * 3)),
    ("Chubut", "PUL26", "2029-04-26", 476.029, "USD", 7.75, 4,                                # neto de la recompra de abr-26
     _serie("2027-01-26", 3, [3.85] * 4 + [3.5] + [2.85] * 3 + [0.3475, 0.1875])),
    ("Chubut", "PUA36", "2036-04-29", 650, "USD", 9.45, 4, _serie("2029-07-29", 3, [3.5714] * 27 + [3.5722])),
    ("Córdoba", "CO24D", "2027-06-01", 111.056713, "USD", 6.99, 2, {"2027-06-01": 25}),   # neto de la recompra de feb-26
    ("Córdoba", "CO27D", "2029-02-01", 456.22625, "USD", 6.875, 2, _serie("2027-08-01", 6, [25] * 4)),
    ("Córdoba", "CO32", "2032-07-02", 725, "USD", 9.75, 2, _serie("2030-07-02", 12, _33)),
    ("Córdoba", "CO35D", "2035-02-03", 800, "USD", 8.6, 2, _serie("2033-02-03", 12, _33)),
    ("Entre Ríos", "ERF25", "2028-08-08", 117.720459, "USD", 8.25, 2, _serie("2027-02-08", 6, [9] * 4)),  # neto de recompra
    ("Entre Ríos", "ERM33", "2033-03-04", 300, "USD", 9.55, 2, _serie("2031-03-04", 12, _3333)),
    ("Jujuy", "JUS22", "2027-03-20", 213.602236, "USD", 8.375, 2, {"2027-03-20": 100 / 9}),
    ("Mendoza", "PMM29", "2029-03-19", 590, "USD", 5.75, 2, _serie("2027-03-19", 6, [100 / 13] * 5)),
    ("Neuquén", "NDT25", "2030-04-27", 377.164454, "USD", 6.875, 2, _serie("2027-04-27", 6, [100 / 13] * 7)),
    ("Neuquén", "NDT11", "2030-05-12", 348.692, "USD", 8.625, 4, _serie("2027-02-12", 3, [2.791452] * 14)),
    ("Neuquén", "TIPDEN 2034", "2034-08-25", 500, "USD", 7.35, 2, _serie("2032-08-25", 12, _33)),
    ("Río Negro", "RND25", "2028-03-10", 320.213087, "USD", 6.875, 2, _serie("2027-03-10", 6, [100 / 9] * 3)),
    ("Salta", "SA24D", "2027-12-01", 357.150977, "USD", 8.5, 2, _serie("2027-06-01", 6, [12.5] * 2)),
    ("San Juan", "SJO35", "2035-10-01", 600, "USD", 9.55, 2, _serie("2033-10-01", 12, _33)),
    ("Santa Fe", "SF27D", "2027-11-01", 250, "USD", 6.9, 2, {"2027-11-01": 33.34}),
    ("Santa Fe", "SFD34", "2034-12-11", 800, "USD", 8.1, 2, _serie("2031-12-11", 12, [25] * 4)),
    ("Tierra del Fuego", "TFU27", "2030-01-21", 200, "USD", 8.95, 4, _serie("2027-01-21", 3, [2.45] * 5 + [2.695] * 8)),
]

# Primeros cupones que no cubren un semestre exacto: fracción del cupón normal
PRIMER_CUPON = {("TIPDEN 2034", "2027-02-25"): 205 / 180}      # corre desde la emisión, 30/07/2026

# Diferencias ya entendidas contra el informe oficial, para que el control no las repita como aviso
CONOCIDAS = {
    "Chubut": "el informe no descuenta la recompra de PUL26 (aviso de pago del 20/10/2026)",
    "Entre Ríos": "el informe no descuenta la recompra de ERF25 (aviso de pago del 31/07/2026) y calcula el interés con la TIR",
    "San Juan": "el informe calcula el interés con la TIR en vez del cupón",
    "Mendoza": "el informe toma 530 MM; la provincia paga sobre 590 (aviso de pago del 10/09/2026)",
    "Chaco": "el informe toma 250 MM; el pago de ago-26 fue sobre 262,7",
}


def pagos() -> pd.DataFrame:
    """Todos los pagos que faltan, en millones de USD: fecha, provincia, bono, capital, interes."""
    filas = []
    for prov, bono, vence, vn, moneda, cupon, por_anio, cuotas in BONOS:
        cambio = EUR_USD if moneda == "EUR" else 1.0
        meses, fin = 12 // por_anio, pd.Timestamp(vence)
        n = 0
        while fin - pd.DateOffset(months=meses * n) > pd.Timestamp("2026-12-22"):       # desde que se cargó la tabla
            n += 1
        pendiente = sum(cuotas.values())
        fechas = [f"{fin - pd.DateOffset(months=meses * i):%Y-%m-%d}" for i in range(n - 1, -1, -1)]
        if not set(cuotas) <= set(fechas):
            raise ValueError(f"{bono}: hay cuotas fuera de las fechas de pago: {sorted(set(cuotas) - set(fechas))}")
        for f in fechas:
            filas.append((pd.Timestamp(f), prov, bono, vn * cambio * cuotas.get(f, 0) / 100,
                          vn * cambio * pendiente / 100 * cupon / 100 / por_anio * PRIMER_CUPON.get((bono, f), 1)))
            pendiente -= cuotas.get(f, 0)
    d = pd.DataFrame(filas, columns=["fecha", "provincia", "bono", "capital", "interes"])
    d["total"] = d["capital"] + d["interes"]
    return d.sort_values(["fecha", "total"], ascending=[True, False], ignore_index=True)


def proximos_pagos(hoy: pd.Timestamp, minimo: float = 100, cuantos: int = 2) -> list[dict]:
    """Los próximos pagos grandes, para el Resumen: suma por provincia y día, desde `minimo` MM USD."""
    v = pagos()
    v = v[v["fecha"] >= hoy].groupby(["fecha", "provincia"], as_index=False)["total"].sum()
    return [{"fecha": f"{x.fecha:%Y-%m-%d}", "dia": True, "ambito": "provincial", "nombre": x.provincia, "total": round(float(x.total), 1)}
            for x in v[v["total"] >= minimo].head(cuantos).itertuples()]


def calendario(hoy: pd.Timestamp, meses: int = 12) -> list[list]:
    """Para la tabla de Deuda: [fecha, provincia, bonos, capital, interés, total], un renglón por provincia y día."""
    v = pagos()
    v = v[(v["fecha"] >= hoy) & (v["fecha"] <= hoy + pd.DateOffset(months=meses))]
    vence = {b[1]: b[2][:4] for b in BONOS}
    out = []
    for (f, prov), g in v.groupby(["fecha", "provincia"]):
        nombre = f"Bonos {vence[g['bono'].iloc[0]]}" if len(g) > 2 else " y ".join(f"{b} ({vence[b]})" if vence[b] not in b else b for b in g["bono"])
        out.append([f"{f:%Y-%m-%d}", prov, nombre, *(round(float(g[c].sum()), 1) for c in ("capital", "interes", "total"))])
    return out


def controlar(oficial: dict) -> list[str]:
    """Avisos: provincias cuyo total anual no coincide con el informe oficial, y emisiones sin cronograma."""
    v = pagos()
    anual = v.groupby(["provincia", v["fecha"].dt.year])["total"].sum()
    avisos = []
    for prov, p in oficial["perfil"]["provincias"].items():
        if p["default"] or prov in CONOCIDAS:
            continue
        for a, x in zip(oficial["perfil"]["anios"], p["anios"]):
            y = float(anual.get((prov, a), 0))
            if a >= v["fecha"].min().year and abs(x - y) > max(1.5, TOLERANCIA * x):
                avisos.append(f"{prov} {a}: el informe dice {x:,.1f} y el cronograma suma {y:,.1f}")
    for e in oficial["emisiones"]:
        mes, anio = e["vencimiento"].split("-")
        if not any(b[0] == e["provincia"] and abs(b[3] - e["monto"]) < 1 and b[2][:7] == f"20{anio}-{MESES.index(mes) + 1:02d}"
                   for b in BONOS):
            avisos.append(f"falta cargar el cronograma de {e['bono']} ({e['provincia']}, {e['monto']:,.0f} MM, vence {e['vencimiento']})")
    return avisos


if __name__ == "__main__":
    of = json.loads((Path(__file__).parent / "data" / "deuda_provincial.json").read_text(encoding="utf-8"))
    v = pagos()
    anual = v.groupby(["provincia", v["fecha"].dt.year])["total"].sum()
    for prov, p in of["perfil"]["provincias"].items():
        print(f"{prov:17s}", " ".join(f"{x:6.1f}/{anual.get((prov, a), 0):6.1f}" for a, x in zip(of["perfil"]["anios"], p["anios"])))
    print("\n".join(controlar(of)) or "Sin diferencias nuevas contra el informe oficial")
    print(v.head(25).to_string(index=False, float_format="%.1f"))
