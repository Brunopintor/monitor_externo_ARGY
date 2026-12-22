"""
Banda cambiaria proyectada hasta fin de 2027.

Regla del BCRA desde enero de 2026: cada mes el techo sube y el piso baja al ritmo de la inflación de dos meses
antes (T-2), repartida en partes iguales entre los días corridos del mes.

Qué inflación usa cada mes, en este orden:
  1. IPC del INDEC (API del BCRA, variable 27), si ya se publicó.
  2. Mediana mensual del REM del BCRA (unos seis meses hacia adelante).
  3. Más allá del REM mensual: la tasa mensual pareja que hace cumplir la mediana del REM para ese año.
Las bandas que el BCRA ya publicó a futuro se respetan; la proyección empieza el día siguiente.

    python bandas.py      # baja IPC, REM y bandas, y rehace la proyección
Deja data/bandas_proyectadas.json, que lee el tablero.
"""
from __future__ import annotations

import io
import json
import re
import warnings
from pathlib import Path

import pandas as pd
import requests

from bcra_api import BCRA, hoy_ar

JSON = Path(__file__).parent / "data" / "bandas_proyectadas.json"
WEB = "https://www.bcra.gob.ar"
PAGINA_REM = f"{WEB}/relevamiento-expectativas-mercado-rem/"
HASTA_ANIO = 2027
IPC, PISO, TECHO = 27, 1187, 1188


def leer_rem(contenido: bytes) -> dict:
    """Medianas del primer cuadro del REM: IPC nivel general, mensual y por año calendario."""
    import openpyxl

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        filas = list(openpyxl.load_workbook(io.BytesIO(contenido), data_only=True).worksheets[0].iter_rows(values_only=True))
    filas = [[x for x in f if x is not None] for f in filas]
    ini = next(i for i, f in enumerate(filas) if f and "IPC nivel general" in str(f[0]))
    if "Mediana" not in str(filas[ini + 1][2]):
        raise ValueError("REM: la tercera columna ya no es la mediana")
    mensual, anual = {}, {}
    for f in filas[ini + 2:]:
        if len(f) < 3 or not isinstance(f[2], (int, float)):
            break
        if hasattr(f[0], "year"):
            mensual[f"{f[0]:%Y-%m}"] = float(f[2])
        elif re.fullmatch(r"20\d\d", str(f[0]).strip()):
            anual[str(f[0]).strip()] = float(f[2])
    if len(mensual) < 3 or not anual or not all(-5 < x < 40 for x in mensual.values()):
        raise ValueError(f"REM: lectura dudosa ({len(mensual)} meses, {len(anual)} años)")
    return {"mensual": mensual, "anual": anual}


def bajar_rem() -> dict:
    cab = {"User-Agent": "Mozilla/5.0"}
    r = requests.get(PAGINA_REM, headers=cab, timeout=60)
    r.raise_for_status()
    links = re.findall(r'href="([^"]*relevamiento-expectativas-mercado-tablas-(20\d\d-\d\d)\.xlsx)"', r.text)
    if not links:
        raise RuntimeError("no encontré las tablas del REM en la página del BCRA")
    u, mes = max(links, key=lambda x: x[1])
    x = requests.get(u if u.startswith("http") else WEB + u, headers=cab, timeout=60)
    x.raise_for_status()
    return leer_rem(x.content) | {"mes": mes}


def inflacion(ipc: pd.Series, rem: dict, desde: str, hasta: str) -> dict[str, tuple[float, str]]:
    """{mes: (% mensual, fuente)} con fuente 'ipc', 'rem' o 'rem_anual'."""
    dato = {f"{f:%Y-%m}": float(v) for f, v in ipc.dropna().items()}
    conocido = lambda m: (dato[m], "ipc") if m in dato else (rem["mensual"][m], "rem") if m in rem["mensual"] else None
    out = {}
    for p in pd.period_range(desde, hasta, freq="M"):
        m, v = str(p), conocido(str(p))
        if v is None:
            if str(p.year) not in rem["anual"]:
                raise ValueError(f"el REM no trae la inflación de {p.year}")
            acumulado, faltan = 1.0, 0
            for q in pd.period_range(f"{p.year}-01", f"{p.year}-12", freq="M"):
                if conocido(str(q)):
                    acumulado *= 1 + conocido(str(q))[0] / 100
                else:
                    faltan += 1
            v = ((((1 + rem["anual"][str(p.year)] / 100) / acumulado) ** (1 / faltan) - 1) * 100, "rem_anual")
        out[m] = v
    return out


def proyectar(piso: float, techo: float, desde: pd.Timestamp, hasta: pd.Timestamp, infl: dict) -> pd.DataFrame:
    """Banda diaria (días corridos) desde el día siguiente a `desde`, partiendo de los valores de ese día."""
    filas = []
    for f in pd.date_range(desde + pd.Timedelta(days=1), hasta):
        pi = infl[str(f.to_period("M") - 2)][0] / 100
        techo *= (1 + pi) ** (1 / f.days_in_month)
        piso *= (1 - pi) ** (1 / f.days_in_month)
        filas.append((f, piso, techo))
    return pd.DataFrame(filas, columns=["fecha", "piso", "techo"]).set_index("fecha")


def actualizar() -> dict:
    b, hoy = BCRA(), pd.Timestamp(hoy_ar())
    pub = b.series({"piso": PISO, "techo": TECHO}, desde="2025-12-01").dropna()
    ipc = b.serie(IPC, desde="2025-01-01")
    try:
        rem = bajar_rem()
    except Exception as e:  # noqa: BLE001 — si el REM no se puede leer, sigue el último bajado
        if not JSON.exists():
            raise
        rem = json.loads(JSON.read_text(encoding="utf-8"))["rem"]
        print(f"AVISO: no pude actualizar el REM, sigo con el de {rem['mes']}: {e}")
    ult, fin = pub.index[-1], pd.Timestamp(max(HASTA_ANIO, hoy.year), 12, 31)

    # Control: con el IPC conocido, la regla tiene que reproducir las bandas que publicó el BCRA
    ini = pub.index[pub.index >= "2025-12-31"][0]
    infl = inflacion(ipc, rem, "2025-11", str(fin.to_period("M") - 2))
    control = proyectar(*pub.loc[ini], ini, ult, infl).loc[ult]
    desvio = max(abs(control[c] / pub.loc[ult, c] - 1) for c in ("piso", "techo"))
    if desvio > 0.005:
        raise ValueError(f"la regla ya no reproduce las bandas publicadas (desvío {desvio:.2%}): ¿cambió el régimen?")

    fut = pub[pub.index > hoy]
    pro = proyectar(*pub.loc[ult], ult, fin, infl)
    pro = pro[pro.index.day_of_week < 5]
    serie = lambda d: [[f"{f:%Y-%m-%d}", round(float(x.piso), 2), round(float(x.techo), 2)] for f, x in d.iterrows()]
    meses = [{"mes": str(p), "inflacion": round(infl[str(p - 2)][0], 2), "fuente": infl[str(p - 2)][1],
              "piso": round(float(g["piso"].iloc[-1]), 2), "techo": round(float(g["techo"].iloc[-1]), 2)}
             for p, g in pro.groupby(pro.index.to_period("M"))]
    d = {"rem": rem, "ultimo_ipc": f"{ipc.dropna().index[-1]:%Y-%m}", "publicada_hasta": f"{ult:%Y-%m-%d}",
         "publicada": serie(fut), "proyectada": serie(pro), "meses": meses}
    JSON.write_text(json.dumps(d, ensure_ascii=False, separators=(",", ":")), encoding="utf-8", newline="\n")
    print(f"Bandas: publicadas hasta {ult:%d/%m/%Y}, proyectadas hasta {fin:%d/%m/%Y} (IPC a {d['ultimo_ipc']}, REM de {rem['mes']}; "
          f"desvío de control {desvio:.3%})")
    return d


def para_tablero(hoy: pd.Timestamp) -> dict | None:
    if not JSON.exists():
        return None
    d = json.loads(JSON.read_text(encoding="utf-8"))
    corte = f"{hoy:%Y-%m-%d}"
    return {k: [x for x in d[k] if x[0] > corte] for k in ("publicada", "proyectada")} | {
        "meses": d["meses"], "ultimo_ipc": d["ultimo_ipc"], "rem": d["rem"]["mes"]}


if __name__ == "__main__":
    for m in actualizar()["meses"]:
        print(f"  {m['mes']}  {m['inflacion']:5.2f} %  {m['fuente']:9s}  {m['piso']:8.2f}  {m['techo']:8.2f}")
