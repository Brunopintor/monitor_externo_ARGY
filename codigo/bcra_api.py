"""Series del BCRA: estadísticas monetarias, cotizaciones y minorista de referencia."""
from __future__ import annotations

import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

import pandas as pd
import requests

from comun import pedir

MONETARIAS = "https://api.bcra.gob.ar/estadisticas/v4.0/monetarias"
CAMBIARIAS = "https://api.bcra.gob.ar/estadisticascambiarias/v1.0/Cotizaciones"
MINORISTA = "https://www.bcra.gob.ar/api/endpoints/cierre-de-cotizaciones.php"
REINTENTOS = 3


def hoy_ar() -> date:
    """Fecha de hoy en la Argentina (el servidor que actualiza el tablero está en UTC)."""
    return datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).date()


def _paginas(url: str, params: dict, limite: int):
    """Resultados de cada página de una consulta."""
    offset = 0
    while True:
        for i in range(REINTENTOS):
            try:
                r = requests.get(url, params=params | {"limit": limite, "offset": offset}, timeout=30)
                if r.status_code == 404:          # sin datos para ese rango
                    return
                r.raise_for_status()
                d = r.json()
                break
            except requests.RequestException:
                if i == REINTENTOS - 1:
                    raise
                time.sleep(2 * (i + 1))
        res = d.get("results") or []
        yield res
        offset += limite
        if not res or offset >= d["metadata"]["resultset"]["count"]:
            return


def serie(id_variable: int, desde: str = "2003-01-01") -> pd.Series:
    hasta = (hoy_ar() + timedelta(days=60)).isoformat()      # las bandas se publican por adelantado
    filas = {pd.Timestamp(x["fecha"]): x["valor"]
             for res in _paginas(f"{MONETARIAS}/{id_variable}", {"desde": desde, "hasta": hasta}, 3000)
             for v in res[:1] for x in v["detalle"]}
    return pd.Series(filas, index=None if filas else pd.DatetimeIndex([]), dtype="float64").sort_index()


def series(ids: dict[str, int], desde: str = "2003-01-01") -> pd.DataFrame:
    """Varias variables juntas, una por columna."""
    with ThreadPoolExecutor(4) as ex:
        return pd.concat(dict(zip(ids, ex.map(lambda i: serie(i, desde), ids.values()))), axis=1)


def cotizacion(moneda: str, desde: str = "2003-01-01") -> pd.DataFrame:
    """tipoPase (dólares por unidad) y tipoCotizacion (pesos por unidad) de una moneda."""
    params = {"fechadesde": desde, "fechahasta": hoy_ar().isoformat()}
    filas = [(pd.Timestamp(dia["fecha"]), x["tipoPase"], x["tipoCotizacion"])
             for res in _paginas(f"{CAMBIARIAS}/{moneda}", params, 1000) for dia in res for x in dia["detalle"]]
    d = pd.DataFrame(filas, columns=["fecha", "tipoPase", "tipoCotizacion"])
    d["fecha"] = pd.to_datetime(d["fecha"])
    return d.drop_duplicates("fecha").set_index("fecha").astype(float).sort_index()


def minorista_referencia() -> pd.DataFrame:
    """Dólar minorista de referencia (Com. B 9791), comprador y vendedor."""
    d = pd.DataFrame(pedir(MINORISTA, {"category": 2, "lang": "es"}).json()["data"]["filas"])
    return d.set_index(pd.to_datetime(d["fecha_iso"]))[["comprador", "vendedor"]].astype(float).sort_index()
