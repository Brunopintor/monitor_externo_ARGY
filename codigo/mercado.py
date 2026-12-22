"""Dólares financieros y paralelos (ArgentinaDatos), DXY (Yahoo Finance) y monedas emergentes (Reserva Federal)."""
from __future__ import annotations

import io
from datetime import datetime, timezone

import pandas as pd

from comun import pedir

PARALELOS = "https://api.argentinadatos.com/v1/cotizaciones/dolares"
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart"
FRED = "https://fred.stlouisfed.org/graph/fredgraph.csv"


def paralelo(casa: str) -> pd.DataFrame:
    """Compra y venta diaria. Casas: bolsa (MEP), contadoconliqui (CCL), blue, tarjeta y cripto."""
    d = pd.DataFrame(pedir(f"{PARALELOS}/{casa}").json())
    return d.set_index(pd.to_datetime(d["fecha"]))[["compra", "venta"]].astype(float).sort_index()


def dxy(desde: str) -> pd.Series:
    """Índice del dólar contra seis monedas, cierre diario."""
    ini = int(datetime.fromisoformat(desde).replace(tzinfo=timezone.utc).timestamp())
    fin = int(datetime.now(timezone.utc).timestamp())
    r = pedir(f"{YAHOO}/DX-Y.NYB", {"period1": ini, "period2": fin, "interval": "1d"}).json()["chart"]["result"][0]
    zona = r["meta"].get("exchangeTimezoneName", "America/New_York")
    fechas = pd.to_datetime(r["timestamp"], unit="s", utc=True).tz_convert(zona).normalize().tz_localize(None)
    s = pd.Series(r["indicators"]["quote"][0]["close"], index=fechas, dtype=float).dropna()
    return s[~s.index.duplicated(keep="last")].sort_index()


def usd_emergentes(desde: str) -> pd.Series:
    """Índice del dólar contra monedas de economías emergentes; se publica una vez por semana."""
    t = pd.read_csv(io.StringIO(pedir(FRED, {"id": "DTWEXEMEGS", "cosd": desde}, navegador=False).text), na_values=".")
    return pd.Series(t.iloc[:, 1].astype(float).values, index=pd.to_datetime(t.iloc[:, 0])).dropna()
