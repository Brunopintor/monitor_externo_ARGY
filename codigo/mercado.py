"""Dólares financieros y paralelos (ArgentinaDatos y DolarAPI), DXY (Yahoo Finance) monedas emergentes (Reserva Federal)
y tipo de cambio real (planilla del BCRA)."""
from __future__ import annotations

import io
from datetime import datetime, timezone

import pandas as pd

from comun import enlaces, pedir

PARALELOS = "https://api.argentinadatos.com/v1/cotizaciones/dolares"
EN_VIVO = "https://dolarapi.com/v1/dolares"
CIERRE = 17      # hora argentina desde la que la cotización en vivo vale como cierre del día
YAHOO = "https://query1.finance.yahoo.com/v8/finance/chart"
FRED = "https://fred.stlouisfed.org/graph/fredgraph.csv"
TCR = "https://www.bcra.gob.ar/PublicacionesEstadisticas/Indices_tipo_cambio_multilateral.asp"


def _sin_puntas_falsas(d: pd.DataFrame, casa: str) -> pd.DataFrame:
    """Saca los días sin operaciones reales: compra y venta a más de 18 % y la venta a más de 10 % del último dato válido.
    Se piden las dos cosas porque en ruedas muy volátiles (octubre de 2023) la distancia sola también se agranda."""
    malos, ultimo = [], None
    for fecha, compra, venta in d.itertuples():
        if ultimo and venta / compra - 1 > 0.18 and abs(venta / ultimo - 1) > 0.10:
            malos.append(fecha)
        else:
            ultimo = venta
    if malos:
        print(f"AVISO: dólar {casa} sin cotización creíble, se descartó:", ", ".join(f"{f:%d/%m/%Y}" for f in malos))
    return d.drop(index=malos)


def _cierre_en_vivo(casa: str) -> pd.DataFrame:
    """Último cierre según la cotización en vivo; vacío si todavía no cerró la rueda."""
    r = pedir(f"{EN_VIVO}/{casa}").json()
    hora = pd.Timestamp(r["fechaActualizacion"]).tz_convert("America/Argentina/Buenos_Aires")
    d = pd.DataFrame({"compra": [float(r["compra"])], "venta": [float(r["venta"])]}, index=[hora.normalize().tz_localize(None)])
    return d if hora.hour >= CIERRE else d.iloc[:0]


def paralelo(casa: str) -> pd.DataFrame:
    """Compra y venta diaria. Casas: bolsa (MEP), contadoconliqui (CCL), blue, tarjeta y cripto."""
    d = pd.DataFrame(pedir(f"{PARALELOS}/{casa}").json())
    d = d.set_index(pd.to_datetime(d["fecha"]))[["compra", "venta"]].astype(float).sort_index()
    try:      # el histórico carga cada día recién a la madrugada siguiente: hasta entonces se usa el cierre en vivo
        vivo = _cierre_en_vivo(casa)
        d = pd.concat([d, vivo[vivo.index > d.index[-1]]])
    except Exception as e:  # noqa: BLE001
        print(f"AVISO: no se pudo bajar el dólar {casa} en vivo: {e}")
    return _sin_puntas_falsas(d, casa) if casa in ("bolsa", "contadoconliqui") else d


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


def tipo_cambio_real(desde: str) -> pd.DataFrame:
    """Índices de tipo de cambio real multilateral y bilateral con Estados Unidos (17/12/2015 = 100)."""
    planilla = enlaces(TCR, r"(?i)itcrm[^/]*\.xlsx?$")[0]      # el nombre del archivo ya cambió una vez: se busca en la página
    d = pd.read_excel(io.BytesIO(pedir(planilla).content), header=1)
    d.columns = [" ".join(str(c).split()) for c in d.columns]
    d.index = pd.to_datetime(d["Período"], errors="coerce")      # las notas del pie quedan sin fecha
    return d.loc[d.index.notna(), ["ITCRM", "ITCRB Estados Unidos"]].astype(float).loc[desde:]
