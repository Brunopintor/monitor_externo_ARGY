"""
Reservas estimadas al día: último dato oficial más las compras de divisas informadas después por el BCRA,
con el resto de los componentes constantes. Cuando llega el dato oficial, reemplaza a la estimación.
"""
from __future__ import annotations

import warnings
from pathlib import Path

import pandas as pd

SERIES = ["reservas_brutas", "netas_fmi", "netas_ex_bopreal", "netas_ex_bopreal_tesoro"]


def _monto(x) -> float:
    s = str(x).strip().replace(" ", "")
    if "," in s:                       # formato argentino: 1.234,5
        s = s.replace(".", "").replace(",", ".")
    return float(s)


def leer_compras(path: Path) -> pd.Series:
    """Compras de divisas por fecha (MM USD). Vacía si no hay archivo o no hay filas válidas."""
    vacia = pd.Series(dtype=float, index=pd.DatetimeIndex([], name="fecha"), name="compra_mm_usd")
    if not Path(path).exists():
        return vacia
    df = pd.read_csv(path, dtype=str).fillna("")
    filas = {}
    for i, r in df.iterrows():
        f_txt, m_txt = r.get("fecha", "").strip(), r.get("compra_mm_usd", "").strip()
        if not f_txt and not m_txt:
            continue
        try:
            iso = len(f_txt) == 10 and f_txt[4] == "-"
            fecha = pd.Timestamp(pd.to_datetime(f_txt, dayfirst=not iso)).normalize()
            filas[fecha] = _monto(m_txt)
        except Exception:  # noqa: BLE001 — una fila mal cargada no frena la corrida
            warnings.warn(f"compras_diarias.csv, fila {i + 2}: no entiendo '{f_txt}' / '{m_txt}', la ignoro")
    if not filas:
        return vacia
    s = pd.Series(filas, name="compra_mm_usd").sort_index()
    s.index.name = "fecha"
    return s


def estimar(base: pd.DataFrame, compras: pd.Series, hasta: pd.Timestamp | None = None) -> dict:
    """{serie: {"puntos": [[fecha, valor], ...]}}; el primer punto es el último dato oficial."""
    out = {}
    if compras.empty:
        return out
    if hasta is not None:
        compras = compras[compras.index <= hasta]
    for col in SERIES:
        s = base[col].dropna() if col in base else pd.Series(dtype=float)
        if s.empty:
            continue
        f0, v0 = s.index[-1], float(s.iloc[-1])
        c = compras[compras.index > f0]
        if c.empty:
            continue
        acum = c.cumsum()
        out[col] = {
            "puntos": [[f0.strftime("%Y-%m-%d"), round(v0, 1)]]
                      + [[f.strftime("%Y-%m-%d"), round(v0 + a, 1)] for f, a in acum.items()],
        }
    return out
