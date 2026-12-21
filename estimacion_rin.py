"""
RIN estimada al día: achica el atraso de 2 o 3 días hábiles de las reservas que publica el BCRA.

    estimada(d) = último dato oficial + compras de divisas informadas después de ese dato, hasta d

Las compras salen de compras_diarias.csv (repo privado), que Bruno carga a mano a partir del tuit
diario del BCRA. Todo lo demás (valuación, pagos, encajes, pasivos) se supone constante hasta que
llega el dato oficial. Cuando el BCRA publica el dato de un día, la estimación de ese día desaparece
sola, porque sólo se estima después del último dato oficial.

Formato de compras_diarias.csv (se edita en la web de GitHub):
    fecha,compra_mm_usd,nota
    2026-12-17,120,
    18/12/2026,"85,5",tuit del BCRA
Fecha AAAA-MM-DD o DD/MM/AAAA; monto en millones de USD (negativo si vendió), con punto o coma
decimal. Si una fecha se repite, vale la última fila. Las filas que no se entienden se avisan y se
ignoran: nunca frenan la actualización.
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
    """Para cada serie de SERIES con compras posteriores a su último dato oficial:

        {serie: {"desde": fecha oficial, "oficial": valor, "compras": total sumado,
                 "puntos": [[fecha, valor], ...]}}   # el primer punto es el último dato oficial
    """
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
            "desde": f0.strftime("%Y-%m-%d"),
            "oficial": round(v0, 1),
            "compras": round(float(c.sum()), 1),
            "puntos": [[f0.strftime("%Y-%m-%d"), round(v0, 1)]]
                      + [[f.strftime("%Y-%m-%d"), round(v0 + a, 1)] for f, a in acum.items()],
        }
    return out
