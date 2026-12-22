"""Riesgo país (EMBIG, puntos básicos): Banco Central de Reserva del Perú y, para la Argentina, ArgentinaDatos."""
from __future__ import annotations

import pandas as pd

from comun import DATA, pedir

CSV = DATA / "riesgo_pais.csv"
BCRP = "https://estadisticas.bcrp.gob.pe/estadisticas/series/api"
ARGENTINADATOS = "https://api.argentinadatos.com/v1/finanzas/indices/riesgo-pais"
DESDE = "1998-01-01"
COMPLETAR_DESDE = "2026-09-04"      # desde acá el BCRP dejó de publicar la serie diaria
PAISES = {      # columna -> (código del BCRP, nombre)
    "argentina": ("PD04710XD", "Argentina"),
    "america_latina": ("PD04708XD", "América Latina"),
    "brasil": ("PD04711XD", "Brasil"),
    "mexico": ("PD04713XD", "México"),
    "peru": ("PD04709XD", "Perú"),
    "ecuador": ("PD04712XD", "Ecuador"),
}
MESES = {m: i for i, m in enumerate("Ene Feb Mar Abr May Jun Jul Ago Set Oct Nov Dic".split(), 1)} | {"Sep": 9}


def _fecha(texto: str) -> pd.Timestamp:
    """'03.Set.26' -> 2026-09-03"""
    dia, mes, anio = texto.split(".")
    return pd.Timestamp(int(anio) + (1900 if int(anio) >= 90 else 2000), MESES[mes], int(dia))


def _bcrp(columna: str) -> pd.Series:
    hasta = f"{pd.Timestamp.now():%Y-%m-%d}"
    periodos = pedir(f"{BCRP}/{PAISES[columna][0]}/json/{DESDE}/{hasta}/esp").json()["periods"]
    s = pd.Series({_fecha(p["name"]): pd.to_numeric(p["values"][0], errors="coerce") for p in periodos}, dtype=float).dropna()
    if s.empty:
        raise RuntimeError("la serie vino vacía")
    return s


def _argentinadatos() -> pd.Series:
    d = pd.DataFrame(pedir(ARGENTINADATOS).json())
    s = pd.Series(d["valor"].astype(float).values, index=pd.to_datetime(d["fecha"])).sort_index().loc[COMPLETAR_DESDE:]
    return s[s.index.day_of_week < 5]


def actualizar() -> pd.DataFrame:
    """Baja todo y lo combina con lo guardado: si una fuente falla, queda su último dato."""
    series = {}
    for columna, bajar in {**{c: lambda c=c: _bcrp(c) for c in PAISES}, "argentina_ad": _argentinadatos}.items():
        try:
            series[columna] = bajar()
        except Exception as e:  # noqa: BLE001
            print(f"AVISO: no se pudo bajar el riesgo país ({columna}): {e}")
    nuevo = pd.DataFrame(series)
    if CSV.exists():
        nuevo = nuevo.combine_first(pd.read_csv(CSV, index_col=0, parse_dates=True))
    nuevo = nuevo.sort_index().reindex(columns=[*PAISES, "argentina_ad"]).rename_axis("fecha")
    nuevo.round(1).to_csv(CSV, lineterminator="\n")
    return nuevo


def leer() -> pd.DataFrame | None:
    """La Argentina de ArgentinaDatos queda sólo en los días que el BCRP no publicó."""
    if not CSV.exists():
        return None
    d = pd.read_csv(CSV, index_col=0, parse_dates=True)
    d["argentina_ad"] = d["argentina_ad"].where(d["argentina"].isna())
    return d


def comparar(d: pd.DataFrame) -> dict:
    """Todos los países a la misma fecha: el último dato del BCRP y su cambio en el mes y en el año."""
    fecha = d[list(PAISES)].dropna().index[-1]
    antes = {"mes": fecha - pd.DateOffset(months=1), "anio": pd.Timestamp(fecha.year - 1, 12, 31)}
    filas = []
    for columna, (_, nombre) in PAISES.items():
        s = d[columna].dropna()
        v = float(s[fecha])
        filas.append({"id": columna, "nombre": nombre, "valor": v, **{k: v - float(s.loc[:f].iloc[-1]) for k, f in antes.items()}})
    return {"fecha": f"{fecha:%Y-%m-%d}", "filas": sorted(filas, key=lambda f: -f["valor"])}


if __name__ == "__main__":
    tabla = actualizar()
    print("OK:", ", ".join(f"{c} al {tabla[c].last_valid_index():%d/%m/%Y}" for c in tabla))
