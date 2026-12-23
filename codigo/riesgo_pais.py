"""Riesgo país (EMBIG diario, puntos básicos) del Banco Central de Reserva del Perú (BCRP).
ArgentinaDatos completa la Argentina en los días que el BCRP todavía no publicó."""
from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor

import pandas as pd

from comun import DATA, pedir

CSV = DATA / "riesgo_pais.csv"
API = "https://estadisticas.bcrp.gob.pe/estadisticas/series/api"
ARGENTINADATOS = "https://api.argentinadatos.com/v1/finanzas/indices/riesgo-pais"
EMPALME = "2016-01-04"      # primer dato de la serie vigente; antes, la discontinuada
PAISES = {      # columna -> (nombre, serie vigente, serie discontinuada)
    "argentina": ("Argentina", "PD43664XD", "PD04710XD"),
    "america_latina": ("América Latina", "PD43662XD", None),      # la discontinuada no es comparable: unos 150 puntos más alta
    "brasil": ("Brasil", "PD43665XD", "PD04711XD"),
    "mexico": ("México", "PD43667XD", "PD04713XD"),
    "peru": ("Perú", "PD43663XD", "PD04709XD"),
    "ecuador": ("Ecuador", "PD43666XD", "PD04712XD"),
}
MESES = {m: i for i, m in enumerate("Ene Feb Mar Abr May Jun Jul Ago Set Oct Nov Dic".split(), 1)} | {"Sep": 9}


def _fecha(texto: str) -> pd.Timestamp:
    """'03.Set.26' -> 2026-09-03"""
    dia, mes, anio = texto.split(".")
    return pd.Timestamp(int(anio) + (1900 if int(anio) >= 90 else 2000), MESES[mes], int(dia))


def _bajar(codigo: str, desde: str, hasta: str) -> pd.Series:
    periodos = pedir(f"{API}/{codigo}/json/{desde}/{hasta}/esp").json()["periods"]
    s = pd.Series({_fecha(p["name"]): pd.to_numeric(p["values"][0], errors="coerce") for p in periodos}, dtype=float).dropna()
    if s.empty:
        raise RuntimeError(f"la serie {codigo} vino vacía")
    return s


def _serie(columna: str) -> pd.Series:
    _, vigente, anterior = PAISES[columna]
    s = _bajar(vigente, EMPALME, f"{pd.Timestamp.now():%Y-%m-%d}")
    return pd.concat([_bajar(anterior, "1998-01-01", "2015-12-31"), s]) if anterior else s


def _argentinadatos() -> pd.Series:
    d = pd.DataFrame(pedir(ARGENTINADATOS).json())
    s = pd.Series(d["valor"].astype(float).values, index=pd.to_datetime(d["fecha"])).sort_index()
    return s[s.index.day_of_week < 5]


def actualizar() -> pd.DataFrame:
    """Baja todas las series; si una falla, queda la última guardada."""
    previo = pd.read_csv(CSV, index_col=0, parse_dates=True) if CSV.exists() else pd.DataFrame()
    series = {}
    with ThreadPoolExecutor(3) as ex:
        for columna, tarea in {c: ex.submit(_serie, c) for c in PAISES}.items():
            try:
                series[columna] = tarea.result()
            except Exception as e:  # noqa: BLE001
                print(f"AVISO: no se pudo bajar el riesgo país ({columna}): {e}")
                if columna not in previo:
                    raise
                series[columna] = previo[columna].dropna()
    try:
        reciente = _argentinadatos()
    except Exception as e:  # noqa: BLE001
        print(f"AVISO: no se pudo bajar el riesgo país de ArgentinaDatos: {e}")
        reciente = previo["argentina_ad"].dropna() if "argentina_ad" in previo else pd.Series(dtype=float, index=pd.DatetimeIndex([]))
    series["argentina_ad"] = reciente[reciente.index > series["argentina"].index[-1]]
    d = pd.concat(series, axis=1, sort=True).round(1).rename_axis("fecha")
    d.to_csv(CSV, lineterminator="\n")
    return d


def leer() -> pd.DataFrame | None:
    return pd.read_csv(CSV, index_col=0, parse_dates=True) if CSV.exists() else None


def variaciones(d: pd.DataFrame) -> dict:
    """Último dato y con qué se compara: el día hábil anterior, un mes antes y un año antes."""
    s = d["argentina"].fillna(d["argentina_ad"]).dropna().round()      # las variaciones se calculan con los valores que se muestran
    fecha = s.index[-1]
    previos = {"Diaria": s.iloc[:-1], "Mensual": s.loc[:fecha - pd.DateOffset(months=1)], "Anual": s.loc[:fecha - pd.DateOffset(years=1)]}
    return {"fecha": f"{fecha:%Y-%m-%d}", "valor": float(s.iloc[-1]), "completado": bool(pd.isna(d.at[fecha, "argentina"])),
            "contra": [{"nombre": n, "fecha": f"{p.index[-1]:%Y-%m-%d}", "valor": float(p.iloc[-1])} for n, p in previos.items()]}


def comparar(d: pd.DataFrame) -> dict:
    """Todos los países a la misma fecha, con su cambio en el mes y en el año."""
    fecha = d[list(PAISES)].dropna().index[-1]
    antes = {"mes": fecha - pd.DateOffset(months=1), "anio": pd.Timestamp(fecha.year - 1, 12, 31)}
    filas = []
    for columna, (nombre, *_) in PAISES.items():
        s = d[columna].dropna().round()
        v = float(s[fecha])
        filas.append({"id": columna, "nombre": nombre, "valor": v,
                      **{k: v - float(s.loc[:f].iloc[-1]) for k, f in antes.items()}})
    return {"fecha": f"{fecha:%Y-%m-%d}", "filas": sorted(filas, key=lambda f: -f["valor"])}


if __name__ == "__main__":
    tabla = actualizar()
    print("OK:", ", ".join(f"{c} al {tabla[c].last_valid_index():%d/%m/%Y}" for c in tabla if tabla[c].notna().any()))
