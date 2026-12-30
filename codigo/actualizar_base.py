"""Baja las series diarias, calcula brechas y reservas netas, y guarda data/base_diaria.csv."""
from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor

import pandas as pd

import bcra_api
import mercado
import pasivos_auto
import reservas_netas
from comun import DATA, PASIVOS_AUTO_CSV, RESERVAS_NETAS_CSV

DESDE = "2003-01-01"
BASE_CSV = DATA / "base_diaria.csv"
MONETARIAS = {
    "a3500": 5, "oficial_minorista": 4, "banda_inferior": 1187, "banda_superior": 1188,
    "reservas_brutas": 1, "encajes_usd": 1243, "dep_tesoro_me_ars": 1266,
    "var_rrii_compra_divisas": 78, "var_rrii_org_internac": 79, "var_rrii_sector_publico": 80,
    "var_rrii_efectivo_minimo": 81, "var_rrii_otros": 82,
}
MONEDAS = {      # moneda -> nombre de las columnas (dólares por unidad, pesos por unidad)
    "CNY": {"tipoPase": "usd_por_cny", "tipoCotizacion": "ars_por_cny"},
    "XDR": {"tipoPase": "usd_por_deg", "tipoCotizacion": "ars_por_deg"},
    "XAU": {"tipoPase": "usd_por_onza_oro"},
    "BRL": {"tipoPase": "usd_por_brl"},
}
PARALELOS = {      # casa -> nombre de las columnas
    "bolsa": {"venta": "mep_venta"}, "contadoconliqui": {"venta": "ccl_venta"},
    "blue": {"compra": "blue_compra", "venta": "blue_venta"},
    "tarjeta": {"venta": "tarjeta_venta"}, "cripto": {"venta": "cripto_venta"},
}
INDICES = {"dxy": mercado.dxy, "usd_emergentes": mercado.usd_emergentes}
NETAS = ["netas_fmi", "netas_ex_bopreal", "netas_ex_bopreal_tesoro"]
SOLO_CALCULO = ["encajes_usd", "dep_tesoro_me_ars", "usd_por_brl"]      # insumos que no van a la base


def _opcional(nombre: str, columnas: list[str], bajar) -> pd.DataFrame:
    """Una fuente no crítica: si falla, avisa y sigue con lo último guardado."""
    try:
        d = pd.DataFrame(bajar())
        return d.set_axis(columnas, axis=1)
    except Exception as e:  # noqa: BLE001
        print(f"AVISO: no se pudo bajar {nombre}: {e}")
        previa = pd.read_csv(BASE_CSV, index_col=0, parse_dates=True) if BASE_CSV.exists() else pd.DataFrame(index=pd.DatetimeIndex([]))
        return previa.reindex(columns=columnas).astype(float)


def descargar() -> tuple[pd.DataFrame, pd.DataFrame]:
    """(series del BCRA, resto de las series). Las fuentes se bajan en paralelo."""
    with ThreadPoolExecutor(8) as ex:
        mon = ex.submit(bcra_api.series, MONETARIAS, DESDE)
        cam = {m: ex.submit(bcra_api.cotizacion, m, DESDE) for m in MONEDAS}
        par = {c: ex.submit(mercado.paralelo, c) for c in PARALELOS}
        otras = [ex.submit(_opcional, "el minorista de referencia", ["minorista_compra", "minorista_venta"],
                           bcra_api.minorista_referencia)]
        otras += [ex.submit(_opcional, "el tipo de cambio real", ["tcr_multilateral", "tcr_eeuu"],
                            lambda: mercado.tipo_cambio_real(DESDE))]
        otras += [ex.submit(_opcional, k, [k], lambda f=f: f(DESDE)) for k, f in INDICES.items()]
        renombrar = lambda tareas, nombres: [t.result()[list(nombres[k])].rename(columns=nombres[k]) for k, t in tareas.items()]
        bcra = pd.concat([mon.result(), *renombrar(cam, MONEDAS)], axis=1, sort=True)
        resto = pd.concat([*renombrar(par, PARALELOS), *(t.result() for t in otras)], axis=1, sort=True)
    return bcra, resto


def construir(bcra: pd.DataFrame, resto: pd.DataFrame) -> pd.DataFrame:
    df = pd.concat([bcra, resto], axis=1, sort=True)
    vacias = [c for c in df if df[c].isna().all()]
    if vacias:
        print("AVISO: vinieron vacías estas series:", ", ".join(vacias))
    if {"a3500", "reservas_brutas"} & set(vacias):
        raise RuntimeError("El A3500 o las reservas vinieron vacíos: probablemente se cayó la API del BCRA.")

    # Sólo días hábiles: sin fines de semana ni feriados (días sin A3500 anteriores al último publicado)
    df = df.loc[DESDE:pd.Timestamp(bcra_api.hoy_ar())]
    feriado = df["a3500"].isna() & (df.index <= df["a3500"].last_valid_index())
    df = df[(df.index.day_of_week < 5) & ~feriado].rename_axis("fecha")

    # Los paralelos cotizan también en feriados: no van más allá del último A3500, para que todos los dólares tengan la misma fecha
    paralelos = [c for nombres in PARALELOS.values() for c in nombres.values()]
    df.loc[df.index > df["a3500"].last_valid_index(), paralelos] = float("nan")
    for c in ("mep", "ccl", "blue"):
        df[f"brecha_{c}"] = df[f"{c}_venta"] / df["a3500"] - 1
    df["brl_por_usd"] = 1 / df["usd_por_brl"]
    df["posicion_en_banda"] = (df["a3500"] - df["banda_inferior"]) / (df["banda_superior"] - df["banda_inferior"])
    return df.drop(columns=SOLO_CALCULO)


if __name__ == "__main__":
    bcra, resto = descargar()
    base = construir(bcra, resto)
    netas = reservas_netas.calcular(bcra, pasivos_auto.actualizar(PASIVOS_AUTO_CSV))
    netas.to_csv(RESERVAS_NETAS_CSV, float_format="%.2f")
    base.join(netas[NETAS]).round(6).to_csv(BASE_CSV, lineterminator="\n")
    print(f"OK: {len(base)} días, hasta el {base.index[-1]:%d/%m/%Y}")
