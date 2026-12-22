"""Reservas internacionales netas (RIN) a partir de las reservas brutas y los pasivos del BCRA."""
from __future__ import annotations

import numpy as np
import pandas as pd

from comun import INSUMOS

# Pasivos que se toman de los datos automáticos (pasivos_auto.py) en vez de la carga manual
COLUMNAS_AUTO = ("organismos", "stock_deg", "repos")


SALIDA = ["brutas", "netas_fmi", "netas_ex_bopreal", "netas_ex_bopreal_tesoro", "netas_sin_eff_tmu",
          "rin_sin_fmi_2025", "liquidas", "var_vs_meta_rin", "control_netas", "control_super_netas",
          "exceso_deg", "swap_china_usd", "encajes_usd", "dep_tesoro_usd", "oro", "stock_deg", "swap_usa",
          "bis", "sedesa", "sedesa_liquidas", "bopreal", "bopreal_venc_12m", "bopreal_restado", "netas_ex_bopreal_stock", "organismos", "repos",
          "ajuste_oro_tmu", "ajuste_deg_tmu", "ajuste_yuan_tmu"]


def leer_insumos() -> tuple[pd.DataFrame, dict, pd.Series, pd.Series]:
    h = pd.read_excel(INSUMOS, sheet_name=["pasivos", "parametros", "oro_manual", "bopreal_cronograma"])
    pas = h["pasivos"].dropna(subset=["fecha_desde"])
    pas = pas.set_index(pd.to_datetime(pas["fecha_desde"])).drop(columns=["fecha_desde", "nota"], errors="ignore")
    par = h["parametros"].set_index("parametro")["valor"].to_dict()
    for k in ("fecha_ref_tmu", "fecha_base_metas", "fecha_desembolso_fmi_1", "fecha_desembolso_fmi_2"):
        par[k] = pd.Timestamp(par[k])
    oro = h["oro_manual"].dropna()
    oro = oro.set_index(pd.to_datetime(oro["fecha_desde"]))["oro_usd"].astype(float)
    bop = h["bopreal_cronograma"].dropna(subset=["fecha_pago"])
    bop = bop.set_index(pd.to_datetime(bop["fecha_pago"])).drop(columns=["fecha_pago", "total"], errors="ignore")
    return pas.sort_index().astype(float), par, oro, bop.fillna(0).sum(axis=1)


def vigente(s: pd.Series | pd.DataFrame, fechas: pd.DatetimeIndex) -> pd.Series | pd.DataFrame:
    """El último valor cargado en o antes de cada fecha."""
    return s.reindex(fechas.union(s.index)).ffill().reindex(fechas)


def vencimientos_bopreal_12m(cron: pd.Series, fechas: pd.DatetimeIndex) -> pd.Series:
    """Pagos de BOPREAL (capital e intereses) entre el inicio del mes de cada fecha y 12 meses después."""
    out = []
    for f in fechas:
        ini = f.to_period("M").to_timestamp()
        out.append(cron[(cron.index >= ini) & (cron.index < ini + pd.DateOffset(months=12))].sum())
    return pd.Series(out, index=fechas)


def combinar_pasivos(pas: pd.DataFrame, auto: pd.DataFrame, desde: pd.Timestamp) -> pd.DataFrame:
    """Hoja pasivos (manual) + datos automáticos.

    Para cada columna de COLUMNAS_AUTO, desde max(desde, primer dato automático) rigen los
    valores automáticos y se ignora lo cargado a mano; antes, la carga manual (histórico validado
    contra el Excel). Cada valor rige hasta el siguiente dato de cualquiera de las dos fuentes.
    """
    out = pas.copy()
    for c in COLUMNAS_AUTO:
        s = auto[c].dropna()
        # el último dato automático anterior a `desde` rige desde `desde` (si no, los primeros días
        # quedan con la carga manual hasta la primera publicación posterior)
        previo = s[s.index < desde]
        s = s[s.index >= desde]
        if not previo.empty and desde not in s.index:
            s = pd.concat([pd.Series({desde: previo.iloc[-1]}), s])
        if s.empty:
            continue
        corte = s.index.min()
        out.loc[out.index >= corte, c] = np.nan
        out = out.reindex(out.index.union(s.index))
        out.loc[s.index, c] = s
    # una fila nueva (fecha sólo automática) hereda las demás columnas de la fila manual anterior
    return out.sort_index().ffill()


def calcular(bcra: pd.DataFrame, auto: pd.DataFrame, desde: str = "2024-01-01") -> pd.DataFrame:
    """bcra: series de actualizar_base.descargar(); auto: pasivos_auto.actualizar()."""
    pas, par, oro_man, cron = leer_insumos()
    pas = combinar_pasivos(pas, auto, pd.Timestamp(par.get("pasivos_auto_desde", "2026-01-01")))
    ref = par["fecha_ref_tmu"]
    api = bcra.rename(columns={"reservas_brutas": "brutas", "usd_por_onza_oro": "usd_por_onza"})
    api = api[["brutas", "encajes_usd", "dep_tesoro_me_ars", "a3500", "ars_por_cny", "usd_por_deg", "usd_por_onza"]]

    # precios de referencia (TMU): último dato disponible a la fecha de referencia
    r = api.ffill().loc[:ref].iloc[-1]
    cny_usd_ref = r["a3500"] / r["ars_por_cny"]

    d = api[api["brutas"].notna()].loc[desde:].copy()
    # mercado: los tipos de cambio se completan con el último dato si falta el del día
    for c in ["a3500", "ars_por_cny", "usd_por_deg", "usd_por_onza"]:
        d[c] = api[c].ffill().reindex(d.index)

    # pasivos manuales: rige el último valor cargado a la fecha
    d = d.join(vigente(pas, d.index))
    d[pas.columns] = d[pas.columns].fillna(0)

    d["dep_tesoro_usd"] = d["dep_tesoro_me_ars"] / d["a3500"]
    metodo_oro = str(par.get("oro_metodo", "onzas")).strip().lower()
    d["oro"] = float(par["oro_onzas_mm"]) * d["usd_por_onza"]
    if metodo_oro == "manual":
        d["oro"] = vigente(oro_man, d.index)
    elif metodo_oro == "balance":
        # oro del balance semanal del BCRA: rige el último dato hasta el balance siguiente;
        # antes del primer balance disponible, onzas × precio.
        o = auto["oro"].dropna()
        if not o.empty:
            d["oro"] = vigente(o, d.index).fillna(d["oro"])

    d["exceso_deg"] = np.maximum(d["stock_deg"] - par["limite_deg"] * d["usd_por_deg"], 0)
    d["swap_china_usd"] = par["swap_china_cny"] * d["ars_por_cny"] / d["a3500"]
    d["netas_fmi"] = (d["brutas"] - d["exceso_deg"] - d["swap_china_usd"] - d["bis"] - d["encajes_usd"]
                      - d["swap_usa"] - d["organismos"] - d["repos"])
    # Antes de la primera emisión (stock 0, enero de 2024) no hay vencimientos que restar.
    # Ojo: en 2024 el cronograma incluye series que se emitieron después de cada fecha (p. ej. la Serie 4).
    d["bopreal_venc_12m"] = vencimientos_bopreal_12m(cron, d.index).where(d["bopreal"] > 0, 0.0)
    metodo = str(par.get("bopreal_metodo", "venc_12m")).strip().lower()
    if metodo not in ("venc_12m", "stock"):
        raise ValueError(f'bopreal_metodo tiene que ser "venc_12m" o "stock", no "{metodo}"')
    d["bopreal_restado"] = d["bopreal_venc_12m"] if metodo == "venc_12m" else d["bopreal"]
    d["netas_ex_bopreal"] = d["netas_fmi"] - d["bopreal_restado"]
    d["netas_ex_bopreal_stock"] = d["netas_fmi"] - d["bopreal"]          # base de las series de metas
    d["netas_ex_bopreal_tesoro"] = d["netas_ex_bopreal"] - d["dep_tesoro_usd"]

    d["ajuste_oro_tmu"] = d["oro"] * r["usd_por_onza"] / d["usd_por_onza"] - d["oro"]
    d["ajuste_deg_tmu"] = d["stock_deg"] * r["usd_por_deg"] / d["usd_por_deg"] - d["stock_deg"]
    d["ajuste_yuan_tmu"] = d["swap_china_usd"] * cny_usd_ref / (d["a3500"] / d["ars_por_cny"]) - d["swap_china_usd"]
    fmi = (par["desembolso_fmi_1"] * (d.index >= par["fecha_desembolso_fmi_1"])
           + par["desembolso_fmi_2"] * (d.index >= par["fecha_desembolso_fmi_2"]))
    d["rin_sin_fmi_2025"] = d["netas_ex_bopreal_stock"] - fmi
    d["netas_sin_eff_tmu"] = d["rin_sin_fmi_2025"] + d["ajuste_oro_tmu"] + d["ajuste_deg_tmu"] + d["ajuste_yuan_tmu"]

    # SEDESA dejó de cargarse por separado (queda en 0): desde ahí se resta REPOs+SEDESA
    se_termino_sedesa = (d["sedesa"] == 0) & (d["sedesa"].cummax() > 0)
    d["sedesa_liquidas"] = d["sedesa"].where(~se_termino_sedesa, d["repos"])
    d["liquidas"] = (d["brutas"] - d["stock_deg"] + par["swap_china_activado_usd"] - d["oro"]
                     - d["swap_china_usd"] - d["sedesa_liquidas"])
    d["var_vs_meta_rin"] = d["netas_ex_bopreal_stock"] - par["rin_base_metas"]
    d["control_netas"] = d["netas_fmi"] + d["encajes_usd"] - d["encajes_usd"].shift(3)
    d["control_super_netas"] = d["control_netas"] - d["dep_tesoro_usd"] - d["bopreal"]
    return d[SALIDA].rename_axis("fecha")
