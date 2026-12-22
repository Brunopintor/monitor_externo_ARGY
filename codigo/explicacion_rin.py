"""
Explica en palabras los cambios bruscos de las RIN, para la hoja Reservas del Excel de descarga.

La variación diaria de RIN 1 se abre en sus partes (en MM USD, con el signo con que afectan a la RIN):
  - lo que movió las brutas, según los factores de variación diaria del BCRA (ids 78–82):
    compra de divisas, organismos internacionales, sector público, otros (incl. valuación) y
    efectivo mínimo, este último neto de la variación de encajes (casi no mueve la RIN);
  - los pasivos que se restan: REPOs, deuda de corto plazo con organismos, swap con EE.UU., BIS,
    swap con China (valuación) y exceso de DEG;
  - para RIN 2 y 3, los vencimientos de BOPREAL a 12 meses.
Se describe un día cuando RIN 1 se mueve al menos UMBRAL_RIN o cuando un pasivo cambia al menos
UMBRAL_PASIVO, con las partes más grandes primero.
"""
from __future__ import annotations

import pandas as pd

UMBRAL_RIN = 300        # MM USD de variación diaria de RIN 1
UMBRAL_PASIVO = 200     # MM USD de cambio en un pasivo (REPOs, organismos, swaps, BIS, BOPREAL)
MINIMO_PARTE = 75       # las partes más chicas no se mencionan
MAX_PARTES = 4

# parte -> (texto si suma a la RIN, texto si resta)
TEXTOS = {
    "compra": ("compras de divisas del BCRA", "ventas de divisas del BCRA"),
    "org_flujo": ("ingresos de organismos internacionales", "pagos a organismos internacionales"),
    "sector_publico": ("ingresos del sector público", "pagos del sector público (incl. deuda)"),
    "otros": ("otros movimientos y valuación", "otros movimientos y valuación"),
    "encajes": ("movimiento de encajes (neto)", "movimiento de encajes (neto)"),
    "brutas_sin_factores": ("suba de brutas (sin factores publicados)", "baja de brutas (sin factores publicados)"),
    "repos": ("cancelación de REPOs", "nuevo REPO o aumento de REPOs"),
    "org_deuda": ("baja la deuda de corto plazo con organismos", "sube la deuda de corto plazo con organismos"),
    "swap_usa": ("cancelación del swap con EE.UU.", "activación del swap con EE.UU."),
    "bis": ("cancelación de préstamo del BIS", "préstamo del BIS"),
    "swap_china": ("valuación del swap con China", "valuación del swap con China"),
    "deg": ("baja el exceso de DEG", "sube el exceso de DEG"),
    "bopreal": ("bajan los vencimientos de BOPREAL a 12 meses", "suben los vencimientos de BOPREAL a 12 meses"),
}
PASIVOS = ("repos", "org_deuda", "swap_usa", "bis", "bopreal")
FACTORES = {"compra": "var_rrii_compra_divisas", "org_flujo": "var_rrii_org_internac",
            "sector_publico": "var_rrii_sector_publico", "otros": "var_rrii_otros",
            "efectivo_minimo": "var_rrii_efectivo_minimo"}


def _mm(x: float) -> str:
    return f"{x:+,.0f}".replace(",", ".")


def partes(base: pd.DataFrame, rn: pd.DataFrame) -> pd.DataFrame:
    """Aporte de cada parte a la variación diaria (una fila por fecha con RIN 1)."""
    r = rn.dropna(subset=["netas_fmi"]).sort_index()
    d = r.diff()
    out = pd.DataFrame(index=r.index)
    out["rin1"] = d["netas_fmi"]
    # factores de variación de brutas acumulados entre la fecha anterior y la actual
    fac = base[list(FACTORES.values())].reindex(base.index.union(r.index))
    grupo = pd.Series(r.index, index=r.index).reindex(fac.index, method="bfill")
    acum = fac.groupby(grupo).sum(min_count=1).reindex(r.index)
    hay = acum.notna().any(axis=1) & d["brutas"].notna()
    for k, c in FACTORES.items():
        out[k] = acum[c].where(hay)
    out["encajes"] = (out.pop("efectivo_minimo") - d["encajes_usd"]).where(hay)
    out["brutas_sin_factores"] = (d["brutas"] - acum.sum(axis=1, min_count=1)).where(hay, d["brutas"])
    out.loc[~hay, "encajes"] = -d["encajes_usd"]
    out["repos"] = -d["repos"]
    out["org_deuda"] = -d["organismos"]
    out["swap_usa"] = -d["swap_usa"]
    out["bis"] = -d["bis"]
    out["swap_china"] = -d["swap_china_usd"]
    out["deg"] = -d["exceso_deg"]
    out["bopreal"] = -d["bopreal_restado"] if "bopreal_restado" in d else 0.0
    return out.iloc[1:]


def explicar(base: pd.DataFrame, rn: pd.DataFrame) -> pd.Series:
    """Texto por fecha, sólo en los días con movimientos relevantes."""
    p = partes(base, rn)
    textos = {}
    for f, fila in p.iterrows():
        rin = fila["rin1"]
        pas = fila[list(PASIVOS)].abs().max()
        if not (abs(rin) >= UMBRAL_RIN or pas >= UMBRAL_PASIVO):
            continue
        aportes = fila.drop(["rin1", "bopreal"]).dropna()
        # el swap con EE.UU. que pasa a deuda con organismos es una reclasificación: se dice así
        if abs(fila["swap_usa"]) >= MINIMO_PARTE and abs(fila["swap_usa"] + fila["org_deuda"]) < 0.05 * abs(fila["swap_usa"]):
            aportes = aportes.drop(["swap_usa", "org_deuda"])
            aportes["reclasificacion"] = 0.0
        aportes = aportes[(aportes.abs() >= MINIMO_PARTE) | (aportes.index == "reclasificacion")]
        aportes = aportes.sort_values(key=abs, ascending=False).head(MAX_PARTES)
        bop = fila["bopreal"]
        frases = []
        if not aportes.empty:
            detalle = ", ".join("el swap con EE.UU. pasa a deuda con organismos (sin efecto)" if k == "reclasificacion"
                                else f"{TEXTOS[k][0 if v > 0 else 1]} ({_mm(v)})" for k, v in aportes.items())
            frases.append(f"RIN 1 {_mm(rin)} MM: {detalle}.")
        if pd.notna(bop) and abs(bop) >= MINIMO_PARTE:   # sólo afecta a RIN 2 y 3
            frases.append(f"RIN 2 y 3: {TEXTOS['bopreal'][0 if bop > 0 else 1]} ({_mm(bop)}).")
        if frases:
            textos[f] = " ".join(frases)
    return pd.Series(textos, name="explicacion_rin", dtype=object)
