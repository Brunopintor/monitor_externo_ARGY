"""Arma el tablero (docs/index.html) y la planilla de descarga con los datos de data/."""
from __future__ import annotations

import json
import math
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd

import bandas
import bonos_provinciales
import descarga_excel
import deuda_nacional
import deuda_provincial
import estimacion_rin
import riesgo_pais
from bcra_api import hoy_ar
from comun import COMPRAS_CSV, DATA, DOCS, RAIZ, RESERVAS_NETAS_CSV

PLANTILLA = RAIZ / "codigo" / "plantilla.html"
MARCA = "/*__DATOS__*/null"

# Dólares que se grafican y van a la tablita: columna -> etiqueta.
# El orden fija el color de cada dólar en todos los gráficos (ver COLOR en la plantilla).
DOLARES = {
    "a3500": "Oficial (A3500)",
    "mep_venta": "MEP",
    "ccl_venta": "CCL",
    "blue_venta": "Blue",
    "oficial_minorista": "Minorista",
    "tarjeta_venta": "Tarjeta",
    "cripto_venta": "Cripto",
}
BRECHAS = {"brecha_mep": "MEP", "brecha_ccl": "CCL", "brecha_blue": "Blue"}
TCR = {"tcr_multilateral": "Multilateral", "tcr_eeuu": "Bilateral con EE.UU."}
NETAS = {
    "netas_fmi": "RIN 1",
    "netas_ex_bopreal": "RIN 2",
    "netas_ex_bopreal_tesoro": "RIN 3",
}
# Notas al pie de cada medida de reservas netas (van con asterisco en los boxes y bajo el gráfico)
NOTAS_NETAS = {
    "netas_fmi": "reservas brutas menos los pasivos de corto plazo en moneda extranjera (metodología del FMI).",
    "netas_ex_bopreal": "RIN 1 menos los vencimientos de capital e intereses de BOPREAL de los próximos 12 meses.",
    "netas_ex_bopreal_tesoro": "RIN 2 menos los depósitos en dólares del Tesoro Nacional en el BCRA.",
}

# Color de los boxes y de las variaciones según qué significa que la variable suba:
#   "sube_malo"  -> suba en rojo, baja en verde (depreciación, brecha, dólar global fuerte)
#   "sube_bueno" -> suba en verde, baja en rojo (reservas)
#   "neutro"     -> gris siempre
# Para cambiar el criterio de una variable alcanza con cambiar la palabra acá.
SENTIDO = {
    "a3500": "sube_malo", "mep_venta": "sube_malo", "ccl_venta": "sube_malo", "blue_venta": "sube_malo",
    "oficial_minorista": "sube_malo", "tarjeta_venta": "sube_malo", "cripto_venta": "sube_malo",
    "brecha_ccl": "sube_malo", "posicion_en_banda": "sube_malo",
    "dxy": "sube_malo", "brl_por_usd": "sube_malo", "usd_emergentes": "sube_malo",
    "reservas_brutas": "sube_bueno", "netas_fmi": "sube_bueno", "netas_ex_bopreal": "sube_bueno",
    "netas_ex_bopreal_tesoro": "sube_bueno",
}
FACTORES = {
    "var_rrii_compra_divisas": "Compra de divisas",
    "var_rrii_org_internac": "Organismos",
    "var_rrii_sector_publico": "Sector público",
    "var_rrii_efectivo_minimo": "Encajes",
    "var_rrii_otros": "Valuación y otros",
}
# Tabla de brutas a netas: (columna, etiqueta, signo). Signo 0 = total; -1 = se resta.
BRUTAS_A_NETAS = [
    ("brutas", "Reservas Brutas", 0),
    ("swap_china_usd", "Swap con China", -1),
    ("encajes_usd", "Encajes en dólares", -1),
    ("organismos", "Organismos internacionales", -1),
    ("repos", "REPOs a un año", -1),
    ("exceso_deg", "Exceso de DEG", -1),
    ("bis", "Préstamos del BIS", -1),
    ("swap_usa", "Swap con EE.UU.", -1),
    ("netas_fmi", "RIN 1", 0),
    ("bopreal_restado", "BOPREAL a un año", -1),
    ("netas_ex_bopreal", "RIN 2", 0),
    ("dep_tesoro_usd", "Depósitos del Tesoro en dólares", -1),
    ("netas_ex_bopreal_tesoro", "RIN 3", 0),
]


def leer() -> tuple[pd.DataFrame, pd.DataFrame]:
    base = pd.read_csv(DATA / "base_diaria.csv", index_col=0, parse_dates=True)
    rn = pd.read_csv(RESERVAS_NETAS_CSV, index_col=0, parse_dates=True)
    return base, rn


def _num(x, dec: int = 4):
    if x is None or (isinstance(x, float) and math.isnan(x)) or pd.isna(x):
        return None
    return round(float(x), dec) + 0.0 if dec else round(float(x))   # + 0.0 evita "-0.0"


def compacta(s: pd.Series, dec: int) -> dict:
    """La serie desde su primer hasta su último dato; "i" es la posición del primero en las fechas."""
    con_dato = s.notna().to_numpy().nonzero()[0]
    i, j = (con_dato[0], con_dato[-1] + 1) if len(con_dato) else (0, 0)
    return {"i": int(i), "v": [_num(x, dec) for x in s.iloc[i:j]]}


def ultimo(s: pd.Series) -> tuple[pd.Timestamp | None, float | None]:
    s = s.dropna()
    if s.empty:
        return None, None
    return s.index[-1], float(s.iloc[-1])


def valor_al(s: pd.Series, fecha: pd.Timestamp) -> tuple[pd.Timestamp | None, float | None]:
    """Último dato disponible en o antes de `fecha`."""
    return ultimo(s.loc[:fecha])


def medir(s: pd.Series, relativa: bool = True) -> dict | None:
    """Último dato y su variación contra el anterior y contra un mes antes (en % o en diferencia)."""
    s = s.dropna()
    if s.empty:
        return None
    f, v = ultimo(s)
    _, v_mes = valor_al(s, f - pd.DateOffset(months=1))
    dif = lambda antes: None if antes is None else _num(v / antes - 1 if relativa else v - antes, 6)
    return {"fecha": f"{f:%Y-%m-%d}", "valor": _num(v), "var_dia": dif(s.iloc[-2] if len(s) > 1 else None), "var_mes": dif(v_mes)}


# KPIs de la pestaña Resumen, por grupo: (columna, etiqueta, tipo, ayuda).
# tipo define el formato y cómo se mide la variación:
#   ars / indice / brl -> variación %   ·   pct / banda -> puntos porcentuales   ·   mm -> millones de USD
KPIS = {
    "Dólar en la Argentina": [
        ("a3500", "Oficial A3500", "ars", None),
        ("mep_venta", "MEP", "ars", None),
        ("ccl_venta", "CCL", "ars", None),
        ("blue_venta", "Blue", "ars", None),
        ("brecha_ccl", "Brecha CCL", "pct", "CCL / A3500 − 1"),
        ("posicion_en_banda", "Posición en la banda", "banda", "0 % = piso · 100 % = techo"),
    ],
    "Otras monedas": [
        ("dxy", "DXY", "indice", "Índice del dólar contra euro, yen, libra, dólar canadiense, corona sueca y franco suizo"),
        ("brl_por_usd", "Real por dólar", "brl", "Reales brasileños por dólar (BCRA)"),
        ("usd_emergentes", "Monedas emergentes", "indice", "Índice del dólar contra monedas de economías emergentes (Reserva Federal)"),
    ],
    "Reservas (MM USD)": [
        ("reservas_brutas", "Reservas Brutas", "mm", None),
        ("netas_fmi", "Reservas Netas (RIN)", "mm", None),
        ("netas_ex_bopreal", "RIN 2 (RIN-BOPREALES)", "mm", None),
        ("netas_ex_bopreal_tesoro", "RIN 3 (RIN 2 - Dep. Tesoro)", "mm", None),
    ],
}


def kpis(base: pd.DataFrame, estimado: dict) -> list[dict]:
    grupos = []
    for grupo, items in KPIS.items():
        out = []
        for col, etiqueta, tipo, ayuda in items:
            m = medir(base[col], relativa=tipo in ("ars", "indice", "brl"))
            if m:
                nota = NOTAS_NETAS.get(col, "").replace("RIN 1", "RIN")
                fin = estimado[col]["puntos"][-1] if col in estimado else None
                out.append({"id": col, "etiqueta": etiqueta, "tipo": tipo, "sentido": SENTIDO[col],
                            "ayuda": nota[:1].upper() + nota[1:] or ayuda, **m,
                            "estimado": fin and {"fecha": fin[0], "valor": fin[1]}})
        if out:
            grupos.append({"grupo": grupo, "items": out})
    return grupos


def factores_rin(hoy: pd.Timestamp) -> list[dict]:
    """Próximos vencimientos que pueden mover las reservas netas (bloque del Resumen), por fecha.
    Los privados se suman con las obligaciones negociables."""
    return sorted(deuda_nacional.proximos_pagos(hoy) + bonos_provinciales.proximos_pagos(hoy), key=lambda x: x["fecha"])


def tabla_dolares(base: pd.DataFrame) -> list[dict]:
    return [{"id": c, "etiqueta": e, "sentido": SENTIDO[c], **m} for c, e in DOLARES.items() if (m := medir(base[c]))]


def waterfall_mensual(base: pd.DataFrame) -> dict:
    """Movimiento de las brutas en el último mes, abierto por factor de explicación.

    Ventana: (último dato de brutas − 1 mes, último dato de brutas]. Los días que todavía
    no tienen factores publicados quedan en "Sin detalle" (la diferencia contra el total).
    """
    brutas = base["reservas_brutas"].dropna()
    f_fin, v_fin = ultimo(brutas)
    f_ini, v_ini = valor_al(brutas, f_fin - pd.DateOffset(months=1))
    ventana = base.loc[(base.index > f_ini) & (base.index <= f_fin)]
    pasos = [{"etiqueta": etq, "valor": _num(ventana[col].sum(min_count=1) or 0.0, 1)}
             for col, etq in FACTORES.items()]
    resto = (v_fin - v_ini) - sum(p["valor"] for p in pasos)
    if abs(resto) >= 1:
        f_fact = ventana[list(FACTORES)].dropna(how="all").index.max()
        pasos.append({"etiqueta": "Sin detalle", "valor": _num(resto, 1),
                      "nota": f"Días posteriores al {f_fact:%d/%m} sin factores publicados todavía"
                      if pd.notna(f_fact) else None})
    return {"desde": f_ini.strftime("%Y-%m-%d"), "hasta": f_fin.strftime("%Y-%m-%d"),
            "inicio": _num(v_ini, 1), "fin": _num(v_fin, 1), "pasos": pasos}


def composicion_netas(rn: pd.DataFrame) -> dict:
    """De brutas a netas, al cierre de los dos últimos años y al último dato. Omite los conceptos en cero en todas las fechas."""
    con_dato = rn.dropna(subset=["netas_fmi"])
    ult = con_dato.index[-1]
    anios = [ult.year - 2, ult.year - 1]
    fechas = [con_dato.loc[str(a)].index[-1] for a in anios] + [ult]
    filas, acumulado = [], []
    for col, etiqueta, signo in BRUTAS_A_NETAS:
        v = [float(rn.at[f, col]) * (signo or 1) for f in fechas]
        if signo:
            acumulado = [a + x for a, x in zip(acumulado, v)]
        elif col == "brutas":
            acumulado = v
        elif any(abs(a - x) > 1 for a, x in zip(acumulado, v)):      # control: los pasos tienen que cerrar
            raise ValueError(f"La composición no cierra en {etiqueta}: {acumulado} contra {v}")
        if not signo or any(abs(x) >= 0.5 for x in v):
            filas.append({"etiqueta": etiqueta, "total": not signo, "valores": [_num(x, 1) for x in v]})
    return {"columnas": [*map(str, anios), f"{ult:%d/%m/%y}"], "filas": filas}


def riesgo() -> dict | None:
    """Pestaña Riesgo País: series con sus propias fechas (no son las de la base) y comparación regional."""
    d = riesgo_pais.leer()
    if d is None:
        return None
    return {"fechas": [f"{f:%Y-%m-%d}" for f in d.index], "series": {c: compacta(d[c], 0) for c in d},
            "nombres": {c: n for c, (n, *_) in riesgo_pais.PAISES.items()}, "argentina": riesgo_pais.variaciones(d["argentina"]),
            "comparacion": riesgo_pais.comparar(d)}


def armar_datos(base: pd.DataFrame, rn: pd.DataFrame) -> dict:
    hoy = pd.Timestamp(hoy_ar())
    estimado = estimacion_rin.estimar(base, estimacion_rin.leer_compras(COMPRAS_CSV), hasta=hoy)
    decimales = {**dict.fromkeys([*DOLARES, "banda_inferior", "banda_superior"], 2), **dict.fromkeys(BRECHAS, 4), **dict.fromkeys(TCR, 1),
                 **dict.fromkeys(["reservas_brutas", *NETAS], 1)}
    return {
        "generado": datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).strftime("%Y-%m-%dT%H:%M"),
        "etiquetas": {**DOLARES, **BRECHAS, **TCR, **NETAS, "reservas_brutas": "Reservas Brutas"},
        "kpis": kpis(base, estimado),
        "estimado": estimado,
        "deuda": deuda_nacional.para_tablero(hoy),
        "provincias": deuda_provincial.para_tablero(hoy, base["a3500"]),
        "factores_rin": factores_rin(hoy),
        "riesgo": riesgo(),
        "tabla_dolares": tabla_dolares(base),
        "fechas": [f"{f:%Y-%m-%d}" for f in base.index],
        "series": {c: compacta(base[c], d) for c, d in decimales.items()},
        "bandas": bandas.para_tablero(hoy),
        "waterfall_mes": waterfall_mensual(base),
        "composicion": composicion_netas(rn),
        "notas_netas": list(NOTAS_NETAS.values()),
        "excel": descarga_excel.NOMBRE,
    }


def main() -> None:
    base, rn = leer()
    html = PLANTILLA.read_text(encoding="utf-8")
    if MARCA not in html:
        raise ValueError(f"La plantilla no tiene la marca {MARCA}")
    js = json.dumps(armar_datos(base, rn), ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    DOCS.mkdir(exist_ok=True)
    (DOCS / "index.html").write_text(html.replace(MARCA, js), encoding="utf-8")
    descarga_excel.generar(base, rn, DOCS / descarga_excel.NOMBRE)
    print(f"OK: tablero de {(DOCS / 'index.html').stat().st_size / 1e6:.2f} MB")


if __name__ == "__main__":
    main()
