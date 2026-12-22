"""
Deuda de la Administración Central pagadera en moneda extranjera: vencimientos futuros y pagos pasados.

Fuentes (Secretaría de Finanzas; las pasa Bruno):
  - Base SIGADE trimestral (.mdb de Access, "Sin cod 2003-Para el Sitio basesigade AAAA-DD-MM"):
    tabla de vencimientos por instrumento y día, desde el día siguiente al corte. -> FUTURO
  - Boletín mensual (.xlsx), hoja A.5: pagos efectivos por mes desde 2019, por moneda de pago. -> PASADO

Uso, cada vez que haya archivos nuevos (sólo en Windows: usa el driver de Access):
    python deuda_nacional.py --mdb "ruta.mdb" --boletin "ruta.xlsx"
Deja data/deuda_vencimientos.csv, data/deuda_pagos.csv y data/deuda_meta.json, que se versionan.
La corrida diaria (Linux) sólo lee esos archivos con para_tablero().

Criterios:
  - "En moneda extranjera" es por MONEDA DE PAGO. Quedan afuera pesos (ARP), CER (UCP) y dólar
    linked (DLK), que se pagan en pesos.
  - Montos en millones de USD, al tipo de cambio de la fecha de corte de la base.
  - Avales y letras en garantía son contingentes (se pagan sólo si se ejecutan): van en una clase
    aparte y no entran en los totales.
  - La base no incluye deuda tomada después de la fecha de corte.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import tempfile
from pathlib import Path

import pandas as pd

DATA = Path(__file__).parent / "data"
VENC, PAGOS, META = DATA / "deuda_vencimientos.csv", DATA / "deuda_pagos.csv", DATA / "deuda_meta.json"
PAGAN_EN_PESOS = {"ARP", "UCP", "DLK"}

# clase -> etiqueta. El orden es el del apilado y fija el color en el tablero.
CLASES = {
    "bonos": "Bonos",
    "fmi": "FMI",
    "organismos": "Otros organismos internacionales",
    "bilaterales": "Bilaterales, Club de París y bancos",
    "intra": "BCRA y sector público",
    "contingente": "Avales y garantías",
}
CONTINGENTE = "contingente"
TIPO_A_CLASE = {
    "BONOS": "bonos", "FMI": "fmi",
    "BID": "organismos", "BIRF": "organismos", "CAF": "organismos", "BCIE": "organismos", "BEI": "organismos",
    "FONPLATA": "organismos", "OFID": "organismos", "FIDA": "organismos",
    "BILATERALES": "bilaterales", "CLUB DE PARIS": "bilaterales", "BANCA": "bilaterales",
    "LETRAS DEL TESORO": "intra", "AVALES": CONTINGENTE, "LETRAS EN GARANTÍA": CONTINGENTE,
}
NOMBRE_TIPO = {"CLUB DE PARIS": "Club de París", "BILATERALES": "Préstamos bilaterales", "BANCA": "Bancos",
               "BIRF": "Banco Mundial (BIRF)", "AVALES": "Avales", "LETRAS EN GARANTÍA": "Letras en garantía"}


# ------------------------------------------------------------------ importación (Windows)
def _leer_access(mdb: Path, sql: str) -> pd.DataFrame:
    import win32com.client as w

    con = w.Dispatch("ADODB.Connection")
    con.Open("Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=" + str(mdb) + ";ReadOnly=1;")
    try:
        rs = w.Dispatch("ADODB.Recordset")
        rs.Open(sql, con, 0, 1)
        cols = [rs.Fields(i).Name for i in range(rs.Fields.Count)]
        datos = rs.GetRows()
        rs.Close()
    finally:
        con.Close()
    limpio = lambda x: pd.Timestamp(x.year, x.month, x.day) if hasattr(x, "year") else x
    return pd.DataFrame({c: [limpio(x) for x in datos[i]] for i, c in enumerate(cols)})


def clasificar(tipo: str, op: str) -> str:
    if tipo == "BONOS" and op.startswith("LETRA/") and "BCRA" in op:
        return "intra"                       # letras intransferibles en poder del BCRA
    if tipo not in TIPO_A_CLASE:
        raise ValueError(f"Tipo de deuda nuevo en la base: {tipo!r}. Agregarlo a TIPO_A_CLASE.")
    return TIPO_A_CLASE[tipo]


def importar(mdb: Path, boletin: Path, nota: str = "") -> None:
    with tempfile.TemporaryDirectory() as tmp:          # copia: Access deja un archivo de bloqueo al lado
        copia = Path(tmp) / "sigade.mdb"
        shutil.copy(mdb, copia)
        v = _leer_access(copia, "SELECT * FROM [Vencimientos de la Deuda en Situación de Pago Normal]")
        tc = _leer_access(copia, "SELECT * FROM [Tipos de Cambio]")
    v = v.rename(columns={"BOLETIN": "tipo", "Nombre de la Operación": "instrumento", "Moneda de Origen": "moneda",
                          "Fecha de Servicio": "fecha", "Principal en Dólares": "capital",
                          "Interes en Dólares": "interes"})
    v = v[~v["moneda"].isin(PAGAN_EN_PESOS)].copy()
    v["instrumento"] = v["instrumento"].str.strip()
    for c in ("capital", "interes"):
        v[c] = v[c].astype(float).fillna(0) / 1e6
    v["clase"] = [clasificar(t, o) for t, o in zip(v["tipo"], v["instrumento"])]
    v = (v.groupby(["fecha", "clase", "tipo", "instrumento", "moneda"], as_index=False)[["capital", "interes"]].sum())
    v = v[(v["capital"] + v["interes"]) > 0]
    v.to_csv(VENC, index=False, float_format="%.4f", date_format="%Y-%m-%d")

    p = _pagos_boletin(boletin)
    p.to_csv(PAGOS, float_format="%.3f", date_format="%Y-%m-%d")
    corte = pd.Timestamp(tc["Fecha"].max())
    META.write_text(json.dumps({"corte": f"{corte:%Y-%m-%d}", "boletin": f"{p.index.max():%Y-%m}", "nota": nota},
                               ensure_ascii=False), encoding="utf-8")
    print(f"OK: {len(v)} vencimientos (corte {corte:%d/%m/%Y}) y {len(p)} meses de pagos (hasta {p.index.max():%m/%Y})")
    control(v, p)


def _pagos_boletin(xlsx: Path) -> pd.DataFrame:
    """Hoja A.5: capital e interés pagados por mes en moneda extranjera (MM USD)."""
    import openpyxl

    filas = list(openpyxl.load_workbook(xlsx, read_only=True, data_only=True)["A.5"].iter_rows(values_only=True))
    fechas = next(r for r in filas if sum(hasattr(c, "year") for c in r) > 12)
    cols = [j for j, c in enumerate(fechas) if hasattr(c, "year")]
    texto = lambda r: " ".join(str(x).strip() for x in r if isinstance(x, str)).upper()
    i = next(k for k, r in enumerate(filas) if "MONEDA EXTRANJERA" in texto(r))
    if not (texto(filas[i + 1]).startswith("CAPITAL") and texto(filas[i + 2]).startswith("INTER")):
        raise ValueError("La hoja A.5 del boletín cambió de formato")
    df = pd.DataFrame({"capital": [filas[i + 1][j] for j in cols], "interes": [filas[i + 2][j] for j in cols]},
                      index=pd.DatetimeIndex([pd.Timestamp(fechas[j]) for j in cols], name="mes"))
    return df.apply(pd.to_numeric, errors="coerce").dropna(how="all").fillna(0)


def control(v: pd.DataFrame, p: pd.DataFrame) -> None:
    """Lo proyectado por la base contra lo pagado, en los meses en que se superponen."""
    x = v[v["clase"] != CONTINGENTE]
    m = x.assign(t=x["capital"] + x["interes"]).groupby(x["fecha"].dt.to_period("M").dt.to_timestamp())["t"].sum()
    c = pd.DataFrame({"proyectado": m, "pagado": p["capital"] + p["interes"]}).dropna()
    c["dif"] = c["pagado"] - c["proyectado"]
    print("Control, proyectado contra pagado (MM USD):\n" + c.round(0).to_string())


# ------------------------------------------------------------------ datos para el tablero
# Bonos del canje 2020: ley local (AL/AE) y ley extranjera (GD), como se los conoce en el mercado
_CANJE = {"29": ("AL29", "GD29"), "30": ("AL30", "GD30"), "35": ("AL35", "GD35"), "38": ("AE38", "GD38"),
          "41": ("AL41", "GD41"), "46": ("", "GD46")}


def nombre(tipo: str, op: str) -> str:
    m = re.match(r"BONO (R\.A\.|GLOBAL)/(U\$S|EUR)/.*/9-[17]-(\d{2})$", op)
    if m:
        local, anio = m.group(1) == "R.A.", m.group(3)
        if m.group(2) == "EUR":
            return f"Global 20{anio} en euros"
        ticker = _CANJE.get(anio, ("", ""))[0 if local else 1]
        return f"{'Bonar' if local else 'Global'} 20{anio}" + (f" ({ticker})" if ticker else "")
    m = re.match(r"(BONAR|BONTE)/U\$S/([\d,]+%)/\d+-\d+-(\d{4})$", op)
    if m:
        return f"{m.group(1).capitalize()} {m.group(3)} {m.group(2)}"
    if "BCRA" in op and op.startswith("LETRA/"):
        return "Letras del BCRA"
    if "INTRA SP" in op:
        return "Letra intra sector público"
    if tipo == "BONOS":
        return op.replace("/", " ")
    return NOMBRE_TIPO.get(tipo, tipo)


def para_tablero(hoy: pd.Timestamp) -> dict | None:
    """Datos de la pestaña Deuda. None si todavía no se importó la base."""
    if not (VENC.exists() and PAGOS.exists() and META.exists()):
        return None
    v = pd.read_csv(VENC, parse_dates=["fecha"])
    p = pd.read_csv(PAGOS, parse_dates=["mes"], index_col="mes")
    meta = json.loads(META.read_text(encoding="utf-8"))
    v["total"] = v["capital"] + v["interes"]
    firme = v[v["clase"] != CONTINGENTE]
    r1 = lambda x: round(float(x), 1)

    # --- boxes: lo que vence desde hoy
    def ventana(hasta):
        x = firme[(firme["fecha"] >= hoy) & (firme["fecha"] <= hasta)]
        return {"total": r1(x["total"].sum()), "capital": r1(x["capital"].sum()), "interes": r1(x["interes"].sum()),
                "intra": r1(x.loc[x["clase"] == "intra", "total"].sum()), "hasta": f"{hasta:%Y-%m-%d}"}
    un_anio = hoy + pd.DateOffset(months=12)
    por_dia = firme[(firme["fecha"] >= hoy) & (firme["fecha"] <= un_anio)].groupby("fecha")["total"].sum()
    grande = None
    if len(por_dia):
        f = por_dia.index[por_dia >= 1000].min() if (por_dia >= 1000).any() else por_dia.idxmax()
        clase = firme[firme["fecha"] == f].groupby("clase")["total"].sum().idxmax()
        grande = {"fecha": f"{f:%Y-%m-%d}", "total": r1(por_dia[f]), "clase": CLASES[clase]}

    # --- por acreedor: 24 meses desde el mes en curso, y por año
    mes0 = hoy.to_period("M").to_timestamp()
    meses = pd.date_range(mes0, periods=24, freq="MS")
    pm = (v.assign(k=v["fecha"].dt.to_period("M").dt.to_timestamp())
          .pivot_table(index="k", columns="clase", values="total", aggfunc="sum")
          .reindex(index=meses, columns=list(CLASES)).fillna(0))
    anios = range(hoy.year + 1, hoy.year + 21)          # años completos
    pa = (v.pivot_table(index=v["fecha"].dt.year, columns="clase", values="total", aggfunc="sum")
          .reindex(index=anios, columns=list(CLASES)).fillna(0))
    bloque = lambda t, ejes: {"ejes": ejes, **{c: [r1(x) for x in t[c]] for c in CLASES}}

    # --- pagos pasados (boletín) y próximos 24 meses (base), capital e interés
    ult = p.index.max()
    fut = (firme.assign(k=firme["fecha"].dt.to_period("M").dt.to_timestamp()).groupby("k")[["capital", "interes"]].sum())
    fut = fut[(fut.index > ult) & (fut.index <= meses[-1])]
    hist = {"meses": [f"{m:%Y-%m}" for m in [*p.index, *fut.index]], "n_pagados": len(p),
            "capital": [r1(x) for x in [*p["capital"], *fut["capital"]]],
            "interes": [r1(x) for x in [*p["interes"], *fut["interes"]]]}

    # --- tabla: bonos por instrumento; préstamos agrupados por acreedor y día
    x = firme[(firme["fecha"] >= hoy) & (firme["fecha"] <= un_anio)].copy()
    x["nombre"] = [nombre(t, o) for t, o in zip(x["tipo"], x["instrumento"])]
    g = x.groupby(["fecha", "nombre", "clase"], as_index=False)[["capital", "interes", "total"]].sum()
    g = g[g["total"] >= 1].sort_values(["fecha", "total"], ascending=[True, False])
    tabla = [[f"{f:%Y-%m-%d}", n, c, r1(k), r1(i), r1(t)] for f, n, c, k, i, t in g.itertuples(index=False)]

    return {"corte": meta["corte"], "boletin": meta["boletin"], "nota": meta.get("nota", ""), "hoy": f"{hoy:%Y-%m-%d}", "clases": CLASES,
            "d30": ventana(hoy + pd.Timedelta(days=30)), "d90": ventana(hoy + pd.Timedelta(days=90)),
            "m12": ventana(un_anio), "grande": grande, "mensual": bloque(pm, [f"{m:%Y-%m}" for m in meses]),
            "anual": bloque(pa, [str(a) for a in anios]), "hist": hist, "tabla": tabla}


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--mdb", required=True, type=Path)
    ap.add_argument("--boletin", required=True, type=Path)
    ap.add_argument("--nota", default="", help="deuda posterior al corte que la base no incluye (va bajo el gráfico)")
    a = ap.parse_args()
    importar(a.mdb, a.boletin, a.nota)
