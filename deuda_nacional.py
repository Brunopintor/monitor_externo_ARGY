"""
Deuda de la Administración Central pagadera en moneda extranjera: vencimientos futuros y pagos pasados.

Fuentes (Secretaría de Finanzas), que se bajan solas de su web:
  - Base SIGADE TRIMESTRAL (.zip con un .mdb de Access): vencimientos por instrumento y día, desde
    el día siguiente al corte. -> FUTURO.  argentina.gob.ar/economia/finanzas/datos-trimestrales-de-la-deuda
  - Boletín MENSUAL (.xlsx): hoja A.5, pagos por mes desde 2019 -> PASADO; hoja A.4, deuda nueva
    posterior al corte de la base.  argentina.gob.ar/economia/finanzas/datos-mensuales

    python deuda_nacional.py --pendiente    # dice qué hay nuevo ("base", "boletin"), sin importar
    python deuda_nacional.py --bajar        # importa sólo lo nuevo
    python deuda_nacional.py --bajar --forzar          # reimporta lo último aunque ya esté
    python deuda_nacional.py --mdb X.mdb --boletin Y.xlsx   # desde archivos propios

La base se lee con el driver de Access en Windows y con mdbtools en Linux (GitHub Actions).
Deja data/deuda_vencimientos.csv, data/deuda_pagos.csv y data/deuda_meta.json, que se versionan.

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
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
import requests

DATA = Path(__file__).parent / "data"
VENC, PAGOS, META = DATA / "deuda_vencimientos.csv", DATA / "deuda_pagos.csv", DATA / "deuda_meta.json"
WEB = "https://www.argentina.gob.ar"
PAGINAS_BASE = ["/economia/finanzas/datos-trimestrales-de-la-deuda"]
PAGINAS_BOLETIN = ["/economia/finanzas/datos-mensuales", "/economia/finanzas/datos-mensuales-de-la-deuda"]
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


# ------------------------------------------------------------------ descarga
def _get(url: str, timeout: int = 60) -> bytes:
    r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=timeout)
    r.raise_for_status()
    return r.content


def _links(paginas: list[str], patron: str) -> list[str]:
    """Links de las páginas que cumplen el patrón. Una página caída no impide usar las otras."""
    out, error = [], None
    for p in paginas:
        try:
            html = _get(WEB + p).decode("utf-8", "ignore")
        except requests.RequestException as e:
            error = e
            continue
        out += [h if h.startswith("http") else WEB + h for h in re.findall(r'href="([^"]+)"', html) if re.search(patron, h)]
    if not out:
        raise RuntimeError(f"no encontré links en {paginas}" + (f" ({error})" if error else ""))
    return out


def ultima_base() -> tuple[pd.Timestamp, str]:
    """(corte, url). El nombre trae la fecha como AAAA-DD-MM: ..._basesigade_2026-30-06.zip"""
    patron = r"basesigade[_-](\d{4})-(\d{2})-(\d{2})\.zip$"
    c = []
    for u in _links(PAGINAS_BASE, patron):
        a, d, m = map(int, re.search(patron, u).groups())
        c.append((pd.Timestamp(a, m, d), u))
    return max(c)


def ultimo_boletin() -> tuple[pd.Timestamp, str]:
    """(mes, url): boletin_mensual_30_11_2026.xlsx"""
    patron = r"boletin_mensual_(\d{2})_(\d{2})_(\d{4})\.xlsx$"
    c = []
    for u in _links(PAGINAS_BOLETIN, patron):
        d, m, a = map(int, re.search(patron, u).groups())
        c.append((pd.Timestamp(a, m, d), u))
    f, u = max(c)
    # hay páginas que enlazan a back.argentina.gob.ar, que no deja bajar
    return f, u.replace("https://back.argentina.gob.ar", WEB)


def pendientes(forzar: bool = False) -> dict:
    """Lo publicado que es más nuevo que lo importado: {"base": (fecha, url), "boletin": (fecha, url)}"""
    meta = json.loads(META.read_text(encoding="utf-8")) if META.exists() else {}
    out = {}
    for clave, buscar, tengo in (("base", ultima_base, meta.get("corte", "")), ("boletin", ultimo_boletin, meta.get("boletin", ""))):
        f, u = buscar()
        if forzar or f"{f:%Y-%m}" > tengo[:7]:
            out[clave] = (f, u)
    return out


# ------------------------------------------------------------------ importación
def _leer_access(mdb: Path, tabla: str) -> pd.DataFrame:
    if sys.platform != "win32":
        if not shutil.which("mdb-export"):
            raise RuntimeError("falta mdbtools (sudo apt-get install mdbtools)")
        r = subprocess.run(["mdb-export", "-D", "%Y-%m-%d", "-T", "%Y-%m-%d", str(mdb), tabla], capture_output=True, check=True)
        d = pd.read_csv(io.BytesIO(r.stdout), encoding="utf-8")
        for c in d.columns:
            if c.startswith("Fecha"):
                d[c] = pd.to_datetime(d[c])
        return d

    import win32com.client as w

    con = w.Dispatch("ADODB.Connection")
    con.Open("Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=" + str(mdb) + ";ReadOnly=1;")
    try:
        rs = w.Dispatch("ADODB.Recordset")
        rs.Open(f"SELECT * FROM [{tabla}]", con, 0, 1)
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


def _guardar_meta(**k) -> dict:
    meta = json.loads(META.read_text(encoding="utf-8")) if META.exists() else {}
    meta.update(k)
    meta.pop("nota", None)      # versión anterior: texto cargado a mano
    META.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
    return meta


def importar_base(mdb: Path) -> None:
    with tempfile.TemporaryDirectory() as tmp:          # copia: Access deja un archivo de bloqueo al lado
        copia = Path(tmp) / "sigade.mdb"
        shutil.copy(mdb, copia)
        v = _leer_access(copia, "Vencimientos de la Deuda en Situación de Pago Normal")
        tc = _leer_access(copia, "Tipos de Cambio")
    v = v.rename(columns={"BOLETIN": "tipo", "Nombre de la Operación": "instrumento", "Moneda de Origen": "moneda",
                          "Fecha de Servicio": "fecha", "Principal en Dólares": "capital",
                          "Interes en Dólares": "interes"})
    v = v[~v["moneda"].isin(PAGAN_EN_PESOS)].copy()
    v["instrumento"] = v["instrumento"].str.strip()
    for c in ("capital", "interes"):
        v[c] = v[c].astype(float).fillna(0) / 1e6
    v["clase"] = [clasificar(t, o) for t, o in zip(v["tipo"], v["instrumento"])]
    v = v.groupby(["fecha", "clase", "tipo", "instrumento", "moneda"], as_index=False)[["capital", "interes"]].sum()
    v = v[(v["capital"] + v["interes"]) > 0]
    corte = pd.Timestamp(tc["Fecha"].max())
    if len(v) < 5000 or v["fecha"].min() <= corte or not 1e5 < v["capital"].sum() < 6e5:
        raise ValueError(f"La base no parece correcta: {len(v)} pagos, {v['capital'].sum():,.0f} MM de capital, corte {corte:%d/%m/%Y}")
    v.to_csv(VENC, index=False, float_format="%.4f", date_format="%Y-%m-%d", lineterminator="\n")
    _guardar_meta(corte=f"{corte:%Y-%m-%d}")
    print(f"OK base: {len(v)} vencimientos, corte {corte:%d/%m/%Y}")


def importar_boletin(xlsx: Path) -> None:
    p = _pagos_boletin(xlsx)
    p.to_csv(PAGOS, float_format="%.3f", date_format="%Y-%m-%d", lineterminator="\n")
    meta = _guardar_meta(boletin=f"{p.index.max():%Y-%m}")
    n = deuda_nueva(xlsx, pd.Timestamp(meta["corte"])) if meta.get("corte") else 0.0
    _guardar_meta(nueva=round(n))
    print(f"OK boletín: pagos hasta {p.index.max():%m/%Y}; deuda nueva posterior a la base: {n:,.0f} MM")


def deuda_nueva(xlsx: Path, corte: pd.Timestamp) -> float:
    """Préstamos y bonos en moneda extranjera tomados después del corte de la base (hoja A.4, MM USD)."""
    import openpyxl

    filas = list(openpyxl.load_workbook(io.BytesIO(xlsx.read_bytes()), read_only=True, data_only=True)["A.4"].iter_rows(values_only=True))
    enc = next(r for r in filas if sum(hasattr(c, "year") for c in r) > 12)
    abrev = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]

    def mes(c):                                  # los meses preliminares vienen como texto: "jul-26 (*)"
        if hasattr(c, "year"):
            return pd.Timestamp(c.year, c.month, 1)
        m = re.match(r"([a-z]{3})\w*-(\d{2})\b", str(c or "").strip().lower())
        return pd.Timestamp(2000 + int(m.group(2)), abrev.index(m.group(1)) + 1, 1) if m and m.group(1) in abrev else None
    cols = [j for j, c in enumerate(enc) if mes(c) is not None and mes(c) > corte]
    texto = lambda r: " ".join(str(x).strip() for x in r[:4] if isinstance(x, str))
    ini = next(k for k, r in enumerate(filas) if texto(r).startswith("1 - Financiamiento"))
    fin = next(k for k, r in enumerate(filas) if texto(r).startswith("2 - Amortizaciones"))
    total = 0.0
    for r in filas[ini + 1:fin]:
        t = texto(r).upper()
        # BONTE/U$S sin cupón es dólar linked (se paga en pesos): sólo cuentan los que tienen tasa o los "BONO ..."
        bono = ("U$S" in t or "/EUR/" in t) and ("%" in t or t.startswith("BONO ")) and not t.startswith("LET")
        if bono or t in ("PRÉSTAMOS ORGANISMOS INTERNACIONALES", "PRÉSTAMOS BILATERALES", "OTROS PRÉSTAMOS"):
            total += sum(r[j] for j in cols if isinstance(r[j], (int, float)))
    return total


def bajar(forzar: bool = False) -> None:
    nuevo = pendientes(forzar)
    if not nuevo:
        print("Deuda: no hay base ni boletín nuevos.")
        return
    with tempfile.TemporaryDirectory() as tmp:
        if "base" in nuevo:
            f, u = nuevo["base"]
            z = zipfile.ZipFile(io.BytesIO(_get(u, 180)))
            mdb = Path(tmp) / "base.mdb"
            mdb.write_bytes(z.read(next(n for n in z.namelist() if n.lower().endswith((".mdb", ".accdb")))))
            importar_base(mdb)
        # si cambió la base hay que recalcular la deuda nueva: se vuelve a leer el último boletín
        f, u = nuevo.get("boletin") or ultimo_boletin()
        xlsx = Path(tmp) / "boletin.xlsx"
        xlsx.write_bytes(_get(u, 120))
        importar_boletin(xlsx)
    control(pd.read_csv(VENC, parse_dates=["fecha"]), pd.read_csv(PAGOS, parse_dates=["mes"], index_col="mes"))


def _pagos_boletin(xlsx: Path) -> pd.DataFrame:
    """Hoja A.5: capital e interés pagados por mes en moneda extranjera (MM USD)."""
    import openpyxl

    filas = list(openpyxl.load_workbook(io.BytesIO(xlsx.read_bytes()), read_only=True, data_only=True)["A.5"].iter_rows(values_only=True))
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

    return {"corte": meta["corte"], "boletin": meta["boletin"], "nueva": meta.get("nueva", 0), "hoy": f"{hoy:%Y-%m-%d}", "clases": CLASES,
            "d30": ventana(hoy + pd.Timedelta(days=30)), "d90": ventana(hoy + pd.Timedelta(days=90)),
            "m12": ventana(un_anio), "grande": grande, "mensual": bloque(pm, [f"{m:%Y-%m}" for m in meses]),
            "anual": bloque(pa, [str(a) for a in anios]), "hist": hist, "tabla": tabla}



NOMBRE_CORTO = {"bonos": "Bonos", "fmi": "FMI", "organismos": "Otros organismos", "bilaterales": "Bilaterales y bancos"}


def proximos_pagos(hoy: pd.Timestamp, minimo: float = 300, cuantos: int = 3) -> list[dict]:
    """Los próximos pagos grandes, para el Resumen: suma por acreedor y mes, desde `minimo` MM USD.
    Si casi todo cae en un día muestra ese día; si no, el mes. Sin deuda con el BCRA y el sector público."""
    if not VENC.exists():
        return []
    v = pd.read_csv(VENC, parse_dates=["fecha"])
    v = v[(v["fecha"] >= hoy) & v["clase"].isin(NOMBRE_CORTO)]
    v = v.assign(total=v["capital"] + v["interes"], mes=v["fecha"].dt.to_period("M"))
    out = []
    for (mes, clase), g in v.groupby(["mes", "clase"]):
        total, dias = g["total"].sum(), g.groupby("fecha")["total"].sum()
        if total < minimo:
            continue
        un_dia = dias.max() >= 0.9 * total
        if un_dia:
            total, g = dias.max(), g[g["fecha"] == dias.idxmax()]
        etiqueta = NOMBRE_CORTO[clase]
        if clase == "bonos":
            nombres = pd.Series([nombre(t, o) for t, o in zip(g["tipo"], g["instrumento"])], index=g.index)
            if g.loc[nombres.str.startswith(("Bonar", "Global")), "total"].sum() >= 0.9 * g["total"].sum():
                etiqueta = "Bonares y Globales"
        f = dias.idxmax() if un_dia else mes.to_timestamp()
        out.append({"fecha": f"{f:%Y-%m-%d}", "dia": bool(un_dia), "ambito": "nacional", "nombre": etiqueta, "total": round(float(total), 1)})
    return sorted(out, key=lambda x: x["fecha"])[:cuantos]


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--bajar", action="store_true", help="baja e importa lo que haya de nuevo")
    ap.add_argument("--forzar", action="store_true", help="con --bajar o --pendiente: aunque ya esté importado")
    ap.add_argument("--pendiente", action="store_true", help="sólo informa qué hay nuevo")
    ap.add_argument("--mdb", type=Path)
    ap.add_argument("--boletin", type=Path)
    a = ap.parse_args()
    if a.pendiente:
        print(" ".join(pendientes(a.forzar)))
    elif a.bajar:
        bajar(a.forzar)
    elif a.mdb or a.boletin:
        if a.mdb:
            importar_base(a.mdb)
        if a.boletin:
            importar_boletin(a.boletin)
    else:
        ap.print_help()
