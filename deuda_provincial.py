"""
Deuda pública provincial. Fuente: Subsecretaría de Coordinación Fiscal Provincial (se baja sola),
argentina.gob.ar/economia/sechacienda/coordinacion-fiscal-provincial/deuda-publica-provincial

  - /bonos-internacionales   PDF "Análisis Bonos Internacionales": servicios por año y provincia, en USD
                             (lo que viene), y condiciones de las emisiones recientes.
  - /evolucion-de-stock      Excel trimestral: stock por provincia y acreedor, en millones de pesos.
  - /evolucion-de-servicios  Excel trimestral: servicios devengados acumulados del año, en millones de pesos.

Los dos Excel incluyen deuda en todas las monedas y no las separan; el calendario en moneda extranjera
sale sólo del PDF, y es anual. Las fechas de pago de cada bono están en bonos_provinciales.py, que se controla
contra ese total anual.
Los pesos se pasan a dólares con el A3500: el stock, al del cierre del trimestre; los servicios, al
promedio de lo que va del año.

    python deuda_provincial.py --bajar            # importa lo que haya cambiado
    python deuda_provincial.py --bajar --forzar   # vuelve a importar todo
Deja data/deuda_provincial.json, que se versiona. La corrida diaria lo lee con para_tablero().
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import logging
import re
import unicodedata
import warnings
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pandas as pd

import bonos_provinciales
from deuda_nacional import WEB, _get

DATA = Path(__file__).parent / "data"
JSON = DATA / "deuda_provincial.json"
RAIZ = "/economia/sechacienda/coordinacion-fiscal-provincial/deuda-publica-provincial"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
PROVINCIAS = ["Buenos Aires", "CABA", "Catamarca", "Chaco", "Chubut", "Córdoba", "Corrientes", "Entre Ríos", "Formosa",
              "Jujuy", "La Pampa", "La Rioja", "Mendoza", "Misiones", "Neuquén", "Río Negro", "Salta", "San Juan",
              "San Luis", "Santa Cruz", "Santa Fe", "Santiago del Estero", "Tierra del Fuego", "Tucumán"]
EN_GRAFICO = 6      # provincias con color propio en el gráfico; el resto va junto


def _plano(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", t).strip()


_CLAVE = {_plano(p): p for p in PROVINCIAS}


def _provincia(texto) -> str | None:
    """'Santa Fé' -> 'Santa Fe'; 'La Rioja (en default)' -> 'La Rioja'; otra cosa -> None"""
    return _CLAVE.get(_plano(re.sub(r"\(.*?\)", "", str(texto or ""))))


def _num(t: str) -> float:
    t = t.strip()
    return 0.0 if t in ("-", "–", "") else float(t.replace(".", "").replace(",", "."))


# ------------------------------------------------------------------ PDF de bonos internacionales
def leer_pdf(contenido: bytes) -> dict:
    from pypdf import PdfReader

    logging.getLogger("pypdf").setLevel(logging.ERROR)       # avisa por los ejes rotados de los gráficos
    lineas = []
    for p in PdfReader(io.BytesIO(contenido)).pages:
        lineas += [x.rstrip() for x in p.extract_text(extraction_mode="layout").splitlines() if x.strip()]
    return {"perfil": _perfil(lineas), "emisiones": _emisiones(lineas)}


def _perfil(lineas: list[str]) -> dict:
    """Tabla "Perfil de vencimientos": columnas año en curso | resto del año | años siguientes | total | stock."""
    ini = next(i for i, x in enumerate(lineas) if x.strip().startswith("Perfil de vencimientos"))
    fin = next(i for i in range(ini, len(lineas)) if lineas[i].strip().startswith("Composición del total"))
    tabla = lineas[ini:fin]
    enc = next(x for x in tabla if "Jurisdicción" in x or len(re.findall(r"\b20\d\d\b", x)) > 6)
    if len(re.findall(r"\b20\d\d\b", enc)) <= 6:
        enc = max(tabla, key=lambda x: len(re.findall(r"\b20\d\d\b", x)))
    anios = [int(a) for a in re.findall(r"(?<![-\d])(20\d\d)(?!\s*\(|-|\d)", enc)]
    anios = [a for a in sorted(set(anios))]
    prov, total = {}, None
    for x in tabla:
        c = re.split(r"\s{2,}", x.strip())
        nums = c[1:]
        if len(nums) != len(anios) + 4 or not all(re.fullmatch(r"[\d.,]+|[-–]", n) for n in nums):
            continue
        v = [_num(n) for n in nums]
        d = {"en_curso": v[0], "anios": v[2:-2], "stock": v[-1], "default": "default" in c[0].lower()}
        if _provincia(c[0]):
            prov[_provincia(c[0])] = d
        elif c[0].lower().startswith("total"):
            total = d
    if total is None or len(prov) < 10:
        raise ValueError(f"no pude leer el perfil de vencimientos ({len(prov)} provincias)")
    for j, a in enumerate([*anios, "stock"]):
        suma = sum((p["stock"] if a == "stock" else p["anios"][j]) for p in prov.values())
        t = total["stock"] if a == "stock" else total["anios"][j]
        if abs(suma - t) > 1.5:
            raise ValueError(f"perfil {a}: las provincias suman {suma:.1f} y el informe dice {t:.1f}")
    return {"anios": anios, "provincias": prov, "total": total}


def _emisiones(lineas: list[str]) -> list[dict]:
    r = re.compile(r"^\s*(?P<prov>\S.*?)\s{2,}(?P<bono>\S.*?)\s{2,}(?P<fecha>[a-z]{3}-\d{2})\s+(?P<anio>20\d\d)\s+(?P<monto>[\d.]+)\s+"
                   r"(?P<cupon>[\d,]+)%\s+(?P<precio>[\d,]+)\s+(?P<tir>[\d,]+)%\s+(?P<vto>[a-z]{3}-\d{2})\s+[\d,]+\s+[\d,]+\s+"
                   r"(?P<vida>[\d,]+)\s+[\d,]+\s+(?P<amort>\S.*)$")
    out = []
    for x in lineas:
        m = r.match(x)
        if m and _provincia(m["prov"]):
            out.append({"provincia": _provincia(m["prov"]), "bono": m["bono"].strip(), "emision": m["fecha"],
                        "monto": _num(m["monto"]), "cupon": _num(m["cupon"]), "tir": _num(m["tir"]),
                        "vencimiento": m["vto"], "amortizacion": re.sub(r"\s+", " ", m["amort"]).strip()})
    if not out:
        raise ValueError("no pude leer las emisiones internacionales")
    return out


# ------------------------------------------------------------------ Excel trimestrales
def _hoja(contenido: bytes) -> list[tuple]:
    if contenido[:4] == b"PK\x03\x04":
        import openpyxl
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            return list(openpyxl.load_workbook(io.BytesIO(contenido), data_only=True, read_only=True).worksheets[0].iter_rows(values_only=True))
    import xlrd
    sh = xlrd.open_workbook(file_contents=contenido).sheet_by_index(0)
    return [tuple(v if v != "" else None for v in sh.row_values(i)) for i in range(sh.nrows)]


def _fecha(filas: list[tuple]) -> pd.Timestamp:
    """'... ACUMULADOS AL 30/06/2026' o '... AL 30 DE JUNIO DE 2026'"""
    for f in filas[:15]:
        t = _plano(" ".join(str(x) for x in f if isinstance(x, str)))
        m = re.search(r"al (\d{1,2})/(\d{1,2})/(\d{4})", t)
        if m:
            return pd.Timestamp(int(m[3]), int(m[2]), int(m[1]))
        m = re.search(r"al (\d{1,2}) de ([a-z]+) (?:de |del )?(\d{4})", t)
        if m and m[2] in MESES:
            return pd.Timestamp(int(m[3]), MESES.index(m[2]) + 1, int(m[1]))
    raise ValueError("no encontré la fecha de la planilla")


def _columnas(filas: list[tuple], primera: str) -> tuple[int, int, list[str]]:
    """(fila de encabezado, columna de la provincia, encabezados) según el rótulo de la columna Total."""
    for i, f in enumerate(filas[:20]):
        h = [_plano(x) for x in f]
        if any(x.startswith("total") for x in h) and any(x.startswith("bonos") for x in h):
            col = next(j for j, x in enumerate(h) if x.startswith(primera))
            return i, col, h
    raise ValueError("no encontré el encabezado de la planilla")


def _n(x) -> float:
    return float(x) if isinstance(x, (int, float)) else 0.0


def leer_stock(contenido: bytes) -> dict:
    filas = _hoja(contenido)
    i, c, h = _columnas(filas, "jurisdiccion")
    busca = lambda *t: [j for j, x in enumerate(h) if any(x.startswith(k) for k in t)]
    grupos = {"total": busca("total"), "bonos": busca("bonos"), "organismos": busca("organismos"), "bancos": busca("bancos"),
              "nacion": busca("gobierno nacional", "fffir", "ffdp"), "otros": busca("deuda consolidada")}
    out, total = {}, None
    for f in filas[i + 1:]:
        d = {k: round(sum(_n(f[j]) for j in js), 1) for k, js in grupos.items()}
        if _provincia(f[c]):
            out[_provincia(f[c])] = d
        elif _plano(f[c]).startswith("total"):
            total = d
    _controlar(out, total, "total", "stock")
    return {"fecha": f"{_fecha(filas):%Y-%m-%d}", "provincias": out}


def leer_servicios(contenido: bytes) -> dict:
    filas = _hoja(contenido)
    i, _, h = _columnas(filas, "total")
    t = next(j for j, x in enumerate(h) if x.startswith("total"))      # Amortización | Interés debajo de cada rótulo
    out, total = {}, None
    for f in filas[i + 1:]:
        d = {"capital": round(_n(f[t]), 1), "interes": round(_n(f[t + 1]), 1)}
        if _provincia(f[t - 1]):
            out[_provincia(f[t - 1])] = d
        elif _plano(f[t - 1]).startswith("total"):
            total = d
    _controlar(out, total, "capital", "servicios")
    return {"fecha": f"{_fecha(filas):%Y-%m-%d}", "provincias": out}


def _controlar(prov: dict, total: dict | None, clave: str, que: str) -> None:
    if len(prov) != 24 or not total:
        raise ValueError(f"{que}: leí {len(prov)} provincias de 24")
    suma = sum(p[clave] for p in prov.values())
    if abs(suma / total[clave] - 1) > 0.001:
        raise ValueError(f"{que}: las provincias suman {suma:,.0f} y el total dice {total[clave]:,.0f}")


# ------------------------------------------------------------------ descarga
def _links(pagina: str, patron: str) -> list[str]:
    html = _get(WEB + RAIZ + pagina).decode("utf-8", "ignore")
    out = [h if h.startswith("http") else WEB + h for h in re.findall(r'href="([^"]+)"', html) if re.search(patron, h, re.I)]
    if not out:
        raise RuntimeError(f"no encontré archivos en {pagina}")
    return list(dict.fromkeys(out))


def _mas_nuevo(pagina: str, leer) -> dict:
    """La página lista primero el año en curso, un archivo por trimestre. Los nombres cambian seguido,
    así que se miran los primeros cuatro y manda la fecha que figura adentro de cada planilla."""
    ok, errores = [], []
    urls = _links(pagina, r"\.xlsx?$")[:4]
    with ThreadPoolExecutor(4) as ex:
        bajadas = [ex.submit(_get, u) for u in urls]
    for u, b in zip(urls, bajadas):
        try:
            ok.append(leer(b.result()) | {"archivo": u.split("/")[-1]})
        except Exception as e:  # noqa: BLE001 — un archivo raro no impide usar los otros
            errores.append(f"{u.split('/')[-1]}: {e}")
    if not ok:
        raise RuntimeError("; ".join(errores))
    return max(ok, key=lambda d: d["fecha"])


def bajar(forzar: bool = False) -> list[str]:
    """Actualiza el JSON con lo que haya cambiado y devuelve qué cambió. Cada fuente es independiente."""
    d = json.loads(JSON.read_text(encoding="utf-8")) if JSON.exists() else {}
    cambios = []
    try:
        u = _links("/bonos-internacionales", r"\.pdf$")[0]
        pdf = _get(u)
        huella = hashlib.sha256(pdf).hexdigest()[:16]
        if forzar or d.get("pdf", {}).get("huella") != huella:
            from pypdf import PdfReader
            creado = str(PdfReader(io.BytesIO(pdf)).metadata.get("/CreationDate", ""))
            nuevo = leer_pdf(pdf)
            antes = {e["bono"] for e in d.get("emisiones", [])}
            d["perfil"], d["emisiones"] = nuevo["perfil"], nuevo["emisiones"]
            d["pdf"] = {"huella": huella, "fecha": f"{creado[2:6]}-{creado[6:8]}-{creado[8:10]}"}
            altas = [e["bono"] for e in d["emisiones"] if e["bono"] not in antes]
            cambios.append("bonos internacionales" + (f" (nuevos: {', '.join(altas)})" if antes and altas else ""))
    except Exception as e:  # noqa: BLE001
        print(f"AVISO deuda provincial, bonos internacionales: {e}")
    for clave, pagina, leer in (("stock", "/evolucion-de-stock", leer_stock), ("servicios", "/evolucion-de-servicios", leer_servicios)):
        try:
            n = _mas_nuevo(pagina, leer)
            if forzar or n["fecha"] > d.get(clave, {}).get("fecha", "") or n["provincias"] != d.get(clave, {}).get("provincias"):
                d[clave] = n
                cambios.append(f"{clave} al {n['fecha']}")
        except Exception as e:  # noqa: BLE001
            print(f"AVISO deuda provincial, {clave}: {e}")
    if cambios:
        JSON.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8", newline="\n")
    if {"perfil", "emisiones"} <= d.keys():
        for x in bonos_provinciales.controlar(d):
            print("AVISO cronogramas provinciales:", x)
    print("Deuda provincial:", "; ".join(cambios) if cambios else "sin novedades")
    return cambios


# ------------------------------------------------------------------ datos para el tablero
def para_tablero(hoy: pd.Timestamp, a3500: pd.Series) -> dict | None:
    if not JSON.exists():
        return None
    d = json.loads(JSON.read_text(encoding="utf-8"))
    if not {"perfil", "emisiones", "stock", "servicios"} <= d.keys():
        return None
    p, anios = d["perfil"]["provincias"], d["perfil"]["anios"]
    visibles = [a for a in anios if a >= hoy.year]
    i0 = anios.index(visibles[0])
    tc = a3500.dropna()
    tc_stock = float(tc.loc[:d["stock"]["fecha"]].iloc[-1])
    f_serv = pd.Timestamp(d["servicios"]["fecha"])
    tc_serv = float(tc.loc[f"{f_serv.year}-01-01":f_serv].mean())
    r = lambda x: round(float(x), 1)

    orden = sorted(p, key=lambda k: -sum(p[k]["anios"][i0:]))
    propias, resto = orden[:EN_GRAFICO], orden[EN_GRAFICO:]
    series = [{"nombre": k, "valores": [r(x) for x in p[k]["anios"][i0:]]} for k in propias]
    series.append({"nombre": "Resto", "valores": [r(sum(p[k]["anios"][j] for k in resto)) for j in range(i0, len(anios))]})
    vence = lambda k, n: r(p[k]["anios"][i0 + n]) if k in p and i0 + n < len(anios) else 0.0
    filas = []
    for k in PROVINCIAS:
        s, v = d["stock"]["provincias"][k], d["servicios"]["provincias"][k]
        filas.append({"provincia": k, "stock": r(s["total"] / tc_stock), "externa": r(p[k]["stock"]) if k in p else 0.0,
                      "v0": vence(k, 0), "v1": vence(k, 1), "servicios": r((v["capital"] + v["interes"]) / tc_serv),
                      "default": bool(p.get(k, {}).get("default"))})
    filas.sort(key=lambda f: -f["stock"])
    calendario, proximo = bonos_provinciales.calendario(hoy), {}
    for f, prov, _, _, _, total in calendario:
        proximo.setdefault(prov, [f, total])
    for f in filas:
        f["proximo"] = proximo.get(f["provincia"])
    t = d["perfil"]["total"]
    return {"anios": visibles, "series": series, "tabla": filas, "emisiones": d["emisiones"][::-1], "calendario": calendario,
            "hoy": f"{hoy:%Y-%m-%d}",
            "total0": r(t["anios"][i0]), "total1": r(t["anios"][i0 + 1]), "stock_externo": r(t["stock"]),
            "stock_total": r(sum(f["stock"] for f in filas)), "mayor": max(p, key=lambda k: p[k]["anios"][i0]),
            "mayor0": r(max(x["anios"][i0] for x in p.values())),
            "f_stock": d["stock"]["fecha"], "f_servicios": d["servicios"]["fecha"], "f_pdf": d["pdf"]["fecha"]}


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--bajar", action="store_true")
    ap.add_argument("--forzar", action="store_true")
    a = ap.parse_args()
    if a.bajar:
        bajar(a.forzar)
    else:
        ap.print_help()
