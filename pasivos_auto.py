"""
Pasivos y activos de reservas que se bajan solos de publicaciones del BCRA (reemplazan la carga manual).

1) Estados resumidos de activos y pasivos (balance SEMANAL), Excel con una hoja por año:
   https://www.bcra.gob.ar/estados-resumidos-activos-pasivos-semanales/
   - organismos = fila "OBLIGACIONES CON ORGANISMOS INTERNACIONALES" / 1000 / fila "Tipo de Cambio"
   - oro        = fila "- Oro (Neto de Previsiones)"                / 1000 / fila "Tipo de Cambio"
   Montos en miles de pesos -> millones de USD. Una columna por semana.

2) Planilla de Reservas Internacionales / Liquidez en moneda extranjera (normas especiales de
   divulgación de datos del FMI), PDF MENSUAL cuyo link cambia todos los meses (temp1026.pdf, ...):
   https://www.bcra.gob.ar/normas-especiales-para-la-divulgacion-de-datos-fmi/
   - fecha     = la que figura arriba a la derecha de la página 1 (dd/mm/aa)
   - stock_deg = página 1, fila "(3) DEG", primer número (millones de USD)
   - repos     = página 2, fila "egresos relacionados con recompras (-)", primer número (columna
                 Total), en positivo. Incluye SEDESA (criterio del Excel desde enero de 2026).
   El PDF sólo trae el último mes: el histórico se va acumulando en pasivos_auto.csv.

Cada valor rige desde su fecha hasta la publicación siguiente (como una fila de la hoja pasivos).
Si una fuente no responde o cambia de formato, se avisa y se sigue con lo ya guardado.

    python pasivos_auto.py      # baja todo, actualiza el CSV y muestra los últimos valores
"""
from __future__ import annotations

import io
import re
import warnings
from datetime import datetime

import pandas as pd
import requests

URL_SEMANAL = ("https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/"
               "estados-resumidos-activos-pasivos-bcra-serie-anual-1998-actualidad.xls")
URL_PAGINA_FMI = "https://www.bcra.gob.ar/normas-especiales-para-la-divulgacion-de-datos-fmi/"
BASE_BCRA = "https://www.bcra.gob.ar"
CABECERA = {"User-Agent": "Mozilla/5.0 (monitor_externo_ARGY)"}
COLUMNAS = ["organismos", "oro", "stock_deg", "repos"]


def _bajar(url: str, timeout: int = 180) -> bytes:
    r = requests.get(url, headers=CABECERA, timeout=timeout)
    r.raise_for_status()
    return r.content


def _num_ar(texto: str) -> float:
    """'-2.521,81' -> -2521.81"""
    return float(texto.replace(".", "").replace(",", "."))


# ------------------------------------------------------------------ balance semanal
def balance_semanal(contenido: bytes | None = None, desde_anio: int = 2024) -> pd.DataFrame:
    """organismos y oro (MM USD) por semana."""
    import xlrd

    contenido = contenido or _bajar(URL_SEMANAL)
    wb = xlrd.open_workbook(file_contents=contenido, on_demand=True)
    partes = []
    for nombre in wb.sheet_names():
        m = re.search(r"semanal\s+(\d{4})", nombre, re.I)
        if not m or int(m.group(1)) < desde_anio:
            continue
        sh = wb.sheet_by_name(nombre)
        etiqueta = [str(sh.cell_value(r, 0)).strip().upper() for r in range(sh.nrows)]

        def fila(cond) -> int:
            for r, e in enumerate(etiqueta):
                if cond(e):
                    return r
            raise ValueError(f"{nombre}: no encontré la fila buscada")

        # fila de fechas: la primera de arriba con la columna A vacía y fechas (números de serie de Excel)
        r_fecha = next(r for r in range(min(12, sh.nrows)) if not etiqueta[r] and sum(
            isinstance(sh.cell_value(r, c), float) and 20000 < sh.cell_value(r, c) < 80000
            for c in range(1, sh.ncols)) > 3)
        try:
            r_org = fila(lambda e: e.startswith("OBLIGACIONES CON ORGANISMOS INTERNACIONALES"))
            r_oro = fila(lambda e: e.startswith("- ORO (NETO DE PREVISIONES)"))
            r_tc = fila(lambda e: e.startswith("TIPO DE CAMBIO"))
        except ValueError as e:   # hojas viejas con otros rótulos: se saltean
            warnings.warn(str(e))
            continue
        for c in range(1, sh.ncols):
            f, org, oro, tc = (sh.cell_value(r, c) for r in (r_fecha, r_org, r_oro, r_tc))
            if not all(isinstance(x, float) for x in (f, tc)) or not tc:
                continue
            partes.append({
                "fecha": pd.Timestamp(xlrd.xldate_as_datetime(f, wb.datemode)).normalize(),
                "organismos": org / 1000 / tc if isinstance(org, float) else None,
                "oro": oro / 1000 / tc if isinstance(oro, float) else None,
            })
    df = pd.DataFrame(partes).drop_duplicates("fecha", keep="last").set_index("fecha").sort_index()
    return df.astype(float)


# ------------------------------------------------------------------ planilla FMI (PDF mensual)
def link_planilla_fmi(html: str | None = None) -> str:
    """El link cambia todos los meses (temp1026.pdf, temp1126.pdf...): se toma de la página."""
    html = html or _bajar(URL_PAGINA_FMI, 60).decode("utf-8", "ignore")
    links = sorted(set(re.findall(r'href="([^"]*?/temp\d+\.pdf)"', html, re.I)))
    if not links:
        raise ValueError("no encontré el link de la planilla (temp*.pdf) en la página del BCRA")
    if len(links) > 1:
        warnings.warn(f"hay más de una planilla en la página: {links}; uso la última")
    link = links[-1]
    return link if link.startswith("http") else BASE_BCRA + link


def planilla_fmi(contenido: bytes | None = None) -> dict:
    """{'fecha', 'stock_deg', 'repos', 'link'} del último mes publicado."""
    from pypdf import PdfReader

    link = None
    if contenido is None:
        link = link_planilla_fmi()
        contenido = _bajar(link, 120)
    pdf = PdfReader(io.BytesIO(contenido))
    pag = [" ".join(p.extract_text(extraction_mode="layout").split()) for p in pdf.pages[:2]]
    num = r"(-?[\d.]+,\d+)"
    m_fecha = re.search(r"final del per[ií]odo\)?\s+(\d{2}/\d{2}/\d{2,4})", pag[0])
    m_deg = re.search(r"\(3\)\s*DEG\s+" + num, pag[0])
    m_rep = re.search(r"egresos relacionados con recompras \(-\)\s+" + num, pag[1])
    if not (m_fecha and m_deg and m_rep):
        raise ValueError("la planilla FMI cambió de formato: no encontré fecha, DEG o recompras")
    fmt = "%d/%m/%y" if len(m_fecha.group(1)) == 8 else "%d/%m/%Y"
    return {"fecha": pd.Timestamp(datetime.strptime(m_fecha.group(1), fmt)),
            "stock_deg": _num_ar(m_deg.group(1)),
            "repos": abs(_num_ar(m_rep.group(1))),
            "link": link}


# ------------------------------------------------------------------ histórico acumulado
def actualizar(csv_path, desde_anio: int = 2024) -> pd.DataFrame:
    """Baja las dos fuentes, las suma al histórico guardado en csv_path y lo devuelve.

    Columnas: organismos, oro (semanal) y stock_deg, repos (mensual), en MM USD.
    """
    from pathlib import Path

    csv_path = Path(csv_path)
    hist = (pd.read_csv(csv_path, index_col="fecha", parse_dates=True) if csv_path.exists()
            else pd.DataFrame(columns=COLUMNAS, index=pd.DatetimeIndex([], name="fecha")))
    hist = hist.reindex(columns=COLUMNAS).astype(float)

    try:
        sem = balance_semanal(desde_anio=desde_anio)
        hist = hist.combine_first(sem) if hist.empty else _pisar(hist, sem)
        print(f"  balance semanal: {len(sem)} semanas, última {sem.index.max():%d/%m/%Y}")
    except Exception as e:  # noqa: BLE001 — una fuente caída no frena la corrida
        warnings.warn(f"No se pudo leer el balance semanal del BCRA: {e}")
    try:
        p = planilla_fmi()
        fila = pd.DataFrame({"stock_deg": [p["stock_deg"]], "repos": [p["repos"]]},
                            index=pd.DatetimeIndex([p["fecha"]], name="fecha"))
        hist = _pisar(hist, fila)
        print(f"  planilla FMI al {p['fecha']:%d/%m/%Y}: DEG {p['stock_deg']:,.2f} · REPOs+SEDESA {p['repos']:,.2f}")
    except Exception as e:  # noqa: BLE001
        warnings.warn(f"No se pudo leer la planilla FMI del BCRA: {e}")

    hist.index.name = "fecha"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    hist.sort_index().to_csv(csv_path, float_format="%.4f")
    return hist.sort_index()


def _pisar(hist: pd.DataFrame, nuevo: pd.DataFrame) -> pd.DataFrame:
    """Los valores nuevos reemplazan a los guardados en las mismas fechas y columnas."""
    out = hist.reindex(hist.index.union(nuevo.index))
    for c in nuevo.columns:
        v = nuevo[c].dropna()
        out.loc[v.index, c] = v
    return out


if __name__ == "__main__":
    import tempfile
    from pathlib import Path

    destino = Path(tempfile.gettempdir()) / "pasivos_auto_prueba.csv"
    h = actualizar(destino)
    print(h.dropna(how="all").tail(8).round(2))
