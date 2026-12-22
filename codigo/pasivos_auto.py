"""Pasivos y oro de las reservas que publica el BCRA: balance semanal y planilla mensual de liquidez."""
from __future__ import annotations

import io
import re
import warnings
from pathlib import Path

import pandas as pd

from comun import enlaces, pedir

BALANCE = ("https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/"
           "estados-resumidos-activos-pasivos-bcra-serie-anual-1998-actualidad.xls")
PLANILLA = "https://www.bcra.gob.ar/normas-especiales-para-la-divulgacion-de-datos-fmi/"
COLUMNAS = ["organismos", "oro", "stock_deg", "repos"]


def _num_ar(texto: str) -> float:
    """'-2.521,81' -> -2521.81"""
    return float(texto.replace(".", "").replace(",", "."))


# ------------------------------------------------------------------ balance semanal
def balance_semanal(desde_anio: int = 2024) -> pd.DataFrame:
    """organismos y oro (MM USD) por semana."""
    import xlrd

    wb = xlrd.open_workbook(file_contents=pedir(BALANCE, timeout=180).content, on_demand=True)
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
def planilla_fmi() -> pd.DataFrame:
    """Stock de DEG y REPOs (con SEDESA) del último mes publicado. El link cambia todos los meses."""
    from pypdf import PdfReader

    contenido = pedir(max(enlaces(PLANILLA, r"(?i)/temp\d+\.pdf$")), timeout=120).content
    pdf = PdfReader(io.BytesIO(contenido))
    pag = [" ".join(p.extract_text(extraction_mode="layout").split()) for p in pdf.pages[:2]]
    num = r"(-?[\d.]+,\d+)"
    m_fecha = re.search(r"final del per[ií]odo\)?\s+(\d{2}/\d{2}/\d{2,4})", pag[0])
    m_deg = re.search(r"\(3\)\s*DEG\s+" + num, pag[0])
    m_rep = re.search(r"egresos relacionados con recompras \(-\)\s+" + num, pag[1])
    if not (m_fecha and m_deg and m_rep):
        raise ValueError("la planilla FMI cambió de formato: no encontré fecha, DEG o recompras")
    fecha = pd.to_datetime(m_fecha.group(1), format="%d/%m/%y" if len(m_fecha.group(1)) == 8 else "%d/%m/%Y")
    return pd.DataFrame({"stock_deg": _num_ar(m_deg.group(1)), "repos": abs(_num_ar(m_rep.group(1)))}, index=[fecha])


# ------------------------------------------------------------------ histórico acumulado
def actualizar(csv: Path) -> pd.DataFrame:
    """Suma lo último publicado al histórico guardado. Si una fuente falla, avisa y sigue con lo que hay."""
    hist = pd.read_csv(csv, index_col="fecha", parse_dates=True) if csv.exists() else pd.DataFrame(index=pd.DatetimeIndex([]))
    hist = hist.reindex(columns=COLUMNAS).astype(float)
    for nombre, leer in (("el balance semanal", balance_semanal), ("la planilla mensual", planilla_fmi)):
        try:
            hist = leer().combine_first(hist)
        except Exception as e:  # noqa: BLE001
            print(f"AVISO: no se pudo leer {nombre} del BCRA: {e}")
    hist = hist[COLUMNAS].sort_index().rename_axis("fecha")
    hist.to_csv(csv, float_format="%.4f")
    return hist
