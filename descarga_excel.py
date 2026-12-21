"""
Planilla de descarga del tablero: docs/monitor_externo_ARGY.xlsx (botón "Excel" del tablero).

Dos hojas, Dólares y Reservas, con el formato de una base de series:
    fila 1: nombre de la variable · fila 2: unidad y fuente · desde la fila 3: datos
    columna A: fecha · una serie por columna

Se arma en cada corrida desde data/ (no llama a ninguna API). No se versiona en git
(está en .gitignore): el workflow la genera y la publica junto con el tablero.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NOMBRE = "monitor_externo_ARGY.xlsx"
FUENTE_LETRA = "Aptos"

ARS, PCT, MM, MM1, IDX, BRL = "#,##0.00", "0.0%", "#,##0", "#,##0.0", "0.00", "0.0000"

# (columna en data/, nombre, unidad, fuente, formato)
# Reservas: sólo brutas y RIN. A propósito NO se publican los componentes del cálculo de las netas
# (pasivos, BOPREAL, encajes, etc.) ni los factores de variación (decisión de Bruno, 02/12/2026).
HOJA_DOLARES = [
    ("a3500", "Oficial mayorista (A3500)", "$ por USD", "BCRA", ARS),
    ("oficial_minorista", "Oficial minorista (promedio vendedor)", "$ por USD", "BCRA", ARS),
    ("minorista_compra", "Oficial minorista comprador (B 9791)", "$ por USD", "BCRA", "#,##0.000"),
    ("minorista_venta", "Oficial minorista vendedor (B 9791)", "$ por USD", "BCRA", "#,##0.000"),
    ("mep_venta", "MEP (venta)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
    ("ccl_venta", "CCL (venta)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
    ("blue_venta", "Blue (venta)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
    ("tarjeta_venta", "Tarjeta (venta)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
    ("cripto_venta", "Cripto (venta)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
    ("banda_inferior", "Banda cambiaria: piso", "$ por USD", "BCRA", ARS),
    ("banda_superior", "Banda cambiaria: techo", "$ por USD", "BCRA", ARS),
    ("brecha_mep", "Brecha MEP", "% sobre el A3500", "Cálculo propio", PCT),
    ("brecha_ccl", "Brecha CCL", "% sobre el A3500", "Cálculo propio", PCT),
    ("brecha_blue", "Brecha blue", "% sobre el A3500", "Cálculo propio", PCT),
    ("posicion_en_banda", "Posición en la banda", "0 % = piso, 100 % = techo", "Cálculo propio", PCT),
    ("dxy", "DXY (dólar global)", "Índice", "Yahoo Finance (ICE)", IDX),
    ("brl_por_usd", "Real por dólar", "BRL por USD", "BCRA", BRL),
]

HOJA_RESERVAS = [
    ("reservas_brutas", "Reservas Brutas", "MM USD", "BCRA", MM),
    ("netas_fmi", "RIN 1: reservas internacionales netas (metodología FMI)", "MM USD", "Cálculo propio", MM),
    ("netas_ex_bopreal", "RIN 2: RIN 1 − venc. BOPREAL 12 meses", "MM USD", "Cálculo propio", MM),
    ("netas_ex_bopreal_tesoro", "RIN 3: RIN 2 − depósitos del Tesoro", "MM USD", "Cálculo propio", MM),
]

_F_NOMBRE = Font(name=FUENTE_LETRA, bold=True, size=10, color="FFFFFF")
_F_UNIDAD = Font(name=FUENTE_LETRA, italic=True, size=9, color="52514E")
_F_DATO = Font(name=FUENTE_LETRA, size=10)
_RELLENO_NOMBRE = PatternFill("solid", fgColor="1C5CAB")
_RELLENO_UNIDAD = PatternFill("solid", fgColor="EEF4FC")
_BORDE = Border(bottom=Side(style="thin", color="C3C2B7"))
_AJUSTE = Alignment(wrap_text=True, vertical="center", horizontal="center")


def _hoja(wb: Workbook, titulo: str, df: pd.DataFrame, columnas: list[tuple]) -> None:
    columnas = [c for c in columnas if c[0] in df.columns]
    datos = df[[c[0] for c in columnas]].dropna(how="all")
    ws = wb.create_sheet(titulo)

    ws.cell(row=1, column=1, value="Fecha")
    ws.cell(row=2, column=1, value="dd/mm/aaaa")
    for j, (_, nombre, unidad, fuente, _) in enumerate(columnas, start=2):
        ws.cell(row=1, column=j, value=nombre)
        ws.cell(row=2, column=j, value=f"{unidad} · {fuente}")
    for j in range(1, len(columnas) + 2):
        c1, c2 = ws.cell(row=1, column=j), ws.cell(row=2, column=j)
        c1.font, c1.fill, c1.alignment = _F_NOMBRE, _RELLENO_NOMBRE, _AJUSTE
        c2.font, c2.fill, c2.alignment, c2.border = _F_UNIDAD, _RELLENO_UNIDAD, _AJUSTE, _BORDE
        ws.column_dimensions[get_column_letter(j)].width = 12 if j == 1 else 16
    ws.row_dimensions[1].height = 45
    ws.row_dimensions[2].height = 30

    formatos = [c[4] for c in columnas]
    for i, (fecha, fila) in enumerate(zip(datos.index, datos.itertuples(index=False)), start=3):
        c = ws.cell(row=i, column=1, value=fecha.to_pydatetime())
        c.number_format, c.font = "dd/mm/yyyy", _F_DATO
        for j, (v, fmt) in enumerate(zip(fila, formatos), start=2):
            if pd.notna(v):
                c = ws.cell(row=i, column=j, value=float(v))
                c.number_format, c.font = fmt, _F_DATO
    ws.freeze_panes = "B3"


# ---------------------------------------------------------------------------------------------
# Hoja BASE: copia exacta del formato de la hoja BASE de "(2024.03.06) Reservas y tipos de cambio -
# nuevo.xlsx" (30 columnas, A a AD), para que Bruno pueda vincular su Excel a esta descarga celda por
# celda. Fila 1 = bloques, fila 2 = encabezados, datos desde la fila 3 con LAS MISMAS FILAS que su
# BASE (mismo calendario). Todo va como valor, no como fórmula: así el vínculo lee los números aunque
# este archivo esté cerrado.
# ---------------------------------------------------------------------------------------------
ENCABEZADO_BASE = [
    "Mes", "Dia", "A3500", "Oficial promedio", "Oficial compra", "Oficial venta", "Banda baja", "Banda alta",
    "MEP", "CCL", "Solidario", "Turista", "Blue compra", "Blue venta", "dólar-cny", "cny-peso", "deg-peso",
    "deg-dólar", "Oro", "Reservas Brutas", "Reservas Netas", "Reservas Netas + BOP25",
    "Diaria Mayorista A3500", "Diaria Oficial compra", "Diaria oficial venta", "Diaria Mep", "Diaria CCL",
    "Diaria Solidario", "Diaria blue compra", "Diaria Blue venta",
]
BLOQUES_BASE = {1: "Tipo de cambio", 20: "RRII", 23: "Variaciones Diarias"}   # columna (1 = A) -> título
# Días que la BASE original tiene y la base diaria no (un sábado y un feriado): se dejan vacíos para
# que cada fecha quede en la misma fila que en el Excel de Bruno.
FECHAS_EXTRA_BASE = ["2023-04-01", "2023-05-01"]
SOLIDARIO_DESDE = "2024-12-23"   # desde acá el Excel calcula el solidario como oficial venta × 1,3
# columna de la variación diaria -> columna sobre la que se calcula (letras de la hoja)
VARIACIONES_BASE = {"W": "C", "X": "E", "Y": "F", "Z": "I", "AA": "J", "AB": "K", "AC": "M", "AD": "N"}


def _tabla_base(base: pd.DataFrame, rn: pd.DataFrame) -> pd.DataFrame:
    idx = base.index.union(pd.DatetimeIndex(FECHAS_EXTRA_BASE))
    b = base.reindex(idx)
    netas = rn.reindex(idx)
    t = pd.DataFrame(index=idx)
    t["A"] = [f"1/{f.month}/{f.year}" for f in idx]          # como el CONCATENATE("1/",MES,"/",AÑO)
    t["B"] = idx
    t["C"] = b["a3500"]
    t["E"] = b.get("minorista_compra")
    t["F"] = b.get("minorista_venta")
    t["D"] = (t["E"] + t["F"]) / 2                           # "Oficial promedio" = (compra + venta) / 2
    t = t[["A", "B", "C", "D", "E", "F"]]
    t["G"] = b["banda_inferior"]
    t["H"] = b["banda_superior"]
    t["I"] = b["mep_venta"]
    t["J"] = b["ccl_venta"]
    # Solidario: =F*1,3 como en el Excel, sólo desde que rige ese recargo. Antes el Excel usó otros
    # (1,75; 1,65; 1,6...) y no se reconstruye: la columna queda vacía.
    t["K"] = (t["F"] * 1.3).where(t.index >= pd.Timestamp(SOLIDARIO_DESDE))
    t["L"] = None                                            # turista: el Excel ya no lo carga
    t["M"] = b["blue_compra"]
    t["N"] = b["blue_venta"]
    t["O"] = 1 / b["usd_por_cny"]
    t["P"] = b["ars_por_cny"]
    t["Q"] = b["ars_por_deg"]
    t["R"] = b["usd_por_deg"]
    t["S"] = b["usd_por_onza_oro"]
    t["T"] = b["reservas_brutas"]
    t["U"] = netas.get("netas_fmi")                          # "Reservas Netas" del Excel = RIN 1
    t["V"] = netas.get("netas_ex_bopreal_stock")             # ex BOPREAL con el stock, como el Excel
    for var, col in VARIACIONES_BASE.items():
        t[var] = t[col] / t[col].shift(1) - 1                 # fila contra fila anterior, como el Excel
    return t


def _hoja_base(wb: Workbook, base: pd.DataFrame, rn: pd.DataFrame) -> None:
    t = _tabla_base(base, rn)
    ws = wb.create_sheet("BASE")
    for col, titulo in BLOQUES_BASE.items():
        c = ws.cell(row=1, column=col, value=titulo)
        c.font = Font(name=FUENTE_LETRA, bold=True, size=10)
    for j, nombre in enumerate(ENCABEZADO_BASE, start=1):
        c = ws.cell(row=2, column=j, value=nombre)
        c.font, c.fill, c.alignment = _F_NOMBRE, _RELLENO_NOMBRE, _AJUSTE
        ws.column_dimensions[get_column_letter(j)].width = 11 if j > 2 else 10
    ws.row_dimensions[2].height = 30
    formatos = {"B": "dd/mm/yyyy", "E": "#,##0.000", "F": "#,##0.000", "O": "0.0000", "P": "#,##0.00",
                "Q": "#,##0.00", "R": "0.0000", "S": "#,##0.00", "T": "#,##0", "U": "#,##0", "V": "#,##0"}
    for v in VARIACIONES_BASE:
        formatos[v] = "0.00%"
    columnas = list(t.columns)
    for i, fila in enumerate(t.itertuples(index=False), start=3):
        for j, (letra, v) in enumerate(zip(columnas, fila), start=1):
            if v is None or (not isinstance(v, str) and pd.isna(v)):
                continue
            c = ws.cell(row=i, column=j, value=v.to_pydatetime() if letra == "B" else v if letra == "A" else float(v))
            c.font = _F_DATO
            c.number_format = formatos.get(letra, "#,##0.00")
    ws.freeze_panes = "C3"


def generar(base: pd.DataFrame, rn: pd.DataFrame, destino: Path) -> Path:
    """base = data/base_diaria.csv, rn = reservas_netas.csv del repo privado (ambos indexados por fecha)."""
    wb = Workbook()
    wb.remove(wb.active)
    _hoja(wb, "Dólares", base, HOJA_DOLARES)
    # Reservas: brutas desde la base (desde 2003) y RIN desde rn (desde 2024)
    res = base[["reservas_brutas"]].join(rn[["netas_fmi", "netas_ex_bopreal", "netas_ex_bopreal_tesoro"]], how="outer")
    _hoja(wb, "Reservas", res, HOJA_RESERVAS)
    _hoja_base(wb, base, rn)   # formato de la hoja BASE del Excel original
    wb.properties.creator = "Bruno Pintor · monitor_externo_ARGY"
    destino.parent.mkdir(exist_ok=True)
    wb.save(destino)
    return destino
