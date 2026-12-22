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

import explicacion_rin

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
    ("blue_compra", "Blue (compra)", "$ por USD", "ArgentinaDatos / DolarApi", ARS),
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
    ("cny_por_usd", "Dólar-yuan", "CNY por USD", "BCRA", "0.0000"),
    ("ars_por_cny", "Yuan-peso", "$ por CNY", "BCRA", ARS),
    ("ars_por_deg", "DEG-peso", "$ por DEG", "BCRA", ARS),
    ("usd_por_deg", "DEG-dólar", "USD por DEG", "BCRA", "0.0000"),
    ("usd_por_onza_oro", "Oro", "USD por onza troy", "BCRA", ARS),
]

HOJA_RESERVAS = [
    ("reservas_brutas", "Reservas Brutas", "MM USD", "BCRA", MM),
    ("netas_fmi", "RIN 1: reservas internacionales netas (metodología FMI)", "MM USD", "Cálculo propio", MM),
    ("netas_ex_bopreal", "RIN 2: RIN 1 − venc. BOPREAL 12 meses", "MM USD", "Cálculo propio", MM),
    ("netas_ex_bopreal_tesoro", "RIN 3: RIN 2 − depósitos del Tesoro", "MM USD", "Cálculo propio", MM),
    ("explicacion_rin", "Qué movió las RIN (días con cambios relevantes)", "Texto", "Cálculo propio", "@"),
]

_F_NOMBRE = Font(name=FUENTE_LETRA, bold=True, size=10, color="FFFFFF")
_F_UNIDAD = Font(name=FUENTE_LETRA, italic=True, size=9, color="52514E")
_F_DATO = Font(name=FUENTE_LETRA, size=10)
_RELLENO_NOMBRE = PatternFill("solid", fgColor="004C94")
_RELLENO_UNIDAD = PatternFill("solid", fgColor="E8F1FA")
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
    for j, cfg in enumerate(columnas, start=2):
        if cfg[4] == "@":
            ws.column_dimensions[get_column_letter(j)].width = 110
    ws.row_dimensions[1].height = 45
    ws.row_dimensions[2].height = 30

    formatos = [c[4] for c in columnas]
    for i, (fecha, fila) in enumerate(zip(datos.index, datos.itertuples(index=False)), start=3):
        c = ws.cell(row=i, column=1, value=fecha.to_pydatetime())
        c.number_format, c.font = "dd/mm/yyyy", _F_DATO
        for j, (v, fmt) in enumerate(zip(fila, formatos), start=2):
            if fmt == "@":                       # columna de texto
                if isinstance(v, str) and v:
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = _F_DATO
            elif pd.notna(v):
                c = ws.cell(row=i, column=j, value=float(v))
                c.number_format, c.font = fmt, _F_DATO
    ws.freeze_panes = "B3"


def generar(base: pd.DataFrame, rn: pd.DataFrame, destino: Path) -> Path:
    """base = data/base_diaria.csv, rn = reservas_netas.csv del repo privado (ambos indexados por fecha)."""
    wb = Workbook()
    wb.remove(wb.active)
    dol = base.assign(cny_por_usd=1 / base["usd_por_cny"])
    _hoja(wb, "Dólares", dol, HOJA_DOLARES)
    # Reservas: brutas desde la base (desde 2003) y RIN desde rn (desde 2024)
    res = base[["reservas_brutas"]].join(rn[["netas_fmi", "netas_ex_bopreal", "netas_ex_bopreal_tesoro"]], how="outer")
    res = res.join(explicacion_rin.explicar(base, rn))      # texto en los días con cambios relevantes
    _hoja(wb, "Reservas", res, HOJA_RESERVAS)
    wb.properties.creator = "Bruno Pintor · monitor_externo_ARGY"
    destino.parent.mkdir(exist_ok=True)
    wb.save(destino)
    return destino
