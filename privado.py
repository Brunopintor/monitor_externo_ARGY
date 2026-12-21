"""
Dónde están los datos privados (no se publican en el repo público).

Viven en el repo privado Brunopintor/monitor_externo_ARGY_datos:
    insumos_reservas_netas.xlsx   carga manual de pasivos y parámetros
    data/reservas_netas.csv       reservas netas con todos sus componentes
    data/pasivos_auto.csv         pasivos bajados solos del BCRA (pasivos_auto.py)
    compras_diarias.csv           compras de divisas del día (tuit del BCRA), para la RIN estimada

Se busca, en este orden:
    1. la variable de entorno MONITOR_DATOS_PRIVADOS
    2. ./privado            (así lo deja el workflow de GitHub Actions)
    3. ../monitor_externo_ARGY_datos   (clon local, al lado de este repo)
"""
from __future__ import annotations

import os
from pathlib import Path

AQUI = Path(__file__).parent


def _buscar() -> Path:
    if os.environ.get("MONITOR_DATOS_PRIVADOS"):
        return Path(os.environ["MONITOR_DATOS_PRIVADOS"])
    for candidato in (AQUI / "privado", AQUI.parent / "monitor_externo_ARGY_datos"):
        if candidato.exists():
            return candidato
    raise FileNotFoundError(
        "No encuentro los datos privados. Cloná el repo privado al lado de este:\n"
        "    gh repo clone Brunopintor/monitor_externo_ARGY_datos ../monitor_externo_ARGY_datos\n"
        "o indicá la carpeta en la variable de entorno MONITOR_DATOS_PRIVADOS.")


DIR = _buscar()
INSUMOS = DIR / "insumos_reservas_netas.xlsx"
RESERVAS_NETAS_CSV = DIR / "data" / "reservas_netas.csv"
PASIVOS_AUTO_CSV = DIR / "data" / "pasivos_auto.csv"
COMPRAS_CSV = DIR / "compras_diarias.csv"
