"""Lo que comparten todos los módulos: carpetas, descargas y archivos JSON."""
from __future__ import annotations

import json
import os
import re
from pathlib import Path
from urllib.parse import urljoin

import requests

RAIZ = Path(__file__).resolve().parent.parent
DATA, DOCS = RAIZ / "data", RAIZ / "docs"
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def _privados() -> Path:
    """Carpeta con los insumos que no se publican."""
    opciones = [Path(os.environ["MONITOR_DATOS_PRIVADOS"])] if os.environ.get("MONITOR_DATOS_PRIVADOS") else []
    opciones += [RAIZ / "privado", RAIZ.parent / "monitor_externo_ARGY_datos"]
    for p in opciones:
        if p.exists():
            return p
    raise FileNotFoundError("No encuentro la carpeta de datos privados.")


PRIVADOS = _privados()
INSUMOS = PRIVADOS / "insumos_reservas_netas.xlsx"
COMPRAS_CSV = PRIVADOS / "compras_diarias.csv"
RESERVAS_NETAS_CSV = PRIVADOS / "data" / "reservas_netas.csv"
PASIVOS_AUTO_CSV = PRIVADOS / "data" / "pasivos_auto.csv"


def pedir(url: str, params: dict | None = None, timeout: int = 60, navegador: bool = True) -> requests.Response:
    """Algunas webs sólo responden a navegadores; la Reserva Federal, al revés (navegador=False)."""
    r = requests.get(url, params=params, headers={"User-Agent": "Mozilla/5.0"} if navegador else None, timeout=timeout)
    r.raise_for_status()
    return r


def enlaces(pagina: str, patron: str) -> list[str]:
    """Links de una página que cumplen el patrón, completos y sin repetir."""
    html = pedir(pagina).content.decode("utf-8", "ignore")
    out = [urljoin(pagina, h) for h in re.findall(r'href="([^"]+)"', html) if re.search(patron, h)]
    if not out:
        raise RuntimeError(f"no encontré archivos en {pagina}")
    return list(dict.fromkeys(out))


def leer_json(ruta: Path) -> dict:
    return json.loads(ruta.read_text(encoding="utf-8")) if ruta.exists() else {}


def guardar_json(ruta: Path, datos: dict, **formato) -> None:
    ruta.write_text(json.dumps(datos, ensure_ascii=False, **formato), encoding="utf-8", newline="\n")
