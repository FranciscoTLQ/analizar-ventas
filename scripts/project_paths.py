"""Rutas por defecto, independientes de la carpeta desde la que se ejecuta."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ENTRADA = ROOT / "datos" / "entrada"
SALIDA = ROOT / "datos" / "salida"
