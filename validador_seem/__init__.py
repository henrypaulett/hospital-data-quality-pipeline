"""Paquete validador_seem: lógica de validación SEEM (emergencias / egresos)."""
from .core import (
    CONFIG,
    procesar,
    escribir_salida,
    verificar,
    _parse_fecha,
)

__all__ = ["CONFIG", "procesar", "escribir_salida", "verificar", "_parse_fecha"]
__version__ = "1.0.0"
