"""Paquete validador_seem: calidad de datos SEEM (emergencias / egresos).

Módulos: `dbf` (conversor y esquema), `core` (reglas), `devolucion` y
`sintetico`. Los nombres de `core` se exponen de forma perezosa: importar el
paquete no carga nada, y `python -m validador_seem.dbf` corre sin que el módulo
ya esté importado.
"""
__all__ = ["CONFIG", "procesar", "escribir_salida", "verificar", "_parse_fecha"]
__version__ = "1.1.0"


def __getattr__(nombre):
    if nombre in __all__:
        from . import core
        return getattr(core, nombre)
    raise AttributeError(f"module {__name__!r} has no attribute {nombre!r}")
