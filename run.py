#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Punto de entrada para levantar el servidor web local.

    python run.py

Luego abre en el navegador:  http://127.0.0.1:5000
"""
from web.app import app

if __name__ == "__main__":
    # debug=True recarga automáticamente al guardar cambios (solo para desarrollo)
    app.run(host="127.0.0.1", port=5000, debug=True)
