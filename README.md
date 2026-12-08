# hospital-data-quality-pipeline

> **In English:** data-quality tooling for monthly hospital discharge and
> emergency records (Peru's SEEM system): a native dBASE `.dbf` reader/writer
> with per-file codepage detection and mandatory round-trip verification, and
> a rule-based validator with a local web interface. Runs on synthetic data
> only. A full English summary will be added with the documentation.

> **Estado:** en construcción. Este README es provisional; la documentación
> completa y las decisiones de diseño llegan en las próximas entregas.

Herramientas de calidad de datos para las bases mensuales de egresos y
emergencias hospitalarias del sistema SEEM:

- **Conversor `.dbf` ↔ `.xlsx` propio** (`validador_seem/dbf.py`): lector y
  escritor dBASE III sin dependencias de terceros, con detección de página
  de códigos por archivo (cp850 / cp1252) y verificación *round-trip*
  obligatoria antes de entregar un archivo.
- **Validador de reglas** (`validador_seem/core.py`), con interfaz web local
  (`web/`) y línea de comandos (`cli.py`).
- **Generador de datos sintéticos** (`validador_seem/sintetico.py`).

## Sobre los datos

Este repositorio no contiene ni procesa datos reales. Las bases de ejemplo se
generan al vuelo con datos ficticios, y los establecimientos (CMI 1–6,
Hospital A–E) y sus códigos son inventados.

## Cómo correrlo

Requiere Python 3.10 o superior.

```bash
python -m venv .venv
# Windows (PowerShell): .\.venv\Scripts\Activate.ps1
# Linux / macOS:        source .venv/bin/activate
pip install -r requirements.txt

python -m validador_seem.sintetico --tipo emergencias --periodo 202507 --filas 500 --salida demo.xlsx
python run.py        # interfaz web en http://127.0.0.1:5000
```

La interfaz tiene dos páginas: **Validar** aplica las reglas a una o varias
bases, y **Convertir .dbf** pasa un `.dbf` a Excel o escribe el `.dbf` de
entrega desde un `.xlsx`, con su reporte. Si no tienes un `.dbf` a mano, el
botón **Generar ejemplo sintético** arma uno para probar las dos direcciones.

Conversor `.dbf` por línea de comandos:

```bash
python -m validador_seem.dbf escribir demo.xlsx --trama emergencias   # .xlsx -> .dbf, con round-trip
python -m validador_seem.dbf leer demo.dbf                            # .dbf -> .xlsx, con reporte
python -m validador_seem.dbf volcado demo.dbf                         # volcado hexadecimal anotado
```

## Tests

```bash
pip install -r requirements-dev.txt
pytest -v
```

`requirements-dev.txt` agrega `pytest` y `dbfread`, que los tests usan como
oráculo independiente del lector `.dbf`. La herramienta en sí solo necesita
Flask y openpyxl.

## Licencia

Todos los derechos reservados. El código se publica para lectura y evaluación;
ver [`LICENSE`](LICENSE).
