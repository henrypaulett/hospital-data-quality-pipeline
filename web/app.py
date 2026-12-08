# -*- coding: utf-8 -*-
"""
Aplicación web (Flask) del validador SEEM.

Sirve un formulario donde el usuario elige el tipo de base, escribe el periodo y
la fecha de procesamiento, y sube el archivo (.dbf/.xlsx). Ejecuta la validación
y devuelve el resumen en pantalla con un enlace de descarga del .xlsx generado.

Levantar en local:   python run.py     (desde la raíz del proyecto)
"""
import datetime as dt
import os
import re
import sys
import tempfile
import uuid
from io import BytesIO
from pathlib import Path

from flask import (Flask, flash, redirect, render_template, request,
                   send_file, url_for)
from werkzeug.utils import secure_filename

from validador_seem.core import CONFIG, escribir_salida, procesar, verificar


def _congelado():
    """True si el programa corre empaquetado como .exe (PyInstaller)."""
    return getattr(sys, "frozen", False)


def _dir_recursos():
    """Carpeta que contiene templates/ y static/ (dentro del bundle si aplica)."""
    if _congelado():
        return Path(sys._MEIPASS) / "web"          # noqa: SLF001
    return Path(__file__).resolve().parent


def _dir_trabajo():
    """Carpeta ESCRIBIBLE para archivos temporales (no dentro del bundle)."""
    if _congelado():
        return Path(tempfile.gettempdir()) / "validador_seem"
    return Path(__file__).resolve().parent.parent


REC = _dir_recursos()
TRAB = _dir_trabajo()
UPLOAD_DIR = TRAB / "uploads"
OUTPUT_DIR = TRAB / "outputs"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

EXT_PERMITIDAS = {".dbf", ".xlsx", ".xlsm"}

app = Flask(__name__,
            template_folder=str(REC / "templates"),
            static_folder=str(REC / "static"))
app.secret_key = "validador-seem-local"          # solo para mensajes flash locales
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024   # 100 MB máx por subida

# Modo demo: muestra el aviso de "datos de prueba" en el formulario.
# Se activa con la variable de entorno DEMO=1 (usarla en el despliegue público).
DEMO = os.environ.get("DEMO", "0") == "1"


def _limpiar_trabajo(*rutas):
    """Borra los archivos temporales de esta ejecución (no se conserva nada)."""
    for r in rutas:
        try:
            if r and Path(r).exists():
                Path(r).unlink()
        except OSError:
            pass


def _guardar(file_storage):
    """Guarda una subida con nombre único y devuelve su ruta; None si vacío."""
    if not file_storage or file_storage.filename == "":
        return None
    nombre = secure_filename(file_storage.filename)
    destino = UPLOAD_DIR / f"{uuid.uuid4().hex}__{nombre}"
    file_storage.save(destino)
    return destino


@app.route("/")
def index():
    return render_template("index.html", tipos=list(CONFIG.keys()), demo=DEMO)


@app.route("/procesar", methods=["POST"])
def procesar_web():
    tipo = (request.form.get("tipo") or "").strip()
    periodo = (request.form.get("periodo") or "").strip()
    fecha_str = (request.form.get("fecha_procesamiento") or "").strip()
    conservar = request.form.get("conservar_horas_obs") == "on"
    try:
        fuzzy = float(request.form.get("fuzzy") or 0.85)
    except ValueError:
        fuzzy = 0.85

    # -- validaciones de entrada --
    if tipo not in CONFIG:
        flash("Selecciona un tipo de base válido.")
        return redirect(url_for("index"))
    if not re.fullmatch(r"\d{6}", periodo):
        flash("El periodo debe tener formato AAAAMM (por ejemplo 202507).")
        return redirect(url_for("index"))

    bases = [f for f in request.files.getlist("base") if f and f.filename]
    if not bases:
        flash("Debes adjuntar al menos un archivo de base (.dbf o .xlsx).")
        return redirect(url_for("index"))
    for b in bases:
        if Path(b.filename).suffix.lower() not in EXT_PERMITIDAS:
            flash(f"'{b.filename}' no es .dbf, .xlsx ni .xlsm.")
            return redirect(url_for("index"))

    base_paths = [_guardar(b) for b in bases]
    esperado_path = _guardar(request.files.get("esperado"))

    # fecha de procesamiento (input HTML date -> yyyy-mm-dd); por defecto hoy
    if fecha_str:
        try:
            fecha_label = dt.datetime.strptime(fecha_str, "%Y-%m-%d")
        except ValueError:
            flash("Fecha de procesamiento inválida.")
            return redirect(url_for("index"))
    else:
        fecha_label = dt.datetime.combine(dt.date.today(), dt.time())

    # -- ejecutar validación (uno o varios archivos combinados) --
    try:
        trama, dicc, filas, resumen, campos_fecha = procesar(
            tipo, periodo, fecha_label, [str(p) for p in base_paths], fuzzy,
            limpiar_horas_obs=not conservar)
        out_name = f"{periodo}_{tipo.upper()}_Output.xlsx"
        out_path = OUTPUT_DIR / out_name
        escribir_salida(str(out_path), trama, dicc, filas, resumen, campos_fecha)
    except Exception as e:  # noqa: BLE001
        _limpiar_trabajo(*base_paths, esperado_path)
        flash(f"Ocurrió un error al procesar: {e}")
        return redirect(url_for("index"))

    # -- verificación opcional --
    verif = None
    if esperado_path is not None:
        try:
            difs, cosm = verificar(str(out_path), str(esperado_path))
            verif = {"ok": not difs, "n_difs": len(difs),
                     "cosmeticas": cosm, "difs": difs[:50]}
        except Exception as e:  # noqa: BLE001
            verif = {"error": str(e)}

    # Los archivos de ENTRADA se borran apenas termina el procesamiento: la
    # herramienta no conserva las bases que se le entregan.
    _limpiar_trabajo(*base_paths, esperado_path)

    return render_template("resultado.html", resumen=resumen, tipo=tipo,
                           out_name=out_name, verif=verif)


@app.route("/descargar/<path:nombre>")
def descargar(nombre):
    """Entrega el resultado y lo elimina del servidor tras enviarlo."""
    nombre = secure_filename(nombre)
    ruta = OUTPUT_DIR / nombre
    if not ruta.exists():
        flash("El archivo ya no está disponible. Vuelve a procesar la base.")
        return redirect(url_for("index"))

    datos = ruta.read_bytes()
    _limpiar_trabajo(ruta)          # no se conserva la salida en el servidor
    return send_file(
        BytesIO(datos), as_attachment=True, download_name=nombre,
        mimetype="application/vnd.openxmlformats-officedocument."
                 "spreadsheetml.sheet")
