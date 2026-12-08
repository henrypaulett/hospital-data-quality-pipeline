# -*- coding: utf-8 -*-
"""
Aplicación web (Flask) del validador SEEM.

Dos herramientas sobre la misma interfaz:

- Validar (`/`, `/procesar`): aplica las reglas a una o varias bases y devuelve
  el Excel marcado con su hoja de resumen.
- Convertir (`/convertir`): .dbf -> .xlsx y .xlsx -> .dbf con el conversor
  nativo de `validador_seem.dbf`, mostrando su reporte. La escritura se
  entrega solo si pasa la verificación round-trip.

Ningún archivo se conserva: las entradas se borran apenas termina el
procesamiento, cada salida se borra al descargarla, y lo que nadie descarga se
purga a los TTL_MINUTOS.

Levantar en local:   python run.py     (desde la raíz del proyecto)
"""
import datetime as dt
import os
import re
import sys
import tempfile
import time
import uuid
from io import BytesIO
from pathlib import Path

from flask import (Flask, flash, redirect, render_template, request,
                   send_file, url_for)
from werkzeug.utils import secure_filename

from validador_seem import dbf
from validador_seem.core import CONFIG, escribir_salida, procesar, verificar
from validador_seem.devolucion import generar_devolucion
from validador_seem.reincorporacion import ErrorReincorporacion, reincorporar
from validador_seem.sintetico import generar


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

# Lo que nadie descarga se borra pasado este tiempo. En local casi no importa;
# en un despliegue público evita que las salidas se acumulen.
TTL_MINUTOS = 30

MIMETYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".dbf": "application/x-dbf",
    ".txt": "text/plain; charset=utf-8",
    ".zip": "application/zip",
}

app = Flask(__name__,
            template_folder=str(REC / "templates"),
            static_folder=str(REC / "static"))
app.secret_key = "validador-seem-local"          # solo para mensajes flash locales
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024   # 100 MB máx por subida

# Modo demo: muestra el aviso de "datos de prueba" en los formularios.
# Se activa con la variable de entorno DEMO=1 (usarla en el despliegue público).
DEMO = os.environ.get("DEMO", "0") == "1"


# =========================================================================== #
# Archivos de trabajo: nombres únicos, limpieza y entrega
# =========================================================================== #
def _nombre_unico(nombre):
    """`uuid__nombre`: dos usuarios con el mismo archivo no se pisan."""
    seguro = secure_filename(nombre) or "archivo"
    return f"{uuid.uuid4().hex}__{seguro}"


def _nombre_visible(nombre_unico):
    """El nombre que ve el usuario, sin el prefijo único."""
    return nombre_unico.split("__", 1)[1] if "__" in nombre_unico else nombre_unico


def _limpiar_trabajo(*rutas):
    """Borra los archivos temporales de esta ejecución (no se conserva nada)."""
    for r in rutas:
        try:
            if r and Path(r).exists():
                Path(r).unlink()
        except OSError:
            pass


def _purgar_antiguos():
    """Borra entradas y salidas con más de TTL_MINUTOS de antigüedad."""
    limite = time.time() - TTL_MINUTOS * 60
    for carpeta in (UPLOAD_DIR, OUTPUT_DIR):
        for p in carpeta.iterdir():
            try:
                if p.is_file() and p.stat().st_mtime < limite:
                    p.unlink()
            except OSError:
                pass


@app.before_request
def _antes_de_cada_pedido():
    _purgar_antiguos()


def _guardar(file_storage):
    """Guarda una subida con nombre único y devuelve su ruta; None si vacío."""
    if not file_storage or file_storage.filename == "":
        return None
    destino = UPLOAD_DIR / _nombre_unico(file_storage.filename)
    file_storage.save(destino)
    return destino


def _entregar(nombre):
    """Envía una salida y la borra del servidor. None si ya no existe."""
    nombre = secure_filename(nombre)
    ruta = OUTPUT_DIR / nombre
    if not nombre or not ruta.is_file():
        return None
    datos = ruta.read_bytes()
    _limpiar_trabajo(ruta)          # no se conserva la salida en el servidor
    return send_file(
        BytesIO(datos), as_attachment=True,
        download_name=_nombre_visible(nombre),
        mimetype=MIMETYPES.get(ruta.suffix.lower(), "application/octet-stream"))


# =========================================================================== #
# Validar
# =========================================================================== #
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
            _limpiar_trabajo(*base_paths, esperado_path)
            flash("Fecha de procesamiento inválida.")
            return redirect(url_for("index"))
    else:
        fecha_label = dt.datetime.combine(dt.date.today(), dt.time())

    # -- ejecutar validación (uno o varios archivos combinados) --
    try:
        trama, dicc, filas, resumen, campos_fecha = procesar(
            tipo, periodo, fecha_label, [str(p) for p in base_paths], fuzzy,
            limpiar_horas_obs=not conservar)
        # Nombre único en el servidor: con un nombre fijo, dos personas que
        # procesan el mismo periodo a la vez se descargarían el resultado
        # de la otra.
        out_name = _nombre_unico(f"{periodo}_{tipo.upper()}_Output.xlsx")
        out_path = OUTPUT_DIR / out_name
        escribir_salida(str(out_path), trama, dicc, filas, resumen, campos_fecha)
        # Devolución por establecimiento: solo si hay registros observados.
        dev_name = _nombre_unico(f"{periodo}_{tipo.upper()}_devolucion.zip")
        dev = generar_devolucion(tipo, periodo, trama, dicc, filas, resumen,
                                 OUTPUT_DIR / dev_name)
        if dev is None:
            dev_name = None
    except dbf.ErrorDBF as e:
        # Un .dbf ilegible detiene la validación con su motivo: no se valida
        # texto decodificado a medias.
        _limpiar_trabajo(*base_paths, esperado_path)
        motivo = str(e)
        for p, b in zip(base_paths, bases):
            motivo = motivo.replace(p.name, b.filename)
        flash(f"No se pudo leer un .dbf: {motivo}")
        return redirect(url_for("index"))
    except Exception as e:  # noqa: BLE001
        _limpiar_trabajo(*base_paths, esperado_path)
        flash(f"Ocurrió un error al procesar: {e}")
        return redirect(url_for("index"))

    for lectura in resumen.get("lecturas_dbf", []):
        lectura["archivo"] = _nombre_visible(lectura["archivo"])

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
                           out_name=out_name,
                           out_visible=_nombre_visible(out_name), verif=verif,
                           dev=dev, dev_name=dev_name)


@app.route("/descargar/<path:nombre>")
def descargar(nombre):
    """Entrega el resultado de la validación y lo elimina del servidor."""
    respuesta = _entregar(nombre)
    if respuesta is None:
        flash("El archivo ya no está disponible. Vuelve a procesar la base.")
        return redirect(url_for("index"))
    return respuesta


# =========================================================================== #
# Convertir
# =========================================================================== #
def _periodo_ejemplo():
    """Mes anterior al actual, AAAAMM: las fechas sintéticas no caen en el futuro."""
    primero = dt.date.today().replace(day=1)
    previo = primero - dt.timedelta(days=1)
    return f"{previo.year:04d}{previo.month:02d}"


def _opciones_conversion(form):
    """Lee las opciones avanzadas del formulario. Vacío = valor por defecto."""
    trama = form.get("trama") or None
    if trama not in (None, "egresos", "emergencias"):
        trama = None
    destino = form.get("destino") or None
    if destino not in (None, *dbf.DESTINOS):
        destino = None
    codif = form.get("forzar_codificacion") or None
    if codif not in (None, "cp850", "cp1252"):
        codif = None
    sin_actividad = tuple(
        dbf.normalizar_renipress(c)
        for c in re.split(r"[\s,;]+", form.get("sin_actividad") or "") if c)
    return {
        "trama": trama,
        "destino": destino,
        "forzar_codificacion": codif,
        "sin_actividad": sin_actividad,
        "encabezado_plano": form.get("encabezado_plano") == "on",
        "forzar_salida": form.get("forzar_salida") == "on",
    }


def _leer(entrada, nombre_original, op):
    """.dbf -> .xlsx. Igual que `dbf leer`: con hallazgos graves no hay salida,
    salvo que el usuario marque explícitamente forzarla."""
    encabezados, filas, rep = dbf.leer_dbf(
        entrada, trama=op["trama"],
        forzar_codificacion=op["forzar_codificacion"],
        sin_actividad=op["sin_actividad"],
        destino=op["destino"] or "recepcion")
    rep.archivo = Path(nombre_original).name   # sin el prefijo único

    graves = [h for h in rep.hallazgos if h.severidad == "grave"]
    salida = None
    visible = Path(nombre_original).with_suffix(".xlsx").name
    if not graves or op["forzar_salida"]:
        cabecera = (encabezados if op["encabezado_plano"]
                    else dbf.encabezados_tramados(encabezados, rep.trama))
        salida = _nombre_unico(visible)
        dbf.escribir_xlsx(OUTPUT_DIR / salida, cabecera, filas)

    cob = rep.cobertura
    return {
        "modo": "lectura",
        "sentido": ".dbf → .xlsx",
        "ok": not graves,
        "forzada": bool(graves) and salida is not None,
        "n_graves": len(graves),
        "registros": rep.n_registros_leidos,
        "trama": rep.trama,
        "codificacion": rep.codificacion,
        "estado": ("PARCIAL" if cob.parcial else "COMPLETA") if cob else "-",
        "texto": dbf.texto_reporte(rep, Path(visible) if salida else None),
        "volcado": None,
        "salida": salida,
    }


def _escribir(entrada, nombre_original, op):
    """.xlsx -> .dbf. Solo se entrega si pasa el round-trip; si falla,
    `dbf.escribir_dbf` ya borró el archivo y aquí no hay forma de forzarlo."""
    visible = Path(nombre_original).with_suffix(".dbf").name
    salida = _nombre_unico(visible)
    ruta = OUTPUT_DIR / salida
    rep = dbf.escribir_dbf(entrada, ruta, trama=op["trama"],
                           sin_actividad=op["sin_actividad"],
                           destino=op["destino"] or "minsa")
    rep.archivo = Path(nombre_original).name   # sin el prefijo único
    ok = bool(rep.round_trip_ok)
    # Solo cabecera y descriptores: los registros contienen valores de celdas
    # y el reporte tiene que poder compartirse.
    volcado = dbf.volcado_hex(ruta, registros=0) if ok else None
    cob = rep.cobertura
    return {
        "modo": "escritura",
        "sentido": ".xlsx → .dbf",
        "ok": ok,
        "forzada": False,
        "n_graves": sum(1 for h in rep.hallazgos if h.severidad == "grave"),
        "registros": rep.n_registros,
        "trama": rep.trama,
        "codificacion": f"{dbf.CODEPAGE_SALIDA} declarada",
        "estado": ("PARCIAL" if cob.parcial else "COMPLETA") if cob else "-",
        "texto": dbf.texto_reporte_escritura(rep, Path(visible) if ok else None),
        "volcado": volcado,
        "salida": salida if ok and ruta.exists() else None,
    }


@app.route("/convertir", methods=["GET", "POST"])
def convertir():
    if request.method == "GET":
        return render_template("convertir.html", demo=DEMO,
                               destinos=dbf.DESTINOS)

    op = _opciones_conversion(request.form)
    entrada = None
    nombre_original = None
    try:
        if request.form.get("accion") == "ejemplo":
            # Base sintética generada al vuelo: permite probar la escritura
            # sin tener un archivo propio, y descargar un .dbf para probar
            # después la lectura.
            tipo = op["trama"] or "emergencias"
            nombre_original = f"ejemplo_{tipo}_sintetico.xlsx"
            entrada = UPLOAD_DIR / _nombre_unico(nombre_original)
            generar(tipo, _periodo_ejemplo(), 200, str(entrada), semilla=42)
            res = _escribir(entrada, nombre_original, op)
        else:
            archivo = request.files.get("archivo")
            if not archivo or not archivo.filename:
                flash("Adjunta un archivo .dbf o .xlsx, o genera el ejemplo "
                      "sintético.")
                return redirect(url_for("convertir"))
            nombre_original = archivo.filename
            ext = Path(nombre_original).suffix.lower()
            if ext not in EXT_PERMITIDAS:
                flash(f"'{nombre_original}' no es .dbf, .xlsx ni .xlsm.")
                return redirect(url_for("convertir"))
            entrada = _guardar(archivo)
            if ext == ".dbf":
                res = _leer(entrada, nombre_original, op)
            else:
                res = _escribir(entrada, nombre_original, op)
    except dbf.ErrorDBF as e:
        # Fallo ruidoso del conversor: se muestra el motivo exacto, con el
        # nombre que el usuario conoce y no el interno.
        motivo = str(e)
        if entrada is not None and nombre_original:
            motivo = motivo.replace(Path(entrada).name, Path(nombre_original).name)
        return render_template("convertir_resultado.html", detenido=motivo,
                               res=None, reporte=None)
    except Exception as e:  # noqa: BLE001
        # Un archivo que ni siquiera se puede abrir (un .xlsx dañado, por
        # ejemplo) no es un hallazgo del conversor, pero tampoco un error 500.
        return render_template(
            "convertir_resultado.html", res=None, reporte=None,
            detenido=f"No se pudo abrir el archivo: {type(e).__name__}: {e}")
    finally:
        # La entrada nunca se conserva, haya salido bien o mal.
        _limpiar_trabajo(entrada)

    reporte = _nombre_unico(f"reporte_{Path(nombre_original).stem}.txt")
    (OUTPUT_DIR / reporte).write_text(res["texto"], encoding="utf-8")
    return render_template(
        "convertir_resultado.html", detenido=None, res=res, reporte=reporte,
        salida_visible=_nombre_visible(res["salida"]) if res["salida"] else None)


@app.route("/convertir/descargar/<path:nombre>")
def convertir_descargar(nombre):
    """Entrega el archivo convertido o el reporte y lo elimina del servidor."""
    respuesta = _entregar(nombre)
    if respuesta is None:
        flash("El archivo ya no está disponible. Vuelve a convertirlo.")
        return redirect(url_for("convertir"))
    return respuesta


# =========================================================================== #
# Reincorporar
# =========================================================================== #
@app.route("/reincorporar", methods=["GET", "POST"])
def reincorporar_web():
    if request.method == "GET":
        return render_template("reincorporar.html", tipos=list(CONFIG.keys()),
                               demo=DEMO)

    tipo = (request.form.get("tipo") or "").strip()
    periodo = (request.form.get("periodo") or "").strip()
    origen = (request.form.get("origen") or "").strip()
    renombrado = request.form.get("aceptar_renombrado") == "on"
    consolidado = request.files.get("consolidado")
    correcciones = [f for f in request.files.getlist("correcciones") if f and f.filename]

    if tipo not in CONFIG:
        flash("Selecciona un tipo de base válido.")
        return redirect(url_for("reincorporar_web"))
    if not re.fullmatch(r"\d{6}", periodo):
        flash("El periodo debe tener formato AAAAMM (por ejemplo 202507).")
        return redirect(url_for("reincorporar_web"))
    if not consolidado or not consolidado.filename:
        flash("Adjunta el consolidado que validaste (.xlsx).")
        return redirect(url_for("reincorporar_web"))
    if not correcciones:
        flash("Adjunta al menos un archivo de corrección.")
        return redirect(url_for("reincorporar_web"))

    ruta_cons = _guardar(consolidado)
    rutas_corr = []
    for f in correcciones:
        r = _guardar(f)
        # Conserva el nombre visible: es el que figura en la bitácora.
        rutas_corr.append(r)
    nombre_salida = _nombre_unico(
        f"{Path(consolidado.filename).stem}_reincorporado.xlsx")
    try:
        res = reincorporar(tipo, periodo, ruta_cons, rutas_corr,
                           OUTPUT_DIR / nombre_salida, origen=origen,
                           aceptar_renombrado=renombrado,
                           nombre_consolidado=Path(consolidado.filename).name)
    except (ErrorReincorporacion, dbf.ErrorDBF) as e:
        flash(f"No se pudo reincorporar: {e}")
        return redirect(url_for("reincorporar_web"))
    except Exception as e:  # noqa: BLE001
        flash(f"Ocurrió un error al reincorporar: {type(e).__name__}: {e}")
        return redirect(url_for("reincorporar_web"))
    finally:
        _limpiar_trabajo(ruta_cons, *rutas_corr)

    return render_template("reincorporar_resultado.html", res=res, tipo=tipo,
                           salida=nombre_salida,
                           salida_visible=_nombre_visible(nombre_salida))
