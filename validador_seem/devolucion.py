# -*- coding: utf-8 -*-
"""
Devolución de observaciones por establecimiento.

Toma lo que ya produce `core.procesar()` y arma un .zip con un .xlsx por
establecimiento que tenga registros observados, listo para enviar a quien debe
corregirlos:

- hoja Observados: la fila completa, tal como queda tras los ajustes del
  validador, con su columna OBSERVACIONES y el origen del registro (archivo y
  número de fila) para poder ubicarlo y, más adelante, reincorporar la
  corrección;
- hoja Resumen: observaciones por regla de ese establecimiento y los errores
  de formato de la base.

Un LEEME.txt dentro del .zip lista también a los establecimientos sin
observaciones o sin registros, para que se sepa que se revisaron y no que se
olvidaron. Los registros con un RENIPRESS fuera del registro de la
jurisdicción, o sin RENIPRESS, van juntos en un archivo FORANEO.

No modifica las reglas ni la base: solo filtra y agrupa.
"""
import datetime as dt
import io
import re
import zipfile
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .core import CONFIG, a_int, es_vacio, tipo_trama
from .dbf import EESS_POR_CODIGO, REGISTRO_EESS, esperados_de, normalizar_renipress

FORANEO = "FORANEO"

# La web guarda las subidas como `uuid__nombre`; el usuario conoce el nombre.
_PREFIJO_UNICO = re.compile(r"^[0-9a-f]{32}__")

_FONT_TITULO = Font(bold=True, color="FFFFFF")
_FILL_TITULO = PatternFill("solid", fgColor="156082")
_FONT_NEGRITA = Font(bold=True)
_WRAP = Alignment(vertical="top", wrap_text=True)

NOTA_ORIGEN = (
    "FILA_ORIGEN es el número de fila (o de registro activo, en un .dbf) en el "
    "archivo ARCHIVO_ORIGEN que se validó. Los valores son los de la base tras "
    "los ajustes automáticos del validador: RENIPRESS con ceros a la izquierda, "
    "CODDIAG1 sin puntos y fechas centinela vaciadas."
)


def _archivo_visible(nombre):
    return _PREFIJO_UNICO.sub("", nombre or "")


def _slug(texto):
    return re.sub(r"[^A-Za-z0-9]+", "_", texto).strip("_")


def nombre_archivo(periodo, tipo, clave):
    """`202607_EMERGENCIAS_Hospital_A_observados.xlsx`."""
    etiqueta = FORANEO if clave == FORANEO else _slug(EESS_POR_CODIGO[clave].nombre)
    return f"{periodo}_{tipo.upper()}_{etiqueta}_observados.xlsx"


def _etiqueta(clave):
    if clave == FORANEO:
        return "Fuera de la jurisdicción o sin RENIPRESS"
    return f"{clave} {EESS_POR_CODIGO[clave].nombre}"


def _texto_regla(msg, num):
    """`RE004 — Los siguientes campo(s) no deben estar vacios` (sin la lista
    de campos, que varía por fila y ya figura en OBSERVACIONES)."""
    clave = f"RE{num:03d}"
    texto = re.sub(r"\s*:?\s*\{campos\}", "", msg.get(clave, ""))
    return f"{clave} — {texto}".rstrip(" —")


def agrupar(filas):
    """{clave: [filas]}, con clave = RENIPRESS normalizado o FORANEO."""
    grupos = defaultdict(list)
    for d in filas:
        cod = normalizar_renipress(d.get("RENIPRESS"))
        grupos[cod if cod in EESS_POR_CODIGO else FORANEO].append(d)
    return grupos


def _valor(v, tipo_campo):
    """Mismo tratamiento que `core.escribir_salida`."""
    if tipo_campo == "D":
        return (v if isinstance(v, dt.datetime) else None), "mm/dd/yy"
    if tipo_campo == "N":
        return a_int(v), "0"
    return (None if es_vacio(v) else str(v)), "@"


def _libro(clave, tipo, periodo, trama, dicc, todas, observadas, resumen):
    wb = Workbook()
    ws = wb.active
    ws.title = "Observados"
    tipos = [tipo_trama(h) for h in trama]
    ws.append(["ARCHIVO_ORIGEN", "FILA_ORIGEN"] + list(trama) + ["OBSERVACIONES"])
    for c in ws[1]:
        c.font, c.fill = _FONT_TITULO, _FILL_TITULO
    for d in observadas:
        ws.append([_archivo_visible(d.get("_ARCHIVO")), d.get("_FILA")]
                  + [None] * len(dicc) + [d.get("OBSERVACIONES")])
        r = ws.max_row
        for i, (nombre, t) in enumerate(zip(dicc, tipos)):
            valor, formato = _valor(d.get(nombre), t)
            celda = ws.cell(r, i + 3, valor)
            celda.number_format = formato
        ws.cell(r, len(dicc) + 3).alignment = _WRAP
    ws.freeze_panes = "C2"
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions[ws.cell(1, len(dicc) + 3).column_letter].width = 80

    rs = wb.create_sheet("Resumen")
    msg = CONFIG[tipo]["msg"]
    filas_resumen = [
        ("Establecimiento", _etiqueta(clave)),
        ("Trama", tipo),
        ("Periodo", resumen["periodo"]),
        ("Registros observados", f"{len(observadas)} de {len(todas)}"),
        ("Fecha de procesamiento", resumen["fecha_proc"]),
    ]
    for k, v in filas_resumen:
        rs.append([k, v])
        rs.cell(rs.max_row, 1).font = _FONT_NEGRITA
    rs.cell(5, 2).number_format = "dd/mm/yyyy"

    rs.append([])
    rs.append(["Observaciones por regla", "Cantidad"])
    for c in rs[rs.max_row]:
        c.font, c.fill = _FONT_TITULO, _FILL_TITULO
    conteo = Counter(n for d in observadas for n in d.get("_REGLAS", []))
    for num in sorted(conteo):
        rs.append([_texto_regla(msg, num), conteo[num]])

    rs.append([])
    rs.append(["Errores de formato de la base (afectan a todo el archivo)"])
    rs.cell(rs.max_row, 1).font = _FONT_NEGRITA
    for m in resumen["detalle_formato"] or ["Ninguno"]:
        rs.append([m])

    rs.append([])
    rs.append([NOTA_ORIGEN])
    rs.cell(rs.max_row, 1).alignment = _WRAP
    rs.column_dimensions["A"].width = 70
    rs.column_dimensions["B"].width = 34

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), conteo


def _leeme(tipo, periodo, resumen, grupos, archivos):
    presentes = {k for k in grupos if k != FORANEO}
    claves = [e.renipress for e in REGISTRO_EESS
              if e.renipress in esperados_de(tipo) or e.renipress in presentes]
    L = [
        f"DEVOLUCION DE OBSERVACIONES — {tipo.upper()} {resumen['periodo']}",
        f"Generado: {dt.datetime.now():%d/%m/%Y %H:%M}",
        "",
        "Un archivo por establecimiento con registros observados. Cada archivo",
        "trae la fila completa, la columna OBSERVACIONES y el origen del",
        "registro (archivo y fila). Los establecimientos sin observaciones no",
        "reciben archivo, pero figuran aqui.",
        "",
        f"{'ESTABLECIMIENTO':<34}{'REGISTROS':>10}{'OBSERVADOS':>12}  ARCHIVO",
        "-" * 100,
    ]
    for k in claves + ([FORANEO] if FORANEO in grupos else []):
        todas = grupos.get(k, [])
        obs = [d for d in todas if d.get("OBSERVACIONES")]
        if not todas:
            detalle = "sin registros en la base"
        elif not obs:
            detalle = "sin observaciones"
        else:
            detalle = archivos[k]
        L.append(f"{_etiqueta(k)[:33]:<34}{len(todas):>10}{len(obs):>12}  {detalle}")
    total_obs = sum(1 for g in grupos.values() for d in g if d.get("OBSERVACIONES"))
    L += ["-" * 100,
          f"Registros observados: {total_obs}   "
          f"Observaciones (instancias): {resumen['total_registro']}"]
    return "\n".join(L) + "\n"


def generar_devolucion(tipo, periodo, trama, dicc, filas, resumen, ruta_zip):
    """Escribe el .zip de devolución. Devuelve un resumen de lo generado, o
    None si ningún registro tiene observaciones (y entonces no escribe nada)."""
    grupos = agrupar(filas)
    archivos, libros, conteo_total = {}, {}, Counter()
    for clave, todas in grupos.items():
        observadas = [d for d in todas if d.get("OBSERVACIONES")]
        if not observadas:
            continue
        nombre = nombre_archivo(periodo, tipo, clave)
        datos, conteo = _libro(clave, tipo, periodo, trama, dicc, todas,
                               observadas, resumen)
        archivos[clave], libros[nombre] = nombre, datos
        conteo_total.update(conteo)
    if not archivos:
        return None

    with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for nombre, datos in sorted(libros.items()):
            zf.writestr(nombre, datos)
        zf.writestr("LEEME.txt", _leeme(tipo, periodo, resumen, grupos, archivos))

    return {
        "archivos": sorted(libros),
        "establecimientos": len(archivos),
        "registros_observados": sum(
            1 for g in grupos.values() for d in g if d.get("OBSERVACIONES")),
        "instancias": sum(conteo_total.values()),
    }
