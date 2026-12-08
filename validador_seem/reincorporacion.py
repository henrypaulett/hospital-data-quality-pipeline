# -*- coding: utf-8 -*-
"""
Reincorporación de las correcciones que devuelven los establecimientos.

Cierra el ciclo validar -> devolver -> corregir -> revalidar sin editar el
consolidado a mano y dejando rastro de cada cambio.

Dos formas de corrección, reconocidas por archivo:

- Devolución corregida: el `..._observados.xlsx` que generó `devolucion.py`,
  editado por el establecimiento (o por quien recibió los valores por otro
  medio). Cada fila se ubica por FILA_ORIGEN y solo se aplican las celdas que
  cambiaron. "Cambiar" se mide contra el valor AJUSTADO por el validador, que
  es lo que el establecimiento recibió: así los ajustes automáticos (ceros a
  la izquierda, puntos del diagnóstico) no aparecen como correcciones suyas.
- Base completa: un archivo sin FILA_ORIGEN y con un solo RENIPRESS. Reemplaza
  todas las filas de ese establecimiento.

Controles:
- ARCHIVO_ORIGEN distinto del nombre del consolidado: el archivo no se aplica,
  salvo confirmación explícita (la base fue renombrada).
- RENIPRESS de la fila corregida distinto del de esa fila del consolidado: la
  fila se rechaza.
- Cambio de NUMHC o DOC_IDEN: se aplica, pero queda marcado para revisar.
- Base completa con más de un RENIPRESS: se rechaza.

La bitácora (valor anterior y nuevo de cada celda) se guarda como hoja
"Bitacora" DENTRO del consolidado nuevo: tiene la sensibilidad de la base y
viaja con ella. Se acumula entre pasadas. El resumen que devuelve este módulo,
y que muestran la web y la línea de comandos, no contiene valores.

La hoja de datos queda siempre primera: el validador lee la primera hoja y el
escritor .dbf lee solo la hoja de datos, así que la bitácora no llega al .dbf.
"""
import argparse
import datetime as dt
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from . import dbf
from .core import (CONFIG, a_datetime, a_int, es_vacio, procesar, tipo_trama)
from .devolucion import FORANEO, _archivo_visible

HOJA_BITACORA = "Bitacora"
CABECERA_BITACORA = ["FECHA", "ORIGEN", "ARCHIVO_CORRECCION", "TIPO", "FILA",
                     "RENIPRESS", "CAMPO", "VALOR_ANTERIOR", "VALOR_NUEVO"]
CAMPOS_IDENTIDAD = ("NUMHC", "DOC_IDEN")
COLUMNAS_DEVOLUCION = ("ARCHIVO_ORIGEN", "FILA_ORIGEN", "OBSERVACIONES")


class ErrorReincorporacion(Exception):
    """El consolidado no se puede usar como base de la reincorporación."""


# =========================================================================== #
# Lectura
# =========================================================================== #
def _leer_hoja(ruta):
    """(titulo, encabezados crudos, filas como listas, otras hojas {titulo: filas})."""
    wb = load_workbook(ruta, data_only=True)
    ws = wb.worksheets[0]
    filas = [list(r) for r in ws.iter_rows(values_only=True)]
    if not filas:
        raise ErrorReincorporacion(f"'{Path(ruta).name}' no tiene datos.")
    cab = list(filas[0])
    while cab and cab[-1] is None:
        cab.pop()
    datos = [(r + [None] * len(cab))[:len(cab)] for r in filas[1:]]
    otras = {h.title: [list(r) for r in h.iter_rows(values_only=True)]
             for h in wb.worksheets[1:]}
    titulo = ws.title
    wb.close()
    return titulo, [str(c) if c is not None else "" for c in cab], datos, otras


def _canon(valor, tipo):
    """Forma comparable de un valor según el tipo del campo en la trama."""
    if es_vacio(valor):
        return None
    if tipo == "D":
        fecha, legible = a_datetime(valor)
        return fecha.date() if fecha else ("ilegible", str(valor).strip())
    if tipo == "N":
        n = a_int(valor)
        return n if n is not None else str(valor).strip()
    if isinstance(valor, float) and valor == int(valor):
        valor = int(valor)
    return str(valor).strip()


def _texto(valor):
    """Valor para la bitácora."""
    if valor is None:
        return ""
    if isinstance(valor, dt.datetime):
        return valor.strftime("%Y-%m-%d") if valor.time() == dt.time() else str(valor)
    if isinstance(valor, dt.date):
        return valor.strftime("%Y-%m-%d")
    return str(valor)


def _clave_archivo(nombre):
    """Nombre comparable: la web guarda las subidas con un nombre normalizado
    ('Consolidado Nov.xlsx' -> 'Consolidado_Nov.xlsx'), y la devolución hereda
    ese nombre. Se ignoran tildes, mayúsculas, espacios y signos."""
    ascii_ = unicodedata.normalize("NFKD", nombre).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9.]+", "_", ascii_.lower()).strip("_")


def _etiqueta(codigo):
    e = dbf.EESS_POR_CODIGO.get(codigo)
    return f"{codigo} {e.nombre}" if e else f"{codigo or '(vacío)'} (fuera de la jurisdicción)"


# =========================================================================== #
# Conteo de observaciones por establecimiento
# =========================================================================== #
def _observaciones_por_eess(tipo, periodo, ruta):
    _, _, filas, resumen, _ = procesar(tipo, periodo, dt.datetime.now(), str(ruta),
                                       0.85, limpiar_horas_obs=True)
    conteo = Counter()
    registros = Counter()
    for d in filas:
        cod = dbf.normalizar_renipress(d.get("RENIPRESS"))
        clave = cod if cod in dbf.EESS_POR_CODIGO else FORANEO
        registros[clave] += 1
        conteo[clave] += len(d.get("_REGLAS", []))
    return filas, conteo, registros, resumen["total_registro"]


# =========================================================================== #
# Reincorporación
# =========================================================================== #
def reincorporar(tipo, periodo, ruta_consolidado, correcciones, ruta_salida,
                 origen="", aceptar_renombrado=False, nombre_consolidado=None):
    """Aplica `correcciones` (lista de rutas) sobre el consolidado y escribe el
    consolidado nuevo en `ruta_salida`. Devuelve un resumen sin valores."""
    if tipo not in CONFIG:
        raise ErrorReincorporacion(f"Tipo desconocido: {tipo}")
    nombre_consolidado = nombre_consolidado or Path(ruta_consolidado).name
    if Path(ruta_consolidado).suffix.lower() not in (".xlsx", ".xlsm"):
        raise ErrorReincorporacion(
            "El consolidado tiene que ser .xlsx: es el formato de trabajo. El .dbf "
            "de entrega se genera después, desde el consolidado reincorporado.")
    ahora = dt.datetime.now()

    titulo, cab, datos, otras = _leer_hoja(ruta_consolidado)
    plano = [dbf.nombre_campo(h) for h in cab]
    col = {n: i for i, n in enumerate(plano) if n}
    if "RENIPRESS" not in col:
        raise ErrorReincorporacion("El consolidado no tiene columna RENIPRESS.")
    tipos = {n: tipo_trama(h) for n, h in zip(plano, cab)}
    trama = {dbf.nombre_campo(h) for h in CONFIG[tipo]["trama"]}
    comparables = [n for n in plano if n in trama and n != "RENIPRESS"]

    # Fila de Excel -> lista de valores del consolidado (se modifican en el lugar).
    por_fila = {i + 2: fila for i, fila in enumerate(datos)}

    # Valores ajustados por el validador, por fila de origen: es lo que recibió
    # el establecimiento en la devolución.
    filas_val, antes_obs, antes_reg, antes_total = _observaciones_por_eess(
        tipo, periodo, ruta_consolidado)
    ajustada = {d["_FILA"]: d for d in filas_val}

    bitacora = []
    archivos = []
    reemplazos = {}                       # renipress -> filas nuevas

    leidas = []
    for ruta in correcciones:
        nombre = _archivo_visible(Path(ruta).name)
        try:
            if Path(ruta).suffix.lower() == ".dbf":
                # Una base completa reenviada tal como la exporta el sistema
                # del establecimiento: se lee con el lector propio.
                c_cab, c_datos, _ = dbf.leer_dbf(Path(ruta), trama=tipo)
            else:
                _, c_cab, c_datos, _ = _leer_hoja(ruta)
        except dbf.ErrorDBF as e:
            archivos.append({"archivo": nombre, "modo": "-", "estado": "rechazado",
                             "motivo": f"no se pudo leer el .dbf: {e}"})
            continue
        except Exception as e:  # noqa: BLE001
            archivos.append({"archivo": nombre, "modo": "-", "estado": "rechazado",
                             "motivo": f"no se pudo abrir: {type(e).__name__}"})
            continue
        leidas.append((nombre, c_cab, c_datos))

    # Primero las bases completas: si un establecimiento manda su base entera,
    # sus correcciones por fila en la misma pasada no se aplican.
    for nombre, c_cab, c_datos in leidas:
        c_plano = [dbf.nombre_campo(h) for h in c_cab]
        if "FILA_ORIGEN" in c_plano:
            continue
        info = {"archivo": nombre, "modo": "base completa", "estado": "rechazado"}
        archivos.append(info)
        if "RENIPRESS" not in c_plano:
            info["motivo"] = "no tiene columna RENIPRESS"
            continue
        i_ren = c_plano.index("RENIPRESS")
        filas = [f for f in c_datos if any(v not in (None, "") for v in f)]
        codigos = {dbf.normalizar_renipress(f[i_ren]) for f in filas}
        if not filas:
            info["motivo"] = "no tiene filas"
            continue
        if len(codigos) != 1:
            info["motivo"] = f"trae {len(codigos)} establecimientos distintos; debe traer uno"
            continue
        codigo = codigos.pop()
        if codigo in reemplazos:
            info["motivo"] = "otra base completa del mismo establecimiento en esta pasada"
            continue
        c_col = {n: i for i, n in enumerate(c_plano) if n}
        nuevas = [[f[c_col[n]] if n in c_col else None for n in plano] for f in filas]
        reemplazos[codigo] = nuevas
        info.update(estado="aplicado", renipress=_etiqueta(codigo),
                    agregadas=len(nuevas))

    # Después, las devoluciones corregidas.
    for nombre, c_cab, c_datos in leidas:
        c_plano = [dbf.nombre_campo(h) for h in c_cab]
        if "FILA_ORIGEN" not in c_plano:
            continue
        info = {"archivo": nombre, "modo": "devolución corregida", "estado": "rechazado",
                "celdas": 0, "filas_corregidas": 0, "rechazadas": [], "identidad": [],
                "descartadas_por_base": 0}
        archivos.append(info)
        c_col = {n: i for i, n in enumerate(c_plano) if n}
        filas = [f for f in c_datos if any(v not in (None, "") for v in f)]

        origenes = {_clave_archivo(_archivo_visible(str(f[c_col["ARCHIVO_ORIGEN"]] or "")))
                    for f in filas} if "ARCHIVO_ORIGEN" in c_col else set()
        if (origenes and origenes != {_clave_archivo(nombre_consolidado)}
                and not aceptar_renombrado):
            info["motivo"] = ("las filas vienen de otro archivo, no de este consolidado; "
                              "si la base fue renombrada, confírmalo para aplicarla")
            continue

        corregidas = set()
        for f in filas:
            fila = a_int(f[c_col["FILA_ORIGEN"]])
            ren_corr = dbf.normalizar_renipress(f[c_col["RENIPRESS"]]) \
                if "RENIPRESS" in c_col else ""
            if fila not in por_fila:
                info["rechazadas"].append((fila, "la fila no existe en el consolidado"))
                continue
            ren_cons = dbf.normalizar_renipress(por_fila[fila][col["RENIPRESS"]])
            if ren_corr != ren_cons:
                info["rechazadas"].append(
                    (fila, "el establecimiento no coincide con el de esa fila"))
                continue
            if ren_cons in reemplazos:
                info["descartadas_por_base"] += 1
                continue
            base = ajustada.get(fila, {})
            for campo in comparables:
                if campo not in c_col:
                    continue
                nuevo = f[c_col[campo]]
                referencia = base.get(campo, por_fila[fila][col[campo]])
                if _canon(nuevo, tipos[campo]) == _canon(referencia, tipos[campo]):
                    continue
                anterior = por_fila[fila][col[campo]]
                por_fila[fila][col[campo]] = nuevo
                info["celdas"] += 1
                corregidas.add(fila)
                if campo in CAMPOS_IDENTIDAD:
                    info["identidad"].append((fila, campo))
                bitacora.append([ahora, origen, nombre, "celda", fila,
                                 _etiqueta(ren_cons), campo,
                                 _texto(anterior), _texto(nuevo)])
        info["filas_corregidas"] = len(corregidas)
        info["estado"] = "aplicado" if not info["rechazadas"] else "aplicado con rechazos"

    # Reemplazo de bases completas: se quitan las filas del establecimiento y
    # se agregan las nuevas al final.
    filas_salida = []
    for nro in sorted(por_fila):
        cod = dbf.normalizar_renipress(por_fila[nro][col["RENIPRESS"]])
        if cod not in reemplazos:
            filas_salida.append(por_fila[nro])
    for codigo, nuevas in reemplazos.items():
        eliminadas = sum(1 for f in por_fila.values()
                         if dbf.normalizar_renipress(f[col["RENIPRESS"]]) == codigo)
        for info in archivos:
            if info.get("renipress") == _etiqueta(codigo):
                info["eliminadas"] = eliminadas
                bitacora.append([ahora, origen, info["archivo"], "base completa",
                                 "", _etiqueta(codigo), "*",
                                 f"{eliminadas} filas", f"{len(nuevas)} filas"])
        filas_salida.extend(nuevas)

    _escribir(ruta_salida, titulo, cab, tipos, plano, filas_salida, otras, bitacora)

    _, despues_obs, despues_reg, despues_total = _observaciones_por_eess(
        tipo, periodo, ruta_salida)
    claves = sorted(set(antes_reg) | set(despues_reg),
                    key=lambda k: (k == FORANEO, k))
    comparacion = [{"establecimiento": _etiqueta(k) if k != FORANEO
                    else "Fuera de la jurisdicción o sin RENIPRESS",
                    "antes": antes_obs[k], "despues": despues_obs[k],
                    "registros_antes": antes_reg[k], "registros_despues": despues_reg[k]}
                   for k in claves]
    return {
        "archivos": archivos,
        "cambios": len(bitacora),
        "observaciones_antes": antes_total,
        "observaciones_despues": despues_total,
        "por_establecimiento": comparacion,
        "filas_salida": len(filas_salida),
    }


def _escribir(ruta, titulo, cab, tipos, plano, filas, otras, bitacora):
    wb = Workbook()
    ws = wb.active
    ws.title = titulo                       # la hoja de datos, siempre primera
    ws.append(cab)
    formatos = {"D": "mm/dd/yy", "N": "0", "C": "@"}
    for f in filas:
        ws.append(f)
    for i, n in enumerate(plano, start=1):
        fmt = formatos.get(tipos.get(n), None)
        if fmt:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, i).number_format = fmt

    previa = otras.pop(HOJA_BITACORA, None)
    hb = wb.create_sheet(HOJA_BITACORA)
    hb.append(CABECERA_BITACORA)
    for r in (previa or [])[1:]:            # la bitácora se acumula entre pasadas
        hb.append(r)
    for r in bitacora:
        hb.append(r)
    for celda in hb[1]:
        celda.font = Font(bold=True)
    wb.save(ruta)


# =========================================================================== #
# Reporte y CLI
# =========================================================================== #
def texto_resumen(res):
    """Resumen legible, sin valores de celdas."""
    L = [f"Cambios registrados en la bitácora: {res['cambios']}",
         f"Observaciones: {res['observaciones_antes']} -> {res['observaciones_despues']}",
         ""]
    for a in res["archivos"]:
        L.append(f"[{a['estado'].upper()}] {a['archivo']} ({a['modo']})")
        if a.get("motivo"):
            L.append(f"    motivo: {a['motivo']}")
        if a["modo"] == "devolución corregida" and a["estado"] != "rechazado":
            L.append(f"    {a['celdas']} celdas en {a['filas_corregidas']} filas")
            for fila, motivo in a["rechazadas"]:
                L.append(f"    fila {fila} rechazada: {motivo}")
            for fila, campo in a["identidad"]:
                L.append(f"    fila {fila}: cambió {campo} (revisar)")
            if a["descartadas_por_base"]:
                L.append(f"    {a['descartadas_por_base']} filas descartadas: el "
                         f"establecimiento envió su base completa")
        if a["modo"] == "base completa" and a["estado"] == "aplicado":
            L.append(f"    {a['renipress']}: {a['eliminadas']} filas reemplazadas "
                     f"por {a['agregadas']}")
    L.append("")
    L.append(f"{'ESTABLECIMIENTO':<44}{'ANTES':>8}{'DESPUES':>9}")
    for e in res["por_establecimiento"]:
        L.append(f"{e['establecimiento'][:43]:<44}{e['antes']:>8}{e['despues']:>9}")
    return "\n".join(L)


def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="python -m validador_seem.reincorporacion",
        description="Reincorpora correcciones de los establecimientos al consolidado.")
    ap.add_argument("--tipo", required=True, choices=list(CONFIG))
    ap.add_argument("--periodo", required=True, help="AAAAMM")
    ap.add_argument("--consolidado", required=True, help="el .xlsx que se validó")
    ap.add_argument("--correccion", required=True, action="append",
                    help="archivo de corrección; repetible")
    ap.add_argument("--origen", default="", help="de dónde vienen las correcciones")
    ap.add_argument("--salida", default=None)
    ap.add_argument("--aceptar-renombrado", action="store_true",
                    help="aplicar aunque ARCHIVO_ORIGEN no coincida con el consolidado")
    a = ap.parse_args(argv)
    salida = a.salida or str(Path(a.consolidado).with_name(
        f"{Path(a.consolidado).stem}_reincorporado.xlsx"))
    try:
        res = reincorporar(a.tipo, a.periodo, a.consolidado, a.correccion, salida,
                           origen=a.origen, aceptar_renombrado=a.aceptar_renombrado)
    except (ErrorReincorporacion, dbf.ErrorDBF) as e:
        print(f"DETENIDO: {e}", file=sys.stderr)
        return 1
    print(texto_resumen(res))
    print(f"\nConsolidado nuevo: {salida}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
