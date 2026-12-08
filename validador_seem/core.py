#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Validador SEEM unificado — EMERGENCIAS y EGRESOS hospitalarios.

Lee una base (.dbf o .xlsx), aplica las reglas de negocio de la trama
correspondiente en el orden AJUSTES -> CORRECCIONES DE FORMATO -> CORRECCIONES
DE REGISTRO, y produce un .xlsx con la base marcada (hoja 'Sheet1', columna
OBSERVACIONES) y una hoja 'Validacion' con el resumen de correcciones.

El diccionario de datos (trama) y las reglas están INCORPORADOS en este código
(no se cargan de archivos externos). Si cambian oficialmente, se editan aquí.
El usuario solo aporta la base (.dbf/.xlsx) y los parámetros por línea de comando.

Uso:
  python validador_seem.py --tipo emergencias|egresos --periodo AAAAMM \
      --input entrada.dbf|entrada.xlsx \
      [--output salida.xlsx] \
      [--fecha-procesamiento dd/mm/aaaa] \
      [--verificar esperado.xlsx] \
      [--fuzzy 0.85] \
      [--conservar-horas-obs]      (solo emergencias)

Notas de diseño:
- RE009 ("fecha máxima aceptable = la fecha actual"): se compara SIEMPRE contra
  la fecha del sistema al ejecutar. La '--fecha-procesamiento' es solo la etiqueta
  del resumen (por defecto = hoy); no altera el umbral de RE009.
- RE006 (formato mm/dd/yy en fechas): se aplica siempre pero es cosmético; no se
  cuenta ni se lista en 'Total de Ajustes Realizados'.
- En emergencias, RE008 también vacía la hora acompañante de cada fecha anulada
  (OFECING->OHORING, OFECEGR->OHOREGR, etc.), salvo que se use
  --conservar-horas-obs. Su texto de detalle solo nombra los campos fecha.
"""

import datetime as dt
import os
import re
from difflib import SequenceMatcher

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# =========================================================================== #
# TRAMAS (diccionarios de datos) — encabezados "NOMBRE,TIPO[,LEN[,DEC]]"
# =========================================================================== #
TRAMA_EMERGENCIAS = [
    "RENIPRESS,C,10", "E_UBIG,C,6", "COD_DISA,C,2", "COD_RED,C,2", "COD_MRED,C,2",
    "FECATE,D", "HORATE,C,5", "NUMHC,C,15", "DOC_IDEN,C,11", "ETNIA,C,2",
    "FINANCIA,C,2", "SEXO,C,1", "EDAD,N,20,0", "TIPOEDAD,C,1", "NOMB,C,50",
    "APELL,C,50", "DIRECC,C,100", "UBIG_RESHA,C,6", "UBIG_PROCE,C,6",
    "ACOMPANA,C,50", "ADOC_IDEN,C,11", "MOTATEN,C,2", "SITOCURREN,C,6", "UPS,C,6",
    "CODDIAG1,C,5", "TIPDIAG1,C,1", "CODDIAG2,C,5", "TIPDIAG2,C,1", "CODDIAG3,C,5",
    "TIPDIAG3,C,1", "CODDIAG4,C,5", "TIPDIAG4,C,1", "CODCPT1,C,5", "CODCPT2,C,5",
    "CODCPT3,C,5", "CODCPT4,C,5", "CONDICION,C,1", "FECEGR,D", "HOREGR,C,5",
    "DESTINO,C,2", "DES_EESS,C,10", "DES_UPS,C,6", "CODPSAL,C,11", "OBSERV,N,20,0",
    "OFECING,D", "OHORING,C,5", "OFECEGR,D", "OHOREGR,C,5", "TOTALEST,N,20,0",
    "OCAMA,C,10", "OCODPSAL,C,11", "OCODDIAG1,C,5", "OCODDIAG2,C,5", "FECHAREG,D",
    "ESTADO,N,20,0", "PRIORIDAD,C,1", "FORM_ING,C,1",
]

TRAMA_EGRESOS = [
    "RENIPRESS,C,10", "E_UBIG,C,6", "E_CDPTO,C,2", "E_CPROV,C,2", "E_CDIST,C,2",
    "COD_DISA,C,2", "COD_RED,C,2", "COD_MRED,C,2", "NUMHC,C,15", "NOMB,C,50",
    "APELL,C,50", "DOC_IDEN,C,11", "ETNIA,C,2", "SEXO,C,1", "EDAD,N,20,0",
    "TIPOEDAD,C,1", "UBIGEO,C,6", "CDPTO,C,2", "CPROV,C,2", "CDIST,C,2",
    "FECING,D", "FECEGR,D", "TOTALEST,N,20,0", "UPS,C,6", "CONDICION,C,1",
    "FINANCIA,C,2", "CODDIAG1,C,5", "CODDIAG2,C,5", "CODDIAG3,C,5", "CODDIAG4,C,5",
    "CEMORB1,C,5", "CEMORB2,C,5", "CODCPT1,C,5", "CODCPT2,C,5", "CODCPT3,C,5",
    "CODCPT4,C,5", "ESTADIO,C,1", "VALOR_T,C,3", "VALOR_N,C,3", "VALOR_M,C,3",
    "TRATAMIEN,C,3", "PROF_PARTO,C,2", "FEC_PARTO,D", "RNVIVO,N,20,0",
    "RNMUERTO,N,20,0", "CODPSAL,C,11", "FECHAREG,D", "ESTADO,N,20,0",
]

# =========================================================================== #
# MENSAJES (textos exactos por trama). {campos} se reemplaza con la lista.
# =========================================================================== #
MSG_EMERGENCIAS = {
    "RE001": "Falta el/los campo(s): {campos}",
    "RE002": "Se omitieron el/los campo(s): {campos}",
    "RE003": "Se ordenó apropiadamente los campos para coincidir con la trama",
    "RE004": "Los siguientes campo(s) no deben estar vacios: {campos}",
    "RE005": "El nombre de los campo(s) no coinciden con la trama: {campos}",
    "RE007": "Formato de fecha ilegible en el campo {campos}",
    "RE008": "Se limpiaron las fechas de los campos {campos}",
    "RE009": "Fecha fuera de rango en el campo {campos}",
    "RE010": "FECATE posterior a FECEGR",
    "RE011": "FECEGR fuera de rango",
    "RE012": "SEXO fuera de rango (1 o 2)",
    "RE013": "EDAD fuera de rango (1 a 150)",
    "RE014": "TIPOEDAD fuera de rango (1 a 4 o 9)",
    "RE015": "UPS incorrecta (debe empezar con 23)",
    "RE016": "Se eliminaron los signos de puntuación del campo CODDIAG1",
    "RE017": "CODDIAG1 incorrecto segun sexo de PX",
    "RE018": "CODDIAG1 incorrecto para EDAD de PX",
    "RE019": "CODDIAG1 incorrecto para TIPOEDAD de PX",
    "RE020": "Se ajustó el campo TOTALEST acorde a OFECING y OFECEGR (minima estadia 1 día)",
    "RE021": "SI OBSERV es 0, TOTALEST debe ser 0 o estar vacío",
    "RE022": "SI OBSERV es 1, completar todos los campos entre OFECING y TOTALEST",
    "RE023": "Se ajusto longitud de la columna RENIPRESS a 10 caracteres",
    "RE024": ("Se asumió que los registros con prioridad 0 corresponden a ingresos "
              "fallecidos, por lo que se eliminan de la base"),
    "RE025": "Valor del campo prioridad fuera de rango (entre 1 y 4)",
}

MSG_EGRESOS = {
    "RE001": "Falta el/los campo(s): {campos}",
    "RE002": "Se omitieron el/los campo(s): {campos}",
    "RE003": "Se ordenó apropiadamente los campos para coincidir con la trama",
    "RE004": "Los siguientes campo(s) no deben estar vacios: {campos}",
    "RE005": "El nombre de los campo(s) no coinciden con la trama: {campos}",
    "RE007": "Formato de fecha ilegible en el campo {campos}",
    "RE008": "Se limpiaron las fechas de los campos {campos}",
    "RE009": "Fecha fuera de rango en el campo {campos}",
    "RE010": "FECING posterior a FECEGR",
    "RE011": "FECEGR fuera de rango",
    "RE012": "SEXO fuera de rango (1 o 2)",
    "RE013": "EDAD fuera de rango (1 a 150)",
    "RE014": "TIPOEDAD fuera de rango (1 a 4 o 9)",
    "RE015": "TOTALEST menor o igual a 0",
    "RE016": "UPS incorrecta (no empieza con 23)",
    "RE017": "Se eliminaron los signos de puntuación del campo CODDIAG1",
    "RE018": "CODDIAG1 incorrecto segun sexo de PX",
    "RE019": "CODDIAG1 incorrecto para EDAD de PX",
    "RE020": "CODDIAG1 incorrecto para TIPOEDAD de PX",
}

# =========================================================================== #
# CONFIG por tipo de base
# =========================================================================== #
CONFIG = {
    "emergencias": {
        "trama": TRAMA_EMERGENCIAS,
        "msg": MSG_EMERGENCIAS,
        "campos_fecha": ["FECATE", "FECEGR", "OFECING", "OFECEGR", "FECHAREG"],
        # RE004: PRIORIDAD y OBSERV son obligatorios en la última versión de las reglas.
        "obligatorios": ["SEXO", "EDAD", "TIPOEDAD", "E_UBIG", "FECATE", "FECEGR",
                         "UPS", "CODDIAG1", "FECHAREG", "CODPSAL", "PRIORIDAD",
                         "OBSERV"],
        "companion_hour": {"FECATE": "HORATE", "FECEGR": "HOREGR",
                           "OFECING": "OHORING", "OFECEGR": "OHOREGR"},
        "obs_span": ["OFECING", "OHORING", "OFECEGR", "OHOREGR", "TOTALEST"],
        # RE024 (ajuste): elimina las filas con PRIORIDAD = 0 (ingresos fallecidos).
        "elimina_prioridad_cero": True,
        # RE025 (registro): PRIORIDAD solo admite 1, 2, 3 o 4.
        "valida_prioridad": True,
    },
    "egresos": {
        "trama": TRAMA_EGRESOS,
        "msg": MSG_EGRESOS,
        "campos_fecha": ["FECING", "FECEGR", "FEC_PARTO", "FECHAREG"],
        "obligatorios": ["SEXO", "EDAD", "TIPOEDAD", "UBIGEO", "FECING", "FECEGR",
                         "UPS", "CODDIAG1", "FECHAREG"],
        "companion_hour": {},
        "obs_span": [],
        "elimina_prioridad_cero": False,   # egresos no tiene campo PRIORIDAD
        "valida_prioridad": False,
    },
}

FECHA_MINIMA = dt.datetime(2015, 1, 1)


# =========================================================================== #
# Utilidades
# =========================================================================== #
def nombre_real(header):
    return str(header).split(",")[0].strip()


def tipo_trama(header):
    """Devuelve el tipo (C/N/D) declarado en el encabezado tramado."""
    parts = str(header).split(",")
    return parts[1].strip().upper() if len(parts) > 1 and parts[1].strip() else "C"


def es_vacio(v):
    if v is None:
        return True
    if isinstance(v, str):
        s = v.strip()
        return s == "" or s.upper() == "NULL"
    try:
        import math
        if isinstance(v, float) and math.isnan(v):
            return True
    except Exception:  # noqa: BLE001
        pass
    return False


def a_datetime(v):
    """(datetime|None, legible:bool)."""
    if es_vacio(v):
        return None, True
    if isinstance(v, dt.datetime):
        return v, True
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day), True
    s = str(v).strip()
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d",
                "%Y-%m-%d %H:%M:%S", "%m/%d/%Y %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, fmt), True
        except ValueError:
            continue
    return None, False


def a_int(v):
    if es_vacio(v):
        return None
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return int(v)
    try:
        return int(float(str(v).strip()))
    except (ValueError, TypeError):
        return None


# =========================================================================== #
# Lectura de entrada (.dbf / .xlsx) -> (headers, filas de valores)
# =========================================================================== #
def leer_xlsx(ruta, con_filas=False):
    """(headers, datos) del primer libro. Con `con_filas`, agrega el número de
    fila de Excel de cada registro: las filas vacías se saltan, así que la
    posición en `datos` no sirve para ubicar el registro en el archivo."""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    headers = list(next(it))
    while headers and headers[-1] is None:
        headers.pop()
    ncol = len(headers)
    datos, numeros = [], []
    for nro, r in enumerate(it, start=2):        # la fila 1 es el encabezado
        if r is None or all(c is None for c in r):
            continue
        datos.append(list(r[:ncol]) + [None] * (ncol - len(r)))
        numeros.append(nro)
    wb.close()
    if con_filas:
        return [str(h) for h in headers], datos, numeros
    return [str(h) for h in headers], datos


def _trama_desde_dbf(field):
    t = field.type
    if t in ("D", "T"):
        return f"{field.name},D"
    if t in ("N", "F"):
        return f"{field.name},N,{field.length},{getattr(field, 'decimal_count', 0) or 0}"
    return f"{field.name},{t},{field.length}"


def leer_dbf(ruta, con_filas=False):
    from dbfread import DBF
    ultimo = None
    for enc in ("cp850", "latin-1"):
        try:
            tabla = DBF(ruta, encoding=enc, load=True, char_decode_errors="strict")
            _ = list(tabla)
            headers = [_trama_desde_dbf(f) for f in tabla.fields]
            nombres = [f.name for f in tabla.fields]
            datos = [[rec.get(n) for n in nombres] for rec in tabla]
            break
        except UnicodeDecodeError as e:
            ultimo = e
    else:
        tabla = DBF(ruta, encoding="latin-1", load=True, char_decode_errors="replace")
        headers = [_trama_desde_dbf(f) for f in tabla.fields]
        nombres = [f.name for f in tabla.fields]
        datos = [[rec.get(n) for n in nombres] for rec in tabla]
    if con_filas:
        # Número de registro activo (los borrados no se cuentan).
        return headers, datos, list(range(1, len(datos) + 1))
    return headers, datos


def leer_entrada(ruta, con_filas=False):
    ext = os.path.splitext(ruta)[1].lower()
    if ext == ".dbf":
        return leer_dbf(ruta, con_filas)
    if ext in (".xlsx", ".xlsm"):
        return leer_xlsx(ruta, con_filas)
    raise ValueError("La entrada debe ser .dbf o .xlsx")


# =========================================================================== #
# Encabezados: fuzzy match, asunciones, RE001/002/003/005
# =========================================================================== #
def resolver_encabezados(headers_entrada, trama, umbral):
    dicc = [nombre_real(t) for t in trama]
    ent = [nombre_real(h) for h in headers_entrada]
    dic_set = set(dicc)
    resuelto, asunciones, no_coinciden = {}, [], []
    usados = set()
    for nm in ent:
        if nm in dic_set and nm not in usados:
            resuelto[nm] = nm
            usados.add(nm)
            continue
        cand = sorted(
            [(SequenceMatcher(None, nm.upper(), dn.upper()).ratio(), dn)
             for dn in dicc if dn not in usados], reverse=True)
        if cand and cand[0][0] >= umbral and (len(cand) == 1 or cand[0][0] - cand[1][0] > 1e-9):
            resuelto[nm] = cand[0][1]
            usados.add(cand[0][1])
            asunciones.append(f"'{nm}' se asumió como '{cand[0][1]}'")
        else:
            no_coinciden.append(nm)
    presentes = set(resuelto.values())
    faltantes = [dn for dn in dicc if dn not in presentes]
    sobrantes = [nm for nm in ent if nm not in resuelto]
    orden_presente = [resuelto[nm] for nm in ent if nm in resuelto]
    orden_esperado = [dn for dn in dicc if dn in presentes]
    reordenado = orden_presente != orden_esperado
    return {"resuelto": resuelto, "asunciones": asunciones, "faltantes": faltantes,
            "sobrantes": sobrantes, "no_coinciden": no_coinciden,
            "reordenado": reordenado, "dicc": dicc, "ent": ent}


# =========================================================================== #
# Pipeline
# =========================================================================== #
def procesar(tipo, periodo, fecha_label, entradas, umbral, limpiar_horas_obs):
    cfg = CONFIG[tipo]
    trama, MSG = cfg["trama"], cfg["msg"]
    campos_fecha = cfg["campos_fecha"]
    obligatorios = cfg["obligatorios"]
    hoy = dt.datetime.combine(dt.date.today(), dt.time())   # RE009 vs fecha actual
    per_y, per_m = int(str(periodo)[:4]), int(str(periodo)[4:6])

    # Acepta una ruta única o una lista de rutas. Varios archivos del mismo tipo
    # se combinan en UNA sola base y pasan juntos por todas las reglas (útil para
    # consolidar los envíos de varios establecimientos en una sola validación).
    if isinstance(entradas, (str, bytes, os.PathLike)):
        rutas = [entradas]
    else:
        rutas = list(entradas)
    if not rutas:
        raise ValueError("Debe indicarse al menos un archivo de entrada.")

    dicc = [nombre_real(t) for t in trama]
    filas = []
    faltantes_set = set()
    sobrantes, no_coinciden, asunciones = [], [], []
    reordenado = False

    for ruta in rutas:
        headers, datos, numeros = leer_entrada(ruta, con_filas=True)
        info_i = resolver_encabezados(headers, trama, umbral)
        col_de = {}
        for k, nm in enumerate(info_i["ent"]):
            dn = info_i["resuelto"].get(nm)
            if dn is not None and dn not in col_de:
                col_de[dn] = k
        archivo = os.path.basename(str(ruta))
        for row, nro in zip(datos, numeros):
            d = {}
            for dn in dicc:
                ci = col_de.get(dn)
                d[dn] = row[ci] if (ci is not None and ci < len(row)) else None
            # Origen del registro: sobrevive a RE024, que elimina filas, y a la
            # combinación de varios archivos. No se escribe en la salida.
            d["_ARCHIVO"], d["_FILA"] = archivo, nro
            filas.append(d)
        # Consolida los hallazgos de encabezado de todos los archivos.
        faltantes_set.update(info_i["faltantes"])
        for s in info_i["sobrantes"]:
            if s not in sobrantes:
                sobrantes.append(s)
        for nc in info_i["no_coinciden"]:
            if nc not in no_coinciden:
                no_coinciden.append(nc)
        for a in info_i["asunciones"]:
            if a not in asunciones:
                asunciones.append(a)
        reordenado = reordenado or info_i["reordenado"]

    info = {
        "faltantes": [f for f in dicc if f in faltantes_set],  # en orden de trama
        "sobrantes": sobrantes,
        "no_coinciden": no_coinciden,
        "asunciones": asunciones,
        "reordenado": reordenado,
    }

    def msg(rid, campos=None):
        m = MSG[rid]
        if campos is not None:
            m = m.replace("{campos}", ", ".join(campos))
        return m

    # --------------------------- AJUSTES ---------------------------------- #
    ajustes = []   # (rulenum, texto)

    if info["reordenado"]:
        ajustes.append((3, msg("RE003")))
    if info["sobrantes"]:
        ajustes.append((2, msg("RE002", info["sobrantes"])))

    # RE024 (solo emergencias): las filas con PRIORIDAD = 0 son ingresos fallecidos
    # y NO se consideran: se eliminan de la base. Se aplica ANTES que el resto de
    # ajustes/correcciones para que esas filas no influyan en ningún conteo.
    if cfg.get("elimina_prioridad_cero") and "PRIORIDAD" in dicc:
        antes = len(filas)
        filas = [d for d in filas if a_int(d.get("PRIORIDAD")) != 0]
        eliminadas = antes - len(filas)
        if eliminadas:
            ajustes.append((24, msg("RE024")))

    # RE023 (solo emergencias): RENIPRESS -> 10 chars con ceros a la izquierda
    if tipo == "emergencias":
        re023 = False
        for d in filas:
            rv = d.get("RENIPRESS")
            if not es_vacio(rv):
                s = str(rv).strip()
                d["RENIPRESS"] = s.zfill(10) if len(s) < 10 else s
                re023 = re023 or len(s) < 10
        if re023:
            ajustes.append((23, msg("RE023")))

    # Normaliza fechas y registra ilegibles (RE007)
    ilegibles = {i: [] for i in range(len(filas))}
    for i, d in enumerate(filas):
        for f in campos_fecha:
            v = d.get(f)
            dd, ok = a_datetime(v)
            if not ok:
                ilegibles[i].append(f)
                d[f] = None
            else:
                d[f] = dd

    # RE008: fecha < 2015 -> null (+ hora acompañante en emergencias)
    campos_limpiados = []
    comp = cfg["companion_hour"]
    for f in campos_fecha:
        afectado = False
        for d in filas:
            if isinstance(d.get(f), dt.datetime) and d[f] < FECHA_MINIMA:
                d[f] = None
                afectado = True
                if limpiar_horas_obs and f in comp and comp[f] in d:
                    d[comp[f]] = None
        if afectado:
            campos_limpiados.append(f)
    if campos_limpiados:
        ajustes.append((8, msg("RE008", campos_limpiados)))

    # RE016(emerg)/RE017(egresos): eliminar puntos de CODDIAG1
    rid_puntos = "RE016" if tipo == "emergencias" else "RE017"
    num_puntos = 16 if tipo == "emergencias" else 17
    hubo_puntos = False
    for d in filas:
        v = d.get("CODDIAG1")
        if isinstance(v, str) and "." in v:
            d["CODDIAG1"] = v.replace(".", "")
            hubo_puntos = True
    if hubo_puntos:
        ajustes.append((num_puntos, msg(rid_puntos)))

    # RE020 (solo emergencias): recalcular TOTALEST tras RE008
    if tipo == "emergencias":
        re020 = False
        for d in filas:
            oi, oe, te = d.get("OFECING"), d.get("OFECEGR"), a_int(d.get("TOTALEST"))
            if isinstance(oi, dt.datetime) and isinstance(oe, dt.datetime) and te == 0:
                diff = (oe - oi).days
                d["TOTALEST"] = 1 if diff == 0 else diff
                re020 = True
        if re020:
            ajustes.append((20, msg("RE020")))

    # ---------------------- ERRORES DE FORMATO ---------------------------- #
    formato = []
    if info["faltantes"]:
        formato.append(msg("RE001", info["faltantes"]))
    if info["no_coinciden"]:
        formato.append(msg("RE005", info["no_coinciden"]))

    # -------------------- CORRECCIONES DE REGISTRO ------------------------ #
    # Se agrupa por NÚMERO DE REGLA: cada tipo de error aparece una sola vez en
    # el resumen. Para las reglas que listan campos (RE004, RE007, RE009) se
    # muestra la UNIÓN de todos los campos afectados. La cantidad sigue contando
    # instancias (cada incidencia suma 1), de modo que el total no cambia.
    # Ojo: la columna OBSERVACIONES de cada fila conserva sus campos específicos
    # (es lo que cada establecimiento necesita para corregir su propia base).
    agg, total_reg = {}, 0          # num -> {"count", "campos"(list|None), "msg"}
    for i, d in enumerate(filas):
        errs = _reglas_registro(tipo, d, i, ilegibles, msg, per_y, per_m, hoy)
        errs.sort(key=lambda x: x[0])
        d["OBSERVACIONES"] = ", ".join(m for _, m, _ in errs)
        d["_REGLAS"] = [num for num, _, _ in errs]    # para la devolución
        for num, m, campos in errs:
            total_reg += 1
            e = agg.get(num)
            if e is None:
                e = {"count": 0, "campos": None, "msg": m}
                agg[num] = e
            e["count"] += 1
            if campos:
                if e["campos"] is None:
                    e["campos"] = []
                for c in campos:
                    if c not in e["campos"]:
                        e["campos"].append(c)

    orden_dicc = {nombre: k for k, nombre in enumerate(dicc)}
    conteo_registro = []
    for num in sorted(agg):                     # por número de regla
        e = agg[num]
        if e["campos"]:
            campos_ord = sorted(e["campos"], key=lambda c: orden_dicc.get(c, 9999))
            mensaje = msg(f"RE{num:03d}", campos_ord)
        else:
            mensaje = e["msg"]
        conteo_registro.append((mensaje, e["count"]))

    # ajustes: RE006 no cuenta; ordenar por número de regla
    ajustes_ordenados = sorted(ajustes, key=lambda x: x[0])

    resumen = {
        "periodo": f"{per_y:04d}-{per_m:02d}",
        "fecha_proc": fecha_label,
        "total_registro": total_reg,
        "total_formato": len(formato),
        "total_ajustes": len(ajustes_ordenados),
        "conteo_registro": conteo_registro,
        "detalle_formato": formato,
        "detalle_ajustes": [t for _, t in ajustes_ordenados],
        "asunciones": info["asunciones"],
    }
    return trama, dicc, filas, resumen, campos_fecha


def _reglas_registro(tipo, d, i, ilegibles, msg, per_y, per_m, hoy):
    """Devuelve lista de (numero_regla, mensaje) para la fila."""
    cfg = CONFIG[tipo]
    errs = []

    # RE004
    vac = [f for f in cfg["obligatorios"] if es_vacio(d.get(f))]
    if vac:
        errs.append((4, msg("RE004", vac), vac))
    # RE007
    if ilegibles.get(i):
        errs.append((7, msg("RE007", ilegibles[i]), ilegibles[i]))
    # RE009 (vs fecha actual del sistema)
    fut = [f for f in cfg["campos_fecha"]
           if isinstance(d.get(f), dt.datetime) and d[f] > hoy]
    if fut:
        errs.append((9, msg("RE009", fut), fut))

    if tipo == "emergencias":
        fa, fe = d.get("FECATE"), d.get("FECEGR")
    else:
        fa, fe = d.get("FECING"), d.get("FECEGR")
    # RE010
    if isinstance(fa, dt.datetime) and isinstance(fe, dt.datetime) and fa > fe:
        errs.append((10, msg("RE010")))
    # RE011
    if isinstance(fe, dt.datetime) and (fe.year != per_y or fe.month != per_m):
        errs.append((11, msg("RE011")))
    # RE012
    sx = d.get("SEXO")
    if not es_vacio(sx) and str(sx).strip() not in ("1", "2"):
        errs.append((12, msg("RE012")))
    # RE013
    ed = a_int(d.get("EDAD"))
    if not es_vacio(d.get("EDAD")) and (ed is None or not (1 <= ed <= 150)):
        errs.append((13, msg("RE013")))
    # RE014
    te = d.get("TIPOEDAD")
    te_s = str(te).strip() if not es_vacio(te) else None
    if te_s is not None and te_s not in ("1", "2", "3", "4", "9"):
        errs.append((14, msg("RE014")))

    cod = d.get("CODDIAG1")
    codu = str(cod).strip().upper() if not es_vacio(cod) else ""
    tot = a_int(d.get("TOTALEST"))

    if tipo == "emergencias":
        # RE015: UPS debe empezar con "23"
        u = d.get("UPS")
        if not es_vacio(u) and not str(u).strip().startswith("23"):
            errs.append((15, msg("RE015")))
        # RE017: CODDIAG1 empieza con O -> SEXO=2
        if codu.startswith("O") and (es_vacio(sx) or str(sx).strip() != "2"):
            errs.append((17, msg("RE017")))
        # RE018: O80-O84 -> EDAD 10-50 y TIPOEDAD=1
        if codu[:3] in ("O80", "O81", "O82", "O83", "O84"):
            if not (te_s == "1" and ed is not None and 10 <= ed <= 50):
                errs.append((18, msg("RE018")))
        # RE019: CODDIAG1 empieza con P -> TIPOEDAD 2,3,4
        if codu.startswith("P") and te_s not in ("2", "3", "4"):
            errs.append((19, msg("RE019")))
        # RE021 / RE022
        obs = a_int(d.get("OBSERV"))
        if obs == 0:
            if not (tot == 0 or es_vacio(d.get("TOTALEST"))):
                errs.append((21, msg("RE021")))
        elif obs == 1:
            if any(es_vacio(d.get(f)) for f in cfg["obs_span"]) or tot == 0:
                errs.append((22, msg("RE022")))
        # RE025: PRIORIDAD solo puede ser 1, 2, 3 o 4.
        # (El vacío ya lo reporta RE004; el 0 ya no existe: RE024 eliminó esas filas.)
        if cfg.get("valida_prioridad"):
            pr = d.get("PRIORIDAD")
            if not es_vacio(pr) and str(pr).strip() not in ("1", "2", "3", "4"):
                errs.append((25, msg("RE025")))
    else:  # egresos
        # RE015: TOTALEST >= 1
        if not es_vacio(d.get("TOTALEST")) and (tot is None or tot < 1):
            errs.append((15, msg("RE015")))
        # RE016: UPS NO debe empezar con "23"
        u = d.get("UPS")
        if not es_vacio(u) and str(u).strip().startswith("23"):
            errs.append((16, msg("RE016")))
        # RE018: CODDIAG1 empieza con O -> SEXO=2
        if codu.startswith("O") and (es_vacio(sx) or str(sx).strip() != "2"):
            errs.append((18, msg("RE018")))
        # RE019: O80-O84 -> EDAD 10-50 Y TIPOEDAD=1
        if codu[:3] in ("O80", "O81", "O82", "O83", "O84"):
            if not (te_s == "1" and ed is not None and 10 <= ed <= 50):
                errs.append((19, msg("RE019")))
        # RE020: CODDIAG1 empieza con P -> TIPOEDAD 2,3,4
        if codu.startswith("P") and te_s not in ("2", "3", "4"):
            errs.append((20, msg("RE020")))
    # normaliza a (num, mensaje, campos): campos=None en reglas de mensaje fijo
    return [(e[0], e[1], e[2] if len(e) > 2 else None) for e in errs]


# =========================================================================== #
# Escritura de salida
# =========================================================================== #
FILL_ACC1 = PatternFill("solid", fgColor="156082")
FILL_ACC2 = PatternFill("solid", fgColor="E97132")
FONT_LABEL = Font(name="Aptos Narrow", size=11, color="FFFFFF")
FONT_DATA = Font(name="Arial", size=10)
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")
VCENTER = Alignment(vertical="center")
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
WRAP = Alignment(vertical="center", wrap_text=True)


def escribir_salida(ruta, trama, dicc, filas, resumen, campos_fecha):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    headers = list(trama) + ["OBSERVACIONES"]
    ws.append(headers)
    for c in ws[1]:
        c.font = FONT_DATA

    tipos = {i: tipo_trama(h) for i, h in enumerate(trama)}
    for d in filas:
        ws.append([d.get(n) for n in dicc] + [d.get("OBSERVACIONES") or None])
    for r in range(2, ws.max_row + 1):
        for i in range(len(trama)):
            cell = ws.cell(r, i + 1)
            t = tipos[i]
            if t == "D":
                cell.value = cell.value if isinstance(cell.value, dt.datetime) else None
                cell.number_format = "mm/dd/yy"
            elif t == "N":
                cell.value = a_int(cell.value)
                cell.number_format = "0"
            else:
                cell.value = None if es_vacio(cell.value) else str(cell.value)
                cell.number_format = "@"

    _escribir_validacion(wb, resumen)
    wb.save(ruta)


def _escribir_validacion(wb, s):
    ws = wb.create_sheet("Validacion")

    def label(coord, value, fill, align=VCENTER):
        c = ws[coord]
        c.value, c.fill, c.font, c.border, c.alignment = value, fill, FONT_LABEL, BOX, align
        return c

    def data(coord, value, align=VCENTER, numfmt=None):
        c = ws[coord]
        c.value, c.font, c.border, c.alignment = value, FONT_DATA, BOX, align
        if numfmt:
            c.number_format = numfmt
        return c

    ws.merge_cells("A1:H1")
    label("A1", "RESUMEN DE CORRECCIONES", FILL_ACC1, CENTER)
    label("A3", "Periodo de Reporte", FILL_ACC2)
    data("B3", s["periodo"])
    label("D3", "Fecha de Procesamiento", FILL_ACC2)
    data("E3", s["fecha_proc"], numfmt="mm-dd-yy")
    label("A5", "Total de Errores de Registros", FILL_ACC1)
    data("B5", s["total_registro"])
    label("D5", "Total de Errores de Formato", FILL_ACC1)
    data("E5", s["total_formato"])
    label("G5", "Total de Ajustes Realizados", FILL_ACC1)
    data("H5", s["total_ajustes"])
    label("A7", "Nombre de Error de Registro", FILL_ACC1)
    label("B7", "Cantidad", FILL_ACC1)
    ws.merge_cells("D7:E7")
    label("D7", "Detalle de Errores de Formato", FILL_ACC1, CENTER)
    ws.merge_cells("G7:H7")
    label("G7", "Detalle de Ajustes Realizados", FILL_ACC1, CENTER)

    r = 8
    for nombre, cant in s["conteo_registro"]:
        data(f"A{r}", nombre, align=WRAP)
        data(f"B{r}", cant)
        r += 1
    fin_reg = r
    r = 8
    for m in (s["detalle_formato"] or ["Ninguno"]):
        ws.merge_cells(f"D{r}:E{r}")
        data(f"D{r}", m, align=(CENTER if m == "Ninguno" else LEFT))
        ws[f"E{r}"].border = BOX
        r += 1
    fin_f = r
    r = 8
    for m in s["detalle_ajustes"]:
        ws.merge_cells(f"G{r}:H{r}")
        data(f"G{r}", m, align=LEFT)
        ws[f"H{r}"].border = BOX
        r += 1
    fin_a = r

    if s["asunciones"]:
        rr = max(fin_reg, fin_f, fin_a) + 1
        ws.merge_cells(f"A{rr}:H{rr}")
        label(f"A{rr}", "Asunciones de campos", FILL_ACC1, CENTER)
        rr += 1
        for a in s["asunciones"]:
            ws.merge_cells(f"A{rr}:H{rr}")
            data(f"A{rr}", a, align=LEFT)
            for col in range(2, 9):
                ws.cell(rr, col).border = BOX
            rr += 1

    for col, w in {"A": 26.14, "B": 11.43, "C": 8.43, "D": 25.43,
                   "E": 11.43, "F": 8.43, "G": 25.29, "H": 11.43}.items():
        ws.column_dimensions[col].width = w
    for rh in (1, 3, 5, 7):
        ws.row_dimensions[rh].height = 15


# =========================================================================== #
# Verificación opcional contra un archivo esperado
# =========================================================================== #
def _norm(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return ("D", v.year, v.month, v.day)
    if isinstance(v, dt.date):
        return ("D", v.year, v.month, v.day)
    if isinstance(v, float) and v == int(v):
        return int(v)
    if isinstance(v, str):
        return v.strip()
    return v


def verificar(ruta_generado, ruta_esperado):
    difs, cosmeticas = [], 0
    wb_g = load_workbook(ruta_generado, data_only=True)
    wb_e = load_workbook(ruta_esperado, data_only=True)
    for hoja in ("Sheet1", "Validacion"):
        g, e = wb_g[hoja], wb_e[hoja]
        maxr = max(g.max_row, e.max_row)
        maxc = max(g.max_column, e.max_column)
        for rr in range(1, maxr + 1):
            for cc in range(1, maxc + 1):
                vg, ve = _norm(g.cell(rr, cc).value), _norm(e.cell(rr, cc).value)
                if vg == ve:
                    continue
                # diferencias cosméticas conocidas en OBSERVACIONES (separador)
                if hoja == "Sheet1":
                    sg = str(g.cell(rr, cc).value or "").replace(", ", ",").rstrip(",")
                    se = str(e.cell(rr, cc).value or "").replace(", ", ",").rstrip(",")
                    if sg == se and sg != "":
                        cosmeticas += 1
                        continue
                difs.append((hoja, e.cell(rr, cc).coordinate, ve, vg))
    return difs, cosmeticas


# =========================================================================== #
# CLI
# =========================================================================== #
def _parse_fecha(s):
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%m/%d/%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"Fecha inválida: {s} (use dd/mm/aaaa)")
