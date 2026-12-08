"""Conversor nativo .dbf <-> .xlsx del validador SEEM.

Modulo autonomo: no importa nada del resto del paquete. Es la unica fuente
de verdad del esquema (el diccionario de trama) y el unico lector .dbf: el
validador (`core.py`) lee las bases con `leer_dbf()` y deriva sus tramas de
este diccionario, y la interfaz web lo usa para convertir. Sirve tambien para
escribir el consolidado que recibe el organismo central.

Cero red. Biblioteca estandar mas `openpyxl`.

Organizacion del modulo (la disposicion del formato esta separada de la
logica de conversion, para que mas adelante el validador pueda usar el lector
y el escritor directamente sobre memoria, sin pasar por Excel):

  Seccion 1  Esquema      diccionario de trama hardcodeado
  Seccion 2  Formato      bytes <-> estructuras (cabecera, campos, registros)
  Seccion 3  Codificacion cascada de deteccion cp850 / cp1252
  Seccion 4  Conversion   registros -> filas -> .xlsx
  Seccion 5  Reporte       hallazgos legibles de la lectura
  Seccion 6  Normalizacion nulos -> transliteracion -> ceros -> longitud
  Seccion 7  Escritura     .xlsx -> .dbf dBASE III cp850
  Seccion 8  Round-trip    relectura y comparacion exacta
  Seccion 9  Volcado       hexadecimal anotado para revision manual
  Seccion 10 Reporte       hallazgos legibles de la escritura
  Seccion 11 CLI           python -m validador_seem.dbf

INVARIANTE DEL REPORTE: el reporte NUNCA contiene valores de celdas. Solo
nombres de campo, tipos, longitudes y conteos. Es imprimible y compartible.

"""

from __future__ import annotations

import argparse
import datetime as dt
import string
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass, field as _field
from pathlib import Path

import openpyxl


# ============================================================================
# SECCION 1 — ESQUEMA: diccionario de trama hardcodeado
# ============================================================================
#
# Fuente unica de verdad: los diccionarios de trama SEEM (PDF).
# NO se usan `TRAMA_EGRESOS` / `TRAMA_EMERGENCIAS` de `core.py`: declaran las
# fechas sin longitud y todos los numericos como N,20,0.
#
# Dos desviaciones autorizadas respecto del diccionario, y solo dos.
# Cualquier tercera desviacion detiene el proceso.


@dataclass(frozen=True)
class CampoTrama:
    """Un campo del diccionario de trama."""

    nro: int
    nombre: str
    tipo: str  # 'C' | 'N' | 'D'
    longitud: int
    decimales: int = 0


# ---- Desviaciones autorizadas -------------------------------------------
# Se declaran aparte para que aparezcan en el reporte y no queden diluidas
# dentro de la tabla.
DESVIACIONES_AUTORIZADAS = {
    ("emergencias", "FECEGR"): "diccionario dice Fecha 5; longitud correcta 8",
    ("emergencias", "OFECING"): "diccionario dice Fecha 5; longitud correcta 8",
    ("emergencias", "OFECEGR"): "diccionario dice Fecha 5; longitud correcta 8",
    ("egresos", "FECHAREG"): "diccionario dice DateTime 8; se lee T, se escribe D",
    ("emergencias", "FECHAREG"): "diccionario dice DateTime 8; se lee T, se escribe D",
}

DICC_EGRESOS: tuple[CampoTrama, ...] = (
    CampoTrama(1, "RENIPRESS", "C", 10),
    CampoTrama(2, "E_UBIG", "C", 6),
    CampoTrama(3, "E_CDPTO", "C", 2),
    CampoTrama(4, "E_CPROV", "C", 2),
    CampoTrama(5, "E_CDIST", "C", 2),
    CampoTrama(6, "COD_DISA", "C", 2),
    CampoTrama(7, "COD_RED", "C", 2),
    CampoTrama(8, "COD_MRED", "C", 2),
    CampoTrama(9, "NUMHC", "C", 15),
    CampoTrama(10, "NOMB", "C", 50),
    CampoTrama(11, "APELL", "C", 50),
    CampoTrama(12, "DOC_IDEN", "C", 11),
    CampoTrama(13, "ETNIA", "C", 2),
    CampoTrama(14, "SEXO", "C", 1),
    CampoTrama(15, "EDAD", "N", 3),
    CampoTrama(16, "TIPOEDAD", "C", 1),
    CampoTrama(17, "UBIGEO", "C", 6),
    CampoTrama(18, "CDPTO", "C", 2),
    CampoTrama(19, "CPROV", "C", 2),
    CampoTrama(20, "CDIST", "C", 2),
    CampoTrama(21, "FECING", "D", 8),
    CampoTrama(22, "FECEGR", "D", 8),
    CampoTrama(23, "TOTALEST", "N", 5),
    CampoTrama(24, "UPS", "C", 6),
    CampoTrama(25, "CONDICION", "C", 1),
    CampoTrama(26, "FINANCIA", "C", 2),
    CampoTrama(27, "CODDIAG1", "C", 5),
    CampoTrama(28, "CODDIAG2", "C", 5),
    CampoTrama(29, "CODDIAG3", "C", 5),
    CampoTrama(30, "CODDIAG4", "C", 5),
    CampoTrama(31, "CEMORB1", "C", 5),
    CampoTrama(32, "CEMORB2", "C", 5),
    CampoTrama(33, "CODCPT1", "C", 5),
    CampoTrama(34, "CODCPT2", "C", 5),
    CampoTrama(35, "CODCPT3", "C", 5),
    CampoTrama(36, "CODCPT4", "C", 5),
    CampoTrama(37, "ESTADIO", "C", 1),
    CampoTrama(38, "VALOR_T", "C", 3),
    CampoTrama(39, "VALOR_N", "C", 3),
    CampoTrama(40, "VALOR_M", "C", 3),
    CampoTrama(41, "TRATAMIEN", "C", 3),
    CampoTrama(42, "PROF_PARTO", "C", 2),
    CampoTrama(43, "FEC_PARTO", "D", 8),  # decision 21 ago 2026
    CampoTrama(44, "RNVIVO", "N", 1),
    CampoTrama(45, "RNMUERTO", "N", 1),
    CampoTrama(46, "CODPSAL", "C", 11),
    CampoTrama(47, "FECHAREG", "D", 8),  # desviacion autorizada 2
    CampoTrama(48, "ESTADO", "N", 1),
)

DICC_EMERGENCIAS: tuple[CampoTrama, ...] = (
    CampoTrama(1, "RENIPRESS", "C", 10),
    CampoTrama(2, "E_UBIG", "C", 6),
    CampoTrama(3, "COD_DISA", "C", 2),
    CampoTrama(4, "COD_RED", "C", 2),
    CampoTrama(5, "COD_MRED", "C", 2),
    CampoTrama(6, "FECATE", "D", 8),
    CampoTrama(7, "HORATE", "C", 5),
    CampoTrama(8, "NUMHC", "C", 15),
    CampoTrama(9, "DOC_IDEN", "C", 11),
    CampoTrama(10, "ETNIA", "C", 2),
    CampoTrama(11, "FINANCIA", "C", 2),
    CampoTrama(12, "SEXO", "C", 1),
    CampoTrama(13, "EDAD", "N", 3),
    CampoTrama(14, "TIPOEDAD", "C", 1),
    CampoTrama(15, "NOMB", "C", 50),
    CampoTrama(16, "APELL", "C", 50),
    CampoTrama(17, "DIRECC", "C", 100),
    CampoTrama(18, "UBIG_RESHA", "C", 6),
    CampoTrama(19, "UBIG_PROCE", "C", 6),
    CampoTrama(20, "ACOMPANA", "C", 50),
    CampoTrama(21, "ADOC_IDEN", "C", 11),
    CampoTrama(22, "MOTATEN", "C", 2),
    CampoTrama(23, "SITOCURREN", "C", 6),
    CampoTrama(24, "UPS", "C", 6),
    CampoTrama(25, "CODDIAG1", "C", 5),
    CampoTrama(26, "TIPDIAG1", "C", 1),
    CampoTrama(27, "CODDIAG2", "C", 5),
    CampoTrama(28, "TIPDIAG2", "C", 1),
    CampoTrama(29, "CODDIAG3", "C", 5),
    CampoTrama(30, "TIPDIAG3", "C", 1),
    CampoTrama(31, "CODDIAG4", "C", 5),
    CampoTrama(32, "TIPDIAG4", "C", 1),
    CampoTrama(33, "CODCPT1", "C", 5),
    CampoTrama(34, "CODCPT2", "C", 5),
    CampoTrama(35, "CODCPT3", "C", 5),
    CampoTrama(36, "CODCPT4", "C", 5),
    CampoTrama(37, "CONDICION", "C", 1),
    CampoTrama(38, "FECEGR", "D", 8),  # desviacion autorizada 1
    CampoTrama(39, "HOREGR", "C", 5),
    CampoTrama(40, "DESTINO", "C", 2),
    CampoTrama(41, "DES_EESS", "C", 10),
    CampoTrama(42, "DES_UPS", "C", 6),
    CampoTrama(43, "CODPSAL", "C", 11),
    CampoTrama(44, "OBSERV", "N", 1),
    CampoTrama(45, "OFECING", "D", 8),  # desviacion autorizada 1
    CampoTrama(46, "OHORING", "C", 5),
    CampoTrama(47, "OFECEGR", "D", 8),  # desviacion autorizada 1
    CampoTrama(48, "OHOREGR", "C", 5),
    CampoTrama(49, "TOTALEST", "N", 3),
    CampoTrama(50, "OCAMA", "C", 10),
    CampoTrama(51, "OCODPSAL", "C", 11),
    CampoTrama(52, "OCODDIAG1", "C", 5),
    CampoTrama(53, "OCODDIAG2", "C", 5),
    CampoTrama(54, "FECHAREG", "D", 8),  # desviacion autorizada 2
    CampoTrama(55, "ESTADO", "N", 1),
    CampoTrama(56, "PRIORIDAD", "C", 1),
    CampoTrama(57, "FORM_ING", "C", 1),
)

DICCIONARIOS = {"egresos": DICC_EGRESOS, "emergencias": DICC_EMERGENCIAS}

# ---- Listas cerradas del catalogo de reglas ------------------------------
# Copiadas literalmente del catalogo de reglas. Las usa el escritor. No se
# infieren por tipo ni por nombre.

ES006_CEROS_IZQUIERDA = {
    "egresos": (
        "RENIPRESS", "E_UBIG", "E_CDPTO", "E_CPROV", "E_CDIST",
        "UBIGEO", "CDPTO", "CPROV", "CDIST",
        "COD_DISA", "COD_RED", "COD_MRED", "ETNIA", "FINANCIA",
    ),
    "emergencias": (
        "RENIPRESS", "DES_EESS", "E_UBIG", "UBIG_RESHA", "UBIG_PROCE",
        "SITOCURREN", "COD_DISA", "COD_RED", "COD_MRED",
        "ETNIA", "FINANCIA", "MOTATEN", "DESTINO",
    ),
}

# ES003: aqui no se trunca. Se escribe vacio.
IDENTIFICADORES = {
    "egresos": ("NUMHC", "DOC_IDEN", "CODPSAL", "RENIPRESS"),
    "emergencias": (
        "NUMHC", "DOC_IDEN", "ADOC_IDEN", "CODPSAL",
        "OCODPSAL", "RENIPRESS", "DES_EESS",
    ),
}

# Columnas que el validador agrega y que no pertenecen a la trama. El
# escritor descarta toda columna ausente del diccionario, asi que esta lista
# es documental: sirve para que el reporte diga "descartada por conocida" en
# lugar de "descartada por desconocida".
COLUMNAS_AJENAS_CONOCIDAS = ("OBSERVACIONES", "CONSTANCIA", "VALIDACION")


# ---- Registro de establecimientos de la jurisdiccion --------------------
# Jurisdiccion FICTICIA de 11 establecimientos: nombres y codigos RENIPRESS
# inventados. Conserva la estructura del caso real (6 CMI y 5 hospitales, un
# CMI que solo envia emergencias) porque los cortes por destinatario dependen
# de ella. Los codigos llevan ceros a la izquierda para que ES006 tenga algo
# que completar cuando llegan cortos.
#
# Sirve para dos cosas: marcar la salida como PARCIAL cuando falta alguno, y
# detectar una base foranea (un EESS de otra jurisdiccion).
# No son datos de pacientes.


AMBAS = ("egresos", "emergencias")


@dataclass(frozen=True)
class EESS:
    renipress: str
    nombre: str
    tipo: str  # 'CMI' | 'Hospital'
    tramas: tuple[str, ...] = AMBAS


REGISTRO_EESS: tuple[EESS, ...] = (
    # CMI 1 no envia egresos: por eso el universo es de 10 EESS en egresos y
    # 11 en emergencias.
    EESS("0099000001", "CMI 1", "CMI", ("emergencias",)),
    EESS("0099000002", "CMI 2", "CMI"),
    EESS("0099000003", "CMI 3", "CMI"),
    EESS("0099000004", "CMI 4", "CMI"),
    EESS("0099000005", "CMI 5", "CMI"),
    EESS("0099000006", "CMI 6", "CMI"),
    EESS("0099000011", "Hospital A", "Hospital"),
    EESS("0099000012", "Hospital B", "Hospital"),
    EESS("0099000013", "Hospital C", "Hospital"),
    EESS("0099000014", "Hospital D", "Hospital"),
    EESS("0099000015", "Hospital E", "Hospital"),
)


# Los esperados no dependen solo de la trama, sino del destinatario: cada
# entrega tiene su propio corte.
#
#   recepcion  todo lo que envia cada EESS. Es el universo de entrada.
#   minsa      egresos CMI + hospitales; emergencias SOLO hospitales.
#   servicios  solo CMI, en ambas tramas.
#   gestinf    todo, igual que recepcion.
#
# El .dbf solo se entrega al organismo central (corte `minsa`), asi que ese
# es el corte por defecto al escribir.
DESTINOS = ("recepcion", "minsa", "servicios", "gestinf")


def esperados_de(trama: str, destino: str = "recepcion") -> set[str]:
    """RENIPRESS que deben aparecer en una base consolidada."""
    if destino not in DESTINOS:
        raise ErrorDBF(f"Destino desconocido: {destino}. "
                       f"Opciones: {', '.join(DESTINOS)}.")
    envian = [e for e in REGISTRO_EESS if trama in e.tramas]
    if destino == "minsa" and trama == "emergencias":
        envian = [e for e in envian if e.tipo == "Hospital"]
    elif destino == "servicios":
        envian = [e for e in envian if e.tipo == "CMI"]
    return {e.renipress for e in envian}

EESS_POR_CODIGO = {e.renipress: e for e in REGISTRO_EESS}


def nombre_eess(codigo: str) -> str:
    e = EESS_POR_CODIGO.get(codigo)
    return f"{codigo} {e.nombre}" if e else f"{codigo} (FUERA DE LA JURISDICCION)"


@dataclass
class Cobertura:
    """Que establecimientos trae la base frente a los esperados."""

    presentes: list[str]
    ausentes: list[str]
    foraneos: list[str]
    sin_actividad: list[str]
    fuera_de_trama: list[str]
    total_esperado: int
    destino: str = "recepcion"

    @property
    def parcial(self) -> bool:
        return bool(self.ausentes) or bool(self.foraneos)


def evaluar_cobertura(codigos: set[str], trama: str,
                      sin_actividad: tuple[str, ...] = (),
                      destino: str = "recepcion") -> Cobertura:
    """Compara los RENIPRESS presentes contra el registro de la jurisdiccion.

    `sin_actividad` son ausencias informadas por el EESS: se reportan aparte
    de las ausencias sin explicacion, que son las que hay que reclamar.
    """
    esperados = esperados_de(trama, destino)
    presentes = sorted(c for c in codigos if c in EESS_POR_CODIGO)
    foraneos = sorted(c for c in codigos if c not in EESS_POR_CODIGO)
    fuera = sorted(c for c in presentes if c not in esperados)
    ausentes = sorted(esperados - set(sin_actividad) - set(presentes))
    return Cobertura(presentes, ausentes, foraneos, sorted(sin_actividad),
                     fuera, len(esperados), destino)

# Campos internos del formato, nunca datos.
CAMPOS_INTERNOS = {"_NULLFLAGS"}


def normalizar_renipress(valor) -> str:
    """RENIPRESS a sus 10 digitos.

    Varios EESS mandan el codigo sin los ceros a la izquierda ("99000013" en
    vez de "0099000013"). Es el mismo establecimiento, y completarlo es
    exactamente lo que hace ES006 al escribir. Comparar en crudo contra el
    registro de la jurisdiccion convierte a ese EESS en una base foranea.
    """
    t = str(valor or "").strip()
    return t.rjust(10, "0") if t.isdigit() and len(t) < 10 else t


def campos_por_nombre(trama: str) -> dict[str, CampoTrama]:
    return {c.nombre: c for c in DICCIONARIOS[trama]}


def nombre_campo(encabezado: object) -> str:
    """Nombre plano de un encabezado tramado.

    Equivalente a `nombre_real()` de core.py: del encabezado se toma SOLO el
    nombre. El tipo y la longitud que declare (`FECING,D`, `EDAD,N,20,0`) se
    ignoran: el esquema sale del diccionario.
    """
    return str(encabezado or "").split(",")[0].strip().upper()


# ---- Deteccion de trama por firma de campos ------------------------------

_FIRMA = {
    "egresos": {"CEMORB1", "RNVIVO", "RNMUERTO", "PROF_PARTO", "FECING"},
    "emergencias": {"PRIORIDAD", "HORATE", "MOTATEN", "FORM_ING", "OCAMA"},
}


def detectar_trama(nombres: list[str]) -> tuple[str | None, dict[str, int]]:
    """Devuelve (trama, puntajes) segun la firma de campos presentes."""
    presentes = {n.upper() for n in nombres}
    puntajes = {t: len(f & presentes) for t, f in _FIRMA.items()}
    mejor = max(puntajes, key=lambda t: puntajes[t])
    otro = min(puntajes, key=lambda t: puntajes[t])
    if puntajes[mejor] >= 3 and puntajes[mejor] > puntajes[otro]:
        return mejor, puntajes
    return None, puntajes


# ============================================================================
# SECCION 2 — FORMATO: disposicion de bytes
# ============================================================================


class ErrorDBF(Exception):
    """Fallo ruidoso. El archivo no se procesa (invariante 7)."""


VERSIONES = {
    0x02: "FoxBASE",
    0x03: "dBASE III sin memo",
    0x04: "dBASE IV sin memo",
    0x05: "dBASE V sin memo",
    0x30: "Visual FoxPro",
    0x31: "Visual FoxPro con autoincremento",
    0x32: "Visual FoxPro con varchar",
    0x43: "dBASE IV con tabla SQL",
    0x83: "dBASE III con memo (.dbt)",
    0x8B: "dBASE IV con memo",
    0xF5: "FoxPro con memo",
}

ES_VFP = {0x30, 0x31, 0x32}

CODEPAGE_POR_BYTE = {
    0x00: None,  # no declarada
    0x01: "cp437",
    0x02: "cp850",
    0x03: "cp1252",
    0x64: "cp852",
    0x65: "cp865",
    0x66: "cp866",
    0x67: "cp861",
    0x6A: "cp737",
    0x6B: "cp857",
    0x78: "cp950",
    0x79: "cp949",
    0x7A: "cp936",
    0x7B: "cp932",
    0x7C: "cp874",
    0x86: "cp737",
    0x87: "cp852",
    0x88: "cp857",
    0xC8: "cp1250",
    0xC9: "cp1251",
    0xCA: "cp1254",
    0xCB: "cp1253",
}

BYTE_POR_CODEPAGE = {"cp850": 0x02, "cp1252": 0x03, "cp437": 0x01}

TIPOS_SOPORTADOS = {"C", "N", "D", "T", "L", "F", "0"}


@dataclass(frozen=True)
class CampoDBF:
    """Campo tal como lo declara el archivo. No se corrige."""

    nombre: str
    tipo: str
    longitud: int
    decimales: int
    desplazamiento: int  # dentro del registro, sin contar el byte de borrado

    @property
    def es_interno(self) -> bool:
        return self.nombre.upper() in CAMPOS_INTERNOS or self.tipo == "0"


@dataclass
class CabeceraDBF:
    version: int
    anio_bruto: int
    mes: int
    dia: int
    n_registros: int
    hdrlen: int
    reclen: int
    byte_codepage: int

    @property
    def es_vfp(self) -> bool:
        return self.version in ES_VFP

    @property
    def descripcion_version(self) -> str:
        return VERSIONES.get(self.version, f"desconocida (0x{self.version:02X})")

    @property
    def codepage_declarada(self) -> str | None:
        return CODEPAGE_POR_BYTE.get(self.byte_codepage)


def _parece_utf16(bruto: bytes) -> bool:
    """Firma de una recodificacion UTF-16 previa a la recepcion.

    No se repara (decision cerrada): se reporta como archivo ilegible.
    """
    if len(bruto) < 64:
        return False
    impares = bruto[1:64:2]
    return impares.count(0) >= len(impares) * 0.9


def _limpiar_relleno(bruto: bytes) -> bytes:
    """Quita relleno de bytes nulos y espacios de un valor de campo.

    Algunos sistemas de origen rellenan campos N y D con \\x00 en vez de
    espacios. El archivo esta sano; es el lector el que tiene que limpiar.
    """
    return bruto.replace(b"\x00", b"").strip()


def parsear_cabecera(bruto: bytes) -> CabeceraDBF:
    if len(bruto) < 32:
        raise ErrorDBF("El archivo mide menos de 32 bytes: no tiene cabecera.")
    if _parece_utf16(bruto):
        raise ErrorDBF(
            "Archivo ilegible: firma de recodificacion UTF-16. No se repara. "
            "Corresponde avisar al EESS para que reenvie el .dbf original."
        )
    cab = CabeceraDBF(
        version=bruto[0],
        anio_bruto=bruto[1],
        mes=bruto[2],
        dia=bruto[3],
        n_registros=int.from_bytes(bruto[4:8], "little"),
        hdrlen=int.from_bytes(bruto[8:10], "little"),
        reclen=int.from_bytes(bruto[10:12], "little"),
        byte_codepage=bruto[29],
    )
    if cab.hdrlen < 33 or cab.reclen < 1:
        raise ErrorDBF(
            f"Cabecera incoherente: hdrlen={cab.hdrlen}, reclen={cab.reclen}."
        )
    if cab.hdrlen > len(bruto):
        raise ErrorDBF(
            f"Cabecera declara hdrlen={cab.hdrlen} y el archivo mide "
            f"{len(bruto)} bytes: archivo truncado."
        )
    return cab


def parsear_campos(bruto: bytes, cab: CabeceraDBF) -> list[CampoDBF]:
    """Descriptores de 32 bytes hasta el terminador 0x0D."""
    campos: list[CampoDBF] = []
    desplazamiento = 0
    pos = 32
    while pos + 1 <= len(bruto):
        if bruto[pos] == 0x0D:
            break
        if pos + 32 > len(bruto) or pos + 32 > cab.hdrlen:
            raise ErrorDBF(
                "No se encontro el terminador de descriptores (0x0D) dentro "
                "de la cabecera."
            )
        d = bruto[pos:pos + 32]
        nombre = d[0:11].split(b"\x00")[0].decode("ascii", "replace").strip()
        tipo = chr(d[11])
        longitud = d[16]
        decimales = d[17]
        if tipo not in TIPOS_SOPORTADOS:
            raise ErrorDBF(
                f"Campo '{nombre}': tipo '{tipo}' no soportado. Tipos "
                f"admitidos: C, N, F, D, T, L. Detener y decidir; no resolver "
                f"sobre la marcha."
            )
        campos.append(CampoDBF(nombre, tipo, longitud, decimales, desplazamiento))
        desplazamiento += longitud
        pos += 32
    else:
        raise ErrorDBF("Cabecera sin terminador de descriptores (0x0D).")
    if not campos:
        raise ErrorDBF("La cabecera no declara ningun campo.")
    return campos


# ============================================================================
# SECCION 3 — CODIFICACION
# ============================================================================
#
# cp850 y cp1252 conviven entre establecimientos y casi nadie declara el
# byte 29. Cascada: (a) declarada, (b) cp850 estricto y despues cp1252
# estricto, (c) verificacion por contenido SIEMPRE.
#
# Nunca latin-1 (mapea los 256 bytes y no detecta nada) ni errors="replace"
# (corrompe en silencio).

CANDIDATAS = ("cp850", "cp1252")

_REPERTORIO = set(
    string.ascii_letters
    + string.digits
    + " \t\r\n"
    + ".,;:-_/\\()[]{}'\"#&%$@+*=<>!?|~^`"
    + "ÁÉÍÓÚÜÑáéíóúüñ"
    + "ÀÈÌÒÙàèìòùÂÊÎÔÛâêîôûÄËÏÖäëïö"
    + "ÇçªºÓ°·¿¡€£"
)

# NO existe un byte que pruebe cp1252: cp850 define los 256, y 0xD1 ahi es
# 'Ð' — raro en castellano, pero legal. Lo unico que prueba algo es un byte
# INDEFINIDO en cp1252 (0x81, 0x8D, 0x8F, 0x90, 0x9D), que descarta esa
# pagina; de eso ya se encarga la decodificacion estricta.
#
# Por lo tanto la mezcla no se detecta con bytes testigo sino por la TASA de
# caracteres fuera de repertorio que deja la mejor pagina posible: un archivo
# sano deja unos pocos aislados; un consolidado armado concatenando bytes de
# EESS distintos deja una fraccion grande, haga lo que haga el lector.
UMBRAL_MIXTO_RATIO = 0.02
UMBRAL_MIXTO_ABSOLUTO = 20


@dataclass
class ResultadoCodificacion:
    codificacion: str
    como: str  # texto legible para el reporte
    anomalias: dict[str, int]  # codificacion -> caracteres fuera de repertorio
    contradice_declaracion: bool = False
    evidencia_mixta: bool = False
    bytes_altos: int = 0
    # byte -> (caracter que produce la pagina elegida, cuantas veces aparece)
    bytes_anomalos: dict = _field(default_factory=dict)


def _bytes_de_texto(datos: bytes, campos: list[CampoDBF], reclen: int,
                    n_registros: int) -> Counter:
    """Cuenta los bytes >= 0x80 presentes en los campos de texto.

    En una pagina de un solo byte cada byte se mapea a un caracter con
    independencia del contexto, asi que contar bytes distintos basta para
    puntuar la codificacion de forma exacta y barata.
    """
    crudo: Counter = Counter()
    textuales = [c for c in campos if c.tipo in ("C", "M") and not c.es_interno]
    for i in range(n_registros):
        base = i * reclen + 1
        for c in textuales:
            ini = base + c.desplazamiento
            crudo.update(datos[ini:ini + c.longitud])
    return Counter({b: n for b, n in crudo.items() if b >= 0x80})


def resolver_codificacion(conteo: Counter, declarada: str | None,
                          forzada: str | None = None) -> ResultadoCodificacion:
    if forzada:
        return ResultadoCodificacion(
            codificacion=forzada,
            como=f"forzada por el operador ({forzada})",
            anomalias={},
            bytes_altos=sum(conteo.values()),
        )

    presentes = sorted(conteo)
    bytes_altos = sum(conteo.values())

    if not presentes:
        elegida = declarada or "cp850"
        como = (
            f"sin evidencia: el archivo es ASCII puro. Se usa "
            f"{'la declarada' if declarada else 'cp850 por defecto'}."
        )
        return ResultadoCodificacion(elegida, como, {}, bytes_altos=0)

    candidatas = list(CANDIDATAS)
    if declarada and declarada not in candidatas:
        candidatas.insert(0, declarada)

    viables: dict[str, int] = {}
    anomalos: dict[str, dict] = {}
    for enc in candidatas:
        anomalias = 0
        detalle: dict = {}
        try:
            for b, n in conteo.items():
                ch = bytes([b]).decode(enc)  # strict
                if ch not in _REPERTORIO:
                    anomalias += n
                    detalle[b] = (ch, n)
        except UnicodeDecodeError:
            continue  # byte indefinido en esa pagina: descartada
        viables[enc] = anomalias
        anomalos[enc] = detalle

    if not viables:
        raise ErrorDBF(
            "Ninguna pagina de codigos decodifica el archivo en modo estricto "
            f"(probadas: {', '.join(candidatas)}). Bytes altos presentes: "
            f"{', '.join(f'0x{b:02X}' for b in presentes)}. Detener y revisar."
        )

    mejor = min(viables, key=lambda e: (viables[e], CANDIDATAS.index(e)
                                        if e in CANDIDATAS else 9))
    contradice = False

    if declarada:
        if declarada in viables and viables[declarada] <= viables[mejor]:
            elegida = declarada
            como = (
                f"declarada en el byte 29 ({declarada}) y confirmada por "
                f"contenido ({viables[declarada]} caracteres fuera de "
                f"repertorio)"
            )
        else:
            elegida = mejor
            contradice = True
            declarada_txt = (
                f"{viables[declarada]} anomalias" if declarada in viables
                else "no decodifica en estricto"
            )
            como = (
                f"declarada {declarada} ({declarada_txt}) CONTRADICHA por el "
                f"contenido; se usa {mejor} ({viables[mejor]} anomalias)"
            )
    else:
        elegida = mejor
        # Se nombran TODAS las candidatas, tambien las que quedaron fuera por
        # no decodificar en estricto: esa descalificacion es la evidencia mas
        # fuerte que hay y antes desaparecia del reporte.
        rivales = []
        for e in candidatas:
            if e == mejor:
                continue
            if e in viables:
                rivales.append(f"{e} ({viables[e]} anomalias)")
            else:
                rivales.append(f"{e} (NO decodifica en estricto)")
        como = (
            f"no declarada (byte 29 = 0x00); detectada por contenido: {mejor} "
            f"({viables[mejor]} caracteres fuera de repertorio) frente a "
            + ", ".join(rivales)
        )

    # La sospecha de mezcla sale de lo que la pagina elegida NO logra
    # explicar. Pocos caracteres raros son registros sucios; una fraccion
    # grande significa que ninguna pagina unica describe el archivo.
    n_anomalias = viables[elegida]
    ratio = n_anomalias / bytes_altos if bytes_altos else 0.0
    mixta = (n_anomalias >= UMBRAL_MIXTO_ABSOLUTO
             and ratio > UMBRAL_MIXTO_RATIO)

    return ResultadoCodificacion(
        codificacion=elegida,
        como=como,
        anomalias=viables,
        contradice_declaracion=contradice,
        evidencia_mixta=mixta,
        bytes_altos=bytes_altos,
        bytes_anomalos=anomalos.get(elegida, {}),
    )


# ============================================================================
# SECCION 4 — CONVERSION
# ============================================================================


@dataclass
class Hallazgo:
    codigo: str
    severidad: str  # 'info' | 'advertencia' | 'grave'
    campo: str
    detalle: str


@dataclass
class InformeCampo:
    """Diccionario vs. declarado vs. usado. Nunca contiene valores."""

    nombre: str
    tipo_declarado: str
    long_declarada: int
    tipo_diccionario: str | None
    long_diccionario: int | None
    long_maxima_usada: int = 0
    no_vacios: int = 0


@dataclass
class ReporteLectura:
    archivo: str
    trama: str | None = None
    version: str = ""
    codificacion: str = ""
    como_codificacion: str = ""
    n_registros_cabecera: int = 0
    n_registros_leidos: int = 0
    n_borrados: int = 0
    reclen_declarado: int = 0
    reclen_calculado: int = 0
    cobertura: Cobertura | None = None
    hallazgos: list[Hallazgo] = _field(default_factory=list)
    campos: list[InformeCampo] = _field(default_factory=list)
    ajustes: Counter = _field(default_factory=Counter)

    def agregar(self, codigo, severidad, campo, detalle):
        self.hallazgos.append(Hallazgo(codigo, severidad, campo, detalle))


def _jdn_a_fecha(jdn: int) -> dt.date:
    """Dia juliano -> fecha gregoriana. Tipo T de FoxPro."""
    a = jdn + 32044
    b = (4 * a + 3) // 146097
    c = a - (146097 * b) // 4
    d = (4 * c + 3) // 1461
    e = c - (1461 * d) // 4
    m = (5 * e + 2) // 153
    dia = e - (153 * m + 2) // 5 + 1
    mes = m + 3 - 12 * (m // 10)
    anio = 100 * b + d - 4800 + m // 10
    return dt.date(anio, mes, dia)


def _convertir(campo: CampoDBF, bruto: bytes, codificacion: str,
               rep: ReporteLectura):
    """Un valor crudo -> valor Python. Fiel: no corrige, reporta."""
    if campo.tipo == "C":
        try:
            texto = bruto.decode(codificacion)
        except UnicodeDecodeError:
            raise ErrorDBF(
                f"Campo '{campo.nombre}': un valor no decodifica en "
                f"{codificacion}. Detener."
            )
        return texto.replace("\x00", "").strip()

    if campo.tipo in ("N", "F"):
        crudo = _limpiar_relleno(bruto)
        if not crudo:
            return None
        texto = crudo.decode("ascii", "replace")
        try:
            if campo.decimales > 0 or "." in texto:
                return float(texto)
            return int(texto)
        except ValueError:
            rep.ajustes[f"{campo.nombre}: numerico ilegible"] += 1
            return texto  # se conserva tal cual; el validador decide

    if campo.tipo == "D":
        crudo = _limpiar_relleno(bruto)
        if not crudo or crudo == b"0" * len(crudo):
            return None
        texto = crudo.decode("ascii", "replace")
        try:
            return dt.date(int(texto[0:4]), int(texto[4:6]), int(texto[6:8]))
        except (ValueError, IndexError):
            rep.ajustes[f"{campo.nombre}: fecha ilegible"] += 1
            return texto

    if campo.tipo == "T":
        if len(bruto) < 8 or bruto == b"\x00" * 8 or _limpiar_relleno(bruto) == b"":
            return None
        jdn = int.from_bytes(bruto[0:4], "little")
        ms = int.from_bytes(bruto[4:8], "little")
        if jdn == 0:
            return None
        try:
            fecha = _jdn_a_fecha(jdn)
        except ValueError:
            rep.ajustes[f"{campo.nombre}: DateTime ilegible"] += 1
            return None
        if ms:
            rep.ajustes[f"{campo.nombre}: hora descartada al convertir T a D"] += 1
        return fecha  # date, nunca datetime

    if campo.tipo == "L":
        ch = bruto[:1].decode("ascii", "replace").upper()
        if ch in ("T", "Y"):
            return True
        if ch in ("F", "N"):
            return False
        return None

    raise ErrorDBF(f"Campo '{campo.nombre}': tipo '{campo.tipo}' sin conversion.")


def leer_dbf(ruta: Path, trama: str | None = None,
             forzar_codificacion: str | None = None,
             sin_actividad: tuple[str, ...] = (),
             destino: str = "recepcion"
             ) -> tuple[list[str], list[list], ReporteLectura]:
    """Lee un .dbf. Devuelve (encabezados, filas, reporte).

    Fiel: conserva el orden y los nombres de campo del archivo, y reporta
    toda divergencia contra el diccionario. Corregir es trabajo del
    validador.
    """
    bruto = ruta.read_bytes()
    rep = ReporteLectura(archivo=ruta.name)

    cab = parsear_cabecera(bruto)
    rep.version = f"0x{cab.version:02X} — {cab.descripcion_version}"
    rep.n_registros_cabecera = cab.n_registros
    rep.reclen_declarado = cab.reclen

    campos_todos = parsear_campos(bruto, cab)
    internos = [c for c in campos_todos if c.es_interno]
    campos = [c for c in campos_todos if not c.es_interno]
    for c in internos:
        rep.agregar("ES004", "info", c.nombre,
                    "campo interno del formato: excluido del recuento")

    # Coherencia de reclen: 1 byte de borrado + suma de longitudes.
    # Si reclen sobra, son bytes de relleno al final de cada registro y la
    # lectura sigue siendo correcta (los desplazamientos son relativos al
    # inicio del registro). Si reclen falta, el layout esta roto y todos los
    # registros quedan desalineados: se detiene.
    rep.reclen_calculado = 1 + sum(c.longitud for c in campos_todos)
    if cab.reclen < rep.reclen_calculado:
        raise ErrorDBF(
            f"reclen declarado ({cab.reclen}) menor que 1 + suma de "
            f"longitudes ({rep.reclen_calculado}). Los registros quedarian "
            f"desalineados. No se convierte."
        )
    if cab.reclen > rep.reclen_calculado:
        rep.agregar(
            "EST-RECLEN", "advertencia", "-",
            f"reclen declarado {cab.reclen} > 1 + suma de longitudes "
            f"({rep.reclen_calculado}): {cab.reclen - rep.reclen_calculado} "
            f"bytes de relleno al final de cada registro, se ignoran"
        )

    duplicados = [n for n, k in Counter(c.nombre.upper() for c in campos).items()
                  if k > 1]
    for n in duplicados:
        rep.agregar("EST-DUPLICADO", "grave", n,
                    "el archivo declara este campo mas de una vez")

    if cab.es_vfp:
        rep.agregar(
            "EST-VFP", "info", "-",
            f"Visual FoxPro: la zona de datos arranca en hdrlen={cab.hdrlen}, "
            f"no en el terminador+1"
        )

    # --- Zona de datos: se recorre por tamano real, no por lo declarado.
    datos = bruto[cab.hdrlen:]
    posibles = len(datos) // cab.reclen
    n_recorrer = posibles  # se recorre lo que hay, no lo que se declara

    # La zona de datos debe ser un multiplo exacto de reclen (mas, a lo sumo,
    # la marca de fin 0x1A). Si no lo es, reclen no describe este archivo.
    residuo = len(datos) % cab.reclen
    if residuo not in (0, 1):
        rep.agregar(
            "EST-TAMANO", "grave", "-",
            f"la zona de datos mide {len(datos)} bytes, que no es multiplo de "
            f"reclen={cab.reclen} (sobran {residuo}). El ancho de registro no "
            f"describe este archivo."
        )

    activos: list[int] = []
    borrados = 0
    for i in range(n_recorrer):
        marca = datos[i * cab.reclen]
        if marca == 0x20:
            activos.append(i)
        elif marca == 0x2A:
            borrados += 1
        elif marca == 0x1A:
            break
        else:
            rep.agregar(
                "EST-MARCA", "grave", "-",
                f"registro {i + 1}: marca de borrado inesperada "
                f"0x{marca:02X}. Se detiene el recorrido en ese punto."
            )
            break
    rep.n_borrados = borrados
    rep.n_registros_leidos = len(activos)
    if len(activos) + borrados != cab.n_registros:
        rep.agregar(
            "EST-CONTEO", "grave", "-",
            f"la cabecera declara {cab.n_registros} registros y se "
            f"recorrieron {len(activos) + borrados} ({len(activos)} activos + "
            f"{borrados} borrados). Perdida o exceso de registros: no usar la "
            f"salida sin resolver esto."
        )
    if borrados:
        rep.agregar("EST-BORRADOS", "advertencia", "-",
                    f"{borrados} registros marcados como borrados: se saltan")

    # --- Codificacion (verificacion por contenido siempre)
    conteo = _bytes_de_texto(datos, campos, cab.reclen, n_recorrer)
    res = resolver_codificacion(conteo, cab.codepage_declarada, forzar_codificacion)
    rep.codificacion = res.codificacion
    rep.como_codificacion = res.como
    if res.contradice_declaracion:
        rep.agregar("ES005", "grave", "-",
                    "la pagina declarada en el byte 29 contradice el contenido")
    if res.bytes_anomalos:
        detalle = ", ".join(
            f"0x{b:02X} ('{ch}') x{n}"
            for b, (ch, n) in sorted(res.bytes_anomalos.items())
        )
        total = sum(n for _, n in res.bytes_anomalos.values())
        if res.evidencia_mixta:
            rep.agregar(
                "ES005", "grave", "-",
                f"encoding MIXTO: con {res.codificacion}, la mejor pagina "
                f"posible, quedan {total} caracteres fuera del repertorio "
                f"sobre {res.bytes_altos} bytes altos "
                f"({total / res.bytes_altos:.1%}). Ninguna pagina unica "
                f"describe este archivo: firma de un consolidado armado "
                f"concatenando bytes crudos de EESS distintos. {detalle}"
            )
        else:
            rep.agregar(
                "ES005", "advertencia", "-",
                f"{total} caracteres fuera del repertorio esperado sobre "
                f"{res.bytes_altos} bytes altos "
                f"({total / res.bytes_altos:.2%}): pocos y aislados, la pagina "
                f"{res.codificacion} no esta en duda. Son registros sucios en "
                f"origen. {detalle}"
            )

    # --- Trama
    nombres = [c.nombre for c in campos]
    if trama is None:
        trama, puntajes = detectar_trama(nombres)
        if trama is None:
            raise ErrorDBF(
                f"No se pudo determinar la trama por firma de campos "
                f"(puntajes: {puntajes}). Indicar --trama explicitamente."
            )
    rep.trama = trama
    dicc = campos_por_nombre(trama)

    # --- Divergencias estructurales contra el diccionario
    informes = {}
    for c in campos:
        d = dicc.get(c.nombre.upper())
        inf = InformeCampo(
            nombre=c.nombre,
            tipo_declarado=c.tipo,
            long_declarada=c.longitud,
            tipo_diccionario=d.tipo if d else None,
            long_diccionario=d.longitud if d else None,
        )
        informes[c.nombre] = inf
        if d is None:
            rep.agregar("ES001", "advertencia", c.nombre,
                        "campo ausente del diccionario de la trama")
            continue
        if c.longitud != d.longitud:
            rep.agregar(
                "ES001", "advertencia", c.nombre,
                f"longitud declarada {c.longitud}, diccionario {d.longitud}"
            )
        tipo_equiv = {"T": "D", "F": "N"}.get(c.tipo, c.tipo)
        if tipo_equiv != d.tipo:
            rep.agregar(
                "ES004", "advertencia", c.nombre,
                f"tipo declarado {c.tipo}, diccionario {d.tipo}"
            )
        elif c.tipo == "T":
            rep.agregar("ES004", "info", c.nombre,
                        "tipo T (DateTime binario) leido como fecha")

    faltantes = [d.nombre for d in DICCIONARIOS[trama]
                 if d.nombre not in {c.nombre.upper() for c in campos}]
    for f in faltantes:
        rep.agregar("ES001", "advertencia", f,
                    "campo del diccionario ausente en el archivo")

    # --- Registros
    filas: list[list] = []
    idx_renipress = next(
        (k for k, c in enumerate(campos) if c.nombre.upper() == "RENIPRESS"), None
    )
    eess = set()
    renipress_cortos = 0
    for i in activos:
        base = i * cab.reclen + 1
        fila = []
        for c in campos:
            crudo = datos[base + c.desplazamiento:base + c.desplazamiento + c.longitud]
            v = _convertir(c, crudo, res.codificacion, rep)
            fila.append(v)
            inf = informes[c.nombre]
            if v is not None and v != "":
                inf.no_vacios += 1
                # La longitud usada solo es comparable con la del diccionario
                # en C y N; en D y T el ancho es fijo de 8 bytes.
                if c.tipo in ("C", "N", "F"):
                    inf.long_maxima_usada = max(inf.long_maxima_usada, len(str(v)))
        if idx_renipress is not None and fila[idx_renipress]:
            crudo_cod = str(fila[idx_renipress]).strip()
            cod = normalizar_renipress(crudo_cod)
            if cod != crudo_cod:
                renipress_cortos += 1
            eess.add(cod)
        filas.append(fila)

    rep.campos = list(informes.values())
    if renipress_cortos:
        rep.agregar(
            "ES006", "advertencia", "RENIPRESS",
            f"{renipress_cortos} registros traen el codigo sin los ceros a la "
            f"izquierda; se completan a 10 digitos para compararlos con el "
            f"registro de la jurisdiccion. El escritor los completa igual."
        )
    rep.cobertura = evaluar_cobertura(eess, trama, sin_actividad, destino)
    for c in rep.cobertura.foraneos:
        rep.agregar("EST-JURISDICCION", "grave", "-",
                    f"RENIPRESS {c} no pertenece a la jurisdiccion")

    # ES002 informativo: angosto y saturado = truncamiento en origen.
    for inf in rep.campos:
        if (inf.long_diccionario and inf.long_declarada < inf.long_diccionario
                and inf.no_vacios and inf.long_maxima_usada == inf.long_declarada):
            rep.agregar(
                "ES002", "advertencia", inf.nombre,
                f"declara {inf.long_declarada} (diccionario "
                f"{inf.long_diccionario}) y satura esa longitud en "
                f"{inf.no_vacios} registros: posible truncamiento en origen"
            )

    return nombres, filas, rep


def escribir_xlsx(ruta: Path, encabezados: list[str], filas: list[list]) -> None:
    """Escribe el .xlsx que consume el validador. Encabezados planos."""
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Sheet1")
    ws.append(encabezados)
    for fila in filas:
        ws.append(fila)
    wb.save(ruta)


# ============================================================================
# SECCION 5 — REPORTE
# ============================================================================

_SEP = "=" * 78
_SUB = "-" * 78


def _resumen_eess(cob: Cobertura) -> str:
    if len(cob.presentes) == 1 and not cob.foraneos:
        return f"1 — {nombre_eess(cob.presentes[0])}"
    return f"{len(cob.presentes)} de {cob.total_esperado}"


def _bloque_cobertura(cob: Cobertura | None) -> list[str]:
    """Detalle de cobertura. En una base de un solo EESS no tiene sentido
    listar los otros diez como ausentes: eso es ruido, no informacion."""
    if cob is None:
        return []
    if len(cob.presentes) == 1 and not cob.foraneos:
        return []
    if not (cob.ausentes or cob.sin_actividad or cob.foraneos
            or cob.fuera_de_trama):
        return []
    L = [_SUB, "COBERTURA DE ESTABLECIMIENTOS", _SUB]
    for c in cob.foraneos:
        L.append(f"  FORANEO           {nombre_eess(c)}")
    for c in cob.fuera_de_trama:
        L.append(f"  INESPERADO        {nombre_eess(c)}: no corresponde al "
                 f"corte '{cob.destino}'")
    for c in cob.sin_actividad:
        L.append(f"  sin actividad     {nombre_eess(c)} (informado)")
    for c in cob.ausentes:
        L.append(f"  AUSENTE           {nombre_eess(c)}")
    return L + [""]


def texto_reporte(rep: ReporteLectura, salida: Path | None = None) -> str:
    L = [_SEP, f"CONVERSION .dbf -> .xlsx   {rep.archivo}", _SEP, ""]
    L.append(f"  Trama                 : {rep.trama}")
    L.append(f"  Version               : {rep.version}")
    L.append(f"  Codificacion          : {rep.codificacion}")
    L.append(f"  Como se determino     : {rep.como_codificacion}")
    L.append(f"  Registros (cabecera)  : {rep.n_registros_cabecera}")
    L.append(f"  Registros leidos      : {rep.n_registros_leidos}")
    L.append(f"  Registros borrados    : {rep.n_borrados} (saltados)")
    L.append(f"  reclen decl./calc.    : {rep.reclen_declarado} / "
             f"{rep.reclen_calculado}")
    cob = rep.cobertura
    if cob:
        L.append(f"  Corte / destinatario  : {cob.destino}")
        L.append(f"  Establecimientos      : {_resumen_eess(cob)}")
        L.append(f"  Estado de la salida   : "
                 f"{'PARCIAL' if cob.parcial else 'COMPLETA'}")
    if salida:
        L.append(f"  Salida                : {salida.name}")
    L.append("")

    L += _bloque_cobertura(cob)

    graves = [h for h in rep.hallazgos if h.severidad == "grave"]
    advs = [h for h in rep.hallazgos if h.severidad == "advertencia"]
    infos = [h for h in rep.hallazgos if h.severidad == "info"]

    for titulo, grupo in (("HALLAZGOS GRAVES", graves),
                          ("ADVERTENCIAS", advs),
                          ("INFORMATIVOS", infos)):
        if not grupo:
            continue
        L += [_SUB, f"{titulo} ({len(grupo)})", _SUB]
        for h in grupo:
            L.append(f"  [{h.codigo}] {h.campo:<12} {h.detalle}")
        L.append("")

    if rep.ajustes:
        L += [_SUB, "AJUSTES APLICADOS AL LEER", _SUB]
        for k, n in sorted(rep.ajustes.items()):
            L.append(f"  {k}: {n} registros")
        L.append("")

    divergentes = [c for c in rep.campos
                   if c.long_diccionario is None
                   or c.long_declarada != c.long_diccionario
                   or {"T": "D", "F": "N"}.get(c.tipo_declarado, c.tipo_declarado)
                   != c.tipo_diccionario]
    if divergentes:
        L += [_SUB, "CAMPOS QUE DIVERGEN DEL DICCIONARIO", _SUB,
              "  (USADO: longitud maxima realmente usada; solo campos C y N)",
              f"  {'CAMPO':<12}{'DECL':>6}{'DICC':>6}{'USADO':>7}"
              f"{'NO VACIOS':>11}"]
        for c in divergentes:
            dic = (f"{c.tipo_diccionario}{c.long_diccionario}"
                   if c.long_diccionario else "  -")
            L.append(
                f"  {c.nombre:<12}{c.tipo_declarado}{c.long_declarada:<5}"
                f"{dic:>6}{c.long_maxima_usada:>7}{c.no_vacios:>11}"
            )
        L.append("")

    L.append(_SEP)
    if graves:
        L.append("RESULTADO: revisar los hallazgos graves antes de usar la salida.")
    else:
        L.append("RESULTADO: conversion sin hallazgos graves.")
    L.append(_SEP)
    return "\n".join(L)


# ============================================================================
# SECCION 6 — NORMALIZACION PREVIA A LA ESCRITURA
# ============================================================================
#
# El orden importa y es fijo:
#   1. marcadores textuales de nulo  (RE023 egresos / RE028 emergencias)
#   2. transliteracion a cp850       (ES005)
#   3. ceros a la izquierda          (ES006, lista cerrada por trama)
#   4. excedente de longitud         (ES003)
#
# Motivo del orden: "NULL" cabe en un campo C4 y no disparia el paso de
# longitud, asi que va primero. Y la longitud de un campo .dbf se mide en
# BYTES, no en caracteres, asi que la transliteracion va antes de medir.

MARCADORES_NULO = {
    "NULL", "N/A", "NA", "SIN DATO", "SINDATO", "S/D",
    "#N/A", "NONE", "NAN", "NULO",
}

# Transliteracion cp1252 -> cp850. UNO A UNO: cada caracter se reemplaza por
# exactamente uno, para que la longitud en bytes no cambie de forma
# imprevista. Un caracter no representable que no este aqui DETIENE el
# proceso (invariante 7).
TRANSLITERACION = {
    "‘": "'", "’": "'", "‚": "'", "‛": "'",  # comillas simples
    "“": '"', "”": '"', "„": '"', "‟": '"',  # comillas dobles
    "–": "-", "—": "-", "―": "-", "−": "-",  # guiones largos
    "…": ".",                                                # puntos suspensivos
    "€": "E",                                                # euro
    "•": "-", "·": ".",                                 # vinetas
    "Š": "S", "š": "s", "Ž": "Z", "ž": "z",
    "Œ": "O", "œ": "o", "Ÿ": "Y", "ƒ": "f",
    "‹": "<", "›": ">",
    "™": "T", "©": "C", "®": "R",
    " ": " ",                                                # espacio duro
    "′": "'", "″": '"',
}


@dataclass
class Constancia:
    """Un ajuste aplicado a un valor. Longitudes, nunca contenidos."""

    archivo: str
    campo: str
    regla: str
    accion: str
    long_antes: int
    long_despues: int


def _a_texto(valor, campo: CampoTrama) -> str:
    """Celda de Excel -> texto, sin perder ceros a la izquierda.

    Los numeros enteros se escriben sin `.0`: un RENIPRESS leido como float
    por Excel produciria `6213.0`, y ese es exactamente el modo en que los
    conversores genericos corrompen los codigos.
    """
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return "1" if valor else "0"
    if isinstance(valor, float) and valor == int(valor):
        return str(int(valor))
    if isinstance(valor, (dt.datetime, dt.date)):
        f = valor.date() if isinstance(valor, dt.datetime) else valor
        return f.strftime("%Y%m%d")
    return str(valor).strip()


def _transliterar(texto: str, campo: str, archivo: str,
                  ajustes: Counter) -> str:
    """Deja el texto representable en cp850 o detiene el proceso."""
    salida = []
    for ch in texto:
        try:
            ch.encode("cp850")
            salida.append(ch)
            continue
        except UnicodeEncodeError:
            pass
        reemplazo = TRANSLITERACION.get(ch)
        if reemplazo is None:
            raise ErrorDBF(
                f"Campo '{campo}' ({archivo}): el caracter U+{ord(ch):04X} "
                f"({unicodedata.name(ch, 'sin nombre')}) no es representable "
                f"en cp850 y no esta en la tabla de transliteracion. "
                f"Detener y decidir el reemplazo; no resolver sobre la marcha."
            )
        salida.append(reemplazo)
        ajustes[f"ES005 {campo}: transliteracion a cp850"] += 1
    return "".join(salida)


def normalizar(valor, campo: CampoTrama, trama: str, archivo: str,
               ajustes: Counter, constancias: list[Constancia]) -> str:
    """Aplica los cuatro pasos, en orden, y devuelve el texto a escribir."""
    texto = _a_texto(valor, campo)
    if not texto:
        return ""

    # --- 1. marcadores textuales de nulo
    if texto.strip().upper() in MARCADORES_NULO:
        ajustes[f"RE-NULO {campo.nombre}: marcador textual de nulo a vacio"] += 1
        return ""

    # --- 2. transliteracion (antes de medir: la longitud es en bytes)
    texto = _transliterar(texto, campo.nombre, archivo, ajustes)

    # Las fechas no pasan por los pasos 3 y 4: su ancho es fijo de 8 bytes y
    # se validan al serializar.
    if campo.tipo == "D":
        return texto

    largo = len(texto.encode("cp850"))

    # --- 3. ceros a la izquierda (ES006, lista cerrada)
    if (campo.nombre in ES006_CEROS_IZQUIERDA[trama]
            and largo < campo.longitud and texto.isdigit()):
        texto = texto.rjust(campo.longitud, "0")
        ajustes[f"ES006 {campo.nombre}: ceros a la izquierda"] += 1
        largo = len(texto.encode("cp850"))

    # --- 4. excedente de longitud (ES003)
    if largo > campo.longitud:
        antes = largo
        if texto.isdigit():
            recortado = texto.lstrip("0") or "0"
            if len(recortado.encode("cp850")) <= campo.longitud:
                constancias.append(Constancia(
                    archivo, campo.nombre, "ES003",
                    "se quitaron ceros a la izquierda (sin perdida)",
                    antes, len(recortado.encode("cp850"))))
                ajustes[f"ES003 {campo.nombre}: ceros a la izquierda quitados"] += 1
                return recortado
            texto = recortado
            largo = len(texto.encode("cp850"))
            if largo <= campo.longitud:
                return texto

        if campo.nombre in IDENTIFICADORES[trama]:
            # Un identificador truncado es un identificador valido que apunta
            # a otra persona, y nadie lo detecta.
            constancias.append(Constancia(
                archivo, campo.nombre, "ES003",
                "identificador que no cabe: se escribe VACIO", antes, 0))
            ajustes[f"ES003 {campo.nombre}: identificador vaciado"] += 1
            return ""

        if campo.tipo in ("N", "F"):
            # Mismo razonamiento: 1500 truncado a 3 da 150, que es un numero
            # valido y falso.
            constancias.append(Constancia(
                archivo, campo.nombre, "ES003",
                "numerico que no cabe: se escribe VACIO", antes, 0))
            ajustes[f"ES003 {campo.nombre}: numerico vaciado"] += 1
            return ""

        cortado = texto.encode("cp850")[:campo.longitud].decode("cp850", "ignore")
        constancias.append(Constancia(
            archivo, campo.nombre, "ES003", "truncado con constancia",
            antes, len(cortado.encode("cp850"))))
        ajustes[f"ES003 {campo.nombre}: truncado"] += 1
        return cortado

    return texto


# ============================================================================
# SECCION 7 — ESCRITURA .xlsx -> .dbf
# ============================================================================
#
# Salida dBASE III (byte 0 = 0x03), sin memo, sin indice, sin FoxPro.
# Toda la salida en cp850, declarada en el byte 29 = 0x02.

VERSION_SALIDA = 0x03
CODEPAGE_SALIDA = "cp850"


@dataclass
class ReporteEscritura:
    archivo: str
    trama: str = ""
    n_registros: int = 0
    columnas_descartadas: list[str] = _field(default_factory=list)
    campos_faltantes: list[str] = _field(default_factory=list)
    ajustes: Counter = _field(default_factory=Counter)
    constancias: list[Constancia] = _field(default_factory=list)
    hallazgos: list[Hallazgo] = _field(default_factory=list)
    cobertura: Cobertura | None = None
    round_trip_ok: bool | None = None
    round_trip_detalle: list[str] = _field(default_factory=list)

    def agregar(self, codigo, severidad, campo, detalle):
        self.hallazgos.append(Hallazgo(codigo, severidad, campo, detalle))


def leer_xlsx_para_dbf(ruta: Path, trama: str | None = None
                       ) -> tuple[str, list[str], list[list]]:
    """Lee la hoja de datos del .xlsx. Del encabezado toma SOLO el nombre.

    El tipo y la longitud que declare el encabezado se ignoran: el esquema
    sale del diccionario. Es lo que hace `nombre_real()` en core.py.
    """
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    hoja = "Sheet1" if "Sheet1" in wb.sheetnames else wb.sheetnames[0]
    if hoja == "Validacion":
        raise ErrorDBF("El .xlsx solo tiene la hoja Validacion, sin datos.")
    ws = wb[hoja]
    it = ws.iter_rows(values_only=True)
    try:
        crudos = next(it)
    except StopIteration:
        raise ErrorDBF("La hoja de datos esta vacia.")
    nombres = [nombre_campo(h) for h in crudos]
    if trama is None:
        trama, puntajes = detectar_trama(nombres)
        if trama is None:
            wb.close()
            raise ErrorDBF(
                f"No se pudo determinar la trama por firma de columnas "
                f"(puntajes: {puntajes}). Indicar --trama."
            )
    filas = [list(f) for f in it]
    wb.close()
    return trama, nombres, filas


def _serializar(texto: str, campo: CampoTrama, fila_nro: int) -> bytes:
    """Texto normalizado -> bytes del campo, con su alineacion."""
    if campo.tipo == "D":
        if not texto:
            return b" " * 8
        crudo = texto.replace("-", "").replace("/", "")
        if len(crudo) != 8 or not crudo.isdigit():
            raise ErrorDBF(
                f"Fila {fila_nro}, campo '{campo.nombre}': la fecha no quedo "
                f"en 8 digitos YYYYMMDD tras normalizar. No se escribe."
            )
        try:
            dt.date(int(crudo[0:4]), int(crudo[4:6]), int(crudo[6:8]))
        except ValueError:
            raise ErrorDBF(
                f"Fila {fila_nro}, campo '{campo.nombre}': fecha imposible. "
                f"No se escribe."
            )
        return crudo.encode("ascii")

    b = texto.encode(CODEPAGE_SALIDA)
    if len(b) > campo.longitud:
        # No deberia llegar aqui: ES003 corre antes. Si llega, es un defecto
        # del normalizador y no se escribe nada truncado en silencio.
        raise ErrorDBF(
            f"Fila {fila_nro}, campo '{campo.nombre}': {len(b)} bytes para "
            f"un campo de {campo.longitud}. La normalizacion no lo atrapo."
        )
    if campo.tipo in ("N", "F"):
        return b.rjust(campo.longitud, b" ")
    return b.ljust(campo.longitud, b" ")


def _cabecera_salida(campos: tuple[CampoTrama, ...], n_registros: int) -> bytes:
    reclen = 1 + sum(c.longitud for c in campos)
    hdrlen = 32 + 32 * len(campos) + 1
    hoy = dt.date.today()
    h = bytearray(32)
    h[0] = VERSION_SALIDA
    h[1] = hoy.year - 1900  # el estandar: anio menos 1900
    h[2] = hoy.month
    h[3] = hoy.day
    h[4:8] = n_registros.to_bytes(4, "little")
    h[8:10] = hdrlen.to_bytes(2, "little")
    h[10:12] = reclen.to_bytes(2, "little")
    h[29] = BYTE_POR_CODEPAGE[CODEPAGE_SALIDA]
    desc = bytearray()
    for c in campos:
        d = bytearray(32)
        nombre = c.nombre.encode("ascii")[:10]
        d[0:len(nombre)] = nombre
        d[11] = ord(c.tipo)
        d[16] = c.longitud
        d[17] = c.decimales
        desc += d
    return bytes(h) + bytes(desc) + b"\x0D"


def escribir_dbf(ruta_entrada: Path, ruta_salida: Path,
                 trama: str | None = None,
                 sin_actividad: tuple[str, ...] = (),
                 destino: str = "minsa"
                 ) -> ReporteEscritura:
    """Convierte un .xlsx a .dbf dBASE III cp850 y verifica el resultado."""
    trama, nombres, filas = leer_xlsx_para_dbf(ruta_entrada, trama)
    campos = DICCIONARIOS[trama]
    rep = ReporteEscritura(archivo=ruta_entrada.name, trama=trama)
    rep.n_registros = len(filas)

    # --- Mapeo de columnas. Se descarta todo lo que no este en la trama.
    indice: dict[str, int] = {}
    for i, n in enumerate(nombres):
        if n and n not in indice:
            indice[n] = i
    del_trama = {c.nombre for c in campos}
    for n in nombres:
        if n and n not in del_trama:
            conocida = n in COLUMNAS_AJENAS_CONOCIDAS
            rep.columnas_descartadas.append(
                f"{n} ({'ajena conocida' if conocida else 'no pertenece a la trama'})"
            )
    for c in campos:
        if c.nombre not in indice:
            rep.campos_faltantes.append(c.nombre)
            rep.agregar("RE001", "advertencia", c.nombre,
                        "ausente en el .xlsx: se escribe vacio en toda la base")

    # --- Normalizacion y serializacion
    esperado: list[list[str]] = []  # lo que se QUISO escribir
    cuerpo = bytearray()
    codigos_eess: set[str] = set()
    i_renipress = indice.get("RENIPRESS")

    for nro, fila in enumerate(filas, start=2):  # fila 1 es el encabezado
        textos: list[str] = []
        registro = bytearray(b" ")  # marca de registro activo
        for c in campos:
            j = indice.get(c.nombre)
            valor = fila[j] if j is not None and j < len(fila) else None
            texto = normalizar(valor, c, trama, ruta_entrada.name,
                               rep.ajustes, rep.constancias)
            textos.append(texto)
            registro += _serializar(texto, c, nro)
        if i_renipress is not None and i_renipress < len(fila):
            cod = _a_texto(fila[i_renipress], campos[0])
            if cod:
                codigos_eess.add(normalizar_renipress(cod))
        esperado.append(textos)
        cuerpo += registro

    rep.cobertura = evaluar_cobertura(codigos_eess, trama, sin_actividad,
                                      destino)
    for c in rep.cobertura.foraneos:
        rep.agregar("EST-JURISDICCION", "grave", "-",
                    f"RENIPRESS {c} no pertenece a la jurisdiccion")

    datos = _cabecera_salida(campos, len(filas)) + bytes(cuerpo) + b"\x1A"
    ruta_salida.write_bytes(datos)

    # --- Round-trip: obligatorio, exacto y completo
    ok, detalle = verificar_round_trip(ruta_salida, trama, esperado)
    rep.round_trip_ok = ok
    rep.round_trip_detalle = detalle
    if not ok:
        ruta_salida.unlink(missing_ok=True)
        rep.agregar("RT", "grave", "-",
                    "el round-trip fallo: el .dbf se borro y no se entrega")

    return rep


# ============================================================================
# SECCION 8 — VERIFICACION ROUND-TRIP
# ============================================================================
#
# El .dbf de salida es el artefacto final del proceso y el unico que el
# receptor carga tal cual: una falla de tipos de fecha que vacia columnas
# pasa desapercibida hasta que el receptor la detecta. Se relee con el MISMO
# lector y se compara contra lo que se quiso escribir. Exacta y completa, no
# muestreada.
#
# Limite conocido: un error simetrico —escribir y leer del mismo offset
# equivocado— pasa desapercibido. Por eso existen ademas el volcado hexadecimal
# y `dbfread` como oraculo independiente en las pruebas.


def verificar_round_trip(ruta: Path, trama: str,
                         esperado: list[list[str]]) -> tuple[bool, list[str]]:
    """Relee el .dbf escrito y compara celda por celda. Sin muestreo."""
    detalle: list[str] = []
    campos = DICCIONARIOS[trama]
    try:
        nombres, filas, rep_lec = leer_dbf(ruta, trama=trama)
    except ErrorDBF as e:
        return False, [f"el .dbf escrito no se puede releer: {e}"]

    if len(filas) != len(esperado):
        return False, [
            f"filas: se escribieron {len(esperado)} y se releyeron {len(filas)}"
        ]
    if nombres != [c.nombre for c in campos]:
        return False, ["los nombres de campo releidos no coinciden con la trama"]

    diferencias: Counter = Counter()
    for i, (fila_leida, fila_esperada) in enumerate(zip(filas, esperado)):
        for c, leido, quise in zip(campos, fila_leida, fila_esperada):
            if c.tipo == "D":
                objetivo = None
                if quise:
                    objetivo = dt.date(int(quise[0:4]), int(quise[4:6]),
                                       int(quise[6:8]))
                if leido != objetivo:
                    diferencias[c.nombre] += 1
                continue
            if c.tipo in ("N", "F"):
                if quise == "":
                    if leido not in (None, ""):
                        diferencias[c.nombre] += 1
                    continue
                try:
                    igual = leido is not None and float(leido) == float(quise)
                except (TypeError, ValueError):
                    igual = str(leido) == quise
                if not igual:
                    diferencias[c.nombre] += 1
                continue
            # C: el lector recorta el relleno de espacios, asi que se compara
            # contra el texto recortado. La comparacion incluye el round-trip
            # de codificacion: `leido` viene de decodificar cp850.
            if (leido or "") != quise.strip():
                diferencias[c.nombre] += 1

    if diferencias:
        for campo, n in sorted(diferencias.items()):
            detalle.append(f"{campo}: {n} valores no coinciden al releer")
        return False, detalle

    detalle.append(
        f"{len(filas)} filas x {len(campos)} campos comparadas una por una: "
        f"coinciden"
    )
    detalle.append(
        f"round-trip de codificacion: releido con la pagina declarada en el "
        f"byte 29 ({rep_lec.codificacion}), el texto coincide con el original"
    )
    return True, detalle


# ============================================================================
# SECCION 9 — VOLCADO HEXADECIMAL
# ============================================================================


def volcado_hex(ruta: Path, registros: int = 2) -> str:
    """Volcado anotado de la cabecera y los primeros registros.

    Existe para revisar a mano lo que se entrega, sin depender de un FoxPro
    portable, y para cubrir el punto ciego del round-trip: un error simetrico
    de offset se ve aqui y no se ve alli.
    """
    bruto = ruta.read_bytes()
    cab = parsear_cabecera(bruto)
    campos = parsear_campos(bruto, cab)
    L = [_SEP, f"VOLCADO   {ruta.name}", _SEP, ""]
    L.append("CABECERA")
    L.append(f"  byte 0      version      0x{bruto[0]:02X}  "
             f"{cab.descripcion_version}")
    L.append(f"  bytes 1-3   fecha        {bruto[1]:3d} {bruto[2]:3d} "
             f"{bruto[3]:3d}   (anio-1900, mes, dia)")
    L.append(f"  bytes 4-7   registros    {cab.n_registros}")
    L.append(f"  bytes 8-9   hdrlen       {cab.hdrlen}")
    L.append(f"  bytes 10-11 reclen       {cab.reclen}  "
             f"(1 + {cab.reclen - 1} de campos)")
    L.append(f"  byte 29     codepage     0x{cab.byte_codepage:02X}  "
             f"{cab.codepage_declarada or 'NO DECLARADA'}")
    L.append("")
    L.append("DESCRIPTORES")
    L.append(f"  {'#':>3} {'CAMPO':<12}{'TIPO':>5}{'LARGO':>7}{'DEC':>5}"
             f"{'OFFSET':>8}")
    for i, c in enumerate(campos, 1):
        L.append(f"  {i:>3} {c.nombre:<12}{c.tipo:>5}{c.longitud:>7}"
                 f"{c.decimales:>5}{c.desplazamiento + 1:>8}")
    L.append("")
    L.append(f"TERMINADOR   offset {32 + 32 * len(campos)}: "
             f"0x{bruto[32 + 32 * len(campos)]:02X} (debe ser 0x0D)")
    L.append(f"FIN DE ARCHIVO  ultimo byte: 0x{bruto[-1]:02X} (debe ser 0x1A)")
    L.append("")

    for r in range(min(registros, cab.n_registros)):
        ini = cab.hdrlen + r * cab.reclen
        crudo = bruto[ini:ini + cab.reclen]
        L.append(_SUB)
        L.append(f"REGISTRO {r + 1}   offset {ini}   marca 0x{crudo[0]:02X} "
                 f"({'activo' if crudo[0] == 0x20 else 'borrado'})")
        L.append(_SUB)
        for j in range(0, len(crudo), 16):
            trozo = crudo[j:j + 16]
            hexa = " ".join(f"{b:02X}" for b in trozo)
            texto = "".join(chr(b) if 32 <= b < 127 else "." for b in trozo)
            L.append(f"  {ini + j:08X}  {hexa:<47}  |{texto}|")
        L.append("")
    L.append(_SEP)
    return "\n".join(L)


# ============================================================================
# SECCION 10 — REPORTE DE ESCRITURA
# ============================================================================


def texto_reporte_escritura(rep: ReporteEscritura,
                            salida: Path | None = None) -> str:
    L = [_SEP, f"CONVERSION .xlsx -> .dbf   {rep.archivo}", _SEP, ""]
    L.append(f"  Trama                 : {rep.trama}")
    L.append(f"  Registros             : {rep.n_registros}")
    L.append(f"  Formato de salida     : dBASE III (0x03), sin memo")
    L.append(f"  Codificacion          : {CODEPAGE_SALIDA}, declarada en el "
             f"byte 29 = 0x{BYTE_POR_CODEPAGE[CODEPAGE_SALIDA]:02X}")
    cob = rep.cobertura
    if cob:
        L.append(f"  Corte / destinatario  : {cob.destino}")
        L.append(f"  Establecimientos      : {_resumen_eess(cob)}")
        L.append(f"  Estado de la salida   : "
                 f"{'PARCIAL' if cob.parcial else 'COMPLETA'}")
    if salida:
        L.append(f"  Salida                : {salida.name}")
    L.append("")

    L += _bloque_cobertura(cob)

    if rep.columnas_descartadas:
        L += [_SUB, "COLUMNAS DESCARTADAS (RE002)", _SUB]
        for c in rep.columnas_descartadas:
            L.append(f"  {c}")
        L.append("")

    if rep.campos_faltantes:
        L += [_SUB, "CAMPOS DE LA TRAMA AUSENTES EN EL .xlsx (RE001)", _SUB]
        for c in rep.campos_faltantes:
            L.append(f"  {c}: se escribio vacio en las {rep.n_registros} filas")
        L.append("")

    if rep.ajustes:
        L += [_SUB, "AJUSTES APLICADOS", _SUB]
        for k, n in sorted(rep.ajustes.items()):
            L.append(f"  {k}: {n}")
        L.append("")

    if rep.constancias:
        L += [_SUB, "CONSTANCIAS DE AJUSTE DE LONGITUD (ES003)", _SUB,
              "  (longitudes, nunca contenidos)",
              f"  {'CAMPO':<12}{'ANTES':>7}{'DESPUES':>9}  ACCION"]
        resumen: dict[tuple, list[int]] = {}
        for c in rep.constancias:
            k = (c.campo, c.accion)
            resumen.setdefault(k, []).append(c.long_antes)
        for (campo, accion), largos in sorted(resumen.items()):
            L.append(f"  {campo:<12}{max(largos):>7}{'':>9}  {accion} "
                     f"({len(largos)} registros)")
        L.append("")

    graves = [h for h in rep.hallazgos if h.severidad == "grave"]
    advs = [h for h in rep.hallazgos if h.severidad == "advertencia"]
    for titulo, grupo in (("HALLAZGOS GRAVES", graves), ("ADVERTENCIAS", advs)):
        if not grupo:
            continue
        L += [_SUB, f"{titulo} ({len(grupo)})", _SUB]
        for h in grupo:
            L.append(f"  [{h.codigo}] {h.campo:<12} {h.detalle}")
        L.append("")

    L += [_SUB, "VERIFICACION ROUND-TRIP", _SUB]
    for d in rep.round_trip_detalle:
        L.append(f"  {d}")
    L.append("")
    L.append(_SEP)
    if rep.round_trip_ok:
        L.append("RESULTADO: el .dbf se releyo y coincide. Apto para entrega.")
    else:
        L.append("RESULTADO: ROUND-TRIP FALLIDO. El archivo NO se entrega.")
    L.append(_SEP)
    return "\n".join(L)


# ============================================================================
# SECCION 11 — CLI
# ============================================================================


def _cmd_leer(args) -> int:
    entrada = Path(args.entrada)
    if not entrada.exists():
        print(f"No existe: {entrada}", file=sys.stderr)
        return 2
    salida = Path(args.salida) if args.salida else entrada.with_suffix(".xlsx")

    try:
        encabezados, filas, rep = leer_dbf(
            entrada,
            trama=args.trama,
            forzar_codificacion=args.forzar_codificacion,
            sin_actividad=tuple(args.sin_actividad or ()),
            destino=args.destino,
        )
    except ErrorDBF as e:
        print(f"\nDETENIDO: {e}\n", file=sys.stderr)
        return 1

    graves = [h for h in rep.hallazgos if h.severidad == "grave"]
    escribir = not graves or args.forzar_salida
    if escribir:
        if args.encabezado_plano:
            cabecera = encabezados
        else:
            cabecera = encabezados_tramados(encabezados, rep.trama)
        escribir_xlsx(salida, cabecera, filas)

    texto = texto_reporte(rep, salida if escribir else None)
    print(texto)
    if not escribir:
        print(
            "\nNO SE ESCRIBIO EL .xlsx: hay hallazgos graves. Resolverlos, o "
            "repetir con --forzar-salida si ya sabes lo que estas mirando.\n",
            file=sys.stderr,
        )
    if args.reporte:
        Path(args.reporte).write_text(texto, encoding="utf-8")
    return 0 if escribir else 3


def encabezados_tramados(nombres: list[str], trama: str) -> list[str]:
    """`RENIPRESS` -> `RENIPRESS,C,10`, con el tipo y la longitud del
    diccionario. Las fechas llevan su longitud explicita (`FECING,D,8`): un
    encabezado de fecha sin longitud obliga a cualquier conversor a adivinarla.
    """
    dicc = campos_por_nombre(trama)
    salida = []
    for n in nombres:
        d = dicc.get(n.upper())
        if d is None:
            salida.append(n)
        elif d.tipo == "N":
            salida.append(f"{d.nombre},N,{d.longitud},{d.decimales}")
        else:
            salida.append(f"{d.nombre},{d.tipo},{d.longitud}")
    return salida


def _cmd_escribir(args) -> int:
    entrada = Path(args.entrada)
    if not entrada.exists():
        print(f"No existe: {entrada}", file=sys.stderr)
        return 2
    salida = Path(args.salida) if args.salida else entrada.with_suffix(".dbf")

    try:
        rep = escribir_dbf(entrada, salida, trama=args.trama,
                           sin_actividad=tuple(args.sin_actividad or ()),
                           destino=args.destino)
    except ErrorDBF as e:
        print(f"\nDETENIDO: {e}\n", file=sys.stderr)
        return 1

    texto = texto_reporte_escritura(rep, salida if rep.round_trip_ok else None)
    print(texto)
    if args.reporte:
        Path(args.reporte).write_text(texto, encoding="utf-8")
    return 0 if rep.round_trip_ok else 3


def _cmd_volcado(args) -> int:
    entrada = Path(args.entrada)
    if not entrada.exists():
        print(f"No existe: {entrada}", file=sys.stderr)
        return 2
    try:
        texto = volcado_hex(entrada, registros=args.registros)
    except ErrorDBF as e:
        print(f"\nDETENIDO: {e}\n", file=sys.stderr)
        return 1
    print(texto)
    if args.salida:
        Path(args.salida).write_text(texto, encoding="utf-8")
    return 0


def _agregar_destino(p, por_defecto):
    p.add_argument(
        "--destino", choices=DESTINOS, default=por_defecto,
        help=f"corte de la entrega, define que EESS se esperan "
             f"(por defecto: {por_defecto})",
    )


def _agregar_sin_actividad(p):
    p.add_argument(
        "--sin-actividad", action="append", metavar="RENIPRESS",
        help="EESS que informo no tener actividad este mes; se reporta como "
             "ausencia informada y no como falta. Repetible.",
    )


def main(argv=None) -> int:
    p = argparse.ArgumentParser(
        prog="python -m validador_seem.dbf",
        description="Conversor local .dbf <-> .xlsx (SEEM). Sin red.",
    )
    sub = p.add_subparsers(dest="comando", required=True)

    pl = sub.add_parser("leer", help="convierte un .dbf a .xlsx")
    pl.add_argument("entrada")
    pl.add_argument("-o", "--salida")
    pl.add_argument("--trama", choices=("egresos", "emergencias"),
                    help="por defecto se detecta por firma de campos")
    pl.add_argument("--forzar-codificacion", choices=("cp850", "cp1252"),
                    help="omite la deteccion; usar solo con evidencia")
    pl.add_argument("--encabezado-plano", action="store_true",
                    help="encabezados sin tipo ni longitud (RENIPRESS)")
    pl.add_argument("--forzar-salida", action="store_true",
                    help="escribe el .xlsx aunque haya hallazgos graves")
    pl.add_argument("--reporte", help="ruta del reporte en .txt")
    _agregar_sin_actividad(pl)
    _agregar_destino(pl, "recepcion")
    pl.set_defaults(func=_cmd_leer)

    pe = sub.add_parser("escribir", help="convierte un .xlsx a .dbf")
    pe.add_argument("entrada")
    pe.add_argument("-o", "--salida")
    pe.add_argument("--trama", choices=("egresos", "emergencias"))
    pe.add_argument("--reporte", help="ruta del reporte en .txt")
    _agregar_sin_actividad(pe)
    _agregar_destino(pe, "minsa")
    pe.set_defaults(func=_cmd_escribir)

    pv = sub.add_parser("volcado", help="volcado hexadecimal anotado de un .dbf")
    pv.add_argument("entrada")
    pv.add_argument("-n", "--registros", type=int, default=2)
    pv.add_argument("-o", "--salida")
    pv.set_defaults(func=_cmd_volcado)

    args = p.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
