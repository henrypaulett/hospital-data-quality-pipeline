# -*- coding: utf-8 -*-
"""
Archivo de referencia del .dbf de salida: el control del punto ciego del
round-trip.

El round-trip relee con el mismo lector que escribió. Si escritor y lector se
equivocan en el mismo offset, coinciden entre sí y el error pasa. Dos
controles lo cubren:

1. Verificación desde la especificación: la cabecera, los descriptores y
   cada campo de cada registro se comparan contra bytes calculados en este
   test a partir del diccionario (offsets por suma de longitudes), sin usar
   ninguna función del escritor ni del lector.
2. Referencia fija: el archivo completo se compara byte a byte contra un
   volcado guardado en tests/referencia/, revisado a mano. Cualquier cambio
   en el formato de salida rompe este test y obliga a revisarlo.

Para regenerar la referencia después de un cambio intencional:
    REGENERAR_REFERENCIA=1 pytest tests/test_referencia_dbf.py
y revisar el volcado resultante antes de hacer commit.
"""
import datetime as dt
import os
from pathlib import Path

import pytest

from dbf_fabrica import xlsx_de
from validador_seem import dbf

REFERENCIA = Path(__file__).parent / "referencia" / "egresos_2_registros.hex"

# Valores ya normalizados (códigos completos, sin marcadores de nulo), para que
# lo que se escribe sea exactamente lo que dice la tabla.
REGISTROS = [
    {
        "RENIPRESS": "0099000011", "E_UBIG": "150137", "E_CDPTO": "15",
        "E_CPROV": "01", "E_CDIST": "37", "COD_DISA": "01", "COD_RED": "02",
        "COD_MRED": "03", "NUMHC": "000123", "NOMB": "ANA",
        "APELL": "PEÑA QUIÑONES", "DOC_IDEN": "12345678", "ETNIA": "80",
        "SEXO": "2", "EDAD": 34, "TIPOEDAD": "1", "UBIGEO": "150137",
        "CDPTO": "15", "CPROV": "01", "CDIST": "37",
        "FECING": dt.date(2026, 7, 10), "FECEGR": dt.date(2026, 7, 14),
        "TOTALEST": 4, "UPS": "101010", "CONDICION": "1", "FINANCIA": "02",
        "CODDIAG1": "O800", "PROF_PARTO": "01",
        "FEC_PARTO": dt.date(2026, 7, 11), "RNVIVO": 1, "RNMUERTO": 0,
        "CODPSAL": "20000025601", "FECHAREG": dt.date(2026, 7, 14), "ESTADO": 1,
    },
    {
        "RENIPRESS": "0099000002", "E_UBIG": "150102", "E_CDPTO": "15",
        "E_CPROV": "01", "E_CDIST": "02", "COD_DISA": "01", "COD_RED": "02",
        "COD_MRED": "03", "NUMHC": "998877", "NOMB": "LUIS", "APELL": "MUÑOZ",
        "DOC_IDEN": "87654321", "ETNIA": "80", "SEXO": "1", "EDAD": 7,
        "TIPOEDAD": "1", "UBIGEO": "150102", "CDPTO": "15", "CPROV": "01",
        "CDIST": "02", "FECING": dt.date(2026, 7, 20),
        "FECEGR": dt.date(2026, 7, 22), "TOTALEST": 2, "UPS": "104020",
        "CONDICION": "1", "FINANCIA": "01", "CODDIAG1": "J189",
        "CODPSAL": "20000025602", "FECHAREG": dt.date(2026, 7, 22), "ESTADO": 1,
    },
]


@pytest.fixture(scope="module")
def salida(tmp_path_factory):
    d = tmp_path_factory.mktemp("referencia")
    entrada = xlsx_de(d / "ref.xlsx", "egresos", REGISTROS)
    rep = dbf.escribir_dbf(entrada, d / "ref.dbf")
    assert rep.round_trip_ok and not rep.ajustes and not rep.constancias
    bruto = bytearray((d / "ref.dbf").read_bytes())
    bruto[1:4] = b"\x00\x00\x00"        # fecha de escritura: lo único que varía
    return bytes(bruto)


# --------------------------------------------------------------------------- #
# 1. Desde la especificación
# --------------------------------------------------------------------------- #
CAMPOS = dbf.DICC_EGRESOS
RECLEN = 1 + sum(c.longitud for c in CAMPOS)
HDRLEN = 32 + 32 * len(CAMPOS) + 1


def _bytes_campo(campo, valor):
    if campo.tipo == "D":
        return valor.strftime("%Y%m%d").encode("ascii") if valor else b" " * 8
    if campo.tipo == "N":
        return ("" if valor is None else str(valor)).encode("ascii").rjust(campo.longitud)
    return (valor or "").encode("cp850").ljust(campo.longitud)


def test_cabecera_segun_especificacion(salida):
    assert salida[0] == 0x03                                   # dBASE III sin memo
    assert int.from_bytes(salida[4:8], "little") == len(REGISTROS)
    assert int.from_bytes(salida[8:10], "little") == HDRLEN == 1569
    assert int.from_bytes(salida[10:12], "little") == RECLEN == 299
    assert salida[12:29] == b"\x00" * 17
    assert salida[29] == 0x02                                  # cp850 declarada
    assert salida[HDRLEN - 1] == 0x0D                          # fin de descriptores
    assert salida[-1] == 0x1A                                  # fin de archivo
    assert len(salida) == HDRLEN + RECLEN * len(REGISTROS) + 1


def test_descriptores_segun_especificacion(salida):
    for i, c in enumerate(CAMPOS):
        d = salida[32 + 32 * i: 64 + 32 * i]
        assert d[0:11] == c.nombre.encode("ascii").ljust(11, b"\x00"), c.nombre
        assert chr(d[11]) == c.tipo, c.nombre
        assert d[16] == c.longitud and d[17] == c.decimales, c.nombre


def test_cada_campo_esta_en_su_offset(salida):
    for r, valores in enumerate(REGISTROS):
        inicio = HDRLEN + r * RECLEN
        assert salida[inicio] == 0x20                          # registro activo
        offset = inicio + 1
        for c in CAMPOS:
            esperado = _bytes_campo(c, valores.get(c.nombre))
            assert salida[offset:offset + c.longitud] == esperado, \
                f"registro {r + 1}, campo {c.nombre} en el offset {offset}"
            offset += c.longitud


# --------------------------------------------------------------------------- #
# 2. Referencia fija
# --------------------------------------------------------------------------- #
def _volcado(datos):
    return "".join(f"{i:08X}  {datos[i:i + 16].hex(' ').upper()}\n"
                   for i in range(0, len(datos), 16))


def test_coincide_con_la_referencia_revisada(salida):
    if os.environ.get("REGENERAR_REFERENCIA") == "1":
        REFERENCIA.parent.mkdir(exist_ok=True)
        REFERENCIA.write_text(_volcado(salida), encoding="ascii")
        pytest.skip(f"referencia regenerada en {REFERENCIA}: revisarla antes del commit")
    assert REFERENCIA.exists(), "falta la referencia; ver la docstring del módulo"
    assert _volcado(salida) == REFERENCIA.read_text(encoding="ascii")
