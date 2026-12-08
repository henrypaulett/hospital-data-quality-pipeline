# -*- coding: utf-8 -*-
"""Lector .dbf: los casos del antiguo banco de pruebas, con aserciones."""
import datetime as dt

import dbfread
import openpyxl
import pytest

from dbf_fabrica import campos_de, construir, fila
from validador_seem import dbf as M

EGR = campos_de("egresos")
I_APELL = [c[0] for c in EGR].index("APELL")
I_FECING = [c[0] for c in EGR].index("FECING")
I_EDAD = [c[0] for c in EGR].index("EDAD")


def _codigos(rep, severidad):
    return [h.codigo for h in rep.hallazgos if h.severidad == severidad]


def test_dbase3_cp850_declarada_salta_los_borrados(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR,
                     [fila("egresos", APELL="MUNOZ NINA"),
                      fila("egresos", APELL="BORRADO"),
                      fila("egresos", APELL="PEÑA")],
                     codepage=0x02, borrados=(1,))
    _, filas, rep = M.leer_dbf(ruta)
    assert rep.codificacion == "cp850"
    assert rep.n_registros_leidos == 2 and rep.n_borrados == 1
    assert [f[I_APELL] for f in filas] == ["MUNOZ NINA", "PEÑA"]
    assert filas[0][I_FECING] == dt.date(2026, 7, 15)
    assert not _codigos(rep, "grave")


@pytest.mark.parametrize("codificacion", ["cp850", "cp1252"])
def test_pagina_de_codigos_no_declarada_se_detecta_por_contenido(tmp_path, codificacion):
    ruta = construir(tmp_path / "t.dbf", EGR, [fila("egresos", APELL="PEÑA QUIÑONES")],
                     codepage=0x00, encoding=codificacion)
    _, filas, rep = M.leer_dbf(ruta)
    assert rep.codificacion == codificacion
    assert "no declarada" in rep.como_codificacion
    assert filas[0][I_APELL] == "PEÑA QUIÑONES"


def test_declaracion_contradicha_por_el_contenido(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR, [fila("egresos", APELL="PEÑA QUIÑONES")],
                     codepage=0x02, encoding="cp1252")     # declara cp850, es cp1252
    _, filas, rep = M.leer_dbf(ruta)
    assert rep.codificacion == "cp1252"
    assert "CONTRADICHA" in rep.como_codificacion
    assert "ES005" in _codigos(rep, "grave")
    assert filas[0][I_APELL] == "PEÑA QUIÑONES"


def test_un_caracter_raro_aislado_no_es_encoding_mixto(tmp_path):
    """La corrección de octubre: 0xD1 es 'Ð' en cp850, raro pero legal. Un
    archivo cp850 sano con un solo 0xD1 no debe marcarse como mixto."""
    filas = [fila("egresos", APELL="PEÑA QUIÑONES") for _ in range(50)]
    filas.append(fila("egresos", APELL="ÐIAZ"))             # una celda mal tecleada
    ruta = construir(tmp_path / "t.dbf", EGR, filas, codepage=0x00, encoding="cp850")
    _, _, rep = M.leer_dbf(ruta)
    assert rep.codificacion == "cp850"
    assert "ES005" not in _codigos(rep, "grave")
    assert "ES005" in _codigos(rep, "advertencia")          # se informa, aislado


def test_consolidado_con_bytes_de_dos_paginas_es_encoding_mixto(tmp_path):
    """Firma de un consolidado armado concatenando bytes crudos: la mitad de
    las Ñ en cp850 (0xA5) y la otra mitad en cp1252 (0xD1)."""
    filas = ([fila("egresos", APELL="PEÑA".encode("cp850")) for _ in range(30)]
             + [fila("egresos", APELL="PEÑA".encode("cp1252")) for _ in range(30)])
    ruta = construir(tmp_path / "t.dbf", EGR, filas, codepage=0x00)
    _, _, rep = M.leer_dbf(ruta)
    graves = [h.detalle for h in rep.hallazgos if h.severidad == "grave"]
    assert any("encoding MIXTO" in g for g in graves)


def test_relleno_nulo_en_campos_n_y_d(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR, [fila("egresos")],
                     relleno_nulo=True, codepage=0x02)
    _, filas, _ = M.leer_dbf(ruta)
    assert filas[0][I_EDAD] == 1
    assert filas[0][I_FECING] == dt.date(2026, 7, 15)


def test_visual_foxpro_con_datetime_y_nullflags(tmp_path):
    campos = [(n, "T" if n == "FECHAREG" else t, lon, d)
              for n, t, lon, d in campos_de("emergencias")]
    campos.append(("_NullFlags", "0", 1, 0))
    valores = []
    for nombre, tipo, _, _ in campos:
        if nombre == "_NullFlags":
            valores.append(None)
        elif nombre == "RENIPRESS":
            valores.append("0099000012")
        elif tipo in ("D", "T"):
            valores.append(dt.date(2026, 7, 3))
        elif tipo == "N":
            valores.append(1)
        else:
            valores.append("1")
    ruta = construir(tmp_path / "t.dbf", campos, [valores], version=0x30,
                     codepage=0x03, extra_hdr=263, encoding="cp1252")
    nombres, filas, rep = M.leer_dbf(ruta)
    assert len(nombres) == 57                                # sin _NullFlags
    assert filas[0][nombres.index("FECHAREG")] == dt.date(2026, 7, 3)
    assert "EST-VFP" in _codigos(rep, "info")
    assert rep.ajustes["FECHAREG: hora descartada al convertir T a D"] == 1


def test_campo_angosto_y_saturado_es_posible_truncamiento_en_origen(tmp_path):
    campos = [(n, t, 8 if n == "NUMHC" else 60 if n == "APELL" else lon, d)
              for n, t, lon, d in EGR]
    ruta = construir(tmp_path / "t.dbf", campos,
                     [fila("egresos", NUMHC="12345678")], codepage=0x02)
    _, _, rep = M.leer_dbf(ruta)
    es002 = [h.campo for h in rep.hallazgos if h.codigo == "ES002"]
    es001 = [h.campo for h in rep.hallazgos if h.codigo == "ES001"]
    assert es002 == ["NUMHC"]
    assert {"NUMHC", "APELL"} <= set(es001)


def test_reclen_mayor_que_los_campos_no_cuadra_con_el_archivo(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR, [fila("egresos")], codepage=0x02)
    b = bytearray(ruta.read_bytes())
    b[10:12] = (999).to_bytes(2, "little")
    ruta.write_bytes(bytes(b))
    _, _, rep = M.leer_dbf(ruta)
    assert {"EST-CONTEO", "EST-TAMANO"} <= set(_codigos(rep, "grave"))


def test_reclen_menor_que_los_campos_detiene_la_lectura(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR, [fila("egresos")], codepage=0x02)
    b = bytearray(ruta.read_bytes())
    b[10:12] = (100).to_bytes(2, "little")
    ruta.write_bytes(bytes(b))
    with pytest.raises(M.ErrorDBF, match="desalineados"):
        M.leer_dbf(ruta)


def test_archivo_recodificado_en_utf16_se_detiene(tmp_path):
    sano = construir(tmp_path / "t.dbf", EGR, [fila("egresos")], codepage=0x02)
    corrupto = tmp_path / "u.dbf"
    corrupto.write_bytes(b"".join(bytes([x, 0]) for x in sano.read_bytes()[:2000]))
    with pytest.raises(M.ErrorDBF, match="UTF-16"):
        M.leer_dbf(corrupto)


def test_el_xlsx_de_salida_conserva_ceros_y_fechas(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR,
                     [fila("egresos", RENIPRESS="99000012", APELL="PEÑA")], codepage=0x02)
    nombres, filas, _ = M.leer_dbf(ruta)
    M.escribir_xlsx(tmp_path / "t.xlsx", nombres, filas)
    r = [c.value for c in openpyxl.load_workbook(tmp_path / "t.xlsx").active[2]]
    assert r[0] == "99000012"                      # texto, no número: sin perder ceros
    assert r[I_APELL] == "PEÑA"
    assert isinstance(r[I_FECING], dt.datetime)


def test_coincide_con_dbfread_como_oraculo_independiente(tmp_path):
    ruta = construir(tmp_path / "t.dbf", EGR,
                     [fila("egresos", APELL="PEÑA"), fila("egresos", APELL="SILVA")],
                     codepage=0x02)
    nombres, filas, _ = M.leer_dbf(ruta)
    registros = list(dbfread.DBF(str(ruta), encoding="cp850"))
    assert len(registros) == len(filas)
    for reg, propia in zip(registros, filas):
        for nombre, valor in zip(nombres, propia):
            esperado = reg[nombre]
            if isinstance(esperado, str):
                esperado = esperado.strip()
            assert valor == esperado or (valor in ("", None) and esperado in ("", None))
