# -*- coding: utf-8 -*-
"""Escritor .dbf: los casos del antiguo banco de pruebas, con aserciones."""
import datetime as dt
from collections import Counter

import dbfread
import pytest

from dbf_fabrica import campos_de, construir, dict_base, fila, xlsx_de
from validador_seem import dbf as M


def _escribir(tmp_path, trama, filas, **kw):
    entrada = xlsx_de(tmp_path / "e.xlsx", trama, filas, extra=kw.pop("extra", ()))
    salida = tmp_path / "e.dbf"
    return M.escribir_dbf(entrada, salida, **kw), salida


def _releer(salida):
    nombres, filas, _ = M.leer_dbf(salida)
    return [dict(zip(nombres, f)) for f in filas]


def test_escritura_basica_con_round_trip_y_oraculo(tmp_path):
    rep, salida = _escribir(tmp_path, "egresos", [
        dict_base("egresos", APELL="PEÑA QUIÑONES", NOMB="JOSE MARIA"),
        dict_base("egresos", APELL="MUÑOZ", NOMB="ANA"),
    ], extra=("OBSERVACIONES", "CONSTANCIA"))
    assert rep.round_trip_ok
    bruto = salida.read_bytes()
    assert bruto[0] == 0x03 and bruto[29] == 0x02           # dBASE III, cp850 declarada
    assert "OBSERVACIONES (ajena conocida)" in rep.columnas_descartadas
    r = list(dbfread.DBF(str(salida), encoding="cp850"))
    assert r[0]["APELL"].strip() == "PEÑA QUIÑONES"
    assert r[0]["FECING"] == dt.date(2026, 7, 15)


def test_es006_completa_ceros_a_la_izquierda(tmp_path):
    rep, salida = _escribir(tmp_path, "emergencias", [
        dict_base("emergencias", RENIPRESS="99000013", DESTINO="3", ETNIA="1",
                  UBIG_PROCE="1234"),
    ])
    d = _releer(salida)[0]
    assert (d["RENIPRESS"], d["DESTINO"], d["ETNIA"], d["UBIG_PROCE"]) == \
        ("0099000013", "03", "01", "001234")
    assert rep.round_trip_ok


def test_es003_identificador_vacio_texto_truncado_con_constancia(tmp_path):
    rep, salida = _escribir(tmp_path, "egresos", [
        dict_base("egresos", NUMHC="1234567890123456789",   # C15: no cabe
                  APELL="A" * 60,                            # C50: se trunca
                  UPS="2301234"),                            # C6: no identificador
    ])
    d = _releer(salida)[0]
    assert d["NUMHC"] == ""          # un identificador truncado apuntaría a otra persona
    assert len(d["APELL"]) == 50
    assert d["UPS"] == "230123"
    acciones = {(c.campo, c.accion) for c in rep.constancias}
    assert ("NUMHC", "identificador que no cabe: se escribe VACIO") in acciones
    assert ("APELL", "truncado con constancia") in acciones


def test_numerico_que_no_cabe_se_escribe_vacio(tmp_path):
    rep, salida = _escribir(tmp_path, "egresos", [dict_base("egresos", EDAD=1500)])
    assert _releer(salida)[0]["EDAD"] is None     # 150 sería una edad válida y falsa
    assert [(c.campo, c.long_antes, c.long_despues) for c in rep.constancias] == \
        [("EDAD", 4, 0)]


def test_marcadores_textuales_de_nulo(tmp_path):
    rep, salida = _escribir(tmp_path, "egresos", [
        dict_base("egresos", ETNIA="NULL", CONDICION="N/A", FINANCIA="na"),
    ])
    d = _releer(salida)[0]
    assert (d["ETNIA"], d["CONDICION"], d["FINANCIA"]) == ("", "", "")
    assert sum(1 for k in rep.ajustes if k.startswith("RE-NULO")) == 3


def test_transliteracion_uno_a_uno_y_caracter_no_representable(tmp_path):
    _, salida = _escribir(tmp_path, "egresos", [
        dict_base("egresos", NOMB="JOSE ‘PEPE’ — MÁRQUEZ")])
    assert _releer(salida)[0]["NOMB"] == "JOSE 'PEPE' - MÁRQUEZ"
    with pytest.raises(M.ErrorDBF, match="U\\+4E2D"):
        _escribir(tmp_path, "egresos", [dict_base("egresos", NOMB="TEST 中")])


def test_cobertura_foraneo_ausentes_y_sin_actividad(tmp_path):
    filas = [dict_base("egresos", RENIPRESS=e.renipress) for e in M.REGISTRO_EESS[:9]]
    filas.append(dict_base("egresos", RENIPRESS="0099000099"))
    rep, _ = _escribir(tmp_path, "egresos", filas, sin_actividad=("0099000002",))
    cob = rep.cobertura
    assert cob.foraneos == ["0099000099"]
    assert cob.sin_actividad == ["0099000002"]
    assert cob.ausentes == ["0099000014", "0099000015"]      # Hospital D y E
    assert cob.fuera_de_trama == ["0099000001"]              # CMI 1 no envía egresos
    assert cob.parcial
    assert any(h.codigo == "EST-JURISDICCION" for h in rep.hallazgos)


def test_round_trip_detecta_un_byte_alterado(tmp_path):
    rep, salida = _escribir(tmp_path, "egresos", [dict_base("egresos", APELL="TORRES")])
    _, _, esperado = M.leer_xlsx_para_dbf(tmp_path / "e.xlsx")
    textos = [[M.normalizar(v, c, "egresos", "e", Counter(), [])
               for c, v in zip(M.DICC_EGRESOS, esperado[0])]]
    assert M.verificar_round_trip(salida, "egresos", textos)[0]

    bruto = bytearray(salida.read_bytes())
    hdrlen = int.from_bytes(bruto[8:10], "little")
    desplazamiento = 1 + sum(c.longitud for c in M.DICC_EGRESOS[:10])   # inicio de APELL
    bruto[hdrlen + desplazamiento] = ord("X")
    salida.write_bytes(bytes(bruto))
    ok, detalle = M.verificar_round_trip(salida, "egresos", textos)
    assert not ok
    assert detalle == ["APELL: 1 valores no coinciden al releer"]


def test_si_el_round_trip_falla_el_dbf_se_borra_y_no_se_entrega(tmp_path, monkeypatch):
    monkeypatch.setattr(M, "verificar_round_trip",
                        lambda ruta, trama, esperado: (False, ["simulado"]))
    rep, salida = _escribir(tmp_path, "egresos", [dict_base("egresos")])
    assert rep.round_trip_ok is False
    assert not salida.exists()
    assert any(h.codigo == "RT" and h.severidad == "grave" for h in rep.hallazgos)


def test_volcado_hexadecimal_anotado(tmp_path):
    _, salida = _escribir(tmp_path, "egresos", [dict_base("egresos")])
    texto = M.volcado_hex(salida, registros=1)
    assert "byte 29     codepage     0x02  cp850" in texto
    assert "(debe ser 0x0D)" in texto and ": 0x0D" in texto
    assert "ultimo byte: 0x1A" in texto
    assert "REGISTRO 1" in texto


def test_ida_y_vuelta_dbf_xlsx_dbf_identica_byte_a_byte(tmp_path):
    """Con los códigos de ancho fijo completos, el escritor no tiene nada que
    normalizar: el .dbf que vuelve es idéntico al que entró."""
    campos = campos_de("egresos")
    filas = [fila("egresos", completa=True, APELL="PEÑA QUIÑONES", EDAD=7)] * 50
    ida = construir(tmp_path / "ida.dbf", campos, filas, codepage=0x02)
    nombres, leidas, _ = M.leer_dbf(ida)
    M.escribir_xlsx(tmp_path / "ida.xlsx", M.encabezados_tramados(nombres, "egresos"), leidas)
    rep = M.escribir_dbf(tmp_path / "ida.xlsx", tmp_path / "vuelta.dbf")
    assert rep.round_trip_ok
    assert not rep.ajustes                       # nada que normalizar
    assert (tmp_path / "vuelta.dbf").read_bytes() == ida.read_bytes()
