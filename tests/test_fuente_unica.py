# -*- coding: utf-8 -*-
"""
El validador usa el mismo lector y el mismo esquema que el conversor.

Antes, core.py leía los .dbf con dbfread (cp850, luego latin-1, y en último
caso reemplazando caracteres sin avisar) y declaraba sus propias tramas, con
18 encabezados en desacuerdo con el diccionario.
"""
import datetime as dt
import io
from pathlib import Path

import pytest

import web.app as webapp
from dbf_fabrica import campos_de, construir, fila
from validador_seem import dbf
from validador_seem.core import CONFIG, nombre_real, procesar

FECHA = dt.datetime(2026, 8, 12)


def _validar(tipo, ruta):
    return procesar(tipo, "202607", FECHA, str(ruta), 0.85, limpiar_horas_obs=True)


@pytest.mark.parametrize("tipo", ["egresos", "emergencias"])
def test_las_tramas_del_validador_salen_del_diccionario(tipo):
    trama = CONFIG[tipo]["trama"]
    assert [nombre_real(h) for h in trama] == [c.nombre for c in dbf.DICCIONARIOS[tipo]]
    assert trama == dbf.encabezados_tramados([nombre_real(h) for h in trama], tipo)
    assert "EDAD,N,3,0" in trama
    assert not any(h.endswith(",D") or ",N,20," in h for h in trama)


def test_un_dbf_cp1252_sin_declarar_se_valida_con_el_texto_correcto(tmp_path):
    """Con dbfread, cp850 estricto decodificaba sin error un archivo cp1252 y
    cada Ñ salía como Ð. Ahora la página se detecta por archivo."""
    ruta = construir(tmp_path / "t.dbf", campos_de("egresos"),
                     [fila("egresos", APELL="PEÑA QUIÑONES")], codepage=0x00,
                     encoding="cp1252")
    _, _, filas, resumen, _ = _validar("egresos", ruta)
    assert filas[0]["APELL"] == "PEÑA QUIÑONES"
    lectura = resumen["lecturas_dbf"][0]
    assert lectura["codificacion"] == "cp1252"
    assert lectura["archivo"] == "t.dbf"


def test_un_dbf_ilegible_detiene_la_validacion(tmp_path):
    sano = construir(tmp_path / "t.dbf", campos_de("egresos"), [fila("egresos")],
                     codepage=0x02)
    corrupto = tmp_path / "u.dbf"
    corrupto.write_bytes(b"".join(bytes([x, 0]) for x in sano.read_bytes()[:2000]))
    with pytest.raises(dbf.ErrorDBF, match="UTF-16"):
        _validar("egresos", corrupto)


def test_los_hallazgos_graves_de_lectura_no_bloquean_la_validacion(tmp_path):
    ruta = construir(tmp_path / "t.dbf", campos_de("egresos"),
                     [fila("egresos", RENIPRESS="0099000099")], codepage=0x02)
    _, _, filas, resumen, _ = _validar("egresos", ruta)
    assert len(filas) == 1                                  # se validó igual
    graves = resumen["lecturas_dbf"][0]["graves"]
    assert any("EST-JURISDICCION" in g for g in graves)


def test_un_xlsx_no_produce_lectura_dbf(tmp_path):
    from validador_seem.sintetico import generar
    entrada = tmp_path / "s.xlsx"
    generar("egresos", "202607", 10, str(entrada), semilla=1)
    assert _validar("egresos", entrada)[3]["lecturas_dbf"] == []


# --------------------------------------------------------------------------- #
# Web
# --------------------------------------------------------------------------- #
@pytest.fixture
def cliente(tmp_path, monkeypatch):
    for nombre in ("UPLOAD_DIR", "OUTPUT_DIR"):
        carpeta = tmp_path / nombre
        carpeta.mkdir()
        monkeypatch.setattr(webapp, nombre, carpeta)
    webapp.app.config["TESTING"] = True
    return webapp.app.test_client()


def _post(cliente, ruta):
    return cliente.post("/procesar", data={
        "tipo": "egresos", "periodo": "202607",
        "base": (io.BytesIO(Path(ruta).read_bytes()), Path(ruta).name),
    }, content_type="multipart/form-data", follow_redirects=True).get_data(as_text=True)


def test_web_muestra_la_lectura_del_dbf(cliente, tmp_path):
    ruta = construir(tmp_path / "foranea.dbf", campos_de("egresos"),
                     [fila("egresos", RENIPRESS="0099000099")], codepage=0x02)
    html = _post(cliente, ruta)
    assert "Lectura del .dbf" in html
    assert "foranea.dbf" in html                     # nombre visible, sin prefijo
    assert "EST-JURISDICCION" in html


def test_web_dbf_ilegible_vuelve_con_el_motivo(cliente, tmp_path):
    sano = construir(tmp_path / "t.dbf", campos_de("egresos"), [fila("egresos")],
                     codepage=0x02)
    corrupto = tmp_path / "danado.dbf"
    corrupto.write_bytes(b"".join(bytes([x, 0]) for x in sano.read_bytes()[:2000]))
    html = _post(cliente, corrupto)
    assert "No se pudo leer un .dbf" in html and "UTF-16" in html
