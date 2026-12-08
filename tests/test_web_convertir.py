# -*- coding: utf-8 -*-
"""
Tests de la interfaz web: conversor .dbf y ciclo de vida de los archivos.

Todo sobre datos sintéticos. Cada test usa carpetas de trabajo propias, así que
no deja archivos en el repositorio.
"""
import datetime as dt
import io
import os
import re
import time
from pathlib import Path

import openpyxl
import pytest

import web.app as webapp
from validador_seem import dbf
from validador_seem.sintetico import generar

# Valores que no deben aparecer nunca en un reporte (invariante del conversor).
APELLIDO_TESTIGO = "ZZTESTIGOAPELLIDOZZ"
DOCUMENTO_TESTIGO = "87654321"


@pytest.fixture
def entorno(tmp_path, monkeypatch):
    subidas = tmp_path / "uploads"
    salidas = tmp_path / "outputs"
    subidas.mkdir()
    salidas.mkdir()
    monkeypatch.setattr(webapp, "UPLOAD_DIR", subidas)
    monkeypatch.setattr(webapp, "OUTPUT_DIR", salidas)
    webapp.app.config["TESTING"] = True
    return webapp.app.test_client(), subidas, salidas, tmp_path


def _xlsx_con_testigos(ruta, trama="egresos", renipress="0099000011", filas=3):
    """Un .xlsx de la trama con valores reconocibles en APELL y DOC_IDEN."""
    campos = dbf.DICCIONARIOS[trama]
    nombres = [c.nombre for c in campos]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(dbf.encabezados_tramados(nombres, trama))
    for _ in range(filas):
        fila = []
        for c in campos:
            if c.nombre == "RENIPRESS":
                fila.append(renipress)
            elif c.nombre == "APELL":
                fila.append(APELLIDO_TESTIGO)
            elif c.nombre == "DOC_IDEN":
                fila.append(DOCUMENTO_TESTIGO)
            elif c.tipo == "D":
                fila.append(dt.date(2026, 7, 15))
            elif c.tipo == "N":
                fila.append(1)
            else:
                fila.append("1")
        ws.append(fila)
    wb.save(ruta)
    return ruta


def _dbf_desde_xlsx(xlsx, dbf_ruta):
    rep = dbf.escribir_dbf(Path(xlsx), Path(dbf_ruta))
    assert rep.round_trip_ok
    return dbf_ruta


def _subir(cliente, ruta, **opciones):
    datos = {"accion": "convertir",
             "archivo": (io.BytesIO(Path(ruta).read_bytes()), Path(ruta).name)}
    datos.update(opciones)
    return cliente.post("/convertir", data=datos,
                        content_type="multipart/form-data")


def _enlaces(html, prefijo="/convertir/descargar/"):
    return re.findall(re.escape(prefijo) + r'([^"]+)"', html)


# --------------------------------------------------------------------------- #
# Formulario
# --------------------------------------------------------------------------- #
def test_formulario_de_conversion(entorno):
    cliente, *_ = entorno
    r = cliente.get("/convertir")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert 'name="archivo"' in html
    assert 'value="ejemplo"' in html
    # la casilla de forzar la salida existe y viene desmarcada
    assert re.search(r'<input type="checkbox" name="forzar_salida">', html)


def test_sin_archivo_vuelve_al_formulario(entorno):
    cliente, *_ = entorno
    r = cliente.post("/convertir", data={"accion": "convertir"})
    assert r.status_code == 302


# --------------------------------------------------------------------------- #
# Ejemplo sintético
# --------------------------------------------------------------------------- #
def test_ejemplo_sintetico_escribe_dbf_con_round_trip(entorno):
    cliente, subidas, salidas, _ = entorno
    r = cliente.post("/convertir", data={"accion": "ejemplo"})
    html = r.get_data(as_text=True)
    assert r.status_code == 200
    assert "Round-trip verificado" in html
    assert "Apto para entrega" in html
    enlaces = _enlaces(html)
    assert any(e.endswith("ejemplo_emergencias_sintetico.dbf") for e in enlaces)
    assert any(e.endswith(".txt") for e in enlaces)
    assert list(subidas.iterdir()) == []          # la base generada no queda
    # el reporte muestra el nombre del archivo, no el nombre interno único
    reporte = [e for e in enlaces if e.endswith(".txt")][0]
    texto = cliente.get(f"/convertir/descargar/{reporte}").get_data(as_text=True)
    assert "ejemplo_emergencias_sintetico.xlsx" in texto
    assert not re.search(r"[0-9a-f]{32}__", texto)


def test_ejemplo_respeta_la_trama_elegida(entorno):
    cliente, *_ = entorno
    r = cliente.post("/convertir", data={"accion": "ejemplo", "trama": "egresos"})
    assert "ejemplo_egresos_sintetico.dbf" in r.get_data(as_text=True)


# --------------------------------------------------------------------------- #
# Lectura .dbf -> .xlsx
# --------------------------------------------------------------------------- #
def test_lectura_entrega_xlsx_y_la_descarga_lo_borra(entorno):
    cliente, subidas, salidas, tmp = entorno
    xlsx = _xlsx_con_testigos(tmp / "base.xlsx")
    origen = _dbf_desde_xlsx(xlsx, tmp / "base.dbf")

    r = _subir(cliente, origen)
    html = r.get_data(as_text=True)
    assert r.status_code == 200
    assert "Lectura sin hallazgos graves" in html
    assert list(subidas.iterdir()) == []          # la entrada no se conserva

    xlsx_salida = [e for e in _enlaces(html) if e.endswith(".xlsx")]
    assert len(xlsx_salida) == 1
    d = cliente.get(f"/convertir/descargar/{xlsx_salida[0]}")
    assert d.status_code == 200
    assert d.data[:2] == b"PK"                    # es un .xlsx
    assert 'filename=base.xlsx' in d.headers["Content-Disposition"]
    assert not (salidas / xlsx_salida[0]).exists()
    # una segunda descarga ya no encuentra el archivo
    assert cliente.get(f"/convertir/descargar/{xlsx_salida[0]}").status_code == 302


def test_lectura_con_hallazgos_graves_no_entrega_xlsx_salvo_que_se_fuerce(entorno):
    cliente, _, _, tmp = entorno
    # un establecimiento fuera del registro es un hallazgo grave de lectura
    xlsx = _xlsx_con_testigos(tmp / "foranea.xlsx", renipress="0099000099")
    origen = _dbf_desde_xlsx(xlsx, tmp / "foranea.dbf")

    html = _subir(cliente, origen).get_data(as_text=True)
    assert "No se entrega el .xlsx" in html
    assert not [e for e in _enlaces(html) if e.endswith(".xlsx")]
    assert [e for e in _enlaces(html) if e.endswith(".txt")]

    html = _subir(cliente, origen, forzar_salida="on").get_data(as_text=True)
    assert "marcaste forzar la salida" in html
    assert [e for e in _enlaces(html) if e.endswith(".xlsx")]


def test_archivo_utf16_se_detiene_con_su_motivo(entorno):
    cliente, subidas, salidas, tmp = entorno
    xlsx = _xlsx_con_testigos(tmp / "base.xlsx")
    sano = Path(_dbf_desde_xlsx(xlsx, tmp / "base.dbf")).read_bytes()
    corrupto = tmp / "corrupto.dbf"
    corrupto.write_bytes(b"".join(bytes([b, 0]) for b in sano[:2000]))

    html = _subir(cliente, corrupto).get_data(as_text=True)
    assert "Conversión detenida" in html
    assert "UTF-16" in html
    assert _enlaces(html) == []
    assert list(subidas.iterdir()) == []
    assert list(salidas.iterdir()) == []


# --------------------------------------------------------------------------- #
# Escritura .xlsx -> .dbf
# --------------------------------------------------------------------------- #
def test_escritura_entrega_dbf_y_volcado_sin_registros(entorno):
    cliente, subidas, _, tmp = entorno
    entrada = tmp / "demo.xlsx"
    generar("emergencias", "202507", 50, str(entrada), semilla=3)

    html = _subir(cliente, entrada).get_data(as_text=True)
    assert "Round-trip verificado" in html
    assert "DESCRIPTORES" in html                 # volcado de la cabecera
    assert "REGISTRO 1" not in html               # sin registros: tienen valores
    dbfs = [e for e in _enlaces(html) if e.endswith(".dbf")]
    assert len(dbfs) == 1
    d = cliente.get(f"/convertir/descargar/{dbfs[0]}")
    assert d.data[0] == 0x03 and d.data[29] == 0x02   # dBASE III, cp850 declarada
    assert list(subidas.iterdir()) == []


def test_xlsx_que_no_se_puede_abrir_no_rompe_la_pagina(entorno):
    cliente, subidas, _, tmp = entorno
    falso = tmp / "falso.xlsx"
    falso.write_bytes(b"esto no es un libro de Excel")
    r = _subir(cliente, falso)
    assert r.status_code == 200
    assert "No se pudo abrir el archivo" in r.get_data(as_text=True)
    assert list(subidas.iterdir()) == []


# --------------------------------------------------------------------------- #
# Invariante: el reporte nunca contiene valores de celdas
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("sentido", ["lectura", "escritura"])
def test_reporte_no_contiene_valores_de_celdas(entorno, sentido):
    cliente, _, _, tmp = entorno
    xlsx = _xlsx_con_testigos(tmp / "testigos.xlsx")
    entrada = xlsx if sentido == "escritura" else _dbf_desde_xlsx(xlsx, tmp / "t.dbf")

    html = _subir(cliente, entrada).get_data(as_text=True)
    reporte = [e for e in _enlaces(html) if e.endswith(".txt")][0]
    texto = cliente.get(f"/convertir/descargar/{reporte}").get_data(as_text=True)
    for testigo in (APELLIDO_TESTIGO, DOCUMENTO_TESTIGO):
        assert testigo not in html
        assert testigo not in texto


# --------------------------------------------------------------------------- #
# Validador: nombres únicos y descarga con el nombre visible
# --------------------------------------------------------------------------- #
def test_procesar_usa_nombres_unicos_en_el_servidor(entorno):
    cliente, _, salidas, tmp = entorno
    entrada = tmp / "demo.xlsx"
    generar("emergencias", "202507", 20, str(entrada), semilla=5)

    nombres = []
    for _ in range(2):
        r = cliente.post("/procesar", data={
            "tipo": "emergencias", "periodo": "202507",
            "base": (io.BytesIO(entrada.read_bytes()), "demo.xlsx"),
        }, content_type="multipart/form-data")
        nombres += [e for e in _enlaces(r.get_data(as_text=True), "/descargar/")
                    if e.endswith(".xlsx")]
    assert len(nombres) == 2 and nombres[0] != nombres[1]
    assert all(n.endswith("__202507_EMERGENCIAS_Output.xlsx") for n in nombres)

    d = cliente.get(f"/descargar/{nombres[0]}")
    assert "filename=202507_EMERGENCIAS_Output.xlsx" in d.headers["Content-Disposition"]
    assert (salidas / nombres[1]).exists()        # la otra salida sigue intacta


# --------------------------------------------------------------------------- #
# Purga de lo que nadie descarga
# --------------------------------------------------------------------------- #
def test_se_purga_lo_que_supera_el_tiempo_de_vida(entorno):
    cliente, subidas, salidas, _ = entorno
    viejo = salidas / "viejo__x.xlsx"
    viejo_sub = subidas / "viejo__y.dbf"
    nuevo = salidas / "nuevo__z.xlsx"
    for p in (viejo, viejo_sub, nuevo):
        p.write_bytes(b"x")
    hace = time.time() - (webapp.TTL_MINUTOS + 1) * 60
    os.utime(viejo, (hace, hace))
    os.utime(viejo_sub, (hace, hace))

    cliente.get("/convertir")
    assert not viejo.exists()
    assert not viejo_sub.exists()
    assert nuevo.exists()
