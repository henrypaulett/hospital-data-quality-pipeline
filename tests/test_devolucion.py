# -*- coding: utf-8 -*-
"""
Tests de la devolución por establecimiento.

Base sintética armada a mano para saber exactamente qué registro tiene qué
error y en qué fila del archivo de entrada está.
"""
import datetime as dt
import io
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

import web.app as webapp
from validador_seem.core import CONFIG, nombre_real, procesar
from validador_seem.devolucion import FORANEO, generar_devolucion, nombre_archivo

PERIODO = "202507"
FECHA = dt.datetime(2025, 8, 12)
HOSP_A, HOSP_B, CMI_2 = "0099000011", "0099000012", "0099000002"
RAIZ = Path(__file__).resolve().parent.parent


def _fila(renipress, numhc, **cambios):
    f = dt.datetime(2025, 7, 10)
    d = {
        "RENIPRESS": renipress, "E_UBIG": "150137", "FECATE": f, "NUMHC": numhc,
        "SEXO": "2", "EDAD": 30, "TIPOEDAD": "1", "UPS": "230101",
        "CODDIAG1": "J00X", "FECEGR": f, "CODPSAL": "20000025601",
        "OBSERV": 0, "TOTALEST": 0, "FECHAREG": f, "PRIORIDAD": "2",
    }
    d.update(cambios)
    return d


# Filas del archivo de entrada (la fila 1 de Excel es el encabezado):
#   2  Hospital A  correcta
#   3  Hospital A  PRIORIDAD=0  -> RE024 la elimina antes de validar
#   4  Hospital A  SEXO=9                         -> 1 observación
#   5  Hospital B  CODPSAL vacío + SEXO=9         -> 2 observaciones
#   6  Hospital B  CODDIAG1 obstétrico con SEXO=1 -> 1 observación
#   7  CMI 2       correcta
#   8  foráneo     SEXO=9                         -> 1 observación
FILAS = [
    _fila(HOSP_A, "A-OK"),
    _fila(HOSP_A, "A-CERO", PRIORIDAD="0"),
    _fila(HOSP_A, "A-SEXO", SEXO="9"),
    _fila(HOSP_B, "B-DOBLE", CODPSAL="", SEXO="9"),
    _fila(HOSP_B, "B-OBST", CODDIAG1="O800", SEXO="1"),
    _fila(CMI_2, "C-OK"),
    _fila("0099000099", "F-SEXO", SEXO="9"),
]


def _escribir_entrada(ruta, filas=FILAS):
    trama = CONFIG["emergencias"]["trama"]
    campos = [nombre_real(t) for t in trama]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(trama))
    for d in filas:
        ws.append([d.get(c) for c in campos])
    wb.save(ruta)
    return ruta


def _validar(entrada):
    return procesar("emergencias", PERIODO, FECHA, str(entrada), 0.85,
                    limpiar_horas_obs=True)


@pytest.fixture
def devolucion(tmp_path):
    entrada = _escribir_entrada(tmp_path / "consolidado.xlsx")
    trama, dicc, filas, resumen, _ = _validar(entrada)
    ruta_zip = tmp_path / "dev.zip"
    info = generar_devolucion("emergencias", PERIODO, trama, dicc, filas,
                              resumen, ruta_zip)
    return info, zipfile.ZipFile(ruta_zip), resumen, entrada


def _hoja(zf, nombre, hoja):
    wb = openpyxl.load_workbook(io.BytesIO(zf.read(nombre)))
    filas = list(wb[hoja].values)
    return filas[0], filas[1:]


# --------------------------------------------------------------------------- #
# Contenido del .zip
# --------------------------------------------------------------------------- #
def test_un_archivo_por_establecimiento_con_observaciones(devolucion):
    info, zf, *_ = devolucion
    esperados = {
        "202507_EMERGENCIAS_Hospital_A_observados.xlsx",
        "202507_EMERGENCIAS_Hospital_B_observados.xlsx",
        "202507_EMERGENCIAS_FORANEO_observados.xlsx",
        "LEEME.txt",
    }
    assert set(zf.namelist()) == esperados
    assert info["establecimientos"] == 3
    assert info["registros_observados"] == 4


def test_cada_archivo_trae_solo_filas_observadas_de_su_establecimiento(devolucion):
    _, zf, *_ = devolucion
    for nombre, codigo, numhcs in [
        ("202507_EMERGENCIAS_Hospital_A_observados.xlsx", HOSP_A, {"A-SEXO"}),
        ("202507_EMERGENCIAS_Hospital_B_observados.xlsx", HOSP_B, {"B-DOBLE", "B-OBST"}),
    ]:
        cab, filas = _hoja(zf, nombre, "Observados")
        i_ren = cab.index("RENIPRESS,C,10")
        i_hc = cab.index("NUMHC,C,15")
        assert {f[i_ren] for f in filas} == {codigo}
        assert {f[i_hc] for f in filas} == numhcs
        assert cab[-1] == "OBSERVACIONES"
        assert all(f[-1] for f in filas)


def test_fila_origen_apunta_a_la_fila_correcta_aunque_re024_elimine_filas(devolucion):
    _, zf, _, entrada = devolucion
    ws = openpyxl.load_workbook(entrada).active
    i_hc_entrada = [c.value for c in ws[1]].index("NUMHC,C,15") + 1
    for nombre in zf.namelist():
        if not nombre.endswith(".xlsx"):
            continue
        cab, filas = _hoja(zf, nombre, "Observados")
        assert cab[:2] == ("ARCHIVO_ORIGEN", "FILA_ORIGEN")
        i_hc = cab.index("NUMHC,C,15")
        for f in filas:
            assert f[0] == "consolidado.xlsx"
            assert ws.cell(f[1], i_hc_entrada).value == f[i_hc]
    # B-DOBLE está en la fila 5 del archivo, no en la 4 que tendría tras RE024
    _, filas_b = _hoja(zf, "202507_EMERGENCIAS_Hospital_B_observados.xlsx", "Observados")
    assert sorted(f[1] for f in filas_b) == [5, 6]


def test_el_resumen_cuadra_con_el_total_del_validador(devolucion):
    _, zf, resumen, _ = devolucion
    total = 0
    for nombre in zf.namelist():
        if not nombre.endswith(".xlsx"):
            continue
        _, filas = _hoja(zf, nombre, "Resumen")
        total += sum(f[1] for f in filas
                     if f and isinstance(f[0], str) and re.match(r"RE\d{3} — ", f[0]))
    assert total == resumen["total_registro"] == 5


def test_resumen_del_establecimiento(devolucion):
    _, zf, *_ = devolucion
    primera, resto = _hoja(zf, "202507_EMERGENCIAS_Hospital_B_observados.xlsx", "Resumen")
    pares = {f[0]: f[1] for f in [primera, *resto] if f and f[0]}
    assert pares["Establecimiento"] == f"{HOSP_B} Hospital B"
    assert pares["Registros observados"] == "2 de 2"
    assert pares["RE004 — Los siguientes campo(s) no deben estar vacios"] == 1
    assert pares["RE012 — SEXO fuera de rango (1 o 2)"] == 1
    assert pares["RE017 — CODDIAG1 incorrecto segun sexo de PX"] == 1


def test_leeme_lista_tambien_a_los_que_no_tienen_observaciones(devolucion):
    _, zf, *_ = devolucion
    leeme = zf.read("LEEME.txt").decode("utf-8")
    assert re.search(r"0099000002 CMI 2\s+1\s+0\s+sin observaciones", leeme)
    assert re.search(r"0099000014 Hospital D\s+0\s+0\s+sin registros en la base", leeme)
    assert "Fuera de la jurisdicción" in leeme
    assert "Observaciones (instancias): 5" in leeme


def test_sin_observaciones_no_genera_zip(tmp_path):
    entrada = _escribir_entrada(tmp_path / "limpio.xlsx",
                                [_fila(HOSP_A, "OK1"), _fila(CMI_2, "OK2")])
    trama, dicc, filas, resumen, _ = _validar(entrada)
    ruta = tmp_path / "dev.zip"
    assert generar_devolucion("emergencias", PERIODO, trama, dicc, filas,
                              resumen, ruta) is None
    assert not ruta.exists()


def test_varios_archivos_conservan_su_origen(tmp_path):
    a = _escribir_entrada(tmp_path / "hospital_a.xlsx", [_fila(HOSP_A, "A1", SEXO="9")])
    b = _escribir_entrada(tmp_path / "hospital_b.xlsx",
                          [_fila(HOSP_B, "B1"), _fila(HOSP_B, "B2", SEXO="9")])
    trama, dicc, filas, resumen, _ = procesar(
        "emergencias", PERIODO, FECHA, [str(a), str(b)], 0.85, limpiar_horas_obs=True)
    ruta = tmp_path / "dev.zip"
    generar_devolucion("emergencias", PERIODO, trama, dicc, filas, resumen, ruta)
    zf = zipfile.ZipFile(ruta)
    _, fa = _hoja(zf, "202507_EMERGENCIAS_Hospital_A_observados.xlsx", "Observados")
    _, fb = _hoja(zf, "202507_EMERGENCIAS_Hospital_B_observados.xlsx", "Observados")
    assert [(f[0], f[1]) for f in fa] == [("hospital_a.xlsx", 2)]
    assert [(f[0], f[1]) for f in fb] == [("hospital_b.xlsx", 3)]


def test_nombre_de_archivo_segun_convencion():
    assert nombre_archivo("202607", "egresos", "0099000001") == \
        "202607_EGRESOS_CMI_1_observados.xlsx"
    assert nombre_archivo("202607", "emergencias", FORANEO) == \
        "202607_EMERGENCIAS_FORANEO_observados.xlsx"


# --------------------------------------------------------------------------- #
# Web y línea de comandos
# --------------------------------------------------------------------------- #
@pytest.fixture
def cliente(tmp_path, monkeypatch):
    for nombre in ("UPLOAD_DIR", "OUTPUT_DIR"):
        carpeta = tmp_path / nombre
        carpeta.mkdir()
        monkeypatch.setattr(webapp, nombre, carpeta)
    webapp.app.config["TESTING"] = True
    return webapp.app.test_client()


def _procesar_web(cliente, ruta):
    return cliente.post("/procesar", data={
        "tipo": "emergencias", "periodo": PERIODO,
        "base": (io.BytesIO(Path(ruta).read_bytes()), Path(ruta).name),
    }, content_type="multipart/form-data").get_data(as_text=True)


def test_web_ofrece_y_entrega_la_devolucion(cliente, tmp_path):
    html = _procesar_web(cliente, _escribir_entrada(tmp_path / "base.xlsx"))
    assert "Descargar devolución por establecimiento" in html
    zips = re.findall(r'/descargar/([^"]+\.zip)"', html)
    assert len(zips) == 1
    r = cliente.get(f"/descargar/{zips[0]}")
    assert r.status_code == 200
    assert "filename=202507_EMERGENCIAS_devolucion.zip" in r.headers["Content-Disposition"]
    zf = zipfile.ZipFile(io.BytesIO(r.data))
    _, filas = _hoja(zf, "202507_EMERGENCIAS_Hospital_A_observados.xlsx", "Observados")
    assert filas[0][0] == "base.xlsx"      # sin el prefijo interno de la subida


def test_web_sin_observaciones_no_muestra_el_boton(cliente, tmp_path):
    html = _procesar_web(cliente, _escribir_entrada(tmp_path / "limpio.xlsx",
                                                     [_fila(HOSP_A, "OK")]))
    assert "devolución por establecimiento" not in html


def test_cli_con_devolucion(tmp_path):
    entrada = _escribir_entrada(tmp_path / "base.xlsx")
    salida = tmp_path / "out.xlsx"
    r = subprocess.run(
        [sys.executable, str(RAIZ / "cli.py"), "--tipo", "emergencias",
         "--periodo", PERIODO, "--input", str(entrada), "--output", str(salida),
         "--devolucion"],
        capture_output=True, text=True, cwd=RAIZ)
    assert r.returncode == 0, r.stderr
    assert "Devolución: 3 establecimiento(s), 4 registro(s) observados" in r.stdout
    assert (tmp_path / "out_devolucion.zip").exists()
