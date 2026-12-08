# -*- coding: utf-8 -*-
"""
Tests de las reglas de validación.

Se ejecutan íntegramente sobre datos SINTÉTICOS generados al vuelo: los tests
no dependen de ninguna base real ni de datos de pacientes. Los códigos de
establecimiento son los del registro ficticio de `validador_seem/dbf.py`.

    pytest -v
"""
import datetime as dt

import pytest
from openpyxl import Workbook, load_workbook

from validador_seem.core import CONFIG, escribir_salida, procesar, nombre_real
from validador_seem.sintetico import generar

PERIODO = "202507"
FECHA = dt.datetime(2025, 8, 12)
HOSPITAL_A = "0099000011"


# --------------------------------------------------------------------------- #
# Utilidades
# --------------------------------------------------------------------------- #
def _base_con(tipo, filas, tmp_path):
    """Escribe un .xlsx con la trama de `tipo` y las filas dadas (dicts)."""
    trama = CONFIG[tipo]["trama"]
    campos = [nombre_real(t) for t in trama]
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(trama))
    for d in filas:
        ws.append([d.get(c) for c in campos])
    ruta = tmp_path / f"in_{tipo}.xlsx"
    wb.save(ruta)
    return str(ruta)


def _fila_emergencias_ok():
    """Fila de emergencias sin ningún error."""
    f = dt.datetime(2025, 7, 10)
    return {
        "RENIPRESS": HOSPITAL_A, "E_UBIG": "150137", "FECATE": f,
        "SEXO": "2", "EDAD": 30, "TIPOEDAD": "1", "UPS": "230101",
        "CODDIAG1": "J00X", "FECEGR": f, "CODPSAL": "20000025601",
        "OBSERV": 0, "TOTALEST": 0, "FECHAREG": f, "PRIORIDAD": "2",
    }


def _validar(tipo, ruta):
    trama, dicc, filas, resumen, campos_fecha = procesar(
        tipo, PERIODO, FECHA, ruta, 0.85, limpiar_horas_obs=True)
    return filas, resumen


def _mensajes(resumen):
    return {nombre for nombre, _cant in resumen["conteo_registro"]}


# --------------------------------------------------------------------------- #
# Fila limpia: no debe producir hallazgos
# --------------------------------------------------------------------------- #
def test_fila_correcta_no_genera_errores(tmp_path):
    ruta = _base_con("emergencias", [_fila_emergencias_ok()], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert resumen["total_registro"] == 0
    assert filas[0]["OBSERVACIONES"] == ""


# --------------------------------------------------------------------------- #
# Correcciones de registro
# --------------------------------------------------------------------------- #
def test_re004_campo_obligatorio_vacio(tmp_path):
    f = _fila_emergencias_ok()
    f["CODPSAL"] = ""
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert any("no deben estar vacios" in m for m in _mensajes(resumen))


def test_re012_sexo_fuera_de_rango(tmp_path):
    f = _fila_emergencias_ok()
    f["SEXO"] = "9"
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "SEXO fuera de rango (1 o 2)" in _mensajes(resumen)


@pytest.mark.parametrize("edad", [0, 200])
def test_re013_edad_fuera_de_rango(tmp_path, edad):
    f = _fila_emergencias_ok()
    f["EDAD"] = edad
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "EDAD fuera de rango (1 a 150)" in _mensajes(resumen)


def test_re015_ups_debe_empezar_con_23(tmp_path):
    f = _fila_emergencias_ok()
    f["UPS"] = "990101"
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "UPS incorrecta (debe empezar con 23)" in _mensajes(resumen)


def test_re017_diagnostico_obstetrico_exige_sexo_femenino(tmp_path):
    f = _fila_emergencias_ok()
    f["CODDIAG1"] = "O800"
    f["SEXO"] = "1"                      # masculino con diagnóstico de parto
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "CODDIAG1 incorrecto segun sexo de PX" in _mensajes(resumen)


def test_re018_parto_exige_edad_10_50_y_tipoedad_1(tmp_path):
    f = _fila_emergencias_ok()
    f["CODDIAG1"] = "O800"
    f["SEXO"] = "2"
    f["EDAD"] = 70                       # fuera del rango fértil
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "CODDIAG1 incorrecto para EDAD de PX" in _mensajes(resumen)


def test_re019_diagnostico_perinatal_exige_tipoedad_2_3_4(tmp_path):
    f = _fila_emergencias_ok()
    f["CODDIAG1"] = "P073"
    f["TIPOEDAD"] = "1"                  # años, no corresponde a perinatal
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert "CODDIAG1 incorrecto para TIPOEDAD de PX" in _mensajes(resumen)


def test_re022_observ_1_exige_campos_completos(tmp_path):
    f = _fila_emergencias_ok()
    f["OBSERV"] = 1                      # en observación pero sin fechas
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert any("SI OBSERV es 1" in m for m in _mensajes(resumen))


def test_re025_prioridad_fuera_de_rango(tmp_path):
    f = _fila_emergencias_ok()
    f["PRIORIDAD"] = "7"
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert any("prioridad fuera de rango" in m for m in _mensajes(resumen))


def test_varios_errores_se_concatenan_en_orden_de_regla(tmp_path):
    f = _fila_emergencias_ok()
    f["CODPSAL"] = ""                    # RE004
    f["SEXO"] = "9"                      # RE012
    ruta = _base_con("emergencias", [f], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    obs = filas[0]["OBSERVACIONES"]
    assert ", " in obs
    assert obs.index("no deben estar vacios") < obs.index("SEXO fuera de rango")
    assert resumen["total_registro"] == 2     # cuenta INSTANCIAS, no filas


# --------------------------------------------------------------------------- #
# Ajustes
# --------------------------------------------------------------------------- #
def test_re023_reniPress_se_rellena_a_10_caracteres(tmp_path):
    f = _fila_emergencias_ok()
    f["RENIPRESS"] = HOSPITAL_A.lstrip("0")           # llega sin ceros a la izquierda
    ruta = _base_con("emergencias", [f], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert filas[0]["RENIPRESS"] == HOSPITAL_A
    assert any("RENIPRESS" in a for a in resumen["detalle_ajustes"])


def test_re016_se_eliminan_puntos_de_coddiag1(tmp_path):
    f = _fila_emergencias_ok()
    f["CODDIAG1"] = "J0.0X"
    ruta = _base_con("emergencias", [f], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert filas[0]["CODDIAG1"] == "J00X"


def test_re008_fechas_anteriores_a_2015_se_anulan(tmp_path):
    f = _fila_emergencias_ok()
    f["OFECING"] = dt.datetime(1900, 1, 1)
    f["OFECEGR"] = dt.datetime(1900, 1, 1)
    ruta = _base_con("emergencias", [f], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert filas[0]["OFECING"] is None
    assert any("Se limpiaron las fechas" in a for a in resumen["detalle_ajustes"])


def test_re024_prioridad_cero_elimina_la_fila(tmp_path):
    ok = _fila_emergencias_ok()
    fallecido = _fila_emergencias_ok()
    fallecido["PRIORIDAD"] = "0"
    ruta = _base_con("emergencias", [ok, fallecido], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert len(filas) == 1                       # la fila con PRIORIDAD=0 se elimina
    assert any("prioridad 0" in a for a in resumen["detalle_ajustes"])


def test_re024_prioridad_vacia_no_elimina_sino_que_reporta(tmp_path):
    f = _fila_emergencias_ok()
    f["PRIORIDAD"] = ""                          # vacío: NO se elimina
    ruta = _base_con("emergencias", [f], tmp_path)
    filas, resumen = _validar("emergencias", ruta)
    assert len(filas) == 1
    assert any("no deben estar vacios" in m for m in _mensajes(resumen))


# --------------------------------------------------------------------------- #
# Egresos
# --------------------------------------------------------------------------- #
def test_egresos_re010_fecha_ingreso_posterior_a_egreso(tmp_path):
    f = {
        "RENIPRESS": HOSPITAL_A, "UBIGEO": "150137",
        "FECING": dt.datetime(2025, 7, 20), "FECEGR": dt.datetime(2025, 7, 10),
        "TOTALEST": 3, "SEXO": "1", "EDAD": 40, "TIPOEDAD": "1",
        "UPS": "101010", "CODDIAG1": "J00X", "FECHAREG": dt.datetime(2025, 7, 10),
    }
    ruta = _base_con("egresos", [f], tmp_path)
    _filas, resumen = _validar("egresos", ruta)
    assert "FECING posterior a FECEGR" in _mensajes(resumen)


def test_egresos_ups_no_debe_empezar_con_23(tmp_path):
    f = {
        "RENIPRESS": HOSPITAL_A, "UBIGEO": "150137",
        "FECING": dt.datetime(2025, 7, 8), "FECEGR": dt.datetime(2025, 7, 10),
        "TOTALEST": 2, "SEXO": "1", "EDAD": 40, "TIPOEDAD": "1",
        "UPS": "230101",                          # inválida en egresos
        "CODDIAG1": "J00X", "FECHAREG": dt.datetime(2025, 7, 10),
    }
    ruta = _base_con("egresos", [f], tmp_path)
    _filas, resumen = _validar("egresos", ruta)
    assert "UPS incorrecta (no empieza con 23)" in _mensajes(resumen)


# --------------------------------------------------------------------------- #
# Extremo a extremo, sobre datos sintéticos
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("tipo", ["emergencias", "egresos"])
def test_pipeline_completo_sobre_base_sintetica(tmp_path, tipo):
    entrada = tmp_path / f"demo_{tipo}.xlsx"
    generar(tipo, PERIODO, 200, str(entrada), semilla=7)

    trama, dicc, filas, resumen, campos_fecha = procesar(
        tipo, PERIODO, FECHA, str(entrada), 0.85, limpiar_horas_obs=True)
    salida = tmp_path / f"out_{tipo}.xlsx"
    escribir_salida(str(salida), trama, dicc, filas, resumen, campos_fecha)

    wb = load_workbook(salida)
    assert wb.sheetnames == ["Sheet1", "Validacion"]
    # la hoja de datos tiene la trama + OBSERVACIONES
    assert wb["Sheet1"].max_column == len(trama) + 1
    # el resumen se llenó
    assert wb["Validacion"]["A1"].value == "RESUMEN DE CORRECCIONES"
    assert wb["Validacion"]["B5"].value == resumen["total_registro"]
    # la base sintética siembra errores: debe haber hallazgos que mostrar
    assert resumen["total_registro"] > 0


def test_generador_es_reproducible_con_semilla(tmp_path):
    a = tmp_path / "a.xlsx"
    b = tmp_path / "b.xlsx"
    generar("emergencias", PERIODO, 50, str(a), semilla=123)
    generar("emergencias", PERIODO, 50, str(b), semilla=123)
    fa = [r for r in load_workbook(a, read_only=True)["Sheet1"].values]
    fb = [r for r in load_workbook(b, read_only=True)["Sheet1"].values]
    assert fa == fb


def test_generador_solo_usa_establecimientos_del_registro_ficticio(tmp_path):
    from validador_seem.dbf import EESS_POR_CODIGO, normalizar_renipress
    for tipo in ("emergencias", "egresos"):
        ruta = tmp_path / f"g_{tipo}.xlsx"
        generar(tipo, PERIODO, 300, str(ruta), semilla=1)
        filas = list(load_workbook(ruta, read_only=True)["Sheet1"].values)[1:]
        codigos = {normalizar_renipress(f[0]) for f in filas if f[0]}
        assert codigos and codigos <= set(EESS_POR_CODIGO)


def test_varios_archivos_se_combinan_en_una_sola_base(tmp_path):
    # Dos archivos con una fila correcta cada uno -> deben validarse juntos.
    f1 = _base_con("emergencias", [_fila_emergencias_ok()], tmp_path)
    # segundo archivo con nombre distinto
    trama = CONFIG["emergencias"]["trama"]
    campos = [nombre_real(t) for t in trama]
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(trama))
    fila = _fila_emergencias_ok()
    fila["SEXO"] = "9"                                    # esta sí tiene un error
    ws.append([fila.get(c) for c in campos])
    f2 = str(tmp_path / "segundo.xlsx")
    wb.save(f2)

    trama_, dicc, filas, resumen, _cf = procesar(
        "emergencias", PERIODO, FECHA, [f1, f2], 0.85, limpiar_horas_obs=True)
    assert len(filas) == 2                                # se combinaron ambas
    assert resumen["total_registro"] == 1                # solo la 2.ª tiene error


def test_observ_vacio_dispara_re004(tmp_path):
    f = _fila_emergencias_ok()
    f["OBSERV"] = ""                                      # ahora es obligatorio
    ruta = _base_con("emergencias", [f], tmp_path)
    _filas, resumen = _validar("emergencias", ruta)
    assert any("no deben estar vacios" in m and "OBSERV" in m
               for m in _mensajes(resumen))
