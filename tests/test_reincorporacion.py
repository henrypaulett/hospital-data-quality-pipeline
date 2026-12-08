# -*- coding: utf-8 -*-
"""
Reincorporación: el ciclo validar -> devolver -> corregir -> reincorporar.

La base es la misma de test_devolucion.py, con una fila más para comprobar que
los ajustes automáticos del validador no se registran como correcciones.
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
from dbf_fabrica import campos_de, construir
from validador_seem import dbf
from validador_seem.core import CONFIG, nombre_real, procesar
from validador_seem.devolucion import generar_devolucion
from validador_seem.reincorporacion import (ErrorReincorporacion, HOJA_BITACORA,
                                            reincorporar, texto_resumen)

PERIODO = "202507"
HOSP_A, HOSP_B, CMI_2 = "0099000011", "0099000012", "0099000002"
RAIZ = Path(__file__).resolve().parent.parent
TESTIGO = "ZZVALORTESTIGOZZ"


def _fila(renipress, numhc, **cambios):
    f = dt.datetime(2025, 7, 10)
    d = {"RENIPRESS": renipress, "E_UBIG": "150137", "FECATE": f, "NUMHC": numhc,
         "SEXO": "2", "EDAD": 30, "TIPOEDAD": "1", "UPS": "230101",
         "CODDIAG1": "J00X", "FECEGR": f, "CODPSAL": "20000025601",
         "OBSERV": 0, "TOTALEST": 0, "FECHAREG": f, "PRIORIDAD": "2"}
    d.update(cambios)
    return d


# Filas de Excel del consolidado:
#   2 A-OK  3 A-CERO (RE024 la elimina)  4 A-SEXO  5 B-DOBLE  6 B-OBST
#   7 C-OK  8 B-PUNTO: CODDIAG1 con punto (ajuste) + SEXO=9, RENIPRESS corto
FILAS = [
    _fila(HOSP_A, "A-OK"),
    _fila(HOSP_A, "A-CERO", PRIORIDAD="0"),
    _fila(HOSP_A, "A-SEXO", SEXO="9"),
    _fila(HOSP_B, "B-DOBLE", CODPSAL="", SEXO="9"),
    _fila(HOSP_B, "B-OBST", CODDIAG1="O800", SEXO="1"),
    _fila(CMI_2, "C-OK"),
    _fila(HOSP_B.lstrip("0"), "B-PUNTO", CODDIAG1="J0.0X", SEXO="9"),
]


def _escribir(ruta, filas):
    trama = CONFIG["emergencias"]["trama"]
    campos = [nombre_real(t) for t in trama]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(trama))
    for d in filas:
        ws.append([d.get(c) for c in campos])
    wb.save(ruta)
    return Path(ruta)


def _devolucion(consolidado, tmp_path):
    trama, dicc, filas, resumen, _ = procesar(
        "emergencias", PERIODO, dt.datetime(2025, 8, 1), str(consolidado), 0.85, True)
    generar_devolucion("emergencias", PERIODO, trama, dicc, filas, resumen,
                       tmp_path / "dev.zip")
    return zipfile.ZipFile(tmp_path / "dev.zip")


def _extraer(zf, nombre, destino):
    destino.write_bytes(zf.read(nombre))
    return destino


def _corregir(ruta, cambios):
    """Edita la hoja Observados como lo haría el establecimiento.
    cambios: {NUMHC: {campo: valor}}"""
    wb = openpyxl.load_workbook(ruta)
    ws = wb["Observados"]
    cab = [dbf.nombre_campo(c.value) for c in ws[1]]
    for r in range(2, ws.max_row + 1):
        numhc = ws.cell(r, cab.index("NUMHC") + 1).value
        for campo, valor in cambios.get(numhc, {}).items():
            ws.cell(r, cab.index(dbf.nombre_campo(campo)) + 1).value = valor
    wb.save(ruta)
    return ruta


def _hoja(ruta, titulo=None):
    wb = openpyxl.load_workbook(ruta)
    ws = wb[titulo] if titulo else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)], wb.sheetnames


@pytest.fixture
def ciclo(tmp_path):
    consolidado = _escribir(tmp_path / "consolidado.xlsx", FILAS)
    zf = _devolucion(consolidado, tmp_path)
    corr_b = _extraer(zf, "202507_EMERGENCIAS_Hospital_B_observados.xlsx",
                      tmp_path / "hospital_b_corregido.xlsx")
    return consolidado, zf, corr_b, tmp_path


# --------------------------------------------------------------------------- #
# Devolución corregida
# --------------------------------------------------------------------------- #
def test_aplica_solo_las_celdas_corregidas_en_su_fila(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": "20000099999", "SEXO,C,1": "1"},
                       "B-OBST": {"SEXO,C,1": "2"},
                       "B-PUNTO": {"SEXO,C,1": "2"}})
    salida = tmp / "nuevo.xlsx"
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b], salida,
                       origen="correo del EESS")
    filas, hojas = _hoja(salida)
    assert hojas == ["Sheet1", HOJA_BITACORA]            # datos primero
    cab = [nombre_real(h) for h in filas[0]]
    por_hc = {f[cab.index("NUMHC")]: f for f in filas[1:]}
    assert por_hc["B-DOBLE"][cab.index("CODPSAL")] == "20000099999"
    assert por_hc["B-DOBLE"][cab.index("SEXO")] == "1"
    assert por_hc["B-OBST"][cab.index("SEXO")] == "2"
    assert por_hc["A-SEXO"][cab.index("SEXO")] == "9"     # otro establecimiento: intacto
    assert len(filas) - 1 == len(FILAS)                    # la fila RE024 sigue ahí
    a = res["archivos"][0]
    assert (a["modo"], a["estado"], a["celdas"], a["filas_corregidas"]) == \
        ("devolución corregida", "aplicado", 4, 3)


def test_los_ajustes_del_validador_no_se_registran_como_correcciones(ciclo):
    """B-PUNTO llegó con CODDIAG1 'J0.0X' y RENIPRESS sin ceros. La devolución
    los trae ajustados; si el establecimiento no los toca, no son correcciones."""
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-PUNTO": {"SEXO,C,1": "2"}})
    salida = tmp / "nuevo.xlsx"
    reincorporar("emergencias", PERIODO, consolidado, [corr_b], salida)
    bitacora, _ = _hoja(salida, HOJA_BITACORA)
    assert [(r[4], r[6]) for r in bitacora[1:]] == [(8, "SEXO")]
    filas, _ = _hoja(salida)
    cab = [nombre_real(h) for h in filas[0]]
    assert filas[7][cab.index("CODDIAG1")] == "J0.0X"     # el valor crudo no se toca


def test_bitacora_registra_valor_anterior_nuevo_y_origen(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": "20000099999"}})
    salida = tmp / "nuevo.xlsx"
    reincorporar("emergencias", PERIODO, consolidado, [corr_b], salida,
                 origen="WhatsApp, estadística")
    bitacora, _ = _hoja(salida, HOJA_BITACORA)
    assert bitacora[0][:4] == ["FECHA", "ORIGEN", "ARCHIVO_CORRECCION", "TIPO"]
    r = bitacora[1]
    assert r[1:] == ["WhatsApp, estadística", "hospital_b_corregido.xlsx", "celda", 5,
                     f"{HOSP_B} Hospital B", "CODPSAL", None, "20000099999"]   # vacío antes


def test_revalida_y_compara_antes_y_despues_por_establecimiento(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": "20000099999", "SEXO,C,1": "1"},
                       "B-OBST": {"SEXO,C,1": "2"},
                       "B-PUNTO": {"SEXO,C,1": "2"}})
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b], tmp / "n.xlsx")
    por = {e["establecimiento"]: (e["antes"], e["despues"])
           for e in res["por_establecimiento"]}
    assert por[f"{HOSP_B} Hospital B"] == (4, 0)
    assert por[f"{HOSP_A} Hospital A"] == (1, 1)
    assert (res["observaciones_antes"], res["observaciones_despues"]) == (5, 1)


def test_fila_de_otro_establecimiento_se_rechaza(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    wb = openpyxl.load_workbook(corr_b)
    ws = wb["Observados"]
    cab = [c.value for c in ws[1]]
    ws.cell(2, cab.index("FILA_ORIGEN") + 1).value = 4     # fila de Hospital A
    ws.cell(2, cab.index("SEXO,C,1") + 1).value = "1"
    wb.save(corr_b)
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b], tmp / "n.xlsx")
    a = res["archivos"][0]
    assert a["estado"] == "aplicado con rechazos"
    assert a["rechazadas"] == [(4, "el establecimiento no coincide con el de esa fila")]
    filas, _ = _hoja(tmp / "n.xlsx")
    cab = [nombre_real(h) for h in filas[0]]
    assert filas[3][cab.index("SEXO")] == "9"               # Hospital A intacto


def test_cambio_de_identidad_se_aplica_y_queda_marcado(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-OBST": {"NUMHC,C,15": "B-OBST-CORR"}})
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b], tmp / "n.xlsx")
    assert res["archivos"][0]["identidad"] == [(6, "NUMHC")]


def test_archivo_de_otro_consolidado_no_se_aplica_sin_confirmar(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-OBST": {"SEXO,C,1": "2"}})
    renombrado = tmp / "consolidado_v2.xlsx"
    renombrado.write_bytes(consolidado.read_bytes())
    res = reincorporar("emergencias", PERIODO, renombrado, [corr_b], tmp / "n.xlsx")
    assert res["archivos"][0]["estado"] == "rechazado"
    assert "renombrada" in res["archivos"][0]["motivo"]
    assert res["cambios"] == 0
    res = reincorporar("emergencias", PERIODO, renombrado, [corr_b], tmp / "n.xlsx",
                       aceptar_renombrado=True)
    assert res["cambios"] == 1


def test_el_nombre_normalizado_por_la_web_cuenta_como_el_mismo_archivo(tmp_path):
    """La web guarda 'Consolidado Nov.xlsx' como 'Consolidado_Nov.xlsx' y la
    devolución hereda ese nombre; al reincorporar llega el nombre original."""
    consolidado = _escribir(tmp_path / "Consolidado Nov.xlsx", FILAS)
    zf = _devolucion(consolidado, tmp_path)
    corr = _extraer(zf, "202507_EMERGENCIAS_Hospital_B_observados.xlsx", tmp_path / "b.xlsx")
    wb = openpyxl.load_workbook(corr)
    ws = wb["Observados"]
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).value = "Consolidado_Nov.xlsx"
    ws.cell(2, [c.value for c in ws[1]].index("SEXO,C,1") + 1).value = "1"
    wb.save(corr)
    res = reincorporar("emergencias", PERIODO, consolidado, [corr], tmp_path / "n.xlsx")
    assert res["archivos"][0]["estado"] == "aplicado" and res["cambios"] == 1


# --------------------------------------------------------------------------- #
# Base completa
# --------------------------------------------------------------------------- #
def test_base_completa_reemplaza_las_filas_del_establecimiento(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    nueva_b = _escribir(tmp / "hospital_b_completa.xlsx",
                        [_fila(HOSP_B, f"B-NUEVA-{i}") for i in range(4)])
    _corregir(corr_b, {"B-OBST": {"SEXO,C,1": "2"}})   # misma pasada: se descarta
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b, nueva_b],
                       tmp / "n.xlsx")
    filas, _ = _hoja(tmp / "n.xlsx")
    cab = [nombre_real(h) for h in filas[0]]
    hcs = [f[cab.index("NUMHC")] for f in filas[1:]]
    assert not any(h.startswith("B-") and "NUEVA" not in h for h in hcs)
    assert sum(1 for h in hcs if "NUEVA" in h) == 4
    assert {"A-OK", "A-CERO", "A-SEXO", "C-OK"} <= set(hcs)
    base = next(a for a in res["archivos"] if a["modo"] == "base completa")
    assert (base["eliminadas"], base["agregadas"]) == (3, 4)
    dev = next(a for a in res["archivos"] if a["modo"] == "devolución corregida")
    assert dev["descartadas_por_base"] == 3 and dev["celdas"] == 0


def test_base_completa_en_dbf(ciclo):
    consolidado, _, _, tmp = ciclo
    campos = campos_de("emergencias")
    nombres = [c[0] for c in campos]
    valores = [_fila(HOSP_B, f"B-DBF-{i}") for i in range(2)]
    nueva = construir(tmp / "hospital_b.dbf", campos,
                      [[v.get(n) for n in nombres] for v in valores], codepage=0x02)
    res = reincorporar("emergencias", PERIODO, consolidado, [nueva], tmp / "n.xlsx")
    assert res["archivos"][0]["estado"] == "aplicado"
    assert res["archivos"][0]["agregadas"] == 2


def test_base_completa_con_dos_establecimientos_se_rechaza(ciclo):
    consolidado, _, _, tmp = ciclo
    mezcla = _escribir(tmp / "mezcla.xlsx", [_fila(HOSP_B, "X1"), _fila(HOSP_A, "X2")])
    res = reincorporar("emergencias", PERIODO, consolidado, [mezcla], tmp / "n.xlsx")
    assert res["archivos"][0]["estado"] == "rechazado"
    assert "2 establecimientos" in res["archivos"][0]["motivo"]


# --------------------------------------------------------------------------- #
# Pasadas sucesivas, formato de entrega y consolidado inválido
# --------------------------------------------------------------------------- #
def test_la_bitacora_se_acumula_entre_pasadas(ciclo):
    consolidado, zf, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-OBST": {"SEXO,C,1": "2"}})
    paso1 = tmp / "paso1.xlsx"
    reincorporar("emergencias", PERIODO, consolidado, [corr_b], paso1, origen="primera")
    corr_a = _extraer(zf, "202507_EMERGENCIAS_Hospital_A_observados.xlsx", tmp / "a.xlsx")
    _corregir(corr_a, {"A-SEXO": {"SEXO,C,1": "1"}})
    paso2 = tmp / "paso2.xlsx"
    reincorporar("emergencias", PERIODO, paso1, [corr_a], paso2, origen="segunda",
                 aceptar_renombrado=True)
    bitacora, _ = _hoja(paso2, HOJA_BITACORA)
    assert [r[1] for r in bitacora[1:]] == ["primera", "segunda"]


def test_el_dbf_de_entrega_no_lleva_la_bitacora(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": TESTIGO[:11]}})
    salida = tmp / "nuevo.xlsx"
    reincorporar("emergencias", PERIODO, consolidado, [corr_b], salida,
                 origen="ORIGENTESTIGO")
    rep = dbf.escribir_dbf(salida, tmp / "entrega.dbf")
    assert rep.round_trip_ok
    assert rep.n_registros == len(FILAS)                  # solo la hoja de datos
    bruto = (tmp / "entrega.dbf").read_bytes()
    assert TESTIGO[:11].encode() in bruto                 # la corrección: sí
    assert b"ORIGENTESTIGO" not in bruto                  # la bitácora: no
    assert b"hospital_b_corregido" not in bruto


def test_el_consolidado_tiene_que_ser_xlsx(tmp_path):
    with pytest.raises(ErrorReincorporacion, match="tiene que ser .xlsx"):
        reincorporar("emergencias", PERIODO, tmp_path / "base.dbf", [], tmp_path / "n.xlsx")


def test_el_resumen_no_contiene_valores(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": TESTIGO[:11], "NUMHC,C,15": TESTIGO}})
    res = reincorporar("emergencias", PERIODO, consolidado, [corr_b], tmp / "n.xlsx")
    texto = texto_resumen(res)
    assert TESTIGO[:11] not in texto and "20000025601" not in texto
    assert "cambió NUMHC (revisar)" in texto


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


def test_web_reincorpora_y_entrega_el_consolidado(cliente, ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-DOBLE": {"CODPSAL,C,11": TESTIGO[:11]}})
    r = cliente.post("/reincorporar", data={
        "tipo": "emergencias", "periodo": PERIODO, "origen": "correo",
        "consolidado": (io.BytesIO(consolidado.read_bytes()), "consolidado.xlsx"),
        "correcciones": [(io.BytesIO(corr_b.read_bytes()), "hospital_b_corregido.xlsx")],
    }, content_type="multipart/form-data")
    html = r.get_data(as_text=True)
    assert r.status_code == 200
    assert "Hospital B" in html and TESTIGO[:11] not in html
    enlaces = re.findall(r'/descargar/([^"]+\.xlsx)"', html)
    assert len(enlaces) == 1
    d = cliente.get(f"/descargar/{enlaces[0]}")
    assert "filename=consolidado_reincorporado.xlsx" in d.headers["Content-Disposition"]
    wb = openpyxl.load_workbook(io.BytesIO(d.data))
    assert wb.sheetnames == ["Sheet1", HOJA_BITACORA]


def test_web_formulario(cliente):
    html = cliente.get("/reincorporar").get_data(as_text=True)
    assert 'name="consolidado"' in html and 'name="correcciones"' in html
    assert re.search(r'<input type="checkbox" name="aceptar_renombrado">', html)


def test_cli(ciclo):
    consolidado, _, corr_b, tmp = ciclo
    _corregir(corr_b, {"B-OBST": {"SEXO,C,1": "2"}})
    r = subprocess.run(
        [sys.executable, "-m", "validador_seem.reincorporacion", "--tipo", "emergencias",
         "--periodo", PERIODO, "--consolidado", str(consolidado),
         "--correccion", str(corr_b), "--origen", "correo"],
        capture_output=True, text=True, cwd=RAIZ)
    assert r.returncode == 0, r.stderr
    assert "Cambios registrados en la bitácora: 1" in r.stdout
    assert (tmp / "consolidado_reincorporado.xlsx").exists()
