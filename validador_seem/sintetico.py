# -*- coding: utf-8 -*-
"""
Generador de bases SINTÉTICAS con la estructura de las tramas SEEM.

Produce archivos .xlsx con la misma trama, tipos y encabezados que las bases
reales, pero con datos completamente ficticios: ningún paciente real, ningún
documento de identidad real, ningún diagnóstico atribuible a una persona.

Su propósito es permitir demostrar y probar el validador (portafolio, demos
públicos, tests automáticos) sin exponer datos personales de salud.

Siembra errores a propósito, con una proporción configurable, para que la
validación tenga hallazgos que mostrar.

Uso:
    python -m validador_seem.sintetico --tipo emergencias --periodo 202507 \
        --filas 500 --salida demo_emergencias.xlsx [--semilla 42]
"""

import argparse
import datetime as dt
import random
import re

from openpyxl import Workbook

from .core import CONFIG, tipo_trama, nombre_real

# --------------------------------------------------------------------------- #
# Vocabulario ficticio (ningún dato real)
# --------------------------------------------------------------------------- #
NOMBRES = ["ANA", "LUIS", "MARIA", "JOSE", "CARMEN", "JORGE", "ROSA", "MIGUEL",
           "ELENA", "PEDRO", "SOFIA", "RAUL", "LUCIA", "MARIO", "TERESA",
           "DIEGO", "PAOLA", "CESAR", "GLORIA", "IVAN"]
APELLIDOS = ["TORRES", "RAMIREZ", "FLORES", "CASTRO", "VARGAS", "MENDOZA",
             "ROJAS", "SALAZAR", "QUISPE", "HUAMAN", "PAREDES", "CHAVEZ",
             "AGUILAR", "SILVA", "MEZA", "PONCE", "ZEGARRA", "IBAÑEZ"]
CALLES = ["AV. LOS PINOS", "JR. LAS FLORES", "CALLE LOS OLIVOS", "AV. CENTRAL",
          "JR. SAN MARTIN", "PSJE. LOS CEDROS", "AV. LAS PALMERAS"]

# Diagnósticos CIE-10 plausibles (códigos genéricos, no ligados a persona real)
DIAG_GENERAL = ["J00X", "K297", "R509", "M545", "A09X", "J039", "N390",
                "R104", "I10X", "E119", "J189", "S0100"]
DIAG_OBSTET = ["O800", "O809", "O820", "O840"]      # parto: exige sexo 2, edad 10-50
DIAG_PERINAT = ["P073", "P599", "P219"]             # perinatal: exige tipoedad 2/3/4

UPS_EMERG = ["230101", "230102", "230201"]          # emergencia: empieza con 23
UPS_EGRESO = ["101010", "104020", "110301"]         # egresos: NO empieza con 23

UBIGEOS = ["150137", "150102", "150110", "150131"]

# Establecimientos FICTICIOS: Hospital A, B y C del registro de dbf.py. Los
# hospitales envían ambas tramas, así que sirven para egresos y emergencias.
RENIPRESS_DEMO = ["0099000011", "0099000012", "0099000013"]


def _fecha_en_periodo(periodo, rng):
    y, m = int(str(periodo)[:4]), int(str(periodo)[4:6])
    dia = rng.randint(1, 28)
    return dt.datetime(y, m, dia)


def _hora(rng):
    return f"{rng.randint(0, 23):02d}:{rng.randint(0, 59):02d}"


def _fila_emergencias(periodo, rng, errores):
    """Construye un dict campo -> valor para una fila de EMERGENCIAS."""
    fecate = _fecha_en_periodo(periodo, rng)
    fecegr = fecate
    sexo = rng.choice(["1", "2"])
    edad = rng.randint(1, 95)
    tipoedad = "1"

    # Elección de diagnóstico coherente con sexo/edad (salvo que sembremos error)
    if sexo == "2" and 15 <= edad <= 45 and rng.random() < 0.10:
        cod = rng.choice(DIAG_OBSTET)
    elif rng.random() < 0.05:
        cod = rng.choice(DIAG_PERINAT)
        tipoedad = rng.choice(["2", "3", "4"])   # coherente con RE019
        edad = rng.randint(1, 28)
    else:
        cod = rng.choice(DIAG_GENERAL)

    observ = rng.choice([0, 1])
    d = {
        "RENIPRESS": rng.choice(RENIPRESS_DEMO),
        "E_UBIG": rng.choice(UBIGEOS),
        "COD_DISA": "01", "COD_RED": "02", "COD_MRED": "03",
        "FECATE": fecate, "HORATE": _hora(rng),
        "NUMHC": f"{rng.randint(1, 999999):06d}",
        "DOC_IDEN": f"{rng.randint(10000000, 79999999)}",   # DNI ficticio
        "ETNIA": "07", "FINANCIA": rng.choice(["01", "02", "03"]),
        "SEXO": sexo, "EDAD": edad, "TIPOEDAD": tipoedad,
        "NOMB": rng.choice(NOMBRES),
        "APELL": f"{rng.choice(APELLIDOS)} {rng.choice(APELLIDOS)}",
        "DIRECC": f"{rng.choice(CALLES)} {rng.randint(100, 999)}",
        "UBIG_RESHA": rng.choice(UBIGEOS), "UBIG_PROCE": rng.choice(UBIGEOS),
        "ACOMPANA": "", "ADOC_IDEN": "", "MOTATEN": "01",
        "SITOCURREN": "150137", "UPS": rng.choice(UPS_EMERG),
        "CODDIAG1": cod, "TIPDIAG1": "D",
        "CODDIAG2": "", "TIPDIAG2": "", "CODDIAG3": "", "TIPDIAG3": "",
        "CODDIAG4": "", "TIPDIAG4": "",
        "CODCPT1": "", "CODCPT2": "", "CODCPT3": "", "CODCPT4": "",
        "CONDICION": "1", "FECEGR": fecegr, "HOREGR": _hora(rng),
        "DESTINO": "01", "DES_EESS": "", "DES_UPS": "",
        "CODPSAL": f"{rng.randint(10000000000, 99999999999)}",
        "OBSERV": observ,
        "OCAMA": "", "OCODPSAL": "", "OCODDIAG1": "", "OCODDIAG2": "",
        "FECHAREG": fecegr, "ESTADO": 1,
        "PRIORIDAD": rng.choice(["1", "2", "3", "4"]),
        "FORM_ING": "1",
    }

    # Campos de observación coherentes con OBSERV (RE022)
    if observ == 1:
        oi = fecate
        oe = oi + dt.timedelta(days=rng.randint(1, 3))
        d.update({"OFECING": oi, "OHORING": _hora(rng),
                  "OFECEGR": oe, "OHOREGR": _hora(rng),
                  "TOTALEST": max((oe - oi).days, 1)})
    else:
        d.update({"OFECING": None, "OHORING": "", "OFECEGR": None,
                  "OHOREGR": "", "TOTALEST": 0})

    _sembrar_errores_emergencias(d, rng, errores)
    return d


def _sembrar_errores_emergencias(d, rng, errores):
    """Introduce errores a propósito, según probabilidades en `errores`."""
    if rng.random() < errores.get("obligatorio_vacio", 0):
        d["CODPSAL"] = ""                                   # RE004
    if rng.random() < errores.get("sexo_invalido", 0):
        d["SEXO"] = "9"                                     # RE012
    if rng.random() < errores.get("edad_fuera", 0):
        d["EDAD"] = rng.choice([0, 200])                    # RE013
    if rng.random() < errores.get("ups_invalida", 0):
        d["UPS"] = "990101"                                 # RE015
    if rng.random() < errores.get("diag_sexo", 0):
        d["CODDIAG1"] = rng.choice(DIAG_OBSTET)
        d["SEXO"] = "1"                                     # RE017
    if rng.random() < errores.get("diag_tipoedad", 0):
        d["CODDIAG1"] = rng.choice(DIAG_PERINAT)
        d["TIPOEDAD"] = "1"                                 # RE019
    if rng.random() < errores.get("observ_incompleto", 0):
        d["OBSERV"] = 1                                     # RE022
        d["OFECING"] = None
        d["OHORING"] = ""
        d["TOTALEST"] = 0
    if rng.random() < errores.get("coddiag_con_punto", 0):
        d["CODDIAG1"] = d["CODDIAG1"][:3] + "." + d["CODDIAG1"][3:]   # RE016
    if rng.random() < errores.get("reniPress_corto", 0):
        d["RENIPRESS"] = str(int(d["RENIPRESS"]))           # RE023
    if rng.random() < errores.get("fecha_antigua", 0):
        d["OFECING"] = dt.datetime(1900, 1, 1)              # RE008
        d["OFECEGR"] = dt.datetime(1900, 1, 1)
    if rng.random() < errores.get("prioridad_cero", 0):
        d["PRIORIDAD"] = "0"                                # RE024
    if rng.random() < errores.get("prioridad_fuera", 0):
        d["PRIORIDAD"] = "7"                                # RE025


def _fila_egresos(periodo, rng, errores):
    # El alta (FECEGR) debe caer dentro del mes del periodo (RE011): se elige
    # primero el alta y luego el ingreso hacia atrás.
    fecegr = _fecha_en_periodo(periodo, rng)
    fecing = fecegr - dt.timedelta(days=rng.randint(1, 10))
    sexo = rng.choice(["1", "2"])
    edad = rng.randint(1, 95)
    tipoedad = "1"

    if sexo == "2" and 15 <= edad <= 45 and rng.random() < 0.12:
        cod = rng.choice(DIAG_OBSTET)
    elif rng.random() < 0.05:
        cod = rng.choice(DIAG_PERINAT)
        tipoedad = rng.choice(["2", "3", "4"])
        edad = rng.randint(1, 28)
    else:
        cod = rng.choice(DIAG_GENERAL)

    d = {
        "RENIPRESS": rng.choice(RENIPRESS_DEMO),
        "E_UBIG": rng.choice(UBIGEOS),
        "E_CDPTO": "15", "E_CPROV": "01", "E_CDIST": "37",
        "COD_DISA": "01", "COD_RED": "02", "COD_MRED": "03",
        "NUMHC": f"{rng.randint(1, 999999):06d}",
        "NOMB": rng.choice(NOMBRES),
        "APELL": f"{rng.choice(APELLIDOS)} {rng.choice(APELLIDOS)}",
        "DOC_IDEN": f"{rng.randint(10000000, 79999999)}",
        "ETNIA": "07", "SEXO": sexo, "EDAD": edad, "TIPOEDAD": tipoedad,
        "UBIGEO": rng.choice(UBIGEOS),
        "CDPTO": "15", "CPROV": "01", "CDIST": "37",
        "FECING": fecing, "FECEGR": fecegr,
        "TOTALEST": max((fecegr - fecing).days, 1),
        "UPS": rng.choice(UPS_EGRESO),
        "CONDICION": "1", "FINANCIA": rng.choice(["01", "02"]),
        "CODDIAG1": cod, "CODDIAG2": "", "CODDIAG3": "", "CODDIAG4": "",
        "CEMORB1": "", "CEMORB2": "",
        "CODCPT1": "", "CODCPT2": "", "CODCPT3": "", "CODCPT4": "",
        "ESTADIO": "", "VALOR_T": "", "VALOR_N": "", "VALOR_M": "",
        "TRATAMIEN": "", "PROF_PARTO": "", "FEC_PARTO": None,
        "RNVIVO": 0, "RNMUERTO": 0,
        "CODPSAL": f"{rng.randint(10000000000, 99999999999)}",
        "FECHAREG": fecegr, "ESTADO": 1,
    }

    # errores sembrados
    if rng.random() < errores.get("obligatorio_vacio", 0):
        d["UBIGEO"] = ""                                    # RE004
    if rng.random() < errores.get("fecha_invertida", 0):
        d["FECING"], d["FECEGR"] = d["FECEGR"], d["FECING"]  # RE010
    if rng.random() < errores.get("totalest_cero", 0):
        d["TOTALEST"] = 0                                   # RE015
    if rng.random() < errores.get("ups_invalida", 0):
        d["UPS"] = "230101"                                 # RE016 (no debe ser 23)
    if rng.random() < errores.get("diag_sexo", 0):
        d["CODDIAG1"] = rng.choice(DIAG_OBSTET)
        d["SEXO"] = "1"                                     # RE018
    if rng.random() < errores.get("diag_edad", 0):
        d["CODDIAG1"] = rng.choice(DIAG_OBSTET)
        d["SEXO"] = "2"
        d["EDAD"] = 70                                      # RE019
    if rng.random() < errores.get("diag_tipoedad", 0):
        d["CODDIAG1"] = rng.choice(DIAG_PERINAT)
        d["TIPOEDAD"] = "1"                                 # RE020
    if rng.random() < errores.get("fecha_antigua", 0):
        d["FEC_PARTO"] = dt.datetime(1900, 1, 1)            # RE008
    return d


# Proporción de errores por defecto (bases "realistas": mayoría correctas)
ERRORES_DEFAULT = {
    "obligatorio_vacio": 0.02,
    "sexo_invalido": 0.01,
    "edad_fuera": 0.01,
    "ups_invalida": 0.02,
    "diag_sexo": 0.02,
    "diag_edad": 0.02,
    "diag_tipoedad": 0.02,
    "observ_incompleto": 0.03,
    "coddiag_con_punto": 0.03,
    "reniPress_corto": 0.05,
    "fecha_antigua": 0.03,
    "fecha_invertida": 0.01,
    "totalest_cero": 0.02,
    "prioridad_cero": 0.02,
    "prioridad_fuera": 0.01,
}


def generar(tipo, periodo, filas, salida, semilla=None, errores=None):
    """Genera una base sintética .xlsx y devuelve la ruta."""
    if tipo not in CONFIG:
        raise ValueError(f"tipo debe ser uno de {list(CONFIG)}")
    rng = random.Random(semilla)
    errores = errores or ERRORES_DEFAULT
    trama = CONFIG[tipo]["trama"]
    campos = [nombre_real(t) for t in trama]

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(trama))

    hacer_fila = _fila_emergencias if tipo == "emergencias" else _fila_egresos
    for _ in range(filas):
        d = hacer_fila(periodo, rng, errores)
        ws.append([d.get(c) for c in campos])

    # Formatos: fechas y numéricos según la trama
    tipos = {i: tipo_trama(t) for i, t in enumerate(trama)}
    for r in range(2, ws.max_row + 1):
        for i in range(len(trama)):
            c = ws.cell(r, i + 1)
            if tipos[i] == "D":
                c.number_format = "mm/dd/yy"
            elif tipos[i] == "N":
                c.number_format = "0"
            else:
                c.number_format = "@"
    wb.save(salida)
    return salida


def main():
    ap = argparse.ArgumentParser(
        description="Genera bases SINTÉTICAS (datos ficticios) con la trama SEEM.")
    ap.add_argument("--tipo", required=True, choices=list(CONFIG.keys()))
    ap.add_argument("--periodo", required=True, help="AAAAMM (ej. 202507)")
    ap.add_argument("--filas", type=int, default=500)
    ap.add_argument("--salida", default=None)
    ap.add_argument("--semilla", type=int, default=42,
                    help="Semilla para reproducibilidad (por defecto 42).")
    a = ap.parse_args()

    if not re.fullmatch(r"\d{6}", str(a.periodo)):
        ap.error("--periodo debe tener formato AAAAMM")
    salida = a.salida or f"DEMO_{a.periodo}_{a.tipo.upper()}_sintetico.xlsx"
    ruta = generar(a.tipo, a.periodo, a.filas, salida, a.semilla)
    print(f"Base sintética generada: {ruta}  ({a.filas} filas, datos ficticios)")


if __name__ == "__main__":
    main()
