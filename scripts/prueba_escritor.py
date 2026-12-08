"""Banco de pruebas del escritor. Datos inventados, ningun dato real.

    python scripts/prueba_escritor.py

Construye sus propios .xlsx sinteticos en una carpeta temporal, los convierte
a .dbf con `validador_seem.dbf` e imprime los reportes para revision a ojo.
"""
import datetime as dt
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import openpyxl  # noqa: E402

from validador_seem import dbf as M  # noqa: E402


def hacer_xlsx(ruta, trama, filas_dict, tramados=True, extra=()):
    """Construye un .xlsx con la trama pedida y las filas dadas (dicts)."""
    campos = M.DICCIONARIOS[trama]
    nombres = [c.nombre for c in campos]
    cab = M.encabezados_tramados(nombres, trama) if tramados else list(nombres)
    cab += list(extra)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(cab)
    for d in filas_dict:
        ws.append([d.get(n, "") for n in nombres] + [d.get(e, "") for e in extra])
    wb.create_sheet("Validacion").append(["Regla", "Conteo"])
    wb.save(ruta)


def fila_base(trama, **kw):
    d = {}
    for c in M.DICCIONARIOS[trama]:
        if c.nombre == "RENIPRESS":
            d[c.nombre] = "0099000011"  # Hospital A
        elif c.tipo == "D":
            d[c.nombre] = dt.date(2026, 8, 12)
        elif c.tipo == "N":
            d[c.nombre] = 1
        else:
            d[c.nombre] = "1"
    d.update(kw)
    return d


def caso(t, fn):
    print("\n" + "#" * 78)
    print("# " + t)
    print("#" * 78)
    try:
        fn()
    except M.ErrorDBF as e:
        print("DETENIDO:", e)


# --- 1. escritura basica + round-trip + oraculo dbfread
def c1():
    hacer_xlsx("e1.xlsx", "egresos", [
        fila_base("egresos", APELL="PEÑA QUIÑONES", NOMB="JOSE MARIA"),
        fila_base("egresos", APELL="MUÑOZ", NOMB="ANA"),
    ], extra=("OBSERVACIONES", "CONSTANCIA"))
    rep = M.escribir_dbf(Path("e1.xlsx"), Path("e1.dbf"))
    print(M.texto_reporte_escritura(rep, Path("e1.dbf")))
    import dbfread
    t = dbfread.DBF("e1.dbf", encoding="cp850")
    r = list(t)
    print("dbfread:", len(r), "filas | APELL:", repr(r[0]["APELL"].strip()),
          "| FECING:", repr(r[0]["FECING"]))
    print("codepage que ve dbfread:", hex(Path("e1.dbf").read_bytes()[29]))


# --- 2. ES006 ceros a la izquierda
def c2():
    hacer_xlsx("e2.xlsx", "emergencias", [
        fila_base("emergencias", RENIPRESS="99000013", DESTINO="3", ETNIA="1",
                  FINANCIA="2", MOTATEN="9", UBIG_PROCE="1234"),
    ])
    rep = M.escribir_dbf(Path("e2.xlsx"), Path("e2.dbf"))
    for k, v in sorted(rep.ajustes.items()):
        print(" ", k, "->", v)
    n, filas, _ = M.leer_dbf(Path("e2.dbf"))
    d = dict(zip(n, filas[0]))
    print("RENIPRESS:", repr(d["RENIPRESS"]), "DESTINO:", repr(d["DESTINO"]),
          "ETNIA:", repr(d["ETNIA"]), "UBIG_PROCE:", repr(d["UBIG_PROCE"]))
    print("round-trip:", rep.round_trip_ok)


# --- 3. ES003: identificador que no cabe -> vacio; texto -> truncado
def c3():
    hacer_xlsx("e3.xlsx", "egresos", [
        fila_base("egresos",
                  NUMHC="1234567890123456789",   # C15, no cabe
                  APELL="A" * 60,                 # C50, se trunca
                  UPS="2301234"),                 # C6, no identificador
    ])
    rep = M.escribir_dbf(Path("e3.xlsx"), Path("e3.dbf"))
    print(M.texto_reporte_escritura(rep, Path("e3.dbf")))
    n, filas, _ = M.leer_dbf(Path("e3.dbf"))
    d = dict(zip(n, filas[0]))
    print("NUMHC:", repr(d["NUMHC"]), "| len APELL:", len(d["APELL"]),
          "| UPS:", repr(d["UPS"]))


# --- 4. numerico que no cabe -> vacio
def c4():
    hacer_xlsx("e4.xlsx", "egresos", [fila_base("egresos", EDAD=15000)])
    rep = M.escribir_dbf(Path("e4.xlsx"), Path("e4.dbf"))
    n, filas, _ = M.leer_dbf(Path("e4.dbf"))
    print("EDAD:", repr(dict(zip(n, filas[0]))["EDAD"]))
    for c in rep.constancias:
        print(" ", c.campo, c.regla, c.accion, c.long_antes, "->", c.long_despues)


# --- 5. marcadores textuales de nulo
def c5():
    hacer_xlsx("e5.xlsx", "egresos", [
        fila_base("egresos", ETNIA="NULL", CONDICION="N/A", FINANCIA="na"),
    ])
    rep = M.escribir_dbf(Path("e5.xlsx"), Path("e5.dbf"))
    n, filas, _ = M.leer_dbf(Path("e5.dbf"))
    d = dict(zip(n, filas[0]))
    print("ETNIA:", repr(d["ETNIA"]), "CONDICION:", repr(d["CONDICION"]),
          "FINANCIA:", repr(d["FINANCIA"]))
    print([k for k in rep.ajustes if "NULO" in k])


# --- 6. transliteracion y caracter no representable
def c6():
    hacer_xlsx("e6.xlsx", "egresos",
               [fila_base("egresos", NOMB="JOSE ‘PEPE’ — MÁRQUEZ")])
    rep = M.escribir_dbf(Path("e6.xlsx"), Path("e6.dbf"))
    n, filas, _ = M.leer_dbf(Path("e6.dbf"))
    print("NOMB:", repr(dict(zip(n, filas[0]))["NOMB"]))
    print([k for k in rep.ajustes if "ES005" in k])
    hacer_xlsx("e6b.xlsx", "egresos", [fila_base("egresos", NOMB="TEST 中")])
    M.escribir_dbf(Path("e6b.xlsx"), Path("e6b.dbf"))


# --- 7. RENIPRESS foraneo + cobertura
def c7():
    filas = [fila_base("egresos", RENIPRESS=e.renipress)
             for e in M.REGISTRO_EESS[:9]]
    filas.append(fila_base("egresos", RENIPRESS="0099000099"))  # fuera del registro
    hacer_xlsx("e7.xlsx", "egresos", filas)
    rep = M.escribir_dbf(Path("e7.xlsx"), Path("e7.dbf"),
                         sin_actividad=("0099000002",))
    print(M.texto_reporte_escritura(rep, Path("e7.dbf")))


# --- 8. round-trip que falla (se compara contra un esperado equivocado)
def c8():
    hacer_xlsx("e8.xlsx", "egresos", [fila_base("egresos", APELL="TORRES")])
    trama, nombres, filas = M.leer_xlsx_para_dbf(Path("e8.xlsx"))
    esperado = [["X" * 0 for _ in M.DICC_EGRESOS]]
    ok, det = M.verificar_round_trip(Path("e1.dbf"), "egresos", esperado)
    print("ok:", ok, "|", det[:2])


# --- 9. volcado hexadecimal
def c9():
    print(M.volcado_hex(Path("e1.dbf"), registros=1)[:2600])


# --- 10. ida y vuelta completa: dbf -> xlsx -> dbf
def c10():
    import prueba_lector as P
    campos = [(c.nombre, c.tipo, c.longitud, 0) for c in M.DICC_EGRESOS]
    fila = []
    for n, t, l, d in campos:
        if n == "RENIPRESS":
            fila.append("0099000011")
        elif n == "APELL":
            fila.append("PEÑA QUIÑONES")
        elif t == "D":
            fila.append(dt.date(2026, 8, 3))
        elif t == "N":
            fila.append(7)
        else:
            fila.append("1")
    P.construir("ida.dbf", campos, [fila] * 50, codepage=0x02, encoding="cp850")
    enc, filas, rl = M.leer_dbf(Path("ida.dbf"))
    M.escribir_xlsx(Path("ida.xlsx"), M.encabezados_tramados(enc, "egresos"), filas)
    rep = M.escribir_dbf(Path("ida.xlsx"), Path("vuelta.dbf"))
    print("round-trip:", rep.round_trip_ok, "|", rep.round_trip_detalle[0])
    a = Path("ida.dbf").read_bytes()
    b = Path("vuelta.dbf").read_bytes()
    print("mismo tamano:", len(a) == len(b), len(a), len(b))
    print("cuerpo identico:", a[a[8] + (a[9] << 8):] == b[b[8] + (b[9] << 8):])


if __name__ == "__main__":
    os.chdir(tempfile.mkdtemp(prefix="prueba_escritor_"))
    print("Carpeta de trabajo:", os.getcwd())
    for t, f in [("1 escritura basica + oraculo dbfread", c1),
                 ("2 ES006 ceros a la izquierda", c2),
                 ("3 ES003 identificador vs texto", c3),
                 ("4 numerico que no cabe", c4),
                 ("5 marcadores textuales de nulo", c5),
                 ("6 transliteracion / no representable", c6),
                 ("7 cobertura y RENIPRESS foraneo", c7),
                 ("8 round-trip fallido", c8),
                 ("9 volcado hexadecimal", c9),
                 ("10 ida y vuelta dbf->xlsx->dbf", c10)]:
        caso(t, f)
