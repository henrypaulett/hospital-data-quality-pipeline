"""Banco de pruebas del lector. Datos inventados, ningun dato real.

    python scripts/prueba_lector.py

Construye sus propios .dbf sinteticos en una carpeta temporal y los lee con
`validador_seem.dbf`. Imprime los reportes para revision a ojo; la version con
asserts automaticos llega con la suite de pytest.
"""
import datetime as dt
import os
import struct
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from validador_seem import dbf as M  # noqa: E402


def fecha_a_jdn(f):
    a = (14 - f.month) // 12
    y = f.year + 4800 - a
    m = f.month + 12 * a - 3
    return (f.day + (153 * m + 2) // 5 + 365 * y + y // 4 - y // 100
            + y // 400 - 32045)


def construir(ruta, campos, filas, version=0x03, codepage=0x00,
              relleno_nulo=False, borrados=(), extra_hdr=0, encoding="cp850"):
    """campos: [(nombre, tipo, long, dec)]"""
    reclen = 1 + sum(c[2] for c in campos)
    hdrlen = 32 + 32 * len(campos) + 1 + extra_hdr
    hoy = dt.date.today()
    h = bytearray(32)
    h[0] = version
    h[1] = hoy.year - 1900
    h[2] = hoy.month
    h[3] = hoy.day
    h[4:8] = len(filas).to_bytes(4, "little")
    h[8:10] = hdrlen.to_bytes(2, "little")
    h[10:12] = reclen.to_bytes(2, "little")
    h[29] = codepage
    desc = bytearray()
    for nombre, tipo, lon, dec in campos:
        d = bytearray(32)
        d[0:len(nombre)] = nombre.encode("ascii")
        d[11] = ord(tipo)
        d[16] = lon
        d[17] = dec
        desc += d
    cuerpo = bytearray()
    for i, fila in enumerate(filas):
        cuerpo += b"*" if i in borrados else b" "
        for (nombre, tipo, lon, dec), v in zip(campos, fila):
            if tipo == "C":
                b = ("" if v is None else str(v)).encode(encoding)[:lon]
                cuerpo += b.ljust(lon, b" ")
            elif tipo == "N":
                b = ("" if v is None else str(v)).encode("ascii")[:lon]
                cuerpo += b.rjust(lon, b"\x00" if relleno_nulo else b" ")
            elif tipo == "D":
                b = b"" if v is None else v.strftime("%Y%m%d").encode()
                cuerpo += b.ljust(lon, b"\x00" if relleno_nulo else b" ")
            elif tipo == "T":
                if v is None:
                    cuerpo += b"\x00" * 8
                else:
                    cuerpo += struct.pack("<ii", fecha_a_jdn(v), 3600000)
            elif tipo == "0":
                cuerpo += b"\x00" * lon
    Path(ruta).write_bytes(
        bytes(h) + bytes(desc) + b"\x0D" + b"\x00" * extra_hdr + bytes(cuerpo) + b"\x1A"
    )


CAMPOS_EGR = [(c.nombre, c.tipo, c.longitud, 0) for c in M.DICC_EGRESOS]


def fila_egresos(apellido="MUNOZ NINA", fecha=dt.date(2026, 7, 15)):
    v = []
    for c in M.DICC_EGRESOS:
        if c.nombre == "RENIPRESS":
            v.append("99000012")  # Hospital B, llega sin ceros a la izquierda
        elif c.nombre == "APELL":
            v.append(apellido)
        elif c.nombre == "NOMB":
            v.append("JOSE ANGEL")
        elif c.tipo == "D":
            v.append(fecha)
        elif c.tipo == "N":
            v.append(1)
        else:
            v.append("1")
    return v


def caso(titulo, fn):
    print("\n" + "#" * 78)
    print("# " + titulo)
    print("#" * 78)
    try:
        fn()
    except M.ErrorDBF as e:
        print("DETENIDO (esperado?):", e)


# --- 1. dBASE III, cp850 declarada, con borrados
def c1():
    construir("t1.dbf", CAMPOS_EGR,
              [fila_egresos(), fila_egresos("PEÑA"), fila_egresos()],
              codepage=0x02, borrados=(1,), encoding="cp850")
    enc, filas, rep = M.leer_dbf(Path("t1.dbf"))
    print(M.texto_reporte(rep))
    print("filas:", len(filas), "| APELL:", filas[0][10], "| FECING:",
          repr(filas[0][20]))


# --- 2. cp1252 sin declarar (deteccion por contenido)
def c2():
    construir("t2.dbf", CAMPOS_EGR, [fila_egresos("PEÑA QUIÑONES")],
              codepage=0x00, encoding="cp1252")
    enc, filas, rep = M.leer_dbf(Path("t2.dbf"))
    print("codificacion:", rep.codificacion, "|", rep.como_codificacion)
    print("APELL:", filas[0][10])


# --- 3. cp850 sin declarar
def c3():
    construir("t3.dbf", CAMPOS_EGR, [fila_egresos("PEÑA QUIÑONES")],
              codepage=0x00, encoding="cp850")
    enc, filas, rep = M.leer_dbf(Path("t3.dbf"))
    print("codificacion:", rep.codificacion, "|", rep.como_codificacion)
    print("APELL:", filas[0][10])


# --- 4. declaracion contradicha (declara cp850, contenido cp1252)
def c4():
    construir("t4.dbf", CAMPOS_EGR, [fila_egresos("PEÑA QUIÑONES")],
              codepage=0x02, encoding="cp1252")
    enc, filas, rep = M.leer_dbf(Path("t4.dbf"))
    print("codificacion:", rep.codificacion, "|", rep.como_codificacion)
    print("APELL:", filas[0][10])
    print([h for h in rep.hallazgos if h.severidad == "grave"])


# --- 5. relleno nulo en N y D
def c5():
    construir("t5.dbf", CAMPOS_EGR, [fila_egresos()], relleno_nulo=True,
              codepage=0x02)
    enc, filas, rep = M.leer_dbf(Path("t5.dbf"))
    print("EDAD:", repr(filas[0][14]), "FECING:", repr(filas[0][20]))


# --- 6. VFP: T + _NullFlags + backlink de 263 bytes
def c6():
    campos = []
    for c in M.DICC_EMERGENCIAS:
        t = "T" if c.nombre == "FECHAREG" else c.tipo
        campos.append((c.nombre, t, c.longitud, 0))
    campos.append(("_NullFlags", "0", 1, 0))
    fila = []
    for nombre, tipo, lon, dec in campos:
        if nombre == "_NullFlags":
            fila.append(None)
        elif nombre == "RENIPRESS":
            fila.append("99000012")
        elif tipo in ("D", "T"):
            fila.append(dt.date(2026, 7, 3))
        elif tipo == "N":
            fila.append(1)
        else:
            fila.append("1")
    construir("t6.dbf", campos, [fila], version=0x30, codepage=0x03,
              extra_hdr=263, encoding="cp1252")
    enc, filas, rep = M.leer_dbf(Path("t6.dbf"))
    print(M.texto_reporte(rep))
    i = enc.index("FECHAREG")
    print("FECHAREG:", repr(filas[0][i]), "| campos:", len(enc))


# --- 7. longitudes divergentes: angosto y saturado (ES002) + excedente
def c7():
    campos = []
    for c in M.DICC_EGRESOS:
        lon = 8 if c.nombre == "NUMHC" else c.longitud
        lon = 60 if c.nombre == "APELL" else lon
        campos.append((c.nombre, c.tipo, lon, 0))
    fila = fila_egresos()
    fila[8] = "12345678"  # NUMHC saturado a 8
    construir("t7.dbf", campos, [fila], codepage=0x02)
    enc, filas, rep = M.leer_dbf(Path("t7.dbf"))
    print(M.texto_reporte(rep))


# --- 8. reclen incoherente
def c8():
    construir("t8.dbf", CAMPOS_EGR, [fila_egresos()], codepage=0x02)
    b = bytearray(Path("t8.dbf").read_bytes())
    b[10:12] = (999).to_bytes(2, "little")
    Path("t8.dbf").write_bytes(bytes(b))
    enc, filas, rep = M.leer_dbf(Path("t8.dbf"))
    print([(h.codigo, h.detalle) for h in rep.hallazgos if h.severidad == "grave"])


# --- 9. UTF-16
def c9():
    b = Path("t1.dbf").read_bytes()
    Path("t9.dbf").write_bytes(b"".join(bytes([x, 0]) for x in b[:2000]))
    M.leer_dbf(Path("t9.dbf"))


# --- 10. salida .xlsx re-leible
def c10():
    construir("t10.dbf", CAMPOS_EGR, [fila_egresos("PEÑA")], codepage=0x02)
    enc, filas, rep = M.leer_dbf(Path("t10.dbf"))
    M.escribir_xlsx(Path("t10.xlsx"), enc, filas)
    import openpyxl
    wb = openpyxl.load_workbook("t10.xlsx")
    ws = wb.active
    h = [c.value for c in ws[1]]
    r = [c.value for c in ws[2]]
    print("encabezados:", h[:6], "...")
    print("RENIPRESS:", repr(r[0]), "| APELL:", repr(r[10]),
          "| FECING:", repr(r[20]), type(r[20]))


# --- 11. contraste con dbfread como oraculo
def c11():
    import dbfread
    construir("t11.dbf", CAMPOS_EGR,
              [fila_egresos("PEÑA"), fila_egresos("SILVA")], codepage=0x02)
    enc, filas, rep = M.leer_dbf(Path("t11.dbf"))
    tabla = dbfread.DBF("t11.dbf", encoding="cp850")
    regs = list(tabla)
    print("dbfread filas:", len(regs), "| lector:", len(filas))
    ok = True
    for i, r in enumerate(regs):
        for j, nombre in enumerate(enc):
            a, b = r[nombre], filas[i][j]
            if isinstance(a, str):
                a = a.strip()
            if a != b and not (a in ("", None) and b in ("", None)):
                print("  DIF", nombre, repr(a), repr(b))
                ok = False
    print("coincide con dbfread:", ok)


if __name__ == "__main__":
    os.chdir(tempfile.mkdtemp(prefix="prueba_lector_"))
    print("Carpeta de trabajo:", os.getcwd())
    for t, f in [("1 dBASE III cp850 + borrados", c1),
                 ("2 cp1252 sin declarar", c2),
                 ("3 cp850 sin declarar", c3),
                 ("4 declaracion contradicha", c4),
                 ("5 relleno nulo en N y D", c5),
                 ("6 VFP: T + _NullFlags + backlink", c6),
                 ("7 divergencias de longitud (ES001/ES002)", c7),
                 ("8 reclen incoherente", c8),
                 ("9 corrupcion UTF-16", c9),
                 ("10 salida .xlsx", c10),
                 ("11 oraculo dbfread", c11)]:
        caso(t, f)
