# -*- coding: utf-8 -*-
"""
Fábrica de .dbf sintéticos para los tests.

Construye archivos byte a byte, sin pasar por el escritor de `dbf.py`, para
poder probar el lector con archivos que el escritor nunca produciría: otras
páginas de códigos, relleno nulo, Visual FoxPro, cabeceras incoherentes.
Datos inventados, ningún dato real.
"""
import datetime as dt
import struct
from pathlib import Path

import openpyxl

from validador_seem import dbf


def fecha_a_jdn(f):
    a = (14 - f.month) // 12
    y = f.year + 4800 - a
    m = f.month + 12 * a - 3
    return (f.day + (153 * m + 2) // 5 + 365 * y + y // 4 - y // 100
            + y // 400 - 32045)


def construir(ruta, campos, filas, version=0x03, codepage=0x00,
              relleno_nulo=False, borrados=(), extra_hdr=0, encoding="cp850"):
    """campos: [(nombre, tipo, long, dec)]. En campos C, un valor `bytes` se
    escribe tal cual: sirve para mezclar páginas de códigos en un archivo."""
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
                b = v if isinstance(v, bytes) else ("" if v is None else str(v)).encode(encoding)
                cuerpo += b[:lon].ljust(lon, b" ")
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
    return Path(ruta)


def campos_de(trama):
    return [(c.nombre, c.tipo, c.longitud, 0) for c in dbf.DICCIONARIOS[trama]]


def fila(trama, completa=False, **valores):
    """Una fila de la trama. Con `completa`, los códigos de ancho fijo van con
    sus ceros a la izquierda, de modo que el escritor no tenga nada que
    normalizar y una ida y vuelta pueda salir idéntica byte a byte."""
    ceros = dbf.ES006_CEROS_IZQUIERDA[trama] if completa else ()
    v = []
    for c in dbf.DICCIONARIOS[trama]:
        if c.nombre in valores:
            v.append(valores[c.nombre])
        elif c.nombre == "RENIPRESS":
            v.append("0099000011")                  # Hospital A, ficticio
        elif c.tipo == "D":
            v.append(dt.date(2026, 7, 15))
        elif c.tipo == "N":
            v.append(1)
        elif c.nombre in ceros:
            v.append("1".rjust(c.longitud, "0"))
        else:
            v.append("1")
    return v


def xlsx_de(ruta, trama, filas_dict, extra=()):
    """Un .xlsx con la trama, encabezados tramados y las filas dadas (dicts).
    Agrega una hoja Validacion, como la salida del validador."""
    nombres = [c.nombre for c in dbf.DICCIONARIOS[trama]]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(dbf.encabezados_tramados(nombres, trama) + list(extra))
    for d in filas_dict:
        ws.append([d.get(n, "") for n in nombres] + [d.get(e, "") for e in extra])
    wb.create_sheet("Validacion").append(["Regla", "Conteo"])
    wb.save(ruta)
    return Path(ruta)


def dict_base(trama, **valores):
    d = dict(zip([c.nombre for c in dbf.DICCIONARIOS[trama]], fila(trama)))
    d.update(valores)
    return d
