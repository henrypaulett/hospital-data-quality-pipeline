#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Interfaz de línea de comandos del validador SEEM.

Uso:
  python cli.py --tipo emergencias|egresos --periodo AAAAMM \
      --input entrada.dbf|entrada.xlsx \
      [--output salida.xlsx] \
      [--fecha-procesamiento dd/mm/aaaa] \
      [--verificar esperado.xlsx] \
      [--fuzzy 0.85] \
      [--conservar-horas-obs]      (solo emergencias) \
      [--devolucion]               (zip con un .xlsx por establecimiento)
"""
import argparse
import datetime as dt
import re
import sys
from pathlib import Path

from validador_seem.core import (
    CONFIG, procesar, escribir_salida, verificar, _parse_fecha,
)
from validador_seem.dbf import ErrorDBF
from validador_seem.devolucion import generar_devolucion


def _fecha_arg(s):
    try:
        return _parse_fecha(s)
    except ValueError as e:
        raise argparse.ArgumentTypeError(str(e))


def main():
    ap = argparse.ArgumentParser(
        description="Validador SEEM unificado (emergencias / egresos).")
    ap.add_argument("--tipo", required=True, choices=list(CONFIG.keys()),
                    help="Tipo de base a validar.")
    ap.add_argument("--periodo", required=True, help="Periodo AAAAMM (ej. 202507).")
    ap.add_argument("--input", required=True, nargs="+",
                    help="Uno o varios archivos .dbf/.xlsx (se combinan en una base).")
    ap.add_argument("--output", default=None,
                    help="Salida .xlsx (por defecto: {periodo}_{TIPO}_Output.xlsx).")
    ap.add_argument("--fecha-procesamiento", type=_fecha_arg, default=None,
                    help="Etiqueta dd/mm/aaaa del resumen (por defecto: hoy).")
    ap.add_argument("--verificar", default=None,
                    help="xlsx esperado para comparar celda por celda.")
    ap.add_argument("--fuzzy", type=float, default=0.85,
                    help="Umbral de asunción de campos (0-1). Por defecto 0.85.")
    ap.add_argument("--conservar-horas-obs", action="store_true",
                    help="(emergencias) No vaciar la hora acompañante en RE008.")
    ap.add_argument("--devolucion", action="store_true",
                    help="Escribe además un .zip con un .xlsx por establecimiento "
                         "con sus registros observados.")
    a = ap.parse_args()

    if not re.fullmatch(r"\d{6}", str(a.periodo)):
        ap.error("--periodo debe tener formato AAAAMM (ej. 202507).")

    fecha_label = a.fecha_procesamiento or dt.datetime.combine(dt.date.today(), dt.time())
    salida = a.output or f"{a.periodo}_{a.tipo.upper()}_Output.xlsx"

    try:
        trama, dicc, filas, resumen, campos_fecha = procesar(
            a.tipo, a.periodo, fecha_label, a.input, a.fuzzy,
            limpiar_horas_obs=not a.conservar_horas_obs)
    except ErrorDBF as e:
        print(f"\nDETENIDO: no se pudo leer un .dbf: {e}\n", file=sys.stderr)
        sys.exit(1)
    escribir_salida(salida, trama, dicc, filas, resumen, campos_fecha)

    for l in resumen["lecturas_dbf"]:
        print(f"=== LECTURA {l['archivo']} ===")
        print(f"  {l['registros']} registros | codificacion {l['codificacion']}: {l['como']}")
        for g in l["graves"]:
            print(f"  GRAVE        {g}")
        for adv in l["advertencias"]:
            print(f"  advertencia  {adv}")
    print("=== RESUMEN ===")
    print(f"Tipo: {a.tipo} | Periodo: {resumen['periodo']} | Fecha proc: {fecha_label.date()}")
    print(f"Total errores de registro: {resumen['total_registro']}")
    print(f"Total errores de formato : {resumen['total_formato']}")
    print(f"Total ajustes realizados : {resumen['total_ajustes']}")
    for n, c in resumen["conteo_registro"]:
        print(f"  - {n}: {c}")
    print(f"Ajustes: {resumen['detalle_ajustes'] or ['(ninguno)']}")
    print(f"Guardado en: {salida}")

    if a.devolucion:
        ruta_zip = Path(salida).with_name(f"{Path(salida).stem}_devolucion.zip")
        dev = generar_devolucion(a.tipo, a.periodo, trama, dicc, filas, resumen,
                                 ruta_zip)
        if dev is None:
            print("Devolución: ningún registro observado, no se generó el .zip.")
        else:
            print(f"Devolución: {dev['establecimientos']} establecimiento(s), "
                  f"{dev['registros_observados']} registro(s) observados -> {ruta_zip}")

    if a.verificar:
        difs, cosm = verificar(salida, a.verificar)
        print("\n=== VERIFICACION ===")
        if not difs:
            extra = f" ({cosm} diferencias cosméticas esperadas en OBSERVACIONES)" if cosm else ""
            print(f"OK: coincide celda por celda con el esperado{extra}.")
        else:
            print(f"{len(difs)} diferencia(s) (+{cosm} cosméticas):")
            for hoja, coord, esp, gen in difs[:50]:
                print(f"  [{hoja}!{coord}] esperado={esp!r} generado={gen!r}")


if __name__ == "__main__":
    main()
