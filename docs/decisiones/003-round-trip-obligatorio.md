# 003 — Round-trip obligatorio, y un control para su punto ciego

**Estado:** vigente · **Código:** `validador_seem/dbf.py`, sección 8 ·
`tests/test_referencia_dbf.py`

## Contexto

El `.dbf` de entrega es el artefacto final del proceso y el único que el
receptor carga tal cual. Suele ser también **el único que nadie verifica**:
abrirlo requiere un FoxPro portable.

El riesgo no es teórico. Una conversión que reescribe un campo DateTime (`T`,
binario) como fecha (`D`, texto) **vacía la columna entera**, y sin
verificación lo descubre el receptor, no quien entrega.

## Decisión

**Después de escribir, el `.dbf` se relee con el mismo lector y se compara
contra lo que se quiso escribir:**

- número de filas y nombres de campo;
- **cada celda**, exacta y completa, **sin muestreo**;
- el round-trip de codificación: el texto releído con la página declarada en
  el byte 29 tiene que coincidir con el original.

Si algo no coincide, **el archivo se borra** y la línea de comandos termina
con código 3. En la web no aparece el botón de descarga. No hay forma de
forzarlo: no queda un archivo dudoso esperando que alguien lo envíe.

### El punto ciego

El round-trip relee con el mismo lector que escribió. Si escritor y lector se
equivocan **de la misma forma**, por ejemplo en el mismo offset, coinciden
entre sí y el error pasa. Para eso hay dos controles más:

1. **Desde la especificación.** Un test calcula cabecera, descriptores y la
   posición de cada campo a partir del diccionario (offsets por suma de
   longitudes), sin usar ninguna función del escritor ni del lector, y compara
   byte a byte.
2. **Referencia fija.** El archivo completo se compara contra un volcado
   hexadecimal guardado en `tests/referencia/` y revisado a mano.

Se probó con un defecto introducido a propósito: el escritor alineando el
texto a la derecha. Como el lector recorta los espacios, **el round-trip lo
aprobó**. Los dos controles nuevos **lo rechazaron**, indicando el campo y el
offset.

## Alternativas descartadas

- **Verificar por muestreo o por conteos y sumas de longitud.** Es más barato,
  pero un valor equivocado de igual longitud pasa. Escribir y verificar
  completo un archivo de 30.000 filas (15,5 MB) toma unos 14 segundos en un
  equipo común: es un costo aceptable para una entrega mensual.
- **Confiar en que el receptor avise.** Es lo que pasa cuando no se verifica.

## Consecuencias

- Una entrega dañada no sale. El costo es que, ante un defecto del escritor, la
  herramienta se niega a producir un archivo, lo cual es intencional.
- Un cambio intencional en el formato de salida rompe el test de referencia y
  obliga a revisarla y regenerarla (`REGENERAR_REFERENCIA=1`).

## Cómo se verifica

`tests/test_dbf_escritor.py`: `test_round_trip_detecta_un_byte_alterado`,
`test_si_el_round_trip_falla_el_dbf_se_borra_y_no_se_entrega`,
`test_ida_y_vuelta_dbf_xlsx_dbf_identica_byte_a_byte`.
`tests/test_referencia_dbf.py`: `test_cada_campo_esta_en_su_offset`,
`test_coincide_con_la_referencia_revisada`.
