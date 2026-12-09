# 001 — Lector y escritor `.dbf` propios

**Estado:** vigente · **Código:** `validador_seem/dbf.py`

## Contexto

La entrega mensual al Ministerio de Salud se hace en `.dbf` (dBASE III). Las
bases llegan de 11 establecimientos también en `.dbf`, generadas por sistemas
distintos: un aplicativo común en los centros materno infantiles y sistemas
propios en cada hospital.

Antes de esta herramienta, la conversión `.xlsx → .dbf` dependía de un
conversor web genérico de terceros. Tenía tres problemas:

- **Perdía registros sin avisar.** Un archivo podía salir con menos de la
  mitad del tamaño esperado, sin ningún error.
- **Corrompía los códigos de establecimiento.** Los leía como números y
  perdía los ceros a la izquierda.
- **Obligaba a subir bases completas con datos personales de salud a un
  servicio externo**, que es justamente lo que no se debe hacer con datos
  sensibles.

Para leer, la opción natural era `dbfread`. Funciona bien con archivos sanos,
pero oculta la capa de la cabecera, que es donde estaban los errores reales:

- Un sistema rellena los campos numéricos y de fecha con bytes nulos en vez
  de espacios. `dbfread` intenta `float("31\x00")` y falla, aunque el archivo
  esté sano.
- Visual FoxPro inserta unos 263 bytes de propiedades entre los descriptores
  y los datos, agrega un campo interno `_NullFlags` y usa el tipo `T`
  (DateTime binario: día juliano más milisegundos).
- La página de códigos casi nunca se declara (ver [002](002-pagina-de-codigos-por-archivo.md)).

## Decisión

Un módulo propio, sin dependencias más allá de la biblioteca estándar y
`openpyxl`, que lee y escribe el formato byte a byte:

- **Lector:** arranca la zona de datos en `hdrlen` y no en el terminador +1,
  limpia el relleno nulo, excluye `_NullFlags`, convierte `T` a fecha, recorre
  el archivo por su tamaño real y no por lo que declara la cabecera, y
  **reporta toda divergencia contra el diccionario sin corregir nada**.
- **Escritor:** dBASE III (`0x03`), sin memo, cp850 declarada en el byte 29,
  con el esquema tomado del diccionario oficial y no del archivo de entrada.
- **Reporte:** nombres de campo, tipos, longitudes y conteos. Nunca valores de
  celdas.

`dbfread` se conserva, pero solo en los tests, como **oráculo independiente**:
si el lector propio y `dbfread` discrepan sobre un archivo sano, uno de los
dos está mal.

## Alternativas descartadas

- **Seguir con el conversor externo.** Descartado por la pérdida de registros
  y por la exposición de datos.
- **`dbfread` para leer y otra biblioteca para escribir.** No resuelve el
  relleno nulo ni da visibilidad sobre la cabecera, y deja la escritura en
  manos de una biblioteca que infiere anchos del contenido. Un esquema
  inferido cambia de un mes a otro, y eso ya había ocurrido en las entregas.

## Consecuencias

- El formato se entiende y se puede inspeccionar: el subcomando `volcado`
  muestra la cabecera y los registros anotados, sin necesidad de un FoxPro.
- Hay más código propio que mantener (unas 1.900 líneas), compensado con
  tests que construyen archivos byte a byte, incluidos casos que el escritor
  nunca produciría.

## Cómo se verifica

`tests/test_dbf_lector.py`: `test_relleno_nulo_en_campos_n_y_d`,
`test_visual_foxpro_con_datetime_y_nullflags`,
`test_reclen_menor_que_los_campos_detiene_la_lectura`,
`test_coincide_con_dbfread_como_oraculo_independiente`.
