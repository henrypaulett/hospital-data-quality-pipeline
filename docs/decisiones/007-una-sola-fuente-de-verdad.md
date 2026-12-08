# 007 — Una sola fuente de verdad: un lector, un esquema

**Estado:** vigente · **Código:** `validador_seem/core.py`, `validador_seem/dbf.py`

## Contexto

El validador (`core.py`) es anterior al conversor (`dbf.py`). Cuando llegó el
conversor, quedaron conviviendo dos descripciones del mismo formato:

- **Dos lectores.** `core.py` leía los `.dbf` con `dbfread`: probaba cp850,
  después latin-1 y, en último caso, reemplazaba caracteres sin avisar. Es
  exactamente lo que el conversor prohíbe (ver [002](002-pagina-de-codigos-por-archivo.md)).
  Un `.dbf` en cp1252 sin declarar se decodificaba sin error como cp850, y el
  validador trabajaba con `PEÐA QUIÐONES`.
- **Dos esquemas.** `core.py` tenía sus propias listas de encabezados, que
  declaraban todos los numéricos como `N,20,0` y las fechas sin longitud. Eran
  **18 encabezados en desacuerdo con el diccionario oficial**, 9 por trama.
  Una hipótesis nunca confirmada es que se copiaron de la base de un
  establecimiento y no del diccionario.

## Decisión

- El validador lee los `.dbf` con `dbf.leer_dbf()`. Le pasa la trama que eligió
  el usuario, en vez de dejar que la adivine.
- Un archivo ilegible **detiene** la validación con su motivo.
- Los hallazgos de la lectura (conteo que no cuadra, declaración contradicha,
  establecimiento foráneo) **no bloquean**: se informan junto al resultado.
  Es coherente con la decisión de que la compuerta estructural advierte y no
  bloquea, porque los establecimientos no pueden cambiar sus sistemas con la
  rapidez que exigiría un bloqueo.
- Las tramas del validador **se derivan del diccionario** de `dbf.py`. Los 18
  encabezados pasan a su ancho oficial: `EDAD,N,20,0` → `EDAD,N,3,0`,
  `FECATE,D` → `FECATE,D,8`.

## Consecuencias

- El diccionario se define en un solo lugar. Si cambia oficialmente, cambian
  a la vez el conversor, el validador, el generador sintético y la devolución.
- `dbfread` dejó de ser una dependencia de la herramienta: queda solo en los
  tests, como oráculo. Para usar la herramienta alcanza con Flask y openpyxl.
- Cambia el encabezado del Excel de salida. Los destinatarios que lean por
  nombre de columna no se ven afectados, porque los nombres son los mismos.

## Cómo se verifica

`tests/test_fuente_unica.py`: `test_las_tramas_del_validador_salen_del_diccionario`,
`test_un_dbf_cp1252_sin_declarar_se_valida_con_el_texto_correcto`,
`test_un_dbf_ilegible_detiene_la_validacion`,
`test_los_hallazgos_graves_de_lectura_no_bloquean_la_validacion`.
