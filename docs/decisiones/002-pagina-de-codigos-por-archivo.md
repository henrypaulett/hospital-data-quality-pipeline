# 002 — Página de códigos detectada por archivo

**Estado:** vigente · **Código:** `validador_seem/dbf.py`, sección 3

## Contexto

Los `.dbf` usan una página de códigos de un byte, y en castellano conviven
dos: **cp850** (DOS) y **cp1252** (Windows). La `Ñ` es `0xA5` en cp850 y
`0xD1` en cp1252. Leer con la página equivocada no da error: da un apellido
con `¥` o con `Ð` que parece un apellido.

El formato reserva el byte 29 de la cabecera para declarar la página. En la
práctica:

- Muchas bases lo declaran, normalmente como cp1252.
- Otras no lo declaran, y algunas de esas están en cp850.
- **Un mismo establecimiento puede enviar una trama en cp1252 declarada y la
  otra en cp850 sin declarar:** la página depende del módulo que exporta, no
  del establecimiento.
- Un archivo puede declarar una página y traer contenido mixto.

## Decisión

**Detección por archivo**, en cascada, con verificación por contenido
siempre:

1. Si el byte 29 declara una página, es la primera candidata.
2. Se prueban cp850 y cp1252 en modo **estricto**. Una página que no decodifica
   algún byte del archivo queda descartada.
3. Entre las viables, gana la que deja **menos caracteres fuera del
   repertorio esperado** (letras, dígitos, puntuación y acentos del
   castellano). Si la declarada pierde contra el contenido, se usa la que
   gana y se reporta como hallazgo grave.

**Nunca** `latin-1`, que mapea los 256 bytes y no detecta nada, **ni**
`errors="replace"`, que corrompe en silencio.

Para escribir: **cp850, declarada en el byte 29**. Es la página que traía la
mayoría de las `Ñ` del consolidado, y la que lee por defecto el Visual FoxPro
portable, lo que permite verificar la entrega a ojo. Los caracteres de cp1252
que no existen en cp850 (comillas tipográficas, guiones largos) se
transliteran **uno a uno**, para no cambiar la longitud en bytes. Un carácter
que no tiene reemplazo **detiene** el proceso.

## Alternativas descartadas

- **Una página global para todo.** Falla con un establecimiento que usa dos.
- **Agrupar por establecimiento.** Era la hipótesis inicial, y la desmiente
  el mismo caso.
- **Bytes testigo** ("si aparece `0xD1`, es cp1252"). Ver
  [005](005-regla-sintactica-a-criterio-estadistico.md): esa regla marca como
  grave un archivo sano.

## Consecuencias

- La página elegida y el motivo quedan en el reporte de cada lectura, incluido
  el puntaje de la página descartada.
- El validador usa el mismo lector (ver [007](007-una-sola-fuente-de-verdad.md)).
  Con el lector anterior, un `.dbf` cp1252 sin declarar se validaba como
  `PEÐA QUIÐONES`.

## Cómo se verifica

`tests/test_dbf_lector.py`: `test_pagina_de_codigos_no_declarada_se_detecta_por_contenido`
(cp850 y cp1252), `test_declaracion_contradicha_por_el_contenido`.
`tests/test_fuente_unica.py`: `test_un_dbf_cp1252_sin_declarar_se_valida_con_el_texto_correcto`.
`tests/test_dbf_escritor.py`: `test_transliteracion_uno_a_uno_y_caracter_no_representable`.
