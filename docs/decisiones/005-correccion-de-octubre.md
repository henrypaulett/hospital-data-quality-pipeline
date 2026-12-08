# 005 — La corrección de octubre: de una regla sintáctica a un criterio estadístico

**Estado:** vigente · **Tipo:** relato de incidente · **Código:**
`validador_seem/dbf.py`, `resolver_codificacion()`

## Qué se creía

Para detectar un archivo con **encoding mixto** (bytes de dos páginas de
códigos en el mismo archivo, firma de un consolidado armado concatenando
bases crudas) se usaba una regla que parecía sólida:

> `0xD1` en cp850 es `Ð`, una letra que no existe en castellano. Si un archivo
> que se lee como cp850 trae `0xD1`, ese byte solo puede ser una `Ñ` de
> cp1252: el archivo mezcla páginas.

## Qué pasó

Una base de emergencias de **12.022 registros** se marcó como **encoding
mixto, hallazgo grave**, por traer **un solo** `0xD1`.

Al revisarla, la tasa real era de **3 caracteres anómalos sobre 1.674 bytes
altos: 0,18 %**. Eran tres celdas con un carácter mal tecleado en origen. El
archivo estaba sano.

## Por qué la regla era falsa

**No existe ningún byte que pruebe cp1252.** cp850 define los 256 valores:
`0xD1` = `Ð` es raro en castellano, pero **legal**. Lo mismo vale al revés:
`0xA5` = `¥` es legal en cp1252.

Lo único que prueba algo es un byte **indefinido** en una página (en cp1252:
`0x81`, `0x8D`, `0x8F`, `0x90`, `0x9D`), que la descarta de plano. Eso ya lo
hace la decodificación estricta, sin reglas especiales.

## La corrección

La prueba pasa a ser **estadística**: la **tasa de caracteres fuera del
repertorio esperado que deja la mejor página posible**.

- Un archivo sano deja unos pocos, aislados: registros sucios en origen. Se
  informan como advertencia.
- Un consolidado de dos páginas deja una fracción grande, haga lo que haga el
  lector, porque ninguna página única lo describe.

Umbral: **≥ 20 caracteres en términos absolutos y > 2 % de los bytes altos.**
Las dos condiciones juntas evitan falsos positivos en archivos chicos y en
archivos grandes.

### Efecto colateral

Quedó resuelta otra preocupación pendiente: que un archivo cp850 sin ningún
byte "testigo" perdiera contra cp1252 y sus `Ñ` salieran como `¥`. Con el
criterio de tasa no ocurre: `¥` está fuera del repertorio y `Ñ` está dentro,
así que cp850 gana por puntaje. Una propuesta que estaba en carpeta, usar
`0xA5` como marcador, **se descartó**: era el mismo error en sentido
contrario.

## Lo que se aprendió

- Una regla que "no puede fallar" porque se apoya en un hecho del dominio ("esa
  letra no existe en castellano") hay que contrastarla contra el formato, no
  contra el idioma. El formato no sabe castellano.
- Un hallazgo grave con un solo caso de evidencia es una señal para revisar el
  criterio antes que el archivo.
- El mismo día apareció un segundo defecto del mismo tipo: un establecimiento
  envía su código sin ceros a la izquierda, y compararlo en crudo contra el
  registro lo convertía en "base de otra jurisdicción". Ahora se normaliza a
  10 dígitos **antes** de comparar, no solo antes de escribir.

## Cómo se verifica

`tests/test_dbf_lector.py`: `test_un_caracter_raro_aislado_no_es_encoding_mixto`
(50 registros sanos más una celda con `Ð`: advertencia, no grave) y
`test_consolidado_con_bytes_de_dos_paginas_es_encoding_mixto` (la mitad de las
`Ñ` en cada página: grave).
