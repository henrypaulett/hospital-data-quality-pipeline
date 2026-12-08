# 004 — No truncar en silencio: un identificador truncado es peor que uno vacío

**Estado:** vigente · **Código:** `validador_seem/dbf.py`, sección 6

## Contexto

`.dbf` es un formato de ancho fijo: **no existe "exceder"**. Si un valor no
cabe, el programa que escribe lo trunca, casi siempre en silencio, o escribe
asteriscos en los numéricos. Un valor que no cabe nunca produce un error en el
archivo: produce **un valor equivocado**.

Y un valor equivocado puede ser válido:

- Un documento de identidad de 11 caracteres truncado a 10 sigue siendo un
  documento con formato correcto. **Apunta a otra persona**, y nadie lo
  detecta.
- Una `EDAD` de 1500 truncada a 3 dígitos da 150, que es una edad posible.
- El marcador textual `NULL`, truncado a 2 caracteres, da `NU`, que parece un
  código de catálogo.

En cambio, un campo vacío es un error visible: otra regla lo marca y alguien
lo corrige en origen.

## Decisión

El escritor normaliza cada valor en un **orden fijo**, y nunca trunca sin
dejar constancia:

1. **Marcadores textuales de nulo** (`NULL`, `N/A`, `S/D`…) → vacío. Van
   primero porque `NULL` cabe en un campo de 4 y no dispararía el paso 4.
2. **Transliteración a cp850.** Va antes de medir, porque la longitud de un
   campo `.dbf` se mide en **bytes**, no en caracteres.
3. **Ceros a la izquierda** en una lista cerrada de códigos (`"3"` → `"03"`).
4. **Exceso de longitud:**
   - si el exceso son ceros a la izquierda, se quitan: no se pierde nada;
   - **identificadores** (historia clínica, documento, código de profesional,
     código de establecimiento) → **se escriben vacíos**, con constancia;
   - **numéricos** → **vacíos**, con constancia;
   - texto libre → **truncado con constancia**.

La constancia registra campo, acción y longitudes antes y después. **Nunca el
contenido.**

## Alternativas descartadas

- **Truncar como hace cualquier escritor.** Es el comportamiento que produce
  identificadores válidos y falsos.
- **Fallar ante cualquier exceso.** Es lo más puro, pero bloquea una entrega
  entera por un apellido largo. Para texto libre se aceptó truncar con
  constancia; para identificadores y números, no.

## Consecuencias

- Un identificador que no cabe llega vacío al receptor, y queda registrado
  cuál fue y cuánto medía.
- Hay que mantener la lista de identificadores por trama. Es cerrada y está
  en el código.

## Cómo se verifica

`tests/test_dbf_escritor.py`: `test_es003_identificador_vacio_texto_truncado_con_constancia`,
`test_numerico_que_no_cabe_se_escribe_vacio`,
`test_marcadores_textuales_de_nulo`, `test_es006_completa_ceros_a_la_izquierda`.
