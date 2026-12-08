# 009 — Reincorporar correcciones con bitácora, sin estado en el servidor

**Estado:** vigente · **Código:** `validador_seem/reincorporacion.py`

## Contexto

Después de la devolución, cada establecimiento corrige de una de tres formas:
devuelve su base completa, devuelve solo los registros corregidos o envía
valores sueltos por mensaje. En los tres casos, quien consolida editaba el
consolidado a mano y volvía a validar.

Esa edición manual no dejaba rastro. Si más adelante se cuestionaba un dato,
no había forma de saber qué celda cambió, en qué fila, cuándo ni por
indicación de quién.

## Decisión

Una reincorporación que reconoce dos formas de corrección por archivo:

- **Devolución corregida:** el `_observados.xlsx` editado. Cada fila se
  ubica por `FILA_ORIGEN` y solo se aplican las celdas que cambiaron. Los
  valores sueltos recibidos por mensaje se cargan editando este mismo archivo.
- **Base completa** (`.xlsx` o `.dbf`) de un solo establecimiento: reemplaza
  todas sus filas.

Al terminar, el consolidado se **revalida** y se muestra el antes y el
después por establecimiento.

### Qué cuenta como corrección

La devolución trae la fila **ajustada** por el validador: RENIPRESS con ceros
a la izquierda, diagnóstico sin puntos. Si la comparación se hiciera contra el
consolidado crudo, esos ajustes aparecerían en la bitácora como correcciones
del establecimiento. Por eso la corrección se compara contra el **valor
ajustado** de esa fila, que es lo que el establecimiento recibió. Solo cuenta
lo que el establecimiento cambió de verdad, y se aplica sobre el valor crudo.

### Controles

- **Archivo equivocado.** Si el `ARCHIVO_ORIGEN` de la devolución no es el
  nombre del consolidado, no se aplica sin confirmación explícita. La
  comparación ignora tildes, mayúsculas, espacios y signos, porque la web
  normaliza los nombres al subirlos.
- **Fila equivocada.** Si el RENIPRESS de la fila corregida no coincide con el
  de esa fila del consolidado, la fila se rechaza.
- **Cambio de identidad.** Si cambia la historia clínica o el documento, se
  aplica, pero queda marcado para revisar: puede ser una corrección legítima o
  la fila de otra persona.
- **Base completa mezclada.** Si trae más de un establecimiento, se rechaza. Si
  en la misma pasada llegan la base completa y correcciones por fila del mismo
  establecimiento, gana la base completa y las correcciones se descartan,
  informándolo.

### Dónde vive la bitácora

La bitácora registra fecha, origen, archivo de corrección, fila,
establecimiento, campo, **valor anterior** y valor nuevo. El valor anterior
puede ser un dato de paciente, por ejemplo un documento mal escrito: con eso
la bitácora hereda las restricciones de la base. Era una pregunta abierta del
proyecto original.

La respuesta fue guardarla **dentro del consolidado nuevo**, como hoja
`Bitacora`: tiene la misma sensibilidad que la base y viaja con ella. Se
acumula entre pasadas. La pantalla, la línea de comandos y el resumen
muestran solo fila, campo y conteos, nunca valores.

La hoja de datos queda siempre primera. El validador lee la primera hoja y el
escritor `.dbf` lee solo la hoja de datos, así que **la bitácora no llega al
`.dbf` de entrega**. Un test lo verifica.

## Alternativas descartadas

- **El periodo como estado persistente en el servidor**, con versiones de cada
  base y bitácora en una base de datos. Es la versión completa de esta idea,
  pero obliga a guardar datos de pacientes en el servidor. Esta versión cierra
  el ciclo sin guardar nada: el estado viaja en el propio consolidado.
- **Bitácora sin valores**, con solo fila y campo. Es más segura, pero no
  responde la pregunta que motiva la bitácora: qué decía antes.
- **Ubicar filas por clave en vez de por número de fila.** No hay una clave
  estable en estos datos: la historia clínica y el documento pueden ser
  justamente lo que se corrige.

## Consecuencias

- El ciclo validar → devolver → corregir → reincorporar → revalidar se hace
  sin editar celdas a mano.
- Si el `.xlsx` reincorporado se entrega a otro destinatario, la hoja
  `Bitacora` debe retirarse antes, igual que hoy la hoja `Validacion`. La
  página de resultado lo advierte.

## Cómo se verifica

`tests/test_reincorporacion.py`: `test_aplica_solo_las_celdas_corregidas_en_su_fila`,
`test_los_ajustes_del_validador_no_se_registran_como_correcciones`,
`test_fila_de_otro_establecimiento_se_rechaza`,
`test_cambio_de_identidad_se_aplica_y_queda_marcado`,
`test_archivo_de_otro_consolidado_no_se_aplica_sin_confirmar`,
`test_base_completa_reemplaza_las_filas_del_establecimiento`,
`test_la_bitacora_se_acumula_entre_pasadas`,
`test_el_dbf_de_entrega_no_lleva_la_bitacora`,
`test_el_resumen_no_contiene_valores`.
