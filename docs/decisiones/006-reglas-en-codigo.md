# 006 — Reglas en el código, no en YAML

**Estado:** vigente · **Código:** `validador_seem/core.py`

## Contexto

Las reglas de validación son de tres tipos y corren en un orden fijo:
**ajustes** (modifican la base), **correcciones de formato** (afectan a todo
el archivo) y **correcciones de registro** (marcan la fila). Antes de todas
corre la compuerta estructural, que opera sobre el archivo y no sobre los
datos.

Un diseño declarativo, con las reglas en un archivo YAML cargado al arrancar,
es atractivo: separa datos de lógica, permite cambiar una regla sin tocar
código y es un patrón conocido en herramientas de calidad de datos. Se evaluó
para este proyecto.

## Decisión

**Las reglas y el diccionario van en el código.** No se cargan archivos
externos en tiempo de ejecución.

## Por qué

- **Las reglas reales cruzan campos y dependen unas de otras.** Un diagnóstico
  de parto (O80–O84) exige edad entre 10 y 50 años **y** tipo de edad en años.
  El tiempo de observación se recalcula a partir de dos fechas. Los registros
  con prioridad 0 se eliminan **antes** que cualquier otra regla, para que no
  cuenten en ningún total. En YAML, todo eso requiere inventar un pequeño
  lenguaje de expresiones: termina siendo código, pero sin tipos, sin
  depurador y sin un test por regla.
- **El orden del pipeline es un invariante.** En un archivo de configuración
  pasa a ser un dato que cualquiera puede editar.
- **Trazabilidad.** Una regla es una función, un test y un commit. Su
  historia está en el control de versiones, junto al cambio que la motivó.
- **La numeración no es equivalente entre tramas.** El mismo código de regla
  apunta a reglas distintas en egresos y en emergencias, a veces con criterios
  opuestos: la UPS *no* debe empezar con 23 en egresos y *sí* en emergencias.
  Un archivo común de reglas invita justamente a esa confusión.

## Lo que sí conviene declarar

La parte descriptiva de cada regla (código, nombre, tipo, mensaje y
justificación clínica) puede vivir junto a la regla en Python, y el catálogo
en Excel o Markdown se **genera desde el código**. Así hay un solo origen de
verdad y el catálogo no se desincroniza. Está pendiente (ver *Limitaciones* en
el README).

## Relacionada

El validador asume nombres de columna parecidos por similitud de texto, con
umbral 0,85. Es peligroso: la similitud entre campos **distintos** del propio
diccionario llega a 0,941 (`DOC_IDEN` ↔ `ADOC_IDEN`). La decisión, coherente
con esta, es reemplazar ese umbral por un **catálogo de alias en el código**.
Está pendiente porque el catálogo necesita las variantes reales de nombres
que envían los establecimientos.

## Consecuencias

- Cambiar una regla requiere un commit y pasar los tests. Es intencional.
- Un usuario no técnico no puede editar reglas. En este contexto, las reglas
  las define el equipo clínico y las implementa una persona.
