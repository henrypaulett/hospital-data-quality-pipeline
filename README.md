# hospital-data-quality-pipeline

Calidad de datos para las bases mensuales de egresos y emergencias
hospitalarias del sistema SEEM (Perú): conversor `.dbf` propio, validador de
reglas, devolución de observaciones por establecimiento y reincorporación de
correcciones con bitácora, con interfaz web local.

[![tests](https://github.com/henrypaulett/hospital-data-quality-pipeline/actions/workflows/tests.yml/badge.svg)](https://github.com/henrypaulett/hospital-data-quality-pipeline/actions/workflows/tests.yml)
&nbsp;Python 3.10–3.13 · Solo datos sintéticos · Todos los derechos reservados

<img src="docs/img/demo.gif" alt="Recorrido de 30 segundos: se genera una base sintética, se escribe el .dbf con round-trip verificado y se valida con devolución por establecimiento" width="600">

---

## Summary (English)

Every month, eleven healthcare facilities send their hospital discharge and
emergency records to a regional office, which validates them and delivers
them to three recipients, one of them the Ministry of Health in dBASE `.dbf`
format. This repository is my own implementation of tooling for that
process, built and tested on synthetic data only.

- **Native `.dbf` reader and writer.** No third-party parser and no external
  converter. Each file gets its own codepage detection (cp850 vs cp1252),
  because almost no source system declares it and the same facility can use
  both.
- **Round-trip verification that refuses to deliver.** Every `.dbf` written
  is re-read and compared cell by cell. If it does not match, the file is
  deleted. A spec-derived offset check and a reviewed reference dump cover
  the blind spot of a symmetric reader/writer bug.
- **No silent truncation.** An identifier that does not fit is written empty,
  with a record of it: a truncated ID is a valid ID pointing to someone else.
- **A documented design correction.** A detection rule that looked airtight
  flagged a healthy file as corrupt and was replaced by a statistical criterion.
- **Rule-based validator** with per-facility return packages, so each
  facility receives only its own flagged rows, and a **reintegration step**
  that applies their corrections cell by cell, with an audit log of every
  change, then re-validates.

Measured on synthetic data (2-vCPU VM): a 30,000-row file is written to `.dbf`
(15.5 MB) with full cell-by-cell round-trip verification in about 15 s, and
validated with per-facility return packages in about 27 s.

Flask web UI, CLI, 105 tests, CI on Python 3.10–3.13. Design decisions are
written up in [`docs/decisiones/`](docs/decisiones/) (Spanish).

**Try it:** `pip install -r requirements.txt && python run.py`, open
http://127.0.0.1:5000/convertir and click *Generar ejemplo sintético*.

---

## El problema

Cada mes, 11 establecimientos de salud (6 centros materno infantiles y 5
hospitales) envían sus bases de egresos y emergencias. Antes de entregarlas
hay que validarlas y consolidarlas para tres destinatarios, cada uno con su
propio corte, formato y plazo. Uno de ellos, el Ministerio de Salud, recibe
un `.dbf`.

Lo difícil no es aplicar reglas. Es que los datos llegan de sistemas
distintos, que nadie declara cómo codificaron el texto, que el formato de
entrega no admite valores que no caben y los trunca sin avisar, y que el
artefacto final, el `.dbf`, era el único paso del proceso que nadie
verificaba.

## Qué hace

**Convertir `.dbf` ↔ `.xlsx`.** Lee cualquier `.dbf` de los que envían los
establecimientos (dBASE III, Visual FoxPro, relleno nulo, campos DateTime) y
escribe el `.dbf` de entrega. Muestra un reporte que nunca contiene valores
de celdas, y entrega el archivo solo si pasa la verificación round-trip.

<img src="docs/img/conversor.png" alt="Resultado de una conversión .xlsx a .dbf con round-trip verificado" width="560">

**Validar.** Aplica las reglas de la trama en un orden fijo (ajustes,
correcciones de formato, correcciones de registro) y devuelve el Excel con
cada fila marcada y una hoja de resumen. Si la entrada es un `.dbf`, muestra
también lo que encontró la lectura.

**Devolver.** Arma un `.zip` con un `.xlsx` por establecimiento con registros
observados: la fila completa, sus observaciones y el número de fila de
origen, listo para enviar a quien debe corregirlo.

**Reincorporar.** Aplica lo que devuelve cada establecimiento (la devolución
corregida o su base completa) sobre el consolidado: solo las celdas que
cambiaron, con controles para no corregir la fila o el archivo equivocados.
Cada cambio queda en una hoja **Bitacora** con el valor anterior y el nuevo, y
la base se revalida al terminar.

<img src="docs/img/validador.png" alt="Resultado del validador con la devolución por establecimiento y la lectura del .dbf" width="560">

## Probarlo en dos minutos

Requiere Python 3.10 o superior.

```bash
git clone https://github.com/henrypaulett/hospital-data-quality-pipeline.git
cd hospital-data-quality-pipeline
python -m venv .venv
# Windows (PowerShell): .\.venv\Scripts\Activate.ps1
# Linux / macOS:        source .venv/bin/activate
pip install -r requirements.txt
python run.py
```

Abre http://127.0.0.1:5000/convertir y haz clic en **Generar ejemplo
sintético**: arma una base ficticia, la escribe a `.dbf` y muestra el reporte.
Descarga ese `.dbf` y súbelo de nuevo para probar la lectura, o llévalo a la
página **Validar**.

Desde la línea de comandos:

```bash
python -m validador_seem.sintetico --tipo emergencias --periodo 202507 --filas 500 --salida demo.xlsx
python -m validador_seem.dbf escribir demo.xlsx          # .xlsx -> .dbf, con round-trip
python -m validador_seem.dbf leer demo.dbf               # .dbf -> .xlsx, con reporte
python -m validador_seem.dbf volcado demo.dbf            # volcado hexadecimal anotado
python cli.py --tipo emergencias --periodo 202507 --input demo.dbf --devolucion
python -m validador_seem.reincorporacion --tipo emergencias --periodo 202507 \
    --consolidado consolidado.xlsx --correccion hospital_b_corregido.xlsx --origen "correo"
```

## Rendimiento

Medido con el generador sintético en una máquina virtual de 2 núcleos, sobre una
base de emergencias de 30.000 registros (semilla 42):

| Paso | Resultado |
|---|---|
| Escribir el `.dbf` de entrega, con verificación round-trip celda por celda | 15,5 MB en ~15 s |
| Validar la base y armar la devolución por establecimiento | ~27 s |

Para reproducirlo:

```bash
python -m validador_seem.sintetico --tipo emergencias --periodo 202507 --filas 30000 --salida bench.xlsx
python -m validador_seem.dbf escribir bench.xlsx
python cli.py --tipo emergencias --periodo 202507 --input bench.dbf --devolucion
```

## Decisiones de ingeniería

Cada decisión tiene su documento en [`docs/decisiones/`](docs/decisiones/),
con el contexto, las alternativas descartadas y los tests que la verifican.

- **[001 — Lector y escritor `.dbf` propios.](docs/decisiones/001-lector-escritor-propios.md)**
  El proceso dependía de un conversor web externo que perdía registros sin
  avisar y obligaba a subir datos de salud a terceros. Las bibliotecas
  disponibles ocultan la cabecera, que es donde estaban los errores reales.
  `dbfread` quedó, pero solo como oráculo independiente en los tests.
- **[002 — Página de códigos detectada por archivo.](docs/decisiones/002-pagina-de-codigos-por-archivo.md)**
  Casi ningún sistema de origen la declara, y un mismo establecimiento puede
  usar cp1252 en una trama y cp850 en la otra, según el módulo que exporta.
  Nunca `latin-1` y nunca reemplazo silencioso.
- **[003 — Round-trip obligatorio.](docs/decisiones/003-round-trip-obligatorio.md)**
  El `.dbf` escrito se relee y se compara celda por celda; si no coincide, se
  borra. Para su punto ciego, un error simétrico de escritor y lector, hay un
  control calculado desde la especificación y una referencia revisada a mano.
  Probado con un defecto introducido a propósito: el round-trip lo aprobó y
  los dos controles lo rechazaron.
- **[004 — No truncar en silencio.](docs/decisiones/004-no-truncar-en-silencio.md)**
  En un formato de ancho fijo, un valor que no cabe no da error: da un valor
  equivocado. Los identificadores y los números que no caben se escriben
  vacíos, con constancia.
- **[005 — De una regla sintáctica a un criterio estadístico.](docs/decisiones/005-regla-sintactica-a-criterio-estadistico.md)**
  Una regla de detección de encoding mixto que "no podía fallar" marcaba como
  grave una base sana por un solo byte. Se reemplazó por
  un criterio estadístico: la tasa de caracteres que ninguna página explica.
- **[006 — Reglas en el código, no en YAML.](docs/decisiones/006-reglas-en-codigo.md)**
  Las reglas cruzan campos y dependen del orden; en YAML habría que inventar
  un lenguaje de expresiones. Una regla es una función, un test y un commit.
- **[007 — Una sola fuente de verdad.](docs/decisiones/007-una-sola-fuente-de-verdad.md)**
  El validador tenía su propio lector, que decodificaba `Ñ` como `Ð` sin
  avisar, y su propio esquema, con encabezados en desacuerdo con el
  diccionario oficial. Ahora hay un solo lector y un solo esquema.
- **[008 — Privacidad desde el diseño.](docs/decisiones/008-privacidad-desde-el-diseno.md)**
  Datos y establecimientos ficticios, sin red, nada se conserva en el
  servidor, reportes sin valores, y un hook que bloquea términos reales desde
  una lista que vive fuera del repositorio.
- **[009 — Reincorporar correcciones con bitácora.](docs/decisiones/009-reincorporacion-con-bitacora.md)**
  La corrección se compara contra el valor ajustado que recibió el
  establecimiento, para que los ajustes automáticos no se registren como
  correcciones suyas. La bitácora, con valores anteriores, vive dentro del
  consolidado: tiene su misma sensibilidad y nunca llega al `.dbf`.

## Arquitectura

```mermaid
flowchart LR
    E[".dbf / .xlsx<br/>de los establecimientos"] --> L["dbf.py<br/>lector propio<br/>página de códigos por archivo"]
    L --> V["core.py<br/>reglas de validación"]
    V --> S["Excel marcado<br/>+ hoja de resumen"]
    V --> D["devolucion.py<br/>un .xlsx por establecimiento"]
    D -.->|el establecimiento corrige| C["reincorporacion.py<br/>celdas corregidas + bitácora"]
    C -.->|revalida| V
    X[".xlsx consolidado"] --> W["dbf.py<br/>escritor dBASE III cp850"]
    W --> R{"round-trip<br/>celda por celda"}
    R -->|coincide| O[".dbf de entrega"]
    R -->|no coincide| B["se borra:<br/>no se entrega"]
```

```
validador_seem/
├── dbf.py          diccionario de trama, lector y escritor .dbf, round-trip, volcado
├── core.py         reglas de validación y salida Excel; lee .dbf con dbf.py
├── devolucion.py   .zip con un .xlsx de observados por establecimiento
├── reincorporacion.py  correcciones al consolidado, con bitácora y revalidación
└── sintetico.py    generador de bases ficticias con errores sembrados
web/                interfaz Flask: Validar, Convertir .dbf y Reincorporar
cli.py              validador por línea de comandos
run.py              servidor local
tests/              105 tests; tests/referencia/ guarda el .dbf de referencia
docs/decisiones/    documentos de decisión
```

`dbf.py` no importa nada del resto del paquete: es la única fuente de verdad
del esquema, y el validador, la web y la devolución dependen de él, nunca al
revés.

## Tests

```bash
pip install -r requirements-dev.txt
pytest -v
```

105 tests, todos sobre datos sintéticos. Cubren:

- **el lector:** las dos páginas de códigos, con y sin declaración; el
  encoding mixto real y el falso; relleno nulo; Visual FoxPro; cabeceras
  incoherentes; UTF-16; y contraste con `dbfread` como oráculo;
- **el escritor:** normalización, identificadores que no caben, round-trip
  que detecta un byte alterado y que borra el archivo si falla, e ida y vuelta
  idéntica byte a byte;
- **el archivo de referencia:** offsets calculados desde el diccionario y
  comparación contra el volcado revisado;
- **la reincorporación:** el ciclo completo validar → devolver → corregir →
  reincorporar, cada control, la bitácora acumulada y que la bitácora no
  llegue al `.dbf`;
- **las reglas, la devolución y la web**, incluido el ciclo de vida de los
  archivos y que ningún reporte contenga valores de celdas.

La integración continua corre la suite en Python 3.10, 3.11, 3.12 y 3.13.
`requirements-dev.txt` agrega `pytest` y `dbfread`; la herramienta en sí solo
necesita Flask y openpyxl.

## Limitaciones conocidas

- **Nombres de columna por similitud.** El validador todavía asume columnas
  con nombres parecidos con un umbral de 0,85, por debajo de la similitud
  entre campos distintos del diccionario (0,941). La decisión es
  reemplazarlo por un catálogo de alias en el código ([006](docs/decisiones/006-reglas-en-codigo.md));
  falta armar el catálogo.
- **Compuerta estructural sobre `.xlsx`.** Las verificaciones estructurales
  (longitudes, tipos, truncamiento en origen) corren al leer un `.dbf`; sobre
  un `.xlsx` de entrada no corren.
- **Catálogo de reglas generado desde el código.** La justificación clínica de
  cada regla no está escrita junto a la regla, y el catálogo no se genera
  automáticamente.
- **Manifiesto de entrega.** No se registra qué se entregó, a quién, cuándo y
  con qué hash.

## Cómo se construyó

El diseño, las decisiones de dominio y la validación de cada entrega son míos;
salen de haber operado este proceso mes a mes. La implementación
fue asistida por IA (Claude) y se incorporó por partes, cada una
revisada y aprobada mediante un pull request. El historial de commits lo
refleja.

## Autor

**Henry Paulett** · [LinkedIn](https://www.linkedin.com/in/henrypaulett/)

## Licencia

Todos los derechos reservados. El código se publica para lectura y evaluación
como muestra de trabajo; ver [`LICENSE`](LICENSE).
