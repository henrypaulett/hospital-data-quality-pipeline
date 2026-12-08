# 008 — Privacidad desde el diseño

**Estado:** vigente · **Código:** `web/app.py`, `validador_seem/sintetico.py`,
`scripts/hooks/pre-commit`

## Contexto

La herramienta original procesa datos personales de salud: nombres,
documentos, direcciones y diagnósticos. En Perú son **datos sensibles** bajo
la Ley N° 29733, con el régimen más estricto. Este repositorio es una versión
pública de ese trabajo, así que tiene que poder demostrarse, probarse y
desplegarse sin que exista ningún camino por el que un dato real llegue al
código, al historial o a un servidor.

## Decisión

**Datos**
- Todo corre sobre **datos sintéticos** que se generan al vuelo
  (`sintetico.py`). Nombres, documentos y diagnósticos son ficticios.
- Los establecimientos son **ficticios**: CMI 1–6 y Hospital A–E, con códigos
  inventados del rango `00990000NN`. Se conserva la estructura real (6 + 5, un
  centro que solo envía emergencias) porque la lógica de cortes por
  destinatario depende de ella. Un test verifica que el generador solo use
  esos códigos.

**Procesamiento**
- **Sin red.** El conversor y el validador no hacen ninguna llamada externa.
- **Nada se conserva.** Cada archivo subido se borra apenas termina el
  procesamiento; cada salida se borra al descargarla; lo que nadie descarga se
  purga a los 30 minutos.
- **Nombres únicos en el servidor.** Dos personas que procesan el mismo
  periodo a la vez no pueden descargarse el resultado de la otra.
- **Los reportes nunca contienen valores de celdas:** solo nombres de campo,
  tipos, longitudes y conteos, así que se pueden imprimir y compartir. El
  volcado hexadecimal de la web muestra cabecera y descriptores, no registros.

**Repositorio**
- `.gitignore` excluye todo formato de datos (`.dbf`, `.xlsx`, `.csv`…).
- Un hook de pre-commit bloquea esos formatos, archivos de más de 2 MB,
  secretos, y **cualquier término de una lista local** (nombres y códigos
  reales). La lista vive **fuera** del repositorio: si estuviera adentro,
  publicaría exactamente lo que intenta evitar. Cuando el hook bloquea, no
  imprime el término, por si la salida termina en un registro compartido.

## Consecuencias

- La demo pública puede activarse con `DEMO=1`, que muestra un aviso para no
  subir datos reales.
- Las cifras de los documentos de decisión (registros, bytes) son agregados
  sin información de pacientes.

## Cómo se verifica

`tests/test_web_convertir.py`: `test_reporte_no_contiene_valores_de_celdas`
(en ambos sentidos), `test_lectura_entrega_xlsx_y_la_descarga_lo_borra`,
`test_procesar_usa_nombres_unicos_en_el_servidor`,
`test_se_purga_lo_que_supera_el_tiempo_de_vida`.
`tests/test_reglas.py`: `test_generador_solo_usa_establecimientos_del_registro_ficticio`.
