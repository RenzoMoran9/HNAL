# Generador de Formatos

App de una sola página que autocompleta los documentos de contratación del
área de Logística.

La interfaz **no lleva marca de la entidad** (sin logo, sin nombre del
hospital): eso va solo dentro de los documentos que genera, que sí llevan su
membrete oficial. Al tocar la portada, la barra lateral o los textos de ayuda,
mantenerla neutral.

## Cómo responderme

- **Sé conciso.** Ve al grano, sin resúmenes largos ni repetir lo que ya dije.
- Nada de tablas ni listas de "lo que verifiqué" salvo que las pida.
- Si el cambio salió bien, dilo en una o dos líneas. Si algo falló o quedó
  incompleto, eso sí explícamelo.
- Escríbeme en español.

## Cómo trabajar en este repo

- Se edita `web/shell.html`; **nunca** `docs/index.html`, que se genera.
- Después de cualquier cambio: `python web/build_html.py`.
- Si cambia una plantilla Word: `python web/make_memo_template.py`,
  `make_nota_template.py` o `make_carta_template.py`, y luego el build.
- El acta de validación de **alimentos** sale de `plantilla/ACTA_ALIMENTOS_EJEMPLO.xlsx`
  (el acta real): `python web/make_alimentos_template.py` la limpia y deja
  `plantilla/ACTA_VALIDACION_ALIMENTOS.xlsx`; luego el build.
- `python web/aplicar_titulos.py <memos.docx>` saca los grados profesionales
  (Dr., Ing., Q.F.) de documentos ya emitidos y los guarda en
  `web/directorio.json`.
- Cuando salga el "REPORTE DE OC" de un año nuevo: se deja el .xlsx en `datos/`
  y se corre `python web/make_siga.py`, que rehace `web/siga.json`. El usuario
  también puede cargar reportes nuevos desde la pantalla *Buscar*: la app los
  lee en el navegador y los guarda ahí (IndexedDB, store `siga`), y esa copia
  manda mientras sea igual o más nueva que la que trae la app.
- **Comparativo desde el chat:** si el usuario adjunta cotizaciones (PDF, Excel,
  foto) o su Cuadro de Validación, saca los datos a un JSON con la forma de
  `herramientas/comparativo_ejemplo.json` y corre
  `node herramientas/comparativo_auto.js datos.json salida.xlsx` (usa el mismo
  generador de `docs/index.html`; ganador por defecto = menor total). Mándale el
  .xlsx y dile qué dato no estaba en las cotizaciones. El mismo script arma el
  **Cuadro de Validación** si el JSON trae `"documento": "validacion"` (forma:
  `herramientas/validacion_ejemplo.json`).
- **Cuadro de Validación ⇒ siempre con su Memo.** Cuando el usuario pida un
  cuadro de validación, entrégale también el Memo de Validación (Word) de esos
  mismos postores con su RUC: `node herramientas/memo_auto.js docs/index.html
  memo.json salida.docx` (forma: `herramientas/memo_ejemplo.json`). Solo para la
  validación; el comparativo, la nota, etc. van sueltos.
- **CCP de medicamentos** (cuadro comparativo de Farmacia, modelo
  `plantilla/CCP_MEDICAMENTOS_MODELO.xlsx`): JSON con la forma de
  `herramientas/ccp_medicamentos_ejemplo.json` y
  `python herramientas/ccp_medicamentos.py datos.json salida.xlsx`. Los SI del
  pie quedan en SI para todos (así lo pide el usuario); V.E. = la cotización más
  baja de cada ítem.
- Commit y push a la rama `claude/excel-validation-model-ogwy3i`.

## Estructura

- `web/shell.html` — toda la app (HTML + CSS + JS en un archivo).
- `web/build_html.py` — incrusta ExcelJS, docxtemplater, las plantillas en
  base64, el directorio y las fuentes → `docs/index.html` (GitHub Pages).
- `plantilla/` — los .xlsx y .docx oficiales que se rellenan.
- `web/directorio.json` — 151 personas con su área y su grado.
- `datos/` — los "REPORTE DE OC" bajados del SIGA (una fila por ítem comprado).
- `web/siga.json` — catálogo armado con esos reportes: 4100 ítems con su código
  SIGA, su nombre oficial, su unidad y el precio de cada compra.

## Documentos que genera

Validación (Excel; en alimentos, el Acta de Validación) → Memo (Word) → Comparativo (Excel) → Nota Informativa
(Word). Aparte: Carta al proveedor (Word), para pedir adelanto por urgencia.
