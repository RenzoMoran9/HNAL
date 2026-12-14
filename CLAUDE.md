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
- **Sé también mi analista.** Antes de entregar un documento, revisa los datos
  y avísame de lo que no cuadra: cantidades distintas a la validación, precios
  muy lejos del histórico (`web/siga.json`), RUC mal escritos, postores que no
  cumplen, fechas o plazos raros, datos que faltan. No lo corrijas en silencio:
  dime qué viste y de dónde salió.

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
  .xlsx y dile qué dato no estaba en las cotizaciones.
- **SI / NO del comparativo** (filas «cumple con los RTM» y «se tomó en cuenta
  para el valor referencial»): el NO **no** es por no ganar, es porque el postor
  **no cumple**. Sale del **Cuadro de Validación** firmado (la columna SI/NO que
  marca el área usuaria) o de un **memo posterior de Farmacia** que diga que no
  cumple. Siempre pide el Cuadro de Validación antes de armar el comparativo; si
  no lo tienes, no inventes el SI/NO: déjalo en blanco y avísale. Cumple → `SI`
  en ambas; no cumple → `NO` en ambas. El **ganador va con todo en SI** (y nunca
  puede ser uno que no cumple).
- **Siempre que aparezcan empresas** (cotizaciones, validación, comparativo,
  carta), revisa en el OECE si pueden contratar con el Estado:
  `curl -s https://eap.oece.gob.pe/perfilprov-bus/1.0/ficha/<RUC>` (JSON del
  Buscador de Proveedores). Mira `esHabilitado`, `esAptoContratar`,
  `lscIdTipRegVig` (1 = RNP bienes, 2 = servicios), la sección de sanciones y
  el número de penalidades. Si alguna está sancionada, inhabilitada, sin RNP
  vigente o no apta, avísalo antes de entregar nada. Si la consulta falla, dilo:
  no des por hecho que están limpias.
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
