#!/usr/bin/env node
// Genera el Cuadro Comparativo (.xlsx) sin abrir la app, a partir de un JSON.
// Usa EL MISMO generador que la app (docs/index.html), así que el Excel sale
// idéntico al que descargarías desde la pantalla Comparativo.
//
//   node herramientas/comparativo_auto.js datos.json [salida.xlsx]
//
// El JSON tiene la misma forma que arma el formulario (ver
// herramientas/comparativo_ejemplo.json). Extras:
//   "ganador": número (0 = primer postor) o "menor" (por defecto): el postor
//              con el menor precio total entre los que cotizaron todos los ítems
//              y no tienen "cumple_rtm": "NO" (el NO sale de la validación).
//   "fecha":   si falta, la de hoy.
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const [, , entrada, salidaArg] = process.argv;
if (!entrada) {
  console.error('Uso: node herramientas/comparativo_auto.js datos.json [salida.xlsx]');
  process.exit(1);
}
const datos = JSON.parse(fs.readFileSync(entrada, 'utf8'));
const html = path.resolve(__dirname, '..', 'docs', 'index.html');

const num = v => { const n = Number(String(v == null ? '' : v).replace(/[^\d.,-]/g, '').replace(',', '.')); return isFinite(n) ? n : NaN; };

// ganador = menor total (solo postores que cotizaron todos los ítems)
function menorTotal(d) {
  let mejor = -1, min = Infinity;
  (d.postores || []).forEach((p, i) => {
    if (String(p.cumple_rtm || '').trim().toUpperCase() === 'NO') return;
    let tot = 0, ok = true;
    (d.items || []).forEach(it => {
      const pu = num((it.precios || [])[i]), q = num(it.cantidad) || 0;
      if (!(pu > 0)) ok = false; else tot += pu * q;
    });
    if (ok && tot < min) { min = tot; mejor = i; }
  });
  return mejor < 0 ? 0 : mejor;
}
if (datos.ganador == null || datos.ganador === 'menor') datos.ganador = menorTotal(datos);
if (!datos.fecha) {
  const h = new Date();
  datos.fecha = h.getFullYear() + '-' + String(h.getMonth() + 1).padStart(2, '0') + '-' + String(h.getDate()).padStart(2, '0');
}

(async () => {
  const browser = await chromium.launch();
  try {
    const page = await browser.newPage();
    await page.goto('file://' + html);
    await page.waitForFunction(() => typeof generarCuadroComparativo === 'function');
    const b64 = await page.evaluate(async d => {
      const buf = await generarCuadroComparativo(d);
      let s = ''; const u = new Uint8Array(buf);
      for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
      return btoa(s);
    }, datos);
    const abrev = String(datos.denominacion || 'CUADRO').toUpperCase()
      .normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 40);
    const salida = salidaArg || ('CUADRO_COMPARATIVO_' + abrev + '.xlsx');
    fs.writeFileSync(salida, Buffer.from(b64, 'base64'));
    const g = datos.postores[datos.ganador] || {};
    console.log('OK ' + salida + ' · ganador: ' + (g.nombre || '—'));
    if (String(g.cumple_rtm || '').trim().toUpperCase() === 'NO')
      console.log('OJO: el ganador figura como que NO cumple; en el Excel sale con SI.');
    const sinDato = datos.postores.filter((p, i) => i !== datos.ganador && !String(p.cumple_rtm || '').trim());
    if (sinDato.length) console.log('Falta el SI/NO (cumple) de: ' + sinDato.map(p => p.nombre).join(', ') + ' — sácalo del Cuadro de Validación.');
  } finally {
    await browser.close();
  }
})().catch(e => { console.error('ERROR: ' + e.message); process.exit(1); });
