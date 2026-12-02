// Genera el Memo de Validación (.docx) con el mismo generador de la app.
//   node herramientas/memo_auto.js docs/index.html datos.json salida.docx
// Forma del JSON: herramientas/memo_ejemplo.json ("campos" = ids del formulario del memo).
const { chromium } = require('playwright');
const fs = require('fs');
const [,, html, json, out] = process.argv;
const d = JSON.parse(fs.readFileSync(json,'utf8'));
(async()=>{
  const b = await chromium.launch(); const ctx = await b.newContext({acceptDownloads:true}); const p = await ctx.newPage();
  const errs=[]; p.on('pageerror',e=>errs.push(e.message));
  p.on('dialog', dl=>dl.accept());
  await p.goto('file://'+require('path').resolve(html)); await p.waitForFunction(()=>typeof entrar==='function');
  await p.evaluate(()=>entrar('memo')); await p.waitForTimeout(800);
  await p.evaluate(d=>{
    const set=(id,v)=>{ const el=document.getElementById(id); el.value=v; el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); };
    for (const [k,v] of Object.entries(d.campos)) set(k,v);
    memoFilas = d.filas.map(f=>Object.assign({obs:'NINGUNA OBSERVACION'}, f));
    if (typeof renderMemoFilas==='function') renderMemoFilas();
  }, d);
  await p.evaluate(()=>document.getElementById('form-memo').requestSubmit());
  await p.waitForTimeout(500);
  const resumen = await p.evaluate(()=>document.getElementById('pv-body').innerText);
  const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#pv-ok')]);
  await dl.saveAs(out);
  console.log(resumen); console.log('ERR', errs, 'MSG', await p.evaluate(()=>document.getElementById('msg-memo').textContent));
  await b.close();
})();
