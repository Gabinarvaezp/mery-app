/* Uniformes Mery Calderón · conexión de la app con esta hoja de Google.
   Pegue este código en Extensiones > Apps Script, guarde e implemente como "Aplicación web". */
const DATOS = '_datos';
const ORDEN = ['Resumen','Pedidos','Pendientes','Prendas','Pagos','Inventario','Precios'];

function hoja_(n) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }

function leer_() {
  const sh = hoja_(DATOS);
  if (!sh.isSheetHidden()) sh.hideSheet();
  const v = sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues() : [];
  const out = { pedidos: [], stock: null, catalogo: null };
  v.forEach(r => {
    const k = String(r[0] || ''); if (!k) return;
    try {
      const o = JSON.parse(r.slice(1).join(''));
      if (k.indexOf('p:') === 0) out.pedidos.push(o);
      else if (k === 'stock') out.stock = o;
      else if (k === 'catalogo') out.catalogo = o;
    } catch (e) {}
  });
  return out;
}

function fila_(sh, k) {
  const n = sh.getLastRow(); if (!n) return 0;
  const ks = sh.getRange(1, 1, n, 1).getValues();
  for (let i = 0; i < n; i++) if (String(ks[i][0]) === k) return i + 1;
  return 0;
}

function poner_(k, v) {
  const sh = hoja_(DATOS); const j = JSON.stringify(v); const partes = [];
  for (let i = 0; i < j.length; i += 40000) partes.push(j.slice(i, i + 40000));
  const r = fila_(sh, k) || sh.getLastRow() + 1;
  if (sh.getLastColumn() > 1) sh.getRange(r, 2, 1, sh.getLastColumn() - 1).clearContent();
  sh.getRange(r, 1, 1, partes.length + 1).setValues([[k].concat(partes)]);
}

function quitar_(k) { const sh = hoja_(DATOS); const r = fila_(sh, k); if (r) sh.deleteRow(r); }

function tablas_(t) {
  const ss = SpreadsheetApp.getActive();
  ORDEN.forEach((nombre, i) => {
    const filas = t[nombre]; if (!filas || !filas.length) return;
    const w = Math.max.apply(null, filas.map(f => f.length));
    const vals = filas.map(f => { const x = f.map(c => c == null ? '' : c); while (x.length < w) x.push(''); return x; });
    let sh = ss.getSheetByName(nombre); const nueva = !sh;
    if (nueva) sh = ss.insertSheet(nombre, i);
    sh.clearContents();
    sh.getRange(1, 1, vals.length, w).setValues(vals);
    if (nueva) {
      sh.getRange(1, 1, 1, w).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#14254A');
      sh.setFrozenRows(1); sh.setTabColor('#C8102E');
    }
  });
  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && h1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(h1);
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  const d = leer_(); d.ok = true; d.url = SpreadsheetApp.getActive().getUrl(); return json_(d);
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    (b.ops || [b]).forEach(op => {
      if (op.op === 'put') poner_(op.k, op.v);
      else if (op.op === 'del') quitar_(op.k);
      else if (op.op === 'tablas') tablas_(op.v || {});
    });
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}
