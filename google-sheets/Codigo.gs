/* Uniformes Mery Calderón · conexión de la app con esta hoja de Google.
   Pegue este código en Extensiones > Apps Script, guarde e implemente como "Aplicación web". */
const DATOS = '_datos';
const ORDEN = ['Resumen','Pedidos','Pendientes','Prendas','Pagos','Inventario','Precios'];

function hoja_(n) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }

function leer_() {
  const sh = hoja_(DATOS);
  if (!sh.isSheetHidden()) sh.hideSheet();
  const v = sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues() : [];
  const out = { pedidos: [], borradores: [], stock: null, catalogo: null };
  v.forEach(r => {
    const k = String(r[0] || ''); if (!k) return;
    try {
      const o = JSON.parse(r.slice(1).join(''));
      if (k.indexOf('p:') === 0) out.pedidos.push(o);
      else if (k.indexOf('b:') === 0) out.borradores.push(o);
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

/* ---- Lectura de recibos con Gemini (opcional) ---- */
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function carpeta_() {
  const n = 'Recibos Uniformes Mery Calderón'; const it = DriveApp.getFoldersByName(n);
  return it.hasNext() ? it.next() : DriveApp.createFolder(n);
}
function leerIA_(b) {
  let foto = '';
  try { foto = carpeta_().createFile(Utilities.newBlob(Utilities.base64Decode(b.img), 'image/jpeg', (b.nombre || 'recibo') + '.jpg')).getId(); } catch (e) {}
  const key = prop_('GEMINI_KEY');
  if (!key) return { ok: false, foto: foto, error: 'sin_clave' };
  const modelo = prop_('GEMINI_MODEL') || 'gemini-flash-latest';
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: [{ text: b.prompt }, { inline_data: { mime_type: 'image/jpeg', data: b.img } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 } })
  });
  const code = res.getResponseCode(); let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (e) {}
  if (code !== 200) return { ok: false, foto: foto, error: code === 429 ? 'limite' : ((j.error && j.error.message) || ('error ' + code)) };
  try {
    const t = j.candidates[0].content.parts.map(p => p.text || '').join('');
    return { ok: true, foto: foto, datos: JSON.parse(t.replace(/^```(json)?|```$/g, '').trim()) };
  } catch (e) { return { ok: false, foto: foto, error: 'ilegible' }; }
}
function foto_(id) {
  try { const f = DriveApp.getFileById(id); return { ok: true, data: Utilities.base64Encode(f.getBlob().getBytes()) }; }
  catch (e) { return { ok: false }; }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  if (e && e.parameter && e.parameter.foto) return json_(foto_(e.parameter.foto));
  const d = leer_(); d.ok = true; d.url = SpreadsheetApp.getActive().getUrl(); d.ia = !!prop_('GEMINI_KEY'); return json_(d);
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'json' }); }
  if (b.op === 'leer') return json_(leerIA_(b));
  if (b.op === 'clave') { PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', String(b.v || '').trim()); return json_({ ok: true, ia: !!b.v }); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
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
