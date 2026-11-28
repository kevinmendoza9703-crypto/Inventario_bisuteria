/**
 * Bella Donna · Sincronización de inventario entre celulares
 * ----------------------------------------------------------
 * 1. Crea una hoja de cálculo de Google (por ejemplo "Bella Donna Inventario").
 * 2. Extensiones > Apps Script. Borra lo que haya y pega TODO este archivo.
 * 3. Cambia la CLAVE de abajo por una tuya (la misma que pondrás en la app).
 * 4. Implementar > Nueva implementación > Tipo: Aplicación web.
 *      Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier persona
 *    Autoriza los permisos y copia la URL que termina en /exec.
 * 5. En la app: Excel > Sincronizar entre celulares > pega la URL y la clave.
 *
 * Hojas que se crean solas:
 *   Datos       → base de la sincronización (no la edites a mano)
 *   Productos   → vista legible del inventario (se actualiza en cada sincronización)
 * Las fotos se guardan en la carpeta de Drive "Bella Donna fotos".
 */
const CLAVE = 'CAMBIA-ESTA-CLAVE';
const CARPETA_FOTOS = 'Bella Donna fotos';
const COLS = ['tipo', 'id', 'actualizado', 'servidor', 'dispositivo', 'json'];

function doGet() {
  return salida({ ok: true, app: 'Bella Donna sync', ahora: Date.now() });
}

function doPost(e) {
  let out;
  try {
    const r = JSON.parse(e.postData.contents);
    if (r.key !== CLAVE) throw new Error('Clave incorrecta');
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try { out = ruta(r); } finally { lock.releaseLock(); }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return salida(out);
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function ruta(r) {
  if (r.op === 'ping') return { ok: true, ahora: Date.now() };
  if (r.op === 'push') return push(r);
  if (r.op === 'pull') return pull(r);
  if (r.op === 'fotos') return fotos(r);
  throw new Error('Operación desconocida');
}

function hojaDatos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Datos');
  if (!sh) { sh = ss.insertSheet('Datos'); sh.appendRow(COLS); }
  return sh;
}

function carpeta() {
  const it = DriveApp.getFoldersByName(CARPETA_FOTOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_FOTOS);
}

/* Une dos versiones de un producto: cada zona conserva su conteo más reciente. */
function unirProducto(cur, inc) {
  if (!cur) return inc;
  if (inc._del || cur._del) return String(inc.actualizado || '') >= String(cur.actualizado || '') ? inc : cur;
  const nuevo = String(inc.actualizado || '') > String(cur.actualizado || '');
  const base = JSON.parse(JSON.stringify(nuevo ? inc : cur));
  const pz = Object.assign({}, cur.porZona || {}), zt = Object.assign({}, cur.zt || {}), zo = Object.assign({}, cur.zout || {});
  const ipz = inc.porZona || {}, izt = inc.zt || {}, izo = inc.zout || {};
  Object.keys(ipz).forEach(function (z) {
    const ti = String(izt[z] || ''), tc = String(zt[z] || '');
    if (!(z in pz) || ti > tc) { pz[z] = ipz[z]; zt[z] = ti || tc; if (izo[z]) zo[z] = izo[z]; else delete zo[z]; }
  });
  base.porZona = pz; base.zt = zt; base.zout = zo;
  let t = 0; Object.keys(pz).forEach(function (z) { t += Math.max(0, Number(pz[z]) || 0); }); base.stock = t;
  // la foto más reciente
  if (String(cur.fotoUpd || '') > String(inc.fotoUpd || '')) { base.fotoRef = cur.fotoRef; base.fotoLen = cur.fotoLen; base.fotoUpd = cur.fotoUpd; }
  else if (!base.fotoRef && cur.fotoRef && cur.fotoUpd === inc.fotoUpd) { base.fotoRef = cur.fotoRef; base.fotoLen = cur.fotoLen; }
  return base;
}

function unirSimple(cur, inc) {
  if (!cur) return inc;
  const a = String(inc.upd || inc.actualizado || ''), b = String(cur.upd || cur.actualizado || '');
  const base = JSON.parse(JSON.stringify(a >= b ? inc : cur));
  if (!base.fotoRef && cur.fotoRef && String(cur.fotoUpd || '') >= String(inc.fotoUpd || '')) { base.fotoRef = cur.fotoRef; base.fotoLen = cur.fotoLen; base.fotoUpd = cur.fotoUpd; }
  return base;
}

function push(r) {
  const sh = hojaDatos();
  const vals = sh.getDataRange().getValues();
  const idx = {};
  for (let i = 1; i < vals.length; i++) idx[vals[i][0] + '|' + vals[i][1]] = i;
  let now = Date.now();
  let tocoProductos = false;
  const guardar = function (t, id, rec) {
    const k = t + '|' + id;
    const fila = [t, id, String(rec.actualizado || rec.upd || ''), ++now, String(r.device || ''), JSON.stringify(rec)];
    if (k in idx) vals[idx[k]] = fila; else { idx[k] = vals.length; vals.push(fila); }
    if (t === 'p') tocoProductos = true;
  };
  (r.items || []).forEach(function (it) {
    const k = it.t + '|' + it.id;
    const old = k in idx ? JSON.parse(vals[idx[k]][5] || '{}') : null;
    let rec;
    if (it.t === 'p') rec = unirProducto(old, it.data);
    else if (it.t === 'd') rec = old || it.data;
    else rec = unirSimple(old, it.data);
    guardar(it.t, it.id, rec);
  });
  if ((r.fotos || []).length) {
    const fol = carpeta();
    r.fotos.forEach(function (f) {
      const t = f.k.charAt(0), id = f.k.slice(2), k = t + '|' + id;
      if (!(k in idx)) return;
      const rec = JSON.parse(vals[idx[k]][5] || '{}');
      if (String(rec.fotoUpd || '') > String(f.upd || '')) return; // ya hay una foto más nueva
      const old = fol.getFilesByName(f.k + '.jpg');
      while (old.hasNext()) old.next().setTrashed(true);
      const b64 = String(f.data).split(',')[1] || '';
      const file = fol.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', f.k + '.jpg'));
      rec.fotoRef = file.getId(); rec.fotoLen = String(f.data).length; rec.fotoUpd = f.upd;
      guardar(t, id, rec);
    });
  }
  sh.getRange(1, 1, vals.length, COLS.length).setValues(vals);
  if (tocoProductos) vistaProductos(vals);
  return { ok: true, ahora: now };
}

function pull(r) {
  const since = Number(r.since || 0);
  const vals = hojaDatos().getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < vals.length; i++) if (Number(vals[i][3]) > since) rows.push(vals[i]);
  rows.sort(function (a, b) { return Number(a[3]) - Number(b[3]); });
  const page = rows.slice(0, 400);
  return {
    ok: true,
    items: page.map(function (v) { return { t: v[0], id: String(v[1]), data: JSON.parse(v[5] || '{}') }; }),
    next: page.length ? Number(page[page.length - 1][3]) : since,
    more: rows.length > page.length
  };
}

function fotos(r) {
  const out = {};
  (r.refs || []).slice(0, 12).forEach(function (ref) {
    try { out[ref] = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(ref).getBlob().getBytes()); } catch (e) { }
  });
  return { ok: true, fotos: out };
}

/* Hoja "Productos": el inventario legible, para revisarlo desde Drive. */
function vistaProductos(vals) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Productos');
  if (!sh) sh = ss.insertSheet('Productos');
  const head = ['SKU', 'Nombre', 'Categoría', 'Unidad', 'Stock', 'Zonas', 'Precio venta', 'Costo', 'Código de barras', 'Actualizado', 'Último celular'];
  const out = [head];
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] !== 'p') continue;
    const p = JSON.parse(vals[i][5] || '{}');
    if (p._del || p.pendiente) continue;
    const nombre = [p.cat, p.modelo, p.material, p.color, p.talla ? 'T. ' + p.talla : ''].filter(String).join(' ');
    const zonas = Object.keys(p.porZona || {}).filter(function (z) { return Number(p.porZona[z]) > 0; }).map(function (z) { return (z || 'Sin zona') + ': ' + p.porZona[z]; }).join(' · ');
    out.push([p.sku || '', nombre, p.cat || '', p.unidad === 'PAR' ? 'Par' : 'Unidad', Number(p.stock) || 0, zonas, Number(p.precio) || 0, Number(p.costo) || 0, p.barcode || '', String(p.actualizado || '').slice(0, 16).replace('T', ' '), vals[i][4]]);
  }
  sh.clearContents();
  sh.getRange(1, 1, out.length, head.length).setValues(out);
  sh.setFrozenRows(1);
}
