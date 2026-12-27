/**
 * Respaldo de Finanzas en Google Sheets.
 * Pegar este código en Extensiones > Apps Script de la planilla destino.
 * Cambiar TOKEN por una clave larga y propia (la misma se carga en la app).
 */
const TOKEN = 'CAMBIA-ESTA-CLAVE';
const CHUNK = 40000; // una celda admite 50000 caracteres
// Carpeta "Viaticos" de Google Drive: ahí quedan los pedidos de rendición
// y cada rendición lista en su subcarpeta "Rendición dd-mm-aaaa" con un rendicion.json
const VIATICOS_FOLDER_ID = '1tII4H85_l_YPbP7CYtrL8Tu-9PiEnEOl';
// Carpeta "Viaticos comprobanes": bandeja donde se suben los escaneos durante la semana
const BANDEJA_FOLDER_ID = '1uyZG2SIyqP8Uj23evylHtBa_hOEAGGtk';
// Carpeta "Peajes comprobantes": bandeja de facturas de peajes (rendición mensual con el memo del seguro)
const PEAJES_FOLDER_ID = '11NS5S4yVbCnxBSS2PMKunLw4C7f77n5w';

function doGet() {
  return out({ ok: true, msg: 'Respaldo activo' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) return out({ ok: false, error: 'Clave incorrecta' });
    if (req.action === 'ping') return out({ ok: true });
    if (req.action === 'backup') return out(backup(req.data));
    if (req.action === 'restore') return out(restore());
    if (req.action === 'solicitar_rendicion') return out(solicitarRendicion(req.nota, req.tipo));
    if (req.action === 'rendiciones') return out(listarRendiciones());
    return out({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function backup(data) {
  if (!data || !Array.isArray(data.expenses) || !Array.isArray(data.movements)) {
    return { ok: false, error: 'Datos inválidos' };
  }
  const ahora = new Date();

  // 1) copia exacta (para restaurar) + una copia anterior de seguridad
  const js = sheet('_json');
  const prev = sheet('_json_prev');
  const anterior = js.getLastRow() > 0 ? js.getRange(1, 1, js.getLastRow(), 1).getValues() : [];
  if (anterior.length) {
    prev.clear();
    prev.getRange(1, 1, anterior.length, 1).setValues(anterior);
  }
  const txt = JSON.stringify(data);
  const filas = [[ahora.toISOString()]];
  for (let i = 0; i < txt.length; i += CHUNK) filas.push([txt.substring(i, i + CHUNK)]);
  js.clear();
  js.getRange(1, 1, filas.length, 1).setValues(filas);
  js.hideSheet();
  prev.hideSheet();

  // 2) pestañas legibles
  writeTable('Gastos', data.expenses);
  writeTable('Movimientos', data.movements);
  writeTable('Extras', data.trabajos || []);
  writeTable('USD', (data.usd && data.usd.movimientos) || []);
  writeTable('Facturas', (data.mono && data.mono.facturas) || []);
  const mono = data.mono || {};
  writeTable('Monotributo', [{
    categoria: mono.categoria || '',
    actividad: mono.actividad || 'servicios',
    pago: mono.pago || 'completa',
    actualizado: mono.condicionActualizada || ''
  }]);
  const cli = mono.clientes || {};
  writeTable('Clientes', Object.keys(cli).map(function (c) { return { cuit: c, nombre: cli[c] }; }));

  const saldos = [['Dato', 'Valor']];
  const s = data.settings || {};
  Object.keys(s).forEach(function (k) {
    if (typeof s[k] !== 'object') saldos.push([k, s[k]]);
  });
  saldos.push(['usd.objetivo', (data.usd && data.usd.objetivo) || 0]);
  saldos.push(['Último respaldo', ahora]);
  const sh = sheet('Saldos');
  sh.clear();
  sh.getRange(1, 1, saldos.length, 2).setValues(saldos);

  return { ok: true, registros: data.expenses.length + data.movements.length };
}

function writeTable(name, rows) {
  const sh = sheet(name);
  sh.clear();
  if (!rows.length) return;
  const cols = [];
  rows.forEach(function (r) {
    Object.keys(r).forEach(function (k) { if (cols.indexOf(k) < 0) cols.push(k); });
  });
  const values = [cols].concat(rows.map(function (r) {
    return cols.map(function (k) {
      const v = r[k];
      if (v === undefined || v === null) return '';
      return typeof v === 'object' ? JSON.stringify(v) : v;
    });
  }));
  sh.getRange(1, 1, values.length, cols.length).setValues(values);
  sh.setFrozenRows(1);
}

function restore() {
  const js = sheet('_json');
  const n = js.getLastRow();
  if (n < 2) return { ok: false, error: 'Todavía no hay respaldo en la planilla' };
  const filas = js.getRange(1, 1, n, 1).getValues();
  const txt = filas.slice(1).map(function (f) { return f[0]; }).join('');
  return { ok: true, fecha: String(filas[0][0]), data: JSON.parse(txt) };
}

// ---------- rendiciones de viáticos ----------

// La app pide una rendición: queda un archivo solicitud-<id>.json en la carpeta Viaticos
// tipo: 'viaticos' (semanal) o 'peajes' (peajes + memo del seguro)
function solicitarRendicion(nota, tipo) {
  tipo = tipo === 'peajes' ? 'peajes' : 'viaticos';
  const carpeta = DriveApp.getFolderById(VIATICOS_FOLDER_ID);
  const pendiente = buscarSolicitudes(carpeta).filter(function (s) { return (s.tipo || 'viaticos') === tipo; });
  if (pendiente.length) return { ok: true, yaPedida: true, solicitud: pendiente[0] };
  const ahora = new Date();
  const sol = {
    id: 'sol-' + ahora.getTime(),
    tipo: tipo,
    fecha: ahora.toISOString(),
    nota: String(nota || '').slice(0, 500),
    estado: 'pendiente'
  };
  carpeta.createFile('solicitud-' + sol.id + '.json', JSON.stringify(sol), 'application/json');
  return { ok: true, solicitud: sol };
}

function buscarSolicitudes(carpeta) {
  const lista = [];
  const it = carpeta.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (/^solicitud-.*\.json$/.test(f.getName())) {
      try { const j = JSON.parse(f.getBlob().getDataAsString()); j._fileId = f.getId(); lista.push(j); } catch (e) {}
    }
  }
  return lista;
}

// La app busca las rendiciones listas (cada subcarpeta "Rendición ..." con su rendicion.json)
function listarRendiciones() {
  const carpeta = DriveApp.getFolderById(VIATICOS_FOLDER_ID);
  const rendiciones = [];
  const subs = carpeta.getFolders();
  while (subs.hasNext()) {
    const sub = subs.next();
    if (!/^Rendici[oó]n /i.test(sub.getName())) continue;
    const fs = sub.getFilesByName('rendicion.json');
    if (!fs.hasNext()) continue;
    try { rendiciones.push(JSON.parse(fs.next().getBlob().getDataAsString())); } catch (e) {}
  }
  // los pedidos ya resueltos se mandan a la papelera
  const resueltas = {};
  rendiciones.forEach(function (r) { if (r.solicitudId) resueltas[r.solicitudId] = r.id; });
  const pendientes = [];
  buscarSolicitudes(carpeta).forEach(function (sol) {
    if (resueltas[sol.id]) { try { DriveApp.getFileById(sol._fileId).setTrashed(true); } catch (e) {} }
    else { delete sol._fileId; pendientes.push(sol); }
  });
  rendiciones.sort(function (a, b) { return String(b.fecha).localeCompare(String(a.fecha)); });
  return { ok: true, rendiciones: rendiciones, solicitudes: pendientes, enCurso: rendicionEnCurso(carpeta, rendiciones),
    peajesEnCurso: peajesEnCurso(rendiciones) };
}

// Facturas subidas a "Peajes comprobantes" que todavía no entraron en una rendición de peajes
function peajesEnCurso(rendiciones) {
  const rendidos = {};
  rendiciones.forEach(function (r) {
    if (r.tipo !== 'peajes') return;
    (r.items || []).forEach(function (it) { if (it.archivoId) rendidos[it.archivoId] = true; });
    (r.duplicadosDescartados || []).forEach(function (id) { rendidos[id] = true; });
  });
  const items = [];
  const it = DriveApp.getFolderById(PEAJES_FOLDER_ID).getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.isTrashed() || rendidos[f.getId()]) continue;
    items.push({ archivoId: f.getId(), archivo: f.getName(), subido: f.getDateCreated().toISOString() });
  }
  items.sort(function (a, b) { return String(a.subido).localeCompare(String(b.subido)); });
  return { cantidad: items.length, items: items };
}

// Comprobantes subidos a la bandeja que todavía no entraron en ninguna rendición.
// Los montos los anota la tarea nocturna en "en-curso.json" (carpeta Viaticos).
function rendicionEnCurso(carpeta, rendiciones) {
  const rendidos = {};
  rendiciones.forEach(function (r) {
    (r.items || []).forEach(function (it) { if (it.archivoId) rendidos[it.archivoId] = true; });
    (r.duplicadosDescartados || []).forEach(function (id) { rendidos[id] = true; });
  });
  const leidos = {};
  let actualizado = null;
  const fs = carpeta.getFilesByName('en-curso.json');
  while (fs.hasNext()) {
    const f = fs.next();
    if (f.isTrashed()) continue;
    try {
      const j = JSON.parse(f.getBlob().getDataAsString());
      if (!actualizado || String(j.actualizado) > String(actualizado)) {
        actualizado = j.actualizado;
        (j.items || []).forEach(function (it) { if (it.archivoId) leidos[it.archivoId] = it; });
        (j.duplicadosDescartados || []).forEach(function (id) { leidos[id] = { duplicado: true }; });
      }
    } catch (e) {}
  }
  let cantidad = 0, total = 0, sinLeer = 0, duplicados = 0;
  const items = [];
  const it = DriveApp.getFolderById(BANDEJA_FOLDER_ID).getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.isTrashed() || rendidos[f.getId()]) continue;
    const l = leidos[f.getId()];
    const base = { archivoId: f.getId(), archivo: f.getName(), subido: f.getDateCreated().toISOString() };
    if (l && l.duplicado) { duplicados++; base.estado = 'repetido'; items.push(base); continue; }
    cantidad++;
    if (l) {
      total += Number(l.importe) || 0;
      base.estado = 'leido'; base.nro = l.nro || ''; base.tipo = l.tipo || ''; base.proveedor = l.proveedor || '';
      base.importe = Number(l.importe) || 0; base.fecha = l.fecha || '';
    } else { sinLeer++; base.estado = 'sin_leer'; }
    items.push(base);
  }
  items.sort(function (a, b) { return String(a.fecha || a.subido).localeCompare(String(b.fecha || b.subido)); });
  return { cantidad: cantidad, total: Math.round(total * 100) / 100, sinLeer: sinLeer, duplicados: duplicados, actualizado: actualizado, items: items };
}
