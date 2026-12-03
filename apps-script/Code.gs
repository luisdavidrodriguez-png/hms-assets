/**
 * Modelo 3D HMS · base de datos compartida en Google Sheets
 *
 * Este script va "pegado" a una hoja de Google Sheets (Extensiones > Apps Script).
 * Sirve la página del modelo 3D y guarda en la hoja los elementos y patios que
 * cualquier persona coloque. Todos ven los cambios de los demás en pocos segundos.
 *
 * Pestañas que crea solo (si no existen):
 *   Elementos: id | nombre | tipo | largo_m | ancho_m | alto_m | x_m | y_m | rot_grados | autor | actualizado
 *   Patios:    id | nombre | puntos_json | area_m2 | autor | actualizado
 */

var HOJAS = {
  Elementos: ['id', 'nombre', 'tipo', 'largo_m', 'ancho_m', 'alto_m', 'x_m', 'y_m', 'rot_grados', 'autor', 'actualizado'],
  Patios: ['id', 'nombre', 'puntos_json', 'area_m2', 'autor', 'actualizado']
};

/** Abre la página. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Modelo 3D HMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Corré esta función una vez desde el editor para crear las pestañas y dar permisos. */
function configurar() {
  Object.keys(HOJAS).forEach(hoja_);
  version_(true);
}

// ---------------------------------------------------------------- API para la página

/** Número que cambia con cada guardado. La página lo consulta cada pocos segundos. */
function obtenerVersion() {
  return version_();
}

/** Todo lo guardado: { version, elementos: [...], patios: [...] } */
function obtenerTodo() {
  var elementos = filas_('Elementos').map(function (f) {
    return {
      id: String(f.id), name: String(f.nombre), tipo: String(f.tipo),
      l: num_(f.largo_m), w: num_(f.ancho_m), h: num_(f.alto_m),
      x: num_(f.x_m), y: num_(f.y_m), rot: num_(f.rot_grados),
      autor: String(f.autor || ''), fecha: fecha_(f.actualizado)
    };
  });
  var patios = [];
  filas_('Patios').forEach(function (f) {
    try {
      patios.push({ id: String(f.id), name: String(f.nombre), pts: JSON.parse(f.puntos_json),
        autor: String(f.autor || ''), fecha: fecha_(f.actualizado) });
    } catch (e) { /* fila dañada a mano: se ignora */ }
  });
  return { version: version_(), elementos: elementos, patios: patios };
}

/** Crea o actualiza un elemento (por id). */
function guardarElemento(e, autor) {
  return conCandado_(function () {
    if (!e || !e.id) throw new Error('Elemento sin id');
    escribirFila_('Elementos', e.id, [
      e.id, e.name || 'Elemento', e.tipo || 'caja',
      num_(e.l), num_(e.w), num_(e.h), num_(e.x), num_(e.y), num_(e.rot),
      autorDe_(autor), new Date()
    ]);
  });
}

/** Crea o actualiza un patio (por id). */
function guardarPatio(p, autor) {
  return conCandado_(function () {
    if (!p || !p.id || !p.pts || p.pts.length < 3) throw new Error('Patio inválido');
    escribirFila_('Patios', p.id, [
      p.id, p.name || 'Patio', JSON.stringify(p.pts), Math.round(area_(p.pts) * 10) / 10,
      autorDe_(autor), new Date()
    ]);
  });
}

function borrarElemento(id) { return conCandado_(function () { borrarFila_('Elementos', id); }); }
function borrarPatio(id) { return conCandado_(function () { borrarFila_('Patios', id); }); }

// ---------------------------------------------------------------- internos

function hoja_(nombre) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, HOJAS[nombre].length).setValues([HOJAS[nombre]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function filas_(nombre) {
  var sh = hoja_(nombre);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var cols = HOJAS[nombre];
  return sh.getRange(2, 1, n, cols.length).getValues()
    .filter(function (r) { return r[0] !== '' && r[0] != null; })
    .map(function (r) { var o = {}; cols.forEach(function (c, i) { o[c] = r[i]; }); return o; });
}

function filaDe_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function escribirFila_(nombre, id, valores) {
  var sh = hoja_(nombre);
  var fila = filaDe_(sh, id);
  if (fila < 0) sh.appendRow(valores);
  else sh.getRange(fila, 1, 1, valores.length).setValues([valores]);
}

function borrarFila_(nombre, id) {
  var sh = hoja_(nombre);
  var fila = filaDe_(sh, id);
  if (fila > 0) sh.deleteRow(fila);
}

/** Un solo guardado a la vez; si dos chocan, el segundo espera. Devuelve la nueva versión. */
function conCandado_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    fn();
    return version_(true);
  } finally {
    lock.releaseLock();
  }
}

function version_(subir) {
  var props = PropertiesService.getScriptProperties();
  if (subir) {
    var v = String(Date.now());
    props.setProperty('version', v);
    return v;
  }
  return props.getProperty('version') || '0';
}

function autorDe_(autor) {
  var correo = '';
  try { correo = Session.getActiveUser().getEmail(); } catch (e) {}
  return String(autor || correo || 'anónimo').slice(0, 80);
}

function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function fecha_(d) { return d instanceof Date ? d.toISOString() : String(d || ''); }
function area_(p) {
  var a = 0;
  for (var i = 0; i < p.length; i++) { var q = p[i], r = p[(i + 1) % p.length]; a += q[0] * r[1] - r[0] * q[1]; }
  return Math.abs(a / 2);
}
