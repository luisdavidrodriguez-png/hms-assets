/**
 * Modelo 3D HMS · base de datos compartida en Google Sheets
 *
 * Este script va "pegado" a una hoja de Google Sheets (Extensiones > Apps Script).
 * Sirve la página del modelo 3D y guarda en la hoja los elementos y patios que
 * cualquier persona coloque. Todos ven los cambios de los demás en pocos segundos.
 *
 * Pestañas que crea solo (si no existen):
 *   Elementos: id | nombre | tipo | largo_m | ancho_m | alto_m | x_m | y_m | rot_grados | autor | actualizado | proyecto | cantidad_pila | colocado | colocado_por
 *   (colocado = fecha y hora en que se puso la pieza en el patio; no cambia al moverla o editarla)
 *   Patios:    id | nombre | puntos_json | area_m2 | autor | actualizado | area_abc
 *   Catalogo:  id | tipo | nombre | largo_m | ancho_m | alto_m | apilable_max | notas | autor | actualizado
 *
 * Las columnas nuevas siempre van al final, así una hoja vieja se actualiza sola sin mover datos.
 * El Catalogo se puede editar a mano en la hoja (por ejemplo, llenar apilable_max); la página lo lee al abrir.
 * Tipos válidos en Catalogo.tipo: viga, viga-p, columna, placa, caja, tubo, barrera, pc, alc, cercha, cercha-r, col-emp, col-mi, col-ml, larguero, panel-v, viga-canoa, viga-nave, viga-ht, viga-tt, viga-ep, molde, obsoleto, chatarra, basura.
 */

// Hoja de Google Sheets donde se guarda todo (carpeta de Drive de HMS).
// Si el script va pegado a la hoja (Extensiones > Apps Script) usa esa; si es un proyecto aparte, abre esta.
var ID_HOJA = '1wMPakVHIAeH_AH0LXL_wddHq6NJlTKxKFIkSaNgUEmw';

function libro_() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  return ss || SpreadsheetApp.openById(ID_HOJA);
}

var HOJAS = {
  Elementos: ['id', 'nombre', 'tipo', 'largo_m', 'ancho_m', 'alto_m', 'x_m', 'y_m', 'rot_grados', 'autor', 'actualizado',
    'proyecto', 'cantidad_pila', 'colocado', 'colocado_por'],
  Patios: ['id', 'nombre', 'puntos_json', 'area_m2', 'autor', 'actualizado', 'area_abc'],
  Catalogo: ['id', 'tipo', 'nombre', 'largo_m', 'ancho_m', 'alto_m', 'apilable_max', 'notas', 'autor', 'actualizado']
};

// Piezas con que arranca la pestaña Catalogo. Placas según la reunión con Logística (2 dic 2026);
// el espesor de 0.20 m y los máximos de apilamiento quedan para que Logística los confirme en la hoja.
var CATALOGO_BASE = [
  ['placa', 'Placa (a la medida)', 3, 3, 0.2], ['tubo', 'Tubo de concreto', 2.5, 1.2, 1.2], ['barrera', 'Barrera New Jersey', 2, 0.6, 0.8],
  ['pc', 'Placa de fundación 2.40 × 2.40', 2.4, 2.4, 1.15],
  ['alc', 'Alcantarilla cuadrada', 3.6, 3.6, 1.15],
  ['cercha', 'Cercha', 8.16, 0.5, 1.853],
  ['cercha-r', 'Cercha rellena', 8.16, 0.5, 1.853],
  ['col-emp', 'Columna emperador', 5.37, 0.75, 0.75],
  ['col-mi', 'Columna ménsula intermedia', 11.67, 1.15, 0.6],
  ['col-ml', 'Columna ménsula lateral', 11.38, 0.95, 0.6],
  ['larguero', 'Larguero', 11.95, 0.35, 0.4],
  ['panel-v', 'Panel vertical', 11.424, 2.365, 0.28],
  ['viga-canoa', 'Viga canoa', 10.94, 0.55, 1.2],
  ['viga-nave', 'Viga nave', 11.43, 0.31, 0.6],
  ['viga-ht', 'Viga puente hiper T', 25.4, 1.629, 1.125],
  ['viga-tt', 'Viga techo torre', 30.356, 0.45, 1.5],
  ['viga-ep', 'Viga de entrepiso', 9.7, 0.558, 0.6],
  ['molde', 'Molde (área genérica)', 6, 2, 1.5], ['obsoleto', 'Obsoletos (área genérica)', 6, 2, 1.5],
  ['chatarra', 'Chatarra (área genérica)', 6, 2, 1], ['basura', 'Basura (área genérica)', 4, 2, 1]
];

// Piezas base que Luis quitó (10 dic 2026): configurar() las borra de una hoja ya creada.
var CATALOGO_QUITADO = ['Viga techo', 'Viga puente', 'Columna', 'Placa 3.00 × 3.00', 'Placa 2.70 × 2.70',
  'Placa 2.40 × 2.40', 'Placa 3.10 × 3.00', 'Caja prefabricada'];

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
  var cat = hoja_('Catalogo');
  if (cat.getLastRow() < 2) {
    var filas = CATALOGO_BASE.map(function (c, i) { return ['base-' + i, c[0], c[1], c[2], c[3], c[4], '', '', 'configurar', new Date()]; });
    cat.getRange(2, 1, filas.length, HOJAS.Catalogo.length).setValues(filas);
  } else {
    var vals = cat.getRange(2, 1, cat.getLastRow() - 1, HOJAS.Catalogo.length).getValues();
    for (var r = vals.length - 1; r >= 0; r--) {
      if (CATALOGO_QUITADO.indexOf(String(vals[r][2])) >= 0) cat.deleteRow(r + 2);
    }
    // hoja ya creada: agrega solo las piezas base nuevas (por nombre), sin tocar lo que Logística cambió
    var hay = {};
    filas_('Catalogo').forEach(function (f) { hay[String(f.nombre)] = true; });
    var nuevas = CATALOGO_BASE.filter(function (c) { return !hay[c[1]]; }).map(function (c) {
      return ['base-' + Utilities.getUuid().slice(0, 8), c[0], c[1], c[2], c[3], c[4], '', '', 'configurar', new Date()];
    });
    if (nuevas.length) cat.getRange(cat.getLastRow() + 1, 1, nuevas.length, HOJAS.Catalogo.length).setValues(nuevas);
  }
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
      proj: String(f.proyecto || ''), n: Math.max(1, Math.round(num_(f.cantidad_pila) || 1)),
      autor: String(f.autor || ''), fecha: fecha_(f.actualizado),
      colocado: fecha_(f.colocado), colocado_por: String(f.colocado_por || '')
    };
  });
  var catalogo = filas_('Catalogo').map(function (f) {
    var max = num_(f.apilable_max);
    return {
      id: String(f.id), tipo: String(f.tipo || 'caja'), name: String(f.nombre),
      l: num_(f.largo_m) || 1, w: num_(f.ancho_m) || 1, h: num_(f.alto_m) || 1,
      max: max > 0 ? max : null, notas: String(f.notas || '')
    };
  });
  var patios = [];
  filas_('Patios').forEach(function (f) {
    try {
      patios.push({ id: String(f.id), name: String(f.nombre), pts: JSON.parse(f.puntos_json),
        area: String(f.area_abc || '').toUpperCase(), autor: String(f.autor || ''), fecha: fecha_(f.actualizado) });
    } catch (e) { /* fila dañada a mano: se ignora */ }
  });
  return { version: version_(), elementos: elementos, patios: patios, catalogo: catalogo };
}

/** Crea o actualiza un elemento (por id). */
function guardarElemento(e, autor) {
  return conCandado_(function () {
    if (!e || !e.id) throw new Error('Elemento sin id');
    escribirFila_('Elementos', e.id, [
      e.id, e.name || 'Elemento', e.tipo || 'caja',
      num_(e.l), num_(e.w), num_(e.h), num_(e.x), num_(e.y), num_(e.rot),
      autorDe_(autor), new Date(), String(e.proj || '').slice(0, 80), Math.max(1, Math.round(num_(e.n) || 1)),
      e.colocado ? new Date(e.colocado) : new Date(), String(e.colocado_por || autor || '').slice(0, 80)
    ]);
  });
}

/** Crea o actualiza un patio (por id). */
function guardarPatio(p, autor) {
  return conCandado_(function () {
    if (!p || !p.id || !p.pts || p.pts.length < 3) throw new Error('Patio inválido');
    escribirFila_('Patios', p.id, [
      p.id, p.name || 'Zona', JSON.stringify(p.pts), Math.round(area_(p.pts) * 10) / 10,
      autorDe_(autor), new Date(), /^[ABC]$/.test(p.area) ? p.area : ''
    ]);
  });
}

/** Crea o actualiza una pieza del catálogo (por id). apilable_max se respeta si ya estaba en la hoja. */
function guardarPieza(c, autor) {
  return conCandado_(function () {
    if (!c || !c.id || !c.name) throw new Error('Pieza inválida');
    escribirFila_('Catalogo', c.id, [
      c.id, c.tipo || 'caja', c.name, num_(c.l), num_(c.w), num_(c.h),
      c.max ? num_(c.max) : '', c.notas || '', autorDe_(autor), new Date()
    ]);
  });
}

function borrarElemento(id) { return conCandado_(function () { borrarFila_('Elementos', id); }); }
function borrarPatio(id) { return conCandado_(function () { borrarFila_('Patios', id); }); }

// ---------------------------------------------------------------- internos

function hoja_(nombre) {
  var ss = libro_();
  var sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, HOJAS[nombre].length).setValues([HOJAS[nombre]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    // hoja creada con una versión anterior: agrega al final los encabezados que falten
    var cols = HOJAS[nombre], ancho = Math.max(sh.getLastColumn(), 1);
    var actuales = sh.getRange(1, 1, 1, ancho).getValues()[0];
    if (actuales.length < cols.length || actuales[cols.length - 1] !== cols[cols.length - 1]) {
      sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    }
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
