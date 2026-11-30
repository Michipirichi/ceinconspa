/* Backend del taller (Google Apps Script, ligado a la hoja de cálculo).
   Usuario y clave NO van aquí: se guardan en Propiedades del script. */

var TABLAS = {
  Clientes:   ['id','nombre'],
  Vehiculos:  ['id','clienteId','patente','marca','modelo','anio'],
  Arreglos:   ['id','vehiculoId','fecha','descripcion','neto','exento','iva','total','enDisputa','notas'],
  Pagos:      ['id','arregloId','fecha','monto','medio','documento'],
  Evidencias: ['id','arregloId','etiqueta','fecha','url']
};
var IVA = 0.19;
var P = PropertiesService.getScriptProperties();

// Se ejecuta una sola vez, a mano: crea las pestañas y la carpeta de Drive.
function preparar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  P.setProperty('HOJA', ss.getId());
  Object.keys(TABLAS).forEach(function (n) {
    var h = ss.getSheetByName(n) || ss.insertSheet(n);
    h.getRange(1, 1, 1, TABLAS[n].length).setValues([TABLAS[n]]).setFontWeight('bold');
    h.setFrozenRows(1);
  });
  if (!P.getProperty('CARPETA')) {
    P.setProperty('CARPETA', DriveApp.createFolder('Taller - evidencias').getId());
  }
}

function hoja(n) {
  return SpreadsheetApp.openById(P.getProperty('HOJA')).getSheetByName(n);
}

function doGet() {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  var r;
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.accion === 'login') r = login(d);
    else if (sesionValida(d.token)) r = ejecutar(d);
    else r = { error: 'sesion' };
  } catch (err) {
    r = { error: 'fallo' };
  }
  return ContentService.createTextOutput(JSON.stringify(r))
    .setMimeType(ContentService.MimeType.JSON);
}

function login(d) {
  var c = CacheService.getScriptCache();
  var fallos = Number(c.get('fallos') || 0);
  if (fallos >= 5) return { error: 'bloqueado' };           // 15 min tras 5 intentos
  if (d.usuario === P.getProperty('USUARIO') && d.clave === P.getProperty('CLAVE')) {
    var t = Utilities.getUuid() + Utilities.getUuid();
    c.put('t_' + t, '1', 21600);                             // sesión de 6 horas
    c.remove('fallos');
    return { token: t };
  }
  c.put('fallos', String(fallos + 1), 900);
  return { error: 'credenciales' };
}

function sesionValida(t) {
  return !!t && CacheService.getScriptCache().get('t_' + t) === '1';
}

function ejecutar(d) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.accion === 'listar')  return listar();
    if (d.accion === 'guardar') return guardar(d.tabla, d.fila);
    if (d.accion === 'borrar')  return borrar(d.tabla, d.id);
    if (d.accion === 'imagen')  return imagen(d);
    return { error: 'accion' };
  } finally {
    lock.releaseLock();
  }
}

function listar() {
  var tz = Session.getScriptTimeZone(), out = {};
  Object.keys(TABLAS).forEach(function (n) {
    var v = hoja(n).getDataRange().getValues(), h = v.shift();
    out[n] = v.map(function (f) {
      var o = {};
      h.forEach(function (k, i) {
        o[k] = f[i] instanceof Date ? Utilities.formatDate(f[i], tz, 'yyyy-MM-dd') : f[i];
      });
      return o;
    });
  });
  return { datos: out };
}

// Crea la fila si no existe el id; si existe, la reemplaza completa.
function guardar(t, f) {
  if (!TABLAS[t]) return { error: 'tabla' };
  if (t === 'Arreglos') {                                    // IVA y total siempre los calcula el servidor
    f.neto = Number(f.neto) || 0;
    f.iva = f.exento ? 0 : Math.round(f.neto * IVA);
    f.total = f.neto + f.iva;
  }
  f.id = f.id || Utilities.getUuid().slice(0, 8);
  var h = hoja(t), cols = TABLAS[t], n = h.getLastRow();
  var fila = cols.map(function (k) { return f[k] === undefined ? '' : f[k]; });
  var ids = n > 1 ? h.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
  var i = ids.indexOf(f.id);
  if (i >= 0) h.getRange(i + 2, 1, 1, cols.length).setValues([fila]);
  else h.appendRow(fila);
  return { id: f.id };
}

function borrar(t, id) {
  if (!TABLAS[t]) return { error: 'tabla' };
  var h = hoja(t), n = h.getLastRow();
  var ids = h.getRange(1, 1, n, 1).getValues().map(function (r) { return r[0]; });
  var i = ids.indexOf(id);
  if (i > 0) h.deleteRow(i + 1);
  return { ok: true };
}

// Guarda la foto en Drive (privada) y deja el enlace en la hoja Evidencias.
function imagen(d) {
  var blob = Utilities.newBlob(Utilities.base64Decode(d.base64), d.mime, d.nombre);
  var archivo = DriveApp.getFolderById(P.getProperty('CARPETA')).createFile(blob);
  var r = guardar('Evidencias', {
    arregloId: d.arregloId, etiqueta: d.etiqueta || '', fecha: d.fecha || '', url: archivo.getUrl()
  });
  r.url = archivo.getUrl();
  return r;
}
