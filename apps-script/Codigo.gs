/**
 * Didacteca · Lista de variantes (Apps Script)
 * Pega este código en la hoja «Didacteca · Lista de variantes»:
 * Extensiones → Apps Script. Luego: Implementar → Nueva implementación →
 * Aplicación web · Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *
 * GET  → devuelve todas las filas (el panel usa solo las «Aprobada»).
 * POST → agrega una palabra nueva con estado «Pendiente».
 */
var HOJA = 'Variantes';

function doGet() {
  var filas = hoja_().getDataRange().getDisplayValues().slice(1);
  var datos = filas.filter(function (f) { return f[0] && f[1]; }).map(function (f) {
    return { preferida: f[0], variantes: f[1], automatica: f[2], categoria: f[3], agrego: f[4], fecha: f[5], estado: f[6] };
  });
  return salida_({ ok: true, filas: datos });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var pref = limpiar_(d.preferida), vars = limpiar_(d.variantes);
    if (!pref || !vars) return salida_({ ok: false, error: 'Faltan la forma correcta o la variante.' });

    var sh = hoja_();
    var existentes = sh.getDataRange().getDisplayValues().slice(1);
    var norm = function (s) { return String(s).split(',').map(function (v) { return v.trim().replace(/^!/, '').toLowerCase(); }).filter(String); };
    var nuevas = norm(vars);
    for (var i = 0; i < existentes.length; i++) {
      var f = existentes[i];
      if (f[6] === 'Rechazada') continue;
      var previas = norm(f[1]);
      var rep = nuevas.filter(function (v) { return previas.indexOf(v) >= 0; });
      if (rep.length) return salida_({ ok: false, error: 'Ya está en la hoja: ' + f[0] + ' ← ' + f[1] + ' (' + (f[6] || 'sin estado') + ').' });
    }
    sh.appendRow([
      pref, vars,
      d.automatica === 'No' ? 'No' : 'Sí',
      limpiar_(d.categoria) || 'Agregadas en el panel',
      limpiar_(d.agrego) || 'Sin nombre',
      Utilities.formatDate(new Date(), 'America/Mexico_City', 'yyyy-MM-dd'),
      'Pendiente'
    ]);
    return salida_({ ok: true });
  } catch (err) {
    return salida_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function hoja_() {
  var ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(HOJA) || ss.getSheets()[0];
}

// Quita saltos de línea y evita que un texto se interprete como fórmula
function limpiar_(s) {
  s = String(s || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function salida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
