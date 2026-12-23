/**
 * Facturas y pagos a cuenta: servidor para la web.
 *
 * Va dentro de la hoja de Google Sheets (Extensiones > Apps Script).
 * La web le pide los datos y le manda los pagos nuevos.
 * Solo responde si recibe la clave guardada en Propiedades del script (CLAVE).
 */

const ZONA = 'Europe/Madrid';
let DISP_ = ''; // dispositivo que hace la petición (lo manda la web)

function claveOk_(k) {
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
  return !!clave && String(k || '') === clave;
}

function salida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function fecha_(d) {
  return d && typeof d.getTime === 'function' ? Utilities.formatDate(d, ZONA, 'dd/MM/yyyy') : String(d || '');
}

function datos_() {
  const ss = SpreadsheetApp.getActive();
  const hf = ss.getSheetByName('Facturas');
  const hp = ss.getSheetByName('Pagos');
  const r = hf.getRange('B1:B3').getValues().map(x => Number(x[0]) || 0);

  const facturas = hf.getRange('A6:H60').getValues()
    .map((x, i) => ({
      fila: 6 + i,
      cod: String(x[0]),
      pedido: String(x[1]),
      fecha: fecha_(x[2]),
      importe: Number(x[3]) || 0,
      estado: String(x[4]),
      pagado: Number(x[5]) || 0,
      pendiente: Number(x[6]) || 0,
      antes: x[7] === true
    }))
    .filter(f => f.cod !== '');

  const pagos = hp.getRange('A6:F300').getValues()
    .map((x, i) => ({
      fila: 6 + i,
      fecha: fecha_(x[0]),
      importe: Number(x[1]) || 0,
      facturas: [x[2], x[3], x[4]].join(',').split(',').map(s => s.trim()).filter(s => s !== ''),
      nota: String(x[5] || ''),
      vacio: x[0] === '' && x[1] === ''
    }))
    .filter(p => !p.vacio)
    .map(p => { delete p.vacio; return p; });

  return { total: r[0], pagado: r[1], saldo: r[2], facturas: facturas, pagos: pagos };
}

function apuntarPago_(b) {
  const importe = Number(b.importe);
  if (!(importe > 0)) return { error: 'importe' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hp = SpreadsheetApp.getActive().getSheetByName('Pagos');
    const filas = hp.getRange('A6:B300').getValues();
    const i = filas.findIndex(x => x[0] === '' && x[1] === '');
    if (i < 0) return { error: 'lleno' };

    const fs = (Array.isArray(b.facturas) ? b.facturas : []).map(s => String(s).trim()).filter(s => s !== '');
    const p = String(b.fecha || '').split('-').map(Number);
    const fecha = p[0] ? new Date(p[0], p[1] - 1, p[2]) : new Date();
    const nota = String(b.nota || '').slice(0, 120);

    hp.getRange(6 + i, 1, 1, 6).setValues([[fecha, importe, fs.join(', '), '', '', nota]]);
    log_('Pago apuntado', pagoTxt_([fecha, importe, fs.join(', '), '', '', nota]));
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

function apuntarFactura_(b) {
  const cod = String(b.cod || '').trim();
  const importe = Number(b.importe);
  if (!cod || !(importe > 0)) return { error: 'factura' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hf = SpreadsheetApp.getActive().getSheetByName('Facturas');
    const cods = hf.getRange('A6:A60').getValues();
    if (cods.some(x => String(x[0]).trim().toLowerCase() === cod.toLowerCase())) return { error: 'repetida' };
    const i = cods.findIndex(x => x[0] === '');
    if (i < 0) return { error: 'lleno' };

    const p = String(b.fecha || '').split('-').map(Number);
    const fecha = p[0] ? new Date(p[0], p[1] - 1, p[2]) : new Date();
    hf.getRange(6 + i, 1, 1, 4).setValues([[cod, String(b.pedido || '').trim(), fecha, importe]]);
    hf.getRange(6 + i, 8).setValue(b.antes === true);
    log_('Factura añadida', facturaTxt_([cod, String(b.pedido || '').trim(), fecha, importe], b.antes === true));
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

// Comprueba que la fila sigue siendo el pago que se ve en la web.
function filaPago_(hp, b) {
  const fila = Number(b.fila);
  if (!(fila >= 6 && fila <= 300)) return null;
  const x = hp.getRange(fila, 1, 1, 2).getValues()[0];
  const o = b.orig || {};
  if (fecha_(x[0]) !== String(o.fecha || '') || (Number(x[1]) || 0) !== (Number(o.importe) || 0)) return null;
  return fila;
}

function editarPago_(b) {
  const importe = Number(b.importe);
  if (!(importe > 0)) return { error: 'importe' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hp = SpreadsheetApp.getActive().getSheetByName('Pagos');
    const fila = filaPago_(hp, b);
    if (!fila) return { error: 'cambiado' };
    const fs = (Array.isArray(b.facturas) ? b.facturas : []).map(s => String(s).trim()).filter(s => s !== '');
    const p = String(b.fecha || '').split('-').map(Number);
    const fecha = p[0] ? new Date(p[0], p[1] - 1, p[2]) : new Date();
    const antes = hp.getRange(fila, 1, 1, 6).getValues()[0];
    const nuevo = [fecha, importe, fs.join(', '), '', '', String(b.nota || '').slice(0, 120)];
    hp.getRange(fila, 1, 1, 6).setValues([nuevo]);
    log_('Pago corregido', 'Antes: ' + pagoTxt_(antes) + '  →  Ahora: ' + pagoTxt_(nuevo));
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

// Borra el pago y sube los de debajo, para no dejar huecos.
function borrarPago_(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hp = SpreadsheetApp.getActive().getSheetByName('Pagos');
    const fila = filaPago_(hp, b);
    if (!fila) return { error: 'cambiado' };
    const r = hp.getRange(fila, 1, 300 - fila + 1, 6);
    const vals = r.getValues();
    log_('Pago eliminado', pagoTxt_(vals[0]));
    vals.shift();
    vals.push(['', '', '', '', '', '']);
    r.setValues(vals);
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

// Comprueba que la fila sigue siendo la factura que se ve en la web.
function filaFactura_(hf, b) {
  const fila = Number(b.fila);
  if (!(fila >= 6 && fila <= 60)) return null;
  const actual = String(hf.getRange(fila, 1).getValue()).trim();
  const esperado = String((b.orig || {}).cod || '').trim();
  return actual !== '' && actual === esperado ? fila : null;
}

// Cambia (o quita, si nuevo es '') un código de factura en los pagos.
function cambiarCodigoEnPagos_(viejo, nuevo) {
  const hp = SpreadsheetApp.getActive().getSheetByName('Pagos');
  const r = hp.getRange('C6:E300');
  const vals = r.getValues();
  let cambio = false;
  const out = vals.map(fila => fila.map(celda => {
    if (celda === '') return celda;
    const lista = String(celda).split(',').map(s => s.trim()).filter(s => s !== '');
    if (!lista.includes(viejo)) return celda;
    cambio = true;
    return lista.map(s => (s === viejo ? nuevo : s)).filter(s => s !== '').join(', ');
  }));
  if (cambio) r.setValues(out);
}

function editarFactura_(b) {
  const cod = String(b.cod || '').trim();
  const importe = Number(b.importe);
  if (!cod || !(importe > 0)) return { error: 'factura' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hf = SpreadsheetApp.getActive().getSheetByName('Facturas');
    const fila = filaFactura_(hf, b);
    if (!fila) return { error: 'cambiado' };
    const cods = hf.getRange('A6:A60').getValues();
    if (cods.some((x, i) => 6 + i !== fila && String(x[0]).trim().toLowerCase() === cod.toLowerCase())) return { error: 'repetida' };
    const p = String(b.fecha || '').split('-').map(Number);
    const fecha = p[0] ? new Date(p[0], p[1] - 1, p[2]) : new Date();
    const antesF = hf.getRange(fila, 1, 1, 8).getValues()[0];
    hf.getRange(fila, 1, 1, 4).setValues([[cod, String(b.pedido || '').trim(), fecha, importe]]);
    hf.getRange(fila, 8).setValue(b.antes === true);
    log_('Factura corregida', 'Antes: ' + facturaTxt_(antesF.slice(0, 4), antesF[7] === true) + '  →  Ahora: ' + facturaTxt_([cod, String(b.pedido || '').trim(), fecha, importe], b.antes === true));
    const viejo = String(b.orig.cod).trim();
    if (viejo !== cod) cambiarCodigoEnPagos_(viejo, cod);
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

// Borra la factura y sube las de debajo. Los pagos que la tenían elegida
// pasan a repartirse entre las demás, empezando por la más antigua.
function borrarFactura_(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hf = SpreadsheetApp.getActive().getSheetByName('Facturas');
    const fila = filaFactura_(hf, b);
    if (!fila) return { error: 'cambiado' };
    const cod = String(b.orig.cod).trim();
    const n = 60 - fila + 1;
    const rDatos = hf.getRange(fila, 1, n, 4);
    const rAntes = hf.getRange(fila, 8, n, 1);
    const v1 = rDatos.getValues();
    log_('Factura eliminada', facturaTxt_(v1[0], rAntes.getValues()[0][0] === true));
    v1.shift(); v1.push(['', '', '', '']);
    const v2 = rAntes.getValues(); v2.shift(); v2.push([false]);
    rDatos.setValues(v1);
    rAntes.setValues(v2);
    cambiarCodigoEnPagos_(cod, '');
    SpreadsheetApp.flush();
    return datos_();
  } finally {
    lock.releaseLock();
  }
}

// ---------- Registro de actividad ----------
function eur_(n) { return (Number(n) || 0).toFixed(2).replace('.', ',') + ' €'; }

function pagoTxt_(x) {
  const fs = [x[2], x[3], x[4]].join(',').split(',').map(s => s.trim()).filter(s => s !== '');
  return [fecha_(x[0]) || 'sin fecha', eur_(x[1]), fs.length ? fs.join(', ') : 'a la más antigua'].join(' · ') + (x[5] ? ' · ' + x[5] : '');
}

function facturaTxt_(x, antes) {
  return [x[0], x[1] || 'sin pedido', fecha_(x[2]) || 'sin fecha', eur_(x[3])].join(' · ') + (antes ? ' · pagada antes' : '');
}

function log_(accion, detalle) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Registro');
  if (!sh) {
    sh = ss.insertSheet('Registro');
    sh.getRange(1, 1, 1, 4).setValues([['Fecha', 'Acción', 'Detalle', 'Dispositivo']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 140); sh.setColumnWidth(3, 640);
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  if (sh.getRange(1, 4).getValue() === '') {
    sh.getRange(1, 4).setValue('Dispositivo').setFontWeight('bold');
    sh.setColumnWidth(4, 300);
  }
  sh.appendRow([new Date(), accion, String(detalle), DISP_ || 'Desconocido']);
}

function registro_(b) {
  b = b || {};
  const sh = SpreadsheetApp.getActive().getSheetByName('Registro');
  if (!sh || sh.getLastRow() < 2) return { registro: [], total: 0, dispositivos: [] };
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(r => r[0] && typeof r[0].getTime === 'function');
  const dispositivos = [...new Set(vals.map(r => String(r[3] || 'Desconocido')))].sort();
  const dia = s => { const p = String(s || '').split('-').map(Number); return p[0] ? new Date(p[0], p[1] - 1, p[2]) : null; };
  const d1 = dia(b.desde), d2 = dia(b.hasta);
  if (d2) d2.setDate(d2.getDate() + 1);
  const fd = String(b.filtroDisp || '');
  const fa = String(b.filtroAccion || '');
  const l = vals.filter(r => (!d1 || r[0] >= d1) && (!d2 || r[0] < d2)
    && (!fd || String(r[3] || 'Desconocido') === fd)
    && (!fa || String(r[1]) === fa)).reverse();
  return { total: l.length, dispositivos: dispositivos, registro: l.slice(0, 500).map(r => ({
    fecha: Utilities.formatDate(r[0], ZONA, 'dd/MM/yyyy HH:mm'),
    accion: String(r[1]),
    detalle: String(r[2]),
    dispositivo: String(r[3] || 'Desconocido')
  })) };
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (_) { return salida_({ error: 'peticion' }); }
  DISP_ = String(b.disp || 'Desconocido').slice(0, 100);
  if (!claveOk_(b.clave)) {
    log_('Clave incorrecta', 'Alguien ha intentado entrar con una clave equivocada');
    return salida_({ error: 'clave' });
  }
  if (b.accion === 'pagar') return salida_(apuntarPago_(b));
  if (b.accion === 'factura') return salida_(apuntarFactura_(b));
  if (b.accion === 'editarPago') return salida_(editarPago_(b));
  if (b.accion === 'borrarPago') return salida_(borrarPago_(b));
  if (b.accion === 'editarFactura') return salida_(editarFactura_(b));
  if (b.accion === 'borrarFactura') return salida_(borrarFactura_(b));
  if (b.accion === 'registro') return salida_(registro_(b));
  if (b.entrada) log_('Entrada', 'Ha abierto la web');
  return salida_(datos_());
}

function doGet() {
  return salida_({ ok: true, mensaje: 'Servidor de Facturas y pagos a cuenta funcionando.' });
}
