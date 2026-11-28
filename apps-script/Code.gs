/**
 * Historial del Reporte de Horario Extendido SIARQ.
 *
 * Instalación (una sola vez):
 *  1. Pega este código en un proyecto nuevo de Apps Script (script.new).
 *  2. Ejecuta la función setup(). Crea el Google Sheet "Historial Horario Extendido SIARQ".
 *  3. Implementar > Nueva implementación > Aplicación web:
 *       Ejecutar como: Yo   ·   Quién tiene acceso: cualquier usuario de siarq.com.mx
 *  4. Copia la URL que termina en /exec y pégala en la página (botón de conexión).
 */
const REP = 'REPORTES';
const PER = 'PERSONAL';
const H_REP = ['Folio', 'Fecha', 'Tipo de día', 'Obra', 'Frente / área', 'Fin jornada', 'Término real',
  'Horas extendidas', 'Trabajadores', 'Horas hombre', 'Motivo', 'Detalle', 'Actividades', 'Actividad',
  'Autorizó', 'Elaboró', 'Puesto', 'Enviado por', 'Usuario', 'Registrado', 'Actualizado', 'ID', 'Datos'];
const H_PER = ['Folio', 'Fecha', 'Obra', 'Frente / área', 'Trabajador', 'Categoría', 'Salida', 'Horas',
  'Motivo', 'Autorizó', 'ID'];

function setup() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create('Historial Horario Extendido SIARQ');
  props.setProperty('SHEET_ID', ss.getId());
  prep_(ss, REP, H_REP, ['Fecha'], ['Fin jornada', 'Término real'], ['Horas extendidas', 'Horas hombre'], ['ID', 'Datos']);
  prep_(ss, PER, H_PER, ['Fecha'], ['Salida'], ['Horas'], ['ID']);
  ss.getSheets().forEach(sh => { if ([REP, PER].indexOf(sh.getName()) < 0 && sh.getLastRow() === 0) ss.deleteSheet(sh); });
  Logger.log('Google Sheet listo: ' + ss.getUrl());
}

function prep_(ss, name, head, fechas, horas, nums, ocultas) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold')
    .setBackground('#1d1f22').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const col = h => head.indexOf(h) + 1;
  fechas.forEach(h => sh.getRange(2, col(h), sh.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy'));
  horas.forEach(h => sh.getRange(2, col(h), sh.getMaxRows() - 1, 1).setNumberFormat('@'));
  nums.forEach(h => sh.getRange(2, col(h), sh.getMaxRows() - 1, 1).setNumberFormat('0.0'));
  ocultas.forEach(h => sh.hideColumns(col(h)));
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Falta ejecutar setup() en el Apps Script');
  return SpreadsheetApp.openById(id);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.a === 'add') out = add_(JSON.parse(p.d));
    else if (p.a === 'list') out = list_();
    else if (p.a === 'del') out = del_(p.id);
    else out = { ok: true, sheet: ss_().getUrl() };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  const json = JSON.stringify(out);
  const cb = /^[A-Za-z_$][\w$]{0,60}$/.test(p.callback || '') ? p.callback : '';
  return cb
    ? ContentService.createTextOutput(cb + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT)
    : ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function add_(d) {
  if (!d || !d.id) throw new Error('Reporte sin ID');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = ss_(), sh = ss.getSheetByName(REP), sp = ss.getSheetByName(PER);
    const iId = H_REP.indexOf('ID'), iReg = H_REP.indexOf('Registrado');
    const n = sh.getLastRow();
    const data = n > 1 ? sh.getRange(2, 1, n - 1, H_REP.length).getValues() : [];
    let row = -1, folio = String(d.folio || 'HE'), registrado = new Date();
    for (let i = 0; i < data.length; i++) {
      if (data[i][iId] === d.id) { row = i + 2; folio = String(data[i][0]); registrado = data[i][iReg] || registrado; break; }
    }
    if (row < 0) { // folio consecutivo único entre todos los usuarios
      const base = folio.replace(/-\d+$/, '');
      let max = 0;
      data.forEach(r => {
        const f = String(r[0]);
        if (f.indexOf(base + '-') === 0) { const k = parseInt(f.slice(base.length + 1), 10); if (k > max) max = k; }
      });
      folio = base + '-' + String(max + 1).padStart(2, '0');
    }
    d.folio = folio;
    delete d.pending;
    const datos = JSON.stringify(d);
    if (datos.length > 49000) throw new Error('El reporte es demasiado largo para guardarse');
    const fecha = toDate_(d.fecha);
    const acts = String(d.actividades || '').split(/\r?\n/).map(s => s.trim()).filter(String).join('; ');
    const user = Session.getActiveUser().getEmail() || '';
    const vals = [folio, fecha, d.tipoDia, d.obraNombre, d.area, d.hFin, d.hReal, num_(d.horas), d.nPers,
      num_(d.hh), d.motivo, d.detalle, acts, d.tipo, d.autorizo, d.elaboro, d.puesto, d.via, user,
      registrado, new Date(), d.id, datos];
    if (row < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, vals.length).setValues([vals]);
    else sh.getRange(row, 1, 1, vals.length).setValues([vals]);

    borrarPersonal_(sp, d.id);
    const rows = (d.personal || []).filter(x => String(x.nombre || '').trim()).map(x => {
      const sal = x.sal || d.hReal;
      return [folio, fecha, d.obraNombre, d.area, x.nombre, x.cat, sal, num_(horas_(d.hFin, sal)), d.motivo, d.autorizo, d.id];
    });
    if (rows.length) sp.getRange(sp.getLastRow() + 1, 1, rows.length, H_PER.length).setValues(rows);
    return { ok: true, folio: folio };
  } finally {
    lock.releaseLock();
  }
}

function list_() {
  const sh = ss_().getSheetByName(REP), n = sh.getLastRow();
  if (n < 2) return { ok: true, items: [] };
  const iU = H_REP.indexOf('Usuario'), iA = H_REP.indexOf('Actualizado'), iD = H_REP.indexOf('Datos');
  const start = Math.max(2, n - 499);
  const vals = sh.getRange(start, 1, n - start + 1, H_REP.length).getValues();
  const items = [];
  vals.forEach(r => {
    try {
      const d = JSON.parse(r[iD]);
      d.folio = String(r[0]);
      d.usuario = r[iU];
      d.ts = r[iA] instanceof Date ? r[iA].toISOString() : String(r[iA]);
      items.push(d);
    } catch (e) { /* fila editada a mano sin datos */ }
  });
  items.reverse();
  return { ok: true, items: items };
}

function del_(id) {
  if (!id) throw new Error('Falta ID');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = ss_(), sh = ss.getSheetByName(REP);
    const n = sh.getLastRow(), iId = H_REP.indexOf('ID') + 1;
    if (n > 1) {
      const ids = sh.getRange(2, iId, n - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) sh.deleteRow(i + 2);
    }
    borrarPersonal_(ss.getSheetByName(PER), id);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function borrarPersonal_(sp, id) {
  const m = sp.getLastRow();
  if (m < 2) return;
  const ids = sp.getRange(2, H_PER.length, m - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) sp.deleteRow(i + 2);
}

function toDate_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
}
function num_(v) { const x = Number(v); return isFinite(x) ? Math.round(x * 100) / 100 : ''; }
function horas_(fin, sal) {
  const t = s => { const m = /^(\d{1,2}):(\d{2})/.exec(String(s || '')); return m ? (+m[1]) * 60 + (+m[2]) : null; };
  const a = t(fin), b = t(sal);
  if (a === null || b === null) return 0;
  let d = b - a; if (d < 0) d += 1440;
  return d / 60;
}
