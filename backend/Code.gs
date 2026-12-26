/**
 * ============================================================
 *  RIFA DE FIN DE AÑO · Backend en Google Apps Script
 * ============================================================
 *  Este código vive "pegado" a una planilla de Google Sheets.
 *  Guarda las reservas, los comprobantes (en tu Google Drive)
 *  y los resultados del sorteo. Solo tú puedes ver la planilla.
 *
 *  Instalación: ver GUIA.md (pasos 1 a 4).
 * ============================================================
 */

// ⭐⭐⭐ CONFIGURACIÓN (debe coincidir con index.html) ⭐⭐⭐
const CFG = {
  TOTAL_RIFAS: 50,          // cantidad de rifas (talonarios)
  NUMEROS_POR_RIFA: 15,     // números por rifa
  // Después de esta fecha/hora ya no se aceptan reservas (hora de Chile):
  CIERRE_VENTAS: '2026-12-23T21:00:00-03:00',
  // Clave para entrar al panel de administración (cámbiala):
  CLAVE_ADMIN: 'cambia-esta-clave',
  // Carpeta de Drive donde se guardan los comprobantes:
  CARPETA_COMPROBANTES: 'Rifa 2026 · Comprobantes',
  // Tamaño máximo de comprobante (MB):
  MAX_MB: 8,
};
// ⭐⭐⭐ FIN DE LA CONFIGURACIÓN ⭐⭐⭐

const HOJA_RESERVAS = 'Reservas';
const HOJA_EFECTIVO = 'Efectivo pendiente';
const HOJA_SORTEO = 'Sorteo';
const COLS = ['Fecha', 'Número', 'Rifa', 'Nombre', 'Teléfono', 'Pago', 'Estado',
              'Comprobante', 'ID compra', 'Total compra', 'Notas'];
const C = { FECHA: 0, NUM: 1, RIFA: 2, NOMBRE: 3, TEL: 4, PAGO: 5, ESTADO: 6,
            COMP: 7, ID: 8, TOTAL: 9, NOTAS: 10 };
const SORTEO_COLS = ['Orden', 'Premio', 'Número', 'Rifa', 'Nombre', 'Teléfono', 'Fecha'];

/** Ejecuta esta función UNA vez desde el editor (botón ▶ Ejecutar). */
function instalar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let r = ss.getSheetByName(HOJA_RESERVAS) || ss.insertSheet(HOJA_RESERVAS);
  r.getRange(1, 1, 1, COLS.length).setValues([COLS])
    .setFontWeight('bold').setBackground('#173f35').setFontColor('#ffffff');
  r.setFrozenRows(1);
  r.getRange('E:E').setNumberFormat('@');            // teléfono como texto
  r.getRange('J:J').setNumberFormat('$#,##0');
  r.setColumnWidth(4, 200); r.setColumnWidth(8, 220);

  let e = ss.getSheetByName(HOJA_EFECTIVO) || ss.insertSheet(HOJA_EFECTIVO);
  e.clear();
  e.getRange('A1').setFormula(
    // (setFormula usa siempre comas y nombres en inglés, sin importar el idioma de la planilla)
    '=IFERROR(QUERY(Reservas!A:K, "select D, E, B, C, J, A, I where F = \'Efectivo\' and G <> \'Pagado\' order by E, B", 1), "Nadie debe efectivo")'
  );
  e.setFrozenRows(1);

  let s = ss.getSheetByName(HOJA_SORTEO) || ss.insertSheet(HOJA_SORTEO);
  s.getRange(1, 1, 1, SORTEO_COLS.length).setValues([SORTEO_COLS])
    .setFontWeight('bold').setBackground('#173f35').setFontColor('#ffffff');
  s.setFrozenRows(1);
  s.getRange('F:F').setNumberFormat('@');

  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 3) ss.deleteSheet(hoja1);
  carpeta_();
  Logger.log('Listo ✅  Ahora: Implementar → Nueva implementación → Aplicación web.');
}

// ------------------------------------------------------------ HTTP
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'estado';
  try {
    if (action === 'estado') return json_(estadoPublico_());
    return json_({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'Solicitud inválida' }); }
  try {
    switch (body.action) {
      case 'reservar': return json_(reservar_(body));
      case 'admin_listar': admin_(body); return json_(adminListar_());
      case 'admin_estado': admin_(body); return json_(adminEstado_(body));
      case 'admin_liberar': admin_(body); return json_(adminLiberar_(body));
      case 'admin_sortear': admin_(body); return json_(adminSortear_(body));
      case 'admin_reiniciar_sorteo': admin_(body); return json_(adminReiniciar_());
      default: return json_({ ok: false, error: 'Acción desconocida' });
    }
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  }
}

// ------------------------------------------------------------ Público
function estadoPublico_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('estado');
  if (hit) return JSON.parse(hit);
  const vendidos = filas_().map(f => ({ n: Number(f[C.NUM]), nombre: String(f[C.NOMBRE]) }));
  const ganadores = filasSorteo_().map(f => ({
    orden: Number(f[0]), premio: String(f[1]), n: Number(f[2]), nombre: String(f[4]) }));
  const out = { ok: true, vendidos, ganadores, cerrado: cerrado_() };
  try { cache.put('estado', JSON.stringify(out), 15); } catch (err) {}
  return out;
}

function reservar_(b) {
  if (cerrado_() && b.clave !== CFG.CLAVE_ADMIN) throw new Error('La venta de números ya cerró.');
  const max = CFG.TOTAL_RIFAS * CFG.NUMEROS_POR_RIFA;
  const items = Array.isArray(b.numeros) ? b.numeros : [];
  if (!items.length || items.length > max) throw new Error('No elegiste números.');
  const vistos = {};
  items.forEach(it => {
    const n = Number(it.n);
    if (!Number.isInteger(n) || n < 1 || n > max) throw new Error('Número inválido: ' + it.n);
    if (vistos[n]) throw new Error('Número repetido: ' + n);
    vistos[n] = true;
    it.nombre = limpiar_(it.nombre, 60);
    if (it.nombre.length < 2) throw new Error('Falta el nombre del número ' + n);
  });
  const tel = limpiar_(b.telefono, 20);
  if (tel.replace(/\D/g, '').length < 8) throw new Error('Teléfono inválido.');
  const pago = b.pago === 'efectivo' ? 'Efectivo' : 'Transferencia';
  if (pago === 'Transferencia' && !(b.archivo && b.archivo.base64))
    throw new Error('Adjunta el comprobante de transferencia.');

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ocupados = {};
    filas_().forEach(f => ocupados[Number(f[C.NUM])] = true);
    const choque = items.map(it => Number(it.n)).filter(n => ocupados[n]);
    if (choque.length) return { ok: false, error: 'ocupados', ocupados: choque };

    let link = '';
    if (pago === 'Transferencia') {
      const bytes = Utilities.base64Decode(b.archivo.base64);
      if (bytes.length > CFG.MAX_MB * 1024 * 1024) throw new Error('El comprobante pesa demasiado.');
      const tipo = /^(image\/(png|jpeg|webp|heic|gif)|application\/pdf)$/.test(b.archivo.tipo)
        ? b.archivo.tipo : 'application/octet-stream';
      const nombreArchivo = Utilities.formatDate(new Date(), 'America/Santiago', 'yyyyMMdd-HHmm') +
        ' · ' + items[0].nombre + ' · ' + items.map(i => i.n).join('-') ;
      const file = carpeta_().createFile(Utilities.newBlob(bytes, tipo, nombreArchivo.slice(0, 120)));
      link = file.getUrl();
    }
    const id = 'C' + Date.now().toString(36).toUpperCase();
    const ahora = new Date();
    const estado = pago === 'Efectivo' ? 'Pendiente' : 'Por verificar';
    const total = Number(b.total) || '';
    const filas = items.map((it, i) => [
      ahora, Number(it.n), Math.ceil(Number(it.n) / CFG.NUMEROS_POR_RIFA), it.nombre,
      tel, pago, estado, link, id, i === 0 ? total : '', ''
    ]);
    const sh = hoja_(HOJA_RESERVAS);
    sh.getRange(sh.getLastRow() + 1, 1, filas.length, COLS.length).setValues(filas);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('estado');
    return { ok: true, id };
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------ Admin
function admin_(b) {
  if (!b.clave || String(b.clave) !== CFG.CLAVE_ADMIN) throw new Error('Clave incorrecta');
}

function adminListar_() {
  const reservas = filas_().map(f => ({
    fecha: f[C.FECHA] instanceof Date ? f[C.FECHA].toISOString() : String(f[C.FECHA]),
    n: Number(f[C.NUM]), nombre: String(f[C.NOMBRE]), telefono: String(f[C.TEL]),
    pago: String(f[C.PAGO]), estado: String(f[C.ESTADO]), comprobante: String(f[C.COMP]),
    id: String(f[C.ID]), total: Number(f[C.TOTAL]) || 0,
  }));
  const ganadores = filasSorteo_().map(f => ({
    orden: Number(f[0]), premio: String(f[1]), n: Number(f[2]), nombre: String(f[4]), telefono: String(f[5]) }));
  return { ok: true, reservas, ganadores, planilla: SpreadsheetApp.getActiveSpreadsheet().getUrl() };
}

/** Cambia el estado de una compra completa (por ID) o de números sueltos. */
function adminEstado_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = hoja_(HOJA_RESERVAS);
    const data = sh.getDataRange().getValues();
    const nums = (b.numeros || []).map(Number);
    let cambios = 0;
    for (let r = 1; r < data.length; r++) {
      const hit = b.id ? String(data[r][C.ID]) === String(b.id) : nums.indexOf(Number(data[r][C.NUM])) >= 0;
      if (hit) { sh.getRange(r + 1, C.ESTADO + 1).setValue(b.estado || 'Pagado'); cambios++; }
    }
    CacheService.getScriptCache().remove('estado');
    return { ok: true, cambios };
  } finally { lock.releaseLock(); }
}

/** Borra las filas (libera los números) de una compra o de números sueltos. */
function adminLiberar_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = hoja_(HOJA_RESERVAS);
    const data = sh.getDataRange().getValues();
    const nums = (b.numeros || []).map(Number);
    let borradas = 0;
    for (let r = data.length - 1; r >= 1; r--) {
      const hit = b.id ? String(data[r][C.ID]) === String(b.id) : nums.indexOf(Number(data[r][C.NUM])) >= 0;
      if (hit) { sh.deleteRow(r + 1); borradas++; }
    }
    CacheService.getScriptCache().remove('estado');
    return { ok: true, borradas };
  } finally { lock.releaseLock(); }
}

/**
 * Sortea UN premio. El navegador envía el orden y el nombre del premio
 * (la lista de premios vive en index.html). Si ese premio ya se sorteó,
 * devuelve el mismo ganador (no se puede "repetir hasta que salga otro").
 */
function adminSortear_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const orden = Number(b.orden);
    const previos = filasSorteo_();
    const ya = previos.filter(f => Number(f[0]) === orden)[0];
    if (ya) return { ok: true, repetido: true, ganador: { orden, premio: String(ya[1]), n: Number(ya[2]), nombre: String(ya[4]), telefono: String(ya[5]) } };

    const yaGanaron = {};
    previos.forEach(f => yaGanaron[Number(f[2])] = true);
    let candidatas = filas_().filter(f => !yaGanaron[Number(f[C.NUM])]);
    if (b.soloPagados) candidatas = candidatas.filter(f => String(f[C.ESTADO]) === 'Pagado');
    if (!candidatas.length) throw new Error('No quedan números para sortear.');

    const f = candidatas[aleatorio_(candidatas.length)];
    const g = { orden, premio: limpiar_(b.premio, 140), n: Number(f[C.NUM]), nombre: String(f[C.NOMBRE]), telefono: String(f[C.TEL]) };
    const sh = hoja_(HOJA_SORTEO);
    // Teléfono como texto: si no, Sheets lee "+56 9..." como fórmula y muestra #ERROR!
    const fila = sh.getLastRow() + 1;
    sh.getRange(fila, 6).setNumberFormat('@');
    sh.getRange(fila, 1, 1, SORTEO_COLS.length).setValues([[g.orden, g.premio, g.n, Math.ceil(g.n / CFG.NUMEROS_POR_RIFA), g.nombre, g.telefono, new Date()]]);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('estado');
    return { ok: true, ganador: g };
  } finally { lock.releaseLock(); }
}

function adminReiniciar_() {
  const sh = hoja_(HOJA_SORTEO);
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  CacheService.getScriptCache().remove('estado');
  return { ok: true };
}

// ------------------------------------------------------------ Utilidades
function hoja_(nombre) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!sh) throw new Error('Falta la hoja "' + nombre + '". Ejecuta instalar() primero.');
  return sh;
}
function filas_() {
  const sh = hoja_(HOJA_RESERVAS);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().filter(f => f[C.NUM] !== '');
}
function filasSorteo_() {
  const sh = hoja_(HOJA_SORTEO);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, SORTEO_COLS.length).getValues().filter(f => f[0] !== '');
}
function carpeta_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CARPETA_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(CFG.CARPETA_COMPROBANTES);
  props.setProperty('CARPETA_ID', f.getId());
  return f;
}
function cerrado_() { return new Date() > new Date(CFG.CIERRE_VENTAS); }
function limpiar_(s, max) { return String(s == null ? '' : s).replace(/[\u0000-\u001f<>]/g, '').trim().slice(0, max); }
/** Entero aleatorio en [0, n) usando bytes criptográficos de Google. */
function aleatorio_(n) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now() + Math.random());
  let x = 0;
  for (let i = 0; i < 6; i++) x = x * 256 + (bytes[i] & 255);
  return Math.floor((x / Math.pow(2, 48)) * n);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
