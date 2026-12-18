// Novena 2026: servicio que recibe los datos del formulario publicado en GitHub Pages
// y los guarda en la hoja "Registro Novena 2026".
const SHEET_ID = '1h0TkBE2m3nXGNuZJveh5OjQqF7SQoJI2a5ygTNkf01Y';

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// GET: devuelve la lista de niños (solo nombre, edad y género) y la asistencia.
function doGet() {
  try { return json_({ ok: true, data: getData() }); }
  catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

// POST: {action: "addKid", kid: {...}} o {action: "addAsistencia", dia, nombres}
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    if (b.action === 'addKid') return json_({ ok: true, result: addKid(b.kid || {}) });
    if (b.action === 'addAsistencia') return json_({ ok: true, result: addAsistencia(b.dia, b.nombres) });
    return json_({ ok: false, error: 'Acción no válida.' });
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

function hoja_(nombre) {
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName(nombre);
}

function norm_(s) {
  return String(s || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

function siguienteFila_(sh) {
  return Math.max(2, sh.getLastRow() + 1);
}

// Solo devuelve nombre, edad, género y barrio: los teléfonos y direcciones no salen de la hoja.
function getData() {
  const kids = hoja_('Niños').getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim())
    .map(r => ({ n: String(r[0]).trim(), e: r[1], g: r[2], b: String(r[6] || '').trim() }));
  const asis = hoja_('Asistencia').getDataRange().getValues().slice(1)
    .filter(r => String(r[2]).trim())
    .map(r => ({ d: Number(r[1]), n: String(r[2]).trim(), s: r[3] }));
  return { kids, asis };
}

// El barrio no se pide: se saca de la dirección. Si no se reconoce queda "Sin barrio"
// y se puede corregir a mano en la columna Barrio de la hoja.
const BARRIOS_ = [['loma', 'Loma de la Cruz'], ['mayo', 'Primero de Mayo'], ['calixto', 'Calixto'],
  ['libertad', 'La Libertad'], ['agosto', 'Siete de Agosto'], ['gardin', 'Gardín'], ['jardin', 'Jardín'],
  ['gaitana', 'La Gaitana'], ['timanco', 'Timanco'], ['margarita', 'Las Margaritas'], ['villa marcela', 'Villa Marcela']];
function barrioDe_(dir) {
  const t = norm_(dir).replace(/,/g, 'n');
  for (const [k, v] of BARRIOS_) if (t.includes(k)) return v;
  return 'Sin barrio';
}

function addKid(k) {
  const nombre = String(k.nombre || '').trim().replace(/\s+/g, ' ');
  if (!nombre || !k.edad || !k.genero || !k.acudiente || !k.telefono || !k.direccion) throw new Error('Faltan datos.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_('Niños');
    const ya = sh.getRange('A:A').getValues().some(r => norm_(r[0]) === norm_(nombre));
    if (ya) throw new Error(nombre + ' ya está registrado.');
    const fila = siguienteFila_(sh);
    sh.getRange(fila, 1, 1, 8).setValues([[nombre, Number(k.edad), k.genero, String(k.acudiente).trim(),
      String(k.telefono).trim(), String(k.direccion).trim(), barrioDe_(k.direccion), new Date()]]);
    sh.getRange(fila, 5).setNumberFormat('@');
    return nombre;
  } finally { lock.releaseLock(); }
}

function addAsistencia(dia, nombres) {
  dia = Number(dia);
  if (!(dia >= 1 && dia <= 9) || !Array.isArray(nombres) || !nombres.length) throw new Error('Datos incompletos.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_('Asistencia');
    const ya = new Set(sh.getDataRange().getValues().slice(1)
      .filter(r => Number(r[1]) === dia && norm_(r[3]) === 'si').map(r => norm_(r[2])));
    const nuevos = nombres.map(n => String(n).trim()).filter(n => n && !ya.has(norm_(n)));
    if (!nuevos.length) return 0;
    const year = new Date().getFullYear();
    const fecha = new Date(year, 11, 15 + dia);
    const fila = siguienteFila_(sh);
    sh.getRange(fila, 1, nuevos.length, 4).setValues(nuevos.map(n => [fecha, dia, n, 'Sí']));
    return nuevos.length;
  } finally { lock.releaseLock(); }
}
