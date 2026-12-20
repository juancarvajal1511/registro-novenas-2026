// Novena 2026: servicio que recibe los datos del formulario publicado en GitHub Pages
// y los guarda en la hoja "Registro Novena 2026".
const SHEET_ID = '1h0TkBE2m3nXGNuZJveh5OjQqF7SQoJI2a5ygTNkf01Y';
// Clave para corregir edades desde la página. Cámbiala por una que solo sepas tú.
const CLAVE_EDICION = '2026';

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
    if (b.action === 'updateEdad') return json_({ ok: true, result: updateEdad(b.nombre, b.edad, b.clave) });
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
  return { kids, asis, dirs: porDireccion_(asis) };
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

// Junta las direcciones escritas casi igual ("Cra 20#10a61" y "Carrera 20 # 10a-61")
// y devuelve cuántos niños y asistencias hay en cada una, sin nombres.
function claveDir_(d) {
  return String(d || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/^(carreras?|crra|crr|cra|kra|kr)/, 'cra').replace(/^(calle|cale|cal|cll|cl)/, 'cl')
    .replace(/[^a-z0-9]/g, '');
}
function porDireccion_(asis) {
  const dias = {};
  asis.forEach(x => { if (norm_(x.s) === 'si') { const k = norm_(x.n); (dias[k] = dias[k] || new Set()).add(x.d); } });
  const m = {};
  hoja_('Niños').getDataRange().getValues().slice(1).filter(r => String(r[0]).trim()).forEach(r => {
    const k = claveDir_(r[5]) || 'sin';
    const o = m[k] = m[k] || { d: String(r[5] || '').trim() || 'Sin dirección', n: 0, a: 0 };
    o.n++; o.a += (dias[norm_(r[0])] || new Set()).size;
  });
  return Object.keys(m).map(k => m[k]);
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
    // Edad: entero en años, o "0.10" (10 meses) tal como se escribió para menores de un año.
    const edad = /^\d+$/.test(String(k.edad).trim()) ? Number(k.edad) : String(k.edad).trim().replace(',', '.');
    sh.getRange(fila, 1, 1, 8).setValues([[nombre, edad, k.genero, String(k.acudiente).trim(),
      String(k.telefono).trim(), String(k.direccion).trim(), barrioDe_(k.direccion), new Date()]]);
    sh.getRange(fila, 5).setNumberFormat('@');
    if (typeof edad === 'string') sh.getRange(fila, 2).setNumberFormat('@').setValue(edad);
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

function edadValor_(e) {
  const t = String(e || '').trim().replace(',', '.');
  if (!/^\d{1,2}(\.\d{1,2})?$/.test(t)) throw new Error('Edad no válida.');
  return t;
}

function updateEdad(nombre, edad, clave) {
  if (String(clave || '') !== CLAVE_EDICION) throw new Error('Clave incorrecta.');
  const t = edadValor_(edad);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_('Niños');
    const nombres = sh.getRange('A:A').getValues();
    const i = nombres.findIndex((r, j) => j > 0 && norm_(r[0]) === norm_(nombre));
    if (i < 0) throw new Error('No encontré a ' + nombre + '.');
    const celda = sh.getRange(i + 1, 2);
    if (/^\d+$/.test(t)) celda.setNumberFormat('0').setValue(Number(t));
    else celda.setNumberFormat('@').setValue(t);
    return String(nombres[i][0]).trim();
  } finally { lock.releaseLock(); }
}
