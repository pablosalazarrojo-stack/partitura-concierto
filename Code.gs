/**
 * La partitura del equipo — servidor (Google Apps Script).
 * Guarda cuentas y respuestas en una hoja de Google privada y manda el correo para recuperar la contraseña.
 * Publicar como aplicación web: «Ejecutar como: yo», «Quién tiene acceso: cualquier usuario».
 * La llave del contenido la genera setup() y vive solo en Propiedades del script (CONTENT_KEY); se entrega una sola vez (exportKey).
 */

const HOJAS = {
  usuarios: ['Fecha', 'Nombre', 'Email', 'Salt', 'Hash'],
  sesiones: ['Token', 'Email', 'Fecha'],
  respuestas: ['Actualizado', 'Nombre', 'Email', 'Pregunta', 'Clave', 'Respuesta'],
};
const NOMBRES = { usuarios: 'Usuarios', sesiones: 'Sesiones', respuestas: 'Respuestas' };

const PREGUNTAS = {
  lista_for: 'Taller · Lo que defendemos (lista)',
  lista_ag: 'Taller · Contra lo que nos plantamos (lista)',
  frase: 'Taller · Completa la frase',
  salde_calif: 'Manifiesto SALDE · calificación de los 5 compromisos (1 a 5)',
  manifiesto_frases: 'Manifiesto · frases para agregar',
  regla_0: 'Regla básica · Reuniones', regla_1: 'Regla básica · Qué se discute dónde',
  regla_2: 'Regla básica · Conflictos', regla_3: 'Regla básica · Comunicación',
  regla_4: 'Regla básica · Stakeholders externos', regla_5: 'Regla básica · Decisiones finales',
  encuadre_porque: 'Encuadre · Cultura: nuestro porqué',
  encuadre_que: 'Encuadre · Estrategia: nuestro qué',
  encuadre_como: 'Encuadre · Tácticas: nuestro cómo',
};

/* Correr una vez desde el editor: crea la hoja privada. */
function setup() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('SHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : null;
  if (!ss) { ss = SpreadsheetApp.create('La partitura del equipo - cuentas y respuestas'); p.setProperty('SHEET_ID', ss.getId()); }
  Object.keys(HOJAS).forEach(k => {
    let sh = ss.getSheetByName(NOMBRES[k]);
    if (!sh) sh = ss.insertSheet(NOMBRES[k]);
    sh.getRange(1, 1, 1, HOJAS[k].length).setValues([HOJAS[k]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Hoja 1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  if (!p.getProperty('CONTENT_KEY')) p.setProperty('CONTENT_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  return ss.getUrl();
}

function doGet() { return out({ ok: true, msg: 'La partitura del equipo: servidor activo' }); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const f = { register, login, forgot, reset, me, save, logout, exportKey, admin }[d.action];
    if (!f) return out({ ok: false, error: 'Acción desconocida' });
    return out(f(d));
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet(k) { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(NOMBRES[k]); }
function clean(s, n) { return String(s == null ? '' : s).trim().slice(0, n || 200); }
function normEmail(s) { return clean(s, 120).toLowerCase(); }
function okEmail(s) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s); }

function hash(pw, salt) {
  let h = salt + '|' + pw;
  for (let i = 0; i < 2000; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8));
  }
  return h;
}

function findUser(email) {
  const sh = sheet('usuarios'), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][2]).toLowerCase() === email) return { row: i + 1, nombre: v[i][1], salt: v[i][3], hash: v[i][4] };
  return null;
}

function newSession(email) {
  const t = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  sheet('sesiones').appendRow([t, email, new Date()]);
  return t;
}

function session(token) {
  token = clean(token, 100);
  if (!token) return null;
  const v = sheet('sesiones').getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === token) return String(v[i][1]);
  return null;
}

function welcome(email, nombre, token) {
  return { ok: true, token, name: nombre, email, key: PropertiesService.getScriptProperties().getProperty('CONTENT_KEY') };
}

function register(d) {
  const nombre = clean(d.name, 80), email = normEmail(d.email), pw = String(d.password || '');
  if (nombre.length < 2) return { ok: false, error: 'Escribe tu nombre.' };
  if (!okEmail(email)) return { ok: false, error: 'Ese correo no parece válido.' };
  if (pw.length < 4) return { ok: false, error: 'La contraseña debe tener al menos 4 caracteres.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (findUser(email)) return { ok: false, error: 'Ese correo ya tiene cuenta. Entra con tu contraseña.', exists: true };
    const salt = Utilities.getUuid();
    sheet('usuarios').appendRow([new Date(), nombre, email, salt, hash(pw, salt)]);
    return welcome(email, nombre, newSession(email));
  } finally { lock.releaseLock(); }
}

function login(d) {
  const email = normEmail(d.email), u = findUser(email);
  if (!u || hash(String(d.password || ''), u.salt) !== u.hash) return { ok: false, error: 'Correo o contraseña incorrectos.' };
  return welcome(email, u.nombre, newSession(email));
}

function forgot(d) {
  const email = normEmail(d.email), u = findUser(email);
  if (u) {
    const code = String(Math.floor(100000 + Math.random() * 900000));
    CacheService.getScriptCache().put('reset:' + email, code, 1800);
    MailApp.sendEmail({
      to: email,
      name: 'La partitura del equipo',
      subject: 'Tu código para cambiar la contraseña',
      body: 'Hola, ' + String(u.nombre).split(' ')[0] + '.\n\nTu código para cambiar la contraseña de «La partitura del equipo» es: ' + code +
        '\n\nEscríbelo en la página junto con tu nueva contraseña. Vale por 30 minutos.\n\nSi no lo pediste, ignora este correo.',
    });
  }
  return { ok: true };
}

function reset(d) {
  const email = normEmail(d.email), code = clean(d.code, 10), pw = String(d.password || '');
  const c = CacheService.getScriptCache(), k = 'reset:' + email;
  if (!code || c.get(k) !== code) return { ok: false, error: 'El código no es correcto o ya venció.' };
  if (pw.length < 4) return { ok: false, error: 'La contraseña debe tener al menos 4 caracteres.' };
  const u = findUser(email);
  if (!u) return { ok: false, error: 'El código no es correcto o ya venció.' };
  const salt = Utilities.getUuid();
  sheet('usuarios').getRange(u.row, 4, 1, 2).setValues([[salt, hash(pw, salt)]]);
  c.remove(k);
  return welcome(email, u.nombre, newSession(email));
}

function me(d) {
  const email = session(d.token);
  if (!email) return { ok: false, error: 'Tu sesión terminó. Entra de nuevo.', expired: true };
  const u = findUser(email);
  const v = sheet('respuestas').getDataRange().getValues(), answers = {};
  for (let i = 1; i < v.length; i++) if (String(v[i][2]) === email) answers[v[i][4]] = v[i][5];
  const r = welcome(email, u ? u.nombre : '', d.token);
  r.answers = answers;
  return r;
}

function save(d) {
  const email = session(d.token);
  if (!email) return { ok: false, error: 'Tu sesión terminó. Entra de nuevo.', expired: true };
  const clave = clean(d.key, 40);
  if (!PREGUNTAS[clave]) return { ok: false, error: 'Pregunta desconocida.' };
  const valor = clean(d.value, 5000);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet('respuestas'), v = sh.getDataRange().getValues(), u = findUser(email);
    const fila = [new Date(), u ? u.nombre : '', email, PREGUNTAS[clave], clave, valor];
    for (let i = 1; i < v.length; i++) if (String(v[i][2]) === email && v[i][4] === clave) { sh.getRange(i + 1, 1, 1, fila.length).setValues([fila]); return { ok: true }; }
    sh.appendRow(fila);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* Administrador: con el código (Propiedad ADMIN_CODE) ve las respuestas de todos. Bloquea 15 min tras 5 intentos fallidos. */
function admin(d) {
  const c = CacheService.getScriptCache(), fails = Number(c.get('admin_fails') || 0);
  if (fails >= 5) return { ok: false, error: 'Demasiados intentos. Espera 15 minutos.' };
  const code = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE');
  if (!code || clean(d.code, 40) !== code) { c.put('admin_fails', String(fails + 1), 900); return { ok: false, error: 'Código incorrecto.' }; }
  c.remove('admin_fails');
  const us = sheet('usuarios').getDataRange().getValues().slice(1).map(r => ({ fecha: r[0], nombre: r[1], email: r[2] }));
  const rs = sheet('respuestas').getDataRange().getValues().slice(1).map(r => ({ fecha: r[0], nombre: r[1], email: r[2], clave: r[4], valor: r[5] }));
  return { ok: true, usuarios: us, respuestas: rs, preguntas: PREGUNTAS };
}

/* Entrega la llave del contenido una sola vez, para cifrar la página al publicarla. */
function exportKey() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('KEY_EXPORTED')) return { ok: false, error: 'Ya se entregó.' };
  p.setProperty('KEY_EXPORTED', String(new Date()));
  return { ok: true, key: p.getProperty('CONTENT_KEY') };
}

function logout(d) {
  const token = clean(d.token, 100), sh = sheet('sesiones'), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (v[i][0] === token) sh.deleteRow(i + 1);
  return { ok: true };
}
