/**
 * Agrupación Musical Cautivo · Toledo
 * Servidor de la app de gestión (Google Apps Script).
 *
 * Se pega en la hoja de cálculo (Extensiones > Apps Script) de la cuenta
 * amcautivo.toledo@gmail.com. Todos los datos se guardan en esa hoja y las
 * partituras en una carpeta de Google Drive de la misma cuenta.
 *
 * Antes de implementar, rellena CLIENT_ID con el ID de cliente OAuth de Google
 * (el mismo que pones en config.js de la web) y ejecuta una vez «configurar».
 */

const CLIENT_ID = '1004009253105-g4vsfguodrcv44rplu1gc0kr70mtbmjf.apps.googleusercontent.com';
const CARPETA_PARTITURAS = 'Partituras AM Cautivo';
const MAX_BYTES = 20 * 1024 * 1024;

const HOJAS = {
  Componentes: ['email', 'nombre', 'apellidos', 'dni', 'nacimiento', 'telefono', 'emailContacto', 'direccion', 'localidad', 'cp', 'emergencia', 'ingreso', 'voz', 'chaqueta', 'talla', 'instrumento', 'instdesc', 'obs', 'alta', 'actualizado', 'cargo'],
  Gestores: ['email', 'nota'],
  Eventos: ['id', 'tipo', 'titulo', 'fecha', 'hora', 'horaFin', 'lugar', 'uniformidad', 'notas', 'voces', 'creado'],
  Respuestas: ['eventoId', 'email', 'evento', 'componente', 'respuesta', 'motivoTipo', 'motivo', 'fecha', 'transporte', 'acompanante'],
  Asistencia: ['eventoId', 'email', 'evento', 'componente', 'estado', 'marcadoPor', 'fecha'],
  Partituras: ['id', 'obra', 'voz', 'fileId', 'nombre', 'bytes', 'subida'],
  Config: ['clave', 'valor']
};

const VIENTO = ['Trompeta 1º', 'Trompeta 2º', 'Trompeta 3º', 'Corneta', 'Trombón', 'Trombón de pistones', 'Bombardino', 'Bombardino en Sib', 'Tuba', 'Tuba en Sib'];
const PERC = ['Lira', 'Caja', 'Tambor', 'Bombo', 'Platillos'];
const SINPART = 'Banderín – escoltas';
const VOCES = VIENTO.concat(PERC, [SINPART]);
const TODAS = 'Todas las voces';
const GPERC = 'Percusión';
const CARGOS = ['Componente', 'Presidente', 'Vicepresidente', 'Secretario/RRSS', 'Tesorero', 'Protocolo', 'Comunicación', 'Uniformidad', 'Instrumentos', 'Dirección Musical'];
function esJunta_(c) { return !!c && c !== 'Componente' && CARGOS.indexOf(c) >= 0; }
const ESTADOS = { p: 'Presente', f: 'Falta', j: 'Justificada' };

/* ------------------------------------------------------------------ */
/* Configuración inicial: ejecútala una vez desde el editor.           */
/* ------------------------------------------------------------------ */
function configurar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Europe/Madrid');
  Object.keys(HOJAS).forEach(function (n) {
    let sh = ss.getSheetByName(n);
    if (!sh) sh = ss.insertSheet(n);
    const cab = HOJAS[n];
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#181A1F').setFontColor('#F3F4F6');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), cab.length).setNumberFormat('@');
  });
  const def = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  validaciones_();
  carpeta_();
  Logger.log('Listo. Ahora: Implementar > Nueva implementación > Aplicación web.');
}

function validaciones_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Componentes');
  const cab = HOJAS.Componentes, n = sh.getMaxRows() - 1;
  const lista = function (col, valores) {
    const regla = SpreadsheetApp.newDataValidation().requireValueInList(valores, true).setAllowInvalid(false).build();
    sh.getRange(2, cab.indexOf(col) + 1, n, 1).setDataValidation(regla);
  };
  lista('voz', VOCES);
  lista('chaqueta', ['propiedad', 'cesion']);
  lista('instrumento', ['propiedad', 'cesion']);
  lista('cargo', CARGOS);
}

/* ------------------------------------------------------------------ */
/* Entrada de la API                                                    */
/* ------------------------------------------------------------------ */
function doGet() {
  return json_({ ok: true, app: 'AM Cautivo', msg: 'API activa' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const email = verificar_(req.token);
    const yo = quienSoy_(email);
    if (!yo.acceso) return json_({ ok: false, error: 'sin_acceso', email: email });
    const fn = ACCIONES[req.action];
    if (!fn) return json_({ ok: false, error: 'accion_desconocida' });
    if (fn.gestor && !yo.gestor) return json_({ ok: false, error: 'solo_gestores' });
    const lock = LockService.getScriptLock();
    if (fn.escribe) lock.waitLock(20000);
    try {
      return json_({ ok: true, data: fn.run(req, yo) });
    } finally {
      if (fn.escribe) lock.releaseLock();
    }
  } catch (err) {
    const m = String(err && err.message || err);
    return json_({ ok: false, error: m.indexOf('token') >= 0 ? 'token' : 'error', detalle: m });
  }
}

const ACCIONES = {
  cargar: { run: cargar_ },
  guardarFicha: { escribe: true, run: guardarFicha_ },
  responder: { escribe: true, run: responder_ },
  responderPor: { escribe: true, gestor: true, run: responderPor_ },
  guardarEvento: { escribe: true, gestor: true, run: guardarEvento_ },
  borrarEvento: { escribe: true, gestor: true, run: borrarEvento_ },
  marcar: { escribe: true, gestor: true, run: marcar_ },
  subirPartitura: { escribe: true, gestor: true, run: subirPartitura_ },
  borrarPartitura: { escribe: true, gestor: true, run: borrarPartitura_ },
  altas: { escribe: true, gestor: true, run: altas_ },
  baja: { escribe: true, gestor: true, run: baja_ },
  guardarConfig: { escribe: true, gestor: true, run: guardarConfig_ },
  gestores: { escribe: true, gestor: true, run: gestores_ }
};

/* ------------------------------------------------------------------ */
/* Identidad                                                            */
/* ------------------------------------------------------------------ */
function verificar_(token) {
  if (!token) throw new Error('token ausente');
  const cache = CacheService.getScriptCache();
  const key = 't' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  const c = cache.get(key);
  if (c) return c;
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('token no válido');
  const info = JSON.parse(r.getContentText());
  if (info.aud !== CLIENT_ID) throw new Error('token de otra aplicación');
  if (String(info.email_verified) !== 'true') throw new Error('token sin correo verificado');
  if (Number(info.exp) * 1000 < Date.now()) throw new Error('token caducado');
  const email = String(info.email).toLowerCase();
  const ttl = Math.max(60, Math.min(1500, Number(info.exp) - Math.floor(Date.now() / 1000) - 30));
  cache.put(key, email, ttl);
  return email;
}

function propietario_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function quienSoy_(email) {
  const fila = filas_('Componentes').filter(function (c) { return c.email === email; })[0];
  const comp = !!fila;
  const gest = email === propietario_() || filas_('Gestores').some(function (g) { return g.email === email; });
  const junta = comp && esJunta_(fila.cargo);
  return { email: email, gestor: gest, junta: junta, ver: gest || junta, acceso: gest || comp };
}

/* ------------------------------------------------------------------ */
/* Lectura                                                              */
/* ------------------------------------------------------------------ */
function cargar_(req, yo) {
  asignarIdsSinCorreo_();
  const comps = filas_('Componentes');
  const mia = comps.filter(function (c) { return c.email === yo.email; })[0] || { email: yo.email };
  const cfg = {};
  filas_('Config').forEach(function (r) { cfg[r.clave] = r.valor; });
  let partituras = filas_('Partituras');
  let resp = filas_('Respuestas');
  let asis = filas_('Asistencia');
  let miembros = comps;
  if (!yo.ver) {
    partituras = partituras.filter(function (p) { return vePartitura_(p.voz, mia.voz); });
    resp = resp.filter(function (r) { return r.email === yo.email; });
    asis = asis.filter(function (a) { return a.email === yo.email; });
    miembros = [mia];
  }
  return {
    yo: { email: yo.email, gestor: yo.gestor, junta: yo.junta, propietario: yo.email === propietario_() },
    cfg: cfg,
    miembros: miembros,
    gestores: yo.ver ? listaGestores_(comps) : [],
    eventos: filas_('Eventos').map(function (e) { e.voces = e.voces ? e.voces.split('|') : []; return e; }),
    respuestas: resp.map(function (r) { return { eventoId: r.eventoId, email: r.email, e: r.respuesta === 'Asistirá' ? 'si' : 'no', t: r.motivoTipo, m: r.motivo, tr: r.transporte === 'Bus de la banda' ? 'bus' : r.transporte === 'Medios propios' ? 'propio' : '', ac: r.acompanante }; }),
    asistencia: asis.map(function (a) { return { eventoId: a.eventoId, email: a.email, v: { Presente: 'p', Falta: 'f', Justificada: 'j' }[a.estado] }; }),
    partituras: partituras,
    hoja: yo.gestor ? SpreadsheetApp.getActive().getUrl() : ''
  };
}

function listaGestores_(comps) {
  const out = [{ email: propietario_(), origen: 'propietario' }];
  filas_('Gestores').forEach(function (g) { out.push({ email: g.email, origen: 'lista' }); });
  const vistos = {};
  return out.filter(function (g) { if (vistos[g.email]) return false; vistos[g.email] = true; return true; });
}

function vePartitura_(vozPartitura, vozComp) {
  if (!vozComp || vozComp === SINPART) return false;
  return vozPartitura === TODAS || vozPartitura === vozComp || (vozPartitura === GPERC && PERC.indexOf(vozComp) >= 0);
}

/* ------------------------------------------------------------------ */
/* Escritura                                                            */
/* ------------------------------------------------------------------ */
const CAMPOS_FICHA = ['nombre', 'apellidos', 'dni', 'nacimiento', 'telefono', 'emailContacto', 'direccion', 'localidad', 'cp', 'emergencia', 'ingreso', 'voz', 'chaqueta', 'talla', 'instrumento', 'instdesc', 'obs'];

function guardarFicha_(req, yo) {
  const email = String(req.email || yo.email).toLowerCase();
  if (email !== yo.email && !yo.gestor) throw new Error('Solo puedes editar tu ficha');
  const f = req.ficha || {};
  if (!txt_(f.nombre)) throw new Error('El nombre es obligatorio');
  if (VOCES.indexOf(f.voz) < 0) throw new Error('Voz no válida');
  const fila = { email: email, actualizado: ahora_() };
  CAMPOS_FICHA.forEach(function (k) { fila[k] = txt_(f[k]); });
  if (['propiedad', 'cesion', ''].indexOf(fila.chaqueta) < 0) fila.chaqueta = '';
  if (['propiedad', 'cesion', ''].indexOf(fila.instrumento) < 0) fila.instrumento = '';
  const prev = filas_('Componentes').filter(function (c) { return c.email === email; })[0];
  if (!prev && !yo.gestor) throw new Error('No estás dado de alta');
  fila.alta = prev ? prev.alta : ahora_();
  if (yo.gestor && CARGOS.indexOf(f.cargo) >= 0) fila.cargo = f.cargo;
  else fila.cargo = prev && prev.cargo ? prev.cargo : 'Componente';
  upsert_('Componentes', ['email'], fila);
  return fila;
}

function responder_(req, yo) {
  const ev = filas_('Eventos').filter(function (e) { return e.id === req.eventoId; })[0];
  if (!ev) throw new Error('El evento ya no existe');
  const si = req.e === 'si';
  if (!si && !txt_(req.m)) throw new Error('Indica el motivo');
  const comp = filas_('Componentes').filter(function (c) { return c.email === yo.email; })[0] || {};
  let tr = '', ac = '';
  if (si && ev.tipo === 'actuacion') {
    tr = req.tr === 'bus' ? 'Bus de la banda' : req.tr === 'propio' ? 'Medios propios' : '';
    if (!tr) throw new Error('Indica si vas en el bus de la banda o por tus medios');
    ac = txt_(req.ac).slice(0, 120);
    if (!ac && esMenor_(comp.nacimiento, ev.fecha)) throw new Error('Indica el nombre del acompañante');
  }
  upsert_('Respuestas', ['eventoId', 'email'], {
    transporte: tr, acompanante: ac,
    eventoId: ev.id, email: yo.email, evento: ev.fecha + ' · ' + (ev.titulo || ev.tipo),
    componente: ((comp.nombre || '') + ' ' + (comp.apellidos || '')).trim() || yo.email,
    respuesta: si ? 'Asistirá' : 'No asistirá', motivoTipo: si ? '' : txt_(req.t), motivo: si ? '' : txt_(req.m).slice(0, 500), fecha: ahora_()
  });
  return true;
}

function esMenor_(nacimiento, fecha) {
  const n = /^(\d{4})-(\d{2})-(\d{2})$/.exec(nacimiento || ''), f = /^(\d{4})-(\d{2})-(\d{2})$/.exec(fecha || '');
  if (!n || !f) return false;
  let edad = Number(f[1]) - Number(n[1]);
  if (f[2] + f[3] < n[2] + n[3]) edad--;
  return edad < 18;
}

function guardarEvento_(req) {
  const lista = Array.isArray(req.eventos) ? req.eventos : [req.evento];
  return lista.slice(0, 60).map(function (e) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(e.fecha || '')) throw new Error('Fecha no válida');
    const fila = {
      id: e.id || Utilities.getUuid().slice(0, 13), tipo: e.tipo === 'actuacion' ? 'actuacion' : 'ensayo',
      titulo: txt_(e.titulo), fecha: e.fecha, hora: txt_(e.hora), horaFin: txt_(e.horaFin), lugar: txt_(e.lugar),
      uniformidad: txt_(e.uniformidad), notas: txt_(e.notas),
      voces: (e.voces || []).filter(function (v) { return VOCES.indexOf(v) >= 0; }).join('|'), creado: e.creado || ahora_()
    };
    upsert_('Eventos', ['id'], fila);
    return fila.id;
  });
}

function borrarEvento_(req) {
  borrar_('Eventos', function (r) { return r.id === req.id; });
  borrar_('Respuestas', function (r) { return r.eventoId === req.id; });
  borrar_('Asistencia', function (r) { return r.eventoId === req.id; });
  return true;
}

function marcar_(req, yo) {
  const ev = filas_('Eventos').filter(function (e) { return e.id === req.eventoId; })[0];
  if (!ev) throw new Error('El evento ya no existe');
  const comps = filas_('Componentes');
  (req.marcas || []).forEach(function (m) {
    const email = String(m.email).toLowerCase();
    if (!m.v) { borrar_('Asistencia', function (r) { return r.eventoId === ev.id && r.email === email; }); return; }
    const c = comps.filter(function (x) { return x.email === email; })[0] || {};
    upsert_('Asistencia', ['eventoId', 'email'], {
      eventoId: ev.id, email: email, evento: ev.fecha + ' · ' + (ev.titulo || ev.tipo),
      componente: ((c.nombre || '') + ' ' + (c.apellidos || '')).trim() || email,
      estado: ESTADOS[m.v] || '', marcadoPor: yo.email, fecha: ahora_()
    });
  });
  return true;
}

function subirPartitura_(req) {
  if (!txt_(req.obra)) throw new Error('Falta la obra');
  if ([TODAS, GPERC].concat(VIENTO, PERC).indexOf(req.voz) < 0) throw new Error('Voz no válida');
  const bytes = Utilities.base64Decode(req.datos);
  if (bytes.length > MAX_BYTES) throw new Error('Archivo de más de 20 MB');
  const blob = Utilities.newBlob(bytes, req.tipo || 'application/pdf', txt_(req.nombre) || 'partitura.pdf');
  const file = carpeta_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fila = { id: Utilities.getUuid().slice(0, 13), obra: txt_(req.obra), voz: req.voz, fileId: file.getId(), nombre: blob.getName(), bytes: String(bytes.length), subida: ahora_() };
  upsert_('Partituras', ['id'], fila);
  return fila;
}

function borrarPartitura_(req) {
  const p = filas_('Partituras').filter(function (x) { return x.id === req.id; })[0];
  if (p && p.fileId) { try { DriveApp.getFileById(p.fileId).setTrashed(true); } catch (e) {} }
  borrar_('Partituras', function (r) { return r.id === req.id; });
  return true;
}

/* Componentes sin correo (por ejemplo, menores): se identifican con «sin-correo-…».
   No pueden entrar en la app; la junta gestiona su ficha, sus respuestas y su asistencia. */
function asignarIdsSinCorreo_() {
  const sh = hoja_('Componentes'), cab = HOJAS.Componentes, last = sh.getLastRow();
  if (last < 2) return;
  const datos = sh.getRange(2, 1, last - 1, 3).getDisplayValues();
  const faltan = [];
  datos.forEach(function (r, i) { if (!r[0] && (r[1] || r[2])) faltan.push(i); });
  if (!faltan.length) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    faltan.forEach(function (i) {
      const celda = sh.getRange(i + 2, 1);
      if (!celda.getDisplayValue()) celda.setNumberFormat('@').setValue('sin-correo-' + Utilities.getUuid().slice(0, 8));
    });
  } finally { lock.releaseLock(); }
}

function responderPor_(req, yo) {
  const email = String(req.email || '').toLowerCase();
  if (!filas_('Componentes').some(function (c) { return c.email === email; })) throw new Error('Componente no encontrado');
  return responder_(req, { email: email });
}

function altas_(req) {
  const existentes = filas_('Componentes').map(function (c) { return c.email; });
  const nuevos = [];
  (req.emails || []).forEach(function (raw) {
    const email = String(raw).trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || existentes.indexOf(email) >= 0 || nuevos.indexOf(email) >= 0) return;
    nuevos.push(email);
    upsert_('Componentes', ['email'], { email: email, voz: VOCES.indexOf(req.voz) >= 0 ? req.voz : '', cargo: CARGOS.indexOf(req.cargo) >= 0 ? req.cargo : 'Componente', alta: ahora_(), actualizado: ahora_() });
  });
  (req.nombres || []).forEach(function (raw) {
    const partes = String(raw).trim().split(/\s+/);
    if (!partes[0]) return;
    const id = 'sin-correo-' + Utilities.getUuid().slice(0, 8);
    nuevos.push(id);
    upsert_('Componentes', ['email'], { email: id, nombre: partes[0], apellidos: partes.slice(1).join(' '), voz: VOCES.indexOf(req.voz) >= 0 ? req.voz : '', cargo: 'Componente', alta: ahora_(), actualizado: ahora_() });
  });
  return nuevos;
}

function baja_(req) {
  const email = String(req.email).toLowerCase();
  borrar_('Componentes', function (r) { return r.email === email; });
  return true;
}

function guardarConfig_(req) {
  ['nombre', 'subtitulo'].forEach(function (k) { upsert_('Config', ['clave'], { clave: k, valor: txt_(req.cfg && req.cfg[k]) }); });
  return true;
}

function gestores_(req) {
  const email = String(req.email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Correo no válido');
  if (req.quitar) {
    if (email === propietario_()) throw new Error('La cuenta propietaria siempre es gestora');
    borrar_('Gestores', function (r) { return r.email === email; });
  } else upsert_('Gestores', ['email'], { email: email, nota: 'Junta de gobierno' });
  return true;
}

/* ------------------------------------------------------------------ */
/* Utilidades de hoja                                                   */
/* ------------------------------------------------------------------ */
function hoja_(n) {
  const sh = SpreadsheetApp.getActive().getSheetByName(n);
  if (!sh) throw new Error('Falta la pestaña ' + n + '. Ejecuta «configurar».');
  return sh;
}

function filas_(n) {
  const sh = hoja_(n), cab = HOJAS[n], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cab.length).getDisplayValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) { const o = {}; cab.forEach(function (k, i) { o[k] = r[i]; }); if (o.email) o.email = o.email.trim().toLowerCase(); return o; });
}

function upsert_(n, claves, obj) {
  const sh = hoja_(n), cab = HOJAS[n], last = sh.getLastRow();
  const datos = last > 1 ? sh.getRange(2, 1, last - 1, cab.length).getDisplayValues() : [];
  const idx = claves.map(function (k) { return cab.indexOf(k); });
  let fila = -1;
  for (let i = 0; i < datos.length; i++) {
    if (idx.every(function (j, q) { return String(datos[i][j]).trim().toLowerCase() === String(obj[claves[q]]).trim().toLowerCase(); })) { fila = i; break; }
  }
  const base = fila >= 0 ? datos[fila] : cab.map(function () { return ''; });
  const vals = cab.map(function (k, i) { return obj[k] !== undefined ? String(obj[k]) : base[i]; });
  const rango = fila >= 0 ? sh.getRange(fila + 2, 1, 1, cab.length) : sh.getRange(last + 1, 1, 1, cab.length);
  rango.setNumberFormat('@').setValues([vals]);
}

function borrar_(n, pred) {
  const sh = hoja_(n), cab = HOJAS[n], last = sh.getLastRow();
  if (last < 2) return;
  const datos = sh.getRange(2, 1, last - 1, cab.length).getDisplayValues();
  for (let i = datos.length - 1; i >= 0; i--) {
    const o = {}; cab.forEach(function (k, j) { o[k] = k === 'email' ? datos[i][j].trim().toLowerCase() : datos[i][j]; });
    if (pred(o)) sh.deleteRow(i + 2);
  }
}

function carpeta_() {
  const it = DriveApp.getFoldersByName(CARPETA_PARTITURAS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_PARTITURAS);
}

function txt_(v) { return v === undefined || v === null ? '' : String(v).trim().slice(0, 2000); }
function ahora_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
