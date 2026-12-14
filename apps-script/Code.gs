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
const URL_APP = 'https://amcautivotoledo.github.io/gestion-am-cautivo/';

const HOJAS = {
  Componentes: ['email', 'nombre', 'apellidos', 'nacimiento', 'telefono', 'emailContacto', 'ingreso', 'voz', 'chaqueta', 'talla', 'instrumento', 'nserie', 'obs', 'alta', 'actualizado', 'cargo', 'tutor', 'cornetaPistones', 'seriePistones', 'mantolin', 'fichaCompleta', 'tutorNombre', 'tutorTelefono', 'privacidad', 'imagen', 'imagenFecha', 'confidencialidad', 'tutor2', 'tutor2Nombre', 'tutor2Telefono'],
  Gestores: ['email', 'nota', 'confidencialidad'],
  Eventos: ['id', 'tipo', 'titulo', 'fecha', 'hora', 'horaFin', 'lugar', 'uniformidad', 'notas', 'voces', 'creado', 'ofrece', 'plazo', 'cerrada', 'anulado'],
  Respuestas: ['eventoId', 'email', 'evento', 'componente', 'respuesta', 'motivoTipo', 'motivo', 'fecha', 'transporte', 'acompanante', 'alojamiento', 'por'],
  Asistencia: ['eventoId', 'email', 'evento', 'componente', 'estado', 'marcadoPor', 'fecha'],
  Partituras: ['id', 'obra', 'voz', 'fileId', 'nombre', 'bytes', 'subida', 'numeros'],
  Config: ['clave', 'valor'],
  Formaciones: ['id', 'tipo', 'evento', 'config', 'asig', 'actualizado'],
  Marchas: ['id', 'titulo', 'compositor', 'repertorios', 'guionId', 'guionNombre', 'notas', 'actualizado'],
  Registros: ['id', 'area', 'seccion', 'datos', 'fileId', 'fileNombre', 'fileTipo', 'creado', 'actualizado', 'autor'],
  Auditoria: ['fecha', 'usuario', 'accion', 'detalle']
};
/* Ámbitos de la junta y cargos titulares: el titular y los gestores modifican; el resto de la junta consulta. */
const AREA_CARGOS = { direccion: ['Dirección Musical'], presidencia: ['Presidente', 'Vicepresidente'], secretaria: ['Secretario/RRSS'], tesoreria: ['Tesorero'], uniformidad: ['Uniformidad'], instrumentacion: ['Instrumentos'], comunicacion: ['Comunicación'], protocolo: ['Protocolo'] };
const CARPETA_JUNTA = 'Documentos junta AM Cautivo';
const REPERTORIOS = ['procesional', 'funebre', 'ordinario', 'navidad'];

const VIENTO = ['Trompeta 1º', 'Trompeta 2º', 'Trompeta 3º', 'Corneta', 'Trombón', 'Trombón de pistones', 'Bombardino', 'Bombardino en Sib', 'Tuba', 'Tuba en Sib', 'Trompa en Fa'];
const PERC = ['Lira', 'Platillos', 'Caja', 'Tambor', 'Bombo'];
const DIRMUS = 'Dirección musical';
const FUERA = [DIRMUS, 'Junta de gobierno', 'Banderín', 'Escoltas']; // fuera de instrumentación (Dirección musical ve todas las partituras)
function sinInst_(v) { return FUERA.indexOf(v) >= 0; }
const VOCES = FUERA.concat(VIENTO, PERC); // orden de todas las listas y documentos
const TUTOR = 'Tutor de menor';    // fila de la hoja que no es componente: solo tutor de un menor
const VOCES_VALIDAS = VOCES.concat([TUTOR]);
const TODAS = 'Todas las voces';
const GPERC = 'Percusión';
const CARGOS = ['Componente', 'Presidente', 'Vicepresidente', 'Secretario/RRSS', 'Tesorero', 'Protocolo', 'Comunicación', 'Uniformidad', 'Instrumentos', 'Dirección Musical'];
function esJunta_(c) { return !!c && c !== 'Componente' && CARGOS.indexOf(c) >= 0; }
const ESTADOS = { p: 'Presente', f: 'Falta', j: 'Justificada' };

/* ------------------------------------------------------------------ */
/* Configuración inicial: ejecútala una vez desde el editor.           */
/* ------------------------------------------------------------------ */
/* Columnas que se eliminaron de la hoja (se borran al ejecutar «configurar»). */
const OBSOLETAS = { Componentes: ['dni', 'direccion', 'localidad', 'cp', 'emergencia'] };
const RENOMBRADAS = { Componentes: { instdesc: 'nserie' } };

function configurar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Europe/Madrid');
  Object.keys(HOJAS).forEach(function (n) {
    let sh = ss.getSheetByName(n);
    if (!sh) sh = ss.insertSheet(n);
    let real = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0] : [];
    // Renombrar columnas antiguas
    const ren = RENOMBRADAS[n] || {};
    real.forEach(function (k, i) { if (ren[k] && real.indexOf(ren[k]) < 0) { sh.getRange(1, i + 1).setValue(ren[k]); real[i] = ren[k]; } });
    // Borrar columnas que ya no se usan (de derecha a izquierda)
    const obs = OBSOLETAS[n] || [];
    for (let i = real.length - 1; i >= 0; i--) if (obs.indexOf(real[i]) >= 0) { sh.deleteColumn(i + 1); real.splice(i, 1); }
    // Añadir al final las columnas que falten
    HOJAS[n].forEach(function (k) { if (real.indexOf(k) < 0) { real.push(k); sh.getRange(1, real.length).setValue(k); } });
    sh.getRange(1, 1, 1, real.length).setFontWeight('bold').setBackground('#181A1F').setFontColor('#F3F4F6');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), real.length).setNumberFormat('@');
  });
  const def = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  validaciones_();
  carpeta_();
  activadorListados_();
  Logger.log('Activador de listados: ' + ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; }).length);
  Logger.log('Listo. Si es la primera vez: Implementar > Nueva implementación > Aplicación web. Si ya estaba implementado: Gestionar implementaciones > editar > Nueva versión.');
}

function validaciones_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Componentes');
  const cab = cabecera_(sh), n = sh.getMaxRows() - 1;
  const lista = function (col, valores) {
    if (cab.indexOf(col) < 0) return;
    const regla = SpreadsheetApp.newDataValidation().requireValueInList(valores, true).setAllowInvalid(false).build();
    sh.getRange(2, cab.indexOf(col) + 1, n, 1).setDataValidation(regla);
  };
  lista('voz', VOCES_VALIDAS);
  lista('chaqueta', ['propiedad', 'cesion', 'no']);
  lista('instrumento', ['propiedad', 'cesion', 'no']);
  lista('cornetaPistones', ['propiedad', 'cesion', 'no']);
  lista('mantolin', ['propiedad', 'cesion', 'no']);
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
    if (req.action === 'pedirCodigo') return json_({ ok: true, data: pedirCodigo_(req) });
    if (req.action === 'verificarCodigo') return json_({ ok: true, data: verificarCodigo_(req) });
    const email = String(req.token || '').indexOf('amc_') === 0 ? verificarSesion_(req.token) : verificar_(req.token);
    MEMO_ = {};   // lecturas repetidas de la misma pestaña en esta petición: se leen una sola vez
    let yo = quienSoy_(email);
    if (!yo.acceso || !email) return json_({ ok: false, error: 'sin_acceso' });
    // Junta y gestores: hasta aceptar el compromiso de confidencialidad, solo ven lo suyo (como un componente)
    const rolConf = rolConf_(yo);
    if (rolConf && req.action !== 'confidencialidad' && !confOk_(yo.email, rolConf)) {
      yo = Object.assign({}, yo, { gestor: false, junta: false, ver: false, dirMusical: false, cargo: '', pendConf: rolConf });
    }
    try { marcarAcceso_(email); } catch (e2) {}
    const fn = ACCIONES[req.action];
    if (!fn) return json_({ ok: false, error: 'accion_desconocida' });
    if (fn.gestor && !yo.gestor) return json_({ ok: false, error: 'solo_gestores' });
    try { if (vigilarActivador_() && MEMO_) MEMO_ = {}; } catch (e5) { try { anotarError_('vigilarActivador', String(e5)); } catch (e6) {} }
    if (req.action !== 'cargar') MEMO_ = null;   // las acciones que escriben leen siempre la hoja al momento
    const lock = LockService.getScriptLock();
    if (fn.escribe) lock.waitLock(20000);
    try {
      const res = fn.run(req, yo);
      if (fn.audita) { try { auditar_(yo.email, req.action, detalleAuditoria_(req, yo)); } catch (e4) {} }
      return json_({ ok: true, data: res });
    } finally {
      if (fn.escribe) lock.releaseLock();
    }
  } catch (err) {
    const m = String(err && err.message || err);
    if (m.indexOf('token') < 0) { try { anotarError_(req0(e), m); } catch (e3) {} }
    return json_({ ok: false, error: m.indexOf('token') >= 0 ? 'token' : 'error', detalle: m });
  }
}

const ACCIONES = {
  cargar: { run: function (req, yo) {
    const d = cargar_(req, yo);
    // Entrada con Google: se cambia el pase de Google (dura 1 hora) por una sesión de la app
    if (req.nuevaSesion && String(req.token || '').indexOf('amc_') !== 0) { try { d.sesion = crearSesion_(yo.email); } catch (e) {} }
    return d;
  } },
  cerrarSesion: { run: cerrarSesion_ },
  guardarFicha: { audita: true, escribe: true, run: guardarFicha_ },
  responder: { escribe: true, run: responderComo_ },
  responderPor: { audita: true, escribe: true, gestor: true, run: responderPor_ },
  guardarEvento: { escribe: true, gestor: true, run: guardarEvento_ },
  cerrarEvento: { escribe: true, gestor: true, run: cerrarEvento_ },
  partituraArchivo: { run: partituraArchivo_ },
  borrarEvento: { audita: true, escribe: true, gestor: true, run: borrarEvento_ },
  anularEvento: { audita: true, escribe: true, gestor: true, run: anularEvento_ },
  marcar: { escribe: true, run: marcar_ },
  subirPartitura: { escribe: true, gestor: true, run: subirPartitura_ },
  enviarListado: { gestor: true, run: enviarListadoAhora_ },
  borrarPartitura: { escribe: true, gestor: true, run: borrarPartitura_ },
  marcarNumeros: { escribe: true, gestor: true, run: marcarNumeros_ },
  altas: { audita: true, escribe: true, gestor: true, run: altas_ },
  baja: { audita: true, escribe: true, gestor: true, run: baja_ },
  reabrirFicha: { audita: true, escribe: true, gestor: true, run: reabrirFicha_ },
  cerrarFichasSerie: { audita: true, escribe: true, gestor: true, run: cerrarFichasSerie_ },
  guardarTutor: { escribe: true, run: guardarTutor_ },
  guardarFormacion: { escribe: true, gestor: true, run: guardarFormacion_ },
  borrarFormacion: { escribe: true, gestor: true, run: borrarFormacion_ },
  guardarConfig: { escribe: true, gestor: true, run: guardarConfig_ },
  gestores: { audita: true, escribe: true, gestor: true, run: gestores_ },
  guardarRegistro: { escribe: true, run: guardarRegistro_ },
  borrarRegistro: { escribe: true, run: borrarRegistro_ },
  archivo: { audita: true, run: archivo_ },
  abrirSaldo: { escribe: true, gestor: true, run: abrirSaldo_ },
  guiaRecuperacion: { gestor: true, run: function () { return { html: guiaHtml_() }; } },
  copiaMensualAhora: { gestor: true, run: function () { copiaMensual_(); return estadoCopias_(); } },
  copiaAhora: { escribe: true, gestor: true, run: function () { copiaSeguridad_(); return estadoCopias_(); } },
  comprobarAhora: { gestor: true, run: function () { comprobacion_(true); return estadoCopias_(); } },
  guardarMarcha: { escribe: true, run: guardarMarcha_ },
  borrarMarcha: { escribe: true, run: borrarMarcha_ },
  subirGuion: { escribe: true, run: subirGuion_ },
  quitarGuion: { escribe: true, run: quitarGuion_ },
  invitaciones: { gestor: true, run: invitaciones_ },
  invitar: { audita: true, escribe: true, gestor: true, run: invitar_ },
  invitacionMuestra: { gestor: true, run: invitacionMuestra_ },
  cambiarCorreo: { audita: true, escribe: true, gestor: true, run: cambiarCorreo_ },
  aceptarSolicitud: { audita: true, escribe: true, run: aceptarSolicitud_ },
  privacidad: { audita: true, escribe: true, run: privacidad_ },
  misDatos: { audita: true, run: misDatos_ },
  cerrarSesiones: { audita: true, run: cerrarSesiones_ },
  auditoria: { gestor: true, run: verAuditoria_ },
  confidencialidad: { audita: true, escribe: true, run: confidencialidad_ }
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

/* Correos de los tutores de una fila (hasta dos: «tutor» y «tutor2»). */
function tutoresDe_(c) {
  const out = [];
  [c.tutor, c.tutor2].forEach(function (t) { t = String(t || '').trim().toLowerCase(); if (t && out.indexOf(t) < 0) out.push(t); });
  return out;
}

function propietario_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function quienSoy_(email) {
  const comps = componentes_();
  const fila = comps.filter(function (c) { return c.email === email; })[0];
  const comp = !!fila;
  const tut = filas_('Componentes').filter(function (c) { return tutoresDe_(c).indexOf(email) >= 0; }).map(function (c) { return c.email; });
  const gest = email === propietario_() || filas_('Gestores').some(function (g) { return g.email === email; });
  const junta = comp && esJunta_(fila.cargo);
  return { email: email, gestor: gest, junta: junta, ver: gest || junta, componente: comp, tutelados: tut, acceso: gest || comp || tut.length > 0, cargo: comp ? fila.cargo || '' : '', dirMusical: gest || (comp && fila.cargo === 'Dirección Musical') };
}

/* ------------------------------------------------------------------ */
/* Lectura                                                              */
/* ------------------------------------------------------------------ */
/* La cuenta de la agrupación (propietaria) es solo gestora: nunca cuenta como componente. */
/* Componentes de verdad: fuera quedan la cuenta de la agrupación y las filas que
   son solo de tutores (voz «Tutor de menor», o sin voz y con algún menor a su cargo). */
function componentes_() {
  const banda = propietario_(), todas = filas_('Componentes');
  const tutores = {};
  todas.forEach(function (c) { tutoresDe_(c).forEach(function (t) { tutores[t] = true; }); });
  return todas.filter(function (c) { return c.email !== banda && c.voz !== TUTOR && !(!c.voz && tutores[c.email]); });
}

function cargar_(req, yo) {
  asignarIdsSinCorreo_();
  const comps = componentes_();
  const personas = (yo.componente ? [yo.email] : []).concat(yo.tutelados || []);
  const susVoces = comps.filter(function (c) { return personas.indexOf(c.email) >= 0; }).map(function (c) { return c.voz; });
  const cfg = {};
  filas_('Config').forEach(function (r) { cfg[r.clave] = r.valor; });
  let partituras = filas_('Partituras');
  let resp = filas_('Respuestas');
  let asis = filas_('Asistencia');
  let miembros = comps;
  // La junta con acceso limitado ve recortadas las fichas ajenas; la suya y las de sus menores, completas
  if (yo.ver && !accesoCompleto_(yo)) miembros = comps.map(function (c) { return personas.indexOf(c.email) >= 0 ? c : recortarFicha_(c, yo); });
  if (!yo.ver) {
    partituras = partituras.filter(function (p) { return susVoces.some(function (v) { return vePartitura_(p.voz, v); }); });
    resp = resp.filter(function (r) { return personas.indexOf(r.email) >= 0; });
    asis = asis.filter(function (a) { return personas.indexOf(a.email) >= 0; });
    miembros = comps.filter(function (c) { return personas.indexOf(c.email) >= 0; });
  }
  // Acompañante: solo cuenta en menores (si un adulto tenía uno guardado de antes, no se muestra ni se cuenta)
  const nacDe = {}, fechaEv = {};
  comps.forEach(function (c) { nacDe[c.email] = c.nacimiento; });
  filas_('Eventos').forEach(function (e) { fechaEv[e.id] = e.fecha; });
  resp.forEach(function (r) { if (r.acompanante && !esMenor_(nacDe[r.email], fechaEv[r.eventoId])) r.acompanante = ''; });
  return {
    yo: { email: yo.email, gestor: yo.gestor, junta: yo.junta, dirMusical: !!yo.dirMusical, componente: yo.componente, tutelados: yo.tutelados || [], propietario: yo.email === propietario_(), completo: accesoCompleto_(yo), pendConf: yo.pendConf || '' },
    privVer: PRIV_VER,
    cfg: cfg,
    miembros: miembros,
    gestores: yo.ver ? listaGestores_(comps) : [],
    eventos: filas_('Eventos').map(function (e) { e.voces = e.voces ? e.voces.split('|') : []; return e; }),
    respuestas: resp.map(function (r) { return { eventoId: r.eventoId, email: r.email, por: r.por || '', pn: r.por ? nombrePor_(r.por, r.email) : '', f: r.fecha || '', e: r.respuesta === 'Asistirá' ? 'si' : 'no', t: r.motivoTipo, m: r.motivo, tr: r.transporte === 'Bus de la banda' ? 'bus' : r.transporte === 'Medios propios' ? 'propio' : '', ac: r.acompanante, al: r.alojamiento === 'Sí' ? 'si' : r.alojamiento === 'No' ? 'no' : '' }; }),
    asistencia: asis.map(function (a) { return { eventoId: a.eventoId, email: a.email, v: { Presente: 'p', Falta: 'f', Justificada: 'j' }[a.estado] }; }),
    partituras: partituras,
    formaciones: formacionesPara_(comps),
    marchas: yo.ver ? marchas_() : [],
    // Para el libro de partituras: qué obra va en cada repertorio (solo títulos), para todos
    repertorio: marchas_().map(function (m) { return { titulo: m.titulo, repertorios: m.repertorios }; }),
    registros: yo.ver ? registros_() : [],
    solicitudes: yo.ver && !accesoCompleto_(yo) ? { hoja: '', cabecera: [], filas: [], restringido: true } : yo.ver ? (function () { try { return solicitudes_(); } catch (e) { return { hoja: '', cabecera: [], filas: [], error: String(e) }; } })() : null,
    hoja: yo.gestor ? SpreadsheetApp.getActive().getUrl() : '',
    copias: yo.gestor ? estadoCopias_() : null,
    listados: yo.gestor || yo.dirMusical ? estadoListados_() : null
  };
}

/* Nombre de quien respondió por otra persona: su tutor/a (por el nombre que dio), otro componente o la junta. */
let CACHE_NOMBRES_ = null;
function nombrePor_(por, email) {
  if (!CACHE_NOMBRES_) {
    CACHE_NOMBRES_ = { comp: {}, tut: {} };
    filas_('Componentes').forEach(function (c) {
      CACHE_NOMBRES_.comp[c.email] = ((c.nombre || '') + ' ' + (c.apellidos || '')).trim();
      if (c.tutor) CACHE_NOMBRES_.tut[c.email + '|' + String(c.tutor).toLowerCase()] = c.tutorNombre;
      if (c.tutor2) CACHE_NOMBRES_.tut[c.email + '|' + String(c.tutor2).toLowerCase()] = c.tutor2Nombre;
    });
  }
  const k = email + '|' + por;
  if (k in CACHE_NOMBRES_.tut) return (CACHE_NOMBRES_.tut[k] || CACHE_NOMBRES_.comp[por] || 'su otro tutor/a');
  return CACHE_NOMBRES_.comp[por] || (por === propietario_() ? 'la junta' : 'la junta (' + por + ')');
}

function listaGestores_(comps) {
  const out = [{ email: propietario_(), origen: 'propietario' }];
  const confC = {};
  filas_('Componentes').forEach(function (c) { if (c.confidencialidad) confC[c.email] = c.confidencialidad; });
  filas_('Gestores').forEach(function (g) { out.push({ email: g.email, origen: 'lista', conf: confC[g.email] || g.confidencialidad || '' }); });
  const vistos = {};
  return out.filter(function (g) { if (vistos[g.email]) return false; vistos[g.email] = true; return true; });
}

/* Bombardino y Tuba ven también las partituras de su versión en Sib. */
const VOZ_EXTRA = { 'Bombardino': ['Bombardino en Sib'], 'Tuba': ['Tuba en Sib'] };
/* Archivo de una partitura (para montar el libro en PDF): solo si alguna de las personas del usuario la puede ver. */
function partituraArchivo_(req, yo) {
  const p = filas_('Partituras').filter(function (x) { return x.id === req.id; })[0];
  if (!p || !p.fileId) throw new Error('La partitura ya no existe');
  if (!yo.ver) {
    const personas = (yo.componente ? [yo.email] : []).concat(yo.tutelados || []);
    const voces = componentes_().filter(function (c) { return personas.indexOf(c.email) >= 0; }).map(function (c) { return c.voz; });
    if (!voces.some(function (v) { return vePartitura_(p.voz, v); })) throw new Error('No tienes acceso a esta partitura');
  }
  const b = DriveApp.getFileById(p.fileId).getBlob();
  return { nombre: p.nombre || b.getName(), tipo: b.getContentType(), datos: Utilities.base64Encode(b.getBytes()) };
}

function vePartitura_(vozPartitura, vozComp) {
  if (vozComp === DIRMUS) return true;
  if (!vozComp || sinInst_(vozComp)) return false;
  return vozPartitura === TODAS || vozPartitura === vozComp || (vozPartitura === GPERC && PERC.indexOf(vozComp) >= 0) || (VOZ_EXTRA[vozComp] || []).indexOf(vozPartitura) >= 0;
}

/* ------------------------------------------------------------------ */
/* Escritura                                                            */
/* ------------------------------------------------------------------ */
const CAMPOS_FICHA = ['nombre', 'apellidos', 'nacimiento', 'telefono', 'emailContacto', 'ingreso', 'voz', 'chaqueta', 'talla', 'instrumento', 'nserie', 'obs', 'cornetaPistones', 'seriePistones', 'mantolin'];
const PCN = ['propiedad', 'cesion', 'no'];

/* Devuelve la lista de datos que faltan para dar la ficha por completa. */
function faltanEnFicha_(f) {
  const falta = [];
  const año = new Date().getFullYear();
  if (!f.nombre) falta.push('nombre');
  if (!f.apellidos) falta.push('apellidos');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(f.nacimiento || '')) falta.push('fecha de nacimiento');
  if (String(f.telefono || '').replace(/\D/g, '').length < 9) falta.push('teléfono');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(f.emailContacto || '')) falta.push('correo de contacto');
  if (!/^\d{4}$/.test(String(f.ingreso || '')) || Number(f.ingreso) < 1950 || Number(f.ingreso) > año) falta.push('año de ingreso');
  if (VOCES.indexOf(f.voz) < 0) falta.push('voz');
  if (f.tutor && !f.tutorNombre) falta.push('nombre del tutor');
  if (PCN.indexOf(f.chaqueta) < 0) falta.push('chaqueta');
  else if (f.chaqueta !== 'no' && !f.talla) falta.push('talla de chaqueta');
  if (f.voz === 'Corneta') {
    if (PCN.indexOf(f.instrumento) < 0) falta.push('corneta Do/Re');
    else if (f.instrumento === 'cesion' && !f.nserie) falta.push('marca, modelo y nº de serie de la corneta Do/Re (es de la banda)');
    if (PCN.indexOf(f.cornetaPistones) < 0) falta.push('corneta de pistones');
    else if (f.cornetaPistones === 'cesion' && !f.seriePistones) falta.push('marca, modelo y nº de serie de la corneta de pistones (es de la banda)');
    if (PCN.indexOf(f.mantolin) < 0) falta.push('gala/mantolín');
  } else if (f.voz && !sinInst_(f.voz)) {
    if (['propiedad', 'cesion'].indexOf(f.instrumento) < 0) falta.push('instrumento');
    else if (f.instrumento === 'cesion' && !f.nserie) falta.push('marca, modelo y nº de serie del instrumento (es de la banda)');
  }
  return falta;
}

function guardarFicha_(req, yo) {
  const email = String(req.email || yo.email).toLowerCase();
  if (email === propietario_()) throw new Error('La cuenta de la agrupación no tiene ficha de componente');
  if (email !== yo.email && !yo.gestor && (yo.tutelados || []).indexOf(email) < 0) throw new Error('Solo puedes editar tu ficha o la de las personas a tu cargo');
  const prev = filas_('Componentes').filter(function (c) { return c.email === email; })[0];
  if (!prev && !yo.gestor) throw new Error('No estás dado de alta');
  if (!yo.gestor && prev && prev.fichaCompleta) throw new Error('La ficha ya está cerrada. Para cualquier cambio, contacta con la junta.');
  const f = req.ficha || {};
  const fila = { email: email, actualizado: ahora_() };
  CAMPOS_FICHA.forEach(function (k) { fila[k] = txt_(f[k]); });
  ['chaqueta'].forEach(function (k) { if (PCN.concat(['']).indexOf(fila[k]) < 0) fila[k] = ''; });
  if (fila.chaqueta === 'no') fila.talla = '';
  ['instrumento', 'cornetaPistones', 'mantolin'].forEach(function (k) { if (PCN.concat(['']).indexOf(fila[k]) < 0) fila[k] = ''; });
  if (fila.voz !== 'Corneta') { fila.cornetaPistones = ''; fila.seriePistones = ''; fila.mantolin = ''; }
  if (sinInst_(fila.voz)) { fila.instrumento = ''; fila.nserie = ''; }
  if (fila.instrumento === 'no') fila.nserie = '';
  if (fila.cornetaPistones === 'no') fila.seriePistones = '';
  if (!txt_(fila.nombre)) throw new Error('El nombre es obligatorio');
  if (fila.voz && VOCES_VALIDAS.indexOf(fila.voz) < 0) throw new Error('Voz no válida');
  if (fila.voz === TUTOR && !yo.gestor) throw new Error('Voz no válida');
  if (yo.gestor && f.tutor !== undefined) {
    const t = txt_(f.tutor).toLowerCase();
    if (t && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(t)) throw new Error('El correo del tutor no es válido');
    fila.tutor = t;
  } else fila.tutor = prev ? (prev.tutor || '') : '';
  if (yo.gestor && f.tutor2 !== undefined) {
    const t2 = txt_(f.tutor2).toLowerCase();
    if (t2 && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(t2)) throw new Error('El correo del segundo tutor no es válido');
    if (t2 && t2 === fila.tutor) throw new Error('Los dos tutores tienen el mismo correo');
    if (t2 && t2 === email) throw new Error('El segundo tutor no puede ser la misma persona');
    fila.tutor2 = t2;
  } else fila.tutor2 = prev ? (prev.tutor2 || '') : '';
  ['tutorNombre', 'tutorTelefono', 'tutor2Nombre', 'tutor2Telefono'].forEach(function (k) { fila[k] = yo.gestor && f[k] !== undefined ? txt_(f[k]) : (prev ? (prev[k] || '') : ''); });
  if (!fila.tutor) { fila.tutorNombre = ''; fila.tutorTelefono = ''; }
  if (!fila.tutor2) { fila.tutor2Nombre = ''; fila.tutor2Telefono = ''; }
  // Si solo queda el segundo tutor, pasa a ser el primero
  if (!fila.tutor && fila.tutor2) { fila.tutor = fila.tutor2; fila.tutorNombre = fila.tutor2Nombre; fila.tutorTelefono = fila.tutor2Telefono; fila.tutor2 = ''; fila.tutor2Nombre = ''; fila.tutor2Telefono = ''; }
  asegurarNuevas_();
  const falta = faltanEnFicha_(fila);
  if (!yo.gestor && falta.length) throw new Error('Faltan datos: ' + falta.join(', '));
  fila.alta = prev ? prev.alta : ahora_();
  if (yo.gestor) {
    if (f.reabrir === true) fila.fichaCompleta = '';
    else fila.fichaCompleta = prev && prev.fichaCompleta ? prev.fichaCompleta : '';
  } else fila.fichaCompleta = ahora_();
  if (yo.gestor && CARGOS.indexOf(f.cargo) >= 0) fila.cargo = f.cargo;
  else fila.cargo = prev && prev.cargo ? prev.cargo : 'Componente';
  upsert_('Componentes', ['email'], fila);
  return fila;
}

/* El tutor confirma sus datos (nombre y teléfono); se guardan en la fila de cada menor a su cargo. */
function guardarTutor_(req, yo) {
  const hijos = yo.tutelados || [];
  if (!hijos.length) throw new Error('No tienes menores a tu cargo');
  const nombre = txt_(req.nombre), tel = txt_(req.telefono);
  if (!nombre) throw new Error('Escribe tu nombre y apellidos');
  const filas = filas_('Componentes');
  // El segundo tutor solo da su nombre (la ficha y los datos ya los puso el primero); el teléfono es opcional.
  const esSegundo = function (h) {
    const c = filas.filter(function (x) { return x.email === h; })[0] || {};
    return String(c.tutor2 || '').trim().toLowerCase() === yo.email && String(c.tutor || '').trim().toLowerCase() !== yo.email;
  };
  if (!hijos.every(esSegundo) && tel.replace(/\D/g, '').length < 9) throw new Error('Escribe un teléfono válido');
  asegurarNuevas_();
  hijos.forEach(function (h) {
    if (esSegundo(h)) { const d = { email: h, tutor2Nombre: nombre }; if (tel) d.tutor2Telefono = tel; upsert_('Componentes', ['email'], d); }
    else upsert_('Componentes', ['email'], { email: h, tutorNombre: nombre, tutorTelefono: tel });
  });
  return true;
}

/* Cierra las fichas que solo estaban abiertas porque faltaba la marca/modelo/nº de serie de un instrumento PROPIO
   (desde el 10/12/2026 solo es obligatorio si el instrumento es de la banda). Solo las de quien ya ha entrado
   (aviso de privacidad leído) y, si se pasa req.emails, solo esas. */
function cerrarFichasSerie_(req) {
  const lista = Array.isArray(req.emails) ? req.emails.map(function (e) { return String(e).toLowerCase(); }) : null;
  const cerradas = [];
  filas_('Componentes').forEach(function (c) {
    if (lista && lista.indexOf(c.email) < 0) return;
    if (c.fichaCompleta || !c.privacidad || faltanEnFicha_(c).length || sinInst_(c.voz)) return;
    const propSinSerie = (c.instrumento === 'propiedad' && !c.nserie) || (c.voz === 'Corneta' && c.cornetaPistones === 'propiedad' && !c.seriePistones);
    if (!propSinSerie) return;
    upsert_('Componentes', ['email'], { email: c.email, fichaCompleta: ahora_() });
    cerradas.push(c.email);
  });
  return { cerradas: cerradas };
}

function reabrirFicha_(req) {
  const email = String(req.email || '').toLowerCase();
  if (!filas_('Componentes').some(function (c) { return c.email === email; })) throw new Error('Componente no encontrado');
  upsert_('Componentes', ['email'], { email: email, fichaCompleta: '' });
  return true;
}

function responder_(req, yo) {
  const ev = filas_('Eventos').filter(function (e) { return e.id === req.eventoId; })[0];
  if (!ev) throw new Error('El evento ya no existe');
  if (ev.anulado) throw new Error('Este ensayo está anulado: no hace falta responder.');
  const si = req.e === 'si';
  if (!yo.porGestor && ev.tipo === 'actuacion') {
    if (ev.cerrada) throw new Error('La convocatoria de esta actuación ya está cerrada. Si hace falta cambiar tu respuesta, avisa a la junta.');
    if (plazoVencido_(ev)) throw new Error('El plazo para responder a esta actuación ya terminó. Avisa a la junta.');
  }
  if (!si && !txt_(req.m)) throw new Error('Indica el motivo');
  if (!yo.porGestor && ev.tipo === 'ensayo' && Date.now() > inicioEvento_(ev).getTime() - PLAZO_MIN * 60000) throw new Error('El plazo para responder a este ensayo se cerró ' + PLAZO_MIN + ' minutos antes del inicio. Avisa a la junta.');
  const comp = filas_('Componentes').filter(function (c) { return c.email === yo.email; })[0] || {};
  let tr = '', ac = '', al = '';
  const of = ofrece_(ev);
  if (si && ev.tipo === 'actuacion') {
    if (of !== 'nada') {
      tr = req.tr === 'bus' ? 'Bus de la banda' : req.tr === 'propio' ? 'Medios propios' : '';
      if (!tr) throw new Error('Indica si vas en el bus de la banda o por tus medios');
    }
    if (of === 'bus_aloj') {
      al = req.al === 'si' ? 'Sí' : req.al === 'no' ? 'No' : '';
      if (!al) throw new Error('Indica si necesitas el alojamiento de la banda');
    }
    // Solo los menores de edad llevan acompañante (uno). A un adulto no se le guarda nunca.
    const menor = esMenor_(comp.nacimiento, ev.fecha);
    ac = menor ? txt_(req.ac).slice(0, 120) : '';
    if (!ac && menor) throw new Error('Indica el nombre del acompañante');
  }
  asegurarNuevas_();
  upsert_('Respuestas', ['eventoId', 'email'], {
    transporte: tr, acompanante: ac, alojamiento: al,
    eventoId: ev.id, email: yo.email, evento: ev.fecha + ' · ' + (ev.titulo || ev.tipo),
    componente: ((comp.nombre || '') + ' ' + (comp.apellidos || '')).trim() || yo.email,
    respuesta: si ? 'Asistirá' : 'No asistirá', motivoTipo: si ? '' : txt_(req.t), motivo: si ? '' : txt_(req.m).slice(0, 500), fecha: ahora_(),
    por: yo.por && yo.por !== yo.email ? yo.por : ''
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

/* Qué pone la banda en una actuación: «nada» (en la ciudad), «bus», o «bus_aloj» (autobús y alojamiento).
   Las actuaciones antiguas, sin dato, se tratan como «bus», que era lo que se preguntaba antes. */
function ofrece_(e) {
  if (e.tipo !== 'actuacion') return '';
  return ['nada', 'bus', 'bus_aloj'].indexOf(e.ofrece) >= 0 ? e.ofrece : 'bus';
}

function plazoVencido_(ev) {
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(ev.plazo || '')) return false;
  return Date.now() > Utilities.parseDate(ev.plazo, 'Europe/Madrid', 'yyyy-MM-dd HH:mm').getTime();
}

/* Cerrar (o reabrir) la convocatoria de una actuación. Al cerrarla, la app guarda los documentos
   en Secretaría (asistencia y resumen) y en Protocolo (autobuses y alojamiento). */
function cerrarEvento_(req) {
  asegurarNuevas_();
  const ev = filas_('Eventos').filter(function (e) { return e.id === req.id; })[0];
  if (!ev) throw new Error('El evento ya no existe');
  if (ev.tipo !== 'actuacion') throw new Error('Solo se cierran las convocatorias de actuaciones');
  const cerrada = req.cerrar ? ahora_() : '';
  upsert_('Eventos', ['id'], { id: ev.id, cerrada: cerrada });
  return { cerrada: cerrada };
}

/* Aviso a los gestores cuando termina el plazo de respuesta de una actuación sin cerrar (una vez). */
function avisosPlazo_() {
  const props = PropertiesService.getScriptProperties();
  let dest = null;
  filas_('Eventos').forEach(function (e) {
    if (e.tipo !== 'actuacion' || e.cerrada || !plazoVencido_(e)) return;
    const k = 'plz_' + e.id;
    if (props.getProperty(k) === e.plazo) return;
    const t = Utilities.parseDate(e.plazo, 'Europe/Madrid', 'yyyy-MM-dd HH:mm').getTime();
    if (Date.now() - t > 3 * 864e5) { props.setProperty(k, e.plazo); return; }
    dest = dest || listaGestores_().map(function (g) { return g.email; }).filter(function (m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m); });
    MailApp.sendEmail({
      to: dest.join(','),
      subject: 'Ha terminado el plazo de respuesta · ' + (e.titulo || 'Actuación') + ' (' + e.fecha + ')',
      htmlBody: '<p>Ha terminado el plazo para responder a <b>' + esc_(e.titulo || 'la actuación') + '</b> (' + esc_(fechaLarga_(e)) + ').</p>' +
        '<p>Entra en la app y pulsa <b>«Cerrar convocatoria»</b> (en la ficha de la actuación, en Asistencia o en Junta → Secretaría y RRSS → Asistencia a actuaciones). ' +
        'Al cerrarla se guardan los documentos de asistencia en Secretaría y las listas de autobús y alojamiento en Protocolo.</p><p>' + URL_APP + '#asistencia</p>',
      name: 'AM Cautivo'
    });
    props.setProperty(k, e.plazo);
  });
}

function guardarEvento_(req) {
  asegurarNuevas_();
  const lista = Array.isArray(req.eventos) ? req.eventos : [req.evento];
  return lista.slice(0, 60).map(function (e) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(e.fecha || '')) throw new Error('Fecha no válida');
    const fila = {
      id: e.id || Utilities.getUuid().slice(0, 13), tipo: e.tipo === 'actuacion' ? 'actuacion' : 'ensayo',
      titulo: txt_(e.titulo), fecha: e.fecha, hora: txt_(e.hora), horaFin: txt_(e.horaFin), lugar: txt_(e.lugar),
      uniformidad: txt_(e.uniformidad), notas: txt_(e.notas),
      voces: (e.voces || []).filter(function (v) { return VOCES.indexOf(v) >= 0; }).join('|'), creado: e.creado || ahora_(),
      ofrece: e.tipo === 'actuacion' ? ofrece_({ tipo: 'actuacion', ofrece: e.ofrece }) : '',
      plazo: e.tipo === 'actuacion' && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(e.plazo || '') ? e.plazo : ''
    };
    upsert_('Eventos', ['id'], fila);
    return fila.id;
  });
}

/* Eliminar del todo: el evento, sus respuestas, su asistencia, su formación y sus marcas internas
   (listado enviado, aviso de plazo). Los documentos ya archivados en la Junta (Excel del cierre) se conservan. */
function borrarEvento_(req) {
  if (!req.id) throw new Error('Falta el evento');
  borrar_('Eventos', function (r) { return r.id === req.id; });
  borrar_('Respuestas', function (r) { return r.eventoId === req.id; });
  borrar_('Asistencia', function (r) { return r.eventoId === req.id; });
  try { borrar_('Formaciones', function (r) { return r.id === 'ev_' + req.id || r.evento === req.id; }); } catch (e) {}
  const props = PropertiesService.getScriptProperties();
  ['listado_', 'plz_'].forEach(function (k) { props.deleteProperty(k + req.id); });
  return true;
}

/* Anular un ensayo (o quitar la anulación): sigue en el calendario con un aspa roja, pero nadie puede
   responder, no se envía el listado y no cuenta para la asistencia. Se guardan las respuestas por si se reactiva. */
function anularEvento_(req) {
  asegurarNuevas_();
  const ev = filas_('Eventos').filter(function (e) { return e.id === req.id; })[0];
  if (!ev) throw new Error('El evento ya no existe');
  if (ev.tipo !== 'ensayo') throw new Error('Solo se pueden anular ensayos');
  const anulado = req.anular ? ahora_() : '';
  upsert_('Eventos', ['id'], { id: ev.id, anulado: anulado });
  return { anulado: anulado };
}

function marcar_(req, yo) {
  if (!yo.gestor && !yo.dirMusical) throw new Error('Solo los gestores y Dirección musical pasan lista');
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
  asegurarNuevas_();
  const fila = { id: Utilities.getUuid().slice(0, 13), obra: txt_(req.obra), voz: req.voz, fileId: file.getId(), nombre: blob.getName(), bytes: String(bytes.length), subida: ahora_(), numeros: numeros_(req.numeros) };
  upsert_('Partituras', ['id'], fila);
  return fila;
}

/* Cada voz tiene dos versiones de la partitura: «sin» número (para quien lee música)
   y «con» número (más fácil). Vacío = sin indicar (partituras antiguas). */
function numeros_(v) { return v === 'con' || v === 'sin' ? v : ''; }

function marcarNumeros_(req) {
  asegurarNuevas_();
  const p = filas_('Partituras').filter(function (x) { return x.id === req.id; })[0];
  if (!p) throw new Error('La partitura ya no existe');
  upsert_('Partituras', ['id'], { id: p.id, numeros: numeros_(req.numeros) });
  p.numeros = numeros_(req.numeros);
  return p;
}

/* Columnas añadidas después de crear la hoja: se crean solas, vacías. */
const COLUMNAS_NUEVAS = { Partituras: ['numeros'], Eventos: ['ofrece', 'plazo', 'cerrada', 'anulado'], Respuestas: ['alojamiento', 'por'], Componentes: ['privacidad', 'imagen', 'imagenFecha', 'confidencialidad', 'tutor2', 'tutor2Nombre', 'tutor2Telefono'], Gestores: ['confidencialidad'] };
function asegurarNuevas_() {
  Object.keys(COLUMNAS_NUEVAS).forEach(function (n) {
    const sh = SpreadsheetApp.getActive().getSheetByName(n);
    if (!sh) return;
    const cab = cabecera_(sh);
    COLUMNAS_NUEVAS[n].forEach(function (k) {
      if (cab.indexOf(k) < 0) { cab.push(k); sh.getRange(1, cab.length).setValue(k).setFontWeight('bold'); sh.getRange(2, cab.length, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); }
    });
  });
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
  const sh = hoja_('Componentes'), cab = cabecera_(sh), last = sh.getLastRow();
  if (last < 2) return;
  const ie = cab.indexOf('email'), inn = cab.indexOf('nombre'), ia = cab.indexOf('apellidos');
  if (ie !== 0 || inn < 0) return;
  const datos = sh.getRange(2, 1, last - 1, cab.length).getDisplayValues();
  const faltan = [];
  datos.forEach(function (r, i) { if (!r[ie] && (r[inn] || (ia >= 0 && r[ia]))) faltan.push(i); });
  if (!faltan.length) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    faltan.forEach(function (i) {
      const celda = sh.getRange(i + 2, 1);
      if (!celda.getDisplayValue()) celda.setNumberFormat('@').setValue('sin-correo-' + Utilities.getUuid().slice(0, 8));
    });
  } finally { lock.releaseLock(); }
  if (MEMO_) delete MEMO_['Componentes'];
}

/* Un componente responde por sí mismo; un tutor, por cada persona a su cargo («para»). */
function responderComo_(req, yo) {
  const para = String(req.para || '').toLowerCase();
  if (para && para !== yo.email) {
    if ((yo.tutelados || []).indexOf(para) < 0) throw new Error('Solo puedes responder por las personas a tu cargo');
    return responder_(req, { email: para, por: yo.email });
  }
  if (!yo.componente) throw new Error('No figuras como componente; responde por las personas a tu cargo');
  return responder_(req, yo);
}

function responderPor_(req, yo) {
  const email = String(req.email || '').toLowerCase();
  if (!filas_('Componentes').some(function (c) { return c.email === email; })) throw new Error('Componente no encontrado');
  return responder_(req, { email: email, porGestor: true, por: yo.email });
}

function altas_(req) {
  // Bloqueo: dos peticiones a la vez (doble pulsación, reintento) no pueden crear dos veces a la misma persona
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return altasSinBloqueo_(req); } finally { lock.releaseLock(); }
}
function normNombre_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }
function altasSinBloqueo_(req) {
  if (MEMO_) delete MEMO_['Componentes'];
  const tutorAlta = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(req.tutor || '').trim()) ? String(req.tutor).trim().toLowerCase() : '';
  const tutorNombreAlta = tutorAlta ? txt_(req.tutorNombre) : '';
  const comps = filas_('Componentes');
  const existentes = comps.map(function (c) { return c.email; });
  const nombresYa = comps.map(function (c) { return normNombre_((c.nombre || '') + ' ' + (c.apellidos || '')); });
  const nuevos = [];
  const voz = VOCES.indexOf(req.voz) >= 0 ? req.voz : '', cargo = CARGOS.indexOf(req.cargo) >= 0 ? req.cargo : 'Componente';
  // Alta de una persona con sus datos (formulario nuevo): una sola fila, con o sin correo
  if (Array.isArray(req.personas)) {
    let motivo = '';
    req.personas.forEach(function (p) {
      const nombre = txt_(p && p.nombre).slice(0, 80), apellidos = txt_(p && p.apellidos).slice(0, 120);
      let email = String((p && p.email) || '').trim().toLowerCase();
      if (!nombre) { motivo = 'Falta el nombre'; return; }
      if (email) {
        if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { motivo = 'El correo no es válido'; return; }
        if (email === propietario_()) { motivo = 'Ese correo es el de la cuenta de la agrupación'; return; }
        if (existentes.indexOf(email) >= 0 || nuevos.indexOf(email) >= 0) { motivo = 'Ese correo ya está dado de alta'; return; }
      }
      const k = normNombre_(nombre + ' ' + apellidos);
      if (!req.forzar && nombresYa.indexOf(k) >= 0) { motivo = 'Ya hay alguien dado de alta con ese nombre y apellidos'; return; }
      if (!email) email = 'sin-correo-' + Utilities.getUuid().slice(0, 8);
      nuevos.push(email); nombresYa.push(k);
      upsert_('Componentes', ['email'], { email: email, nombre: nombre, apellidos: apellidos, voz: voz, cargo: cargo, tutor: tutorAlta, tutorNombre: tutorNombreAlta, alta: ahora_(), actualizado: ahora_() });
    });
    return { nuevos: nuevos, motivo: motivo };
  }
  (req.emails || []).forEach(function (raw) {
    const email = String(raw).trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || email === propietario_() || existentes.indexOf(email) >= 0 || nuevos.indexOf(email) >= 0) return;
    nuevos.push(email);
    upsert_('Componentes', ['email'], { email: email, voz: VOCES.indexOf(req.voz) >= 0 ? req.voz : '', cargo: CARGOS.indexOf(req.cargo) >= 0 ? req.cargo : 'Componente', tutor: tutorAlta, tutorNombre: tutorNombreAlta, alta: ahora_(), actualizado: ahora_() });
  });
  (req.nombres || []).forEach(function (raw) {
    const partes = String(raw).trim().split(/\s+/);
    if (!partes[0]) return;
    const id = 'sin-correo-' + Utilities.getUuid().slice(0, 8);
    nuevos.push(id);
    upsert_('Componentes', ['email'], { email: id, nombre: partes[0], apellidos: partes.slice(1).join(' '), voz: VOCES.indexOf(req.voz) >= 0 ? req.voz : '', cargo: 'Componente', tutor: tutorAlta, tutorNombre: tutorNombreAlta, alta: ahora_(), actualizado: ahora_() });
  });
  return nuevos;
}

function baja_(req) {
  const email = String(req.email || '').trim().toLowerCase();
  if (!email) throw new Error('Falta el componente');
  if (email === propietario_()) throw new Error('La cuenta de la agrupación no se puede dar de baja');
  borrar_('Componentes', function (r) { return r.email === email; });
  borrar_('Gestores', function (r) { return r.email === email; });
  seudonimizar_(email);
  cerrarSesionesDe_(email);
  try { PropertiesService.getScriptProperties().deleteProperty('inv_' + email); } catch (e) {}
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

/* Nombres de columna tal y como están en la fila 1 de la pestaña: los datos
   se leen y se escriben por nombre, no por posición. */
function cabecera_(sh) {
  const nc = sh.getLastColumn();
  return nc ? sh.getRange(1, 1, 1, nc).getDisplayValues()[0].map(function (k) { return String(k).trim(); }) : [];
}

/* Memoria de lecturas de una sola petición (solo identidad y «cargar», que no escriben).
   Devuelve copias para que nadie modifique lo guardado. */
let MEMO_ = null;
function filas_(n) {
  if (MEMO_) {
    if (!MEMO_[n]) MEMO_[n] = filasHoja_(n);
    return MEMO_[n].map(function (o) { return Object.assign({}, o); });
  }
  return filasHoja_(n);
}
function filasHoja_(n) {
  const sh = hoja_(n), cab = cabecera_(sh), last = sh.getLastRow();
  if (last < 2 || !cab.length) return [];
  return sh.getRange(2, 1, last - 1, cab.length).getDisplayValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      const o = {};
      HOJAS[n].forEach(function (k) { o[k] = ''; });
      cab.forEach(function (k, i) { if (k) o[k] = r[i]; });
      if (o.email) o.email = o.email.trim().toLowerCase();
      return o;
    });
}

function upsert_(n, claves, obj) {
  const sh = hoja_(n), cab = cabecera_(sh), last = sh.getLastRow();
  const faltan = Object.keys(obj).filter(function (k) { return HOJAS[n].indexOf(k) >= 0 && cab.indexOf(k) < 0; });
  if (faltan.length) throw new Error('Faltan columnas en la pestaña ' + n + ' (' + faltan.join(', ') + '). Ejecuta «configurar».');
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
  const sh = hoja_(n), cab = cabecera_(sh), last = sh.getLastRow();
  if (last < 2 || !cab.length) return;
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

/* ------------------------------------------------------------------ */
/* Ensayos: plazo de respuesta y listado PDF para la dirección musical */
/* ------------------------------------------------------------------ */
const PLAZO_MIN = 30;          // se cierra la respuesta 30 min antes del ensayo
const AVISO_MIN = 15;          // el listado se envía 15 min antes
const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

function inicioEvento_(ev) {
  return Utilities.parseDate(ev.fecha + ' ' + (ev.hora || '00:00'), 'Europe/Madrid', 'yyyy-MM-dd HH:mm');
}

function fechaLarga_(ev) {
  const d = Utilities.parseDate(ev.fecha + ' 12:00', 'Europe/Madrid', 'yyyy-MM-dd HH:mm');
  const dia = Number(Utilities.formatDate(d, 'Europe/Madrid', 'u')) % 7;
  return DIAS[dia] + ', ' + Number(ev.fecha.slice(8)) + ' de ' + MESES[Number(ev.fecha.slice(5, 7)) - 1] + ' de ' + ev.fecha.slice(0, 4);
}

function ordenVoz_(v) { const i = VOCES.indexOf(v); return i < 0 ? 999 : i; }

/* Lo ejecuta un activador cada 5 minutos (lo crea «configurar»).
   Los listados van PRIMERO: son lo único con hora fija y, si otra tarea tardara
   o fallara, no deben quedarse sin enviar. */
function enviarListadosPendientes() {
  PropertiesService.getScriptProperties().setProperty('latido', ahoraISO_());
  try { listadosPendientes_(); } catch (err) { Logger.log('Listados: ' + err); try { anotarError_('listados', String(err)); } catch (e2) {} }
  try { limpiezaDiaria_(); } catch (err) {}
  try { tareasNocturnas_(); } catch (err) { Logger.log('Tareas nocturnas: ' + err); }
  try { procesarColaInv_(); } catch (err) { Logger.log('Cola de invitaciones: ' + err); }
  try { avisosRRSS_(); } catch (err) { Logger.log('Avisos de RRSS: ' + err); }
  try { avisosPlazo_(); } catch (err) { Logger.log('Avisos de plazo: ' + err); }
}

const LISTADO_INTENTOS = 3;    // si falla el envío, se reintenta en las siguientes pasadas
const LISTADO_TARDE_MIN = 30;  // si el activador se retrasa, aún se envía hasta 30 min después del inicio

/* Envía los listados de los ensayos que empiezan en los próximos 15 minutos.
   Lo llama el activador y, como red de seguridad, cualquier petición a la app
   si el activador lleva un rato sin funcionar (ver vigilarActivador_). */
function listadosPendientes_() {
  const ahora = Date.now();
  const pend = filas_('Eventos').filter(function (e) {
    if (e.tipo !== 'ensayo' || e.anulado || !/^\d{4}-\d{2}-\d{2}$/.test(e.fecha)) return false;
    const falta = (inicioEvento_(e).getTime() - ahora) / 60000;
    return falta <= AVISO_MIN && falta >= -LISTADO_TARDE_MIN;
  });
  if (!pend.length) return;
  const lock = LockService.getDocumentLock() || LockService.getUserLock();   // evita enviar dos veces si coinciden el activador y la app
  if (!lock.tryLock(30000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    pend.forEach(function (e) {
      const k = 'listado_' + e.id, prev = props.getProperty(k) || '';
      if (prev && prev.indexOf('err') !== 0) return;               // ya enviado
      if (prev === 'error') return;                                  // agotados los intentos
      const n = prev ? Number(prev.slice(3)) || 1 : 0;
      try {
        enviarListado_(e);
        props.setProperty(k, ahoraISO_());
      } catch (err) {
        Logger.log('No se pudo enviar el listado de ' + e.id + ': ' + err);
        try { anotarError_('listado ' + e.fecha, String(err)); } catch (e2) {}
        if (n + 1 >= LISTADO_INTENTOS) {
          props.setProperty(k, 'error');
          try { MailApp.sendEmail(propietario_(), 'No se pudo enviar el listado · ' + (e.titulo || 'Ensayo') + ' ' + e.fecha, explicarErrorCorreo_(err)); } catch (e3) {}
        } else props.setProperty(k, 'err' + (n + 1));
      }
    });
  } finally { lock.releaseLock(); }
}

/* En cada petición a la app (como mucho cada 10 min): si falta el activador de 5 min
   lo vuelve a crear, y si lleva más de 12 min sin funcionar envía aquí los listados pendientes. */
function vigilarActivador_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('vigila')) return false;
  cache.put('vigila', '1', 600);
  const hay = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; });
  if (!hay) { activadorListados_(); anotarError_('activador', 'Faltaba el activador de 5 minutos: se ha vuelto a crear.'); }
  const lat = Date.parse(PropertiesService.getScriptProperties().getProperty('latido') || '');
  if (!lat || Date.now() - lat > 12 * 60000) listadosPendientes_();
  return true;   // ha podido escribir: quien llama descarta lo leído antes
}

/* Para la app: cuándo funcionó el activador por última vez y qué listados se han enviado solos. */
function estadoListados_() {
  const props = PropertiesService.getScriptProperties().getProperties(), env = {};
  Object.keys(props).forEach(function (k) { if (k.indexOf('listado_') === 0) env[k.slice(8)] = props[k]; });
  let activador = null;
  try { activador = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; }); } catch (e) {}
  return { latido: props.latido || '', activador: activador, enviados: env, aviso: AVISO_MIN };
}

function enviarListadoAhora_(req) {
  const e = filas_('Eventos').filter(function (x) { return x.id === req.id; })[0];
  if (!e) throw new Error('El evento ya no existe');
  if (e.anulado) throw new Error('Este ensayo está anulado');
  try {
    return enviarListado_(e);   // el envío a mano no impide el automático de 15 min antes
  } catch (err) {
    throw new Error(explicarErrorCorreo_(err));
  }
}

function explicarErrorCorreo_(err) {
  const m = String(err && err.message || err);
  if (/permis|autoriz|authoriz|script\.send_mail|MailApp/i.test(m)) return 'Falta autorizar el envío de correos. En Apps Script elige la función «probarCorreo», pulsa Ejecutar y acepta los permisos; después publica una nueva versión. (Detalle: ' + m + ')';
  if (/quota|límite|limit/i.test(m)) return 'Se ha alcanzado el límite diario de correos de Google. Inténtalo mañana. (Detalle: ' + m + ')';
  return 'No se pudo enviar el listado: ' + m;
}

/* Ejecútala desde el editor (elige «probarCorreo» y pulsa Ejecutar):
   pide los permisos de correo, comprueba el activador y envía un correo
   de prueba con un PDF a la cuenta de la banda. El resultado sale en el registro. */
function probarCorreo() {
  activadorListados_();
  const ej = { titulo: 'Ensayo de prueba', fecha: Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd'), hora: '21:00', horaFin: '23:00', lugar: 'Local de ensayo' };
  const nom = function (c) { return c.n; };
  const pdf = pdfListado_(ej,
    [{ email: 'a', n: 'Componente que asiste', voz: 'Trompeta 1º' }, { email: 'd', n: 'Escolta que asiste', voz: 'Escoltas' }],
    [{ email: 'b', n: 'Componente que no asiste', voz: 'Caja' }],
    [{ email: 'c', n: 'Componente sin respuesta', voz: 'Tuba' }],
    { b: { motivoTipo: 'Trabajo', motivo: 'Turno de tarde' } }, nom, 'Prueba listado.pdf');
  const dest = destinatariosDireccion_();
  MailApp.sendEmail({ to: propietario_(), subject: 'Prueba de envío · AM Cautivo', htmlBody: '<p>Si recibes este correo con un PDF adjunto con las filas sombreadas en verde, rojo y gris, el envío de listados funciona.</p><p>Los listados de los ensayos se enviarán a: <b>' + dest.join(', ') + '</b>.</p>', attachments: [pdf], name: 'AM Cautivo' });
  const act = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; }).length;
  Logger.log('Correo de prueba enviado a ' + propietario_() + '. Listados para: ' + dest.join(', ') + '. Activadores de listado: ' + act + '. Correos que quedan hoy: ' + MailApp.getRemainingDailyQuota());
}

function destinatariosDireccion_() {
  const dest = [];
  filas_('Componentes').forEach(function (c) {
    if (c.cargo !== 'Dirección Musical') return;
    [c.email, c.emailContacto].forEach(function (m) {
      m = String(m || '').trim().toLowerCase();
      if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m) && dest.indexOf(m) < 0) dest.push(m);
    });
  });
  if (!dest.length) dest.push(propietario_());
  return dest;
}

function enviarListado_(e) {
  const comps = componentes_();
  const resp = {};
  filas_('Respuestas').forEach(function (r) { if (r.eventoId === e.id) resp[r.email] = r; });
  const voces = e.voces ? e.voces.split('|') : [];
  const conv = comps.filter(function (c) { return !voces.length || voces.indexOf(c.voz) >= 0; });
  const nombre = function (c) { return ((c.nombre || '') + ' ' + (c.apellidos || '')).trim() || c.email; };
  const ord = function (a, b) { return ordenVoz_(a.voz) - ordenVoz_(b.voz) || nombre(a).localeCompare(nombre(b), 'es'); };
  const si = conv.filter(function (c) { return resp[c.email] && resp[c.email].respuesta === 'Asistirá'; }).sort(ord);
  const no = conv.filter(function (c) { return resp[c.email] && resp[c.email].respuesta === 'No asistirá'; }).sort(ord);
  const pe = conv.filter(function (c) { return !resp[c.email]; }).sort(ord);
  const titulo = (e.titulo || 'Ensayo') + ' · ' + e.fecha + (e.hora ? ' ' + e.hora : '');
  const pdf = pdfListado_(e, si, no, pe, resp, nombre, 'Listado ' + titulo.replace(/[\\/:*?"<>|]/g, '-') + '.pdf');
  const dest = destinatariosDireccion_();
  try { archivarListado_(e, pdf, si.length, no.length, pe.length); } catch (err) { Logger.log('No se pudo archivar el listado: ' + err); }
  MailApp.sendEmail({
    to: dest.join(','),
    subject: 'Listado de asistencia · ' + titulo,
    htmlBody: '<p>Listado de asistencia del <b>' + esc_(e.titulo || 'ensayo') + '</b> (' + esc_(fechaLarga_(e)) + (e.hora ? ', ' + esc_(e.hora) : '') + ').</p><p>Asisten <b>' + si.length + '</b> · No asisten <b>' + no.length + '</b> · Sin respuesta <b>' + pe.length + '</b>.</p><p>Se adjunta el listado en PDF.</p><p style="color:#888">Agrupación Musical Cautivo · Toledo</p>',
    attachments: [pdf],
    name: 'AM Cautivo'
  });
  return { enviadoA: dest, asisten: si.length, noAsisten: no.length, sinRespuesta: pe.length };
}

/* Genera el PDF del listado a partir de un documento de Google temporal
   (los colores de fondo de las tablas sí se conservan) y lo borra después. */
function pdfListado_(e, si, no, pe, resp, nombre, nombreArchivo) {
  const doc = DocumentApp.create('Listado temporal AM Cautivo');
  const id = doc.getId();
  try {
    const body = doc.getBody();
    body.setMarginTop(36).setMarginBottom(36).setMarginLeft(40).setMarginRight(40);
    const parrafo = function (txt, tam, negrita, color) {
      const p = body.appendParagraph(txt);
      p.editAsText().setFontFamily('Arial').setFontSize(tam).setBold(!!negrita).setForegroundColor(color || '#111111');
      p.setSpacingAfter(2);
      return p;
    };
    body.getChild(0).asParagraph().setText('Agrupación Musical Cautivo · Toledo');
    body.getChild(0).asParagraph().editAsText().setFontFamily('Arial').setFontSize(16).setBold(true).setForegroundColor('#111111');
    parrafo((e.titulo || 'Ensayo') + ' · ' + fechaLarga_(e) + (e.hora ? ' · ' + e.hora + (e.horaFin ? '–' + e.horaFin : '') : '') + (e.lugar ? ' · ' + e.lugar : ''), 11, true);
    parrafo('Asisten: ' + si.length + '   ·   No asisten: ' + no.length + '   ·   Sin respuesta: ' + pe.length, 10, false, '#444444');
    const bloque = function (titulo, colorTitulo, colorFila, lista, conMotivo) {
      body.appendParagraph('').setSpacingAfter(0);
      const cab = body.appendTable([[titulo + ' (' + lista.length + ')']]);
      cab.setBorderWidth(0);
      const c0 = cab.getCell(0, 0);
      c0.setBackgroundColor(colorTitulo).setPaddingTop(4).setPaddingBottom(4).setPaddingLeft(8);
      c0.editAsText().setFontFamily('Arial').setFontSize(11).setBold(true).setForegroundColor('#ffffff');
      if (!lista.length) { parrafo('Nadie.', 9, false, '#777777'); return; }
      const filas = [conMotivo ? ['Nº', 'Nombre y apellidos', 'Voz', 'Motivo'] : ['Nº', 'Nombre y apellidos', 'Voz']];
      const colores = ['#eeeeee'];
      lista.forEach(function (c, i) {
        if (i === 0 || sinInst_(c.voz) !== sinInst_(lista[i - 1].voz)) {
          filas.push(conMotivo ? [' ', sinInst_(c.voz) ? 'Fuera de instrumentación' : 'Instrumentación', ' ', ' '] : [' ', sinInst_(c.voz) ? 'Fuera de instrumentación' : 'Instrumentación', ' ']);
          colores.push('#ffffff');
        }
        const r = resp[c.email] || {};
        const f = [String(i + 1), nombre(c), c.voz || '—'];
        if (conMotivo) f.push(r.motivoTipo || ' '); // solo el tipo de motivo: el detalle (puede contener datos de salud) no sale por correo
        filas.push(f); colores.push(colorFila);
      });
      const t = body.appendTable(filas);
      t.setBorderColor('#d0d3d8').setBorderWidth(0.5);
      t.setColumnWidth(0, 28);
      t.setColumnWidth(1, conMotivo ? 170 : 260);
      t.setColumnWidth(2, conMotivo ? 110 : 190);
      for (let i = 0; i < t.getNumRows(); i++) {
        const row = t.getRow(i);
        for (let j = 0; j < row.getNumCells(); j++) {
          const cell = row.getCell(j);
          cell.setBackgroundColor(colores[i]).setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(5).setPaddingRight(5);
          const tx = cell.editAsText();
          tx.setFontFamily('Arial').setFontSize(9.5).setBold(i === 0).setForegroundColor('#111111');
          if (colores[i] === '#ffffff' && i > 0) tx.setItalic(true).setFontSize(8.5).setForegroundColor('#555555');
        }
      }
    };
    bloque('ASISTEN', '#2f7d4a', '#e3f4e8', si, false);
    bloque('NO ASISTEN', '#b3261e', '#f9dedc', no, true);
    bloque('SIN RESPUESTA', '#6b7280', '#eeeeee', pe, false);
    parrafo('Generado el ' + ahora_() + '.', 8, false, '#888888');
    doc.saveAndClose();
    return DriveApp.getFileById(id).getAs('application/pdf').setName(nombreArchivo);
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {}
  }
}

function activadorListados_() {
  const existe = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; });
  if (!existe) ScriptApp.newTrigger('enviarListadosPendientes').timeBased().everyMinutes(5).create();
}

function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function ahoraISO_() { return new Date().toISOString(); }

/* ------------------------------------------------------------------ */
/* Entrada con código por correo (para Hotmail, iCloud, Yahoo…)        */
/* ------------------------------------------------------------------ */
const SESION_DIAS = 90;            // la sesión caduca tras 90 días sin usar la app
const CODIGO_MIN = 10;             // el código vale 10 minutos

function hash_(t) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))).replace(/=+$/, '');
}

function pedirCodigo_(req) {
  const email = String(req.email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Escribe un correo válido');
  const cache = CacheService.getScriptCache();
  const kEnv = 'env_' + hash_(email);
  const enviados = Number(cache.get(kEnv) || 0);
  if (enviados >= 3) throw new Error('Has pedido demasiados códigos. Espera una hora y vuelve a intentarlo.');
  cache.put(kEnv, String(enviados + 1), 3600);
  // Solo se envía si el correo está dado de alta; la respuesta es la misma en ambos casos.
  if (quienSoy_(email).acceso) {
    const codigo = String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 10), 16) % 900000);
    cache.put('cod_' + hash_(email), JSON.stringify({ c: codigo, i: 0 }), CODIGO_MIN * 60);
    MailApp.sendEmail({
      to: email,
      subject: 'Tu código de acceso: ' + codigo + ' · AM Cautivo',
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:420px"><p>Tu código para entrar en la app de la <b>Agrupación Musical Cautivo</b> es:</p>' +
        '<p style="font-size:32px;letter-spacing:6px;font-weight:bold;background:#f1f1f1;padding:14px;text-align:center">' + codigo + '</p>' +
        '<p>Vale ' + CODIGO_MIN + ' minutos. Si no lo has pedido tú, ignora este correo.</p><p style="color:#888">AM Cautivo · Toledo</p></div>',
      name: 'AM Cautivo'
    });
  }
  return true;
}

function verificarCodigo_(req) {
  const email = String(req.email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const k = 'cod_' + hash_(email);
  const v = cache.get(k);
  if (!v) throw new Error('El código ha caducado o no es válido. Pide uno nuevo.');
  const o = JSON.parse(v);
  if (String(req.codigo || '').replace(/\D/g, '') !== o.c) {
    o.i++;
    if (o.i >= 5) { cache.remove(k); throw new Error('Demasiados intentos. Pide un código nuevo.'); }
    cache.put(k, JSON.stringify(o), CODIGO_MIN * 60);
    throw new Error('Código incorrecto. Revísalo e inténtalo de nuevo.');
  }
  cache.remove(k);
  if (!quienSoy_(email).acceso) throw new Error('Este correo no está dado de alta.');
  return { token: crearSesion_(email), email: email };
}

/* Sesión propia de la app (90 días sin uso). La usan la entrada con código y, desde el 09/12/2026,
   también la de Google: así no hay que volver a pasar por Google cada hora al abrir la app. */
function crearSesion_(email) {
  const tok = 'amc_' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('ses_' + hash_(tok), JSON.stringify({ e: email, x: Date.now() + SESION_DIAS * 864e5 }));
  return tok;
}

/* Valida una sesión de código y la renueva (como mucho una vez al día). */
function verificarSesion_(tok) {
  const props = PropertiesService.getScriptProperties();
  const k = 'ses_' + hash_(tok);
  const v = props.getProperty(k);
  if (!v) throw new Error('token de sesión no válido');
  const o = JSON.parse(v);
  if (o.x < Date.now()) { props.deleteProperty(k); throw new Error('token de sesión caducado'); }
  if (o.x - Date.now() < (SESION_DIAS - 1) * 864e5) { o.x = Date.now() + SESION_DIAS * 864e5; props.setProperty(k, JSON.stringify(o)); }
  return o.e;
}

function cerrarSesion_(req) {
  if (String(req.token || '').indexOf('amc_') === 0) PropertiesService.getScriptProperties().deleteProperty('ses_' + hash_(req.token));
  return true;
}

/* Limpia sesiones caducadas y marcas antiguas de listados (una vez al día). */
function limpiezaDiaria_() {
  const props = PropertiesService.getScriptProperties();
  const hoy = Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd');
  if (props.getProperty('limpieza') === hoy) return;
  props.setProperty('limpieza', hoy);
  const todas = props.getProperties(), ahora = Date.now();
  try { asegurarNuevas_(); asegurarHoja_('Auditoria'); } catch (e) {}
  try { conservacion_(); } catch (e) { try { anotarError_('conservacion', String(e)); } catch (e2) {} }
  Object.keys(todas).forEach(function (k) {
    try {
      if (k.indexOf('ses_') === 0 && JSON.parse(todas[k]).x < ahora) props.deleteProperty(k);
      if (k.indexOf('listado_') === 0 && todas[k] !== 'error' && Date.parse(todas[k]) < ahora - 120 * 864e5) props.deleteProperty(k);
    } catch (e) {}
  });
}

/* ------------------------------------------------------------------ */
/* Formaciones (concierto en arcos y calle en filas)                    */
/* ------------------------------------------------------------------ */
/* Todas las formaciones, con el nombre y la voz de cada persona colocada
   (así cualquier componente puede ver la formación completa). */
function formacionesPara_(comps) {
  const porEmail = {};
  comps.forEach(function (c) { porEmail[c.email] = c; });
  let lista = [];
  try { lista = filas_('Formaciones'); } catch (e) { return []; }
  return lista.map(function (f) {
    let config = {}, asig = {};
    try { config = JSON.parse(f.config || '{}'); } catch (e) {}
    try { asig = JSON.parse(f.asig || '{}'); } catch (e) {}
    const nombres = {};
    Object.keys(asig).forEach(function (sitio) {
      const c = porEmail[asig[sitio]];
      if (c) nombres[c.email] = { n: c.nombre || '', a: c.apellidos || '', v: c.voz || '' };
      else delete asig[sitio];
    });
    return { id: f.id, tipo: f.tipo, evento: f.evento, config: config, asig: asig, nombres: nombres, actualizado: f.actualizado };
  });
}

function guardarFormacion_(req) {
  const f = req.formacion || {};
  if (!/^(base_concierto|base_calle|ev_[\w-]+)$/.test(String(f.id || ''))) throw new Error('Formación no válida');
  if (['concierto', 'calle', 'pie'].indexOf(f.tipo) < 0) throw new Error('Tipo de formación no válido');
  const config = JSON.stringify(f.config || {}), asig = JSON.stringify(f.asig || {});
  if (config.length + asig.length > 45000) throw new Error('La formación es demasiado grande');
  upsert_('Formaciones', ['id'], { id: f.id, tipo: f.tipo, evento: txt_(f.evento), config: config, asig: asig, actualizado: ahora_() });
  return true;
}

function borrarFormacion_(req) {
  if (!/^ev_[\w-]+$/.test(String(req.id || ''))) throw new Error('Solo se pueden borrar formaciones de actuaciones');
  borrar_('Formaciones', function (r) { return r.id === req.id; });
  return true;
}

/* ------------------------------------------------------------------ */
/* Invitaciones de primer acceso                                       */
/* ------------------------------------------------------------------ */
/* Se invita solo a correos dados de alta: componentes con correo propio y
   tutores de menores. Cada uno recibe un correo con su nombre, el enlace de la
   app, cómo entrar, cómo instalarla y el aviso de que debe rellenar la ficha.
   Estado de cada invitación: propiedad «inv_<correo>» = {f: fecha, e: estado, d: detalle}.
   Estados: enviada, error (no se pudo enviar), rebotada (llegó un aviso de no entrega), cola. */
const RESERVA_CORREOS = 15;   // se guardan para códigos de acceso y listados de ensayo

function correoValido_(m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(m || '')); }

function marcarAcceso_(email) {
  const cache = CacheService.getScriptCache(), k = 'acc_' + hash_(email);
  if (cache.get(k)) return;
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(k)) props.setProperty(k, ahoraISO_());
  cache.put(k, '1', 21600);
}

/* Quién debe recibir invitación, con su nombre y, si es tutor, sus menores. */
function destinatariosInv_() {
  const banda = propietario_(), todas = filas_('Componentes'), comps = componentes_();
  const nombre = function (c) { return ((c.nombre || '') + ' ' + (c.apellidos || '')).trim(); };
  const out = {};
  comps.forEach(function (c) {
    if (!correoValido_(c.email) || c.email === banda) return;
    out[c.email] = { email: c.email, nombre: nombre(c), componente: true, hijos: [], hecho: c.fichaCompleta === 'x' || !!c.fichaCompleta };
  });
  todas.forEach(function (c) {
    [[c.tutor, c.tutorNombre], [c.tutor2, c.tutor2Nombre]].forEach(function (par) {
      const t = String(par[0] || '').trim().toLowerCase(), tn = par[1] || '';
      if (!correoValido_(t) || t === banda) return;
      const propia = todas.filter(function (x) { return x.email === t; })[0];
      const r = out[t] || (out[t] = { email: t, nombre: (propia && nombre(propia)) || tn, componente: false, hijos: [], hecho: true, segundo: true });
      if (par[0] !== c.tutor2 || !c.fichaCompleta) r.segundo = false;
      // Al 2º tutor no le basta con que la ficha esté hecha (la hizo el otro): cuenta como dentro solo si ha entrado de verdad.
      if (par[0] === c.tutor2) r.hecho = false;
      if (!r.nombre && tn) r.nombre = tn;
      if (r.hijos.indexOf(nombre(c) || 'tu hijo/a') < 0) r.hijos.push(nombre(c) || 'tu hijo/a');
      if (!c.fichaCompleta) r.hecho = false;
    });
  });
  // Ya ha entrado: hay registro de acceso, o una sesión abierta, o su ficha (y la de sus menores) está completa.
  const props = PropertiesService.getScriptProperties().getProperties(), ses = {};
  Object.keys(props).forEach(function (k) { if (k.indexOf('ses_') === 0) try { ses[JSON.parse(props[k]).e] = true; } catch (e) {} });
  return Object.keys(out).map(function (m) {
    const r = out[m];
    r.acceso = props['acc_' + hash_(m)] || (ses[m] ? 'sí' : '') || (r.hecho && (r.componente || r.hijos.length) ? 'ficha' : '');
    try { r.inv = JSON.parse(props['inv_' + m] || 'null'); } catch (e) { r.inv = null; }
    delete r.hecho;
    return r;
  }).sort(function (a, b) { return (a.nombre || a.email).localeCompare(b.nombre || b.email, 'es'); });
}

function primerNombre_(r) { return String(r.nombre || '').split(' ')[0] || ''; }

function mensajeInv_(r) {
  const nom = primerNombre_(r);
  const tutor = r.hijos && r.hijos.length > 0;
  const hijos = (r.hijos || []).join(', ').replace(/, ([^,]*)$/, ' y $1');
  const asunto = 'Tu acceso a la app de la Agrupación Musical Cautivo';
  const p = function (t) { return '<p style="margin:0 0 14px">' + t + '</p>'; };
  const h = function (t) { return '<h3 style="font-size:16px;margin:22px 0 8px;color:#0D0E10">' + t + '</h3>'; };
  const li = function (a) { return '<ul style="margin:0 0 14px;padding-left:20px">' + a.map(function (x) { return '<li style="margin:0 0 6px">' + x + '</li>'; }).join('') + '</ul>'; };
  let html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#272A30;max-width:560px;margin:0 auto">' +
    '<div style="background:#0D0E10;color:#F3F4F6;padding:18px 22px;border-radius:10px 10px 0 0"><div style="font-size:18px;font-weight:bold">Agrupación Musical Cautivo</div><div style="color:#9CA3AF;font-size:13px">Toledo</div></div>' +
    '<div style="border:1px solid #e5e7eb;border-top:0;padding:22px;border-radius:0 0 10px 10px">' +
    p('Hola' + (nom ? ' ' + esc_(nom) : '') + ':') +
    (tutor
      ? p('La agrupación estrena su aplicación de gestión. Como tutor/a de <b>' + esc_(hijos) + '</b>, desde ella podrás ver el calendario de ensayos, calendario de actuaciones y confirmar su asistencia, consultar sus partituras y su sitio en cada formación, y mantener sus datos al día.' + (r.componente ? ' También tendrás acceso a todo lo tuyo como componente.' : ''))
      : p('La agrupación estrena su aplicación de gestión. Desde ella podrás ver el calendario de ensayos, calendario de actuaciones y confirmar tu asistencia, descargar las partituras de tu voz, ver tu sitio en cada formación y mantener tus datos al día.')) +
    '<p style="text-align:center;margin:22px 0"><a href="' + URL_APP + '" style="background:#0D0E10;color:#F3F4F6;text-decoration:none;padding:13px 26px;border-radius:999px;font-weight:bold;display:inline-block">Entrar en la app</a></p>' +
    h('Cómo entrar') +
    p('Entra siempre con este correo: <b>' + esc_(r.email) + '</b>. Por seguridad, la app solo deja pasar a los correos dados de alta por la agrupación.') +
    li(['<b>Si es un correo de Gmail:</b> pulsa «Iniciar sesión con Google».',
        '<b>Si es de otro tipo</b> (Hotmail, Outlook, iCloud, Yahoo…): pulsa «Entrar con un código por correo», escribe tu correo y te llegará un código de 6 dígitos. Si no lo ves, mira en el correo no deseado.']) +
    h('Primer acceso: ' + (tutor ? 'vuestros datos' : 'tu ficha')) +
    (tutor && r.segundo && !r.componente
      ? p('La ficha de ' + esc_(hijos) + ' ya está rellena. La primera vez, la app solo te pedirá tu nombre; después podrás ver sus convocatorias y responder por ' + (r.hijos.length > 1 ? 'ellos' : 'él o ella') + '. Si el otro tutor/a ya ha respondido, lo verás indicado y no hace falta que respondas de nuevo.')
      : tutor
      ? p('La primera vez, la app te pedirá tus datos como tutor/a (nombre y teléfono) y después la ficha de datos personales de ' + esc_(hijos) + (r.componente ? ', además de la tuya' : '') + '. Es obligatorio completarlas para seguir.')
      : p('La primera vez, la app te pedirá rellenar tu <b>ficha de datos personales</b>: nombre, fecha de nacimiento, teléfono, año de ingreso, voz, chaqueta e instrumento. Es obligatorio completarla para seguir.')) +
    p('Revisa bien los datos antes de guardar: una vez guardada, la ficha queda bloqueada y solo la junta puede modificarla.') +
    h('Instálala en tu móvil') +
    li(['<b>Android:</b> abre el enlace con Chrome, toca el menú ⋮ y elige «Instalar aplicación» (o «Añadir a pantalla de inicio»).',
        '<b>iPhone:</b> abre el enlace con Safari, toca el botón Compartir (el cuadrado con la flecha) y elige «Añadir a pantalla de inicio».']) +
    p('Así tendrás el escudo de la agrupación entre tus aplicaciones. La sesión se queda abierta; solo tendrás que volver a entrar si pasas 90 días sin usarla.') +
    p('Si tienes cualquier problema para entrar, responde a este correo.') +
    p('Un saludo,<br><b>Agrupación Musical Cautivo - Toledo</b><br>#SuenaLaImperial') +
    '</div></div>';
  return { asunto: asunto, html: html };
}

function guardarInv_(email, e, d) {
  PropertiesService.getScriptProperties().setProperty('inv_' + email, JSON.stringify({ f: ahoraISO_(), e: e, d: d || '' }));
}

function enviarInv_(r) {
  const m = mensajeInv_(r);
  try {
    MailApp.sendEmail({ to: r.email, subject: m.asunto, htmlBody: m.html, name: 'AM Cautivo', replyTo: propietario_() });
    guardarInv_(r.email, 'enviada');
    return true;
  } catch (err) {
    guardarInv_(r.email, 'error', explicarErrorCorreo_(err).replace('No se pudo enviar el listado: ', ''));
    return false;
  }
}

function cuotaInv_() { return Math.max(0, MailApp.getRemainingDailyQuota() - RESERVA_CORREOS); }

/* Envía a una persona (email) o a todas las que todavía no han entrado (modo «pendientes»).
   Lo que no cabe en el límite diario de Google queda en cola y sale solo en cuanto haya cupo. */
function invitar_(req) {
  const todos = destinatariosInv_();
  let lista;
  if (req.email) {
    lista = todos.filter(function (r) { return r.email === String(req.email).toLowerCase(); });
    if (!lista.length) throw new Error('Ese correo no está dado de alta');
  } else {
    lista = todos.filter(function (r) { return !r.acceso && (req.reenviar || !r.inv || r.inv.e !== 'enviada'); });
  }
  const props = PropertiesService.getScriptProperties();
  let cola = JSON.parse(props.getProperty('inv_cola') || '[]');
  let cupo = cuotaInv_(), env = 0, err = 0;
  lista.forEach(function (r) {
    if (cupo <= 0) { if (cola.indexOf(r.email) < 0) cola.push(r.email); guardarInv_(r.email, 'cola'); return; }
    cola = cola.filter(function (m) { return m !== r.email; });
    if (enviarInv_(r)) env++; else err++;
    cupo--;
  });
  props.setProperty('inv_cola', JSON.stringify(cola));
  return { enviados: env, errores: err, enCola: cola.length, lista: destinatariosInv_(), cuota: cuotaInv_() };
}

/* Corrige un correo mal escrito (de un componente o de un tutor/a): lo cambia en todas las
   pestañas, anula la invitación enviada al correo equivocado (ya no puede entrar con él:
   se cierran sus sesiones y sus códigos) y, si se pide, manda la invitación al correcto. */
function cambiarColumna_(n, cols, antes, nuevo) {
  const sh = hoja_(n), cab = cabecera_(sh), last = sh.getLastRow();
  if (last < 2) return 0;
  const idx = cols.map(function (k) { return cab.indexOf(k); }).filter(function (i) { return i >= 0; });
  if (!idx.length) return 0;
  const rango = sh.getRange(2, 1, last - 1, cab.length), datos = rango.getDisplayValues();
  let n2 = 0;
  datos.forEach(function (r) { idx.forEach(function (i) { if (String(r[i]).trim().toLowerCase() === antes) { r[i] = nuevo; n2++; } }); });
  if (n2) rango.setNumberFormat('@').setValues(datos);
  return n2;
}

function cambiarCorreo_(req) {
  const antes = String(req.antes || '').trim().toLowerCase(), nuevo = String(req.nuevo || '').trim().toLowerCase();
  if (!antes) throw new Error('Falta el correo que hay que cambiar');
  if (!correoValido_(nuevo)) throw new Error('El correo nuevo no es válido');
  if (nuevo === antes) throw new Error('El correo nuevo es igual al anterior');
  const banda = propietario_();
  if (antes === banda || nuevo === banda) throw new Error('No se puede usar la cuenta de la agrupación');
  const todas = filas_('Componentes');
  const esta = todas.some(function (c) { return c.email === antes || tutoresDe_(c).indexOf(antes) >= 0; });
  if (!esta) throw new Error('Ese correo no está dado de alta');
  if (todas.some(function (c) { return c.email === nuevo; })) throw new Error('El correo ' + nuevo + ' ya pertenece a otra persona dada de alta');
  const gest = filas_('Gestores');
  if (gest.some(function (g) { return g.email === nuevo; }) && gest.some(function (g) { return g.email === antes; })) throw new Error('El correo ' + nuevo + ' ya es gestor');

  cambiarColumna_('Componentes', ['email', 'tutor', 'tutor2'], antes, nuevo);
  cambiarColumna_('Gestores', ['email'], antes, nuevo);
  cambiarColumna_('Respuestas', ['email', 'por'], antes, nuevo);
  cambiarColumna_('Asistencia', ['email'], antes, nuevo);
  // Formaciones: cada sitio guarda el correo de quien lo ocupa
  filas_('Formaciones').forEach(function (f) {
    let asig;
    try { asig = JSON.parse(f.asig || '{}'); } catch (e) { return; }
    let cambia = false;
    Object.keys(asig).forEach(function (s) { if (String(asig[s]).toLowerCase() === antes) { asig[s] = nuevo; cambia = true; } });
    if (cambia) upsert_('Formaciones', ['id'], { id: f.id, asig: JSON.stringify(asig) });
  });
  // Registros de la junta que guarden el correo (p. ej. quién publica en RRSS)
  const shR = hoja_('Registros'), cabR = cabecera_(shR), iD = cabR.indexOf('datos'), lastR = shR.getLastRow();
  if (iD >= 0 && lastR > 1) {
    const rg = shR.getRange(2, iD + 1, lastR - 1, 1), v = rg.getDisplayValues(), buscar = '"' + antes + '"';
    let cambia = false;
    v.forEach(function (r) { if (String(r[0]).toLowerCase().indexOf(buscar) >= 0) { r[0] = String(r[0]).split(buscar).join('"' + nuevo + '"'); cambia = true; } });
    if (cambia) rg.setNumberFormat('@').setValues(v);
  }
  // El correo equivocado deja de servir: fuera invitación, cola, accesos, sesiones y códigos.
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('inv_' + antes);
  props.deleteProperty('acc_' + hash_(antes));
  const cola = JSON.parse(props.getProperty('inv_cola') || '[]').filter(function (m) { return m !== antes; });
  props.setProperty('inv_cola', JSON.stringify(cola));
  cerrarSesionesDe_(antes);
  try { const cache = CacheService.getScriptCache(); cache.remove('cod_' + hash_(antes)); cache.remove('acc_' + hash_(antes)); } catch (e) {}

  let invitado = false, enCola = false;
  if (req.invitar) {
    const r = invitar_({ email: nuevo });
    invitado = r.enviados > 0; enCola = r.enCola > 0 && !invitado;
  }
  return { invitado: invitado, enCola: enCola, lista: destinatariosInv_(), cuota: cuotaInv_(), cola: JSON.parse(props.getProperty('inv_cola') || '[]').length };
}

function procesarColaInv_() {
  const props = PropertiesService.getScriptProperties();
  let cola = JSON.parse(props.getProperty('inv_cola') || '[]');
  if (!cola.length) return;
  let cupo = cuotaInv_();
  if (cupo <= 0) return;
  const todos = {};
  destinatariosInv_().forEach(function (r) { todos[r.email] = r; });
  const resto = [];
  cola.forEach(function (m) {
    const r = todos[m];
    if (!r || r.acceso) return;
    if (cupo <= 0) { resto.push(m); return; }
    enviarInv_(r); cupo--;
  });
  props.setProperty('inv_cola', JSON.stringify(resto));
}

/* Busca en el correo de la agrupación los avisos de «no entregado» que hayan
   llegado después de cada invitación y marca esas invitaciones como rebotadas. */
function revisarRebotes_(lista) {
  const enviadas = {};
  lista.forEach(function (r) { if (r.inv && (r.inv.e === 'enviada' || r.inv.e === 'rebotada')) enviadas[r.email] = Date.parse(r.inv.f); });
  const correos = Object.keys(enviadas);
  if (!correos.length) return;
  const hilos = GmailApp.search('from:(mailer-daemon OR postmaster) newer_than:30d', 0, 100);
  hilos.forEach(function (t) {
    t.getMessages().forEach(function (msg) {
      const cuando = msg.getDate().getTime(), cuerpo = msg.getPlainBody() || '';
      const txt = cuerpo.toLowerCase();
      correos.forEach(function (m) {
        if (cuando < enviadas[m] || txt.indexOf(m) < 0) return;
        const linea = cuerpo.split(/\n/).map(function (l) { return l.trim(); }).filter(function (l) { return l && l.toLowerCase().indexOf(m) < 0 && l.length > 25; })[0] || '';
        guardarInv_(m, 'rebotada', 'Google avisó de que no se pudo entregar' + (linea ? ': «' + linea.slice(0, 160) + '»' : '.'));
        enviadas[m] = Infinity;
      });
    });
  });
}

function invitaciones_(req) {
  let lista = destinatariosInv_(), rebotes = 'ok';
  try { revisarRebotes_(lista); lista = destinatariosInv_(); }
  catch (err) { rebotes = /permis|autoriz|authoriz|gmail/i.test(String(err)) ? 'sin_permiso' : 'error'; }
  return { lista: lista, revision: revisionInv_(), cuota: cuotaInv_(), cola: JSON.parse(PropertiesService.getScriptProperties().getProperty('inv_cola') || '[]').length, rebotes: rebotes };
}

/* Vista previa del correo tal y como le llegaría a una persona (o a ti mismo), y envío de prueba. */
function invitacionMuestra_(req, yo) {
  const todos = destinatariosInv_();
  const r = todos.filter(function (x) { return x.email === String(req.email || '').toLowerCase(); })[0] ||
    { email: yo.email, nombre: (todos.filter(function (x) { return x.email === yo.email; })[0] || {}).nombre || '', componente: true, hijos: [] };
  const m = mensajeInv_(r);
  if (req.enviar) MailApp.sendEmail({ to: yo.email, subject: '[Prueba] ' + m.asunto, htmlBody: m.html, name: 'AM Cautivo', replyTo: propietario_() });
  return m;
}

/* Ejecútala una vez desde el editor (elige «autorizarInvitaciones» y pulsa Ejecutar) y
   acepta los permisos: así la app puede comprobar si alguna invitación ha rebotado. */
function autorizarInvitaciones() {
  GmailApp.search('from:mailer-daemon newer_than:1d', 0, 1);
  activadorListados_();
  Logger.log('Permisos correctos. Correos que quedan hoy: ' + MailApp.getRemainingDailyQuota());
}

/* Filas de Componentes que no corresponden a una invitación propia, con el motivo:
   así se ve por qué el número de invitaciones no coincide con el de filas. */
function revisionInv_() {
  const banda = propietario_(), todas = filas_('Componentes'), out = [], vistos = {};
  const nombre = function (c) { return ((c.nombre || '') + ' ' + (c.apellidos || '')).trim() || c.email || '(fila sin nombre)'; };
  todas.forEach(function (c) {
    const m = String(c.email || '').trim().toLowerCase(), t = tutoresDe_(c).filter(correoValido_).join(' y ');
    if (m && m === banda) { out.push({ nombre: nombre(c), email: m, motivo: 'Es la cuenta de la agrupación: no se invita.' }); return; }
    if (!correoValido_(m)) {
      if (t) out.push({ nombre: nombre(c), email: m, motivo: 'Menor sin correo: la invitación le llega a su tutor/a (' + t + ').' });
      else out.push({ nombre: nombre(c), email: m, motivo: m && m.indexOf('sin-correo') !== 0 ? 'El correo no es válido («' + m + '»): corrígelo en la hoja.' : 'No tiene correo ni tutor con correo: no se le puede invitar.' });
      return;
    }
    if (vistos[m]) out.push({ nombre: nombre(c), email: m, motivo: 'Correo repetido: ya está en otra fila (' + vistos[m] + '). Solo se manda una invitación.' });
    else vistos[m] = nombre(c);
  });
  return out;
}

/* ------------------------------------------------------------------ */
/* Dirección musical: repertorio de marchas y guiones                   */
/* ------------------------------------------------------------------ */
/* Las ve toda la junta y los gestores; las cambian los gestores y quien
   tenga el cargo «Dirección Musical». Los guiones (PDF) van a la carpeta de partituras. */
function asegurarHoja_(n) {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(n)) return;
  const sh = ss.insertSheet(n);
  sh.getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight('bold').setBackground('#181A1F').setFontColor('#F3F4F6');
  sh.setFrozenRows(1);
  sh.getRange(1, 1, sh.getMaxRows(), HOJAS[n].length).setNumberFormat('@');
}

function marchas_() {
  asegurarHoja_('Marchas');
  return filas_('Marchas').map(function (m) { m.repertorios = m.repertorios ? m.repertorios.split('|') : []; return m; });
}

function soloDireccion_(yo) { if (!yo.dirMusical) throw new Error('Solo Dirección musical y los gestores pueden cambiar el repertorio'); }

function guardarMarcha_(req, yo) {
  soloDireccion_(yo); asegurarHoja_('Marchas');
  const m = req.marcha || {};
  const titulo = txt_(m.titulo);
  if (!titulo) throw new Error('Escribe el título de la marcha');
  const reps = (m.repertorios || []).filter(function (r) { return REPERTORIOS.indexOf(r) >= 0; });
  if (!reps.length) throw new Error('Elige al menos un repertorio');
  const id = txt_(m.id) || Utilities.getUuid().slice(0, 13);
  if (filas_('Marchas').some(function (x) { return x.id !== id && x.titulo.toLowerCase() === titulo.toLowerCase(); })) throw new Error('Ya hay una marcha con ese título');
  upsert_('Marchas', ['id'], { id: id, titulo: titulo, compositor: txt_(m.compositor), repertorios: reps.join('|'), notas: txt_(m.notas), actualizado: ahora_() });
  return marchas_().filter(function (x) { return x.id === id; })[0];
}

function borrarMarcha_(req, yo) {
  soloDireccion_(yo);
  const m = filas_('Marchas').filter(function (x) { return x.id === req.id; })[0];
  if (m && m.guionId) { try { DriveApp.getFileById(m.guionId).setTrashed(true); } catch (e) {} }
  borrar_('Marchas', function (r) { return r.id === req.id; });
  return true;
}

function subirGuion_(req, yo) {
  soloDireccion_(yo);
  const m = filas_('Marchas').filter(function (x) { return x.id === req.id; })[0];
  if (!m) throw new Error('La marcha ya no existe');
  const bytes = Utilities.base64Decode(req.datos);
  if (bytes.length > MAX_BYTES) throw new Error('Archivo de más de 20 MB');
  const blob = Utilities.newBlob(bytes, req.tipo || 'application/pdf', 'Guion - ' + m.titulo + (/\.\w+$/.exec(txt_(req.nombre)) || ['.pdf'])[0]);
  const file = carpeta_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  if (m.guionId) { try { DriveApp.getFileById(m.guionId).setTrashed(true); } catch (e) {} }
  upsert_('Marchas', ['id'], { id: m.id, guionId: file.getId(), guionNombre: blob.getName(), actualizado: ahora_() });
  return marchas_().filter(function (x) { return x.id === m.id; })[0];
}

function quitarGuion_(req, yo) {
  soloDireccion_(yo);
  const m = filas_('Marchas').filter(function (x) { return x.id === req.id; })[0];
  if (!m) throw new Error('La marcha ya no existe');
  if (m.guionId) { try { DriveApp.getFileById(m.guionId).setTrashed(true); } catch (e) {} }
  upsert_('Marchas', ['id'], { id: m.id, guionId: '', guionNombre: '', actualizado: ahora_() });
  return marchas_().filter(function (x) { return x.id === m.id; })[0];
}

/* ------------------------------------------------------------------ */
/* Junta: registros de cada ámbito (presupuestos, contratos, inventarios…) */
/* ------------------------------------------------------------------ */
/* Cada registro guarda sus campos en «datos» (JSON). Los documentos adjuntos se guardan
   en la carpeta «Documentos junta AM Cautivo» SIN compartir: solo se descargan a través
   de la app, y solo la junta y los gestores pueden pedirlos. */
function puedeArea_(yo, area) {
  if (!AREA_CARGOS[area]) throw new Error('Ámbito no válido');
  return yo.gestor || AREA_CARGOS[area].indexOf(yo.cargo) >= 0;
}

function carpetaJunta_() {
  const it = DriveApp.getFoldersByName(CARPETA_JUNTA);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_JUNTA);
}

function registros_() {
  asegurarHoja_('Registros');
  return filas_('Registros').map(function (r) {
    let d = {};
    try { d = JSON.parse(r.datos || '{}'); } catch (e) {}
    return { id: r.id, area: r.area, sec: r.seccion, d: d, fileId: r.fileId ? 'si' : '', fileNombre: r.fileNombre, creado: r.creado, actualizado: r.actualizado, autor: r.autor };
  });
}

function guardarRegistro_(req, yo) {
  asegurarHoja_('Registros');
  const area = txt_(req.area), sec = txt_(req.sec);
  if (!puedeArea_(yo, area)) throw new Error('Solo el titular del cargo y los gestores pueden modificar este apartado');
  if (!/^[a-z0-9-]{1,40}$/.test(sec)) throw new Error('Apartado no válido');
  let prev = req.id ? filas_('Registros').filter(function (x) { return x.id === req.id; })[0] : null;
  if (prev && (prev.area !== area || prev.seccion !== sec)) throw new Error('Registro no válido');
  // Saldo inicial de tesorería: uno solo; el tesorero lo fija la primera vez y después solo con permiso de un gestor.
  const saldo = area === 'tesoreria' && sec === 'saldo-inicial';
  if (saldo) {
    prev = prev || filas_('Registros').filter(function (x) { return x.area === area && x.seccion === sec; })[0] || null;
    if (prev && !yo.gestor && (function () { try { return JSON.parse(prev.datos || '{}').abierto !== '1'; } catch (e) { return true; } })())
      throw new Error('El saldo inicial ya está fijado. Para cambiarlo, un gestor tiene que dar permiso.');
  }
  const d = {};
  Object.keys(req.datos || {}).slice(0, 40).forEach(function (k) { if (/^[a-zA-Z0-9]{1,30}$/.test(k)) d[k] = txt_(req.datos[k]); });
  if (saldo) { d.abierto = ''; d.fijadoPor = yo.email; d.fijadoEl = ahora_(); }
  const fila = { id: prev ? prev.id : Utilities.getUuid().slice(0, 13), area: area, seccion: sec, datos: JSON.stringify(d), actualizado: ahora_(), autor: yo.email };
  if (!prev) fila.creado = ahora_();
  if (req.archivo && req.archivo.datos) {
    const bytes = Utilities.base64Decode(req.archivo.datos);
    if (bytes.length > MAX_BYTES) throw new Error('Archivo de más de 20 MB');
    const file = carpetaJunta_().createFile(Utilities.newBlob(bytes, req.archivo.tipo || 'application/pdf', txt_(req.archivo.nombre) || 'documento.pdf'));
    if (prev && prev.fileId) { try { DriveApp.getFileById(prev.fileId).setTrashed(true); } catch (e) {} }
    fila.fileId = file.getId(); fila.fileNombre = file.getName(); fila.fileTipo = req.archivo.tipo || '';
  } else if (req.quitarArchivo && prev && prev.fileId) {
    try { DriveApp.getFileById(prev.fileId).setTrashed(true); } catch (e) {}
    fila.fileId = ''; fila.fileNombre = ''; fila.fileTipo = '';
  }
  upsert_('Registros', ['id'], fila);
  return registros_().filter(function (r) { return r.id === fila.id; })[0];
}

function borrarRegistro_(req, yo) {
  const prev = filas_('Registros').filter(function (x) { return x.id === req.id; })[0];
  if (!prev) return true;
  if (!puedeArea_(yo, prev.area)) throw new Error('Solo el titular del cargo y los gestores pueden modificar este apartado');
  if (prev.seccion === 'saldo-inicial' && !yo.gestor) throw new Error('Solo un gestor puede borrar el saldo inicial');
  if (prev.fileId) { try { DriveApp.getFileById(prev.fileId).setTrashed(true); } catch (e) {} }
  borrar_('Registros', function (r) { return r.id === req.id; });
  return true;
}

/* Descarga de un documento de la junta (solo junta y gestores). */
function archivo_(req, yo) {
  if (!yo.ver) throw new Error('No tienes acceso a este documento');
  const r = filas_('Registros').filter(function (x) { return x.id === req.id; })[0];
  if (!r || !r.fileId) throw new Error('El documento ya no existe');
  const b = DriveApp.getFileById(r.fileId).getBlob();
  return { nombre: r.fileNombre || b.getName(), tipo: b.getContentType(), datos: Utilities.base64Encode(b.getBytes()) };
}

/* Copia de cada listado de ensayo enviado a Dirección musical. */
function archivarListado_(e, pdf, si, no, pe) {
  asegurarHoja_('Registros');
  const file = carpetaJunta_().createFile(pdf.copyBlob().setName(pdf.getName()));
  const previo = filas_('Registros').filter(function (x) { return x.area === 'direccion' && x.seccion === 'listados' && (function () { try { return JSON.parse(x.datos || '{}').evento === e.id; } catch (er) { return false; } })(); })[0];
  if (previo && previo.fileId) { try { DriveApp.getFileById(previo.fileId).setTrashed(true); } catch (er) {} }
  upsert_('Registros', ['id'], {
    id: previo ? previo.id : Utilities.getUuid().slice(0, 13), area: 'direccion', seccion: 'listados',
    datos: JSON.stringify({ evento: e.id, titulo: e.titulo || 'Ensayo', fecha: e.fecha, hora: e.hora || '', asisten: String(si), noAsisten: String(no), sinRespuesta: String(pe) }),
    fileId: file.getId(), fileNombre: file.getName(), fileTipo: 'application/pdf', creado: ahora_(), actualizado: ahora_(), autor: 'automático'
  });
}

/* Solicitudes de incorporación: respuestas del formulario de Google vinculado a esta hoja
   (la que indique Config con la clave «hojaSolicitudes»; si no, la pestaña vinculada ahora al formulario;
   si no, la primera «Respuestas de formulario…»). */
function solicitudes_() {
  const ss = SpreadsheetApp.getActive();
  let nombre = '';
  filas_('Config').forEach(function (r) { if (r.clave === 'hojaSolicitudes') nombre = r.valor; });
  let sh = nombre ? ss.getSheetByName(nombre) : null;
  // La pestaña que recibe ahora las respuestas (al volver a vincular, Google crea otra nueva y la antigua deja de recibirlas)
  if (!sh) sh = ss.getSheets().filter(function (s) { try { return !!s.getFormUrl(); } catch (e) { return false; } })[0] || null;
  if (!sh) sh = ss.getSheets().filter(function (s) { return /^(Respuestas de formulario|Form Responses)/i.test(s.getName()); })[0] || null;
  if (!sh || sh.getLastRow() < 1) return { hoja: '', cabecera: [], filas: [] };
  const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), 501), sh.getLastColumn()).getDisplayValues();
  return { hoja: sh.getName(), cabecera: v[0], filas: v.slice(1).filter(function (f) { return f.some(function (x) { return String(x).trim(); }); }) };
}

/* Aceptar una solicitud de nueva incorporación: la marca como «Aceptada» y da de alta el perfil
   del nuevo componente con los datos del formulario (revisados por secretaría). Lo pueden hacer
   el titular de Secretaría y los gestores. */
function aceptarSolicitud_(req, yo) {
  if (!puedeArea_(yo, 'secretaria')) throw new Error('Solo el titular de Secretaría y los gestores pueden aceptar solicitudes');
  const ref = txt_(req.ref);
  if (!ref) throw new Error('Solicitud no válida');
  const c = req.comp || {}, ok = function (m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m); };
  const nombre = txt_(c.nombre).slice(0, 80);
  if (!nombre) throw new Error('Indica el nombre');
  let email = String(c.email || '').trim().toLowerCase();
  const comps = filas_('Componentes');
  if (email) {
    if (!ok(email)) throw new Error('El correo para entrar no es válido');
    if (email === propietario_()) throw new Error('Ese correo es el de la cuenta de la agrupación');
    if (comps.some(function (x) { return x.email === email; })) throw new Error('Ese correo ya está dado de alta');
  } else email = 'sin-correo-' + Utilities.getUuid().slice(0, 8);
  {
    const regsSol = filas_('Registros').filter(function (r) { return r.area === 'secretaria' && r.seccion === 'solicitudes'; });
    let prev = null, d = {};
    regsSol.forEach(function (r) { try { const x = JSON.parse(r.datos || '{}'); if (x.ref === ref) { prev = r; d = x; } } catch (e) {} });
    if (d.estado === 'Aceptada') throw new Error('Esta solicitud ya estaba aceptada');
    const tutor = String(c.tutor || '').trim().toLowerCase(), contacto = String(c.emailContacto || '').trim().toLowerCase();
    upsert_('Componentes', ['email'], {
      email: email, nombre: nombre, apellidos: txt_(c.apellidos).slice(0, 120), voz: VOCES.indexOf(c.voz) >= 0 ? c.voz : '', cargo: 'Componente',
      nacimiento: /^\d{4}-\d{2}-\d{2}$/.test(c.nacimiento || '') ? c.nacimiento : '', telefono: txt_(c.telefono).slice(0, 30),
      emailContacto: ok(contacto) ? contacto : '', tutor: ok(tutor) ? tutor : '', tutorNombre: txt_(c.tutorNombre).slice(0, 120), tutorTelefono: txt_(c.tutorTelefono).slice(0, 30),
      alta: ahora_(), actualizado: ahora_()
    });
    d.ref = ref; d.estado = 'Aceptada'; d.fecha = Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd'); d.por = yo.email; d.componente = email;
    d.nombreTxt = (nombre + ' ' + txt_(c.apellidos)).trim(); d.motivo = '';
    asegurarHoja_('Registros');
    const fila = { id: prev ? prev.id : Utilities.getUuid().slice(0, 13), area: 'secretaria', seccion: 'solicitudes', datos: JSON.stringify(d), actualizado: ahora_(), autor: yo.email };
    if (!prev) fila.creado = ahora_();
    upsert_('Registros', ['id'], fila);
    let invitado = false;
    if (req.invitar && email.indexOf('sin-correo-') !== 0) { try { invitar_({ email: email }); invitado = true; } catch (e) { Logger.log('Invitación tras aceptar solicitud: ' + e); } }
    return { componente: email, invitado: invitado, registro: registros_().filter(function (r) { return r.id === fila.id; })[0] };
  }
}

/* RRSS: a la fecha y hora de cada publicación planificada (con «avisar» marcado y sin publicar),
   manda un correo a quien la publica con el texto y el archivo. Lo llama el activador de 5 minutos. */
function avisosRRSS_() {
  const ahora = Date.now();
  let comps = null;
  filas_('Registros').forEach(function (r) {
    if (r.area !== 'secretaria' || r.seccion !== 'rrss') return;
    let d; try { d = JSON.parse(r.datos || '{}'); } catch (e) { return; }
    if (d.aviso !== '1' || d.avisado || d.estado === 'Publicada' || !/^\d{4}-\d{2}-\d{2}$/.test(d.fecha || '')) return;
    const t = Utilities.parseDate(d.fecha + ' ' + (/^\d{2}:\d{2}$/.test(d.hora || '') ? d.hora : '10:00'), 'Europe/Madrid', 'yyyy-MM-dd HH:mm').getTime();
    if (ahora < t || ahora > t + 12 * 3600000) return;
    comps = comps || filas_('Componentes');
    const valido = function (m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m || ''); };
    let dest = [];
    const resp = comps.filter(function (c) { return c.email === d.responsable; })[0];
    if (resp) [resp.email, resp.emailContacto].forEach(function (m) { if (valido(m) && m.indexOf('sin-correo-') !== 0 && dest.indexOf(m) < 0) dest.push(m); });
    if (!dest.length) comps.forEach(function (c) { if (c.cargo === 'Secretario/RRSS') [c.email, c.emailContacto].forEach(function (m) { if (valido(m) && dest.indexOf(m) < 0) dest.push(m); }); });
    if (!dest.length) dest.push(propietario_());
    const att = [];
    if (r.fileId) { try { const b = DriveApp.getFileById(r.fileId).getBlob(); if (b.getBytes().length < 20 * 1024 * 1024) att.push(b); } catch (e) {} }
    const redes = String(d.redes || '').split(/\s*,\s*/).filter(String);
    MailApp.sendEmail({
      to: dest.join(','),
      subject: 'Publicación para ' + (redes.join(', ') || 'redes') + ' · ' + (d.titulo || 'sin título'),
      htmlBody: '<p>Toca publicar ' + (d.hora ? 'a las <b>' + esc_(d.hora) + '</b> ' : 'hoy ') + 'en <b>' + esc_(redes.join(', ') || 'las redes') + '</b>' + (d.tipo ? ' (' + esc_(d.tipo) + ')' : '') + ':</p>' +
        '<h3 style="margin:8px 0">' + esc_(d.titulo || '') + '</h3>' +
        (d.texto ? '<p style="white-space:pre-line;border-left:3px solid #9CA3AF;padding-left:10px">' + esc_(d.texto) + '</p>' : '<p><i>Sin texto preparado.</i></p>') +
        (d.enlace ? '<p>Enlace: ' + esc_(d.enlace) + '</p>' : '') +
        (att.length ? '<p>Va adjunto el archivo para publicar.</p>' : r.fileId ? '<p>El archivo pesa demasiado para adjuntarlo: descárgalo desde la app (Junta → Secretaría y RRSS → RRSS).</p>' : '') +
        '<p>Cuando esté publicada, márcala como «Publicada» en la app: ' + URL_APP + '#junta/secretaria/rrss</p>',
      attachments: att,
      name: 'AM Cautivo'
    });
    d.avisado = ahora_();
    upsert_('Registros', ['id'], { id: r.id, datos: JSON.stringify(d), actualizado: ahora_() });
  });
}

/* Un gestor permite que el tesorero vuelva a fijar el saldo inicial (una vez). */
function abrirSaldo_(req, yo) {
  const prev = filas_('Registros').filter(function (x) { return x.area === 'tesoreria' && x.seccion === 'saldo-inicial'; })[0];
  if (!prev) throw new Error('Todavía no hay saldo inicial');
  const d = JSON.parse(prev.datos || '{}'); d.abierto = '1'; d.abiertoPor = yo.email;
  upsert_('Registros', ['id'], { id: prev.id, datos: JSON.stringify(d), actualizado: ahora_() });
  return registros_().filter(function (r) { return r.id === prev.id; })[0];
}

/* ------------------------------------------------------------------ */
/* Copia de seguridad diaria (02:50) y comprobación automática (03:00) */
/* ------------------------------------------------------------------ */
/* Las lanza el activador de cada 5 minutos («enviarListadosPendientes»).
   - Copia completa de la hoja de cálculo en «Copias de seguridad AM Cautivo/Hoja de cálculo»
     (se guardan las de los últimos 30 días y la del día 1 de cada mes durante un año).
   - Copia de cada partitura, guion y documento de la junta en «…/Archivos» (solo los nuevos;
     aunque se borre el original, la copia se queda).
   - A las 03:00 se comprueba que todo esté bien; si algo falla, se avisa por correo a la
     cuenta de la agrupación explicando cómo arreglarlo. */
const CARPETA_COPIAS = 'Copias de seguridad AM Cautivo';
const HORA_COPIA = '02:50', HORA_COMPROBACION = '03:00', HORA_MENSUAL = '03:10';
const COPIA_MENSUAL_A = 'sebastiantorresgr@gmail.com';   // recibe el día 1 de cada mes la copia en Excel

function req0(e) { try { return JSON.parse(e.postData.contents || '{}').action || ''; } catch (x) { return ''; } }

function anotarError_(accion, m) {
  const props = PropertiesService.getScriptProperties();
  let l = []; try { l = JSON.parse(props.getProperty('err_log') || '[]'); } catch (e) {}
  l.push({ f: ahora_(), a: accion, m: String(m).slice(0, 300) });
  props.setProperty('err_log', JSON.stringify(l.slice(-30)));
}

function hoyMadrid_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd'); }
function horaMadrid_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'HH:mm'); }

function subcarpeta_(padre, nombre) { const it = padre.getFoldersByName(nombre); return it.hasNext() ? it.next() : padre.createFolder(nombre); }
function carpetaCopias_() {
  const it = DriveApp.getFoldersByName(CARPETA_COPIAS), f = it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_COPIAS);
  try { PropertiesService.getScriptProperties().setProperty('bk_url', f.getUrl()); } catch (e) {}
  return f;
}

function tareasNocturnas_() {
  const props = PropertiesService.getScriptProperties(), hoy = hoyMadrid_(), h = horaMadrid_();
  if (h >= HORA_COPIA && props.getProperty('bk_dia') !== hoy) { copiaSeguridad_(); return; }
  if (h >= HORA_COMPROBACION && props.getProperty('chk_dia') !== hoy) { comprobacion_(false); return; }
  if (hoy.slice(8) === '01' && h >= HORA_MENSUAL && props.getProperty('mes_env') !== hoy.slice(0, 7)) { copiaMensual_(); return; }
  if (props.getProperty('bk_pend') === '1' && (h < '07:00' || h > '23:00')) espejarArchivos_(Date.now() + 4 * 60000);
}

function copiaSeguridad_() {
  const props = PropertiesService.getScriptProperties(), hoy = hoyMadrid_();
  props.setProperty('bk_dia', hoy);
  try {
    const ss = SpreadsheetApp.getActive(), raiz = carpetaCopias_(), dest = subcarpeta_(raiz, 'Hoja de cálculo');
    const filas = {};
    ss.getSheets().forEach(function (s) { filas[s.getName()] = s.getLastRow(); });
    const nombre = 'Copia AM Cautivo ' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH-mm');
    const copia = DriveApp.getFileById(ss.getId()).makeCopy(nombre, dest);
    // Google copia también el formulario de solicitudes vinculado a la hoja: esa copia se tira a la papelera
    // para que no aparezcan formularios repetidos en Drive (ver quitarFormularioCopia_).
    quitarFormularioCopia_(ss, copia.getId());
    // Estado de invitaciones y accesos (no está en la hoja)
    const extra = {}, todas = props.getProperties();
    Object.keys(todas).forEach(function (k) { if (/^(inv_|acc_|listado_)/.test(k)) extra[k] = todas[k]; });
    dest.createFile(nombre + ' - estado.json', JSON.stringify(extra), 'application/json');
    props.setProperty('bk_ultima', JSON.stringify({ f: ahora_(), id: copia.getId(), url: copia.getUrl(), filas: filas }));
    props.deleteProperty('bk_error');
    limpiarCopias_(dest);
    props.setProperty('bk_pend', '1');
    espejarArchivos_(Date.now() + 3 * 60000);
  } catch (err) {
    props.setProperty('bk_error', JSON.stringify({ f: ahora_(), m: String(err && err.message || err) }));
    throw err;
  }
}

/* Al copiar una hoja de cálculo que tiene un formulario vinculado, Google copia también el formulario
   (queda en la misma carpeta que el original, unido a la copia). Así aparecían en Drive formularios
   repetidos («Copia de …»): si se edita o se reparte uno de ellos, las respuestas no llegan a la app.
   Esta función busca el formulario de la copia y lo manda a la papelera (nunca el original). */
function idFormularioDe_(hoja) {
  try { const u = hoja.getFormUrl(); return u ? FormApp.openByUrl(u).getId() : ''; } catch (e) { return ''; }
}
function quitarFormularioCopia_(ss, copiaId) {
  try {
    const orig = idFormularioDe_(ss);
    if (!orig) return false;                       // la hoja original no tiene formulario: no se copia ninguno
    for (let i = 0; i < 3; i++) {
      const fid = idFormularioDe_(SpreadsheetApp.openById(copiaId));
      if (fid) { if (fid !== orig) DriveApp.getFileById(fid).setTrashed(true); return true; }
      Utilities.sleep(2000);
    }
  } catch (e) { Logger.log('quitarFormularioCopia_: ' + e); }
  return false;
}

/* Ejecutar UNA VEZ a mano en Apps Script (pide el permiso de Formularios): manda a la papelera los
   formularios copiados por las copias de seguridad que ya se hicieron. El formulario original no se toca.
   Lo que va a la papelera se puede recuperar durante 30 días. */
function limpiarFormulariosCopia() {
  const ss = SpreadsheetApp.getActive(), orig = idFormularioDe_(ss);
  if (!orig) { Logger.log('La hoja no tiene ningún formulario vinculado. Vincula primero el formulario original.'); return; }
  const dest = subcarpeta_(carpetaCopias_(), 'Hoja de cálculo'), it = dest.getFilesByType(MimeType.GOOGLE_SHEETS);
  let n = 0, vistos = 0;
  while (it.hasNext()) {
    const f = it.next(); vistos++;
    try {
      const fid = idFormularioDe_(SpreadsheetApp.openById(f.getId()));
      if (fid && fid !== orig) { const ff = DriveApp.getFileById(fid); if (!ff.isTrashed()) { ff.setTrashed(true); n++; } }
    } catch (e) { Logger.log(f.getName() + ': ' + e); }
  }
  Logger.log('Copias revisadas: ' + vistos + '. Formularios copiados enviados a la papelera: ' + n + '. Formulario original: ' + FormApp.openById(orig).getTitle());
}

/* Se quedan las copias de los últimos 30 días y la del día 1 de cada mes durante 12 meses. */
function limpiarCopias_(dest) {
  const ahora = Date.now(), it = dest.getFiles();
  while (it.hasNext()) {
    const f = it.next(), m = /(\d{4})-(\d{2})-(\d{2})/.exec(f.getName());
    if (!m) continue;
    const dias = (ahora - new Date(+m[1], +m[2] - 1, +m[3]).getTime()) / 864e5;
    if ((dias > 30 && m[3] !== '01') || dias > 370) f.setTrashed(true);
  }
}

/* Copia los archivos nuevos (partituras, guiones y documentos de la junta) a la carpeta de copias. */
function espejarArchivos_(limite) {
  const props = PropertiesService.getScriptProperties(), raiz = subcarpeta_(carpetaCopias_(), 'Archivos');
  let pendiente = false, n = 0;
  [carpeta_(), carpetaJunta_()].some(function (orig) {
    const dest = subcarpeta_(raiz, orig.getName()), hechos = {};
    const ya = dest.getFiles();
    while (ya.hasNext()) { const d = ya.next().getDescription(); if (d) hechos[d] = 1; }
    const it = orig.getFiles();
    while (it.hasNext()) {
      if (Date.now() > limite) { pendiente = true; return true; }
      const f = it.next(), id = f.getId();
      if (hechos[id]) continue;
      f.makeCopy(f.getName(), dest).setDescription(id);   // la descripción guarda el archivo original
      n++;
    }
    return false;
  });
  props.setProperty('bk_pend', pendiente ? '1' : '');
  if (!pendiente) props.setProperty('bk_arch_ok', ahora_());
  return n;
}

function problema_(l, que, como) { l.push({ que: que, como: como }); }

function comprobacion_(manual) {
  const props = PropertiesService.getScriptProperties(), hoy = hoyMadrid_(), p = [], avisos = [];
  if (!manual) props.setProperty('chk_dia', hoy);
  const ss = SpreadsheetApp.getActive();
  try { asegurarNuevas_(); } catch (e) {}
  // 1. Copia de seguridad de hoy
  let bk = null; try { bk = JSON.parse(props.getProperty('bk_ultima') || 'null'); } catch (e) {}
  const bkErr = props.getProperty('bk_error');
  if (bkErr) problema_(p, 'La copia de seguridad de esta noche ha fallado (' + JSON.parse(bkErr).m + ').',
    'Abre la hoja «Gestión AM Cautivo» → Extensiones → Apps Script, elige la función «copiaSeguridadAhora» y pulsa Ejecutar. Si pide permisos, acéptalos y después publica una nueva versión (Implementar → Gestionar implementaciones → lápiz → Nueva versión).');
  else if (!bk && manual) avisos.push({ que: 'Todavía no se ha hecho ninguna copia de seguridad.', como: 'Pulsa «Hacer copia ahora» (o espera a esta noche a las 02:50).' });
  else if (bk && bk.f.slice(0, 10) !== hoy && manual && horaMadrid_() < HORA_COPIA) {
    const ayer = Utilities.formatDate(new Date(Date.now() - 864e5), 'Europe/Madrid', 'yyyy-MM-dd');
    if (bk.f.slice(0, 10) !== ayer) problema_(p, 'La última copia de seguridad es del ' + bk.f + ': anoche no se hizo.', 'Comprueba en Apps Script → Activadores que existe el activador «enviarListadosPendientes» cada 5 minutos. Si no está, ejecuta la función «configurar». Después pulsa «Hacer copia ahora» en la app.');
  }
  else if (!bk || bk.f.slice(0, 10) !== hoy) problema_(p, 'Hoy no se ha hecho la copia de seguridad.',
    'Comprueba en Apps Script → Activadores que existe el activador «enviarListadosPendientes» cada 5 minutos. Si no está, ejecuta la función «configurar». Después ejecuta «copiaSeguridadAhora».');
  else {
    try {
      const c = SpreadsheetApp.openById(bk.id), faltan = [];
      Object.keys(bk.filas || {}).forEach(function (n) { const s = c.getSheetByName(n); if (!s || s.getLastRow() < bk.filas[n]) faltan.push(n); });
      if (faltan.length) problema_(p, 'La copia de seguridad de hoy está incompleta (pestañas: ' + faltan.join(', ') + ').', 'Ejecuta «copiaSeguridadAhora» en Apps Script para hacer una copia nueva. Si se repite, revisa el espacio libre de Google Drive.');
    } catch (err) { problema_(p, 'No se puede abrir la copia de seguridad de hoy (' + err + ').', 'Comprueba que no se ha borrado la carpeta «' + CARPETA_COPIAS + '» de Google Drive y ejecuta «copiaSeguridadAhora».'); }
  }
  const mErr = (function () { try { return JSON.parse(props.getProperty('mes_ultima') || 'null'); } catch (e) { return null; } })();
  if (mErr && mErr.error && !props.getProperty('chk_vista_mes_' + mErr.f)) { problema_(p, 'No se pudo enviar la copia mensual a ' + COPIA_MENSUAL_A + ' (' + mErr.error + ').', 'En la app, Ajustes → Copias de seguridad → «Enviar copia mensual ahora». Si vuelve a fallar, en Apps Script ejecuta «copiaMensualAhora» y acepta los permisos que pida.'); props.setProperty('chk_vista_mes_' + mErr.f, '1'); }
  if (props.getProperty('bk_pend') === '1') avisos.push({ que: 'Todavía se están copiando partituras y documentos a la carpeta de copias.', como: 'No hace falta hacer nada: se termina solo durante la noche. Si sigue así varios días, avisa.' });
  // 2. Pestañas y columnas
  Object.keys(HOJAS).forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (!s) { if (n !== 'Marchas' && n !== 'Registros') problema_(p, 'Falta la pestaña «' + n + '» en la hoja de cálculo.', 'Si se ha borrado por error, recupérala desde la última copia de seguridad (carpeta «' + CARPETA_COPIAS + '»). Si no, ejecuta «configurar» en Apps Script para crearla vacía.'); return; }
    const cab = cabecera_(s), faltan = HOJAS[n].filter(function (k) { return cab.indexOf(k) < 0; });
    if (faltan.length) problema_(p, 'En la pestaña «' + n + '» faltan columnas: ' + faltan.join(', ') + '.', 'No cambies los títulos de la fila 1. Ejecuta «configurar» en Apps Script para volver a crearlas (los datos borrados se pueden recuperar de la última copia de seguridad).');
  });
  // 3. Carpetas de Drive
  const usadas = {};
  try { usadas[CARPETA_PARTITURAS] = filas_('Partituras').length > 0 || filas_('Marchas').some(function (m) { return m.guionId; }); } catch (e) {}
  try { usadas[CARPETA_JUNTA] = filas_('Registros').some(function (r) { return r.fileId; }); } catch (e) {}
  [CARPETA_PARTITURAS, CARPETA_JUNTA].forEach(function (n) { if (usadas[n] && !DriveApp.getFoldersByName(n).hasNext()) problema_(p, 'No se encuentra la carpeta «' + n + '» en Google Drive, pero la app tiene archivos guardados en ella.', 'Búscala en la papelera de Google Drive y restáurala. Si no está, recupera los archivos desde «' + CARPETA_COPIAS + '» → «Archivos».'); });
  // 4. Activador
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'enviarListadosPendientes'; }))
    problema_(p, 'No está activo el activador automático (listados de ensayo, copias y comprobaciones).', 'En Apps Script ejecuta la función «configurar»: vuelve a crear el activador.');
  // 5. Correo
  const cuota = MailApp.getRemainingDailyQuota();
  if (cuota < 20) avisos.push({ que: 'Quedan solo ' + cuota + ' correos para hoy.', como: 'Evita mandar invitaciones hoy; el cupo se renueva cada 24 horas.' });
  // 6. Errores de la app desde la última comprobación
  let errs = []; try { errs = JSON.parse(props.getProperty('err_log') || '[]'); } catch (e) {}
  const graves = errs.filter(function (x) { return !/Escribe|Elige|ya está|Solo |no está dado de alta|demasiados códigos|caducado|no es válido|Ya hay una|ya no existe|Falta la obra|Falta el|más de 20 MB/i.test(x.m); });
  if (graves.length) {
    const permisos = graves.some(function (x) { return /permis|autoriz|authoriz/i.test(x.m); }), pest = graves.some(function (x) { return /Falta la pestaña|Faltan columnas/.test(x.m); });
    problema_(p, 'La app ha dado ' + graves.length + ' error' + (graves.length === 1 ? '' : 'es') + ' a los usuarios: ' + graves.slice(-5).map(function (x) { return '«' + x.m + '» (' + x.f + (x.a ? ', ' + x.a : '') + ')'; }).join('; ') + '.',
      permisos ? 'Faltan permisos de Google: en Apps Script ejecuta «probarCorreo» y «autorizarInvitaciones», acepta los permisos y publica una nueva versión.' :
      pest ? 'Ejecuta «configurar» en Apps Script.' : 'Abre Apps Script → Ejecuciones para ver el detalle. Si no sabes qué hacer, copia el error y pásaselo a quien mantiene la app.');
  }
  props.setProperty('err_log', '[]');
  // 7. Listados de ensayo que no se pudieron enviar
  const todas = props.getProperties(), fallos = Object.keys(todas).filter(function (k) { return k.indexOf('listado_') === 0 && todas[k] === 'error' && !props.getProperty('chk_vista_' + k); });
  if (fallos.length) { problema_(p, 'No se pudo enviar el listado de ' + fallos.length + ' ensayo' + (fallos.length === 1 ? '' : 's') + ' a Dirección musical.', 'En Apps Script ejecuta «probarCorreo» y acepta los permisos. Puedes reenviarlo desde la app: Asistencia → el ensayo → «Enviar listado».'); fallos.forEach(function (k) { props.setProperty('chk_vista_' + k, '1'); }); }
  // 8. Datos de componentes
  const vistos = {}, dup = [], mal = [];
  filas_('Componentes').forEach(function (r) { const m = r.email; if (!m) return; if (vistos[m]) dup.push(m); vistos[m] = 1; if (m.indexOf('sin-correo') !== 0 && !correoValido_(m)) mal.push(m); });
  if (dup.length) avisos.push({ que: 'Hay correos repetidos en Componentes: ' + dup.join(', ') + '.', como: 'Deja una sola fila por persona en la pestaña Componentes de la hoja.' });
  if (mal.length) avisos.push({ que: 'Hay correos mal escritos en Componentes: ' + mal.join(', ') + '.', como: 'Corrígelos en la pestaña Componentes: esas personas no pueden entrar.' });
  const res = { f: ahora_(), ok: !p.length, problemas: p, avisos: avisos };
  props.setProperty('chk_ultima', JSON.stringify(res));
  if (p.length) {
    const html = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;max-width:600px"><p>La comprobación automática de esta noche ha encontrado <b>' + p.length + ' problema' + (p.length === 1 ? '' : 's') + '</b> en la app de la agrupación:</p>' +
      p.map(function (x, i) { return '<div style="border-left:4px solid #ef4444;padding:8px 14px;margin:14px 0;background:#fafafa"><p style="margin:0 0 6px"><b>' + (i + 1) + '. El programa ha sufrido un error de este tipo:</b> ' + esc_(x.que) + '</p><p style="margin:0"><b>Tienes que solucionarlo así:</b> ' + esc_(x.como) + '</p></div>'; }).join('') +
      (avisos.length ? '<p style="margin-top:20px"><b>Avisos (no urgentes):</b></p><ul>' + avisos.map(function (x) { return '<li>' + esc_(x.que) + ' ' + esc_(x.como) + '</li>'; }).join('') + '</ul>' : '') +
      '<p style="color:#888">Comprobación del ' + res.f + '. También puedes verla en la app: Ajustes → Copias de seguridad.</p></div>';
    try { MailApp.sendEmail({ to: propietario_(), subject: '⚠ App AM Cautivo: ' + p.length + ' problema' + (p.length === 1 ? '' : 's') + ' en la comprobación nocturna', htmlBody: html, name: 'AM Cautivo' }); } catch (e) { Logger.log('No se pudo avisar: ' + e); }
  }
  return res;
}

function estadoCopias_() {
  const props = PropertiesService.getScriptProperties(), j = function (k) { try { return JSON.parse(props.getProperty(k) || 'null'); } catch (e) { return null; } };
  let url = props.getProperty('bk_url') || '';
  if (!url) { try { const it = DriveApp.getFoldersByName(CARPETA_COPIAS); if (it.hasNext()) { url = it.next().getUrl(); props.setProperty('bk_url', url); } } catch (e) {} }
  return { mensual: j('mes_ultima'), mensualA: COPIA_MENSUAL_A, ultima: j('bk_ultima'), error: j('bk_error'), comprobacion: j('chk_ultima'), archivosPendientes: props.getProperty('bk_pend') === '1', archivosOk: props.getProperty('bk_arch_ok') || '', carpeta: url };
}

/* Para ejecutar a mano desde el editor. */
function copiaSeguridadAhora() { copiaSeguridad_(); Logger.log(JSON.stringify(estadoCopias_())); }
function comprobarAhora() { Logger.log(JSON.stringify(comprobacion_(true))); }

/* El día 1 de cada mes (03:10) se envía la copia completa en Excel a COPIA_MENSUAL_A,
   para tener una copia fuera de la cuenta de la agrupación. */
function copiaMensual_() {
  const props = PropertiesService.getScriptProperties(), hoy = hoyMadrid_();
  props.setProperty('mes_env', hoy.slice(0, 7));
  const reg = { f: ahora_(), a: COPIA_MENSUAL_A };
  try {
    const ss = SpreadsheetApp.getActive();
    const r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Google no dejó exportar la hoja (código ' + r.getResponseCode() + ')');
    const mes = Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM');
    const xlsx = r.getBlob().setName('Copia AM Cautivo ' + mes + '.xlsx');
    const adjuntos = [xlsx, guiaPdf_()];
    try {   // código completo de la app (web + servidor) desde GitHub
      const z = UrlFetchApp.fetch('https://github.com/amcautivotoledo/gestion-am-cautivo/archive/refs/heads/main.zip', { muteHttpExceptions: true, followRedirects: true });
      if (z.getResponseCode() === 200) adjuntos.push(z.getBlob().setName('Codigo app AM Cautivo ' + mes + '.zip'));
    } catch (e) {}
    let nArch = 0;
    [carpeta_(), carpetaJunta_()].forEach(function (f) { const it = f.getFiles(); while (it.hasNext()) { it.next(); nArch++; } });
    MailApp.sendEmail({
      to: COPIA_MENSUAL_A,
      subject: 'Copia de seguridad mensual · AM Cautivo · ' + mes,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5"><p>Se adjunta la copia de seguridad mensual de la app de la <b>Agrupación Musical Cautivo</b> (' + esc_(fechaHoy_()) + '): todas las pestañas de la hoja de cálculo en Excel (componentes, calendario, respuestas, asistencia, formaciones, marchas y registros de la junta), la <b>guía de recuperación</b> en PDF, con los pasos para recuperarlo todo desde el principio, y el <b>código completo de la app</b> (archivo .zip).</p>' +
        '<p>Las partituras, guiones y documentos (' + nArch + ' archivos) no caben en un correo: están en Google Drive de la cuenta de la agrupación, en «' + CARPETA_PARTITURAS + '», «' + CARPETA_JUNTA + '» y en la carpeta de copias «' + CARPETA_COPIAS + '».</p>' +
        '<p><b>Guarda este archivo en un sitio seguro:</b> contiene datos personales de los componentes.</p><p style="color:#888">Agrupación Musical Cautivo - Toledo<br>#SuenaLaImperial</p></div>',
      attachments: adjuntos, name: 'AM Cautivo'
    });
    reg.ok = true; reg.bytes = xlsx.getBytes().length;
  } catch (err) {
    reg.error = String(err && err.message || err);
  }
  props.setProperty('mes_ultima', JSON.stringify(reg));
  if (reg.error) throw new Error(reg.error);
  return reg;
}
function fechaHoy_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'dd/MM/yyyy'); }
function copiaMensualAhora() { Logger.log(JSON.stringify(copiaMensual_())); }

/* Guía de recuperación (PDF) que acompaña a la copia mensual. */
function guiaPdf_() {
  return Utilities.newBlob(guiaHtml_(), 'text/html', 'guia.html').getAs('application/pdf').setName('Guia de recuperacion AM Cautivo.pdf');
}

function guiaHtml_() {
  let urlServ = '', urlHoja = '';
  try { urlServ = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  try { urlHoja = SpreadsheetApp.getActive().getUrl(); } catch (e) {}
  const H = function (t) { return '<h2>' + t + '</h2>'; }, h = function (t) { return '<h3>' + t + '</h3>'; };
  const ol = function (a) { return '<ol>' + a.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</ol>'; };
  const ul = function (a) { return '<ul>' + a.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</ul>'; };
  const ok = function (t) { return '<p class="nota">' + t + '</p>'; };
  return '<html><head><meta charset="utf-8"><style>body{font-family:Arial,Helvetica,sans-serif;font-size:11pt;line-height:1.45;color:#1f2329}h1{font-size:20pt;margin:0}h2{font-size:15pt;margin:26px 0 8px;border-bottom:2px solid #0D0E10;padding-bottom:4px}h3{font-size:12pt;margin:16px 0 6px}li{margin:0 0 5px}.nota{background:#f1f2f4;border-left:4px solid #272A30;padding:8px 12px}.datos{table-layout:fixed;width:100%}.datos td{padding:3px 10px 3px 0;vertical-align:top;overflow-wrap:anywhere}.datos td:first-child{width:22%;word-break:normal}code{font-family:Courier New,monospace;font-size:10pt;background:#f1f2f4;padding:0 3px}</style></head><body>' +
  '<h1>Guía de recuperación</h1><p><b>App de gestión de la Agrupación Musical Cautivo - Toledo</b><br>Generada el ' + fechaHoy_() + '</p>' +
  ok('Esta guía explica cómo recuperar la app y sus datos si algo se borra o se estropea, desde el caso más sencillo (una pestaña borrada) hasta empezar de cero con otra cuenta de Google. Léela entera antes de tocar nada y sigue los pasos en orden.') +
  H('1. Qué es cada pieza') +
  '<table class="datos">' +
  '<tr><td><b>Web de la app</b></td><td>https://amcautivotoledo.github.io/gestion-am-cautivo/ (GitHub Pages)</td></tr>' +
  '<tr><td><b>Código</b></td><td>GitHub, cuenta <b>amcautivotoledo</b>, repositorio <b>gestion-am-cautivo</b>. También va adjunto en el .zip de este correo.</td></tr>' +
  '<tr><td><b>Datos</b></td><td>Hoja de cálculo «Gestión AM Cautivo» de la cuenta ' + esc_(propietario_()) + (urlHoja ? '<br>' + esc_(urlHoja) : '') + '</td></tr>' +
  '<tr><td><b>Servidor</b></td><td>Apps Script de esa hoja (Extensiones → Apps Script). Dirección actual:<br>' + esc_(urlServ || '(ver config.js en GitHub)') + '</td></tr>' +
  '<tr><td><b>Archivos</b></td><td>Google Drive: «' + CARPETA_PARTITURAS + '» (partituras y guiones) y «' + CARPETA_JUNTA + '» (documentos de la junta)</td></tr>' +
  '<tr><td><b>Copias</b></td><td>Drive: «' + CARPETA_COPIAS + '» (diaria a las 02:50) y este correo mensual (Excel + guía + código)</td></tr>' +
  '<tr><td><b>Inicio de sesión</b></td><td>Proyecto de Google Cloud «AM Cautivo», ID de cliente: ' + esc_(CLIENT_ID) + '</td></tr></table>' +
  H('2. Antes de empezar: ¿qué ha pasado?') +
  ul(['<b>Se ha borrado o estropeado una pestaña o unos datos</b> → apartado 3.', '<b>Se ha borrado una partitura o un documento</b> → apartado 4.', '<b>Se ha borrado la hoja de cálculo entera</b>, pero la cuenta de la agrupación sigue funcionando → apartado 5.', '<b>Se ha perdido la cuenta de Google de la agrupación</b> (no se puede entrar) → apartado 6.', '<b>La web no carga</b> (GitHub) → apartado 7.']) +
  ok('Al terminar cualquier recuperación, haz siempre la comprobación del apartado 8.') +
  H('3. Recuperar una pestaña o datos borrados') +
  ol(['Entra en Google Drive con la cuenta de la agrupación y abre la carpeta «' + CARPETA_COPIAS + '» → «Hoja de cálculo».', 'Abre la copia del día anterior al problema (se guardan los últimos 30 días y la del día 1 de cada mes durante un año). Si es más antigua, usa el Excel de un correo mensual.', 'En la copia, haz clic derecho en la pestaña que quieres recuperar → <b>Copiar en → Hoja de cálculo existente</b> → elige «Gestión AM Cautivo».', 'En la hoja original, borra la pestaña estropeada (clic derecho → Eliminar) y cambia el nombre de la copia nueva quitándole «Copia de». <b>El nombre tiene que quedar exactamente igual</b> (por ejemplo «Componentes»).', 'Si solo faltan unas filas, es más fácil copiar esas filas de la copia y pegarlas al final de la pestaña original.', 'No cambies nunca los títulos de la fila 1 de ninguna pestaña: la app busca las columnas por ese nombre.']) +
  H('4. Recuperar una partitura o un documento') +
  ol(['Mira primero la <b>papelera de Google Drive</b>: lo borrado se puede restaurar durante 30 días (clic derecho → Restaurar). Si se restaura, vuelve a funcionar en la app sin hacer nada más.', 'Si no está, abre «' + CARPETA_COPIAS + '» → «Archivos». Ahí hay una copia de cada archivo con su nombre original.', 'Súbelo de nuevo desde la app (Partituras, o el apartado de la Junta correspondiente).']) +
  H('5. Se ha borrado la hoja de cálculo entera (la cuenta sigue bien)') +
  ol(['Busca la hoja en la <b>papelera de Drive</b>. Si está, restáurala y ya está: todo vuelve a funcionar igual.', 'Si no está: abre la copia de seguridad más reciente («' + CARPETA_COPIAS + '» → «Hoja de cálculo»), ve a <b>Archivo → Hacer una copia</b>, ponle el nombre «Gestión AM Cautivo» y guárdala en Mi unidad.', 'Esa copia ya trae el servidor (Apps Script) dentro. Ábrela y ve a <b>Extensiones → Apps Script</b>. Comprueba que está el código (archivo Code.gs). Si estuviera vacío, pega el código del apartado 6, paso 3.', 'Sigue el apartado 6 desde el <b>paso 4</b> (permisos, implementar y poner la nueva dirección en config.js).']) +
  H('6. Empezar de cero (cuenta perdida o todo borrado)') +
  h('6.1 Cuenta de Google') +
  ol(['Si se puede recuperar la cuenta de la agrupación, recupérala primero en https://accounts.google.com/signin/recovery: es mucho más fácil (todo sigue igual).', 'Si no, crea una cuenta de Gmail nueva para la agrupación. En los pasos siguientes, «la cuenta» es esa cuenta nueva.']) +
  h('6.2 Datos y servidor') +
  ol(['En Google Drive de la cuenta, sube el Excel del último correo mensual («Copia AM Cautivo AAAA-MM.xlsx»). Ábrelo y ve a <b>Archivo → Guardar como Hojas de cálculo de Google</b>. Llama al resultado «Gestión AM Cautivo».',
      'Comprueba que están las pestañas Componentes, Gestores, Eventos, Respuestas, Asistencia, Partituras, Config, Formaciones, Marchas y Registros, con los mismos nombres.',
      'Ve a <b>Extensiones → Apps Script</b>. Borra lo que haya, copia el contenido del archivo <code>apps-script/Code.gs</code> (está en GitHub y en el .zip adjunto) y pégalo. Pulsa Guardar y llama al proyecto «Servidor AM Cautivo».',
      'En el desplegable de funciones elige <b>configurar</b> y pulsa Ejecutar. Acepta todos los permisos (si sale «Google no ha verificado esta aplicación»: Configuración avanzada → Ir a Servidor AM Cautivo). Esto prepara las pestañas, crea las carpetas y el activador automático.',
      'Ejecuta también, una a una, <b>probarCorreo</b>, <b>autorizarInvitaciones</b> y <b>copiaSeguridadAhora</b>, aceptando los permisos que pidan.',
      'Ve a <b>Implementar → Nueva implementación</b> → tipo «Aplicación web». Ejecutar como: <b>Yo</b>. Quién tiene acceso: <b>Cualquier usuario</b>. Pulsa Implementar y copia la dirección que termina en <code>/exec</code>.',
      '<b>Importante:</b> a partir de aquí, para futuras actualizaciones usa siempre Implementar → Gestionar implementaciones → lápiz → Nueva versión. Una «Nueva implementación» cambia la dirección.']) +
  h('6.3 Inicio de sesión con Google (solo si la cuenta es nueva)') +
  ol(['Entra en https://console.cloud.google.com con la cuenta y crea un proyecto llamado «AM Cautivo».', 'APIs y servicios → Pantalla de consentimiento de OAuth: tipo Externo, nombre «AM Cautivo», correo de la cuenta, y en enlaces pon https://amcautivotoledo.github.io/gestion-am-cautivo/privacidad.html y …/terminos.html. Publica la aplicación (En producción).', 'APIs y servicios → Credenciales → Crear credenciales → ID de cliente de OAuth → Aplicación web. En «Orígenes de JavaScript autorizados» añade <code>https://amcautivotoledo.github.io</code>. Copia el ID de cliente (termina en .apps.googleusercontent.com).', 'En Apps Script, en la línea <code>const CLIENT_ID = …</code> del principio de Code.gs, pon el ID nuevo. Guarda y publica una nueva versión (Gestionar implementaciones → lápiz → Nueva versión).']) +
  h('6.4 Conectar la web') +
  ol(['Entra en https://github.com con la cuenta amcautivotoledo y abre el repositorio gestion-am-cautivo.', 'Abre el archivo <code>config.js</code> y pulsa el lápiz (editar). Cambia <code>API_URL</code> por la dirección /exec del paso 6.2. Si la cuenta es nueva, cambia también <code>CLIENT_ID</code> por el del paso 6.3.', 'Pulsa «Commit changes». En 1–2 minutos la web usa el servidor nuevo.']) +
  h('6.5 Archivos y últimos detalles') +
  ul(['<b>Partituras y documentos:</b> si se perdió la cuenta, solo se pueden recuperar si alguien había descargado la carpeta «' + CARPETA_COPIAS + '». En ese caso súbelos de nuevo desde la app. En la pestaña Partituras de la hoja hay que borrar las filas de los archivos que ya no existen.', '<b>Formulario de solicitudes:</b> vuelve a vincularlo (en el formulario, Respuestas → Vincular con Hojas de cálculo → hoja existente «Gestión AM Cautivo»).', '<b>Gestores:</b> en la pestaña Gestores de la hoja están los gestores. La cuenta nueva es automáticamente gestora.', '<b>Usuarios:</b> todos tendrán que volver a entrar (con Google o con el código). No pierden nada: sus fichas y respuestas están en la hoja.', '<b>Copia mensual:</b> el correo de destino está en Code.gs, en <code>COPIA_MENSUAL_A</code>.']) +
  H('7. La web no carga (problema con GitHub)') +
  ol(['Comprueba en https://www.githubstatus.com si GitHub tiene problemas; si es así, espera.', 'Si se ha borrado el repositorio: crea en la cuenta amcautivotoledo un repositorio público llamado gestion-am-cautivo y sube todos los archivos del .zip adjunto (descomprimido), manteniendo las carpetas.', 'En el repositorio: Settings → Pages → Source: «Deploy from a branch», rama <b>main</b>, carpeta <b>/ (root)</b> → Save. En unos minutos vuelve a estar en la misma dirección.', 'Si cambiara la dirección de la web, hay que añadirla también en Google Cloud (Orígenes de JavaScript autorizados, apartado 6.3) y en <code>URL_APP</code> de Code.gs.']) +
  H('8. Comprobación final') +
  ol(['Abre la web y entra con la cuenta de la agrupación.', 'Ve a <b>Ajustes → Copias de seguridad</b> y pulsa <b>Comprobar ahora</b>. Debe decir «Todo correcto». Si sale algún error, la propia app explica cómo solucionarlo.', 'Pide a un componente que entre con su correo y compruebe que ve su ficha, el calendario y sus partituras.', 'Pulsa <b>Hacer copia ahora</b> para que haya una copia del estado recuperado.']) +
  ok('Si algo no sale como dice esta guía, no borres nada: guarda lo que tengas y pide ayuda. Con la hoja de cálculo (o su Excel) y el código no se pierde nada importante.') +
  '<p style="color:#888;margin-top:30px">Agrupación Musical Cautivo - Toledo · #SuenaLaImperial</p></body></html>';
}
function guiaRecuperacion() { DriveApp.createFile(guiaPdf_()); Logger.log('Guía creada en Mi unidad'); }

/* ------------------------------------------------------------------ */
/* Protección de datos (RGPD y LOPDGDD)                                 */
/* ------------------------------------------------------------------ */
/* Versión del aviso de privacidad. Si se cambia privacidad.html de forma importante,
   sube esta versión: la app volverá a pedir a cada componente que lo lea y acepte. */
const PRIV_VER = '2026-12';
const AUDITORIA_DIAS = 365;        // el registro de actividad se guarda un año
const MOTIVO_DIAS = 365;           // el detalle escrito de las ausencias se borra al año del evento

/* Cargos que ven la ficha completa de todo el personal (además de los gestores). */
const CARGOS_COMPLETO = ['Presidente', 'Vicepresidente', 'Secretario/RRSS'];
/* Datos de la ficha que ve el resto de la junta: lo básico y lo que necesita su cargo. */
const FICHA_BASICA = ['email', 'nombre', 'apellidos', 'voz', 'cargo', 'ingreso', 'alta', 'actualizado', 'fichaCompleta', 'tutor', 'tutorNombre', 'tutor2', 'tutor2Nombre', 'imagen'];
const FICHA_CARGO = {
  'Uniformidad': ['chaqueta', 'talla', 'mantolin'],
  'Instrumentos': ['instrumento', 'nserie', 'cornetaPistones', 'seriePistones'],
  'Protocolo': ['nacimiento', 'telefono', 'tutorTelefono', 'tutor2Telefono'] // viajes y alojamiento: edad y contacto
};
function accesoCompleto_(yo) { return !!yo.gestor || CARGOS_COMPLETO.indexOf(yo.cargo) >= 0; }

function recortarFicha_(c, yo) {
  const ver = FICHA_BASICA.concat(FICHA_CARGO[yo.cargo] || []);
  const o = {};
  Object.keys(c).forEach(function (k) { o[k] = ver.indexOf(k) >= 0 ? c[k] : ''; });
  o._faltan = faltanEnFicha_(c); // para que la junta sepa si la ficha está completa sin ver los datos
  o._recortada = '1';
  return o;
}

/* Aviso de privacidad leído y consentimiento para el uso de la imagen (revocable). */
function privacidad_(req, yo) {
  const email = String(req.email || yo.email).trim().toLowerCase();
  if (email !== yo.email && (yo.tutelados || []).indexOf(email) < 0) throw new Error('Solo puedes hacerlo por ti o por las personas a tu cargo');
  if (!filas_('Componentes').some(function (c) { return c.email === email; })) throw new Error('No estás dado de alta');
  asegurarNuevas_();
  const fila = { email: email };
  if (req.aceptar) fila.privacidad = PRIV_VER + ' · ' + ahora_() + ' · ' + yo.email;
  if (req.imagen === 'si' || req.imagen === 'no') { fila.imagen = req.imagen; fila.imagenFecha = ahora_() + ' · ' + yo.email; }
  if (!fila.privacidad && !fila.imagen) throw new Error('No hay nada que guardar');
  upsert_('Componentes', ['email'], fila);
  return true;
}

/* Derecho de acceso y portabilidad: todos los datos de la persona (y de sus menores) en JSON. */
function misDatos_(req, yo) {
  const personas = [yo.email].concat(yo.tutelados || []);
  const fichas = filas_('Componentes').filter(function (c) { return personas.indexOf(c.email) >= 0; });
  return {
    generado: ahora_(),
    responsable: 'Agrupación Musical Cautivo (Toledo) · ' + propietario_(),
    fichas: fichas,
    respuestas: filas_('Respuestas').filter(function (r) { return personas.indexOf(r.email) >= 0; }),
    asistencia: filas_('Asistencia').filter(function (a) { return personas.indexOf(a.email) >= 0; }),
    gestor: yo.gestor,
    aviso: 'Si algún dato no es correcto o quieres ejercer otro derecho (supresión, oposición, limitación), escribe a ' + propietario_() + '.'
  };
}

/* Cierra todas las sesiones con código de una persona (por ejemplo, si pierde el móvil). */
function cerrarSesionesDe_(email) {
  const props = PropertiesService.getScriptProperties(), todas = props.getProperties();
  let n = 0;
  Object.keys(todas).forEach(function (k) {
    if (k.indexOf('ses_') !== 0) return;
    try { if (JSON.parse(todas[k]).e === email) { props.deleteProperty(k); n++; } } catch (e) {}
  });
  return n;
}
function cerrarSesiones_(req, yo) { return { cerradas: cerrarSesionesDe_(yo.email) }; }

/* Al dar de baja: el historial de respuestas y asistencia se queda sin nombre ni correo
   (cuenta para las estadísticas, pero ya no identifica a la persona) y sin motivos escritos. */
function seudonimizar_(email) {
  const alias = 'baja-' + hash_(email + '|' + Date.now()).slice(0, 8);
  ['Respuestas', 'Asistencia'].forEach(function (n) {
    const sh = hoja_(n), cab = cabecera_(sh), last = sh.getLastRow();
    if (last < 2) return;
    const ie = cab.indexOf('email');
    if (ie < 0) return;
    const rango = sh.getRange(2, 1, last - 1, cab.length), datos = rango.getDisplayValues();
    let cambia = false;
    datos.forEach(function (r) {
      if (String(r[ie]).trim().toLowerCase() !== email) return;
      cambia = true;
      r[ie] = alias;
      cab.forEach(function (k, j) {
        if (k === 'componente') r[j] = 'Antiguo componente';
        if (k === 'motivo' || k === 'acompanante' || k === 'marcadoPor') r[j] = '';
      });
    });
    if (cambia) rango.setNumberFormat('@').setValues(datos);
  });
}

/* Conservación (una vez al día): borra el detalle escrito de las ausencias de hace más de un año
   y el registro de actividad de más de un año. */
function conservacion_() {
  const limite = Utilities.formatDate(new Date(Date.now() - MOTIVO_DIAS * 864e5), 'Europe/Madrid', 'yyyy-MM-dd');
  const fechaEv = {};
  filas_('Eventos').forEach(function (e) { fechaEv[e.id] = e.fecha; });
  const sh = hoja_('Respuestas'), cab = cabecera_(sh), last = sh.getLastRow();
  const im = cab.indexOf('motivo'), iev = cab.indexOf('eventoId'), itx = cab.indexOf('evento');
  if (last > 1 && im >= 0) {
    const rango = sh.getRange(2, im + 1, last - 1, 1), mot = rango.getDisplayValues();
    const ids = iev >= 0 ? sh.getRange(2, iev + 1, last - 1, 1).getDisplayValues() : [];
    const txs = itx >= 0 ? sh.getRange(2, itx + 1, last - 1, 1).getDisplayValues() : [];
    let cambia = false;
    mot.forEach(function (r, i) {
      if (!r[0]) return;
      const f = fechaEv[(ids[i] || [])[0]] || String((txs[i] || [''])[0]).slice(0, 10);
      if (/^\d{4}-\d{2}-\d{2}$/.test(f) && f < limite) { r[0] = ''; cambia = true; }
    });
    if (cambia) rango.setNumberFormat('@').setValues(mot);
  }
  const sa = SpreadsheetApp.getActive().getSheetByName('Auditoria');
  if (sa && sa.getLastRow() > 1) {
    const lim = Utilities.formatDate(new Date(Date.now() - AUDITORIA_DIAS * 864e5), 'Europe/Madrid', 'yyyy-MM-dd');
    const f = sa.getRange(2, 1, sa.getLastRow() - 1, 1).getDisplayValues();
    let n = 0; while (n < f.length && f[n][0] && f[n][0].slice(0, 10) < lim) n++;
    if (n) sa.deleteRows(2, n);
  }
}

/* Registro de actividad: quién ha consultado o cambiado datos personales de otras personas. */
function auditar_(usuario, accion, detalle) {
  asegurarHoja_('Auditoria');
  const sh = SpreadsheetApp.getActive().getSheetByName('Auditoria');
  sh.appendRow([ahora_(), usuario, accion, String(detalle || '').slice(0, 300)]);
}
function detalleAuditoria_(req, yo) {
  const a = req.action;
  if (a === 'guardarFicha') { const e = String(req.email || yo.email).toLowerCase(); return e === yo.email ? '' : 'ficha de ' + e; }
  if (a === 'altas') return 'altas: ' + (req.emails || []).concat(req.nombres || []).join(', ');
  if (a === 'gestores') return (req.quitar ? 'quita gestor ' : 'añade gestor ') + req.email;
  if (a === 'privacidad') return (String(req.email || yo.email).toLowerCase() !== yo.email ? 'por ' + req.email + ' · ' : '') + (req.aceptar ? 'acepta aviso ' + PRIV_VER : '') + (req.imagen ? ' · imagen: ' + req.imagen : '');
  if (a === 'archivo' || a === 'borrarEvento') return 'id ' + (req.id || '');
  if (a === 'anularEvento') return (req.anular ? 'anular' : 'quitar anulación') + ' · id ' + (req.id || '');
  if (a === 'responderPor') return 'respuesta de ' + req.email + ' a ' + req.eventoId;
  if (a === 'cambiarCorreo') return 'cambia el correo ' + req.antes + ' por ' + req.nuevo + (req.invitar ? ' y le invita' : '');
  if (a === 'invitar') return req.email ? 'a ' + req.email : 'invitaciones pendientes';
  if (a === 'aceptarSolicitud') return 'solicitud ' + (req.ref || '');
  if (a === 'confidencialidad') return 'acepta el compromiso de confidencialidad ' + CONF_VER + ' (' + rolConf_(yo) + ')';
  return req.email ? String(req.email) : '';
}
function verAuditoria_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Auditoria');
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(300, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 4).getDisplayValues().reverse();
}

/* Compromiso de confidencialidad (art. 5 LOPDGDD) para la junta y los gestores.
   Se acepta en la app; se vuelve a pedir si cambia el cargo o si se sube CONF_VER (texto en confidencialidad.html). */
const CONF_VER = '2026-12';
function rolConf_(yo) {
  if (yo.email === propietario_()) return '';
  if (yo.junta) return yo.cargo;
  if (yo.gestor) return 'Gestor';
  return '';
}
function confGuardada_(email) {
  const c = filas_('Componentes').filter(function (r) { return r.email === email; })[0];
  if (c && c.confidencialidad) return c.confidencialidad;
  const g = filas_('Gestores').filter(function (r) { return r.email === email; })[0];
  return g && g.confidencialidad || '';
}
function confOk_(email, rol) { return String(confGuardada_(email)).indexOf(CONF_VER + ' · ' + rol + ' ·') === 0; }
function confidencialidad_(req, yo) {
  const rol = rolConf_(yo);
  if (!rol) throw new Error('Solo la junta y los gestores aceptan este compromiso');
  asegurarNuevas_();
  const valor = CONF_VER + ' · ' + rol + ' · ' + ahora_();
  if (filas_('Componentes').some(function (c) { return c.email === yo.email; })) upsert_('Componentes', ['email'], { email: yo.email, confidencialidad: valor });
  else upsert_('Gestores', ['email'], { email: yo.email, confidencialidad: valor });
  return true;
}
