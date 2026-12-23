/** @OnlyCurrentDoc */
// Tablero de pendientes: servidor. La base de datos es esta misma hoja de cálculo.
const HOJAS = {
  Notas: ['ID', 'Numero', 'Nota', 'Autor', 'Fecha', 'Estado', 'Orden'],
  Pendientes: ['ID', 'Numero', 'Pendiente', 'Asignado a', 'Creado por', 'Fecha creado', 'Estado', 'Hecho por', 'Fecha hecho', 'Para cuando', 'Prioridad', 'Orden'],
  Eventos: ['ID', 'Fecha', 'Hora', 'Evento', 'Autor', 'Estado', 'Hasta', 'Color'],
  Ajustes: ['Clave', 'Valor'],
  Usuarios: ['Usuario', 'Nombre', 'Acceso', 'Sal', 'Contraseña cifrada'],
  Sesiones: ['Sesion', 'Usuario', 'Fecha']
};

// Ejecuta esta función una sola vez para crear las pestañas.
function configurar() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(function (nombre) {
    const hoja = libro.getSheetByName(nombre) || libro.insertSheet(nombre);
    // Se puede volver a ejecutar: solo repasa los títulos, no toca los datos.
    hoja.getRange(1, 1, 1, HOJAS[nombre].length).setValues([HOJAS[nombre]]);
    hoja.getRange(1, 1, 1, HOJAS[nombre].length).setFontWeight('bold');
    hoja.setFrozenRows(1);
  });
  hoja_('Usuarios').hideSheet();
  hoja_('Sesiones').hideSheet();
}

// Accesos: editor (ve y cambia todo), equipo (marca lo que ya hizo), ver (solo mira), tele (pantalla que copia lo que los demás muevan).
const ACCESOS = ['editor', 'equipo', 'ver', 'tele'];

function doGet() {
  return ContentService.createTextOutput('El tablero está funcionando.');
}

// La página manda aquí cada petición y recibe la respuesta en JSON.
function doPost(e) {
  let r;
  try { r = atender_(JSON.parse(e.postData.contents)); }
  catch (err) { r = { error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function atender_(p) {
  if (p.fn === 'estado') return { vacio: filas_('Usuarios').length === 0 };
  if (p.fn === 'entrar') return entrar_(p.d || {});
  if (p.fn === 'primero') return primero_(p.d || {});
  const yo = sesion_(p.sesion);
  if (p.fn === 'leer') return leer_(yo);
  if (p.fn === 'accion') return accion_(p.tipo, p.d || {}, yo);
  if (p.fn === 'archivados') return archivados_(yo);
  if (p.fn === 'usuarios') return usuarios_(yo);
  if (p.fn === 'salir') { cerrarSesiones_(function (f) { return f[0] === huella_(p.sesion); }); return {}; }
  throw new Error('Petición desconocida.');
}

function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function huella_(t) { return 'h' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)); }

// La contraseña nunca se guarda: solo su huella con sal, repetida para que sea lento adivinarla.
function cifrar_(clave, sal) {
  let h = sal + clave;
  for (let i = 0; i < 300; i++) h = huella_(sal + h);
  return h;
}

function buscar_(usuario) {
  const u = String(usuario || '').trim().toLowerCase();
  return filas_('Usuarios').find(function (f) { return String(f[0]) === u; });
}

function crearUsuario_(d) {
  const usuario = String(d.usuario || '').trim().toLowerCase(), nombre = texto_(d.nombre, 60), clave = String(d.clave || '');
  if (!/^[a-z][a-z0-9._-]{2,29}$/.test(usuario)) throw new Error('El usuario lleva de 3 a 30 letras o números, sin espacios ni acentos, y empieza con letra.');
  if (!nombre) throw new Error('Falta el nombre.');
  if (clave.length < 8) throw new Error('La contraseña necesita al menos 8 caracteres.');
  if (ACCESOS.indexOf(d.acceso) < 0) throw new Error('Elige el tipo de acceso.');
  if (buscar_(usuario)) throw new Error('Ese usuario ya existe.');
  if (filas_('Usuarios').some(function (f) { return String(f[1]).toLowerCase() === nombre.toLowerCase(); })) throw new Error('Ya hay alguien con ese nombre.');
  const sal = 's' + Utilities.getUuid();
  hoja_('Usuarios').appendRow([usuario, nombre, d.acceso, sal, cifrar_(clave, sal)]);
}

function abrirSesion_(usuario) {
  const t = Utilities.getUuid() + Utilities.getUuid();
  hoja_('Sesiones').appendRow([huella_(t), usuario, new Date()]);
  return { sesion: t };
}

// El primer usuario se crea desde la página, una sola vez, y es editor.
function primero_(d) {
  return conCandado_(function () {
    if (filas_('Usuarios').length) throw new Error('Ya hay usuarios. Entra con el tuyo.');
    crearUsuario_({ usuario: d.usuario, nombre: d.nombre, clave: d.clave, acceso: 'editor' });
    return abrirSesion_(String(d.usuario).trim().toLowerCase());
  });
}

function entrar_(d) {
  const u = String(d.usuario || '').trim().toLowerCase().slice(0, 30), cache = CacheService.getScriptCache(), k = 'fallas:' + u;
  const fallas = Number(cache.get(k)) || 0;
  if (fallas >= 5) throw new Error('Demasiados intentos. Espera 15 minutos.');
  const f = buscar_(u);
  if (!f || cifrar_(String(d.clave || ''), String(f[3])) !== String(f[4])) {
    cache.put(k, String(fallas + 1), 900);
    throw new Error('Usuario o contraseña incorrectos.');
  }
  cache.remove(k);
  return conCandado_(function () { return abrirSesion_(u); });
}

// La sesión no caduca: dura hasta cerrar sesión, cambiar la contraseña o quitar al usuario.
function sesion_(t) {
  const h = huella_(t || ''), cache = CacheService.getScriptCache(), guardada = cache.get(h);
  if (guardada) return JSON.parse(guardada);
  const s = filas_('Sesiones').find(function (f) { return f[0] === h; }), f = s && buscar_(s[1]);
  if (!f) throw new Error('SESION');
  const yo = { usuario: String(f[0]), nombre: String(f[1]), rol: String(f[2]) };
  cache.put(h, JSON.stringify(yo), 300);
  return yo;
}

function cerrarSesiones_(cual) {
  const h = hoja_('Sesiones'), v = h.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (cual(v[i])) { CacheService.getScriptCache().remove(v[i][0]); h.deleteRow(i + 1); }
}

// Lo archivado no se borra: sigue en su pestaña con otro estado y se puede regresar.
function archivados_(yo) {
  if (yo.rol !== 'editor') throw new Error('No tienes permiso.');
  const junta = function (nombre, col, estado, f) { return filas_(nombre).filter(function (x) { return x[col] === estado; }).reverse().slice(0, 300).map(f); };
  return {
    pendientes: junta('Pendientes', 6, 'Archivado', function (f) { return { id: String(f[0]), texto: String(f[2]), quien: String(f[3]), hechoPor: String(f[7]), fecha: fecha_(f[8] || f[5]) }; }),
    notas: junta('Notas', 5, 'Archivada', function (f) { return { id: String(f[0]), texto: String(f[2]), quien: String(f[3]), fecha: fecha_(f[4]) }; }),
    eventos: junta('Eventos', 5, 'Archivado', function (f) { return { id: String(f[0]), texto: String(f[3]), dia: dia_(f[1], 'yyyy-MM-dd'), hora: dia_(f[2], 'HH:mm') }; })
  };
}

function regresar_(d) {
  const r = { pendientes: ['Pendientes', 7], notas: ['Notas', 6], eventos: ['Eventos', 6] }[d.de];
  if (!r) throw new Error('No sé de dónde regresarlo.');
  const h = hoja_(r[0]), v = h.getDataRange().getValues(), i = v.findIndex(function (f, n) { return n > 0 && String(f[0]) === d.id; });
  if (i < 1) throw new Error('Ese registro ya no existe.');
  h.getRange(i + 1, r[1]).setValue(d.de === 'notas' ? 'Activa' : d.de === 'eventos' ? 'Activo' : v[i][7] ? 'Hecho' : 'Pendiente');
}

function usuarios_(yo) {
  if (yo.rol !== 'editor') throw new Error('No tienes permiso.');
  return filas_('Usuarios').map(function (f) { return { usuario: String(f[0]), nombre: String(f[1]), acceso: String(f[2]) }; });
}

function cambiarUsuario_(tipo, d, yo) {
  if (tipo === 'usuarioNuevo') return crearUsuario_(d);
  const h = hoja_('Usuarios'), i = h.getDataRange().getValues().findIndex(function (f, n) { return n > 0 && String(f[0]) === d.usuario; });
  if (i < 1) throw new Error('Ese usuario ya no existe.');
  if (tipo === 'usuarioQuitar') {
    if (d.usuario === yo.usuario) throw new Error('No puedes quitarte a ti mismo.');
    h.deleteRow(i + 1);
  } else {
    if (String(d.clave || '').length < 8) throw new Error('La contraseña necesita al menos 8 caracteres.');
    const sal = 's' + Utilities.getUuid();
    h.getRange(i + 1, 4, 1, 2).setValues([[sal, cifrar_(String(d.clave), sal)]]);
  }
  cerrarSesiones_(function (f) { return String(f[1]) === d.usuario; });
}

function conCandado_(f) {
  const candado = LockService.getScriptLock();
  candado.waitLock(15000);
  try { const r = f(); SpreadsheetApp.flush(); return r; } finally { candado.releaseLock(); }
}

function hoja_(nombre) {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!h) throw new Error('Falta la pestaña ' + nombre + '. Ejecuta la función configurar.');
  return h;
}

function filas_(nombre) {
  return hoja_(nombre).getDataRange().getValues().slice(1).filter(function (f) { return f[0] !== ''; });
}

function fecha_(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }

// Evita que un texto que empieza con =, + o - se guarde como fórmula.
function texto_(v, max) {
  const t = String(v || '').trim().slice(0, max || 500);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

// Fechas y horas se guardan como texto; si alguien las escribe a mano en la hoja, también se entienden.
function dia_(v, formato) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), formato);
  return String(v || '').replace(/^'/, '');
}
function soloFecha_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(v || '') ? "'" + v : ''; }
function soloHora_(v) { return /^\d{2}:\d{2}$/.test(v || '') ? "'" + v : ''; }

function color_(v) { return ['guinda', 'azul', 'morado', 'turquesa', 'naranja'].indexOf(v) < 0 ? 'guinda' : v; }
function prioridad_(v) { return ['Alta', 'Media', 'Baja'].indexOf(v) < 0 ? 'Media' : v; }

function ajustes_() {
  const a = {};
  filas_('Ajustes').forEach(function (f) { a[f[0]] = dia_(f[1], 'yyyy-MM-dd'); });
  return a;
}

// Cada parte del tablero se lee por separado, para releer solo lo que cambió.
const PARTES = {
  notas: function () { return filas_('Notas').filter(function (f) { return f[5] !== 'Archivada'; }).map(function (f) {
      return { id: String(f[0]), num: f[1], texto: String(f[2]), autor: String(f[3]), fecha: fecha_(f[4]), orden: Number(f[6]) || 0 };
    }); },
  pendientes: function () { return filas_('Pendientes').filter(function (f) { return f[6] !== 'Archivado'; }).map(function (f) {
      return {
        id: String(f[0]), num: f[1], texto: String(f[2]), asignado: String(f[3]), autor: String(f[4]),
        fecha: fecha_(f[5]), hecho: f[6] === 'Hecho', hechoPor: String(f[7]), hechoFecha: fecha_(f[8]), para: dia_(f[9], 'yyyy-MM-dd'), prioridad: prioridad_(f[10]), orden: Number(f[11]) || 0
      };
    }); },
  eventos: function () { return filas_('Eventos').filter(function (f) { return f[5] !== 'Archivado'; }).map(function (f) {
      return { id: String(f[0]), fecha: dia_(f[1], 'yyyy-MM-dd'), hora: dia_(f[2], 'HH:mm'), texto: String(f[3]), autor: String(f[4]), fin: dia_(f[6], 'HH:mm'), color: color_(f[7]) };
    }); },
  ajustes: ajustes_,
  equipo: function () { return filas_('Usuarios').filter(function (f) { return f[2] !== 'ver' && f[2] !== 'tele'; }).map(function (f) { return String(f[1]); }); }
};

// Copia en memoria para responder rápido. Dura 20 segundos por si alguien edita la hoja a mano.
function copia_() {
  try { return JSON.parse(CacheService.getScriptCache().get('copia') || '{}'); } catch (e) { return {}; }
}

function guardarCopia_(c) {
  try { CacheService.getScriptCache().put('copia', JSON.stringify(c), 20); }
  catch (e) { CacheService.getScriptCache().remove('copia'); }
}

function vista_(c, yo) {
  return { yo: { nombre: yo.nombre, rol: yo.rol }, notas: yo.rol === 'editor' || yo.rol === 'tele' ? c.notas : [], pendientes: c.pendientes, eventos: c.eventos, ajustes: c.ajustes, equipo: c.equipo };
}

function leer_(yo) {
  const cache = CacheService.getScriptCache(), turno = cache.get('turno'), c = copia_();
  const faltan = Object.keys(PARTES).filter(function (k) { return !c[k]; });
  if (faltan.length) {
    faltan.forEach(function (k) { c[k] = PARTES[k](); });
    // Si alguien guardó algo mientras se leía, esta copia ya no vale para los demás.
    if (cache.get('turno') === turno) guardarCopia_(c);
  }
  return vista_(c, yo);
}

function parteDe_(tipo, d) {
  if (tipo === 'regresar') return d.de;
  if (/^usuario/.test(tipo)) return 'equipo';
  if (tipo === 'nota' || tipo === 'archivarNota' || tipo === 'acomodarNotas') return 'notas';
  if (/evento/i.test(tipo)) return 'eventos';
  return tipo === 'ajustes' ? 'ajustes' : 'pendientes';
}

// Todos los cambios pasan por aquí, uno a la vez, para que nadie pise a nadie.
function accion_(tipo, d, yo) {
  const rol = yo.rol;
  d.quien = yo.nombre;
  // Mover la tele lo puede hacer cualquier usuario, pero solo eso: no toca los demás ajustes.
  const soloTele = tipo === 'ajustes' && Object.keys(d).every(function (k) { return k === 'vista' || k === 'quien'; }) && /^[0-3]-\d+-[a-z]*-\d{8}-\d+$/.test(d.vista || '');
  if (rol !== 'editor' && !soloTele && !(rol === 'equipo' && tipo === 'hecho')) throw new Error('Tu acceso no permite este cambio.');
  const candado = LockService.getScriptLock();
  candado.waitLock(15000);
  try {
    if (tipo === 'regresar') regresar_(d);
    else if (/^usuario/.test(tipo)) cambiarUsuario_(tipo, d, yo);
    else if (tipo === 'nota' || tipo === 'pendiente') {
      const nombre = tipo === 'nota' ? 'Notas' : 'Pendientes';
      const t = texto_(d.texto);
      if (!t) throw new Error('El texto está vacío.');
      const num = filas_(nombre).reduce(function (m, f) { return Math.max(m, Number(f[1]) || 0); }, 0) + 1;
      const id = Utilities.getUuid();
      const autor = texto_(d.quien, 60);
      hoja_(nombre).appendRow(tipo === 'nota'
        ? [id, num, t, autor, new Date(), 'Activa']
        : [id, num, t, texto_(d.asignado, 60), autor, new Date(), 'Pendiente', '', '', soloFecha_(d.para), prioridad_(d.prioridad)]);
    } else if (tipo === 'evento') {
      const t = texto_(d.texto), f = soloFecha_(d.para);
      if (!t || !f) throw new Error('El evento necesita texto y fecha.');
      hoja_('Eventos').appendRow([Utilities.getUuid(), f, soloHora_(d.hora), t, texto_(d.quien, 60), 'Activo', soloHora_(d.fin), color_(d.color)]);
    } else if (tipo === 'ajustes') {
      const h = hoja_('Ajustes');
      ['fondo', 'color', 'letra', 'tamano', 'cinta', 'velocidad', 'vista', 'logo'].forEach(function (k) {
        if (d[k] === undefined) return;
        const v = String(d[k]);
        if (v.length > 45000) throw new Error('El logo es muy pesado.');
        const i = h.getDataRange().getValues().findIndex(function (f) { return f[0] === k; });
        if (i < 1) h.appendRow([k, "'" + v]); else h.getRange(i + 1, 2).setValue("'" + v);
      });
    } else if (tipo === 'acomodar' || tipo === 'acomodarNotas') {
      const pend = tipo === 'acomodar', h = hoja_(pend ? 'Pendientes' : 'Notas'), v = h.getDataRange().getValues(), col = pend ? 12 : 7, pos = {};
      (d.ids || []).slice(0, 2000).forEach(function (id, i) { pos[String(id)] = i + 1; });
      if (v.length > 1) h.getRange(2, col, v.length - 1, 1).setValues(v.slice(1).map(function (f) { return [pos[String(f[0])] || f[col - 1] || '']; }));
      const i = pend ? v.findIndex(function (f) { return String(f[0]) === d.id; }) : 0;
      if (i > 0 && d.asignado !== undefined) h.getRange(i + 1, 4).setValue(texto_(d.asignado, 60));
      if (i > 0 && d.prioridad) h.getRange(i + 1, 11).setValue(prioridad_(d.prioridad));
    } else {
      const deNotas = tipo === 'archivarNota';
      const deEventos = tipo === 'archivarEvento' || tipo === 'eventoEditar';
      const h = hoja_(deNotas ? 'Notas' : deEventos ? 'Eventos' : 'Pendientes');
      const i = h.getDataRange().getValues().findIndex(function (f) { return String(f[0]) === d.id; });
      if (i < 1) throw new Error('Ese registro ya no existe.');
      const r = i + 1;
      if (deNotas) h.getRange(r, 6).setValue('Archivada');
      else if (tipo === 'eventoEditar') {
        const t = texto_(d.texto), f = soloFecha_(d.para);
        if (!t || !f) throw new Error('El evento necesita texto y fecha.');
        h.getRange(r, 2, 1, 3).setValues([[f, soloHora_(d.hora), t]]);
        h.getRange(r, 7, 1, 2).setValues([[soloHora_(d.fin), color_(d.color)]]);
      } else if (deEventos) h.getRange(r, 6).setValue('Archivado');
      else if (tipo === 'archivarPendiente') h.getRange(r, 7).setValue('Archivado');
      else if (tipo === 'fecha') h.getRange(r, 10).setValue(soloFecha_(d.para));
      else if (tipo === 'prioridad') h.getRange(r, 11).setValue(prioridad_(d.prioridad));
      else if (tipo === 'asignar') h.getRange(r, 4).setValue(texto_(d.asignado, 60));
      else if (tipo === 'hecho') {
        h.getRange(r, 7, 1, 3).setValues([d.hecho ? ['Hecho', texto_(d.quien, 60), new Date()] : ['Pendiente', '', '']]);
      } else throw new Error('Acción desconocida.');
    }
    SpreadsheetApp.flush();
    const c = copia_();
    delete c[parteDe_(tipo, d)];
    Object.keys(PARTES).forEach(function (k) { if (!c[k]) c[k] = PARTES[k](); });
    CacheService.getScriptCache().put('turno', Utilities.getUuid(), 21600);
    guardarCopia_(c);
    return vista_(c, yo);
  } finally {
    candado.releaseLock();
  }
}
