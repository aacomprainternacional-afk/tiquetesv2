/*****************************************************************
 *  ATENCIÓN BODEGA - TIQUETES  (servidor / API)
 *  - Recibe las peticiones de las páginas en GitHub (doPost).
 *  - Guarda todo en este Google Sheet.
 *
 *  PRIMERA VEZ: elija la función "configurarSistema" arriba y
 *  toque "Ejecutar". Crea las hojas, la bodega inicial y el
 *  usuario supervisor:  admin  /  PIN 1234  (cámbielo luego).
 *****************************************************************/

const TZ = 'America/Costa_Rica';
const H_REG = 'Registros';
const H_USR = 'Usuarios';
const H_BOD = 'Bodegas';

// Columnas de la hoja "Registros"
const COL = {
  DIA: 1, BODEGA: 2, CODIGO: 3, NUM: 4, TEC: 5, UN: 6,
  HSOL: 7, HATE: 8, HCER: 9, ESPERA: 10, ALISTO: 11,
  TIPO: 12, ESTADO: 13, ALISTADOR: 14, MOTIVO: 15, TOKEN: 16
};
const NCOL = 16;
const ENCABEZADOS = ['Día', 'Bodega', 'Código', '# Tiquete', 'Técnico', 'Unidad',
  'Hora Solicitado', 'Hora Atención', 'Hora Cerrado', 'Espera (Min)', 'Alisto (Min)',
  'Tipo', 'Estado', 'Alistador', 'Motivo Cierre Manual', 'Token'];

const EN_ESPERA = 'EN ESPERA', ATENDIENDO = 'ATENDIENDO',
      CERRADO = 'CERRADO', CERRADO_MANUAL = 'CERRADO MANUALMENTE';

// ================================================================
//  ENTRADA DE PETICIONES
// ================================================================
function doGet() {
  return ContentService.createTextOutput('✔ API de Tiquetes Bodega funcionando.');
}

function doPost(e) {
  let r;
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const acciones = {
      // Técnico (sin sesión)
      infoBodega, sugerencias, solicitar, estado,
      // Personal de bodega
      listasLogin, login, miOrden, atender, elegirTipo, cerrar,
      // Solo supervisor
      abiertos, cerrarManual, reporte,
      usuariosListar, usuarioGuardar, bodegasListar, bodegaGuardar
    };
    const fn = acciones[d.accion];
    if (!fn) throw new Error('Acción no válida.');
    r = fn(d);
  } catch (err) {
    r = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(r))
    .setMimeType(ContentService.MimeType.JSON);
}

// ================================================================
//  TÉCNICO
// ================================================================
function infoBodega(d) {
  const b = bodega_(d.bodega);
  if (!b) return { ok: false, error: 'Esta bodega no existe. Revise el código QR.' };
  if (!b.activa) return { ok: false, error: 'Esta bodega está inactiva.' };
  return { ok: true, id: b.id, nombre: b.nombre };
}

function sugerencias() {
  const cache = CacheService.getScriptCache();
  const enCache = cache.get('sug');
  if (enCache) return JSON.parse(enCache);
  const r = {
    ok: true,
    tecnicos: unicos_([col_(H_REG, COL.TEC), col_('Registros anteriores', 9)]),
    unidades: unicos_([col_(H_REG, COL.UN), col_('Registros anteriores', 10)])
  };
  try { cache.put('sug', JSON.stringify(r), 600); } catch (e) {}
  return r;
}

function solicitar(d) {
  const b = bodega_(d.bodega);
  if (!b || !b.activa) throw new Error('Bodega no válida o inactiva.');
  const tec = limpiar_(d.tecnico, 60);
  const un = limpiar_(d.unidad, 30).toUpperCase();
  if (!tec) throw new Error('Escriba su nombre.');
  if (!un) throw new Error('Escriba la unidad (UN).');

  return conLock_(() => {
    const ahora = new Date();
    const fecha = Utilities.formatDate(ahora, TZ, 'yyyyMMdd');
    const props = PropertiesService.getScriptProperties();
    const clave = 'cons_' + b.id + '_' + fecha;            // consecutivo por bodega y día
    const n = Number(props.getProperty(clave) || 0) + 1;
    props.setProperty(clave, String(n));

    const num = String(n).padStart(3, '0');
    const codigo = b.id + '-' + fecha + '-' + num;
    const token = Utilities.getUuid().replace(/-/g, '').slice(0, 16);

    const h = hoja_(H_REG);
    h.appendRow([ahora, b.nombre, codigo, "'" + num, tec, un, ahora, '', '', '', '', '',
                 EN_ESPERA, '', '', token]);
    const f = h.getLastRow();
    h.getRange(f, COL.DIA).setNumberFormat('dd/mm/yyyy');
    h.getRange(f, COL.HSOL, 1, 3).setNumberFormat('hh:mm:ss AM/PM');

    const t = { fila: f, bodega: b.nombre, codigo: codigo, numero: num, tecnico: tec, unidad: un,
                hSol: ahora, hAte: '', hCer: '', espera: '', tipo: '', estado: EN_ESPERA,
                alistador: '', token: token };
    const cache = CacheService.getScriptCache();
    cache.put('f_' + codigo, String(f), 21600);
    cachear_(t);
    cache.remove('sug');

    return Object.assign(publico_(t), { token: token });
  });
}

// La pantalla del técnico pregunta esto cada pocos segundos
function estado(d) {
  const codigo = String(d.codigo || '');
  let t;
  const enCache = CacheService.getScriptCache().get('t_' + codigo);
  if (enCache) {
    t = JSON.parse(enCache);
  } else {
    const f = buscarFila_(codigo);
    if (!f) return { ok: false, error: 'Tiquete no encontrado.' };
    const tt = leerTiquete_(f);
    cachear_(tt);
    t = Object.assign(publico_(tt), { token: tt.token });
  }
  if (t.token !== d.token) return { ok: false, error: 'Tiquete no válido.' };
  delete t.token;
  return t;
}

// ================================================================
//  PERSONAL DE BODEGA (alistador / supervisor)
// ================================================================
function listasLogin() {
  return {
    ok: true,
    bodegas: bodegas_().filter(b => b.activa).map(b => ({ id: b.id, nombre: b.nombre })),
    usuarios: usuarios_().filter(u => u.activo).map(u => ({ usuario: u.usuario, nombre: u.nombre }))
  };
}

function login(d) {
  const cache = CacheService.getScriptCache();
  const claveFallos = 'fallos_' + d.usuario;
  const fallos = Number(cache.get(claveFallos) || 0);
  if (fallos >= 5) throw new Error('Demasiados intentos fallidos. Espere 5 minutos.');

  const b = bodega_(d.bodega);
  if (!b || !b.activa) throw new Error('Elija una bodega válida.');
  const u = usuarios_().find(x => x.usuario === String(d.usuario || ''));
  if (!u || !u.activo || !pinOk_(d.pin, u.pin)) {
    cache.put(claveFallos, String(fallos + 1), 300);
    throw new Error('Usuario o contraseña incorrectos.');
  }
  cache.remove(claveFallos);
  return {
    ok: true, sesion: crearSesion_(u.usuario, b.id),
    usuario: u.usuario, nombre: u.nombre, rol: u.rol, bodega: b.id, bodegaNombre: b.nombre
  };
}

function miOrden(d) {
  const s = sesion_(d.sesion);
  const t = ordenActual_(s.usuario);
  return Object.assign({ ok: true, orden: t ? publico_(t) : null }, s);
}

function atender(d) {
  const s = sesion_(d.sesion);
  const codigo = String(d.codigo || '').trim();
  if (!codigo) throw new Error('Código vacío.');

  return conLock_(() => {
    const actual = ordenActual_(s.usuario);
    if (actual) {
      if (actual.codigo === codigo) return Object.assign(publico_(actual), { ok: true });
      throw new Error('Primero cierre la orden actual (#' + actual.numero + ' de ' + actual.tecnico + ').');
    }
    const f = buscarFila_(codigo);
    if (!f) throw new Error('Código no encontrado: ' + codigo);
    const t = leerTiquete_(f);
    if (codigo.indexOf(s.bodega + '-') !== 0) throw new Error('Este tiquete es de otra bodega (' + t.bodega + ').');
    if (t.estado === ATENDIENDO) throw new Error('Este tiquete ya lo está atendiendo ' + t.alistador + '.');
    if (t.estado !== EN_ESPERA) throw new Error('Este tiquete ya está ' + t.estado + '.');

    const ahora = new Date();
    const espera = minutos_(t.hSol, ahora);
    // Columnas H..N: Hora Atención, Hora Cerrado, Espera, Alisto, Tipo, Estado, Alistador
    hoja_(H_REG).getRange(f, COL.HATE, 1, 7).setValues([[ahora, '', espera, '', '', ATENDIENDO, s.nombre]]);

    Object.assign(t, { hAte: ahora, espera: espera, estado: ATENDIENDO, alistador: s.nombre, tipo: '' });
    cachear_(t);
    PropertiesService.getScriptProperties().setProperty('orden_' + s.usuario, codigo);
    return Object.assign(publico_(t), { ok: true });
  });
}

function elegirTipo(d) {
  const s = sesion_(d.sesion);
  if (['Normal', 'No Anticipado'].indexOf(d.tipo) < 0) throw new Error('Tipo no válido.');
  return conLock_(() => {
    const t = ordenActual_(s.usuario);
    if (!t || t.codigo !== d.codigo) throw new Error('No tiene esa orden abierta.');
    hoja_(H_REG).getRange(t.fila, COL.TIPO).setValue(d.tipo);
    t.tipo = d.tipo;
    cachear_(t);
    return Object.assign(publico_(t), { ok: true });
  });
}

function cerrar(d) {
  const s = sesion_(d.sesion);
  return conLock_(() => {
    const t = ordenActual_(s.usuario);
    if (!t || t.codigo !== d.codigo) throw new Error('No tiene esa orden abierta.');
    if (!t.tipo) throw new Error('Elija NORMAL o NO ANTICIPADO antes de cerrar.');
    const ahora = new Date();
    const alisto = minutos_(t.hAte, ahora);
    const h = hoja_(H_REG);
    h.getRange(t.fila, COL.HCER).setValue(ahora);
    h.getRange(t.fila, COL.ALISTO).setValue(alisto);
    h.getRange(t.fila, COL.ESTADO).setValue(CERRADO);
    Object.assign(t, { hCer: ahora, estado: CERRADO });
    cachear_(t);
    PropertiesService.getScriptProperties().deleteProperty('orden_' + s.usuario);
    return Object.assign(publico_(t), { ok: true, alisto: alisto });
  });
}

// ================================================================
//  SUPERVISOR
// ================================================================
function abiertos(d) {
  sesion_(d.sesion, true);
  const h = hoja_(H_REG);
  const n = h.getLastRow();
  if (n < 2) return { ok: true, lista: [] };
  const v = h.getRange(2, 1, n - 1, NCOL).getValues();
  const ahora = new Date();
  const lista = [];
  v.forEach(r => {
    const est = r[COL.ESTADO - 1];
    if (est !== EN_ESPERA && est !== ATENDIENDO) return;
    const codigo = String(r[COL.CODIGO - 1]);
    if (d.bodega && codigo.indexOf(d.bodega + '-') !== 0) return;
    lista.push({
      codigo: codigo, bodega: r[COL.BODEGA - 1], numero: String(r[COL.NUM - 1]),
      tecnico: r[COL.TEC - 1], unidad: r[COL.UN - 1], estado: est,
      tipo: r[COL.TIPO - 1], alistador: r[COL.ALISTADOR - 1],
      horaSolicitado: hora_(r[COL.HSOL - 1]),
      minutos: minutos_(r[COL.HSOL - 1], ahora)
    });
  });
  return { ok: true, lista: lista };
}

function cerrarManual(d) {
  const s = sesion_(d.sesion, true);
  const motivo = limpiar_(d.motivo, 300);
  if (motivo.length < 5) throw new Error('Escriba el motivo (mínimo 5 caracteres).');
  return conLock_(() => {
    const f = buscarFila_(String(d.codigo || ''));
    if (!f) throw new Error('Tiquete no encontrado.');
    const t = leerTiquete_(f);
    if (t.estado !== EN_ESPERA && t.estado !== ATENDIENDO) throw new Error('Este tiquete ya está ' + t.estado + '.');
    const ahora = new Date();
    const h = hoja_(H_REG);
    h.getRange(f, COL.HCER).setValue(ahora);
    if (t.hAte) h.getRange(f, COL.ALISTO).setValue(minutos_(t.hAte, ahora));
    h.getRange(f, COL.ESTADO).setValue(CERRADO_MANUAL);
    h.getRange(f, COL.MOTIVO).setValue("'" + motivo + ' (por ' + s.nombre + ')');
    Object.assign(t, { hCer: ahora, estado: CERRADO_MANUAL });
    cachear_(t);
    return { ok: true, numero: t.numero, tecnico: t.tecnico };
  });
}

function reporte(d) {
  sesion_(d.sesion, true);
  if (!d.desde || !d.hasta) throw new Error("Elija 'Desde' y 'Hasta'.");
  if (d.desde > d.hasta) throw new Error("'Desde' no puede ser mayor que 'Hasta'.");
  const h = hoja_(H_REG);
  const n = h.getLastRow();
  const filas = [];
  if (n >= 2) {
    const rango = h.getRange(2, 1, n - 1, NCOL - 1);   // sin la columna Token
    const valores = rango.getValues();
    const textos = rango.getDisplayValues();
    for (let i = 0; i < valores.length; i++) {
      const dia = valores[i][0];
      if (!(dia instanceof Date)) continue;
      const iso = Utilities.formatDate(dia, TZ, 'yyyy-MM-dd');
      if (iso < d.desde || iso > d.hasta) continue;
      if (d.bodega && String(valores[i][COL.CODIGO - 1]).indexOf(d.bodega + '-') !== 0) continue;
      filas.push(textos[i]);
    }
  }
  if (!filas.length) throw new Error('No hay tiquetes en ese rango de fechas.');
  return {
    ok: true, filas: filas, encabezados: ENCABEZADOS.slice(0, NCOL - 1),
    nombreArchivo: 'Reporte_Bodega_' + d.desde + '_a_' + d.hasta + '.xlsx'
  };
}

function usuariosListar(d) {
  sesion_(d.sesion, true);
  return { ok: true, lista: usuarios_().map(u => ({ usuario: u.usuario, nombre: u.nombre, rol: u.rol, activo: u.activo })) };
}

function usuarioGuardar(d) {
  const s = sesion_(d.sesion, true);
  const usuario = String(d.usuario || '').trim().toLowerCase().replace(/\s+/g, '');
  const nombre = limpiar_(d.nombre, 60);
  const rol = d.rol === 'SUPERVISOR' ? 'SUPERVISOR' : 'ALISTADOR';
  const activo = !!d.activo;
  if (!/^[a-z0-9._-]{3,20}$/.test(usuario)) throw new Error('Usuario: de 3 a 20 letras o números, sin espacios ni tildes.');
  if (!nombre) throw new Error('Escriba el nombre completo.');
  if (d.pin && !/^\d{4}$/.test(String(d.pin))) throw new Error('La contraseña debe ser de 4 números.');

  return conLock_(() => {
    const h = hoja_(H_USR);
    const lista = usuarios_();
    const existe = lista.find(u => u.usuario === usuario);

    // Siempre debe quedar al menos un supervisor activo
    const supsActivos = lista.filter(u => u.rol === 'SUPERVISOR' && u.activo && u.usuario !== usuario).length;
    if ((rol !== 'SUPERVISOR' || !activo) && supsActivos === 0) {
      throw new Error('Debe quedar al menos un supervisor activo.');
    }

    if (existe) {
      h.getRange(existe.fila, 2, 1, 3).setValues([[nombre, rol, activo ? 'SI' : 'NO']]);
      if (d.pin) h.getRange(existe.fila, 5).setValue(nuevoPin_(d.pin));
    } else {
      if (!d.pin) throw new Error('Para un usuario nuevo debe poner la contraseña de 4 números.');
      h.appendRow([usuario, nombre, rol, activo ? 'SI' : 'NO', nuevoPin_(d.pin), new Date()]);
    }
    return { ok: true };
  });
}

function bodegasListar(d) {
  sesion_(d.sesion, true);
  return { ok: true, lista: bodegas_().map(b => ({ id: b.id, nombre: b.nombre, activa: b.activa })) };
}

function bodegaGuardar(d) {
  sesion_(d.sesion, true);
  const nombre = limpiar_(d.nombre, 40);
  if (!nombre) throw new Error('Escriba el nombre de la bodega.');
  return conLock_(() => {
    const h = hoja_(H_BOD);
    const lista = bodegas_();
    const existe = d.id ? lista.find(b => b.id === d.id) : null;
    if (existe) {
      h.getRange(existe.fila, 2, 1, 2).setValues([[nombre, d.activa ? 'SI' : 'NO']]);
      return { ok: true, id: existe.id };
    }
    let mayor = 0;
    lista.forEach(b => { const n = parseInt(String(b.id).replace(/\D/g, ''), 10); if (n > mayor) mayor = n; });
    const id = 'B' + String(mayor + 1).padStart(2, '0');
    h.appendRow([id, nombre, d.activa === false ? 'NO' : 'SI']);
    return { ok: true, id: id };
  });
}

// ================================================================
//  AYUDANTES
// ================================================================
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function hoja_(nombre) {
  const h = ss_().getSheetByName(nombre);
  if (!h) throw new Error('Falta la hoja "' + nombre + '". Ejecute configurarSistema.');
  return h;
}

function limpiar_(t, max) {
  return String(t || '').trim().replace(/^[=+\-@]+/, '').replace(/\s+/g, ' ').substring(0, max).trim();
}

function conLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function hora_(d) {
  return (d instanceof Date) ? Utilities.formatDate(d, TZ, 'hh:mm:ss a').toUpperCase() : '';
}

function minutos_(desde, hasta) {
  if (!(desde instanceof Date)) return '';
  return Math.max(0, Math.round((hasta - desde) / 60000));
}

function col_(nombreHoja, columna) {
  const h = ss_().getSheetByName(nombreHoja);
  if (!h || h.getLastRow() < 2 || h.getLastColumn() < columna) return [];
  return h.getRange(2, columna, h.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]);
}

// Lista sin repetidos (ignora mayúsculas y tildes), los más usados primero
function unicos_(listas) {
  const mapa = {};
  listas.forEach(arr => {
    for (let i = arr.length - 1; i >= 0; i--) {
      const n = String(arr[i] || '').trim().replace(/\s+/g, ' ');
      if (!n) continue;
      const k = n.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
      if (!mapa[k]) mapa[k] = { n: n, u: 0 };
      mapa[k].u++;
    }
  });
  return Object.keys(mapa).map(k => mapa[k]).sort((a, b) => b.u - a.u).map(x => x.n).slice(0, 500);
}

// ---------- Bodegas y usuarios ----------
function bodegas_() {
  const h = hoja_(H_BOD);
  const n = h.getLastRow();
  if (n < 2) return [];
  return h.getRange(2, 1, n - 1, 3).getValues()
    .map((r, i) => ({ id: String(r[0]).trim(), nombre: String(r[1]).trim(),
                      activa: String(r[2]).trim().toUpperCase() === 'SI', fila: i + 2 }))
    .filter(b => b.id);
}
function bodega_(id) { return bodegas_().find(b => b.id === String(id || '')); }

function usuarios_() {
  const h = hoja_(H_USR);
  const n = h.getLastRow();
  if (n < 2) return [];
  return h.getRange(2, 1, n - 1, 5).getValues()
    .map((r, i) => ({ usuario: String(r[0]).trim(), nombre: String(r[1]).trim(),
                      rol: String(r[2]).trim().toUpperCase(),
                      activo: String(r[3]).trim().toUpperCase() === 'SI',
                      pin: String(r[4]), fila: i + 2 }))
    .filter(u => u.usuario);
}

// ---------- Contraseñas (se guardan cifradas, nunca en texto) ----------
function hashPin_(pin, sal) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + '|' + pin, Utilities.Charset.UTF_8));
}
function nuevoPin_(pin) {
  if (!/^\d{4}$/.test(String(pin))) throw new Error('La contraseña debe ser de 4 números.');
  const sal = Utilities.getUuid().slice(0, 8);
  return sal + ':' + hashPin_(String(pin), sal);
}
function pinOk_(pin, guardado) {
  const p = String(guardado || '').split(':');
  return p.length === 2 && hashPin_(String(pin || ''), p[0]) === p[1];
}

// ---------- Sesiones (firmadas, duran 14 horas) ----------
function secreto_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SECRETO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SECRETO', s); }
  return s;
}
function firmar_(txt) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(txt, secreto_()));
}
function crearSesion_(usuario, bodegaId) {
  const datos = Utilities.base64EncodeWebSafe(
    JSON.stringify({ u: usuario, b: bodegaId, exp: Date.now() + 14 * 3600 * 1000 }), Utilities.Charset.UTF_8);
  return datos + '.' + firmar_(datos);
}
function sesion_(token, soloSupervisor) {
  const p = String(token || '').split('.');
  if (p.length !== 2 || firmar_(p[0]) !== p[1]) throw new Error('SESION: Inicie sesión de nuevo.');
  const s = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString('UTF-8'));
  if (Date.now() > s.exp) throw new Error('SESION: La sesión venció. Inicie sesión de nuevo.');
  const u = usuarios_().find(x => x.usuario === s.u);
  if (!u || !u.activo) throw new Error('SESION: Su usuario está inactivo.');
  if (soloSupervisor && u.rol !== 'SUPERVISOR') throw new Error('Solo un supervisor puede hacer esto.');
  const b = bodega_(s.b);
  return { usuario: u.usuario, nombre: u.nombre, rol: u.rol, bodega: s.b, bodegaNombre: b ? b.nombre : s.b };
}

// ---------- Tiquetes ----------
function buscarFila_(codigo) {
  if (!codigo) return 0;
  const h = hoja_(H_REG);
  const cache = CacheService.getScriptCache();
  const c = cache.get('f_' + codigo);
  if (c && h.getRange(Number(c), COL.CODIGO).getValue() === codigo) return Number(c);
  const n = h.getLastRow();
  if (n < 2) return 0;
  const celda = h.getRange(2, COL.CODIGO, n - 1, 1).createTextFinder(codigo).matchEntireCell(true).findNext();
  if (!celda) return 0;
  cache.put('f_' + codigo, String(celda.getRow()), 21600);
  return celda.getRow();
}

function leerTiquete_(f) {
  const v = hoja_(H_REG).getRange(f, 1, 1, NCOL).getValues()[0];
  return {
    fila: f, bodega: v[COL.BODEGA - 1], codigo: String(v[COL.CODIGO - 1]), numero: String(v[COL.NUM - 1]),
    tecnico: v[COL.TEC - 1], unidad: v[COL.UN - 1], hSol: v[COL.HSOL - 1], hAte: v[COL.HATE - 1],
    hCer: v[COL.HCER - 1], espera: v[COL.ESPERA - 1], tipo: v[COL.TIPO - 1], estado: v[COL.ESTADO - 1],
    alistador: v[COL.ALISTADOR - 1], token: String(v[COL.TOKEN - 1])
  };
}

function publico_(t) {
  return {
    ok: true, codigo: t.codigo, numero: String(t.numero), tecnico: t.tecnico, unidad: t.unidad,
    bodega: t.bodega, estado: t.estado, tipo: t.tipo || '', alistador: t.alistador || '',
    horaSolicitado: hora_(t.hSol), horaAtencion: hora_(t.hAte), horaCerrado: hora_(t.hCer)
  };
}

function cachear_(t) {
  CacheService.getScriptCache().put('t_' + t.codigo,
    JSON.stringify(Object.assign(publico_(t), { token: t.token })), 21600);
}

// Orden que el alistador tiene abierta (o null)
function ordenActual_(usuario) {
  const props = PropertiesService.getScriptProperties();
  const codigo = props.getProperty('orden_' + usuario);
  if (!codigo) return null;
  const f = buscarFila_(codigo);
  if (f) {
    const t = leerTiquete_(f);
    if (t.estado === ATENDIENDO) return t;
  }
  props.deleteProperty('orden_' + usuario);   // ya no está abierta (p. ej. cierre manual)
  return null;
}

// ================================================================
//  CONFIGURACIÓN INICIAL  (ejecutar una sola vez)
// ================================================================
function configurarSistema() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);

  // --- Registros: si existe la hoja vieja, se renombra y se conserva ---
  let reg = ss.getSheetByName(H_REG);
  if (reg && reg.getRange(1, 3).getValue() !== 'Código') {
    reg.setName('Registros anteriores');
    reg = null;
  }
  if (!reg) reg = ss.insertSheet(H_REG, 0);

  reg.getRange(1, 1, 1, NCOL).setValues([ENCABEZADOS])
    .setBackground('#1F4E78').setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  reg.setFrozenRows(1);
  reg.setRowHeight(1, 28);
  const anchos = [95, 140, 160, 75, 190, 80, 110, 110, 110, 90, 90, 115, 165, 160, 260, 60];
  anchos.forEach((w, i) => reg.setColumnWidth(i + 1, w));
  reg.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  reg.getRange('G2:I').setNumberFormat('hh:mm:ss AM/PM');
  reg.getRange('A2:N').setHorizontalAlignment('center');
  reg.hideColumns(COL.TOKEN);

  const tipo = reg.getRange('L2:L');
  const est = reg.getRange('M2:M');
  reg.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('No Anticipado')
      .setBackground('#dc3545').setFontColor('#FFFFFF').setBold(true).setRanges([tipo]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Normal')
      .setBackground('#198754').setFontColor('#FFFFFF').setBold(true).setRanges([tipo]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CERRADO_MANUAL)
      .setBackground('#fff3cd').setFontColor('#664d03').setBold(true).setRanges([est]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(ATENDIENDO)
      .setBackground('#cfe2ff').setFontColor('#084298').setBold(true).setRanges([est]).build()
  ]);

  // --- Bodegas ---
  let bod = ss.getSheetByName(H_BOD);
  if (!bod) {
    bod = ss.insertSheet(H_BOD);
    bod.getRange(1, 1, 1, 3).setValues([['ID', 'Nombre', 'Activa']])
      .setBackground('#1F4E78').setFontColor('#FFFFFF').setFontWeight('bold');
    bod.appendRow(['B01', 'Bodega Principal', 'SI']);
    bod.setFrozenRows(1);
    bod.setColumnWidth(2, 220);
  }

  // --- Usuarios ---
  let usr = ss.getSheetByName(H_USR);
  if (!usr) {
    usr = ss.insertSheet(H_USR);
    usr.getRange(1, 1, 1, 6).setValues([['Usuario', 'Nombre', 'Rol', 'Activo', 'PIN (cifrado)', 'Creado']])
      .setBackground('#1F4E78').setFontColor('#FFFFFF').setFontWeight('bold');
    usr.appendRow(['admin', 'Administrador', 'SUPERVISOR', 'SI', nuevoPin_('1234'), new Date()]);
    usr.setFrozenRows(1);
    usr.setColumnWidth(2, 200);
    usr.hideColumns(5);
  }

  secreto_();
  Logger.log('✔ Listo. Hojas creadas. Usuario inicial: admin / PIN 1234 (cámbielo).');
}
