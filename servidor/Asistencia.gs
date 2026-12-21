/**
 * Asistencia.gs — Lista de asistencia digital S.E. Huinalá (Fase 1, formulario v41)
 *
 * - Pestaña "Usuarios": nombre, RPE, puesto, rol. Las contraseñas las crea cada operador la
 *   primera vez en la PC (llega solo la huella/hash). El supervisor puede RESTABLECER
 *   (marcar la casilla) o poner una "Contraseña nueva" (se convierte en huella y se borra).
 * - estado/usuarios.json se publica en GitHub (token en Propiedades del script: GITHUB_TOKEN)
 *   y se limpia el caché de jsDelivr para que la PC de operadores lo lea.
 * - Correos "ASISTENCIA_HUI - fecha": un día completo por correo → pestaña "Asistencia".
 * - Diario 9:00: revisa el día anterior (6 firmas: 3 turnos × operador + ayudante).
 * - Lunes 7:30: correo APARTE con el PDF de la lista de la semana anterior.
 * Usa GRUPOS_ROL / ROL_PERIODOS de Seguimiento.gs (el mismo rol del formulario).
 */
var AS_SHEET_ID = '1siQ8jfCvU08BYGPQjVNQwCrkZjHkKbittyPCvyyoxsw';
var AS_REPO = 'CfeZtmotSE/Lectura-de-campo-HUI-HUO-LCM';
var AS_RUTA_USUARIOS = 'estado/usuarios.json';
var AS_ITER = 20000;
var AS_CORREO = 'alejandro.navarrom@cfe.mx,zorii.navarro@gmail.com';
var AS_HOJA = 'Asistencia', AS_HOJA_USR = 'Usuarios';
var AS_COLS = ['Fecha', 'Turno', 'Horario', 'Hora entrada', 'Asistencia No.', 'RPE', 'Nombre', 'Puesto', 'Tipo',
               'Cubre a', 'Testigo', 'RPE testigo', 'Registrado', 'Recibido', 'Firma',
               'Equipo'];   // v46 (3C, col. P): id del equipo que mandó el día
var AS_COLS_USR = ['RPE', 'Nombre', 'Puesto', 'Plaza', 'Rol', 'Activo', 'Restablecer', 'Contraseña nueva',
                   'Salt', 'Hash', 'Iter', 'Actualizado', 'Nota',
                   'Puesto temporal', 'Desde', 'Hasta', 'Vacaciones del', 'Vacaciones al',  // v44 (N a R)
                   'Llave'];  // v46 (S): llave de supervisor, NUNCA se publica
var AS_HOJA_BIT = 'Bitácora';
var AS_HOJA_LIS = 'Listas', AS_RUTA_LISTAS = 'estado/listas.json', AS_CARPETA_LISTAS = 'LISTAS DE ASISTENCIA';   // v46 (3B)
var AS_HOJA_EQ = 'Equipos', AS_RUTA_PANEL = 'estado/panel.json';   // v46 (3C)
var AS_COLS_EQ = ['Id', 'Nombre', 'Autorizó', 'Fecha', 'Activo'];
var AS_COLS_LIS = ['Lunes', 'Rol', 'Nombre', 'RPE', 'Firma', 'Fecha', 'Comentarios', 'Enviada'];
var AS_TURNOS = {1: ['Nocturno', '23:00', '07:00'], 2: ['Matutino', '07:00', '15:00'], 3: ['Vespertino', '15:00', '23:00']};
// Orden de la lista oficial (mismo que el formato impreso)
var AS_FIJOS = [
  ['9B1T6', 'Juan Eduardo Hernández Aguilar', 'Operador', '116'],
  ['9B1WX', 'Héctor Gutiérrez Ovalle', 'Ayudante', ''],
  ['9B1LR', 'Juan José Colín Ayala', 'Operador', '117'],
  ['9MCTE', 'Alan Zuñiga Castillo', 'Ayudante', '105'],
  ['9B1TP', 'Miguel Fraga Soto', 'Operador', '118'],
  ['9MCUU', 'Mario García Salinas', 'Ayudante', '104'],
  ['9B1MK', 'Jorge A. Tijerina Llera', 'Operador', '119'],
  ['9MCML', 'Efraim Gilberto Garza Elguezabal', 'Ayudante', '107']
];

/* ================= INSTALACIÓN (correr UNA vez) ================= */
function instalarAsistencia() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  var h = ss.getSheetByName(AS_HOJA) || ss.insertSheet(AS_HOJA);
  if (h.getLastRow() === 0) { h.appendRow(AS_COLS); h.setFrozenRows(1); h.getRange('A:A').setNumberFormat('@'); h.getRange('D:D').setNumberFormat('@'); }
  var u = ss.getSheetByName(AS_HOJA_USR) || ss.insertSheet(AS_HOJA_USR);
  if (u.getLastRow() === 0) {
    u.appendRow(AS_COLS_USR); u.setFrozenRows(1);
    AS_FIJOS.forEach(function (f) { u.appendRow([f[0], f[1], f[2], f[3], 'operador', true, false, '', '', '', '', '', 'Sin contraseña: la crea él en la PC']); });
    u.getRange(2, 6, AS_FIJOS.length, 2).insertCheckboxes();
    u.getRange(2, 6, AS_FIJOS.length, 1).check();
  }
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['procesarAsistencia', 'revisarAsistenciaDiaria', 'correoSemanalAsistencia'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('procesarAsistencia').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('revisarAsistenciaDiaria').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('correoSemanalAsistencia').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).nearMinute(30).create();
  _lisHoja(ss);   // 3B: hoja "Listas"
  _eqHoja(ss);    // 3C: hoja "Equipos"
  _asAsegurarColEquipo(h);
  publicarUsuarios();
  try { publicarListas(); } catch (e) { Logger.log('publicarListas: ' + e); }
  try { publicarPanel(); } catch (e) { Logger.log('publicarPanel: ' + e); }
  Logger.log('Asistencia instalada: pestañas, 3 activadores y usuarios.json publicado.');
}

/* ================= CADA 10 MIN ================= */
function procesarAsistencia() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  var etiqueta = GmailApp.getUserLabelByName('ASISTENCIA_OK') || GmailApp.createLabel('ASISTENCIA_OK');
  var cambioUsuarios = false, listas = [], asis = [], adm = [];
  GmailApp.search('subject:(ASISTENCIA_HUI OR USUARIO_HUI OR LISTA_HUI OR ADMIN_HUI) -label:ASISTENCIA_OK newer_than:30d', 0, 50).forEach(function (hilo) {
    hilo.getMessages().forEach(function (m) {
      var cuerpo = m.getPlainBody().replace(/\s+/g, '');
      var a = cuerpo.match(/ASIS64\[([A-Za-z0-9+\/=]+)\]FIN/), u = cuerpo.match(/USR64\[([A-Za-z0-9+\/=]+)\]FIN/), l = cuerpo.match(/LIST64\[([A-Za-z0-9+\/=]+)\]FIN/), d = cuerpo.match(/ADM64\[([A-Za-z0-9+\/=]+)\]FIN/);
      try {
        if (a) asis.push(JSON.parse(_asDecodificar(a[1])));
        if (l) listas.push(JSON.parse(_asDecodificar(l[1])));
        if (d) adm.push(JSON.parse(_asDecodificar(d[1])));
        if (u) cambioUsuarios = _asGuardarHuella(ss, JSON.parse(_asDecodificar(u[1]))) || cambioUsuarios;
      } catch (e) { Logger.log('No se pudo leer ' + m.getSubject() + ': ' + e); }
    });
    hilo.addLabel(etiqueta).markRead().moveToArchive();
  });
  // 3C: primero equipos/administración (un equipo recién registrado debe valer para la asistencia del mismo correo)
  var cambioAdm = false, hayAsis = false;
  try { cambioAdm = _admProcesar(ss, adm); } catch (e) { Logger.log('_admProcesar: ' + e); }
  asis.forEach(function (p) {
    try { if (_asGuardarDia(ss, p)) hayAsis = true; } catch (e) { Logger.log('No se pudo guardar asistencia: ' + e); }
  });
  var cambioListas = false;
  try { cambioListas = _lisProcesar(ss, listas); } catch (e) { Logger.log('_lisProcesar: ' + e); }   // 3B: firmas de la lista semanal
  try { procesarCambios(); } catch (e) { Logger.log('procesarCambios: ' + e); } // Cambios.gs (Fase 2B)
  if (hayAsis || cambioListas) { try { publicarListas(); } catch (e) { Logger.log('publicarListas: ' + e); } }
  _asProcesarCambiosHoja(ss);
  try { _asRevisarPendiente(); } catch (e) { Logger.log('_asRevisarPendiente: ' + e); }   // v82: aviso de lista que llega tarde
  // v46: _asPublicarJson no hace commit si no hubo cambios, así que se puede llamar siempre (también recoge ediciones manuales del Sheet)
  try { publicarUsuarios(); } catch (e) { Logger.log('publicarUsuarios: ' + e); }
  try { publicarPanel(); } catch (e) { Logger.log('publicarPanel: ' + e); }
}
function _asDecodificar(b64) { return Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString('UTF-8'); }

/* Un día completo reemplaza lo que hubiera de ese día (si se reenvía, no se duplica) */
function _asGuardarDia(ss, p) {
  // 3C: validación de equipo. Con la hoja Equipos vacía (transición) se acepta cualquiera y solo se avisa en Bitácora.
  var eq = _eqActivos(ss), idEq = String(p.equipo || '').toLowerCase().trim();
  var resumen = (p.entradas || []).map(function (e) { return e.rpe + '/t' + e.t + '/' + e.hr; }).join(', ');
  if (eq.length) {
    if (!idEq || eq.indexOf(idEq) < 0) {
      _asBitacora('Asistencia NO guardada (equipo no autorizado)', '', 'Día ' + p.fecha + ' · equipo ' + (idEq || '(ninguno)') + ' · ' + resumen);
      return false;
    }
    // v55: el equipo queda amarrado a la ruta del archivo desde donde se abre (columna Ruta de la hoja Equipos)
    var rr = _eqRutaRevisar(ss, idEq, p.ruta);
    if (!rr.ok) {
      _asBitacora('Asistencia NO guardada (archivo abierto fuera de su lugar)', '', 'Día ' + p.fecha + ' · equipo ' + idEq + ' · ruta recibida: ' + (p.ruta || '(ninguna, versión vieja)') + ' · ruta autorizada: ' + rr.esperada + ' · ' + resumen);
      return false;
    }
  } else {
    _asBitacora('Aviso: equipo sin registrar', '', 'Día ' + p.fecha + ' · equipo ' + (idEq || '(ninguno)') + ' · ' + resumen, true);
  }
  var h = ss.getSheetByName(AS_HOJA);
  _asAsegurarColEquipo(h);
  var datos = h.getDataRange().getValues();
  // v43: se reemplaza SOLO la firma de la misma persona en el mismo turno (no el día completo),
  // así un envío de otro equipo no borra lo que mandó la PC de la subestación.
  var T = {1: 'Nocturno', 2: 'Matutino', 3: 'Vespertino'}, claves = {};
  (p.entradas || []).forEach(function (e) { claves[String(e.rpe).toUpperCase() + '|' + T[e.t]] = 1; });
  for (var i = datos.length - 1; i >= 1; i--) {
    if (String(datos[i][0]) === p.fecha && claves[String(datos[i][5]).toUpperCase() + '|' + datos[i][1]]) h.deleteRow(i + 1);
  }
  try { cbAltaCoberturas(p.entradas); } catch (e) { Logger.log('cbAltaCoberturas: ' + e); } // Cambios.gs (Fase 2B)
  var ahora = new Date();
  var filas = (p.entradas || []).map(function (e) {
    var t = AS_TURNOS[e.t] || ['?', '', ''];
    return [p.fecha, t[0], t[1] + ' a ' + t[2], e.hr, e.asisNo || '', e.rpe, e.nom, e.pue, e.tipo, e.cubre || '', e.test || '',
            e.testRpe || '', e.ts, ahora, e.fir || '', idEq];
  });
  if (filas.length) h.getRange(h.getLastRow() + 1, 1, filas.length, AS_COLS.length).setValues(filas);
  return true;
}
function _asAsegurarColEquipo(h) {
  if (h.getMaxColumns() < 16) h.insertColumnAfter(h.getMaxColumns());
  if (h.getRange(1, 16).getValue() !== 'Equipo') h.getRange(1, 16).setValue('Equipo').setFontWeight('bold');
}

/* Contraseña creada por el operador en la PC: solo se acepta si ese RPE todavía no tiene */
function _asGuardarHuella(ss, p) {
  var h = ss.getSheetByName(AS_HOJA_USR), v = h.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toUpperCase() !== String(p.rpe).toUpperCase()) continue;
    if (v[i][9]) { h.getRange(i + 1, 13).setValue('Intento de crear contraseña ' + p.ts + ' RECHAZADO (ya tenía una)'); return false; }
    h.getRange(i + 1, 9, 1, 5).setValues([[p.salt, p.hash, p.it, new Date(), 'Creada por él en la PC']]);
    _asAsegurarColLlave(h);
    h.getRange(i + 1, 19).setValue(/^[0-9a-f]{64}$/.test(String(p.llave || '')) && String(v[i][4]) === 'supervisor' ? String(p.llave) : '');
    return true;
  }
  return false;
}

/* Casilla "Restablecer" o "Contraseña nueva" escrita por el supervisor */
function _asProcesarCambiosHoja(ss) {
  var h = ss.getSheetByName(AS_HOJA_USR), v = h.getDataRange().getValues(), hubo = false;
  for (var i = 1; i < v.length; i++) {
    var fila = i + 1;
    if (v[i][6] === true) {
      h.getRange(fila, 7).setValue(false);
      h.getRange(fila, 8, 1, 6).setValues([['', '', '', '', new Date(), 'Restablecida: debe crear una nueva en la PC']]);
      _asAsegurarColLlave(h); h.getRange(fila, 19).setValue('');
      hubo = true;
    } else if (String(v[i][7]).length) {
      var pw = String(v[i][7]);
      h.getRange(fila, 8).setValue('');
      if (pw.length < 8 || !/[a-zA-Z]/.test(pw) || !/[0-9]/.test(pw)) { h.getRange(fila, 13).setValue('NO se cambió: mínimo 8 caracteres con letras y números'); continue; }
      var salt = Utilities.getUuid().replace(/-/g, '');
      h.getRange(fila, 9, 1, 5).setValues([[salt, _asPbkdf2Hex(pw, salt, AS_ITER), AS_ITER, new Date(), 'Puesta por el supervisor']]);
      _asAsegurarColLlave(h); h.getRange(fila, 19).setValue(String(v[i][4]) === 'supervisor' ? _asLlaveHex(pw, salt) : '');
      hubo = true;
    }
  }
  return hubo;
}

/* ================= PUBLICAR usuarios.json ================= */
function _asFechaTxt(x) {
  if (!x) return '';
  if (x instanceof Date) return Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(x).trim();
}
function publicarUsuarios() {
  var hojaU = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA_USR);
  if (hojaU.getRange(1, 14).getValue() !== 'Puesto temporal') {   // v44: agrega columnas N a R la primera vez
    hojaU.getRange(1, 14, 1, 5).setValues([AS_COLS_USR.slice(13, 18)]).setFontWeight('bold');
    var nf = Math.max(hojaU.getMaxRows() - 1, 1);
    hojaU.getRange(2, 14, nf, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Operador', 'Ayudante']).build());
    hojaU.getRange(2, 15, nf, 4).setNumberFormat('yyyy-mm-dd');
  }
  var v = hojaU.getDataRange().getValues();
  var lista = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0] || v[i][5] !== true) continue;
    var u = {rpe: String(v[i][0]).toUpperCase(), nom: String(v[i][1]), pue: String(v[i][2]), rol: String(v[i][4] || 'operador')};
    if (v[i][9]) { u.salt = String(v[i][8]); u.hash = String(v[i][9]); u.it = Number(v[i][10]) || AS_ITER; }
    if (v[i][18]) u.llave = true;   // solo el booleano; la llave nunca sale del Sheet
    if (v[i][13] && v[i][14] && v[i][15]) u.pt = {p: String(v[i][13]), d: _asFechaTxt(v[i][14]), h: _asFechaTxt(v[i][15])};
    if (u.pt && v[i][19]) u.pt.c = String(v[i][19]).toUpperCase();   // v60 (T): a quién cubre (trabaja su rol esas fechas)
    if (v[i][16] && v[i][17]) u.vac = {d: _asFechaTxt(v[i][16]), h: _asFechaTxt(v[i][17])};
    lista.push(u);
  }
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  var json = JSON.stringify({generado: new Date().toISOString(), usuarios: lista, equipos: _eqActivos(ss)}, null, 1);   // 3C: solo ids de equipos activos
  return _asPublicarJson(AS_RUTA_USUARIOS, json, 'Usuarios de asistencia actualizados');   // no hace commit si no hubo cambios
}

/* ================= PBKDF2-SHA256 (igual que en el formulario) ================= */
function _asPbkdf2Hex(pass, saltHex, iter) {
  var clave = Utilities.newBlob(pass).getBytes(), salt = [];
  for (var i = 0; i < saltHex.length; i += 2) { var b = parseInt(saltHex.substr(i, 2), 16); salt.push(b > 127 ? b - 256 : b); }
  var u = Utilities.computeHmacSha256Signature(salt.concat([0, 0, 0, 1]), clave), t = u.slice();
  for (var n = 1; n < iter; n++) { u = Utilities.computeHmacSha256Signature(u, clave); for (var j = 0; j < 32; j++) t[j] ^= u[j]; }
  return _asHex(t);
}
/* ================= LLAVE DE SUPERVISOR (v46, 3A) ================= */
function _asAsegurarColLlave(h) {
  if (h.getRange(1, 19).getValue() !== 'Llave') h.getRange(1, 19).setValue('Llave').setFontWeight('bold');
}
/* PBKDF2-SHA256 con sal = texto UTF-8 (salt + '|llave'), igual que _llaveHex del formulario */
function _asLlaveHex(pass, saltHex) {
  var clave = Utilities.newBlob(pass).getBytes(), salt = Utilities.newBlob(saltHex + '|llave').getBytes();
  var u = Utilities.computeHmacSha256Signature(salt.concat([0, 0, 0, 1]), clave), t = u.slice();
  for (var n = 1; n < AS_ITER; n++) { u = Utilities.computeHmacSha256Signature(u, clave); for (var j = 0; j < 32; j++) t[j] ^= u[j]; }
  return _asHex(t);
}
function _asSha256Hex(txt) { return _asHex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(txt), Utilities.Charset.UTF_8)); }
function _asCanon(a) {
  return [a.accion, a.id, a.rpe, a.ts, (a.ids || []).join(','), a.lunes || '', a.obj || '', a.op || '',
          _asSha256Hex(a.firma || ''), _asSha256Hex(JSON.stringify(a.coment || {}))].join('|');
}
function _asPrueba(llaveHex, a) {
  var k = []; for (var i = 0; i < llaveHex.length; i += 2) { var b = parseInt(llaveHex.substr(i, 2), 16); k.push(b > 127 ? b - 256 : b); }
  return _asHex(Utilities.computeHmacSha256Signature(Utilities.newBlob(_asCanon(a)).getBytes(), k));   // el texto se firma como UTF-8 (bytes, bytes)
}
/* true si a.rpe es supervisor activo, tiene llave y a.prueba coincide. Si no: Bitácora + correo. usr = filas de Usuarios (opcional) */
function _supVerificar(a, usr) {
  var motivo = '';
  try {
    var v = usr || SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA_USR).getDataRange().getValues(), f = null;
    for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === String(a.rpe || '').toUpperCase()) { f = v[i]; break; } }
    var llave = f ? String(f[18] || '') : '';
    if (!f || String(f[4]) !== 'supervisor' || f[5] !== true) motivo = 'no es supervisor activo';
    else if (!/^[0-9a-f]{64}$/.test(llave)) motivo = 'el supervisor no tiene llave (debe restablecer y crear de nuevo su contraseña)';
    else if (!/^[0-9a-f]{64}$/.test(String(a.prueba || '')) || _asPrueba(llave, a) !== String(a.prueba)) motivo = 'prueba inválida (posible falsificación)';
  } catch (e) { motivo = 'error al verificar: ' + e; }
  if (!motivo) return true;
  _asBitacora(String(a.accion || ''), String(a.rpe || ''), motivo + ' · id ' + String(a.id || ''));
  return false;
}
function _asBitacora(tipo, rpe, detalle, sinCorreo) {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID), h = ss.getSheetByName(AS_HOJA_BIT);
  if (!h) { h = ss.insertSheet(AS_HOJA_BIT); h.appendRow(['Fecha', 'Tipo', 'RPE', 'Detalle']); h.setFrozenRows(1); }
  h.appendRow([new Date(), tipo, rpe, detalle]);
  if (sinCorreo) return;
  try {
    MailApp.sendEmail({to: AS_CORREO, subject: 'Acción RECHAZADA por el servidor - ' + tipo + ' - ' + rpe,
      body: 'Se rechazó una acción de supervisor.\n\nTipo: ' + tipo + '\nRPE: ' + rpe + '\nMotivo: ' + detalle + '\n\nRevisa la hoja Bitácora.'});
  } catch (e) {}
}
/* ================= 3C: EQUIPOS, ADMINISTRACIÓN Y PANEL =================
 * Hoja "Equipos": Id, Nombre, Autorizó, Fecha, Activo. Con la hoja sin equipos activos = modo transición
 * (se acepta asistencia de cualquier equipo). En cuanto hay uno activo, solo valen los activos.
 * Acciones (correo ADMIN_HUI, marcador ADM64, con prueba de supervisor): registrarEquipo, admin (op = restablecer |
 * desactivar | activar | quitarEquipo; obj = rpe o id de equipo).
 * ====================================================================== */
function _eqHoja(ss) {
  var h = ss.getSheetByName(AS_HOJA_EQ);
  if (!h) {
    h = ss.insertSheet(AS_HOJA_EQ); h.appendRow(AS_COLS_EQ); h.setFrozenRows(1);
    ['A:A', 'D:D'].forEach(function (r) { h.getRange(r).setNumberFormat('@'); });
  }
  return h;
}
function _eqActivos(ss) {
  var v = _eqHoja(ss).getDataRange().getValues(), o = [];
  for (var i = 1; i < v.length; i++) { if (v[i][0] && v[i][4] === true) o.push(String(v[i][0]).toLowerCase()); }
  return o;
}
/* v55: Ruta del archivo (col. F de Equipos). Vacía = se aprende de la primera asistencia que la traiga. */
function _eqRutaNorm(r) { var x = String(r || ''); try { x = decodeURIComponent(x); } catch (e) {} return x.split(String.fromCharCode(92)).join('/').replace(/[?#].*$/, '').toLowerCase().trim(); }
function _eqRutaRevisar(ss, idEq, ruta) {
  var h = _eqHoja(ss), v = h.getDataRange().getValues();
  if (String(v[0][5] || '') !== 'Ruta') h.getRange(1, 6).setValue('Ruta');
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() !== idEq) continue;
    var esp = String(v[i][5] || '');
    if (!esp) { if (ruta) h.getRange(i + 1, 6).setValue(_eqRutaNorm(ruta)); return {ok: true, esperada: ''}; }
    return {ok: !!ruta && _eqRutaNorm(ruta) === _eqRutaNorm(esp), esperada: esp};
  }
  return {ok: true, esperada: ''};
}
function _admNombre(ss, rpe) {
  var v = ss.getSheetByName(AS_HOJA_USR).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === String(rpe || '').toUpperCase()) return String(v[i][1]); }
  return String(rpe || '');
}
/* Aplica las acciones recibidas. Devuelve true si cambió algo que se publica */
function _admProcesar(ss, acciones) {
  var hubo = false, avisos = [];
  acciones.sort(function (x, y) { return String(x.ts || '').localeCompare(String(y.ts || '')); });
  acciones.forEach(function (a) {
    try {
      var r = _admAplicar(ss, a);
      if (r === true) hubo = true; else if (r) avisos.push((a.accion || '?') + ' ' + (a.op || '') + ' ' + (a.obj || a.id || '') + ' (' + (a.rpe || '?') + '): ' + r);
    } catch (e) { avisos.push((a.accion || '?') + ': error ' + e); }
  });
  if (avisos.length) MailApp.sendEmail(AS_CORREO, 'ADMIN HUI: se descartaron ' + avisos.length + ' acción(es)', 'No se aplicaron:\n\n- ' + avisos.join('\n- '));
  return hubo;
}
/* v56: obj = RPE|puesto|desde|hasta|vacDel|vacAl (vacío = quitar). Escribe Usuarios N a R. */
function _admTemporal(ss, a, obj, quien) {
  var x = obj.split('|'), rpe = String(x[0] || '').toUpperCase(), pue = x[1] || '', d1 = x[2] || '', h1 = x[3] || '', d2 = x[4] || '', h2 = x[5] || '', cub = String(x[6] || '').toUpperCase();
  var okF = function (f) { return !f || /^\d{4}-\d{2}-\d{2}$/.test(f); };
  if ((x.length !== 6 && x.length !== 7) || [d1, h1, d2, h2].some(function (f) { return !okF(f); }) || (cub && !/^[A-Z0-9]{4,8}$/.test(cub))) return 'datos de puesto temporal inválidos';
  if (pue && ['Operador', 'Ayudante'].indexOf(pue) < 0) return 'puesto inválido';
  if (pue && (!d1 || !h1 || d1 > h1)) return 'fechas del puesto temporal inválidas';
  if (!pue) { d1 = ''; h1 = ''; }
  if ((d2 && !h2) || (!d2 && h2) || (d2 && d2 > h2)) return 'fechas de vacaciones inválidas';
  var h = ss.getSheetByName(AS_HOJA_USR), v = h.getDataRange().getValues(), fila = 0;
  for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === rpe) { fila = i + 1; break; } }
  if (!fila) return 'no existe el RPE ' + rpe;
  if (String(v[fila - 1][4] || '') === 'supervisor') return 'no aplica a supervisores';
  h.getRange(fila, 15, 1, 4).setNumberFormat('@');
  h.getRange(fila, 14, 1, 5).setValues([[pue, d1, h1, d2, h2]]);
  if (h.getRange(1, 20).getValue() !== 'Cubre a') h.getRange(1, 20).setValue('Cubre a');   // v60
  h.getRange(fila, 20).setValue(pue ? cub : '');
  _asBitacora('✔ ADMIN puesto temporal/vacaciones', a.rpe, String(v[fila - 1][1]) + ' (' + rpe + '): ' + (pue ? pue + ' del ' + d1 + ' al ' + h1 : 'sin puesto temporal') + ' · ' + (d2 ? 'vacaciones del ' + d2 + ' al ' + h2 : 'sin vacaciones') + ' · por ' + quien, true);
  return true;
}
/* v63: corrige nombre y/o RPE de un usuario (solo en Usuarios; el historial no se toca). obj = RPEactual|RPEnuevo|Nombre */
function _admDatos(ss, a, obj, quien) {
  var x = obj.split('|'), viejo = String(x[0] || '').toUpperCase().trim(), nuevo = String(x[1] || '').toUpperCase().trim(), nom = String(x[2] || '').replace(/\s+/g, ' ').trim();
  if (x.length !== 3 || !/^[A-Z0-9]{4,8}$/.test(nuevo)) return 'RPE nuevo inválido';
  if (nom.length < 5 || nom.length > 80 || /[<>|]/.test(nom)) return 'nombre inválido';
  if (AS_FIJOS.some(function (f) { return f[0] === viejo; }) || cbSupervisor(viejo)) return 'es de la lista oficial o supervisor: se corrige en el código';
  var h = ss.getSheetByName(AS_HOJA_USR), v = h.getDataRange().getValues(), fila = 0;
  for (var i = 1; i < v.length; i++) {
    var r = String(v[i][0]).toUpperCase();
    if (r === viejo) fila = i + 1; else if (r === nuevo) return 'el RPE ' + nuevo + ' ya existe (' + v[i][1] + ')';
  }
  if (!fila) return 'no existe el RPE ' + viejo;
  var antes = String(v[fila - 1][1]);
  h.getRange(fila, 1, 1, 2).setValues([[nuevo, nom]]);
  if (nuevo !== viejo) {   // quien lo tenía como "Cubre a" (columna T) sigue apuntando a él
    for (var j = 1; j < v.length; j++) { if (String(v[j][19] || '').toUpperCase() === viejo) h.getRange(j + 1, 20).setValue(nuevo); }
  }
  _asBitacora('✔ ADMIN corregir datos', a.rpe, antes + ' (' + viejo + ') → ' + nom + ' (' + nuevo + ') · por ' + quien, true);
  return true;
}
/* true si se aplicó; texto si se descartó */
function _admAplicar(ss, a) {
  if (a.accion !== 'admin' && a.accion !== 'registrarEquipo') return 'acción desconocida';
  if (isNaN(Date.parse(a.ts))) return 'fecha inválida';
  if (!_supVerificar(a)) return 'RECHAZADA por el servidor (llave/prueba)';
  var quien = _admNombre(ss, a.rpe);
  if (a.accion === 'registrarEquipo') return _eqRegistrar(ss, a, quien);
  var op = String(a.op || ''), obj = String(a.obj || '').trim();
  if (op === 'quitarEquipo') return _eqQuitar(ss, a, obj.toLowerCase(), quien);
  if (op === 'temporal') return _admTemporal(ss, a, obj, quien);
  if (op === 'datos') return _admDatos(ss, a, obj, quien);   // v63   // v56: puesto temporal y vacaciones desde el panel
  if (['restablecer', 'desactivar', 'activar'].indexOf(op) < 0) return 'operación desconocida';
  var h = ss.getSheetByName(AS_HOJA_USR), v = h.getDataRange().getValues(), fila = 0;
  for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === obj.toUpperCase()) { fila = i + 1; break; } }
  if (!fila) return 'no existe el RPE ' + obj;
  var nom = String(v[fila - 1][1]);
  if (op === 'desactivar') {
    if (obj.toUpperCase() === String(a.rpe).toUpperCase()) return 'no puedes desactivarte a ti mismo';
    h.getRange(fila, 6).setValue(false);
  } else if (op === 'activar') {
    h.getRange(fila, 6).setValue(true);
  } else {
    h.getRange(fila, 8, 1, 6).setValues([['', '', '', '', new Date(), 'Restablecida por ' + quien + ' desde el panel: debe crear una nueva en la PC']]);
    _asAsegurarColLlave(h); h.getRange(fila, 19).setValue('');
  }
  _asBitacora('✔ ADMIN ' + op, a.rpe, nom + ' (' + obj + ') por ' + quien, true);
  return true;
}
function _eqRegistrar(ss, a, quien) {
  var id = String(a.id || '').toLowerCase().trim();
  if (!/^[0-9a-f]{12}$/.test(id)) return 'id de equipo inválido';
  var nombre = String(a.obj || '').trim().slice(0, 40) || 'Equipo';
  var h = _eqHoja(ss), v = h.getDataRange().getValues(), fila = 0, ahora = new Date().toISOString();
  for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toLowerCase() === id) { fila = i + 1; break; } }
  if (fila) h.getRange(fila, 1, 1, 5).setValues([[id, nombre, quien, ahora, true]]);
  else {
    h.appendRow([id, nombre, quien, ahora, true]);
    try { h.getRange(h.getLastRow(), 5).insertCheckboxes(); } catch (e) {}
  }
  _asBitacora('✔ Equipo registrado', a.rpe, nombre + ' (' + id + ') por ' + quien, true);
  return true;
}
function _eqQuitar(ss, a, id, quien) {
  var h = _eqHoja(ss), v = h.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() !== id) continue;
    h.getRange(i + 1, 5).setValue(false);
    _asBitacora('✔ ADMIN quitarEquipo', a.rpe, String(v[i][1]) + ' (' + id + ') por ' + quien, true);
    return true;
  }
  return 'no existe el equipo ' + id;
}

/* ---------- estado/panel.json (solo nombres, RPE y fechas; sin hashes, llaves ni firmas) ---------- */
function _panConstruirJson(ss, ahoraMs) {
  var ahora = new Date(ahoraMs || Date.now()), mes = _asF(ahora).slice(0, 7);
  var U = ss.getSheetByName(AS_HOJA_USR).getDataRange().getValues(), A = ss.getSheetByName(AS_HOJA).getDataRange().getValues();
  var EQ = _eqHoja(ss).getDataRange().getValues(), eqNom = {}, equipos = [];
  for (var e = 1; e < EQ.length; e++) {
    if (!EQ[e][0]) continue;
    var eid = String(EQ[e][0]).toLowerCase(); eqNom[eid] = String(EQ[e][1]);
    equipos.push({id: eid, nombre: String(EQ[e][1]), por: String(EQ[e][2]), fecha: _asFechaTxt(EQ[e][3]), activo: EQ[e][4] === true});
  }
  var ult = {};
  for (var k = 1; k < A.length; k++) {
    var r = String(A[k][5]).toUpperCase(), f = _asFechaTxt(A[k][0]), ts = String(A[k][12]);
    if (!r || !f) continue;
    var p = ult[r];
    if (!p || f > p.fecha || (f === p.fecha && ts > p.ts)) ult[r] = {fecha: f, turno: String(A[k][1]), equipo: A[k][15] ? (eqNom[String(A[k][15]).toLowerCase()] || 'otro equipo') : '', ts: ts};
  }
  var cm = {}, rz = {}, C = ss.getSheetByName(CB_HOJA);
  if (C) {
    var CV = C.getDataRange().getValues();
    for (var c = 1; c < CV.length; c++) {
      var rA = String(CV[c][CB_I['rpeA']]).toUpperCase(); if (!rA || !CV[c][CB_I['Id']]) continue;
      var cre = CV[c][CB_I['Creado']], t = cre instanceof Date ? cre.getTime() : Date.parse(cre);
      if (!isNaN(t) && _asF(new Date(t)).slice(0, 7) === mes) cm[rA] = (cm[rA] || 0) + 1;
      if (CV[c][CB_I['Estado']] === 'Rechazado') rz[rA] = (rz[rA] || 0) + 1;
    }
  }
  var usuarios = [];
  for (var i = 1; i < U.length; i++) {
    if (!U[i][0]) continue;
    var rpe = String(U[i][0]).toUpperCase(), u = ult[rpe];
    usuarios.push({rpe: rpe, nom: String(U[i][1]), pue: String(U[i][2]), rol: String(U[i][4] || 'operador'), activo: U[i][5] === true,
      conPass: !!U[i][9], fechaPass: U[i][9] ? _asFechaTxt(U[i][11]) : '',
      ultAsis: u ? {fecha: u.fecha, turno: u.turno, equipo: u.equipo} : null, cambiosMes: cm[rpe] || 0, rechazos: rz[rpe] || 0});
  }
  var B = ss.getSheetByName(AS_HOJA_BIT), bit = [];
  if (B) {
    var BV = B.getDataRange().getValues();
    for (var b = BV.length - 1; b >= 1 && bit.length < 30; b--) {
      var tipo = String(BV[b][1]);
      if (tipo.indexOf('✔') === 0 || tipo.indexOf('Aviso') === 0) continue;   // solo rechazos
      var d = BV[b][0];
      bit.push({fecha: d instanceof Date ? Utilities.formatDate(d, _asTz(), 'yyyy-MM-dd HH:mm') : String(d), tipo: tipo, rpe: String(BV[b][2]), detalle: String(BV[b][3]).slice(0, 200)});
    }
  }
  return {generado: ahora.toISOString(), usuarios: usuarios, equipos: equipos, bitacora: bit};
}
function publicarPanel() {
  var json = JSON.stringify(_panConstruirJson(SpreadsheetApp.openById(AS_SHEET_ID)), null, 1);
  return _asPublicarJson(AS_RUTA_PANEL, json, 'Panel de usuarios actualizado');
}

function _asHex(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }

/* ================= ROL ================= */
function _asTz() { return Session.getScriptTimeZone() || 'America/Monterrey'; }
function _asF(d) { return Utilities.formatDate(d, _asTz(), 'yyyy-MM-dd'); }
function _asMasDias(fecha, n) { var p = fecha.split('-'); return _asF(new Date(+p[0], +p[1] - 1, +p[2] + n, 12)); }
function _asEsperados(fecha, t) {
  var per = null;
  for (var i = 0; i < ROL_PERIODOS.length; i++) { if (fecha >= ROL_PERIODOS[i].desde) per = ROL_PERIODOS[i]; }
  if (!per) return null;
  var a = per.ancla.split('-'), b = fecha.split('-');
  var dias = Math.round((Date.UTC(+b[0], +b[1] - 1, +b[2]) - Date.UTC(+a[0], +a[1] - 1, +a[2])) / 86400000);
  var idx = ((dias % 20) + 20) % 20;
  for (var g in per.ciclo) { if (per.ciclo[g].charAt(idx) === String(t)) return {g: g, op: GRUPOS_ROL[g][0], ay: GRUPOS_ROL[g][1]}; }
  return null;
}
function _asNorm(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, ''); }

/* Entradas de un día (de la pestaña) */
function _asEntradasDia(fecha, datos) {
  return datos.filter(function (r) { return String(r[0]) === fecha; }).map(function (r) {
    var t = r[1] === 'Nocturno' ? 1 : r[1] === 'Matutino' ? 2 : 3;
    return {t: t, hr: String(r[3]), no: r[4], rpe: r[5], nom: r[6], pue: r[7], tipo: r[8], cubre: r[9], test: r[10], fir: r[14]};
  });
}
/* Análisis de un día: qué firmas hay, doble turno y faltantes */
/* v62: omisiones de registro digital marcadas por los supervisores: "fecha|RPE" = "OMISION <turno> <puesto>" */
/* v76: también FALTA / RETARDO / COBERTURA con turno y puesto ("FALTA 2 Operador"); las FALTA viejas sin turno se ubican por el rol */
/* v80: si la persona SÍ tiene registro real ese día (llegó tarde al sistema), se ignora su marca de OMISION/FALTA */
function _asSinRegistrados(coment, datos) {
  var out = {};
  Object.keys(coment || {}).forEach(function (k) {
    var m = k.split('|'), v = String(coment[k] || '');
    if (m.length === 2 && /^(OMISION|FALTA)/.test(v) && datos.some(function (r) { return String(r[0]) === m[0] && String(r[5]).toUpperCase() === m[1].toUpperCase(); })) return;
    out[k] = coment[k];
  });
  return out;
}
function _asOmisiones(fecha, coment) {
  var out = [];
  Object.keys(coment || {}).forEach(function (k) {
    var m = k.split('|'); if (m.length !== 2 || m[0] !== fecha) return;
    var txt = String(coment[k] || ''), v = /^(OMISION|FALTA|RETARDO|COBERTURA) ([123]) (Operador|Ayudante)$/.exec(txt);
    if (v) { out.push({tipo: v[1], t: +v[2], pue: v[3], rpe: m[1]}); return; }
    if (txt === 'FALTA') {
      var fx = AS_FIJOS.filter(function (x) { return x[0] === m[1]; })[0]; if (!fx) return;
      for (var t = 1; t <= 3; t++) { var e = _asEsperados(fecha, t); if (e && (_asNorm(e.op) === _asNorm(fx[1]) || _asNorm(e.ay) === _asNorm(fx[1]))) { out.push({tipo: 'FALTA', t: t, pue: fx[2], rpe: m[1]}); return; } }
    }
  });
  return out;
}
/* v87: true si en la fecha ya pasó la hora h (días anteriores: siempre) */
function _asYaHora(fecha, h) {
  var hoy = _asF(new Date());
  return fecha < hoy || (fecha === hoy && +Utilities.formatDate(new Date(), _asTz(), 'H') >= h);
}
/* v88: cambios económicos autorizados: quién viene (rpe) y por quién (nombre normalizado) en cada fecha y turno */
function _asCambiosAut() {
  var out = [];
  try {
    var h = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(CB_HOJA); if (!h) return out;
    var v = h.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (v[i][CB_I['Estado']] !== 'Autorizado') continue;
      var c = cbFilaACambio(v[i]);
      out.push({f: cbFechaCelda(c.D), t: +c.tA, rpe: String(c.rpeB).toUpperCase(), por: _asNorm(c.A)});   // en D, B trabaja el turno de A
      out.push({f: cbFechaCelda(c.E), t: +c.tB, rpe: String(c.rpeA).toUpperCase(), por: _asNorm(c.B)});   // en E, A trabaja el turno de B
    }
  } catch (e) { Logger.log('_asCambiosAut: ' + e); }
  return out;
}
/* v88: doble turno de UNA persona respaldado por un cambio autorizado (aunque su compañero sí haya firmado el turno).
   Nocturno: se quedó de la tarde del día anterior. Matutino: se quedó del nocturno. */
function _asDoblesPorCambio(fecha, ent, entAnt, cam) {
  var out = [];
  (cam || []).forEach(function (c) {
    if (c.f !== fecha || (c.t !== 1 && c.t !== 2)) return;
    if (c.t === 2 && !_asYaHora(fecha, 11)) return;
    var es = function (e) { return String(e.rpe).toUpperCase() === c.rpe; };
    if (ent.some(function (e) { return e.t === c.t && es(e); })) return;   // sí firmó ese turno
    var reg = (c.t === 1 ? entAnt.filter(function (e) { return e.t === 3 && es(e); }) : ent.filter(function (e) { return e.t === 1 && es(e); }))[0];
    if (!reg) return;
    var esp = _asEsperados(fecha, c.t);
    var pue = esp && _asNorm(esp.op) === c.por ? 'Operador' : esp && _asNorm(esp.ay) === c.por ? 'Ayudante' : reg.pue;
    if (ent.some(function (e) { return e.t === c.t && e.pue === pue; })) return;   // el puesto ya tiene firma
    out.push({t: c.t, pue: pue, por: c.por, reg: reg});
  });
  return out;
}
/* v66: el turno 1 del día X es la noche que TERMINA el día X (23:00 del día anterior a 07:00). entAnt = registros del día anterior:
   si nadie registró el nocturno, lo dobla la pareja de la tarde del día anterior. */
function _asAnalizar(fecha, ent, om, entAnt, cam) {
  entAnt = entAnt || [];
  var doblaC = _asDoblesPorCambio(fecha, ent, entAnt, cam || _asCambiosAut());   // v88
  om = om || [];
  var doblaReal = !ent.some(function (e) { return e.t === 1; });   // v76: el doble turno se decide con registros reales (no con omisiones)
  var ent0 = ent, doblaM = !ent.some(function (e) { return e.t === 2; }) && !om.some(function (o) { return +o.t === 2 && (!o.tipo || o.tipo === 'OMISION'); }) && ent.some(function (e) { return e.t === 1; }) && _asYaHora(fecha, 11);   // v87: nocturno que se queda al matutino
  ent = ent.concat(om.filter(function (o) { return !o.tipo || o.tipo === 'OMISION'; }).map(function (o) { return {t: o.t, pue: o.pue, rpe: o.rpe, omision: true}; }));   // v62: la omisión cuenta como presente
  var just = om.filter(function (o) { return o.tipo === 'FALTA' || o.tipo === 'COBERTURA'; });   // v76: sin firma pero justificado por el supervisor
  var dobla = doblaReal;
  var faltan = [], firmas = 0, justif = [];
  [1, 2, 3].forEach(function (t) {
    var esp = _asEsperados(fecha, t);
    ['Operador', 'Ayudante'].forEach(function (p) {
      var hay = ent.filter(function (e) { return e.t === t && e.pue === p; }).length;
      if (!hay && t === 1 && dobla) hay = entAnt.filter(function (e) { return e.t === 3 && e.pue === p; }).length;
      if (!hay && t === 2 && doblaM) hay = ent0.filter(function (e) { return e.t === 1 && e.pue === p; }).length;   // v87
      if (!hay) hay = doblaC.filter(function (x) { return x.t === t && x.pue === p; }).length;   // v88
      var jj = just.filter(function (o) { return o.t === t && o.pue === p; });
      if (hay) firmas++;
      else if (jj.length) justif.push(AS_TURNOS[t][0] + ' — ' + p + ': ' + jj.map(function (o) { return (o.tipo === 'FALTA' ? 'falta' : 'cobertura') + ' de ' + _asNomFijo(o.rpe); }).join(', '));
      else faltan.push(AS_TURNOS[t][0] + ' — ' + p + (esp ? ' (le tocaba a ' + (p === 'Operador' ? esp.op : esp.ay) + ')' : ''));
    });
  });
  return {dobla: dobla, doblaM: doblaM, doblaC: doblaC, faltan: faltan, firmas: firmas, entAnt: entAnt, just: justif.length, justif: justif};
}

function _asNomCualquiera(rpe) {   // v79: fijos o personal de cobertura (hoja Usuarios)
  var fx = AS_FIJOS.filter(function (x) { return x[0] === String(rpe).toUpperCase(); })[0];
  return fx ? fx[1] : _admNombre(SpreadsheetApp.openById(AS_SHEET_ID), String(rpe).toUpperCase());
}
function _asNomFijo(rpe) { var fx = AS_FIJOS.filter(function (x) { return x[0] === String(rpe).toUpperCase(); })[0]; return fx ? fx[1] : String(rpe); }

/* ================= DIARIO 9:00 ================= */
function revisarAsistenciaDiaria() {
  procesarAsistencia();
  try { publicarListas(); } catch (e) { Logger.log('publicarListas: ' + e); }
  PropertiesService.getScriptProperties().setProperty('asRevisar', _asMasDias(_asF(new Date()), -1));   // v82
  _asRevisarPendiente();
}
/* v82: la lista del día anterior se revisa a las 9:00 y cada vez que llegan correos. Si a las 12:00 no ha llegado, se avisa;
   si llega después del aviso, se manda «ya llegó». El análisis de firmas faltantes se hace cuando la lista llega. */
function _asRevisarPendiente() {
  var pr = PropertiesService.getScriptProperties(), d = pr.getProperty('asRevisar'); if (!d) return;
  var datos = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA).getDataRange().getValues();
  var ent = _asEntradasDia(d, datos), avisado = pr.getProperty('asAvisado') === d;
  if (!ent.length) {
    if (!avisado && +Utilities.formatDate(new Date(), _asTz(), 'H') >= 12) {
      MailApp.sendEmail(AS_CORREO, '⚠ ASISTENCIA HUI: no llegó la lista del ' + d,
        'A las 12:00 todavía no llega la lista de asistencia del ' + d + '.\n\nPuede ser que la PC de operadores esté apagada, sin internet o con la página cerrada. La lista se envía sola en cuanto la página se abra con internet; te llegará un correo de «ya llegó» cuando eso pase.');
      pr.setProperty('asAvisado', d);
    }
    return;
  }
  pr.deleteProperty('asRevisar'); pr.deleteProperty('asAvisado');
  var a = _asAnalizar(d, ent, [], _asEntradasDia(_asMasDias(d, -1), datos));
  if (avisado) MailApp.sendEmail(AS_CORREO, '✔ ASISTENCIA HUI: ya llegó la lista del ' + d,
    'Ya llegó la lista de asistencia del ' + d + ' (' + ent.length + ' registro(s), ' + a.firmas + ' de 6 firmas).' + (a.faltan.length ? '\n\nFaltan:\n- ' + a.faltan.join('\n- ') : ''));
  else if (a.faltan.length) {
    MailApp.sendEmail(AS_CORREO, '⚠ ASISTENCIA HUI ' + d + ': faltan ' + a.faltan.length + ' firma(s)',
      'Lista de asistencia del ' + d + ': ' + a.firmas + ' de 6 firmas.\n\nFaltan:\n- ' + a.faltan.join('\n- ') +
      (a.dobla ? '\n\nNadie registró el turno nocturno: se tomó como DOBLE TURNO de la pareja de la tarde del día anterior.' : '') +
      (a.doblaM ? '\n\nNadie registró el turno matutino: se tomó como DOBLE TURNO de la pareja del nocturno.' : ''));
  }
}

/* ================= LUNES 7:30: PDF de la semana ================= */
function correoSemanalAsistencia() {
  procesarAsistencia();
  var hoy = _asF(new Date()), p = hoy.split('-'), d = new Date(+p[0], +p[1] - 1, +p[2], 12);
  var dow = d.getDay(), lunesEsta = _asMasDias(hoy, dow === 0 ? -6 : 1 - dow), lunes = _asMasDias(lunesEsta, -7);
  enviarListaSemana(lunes);
}
/* También se puede correr a mano: enviarListaSemana('2026-11-30') */
function _asArmarSemana(lunes, ext) {
  var datos = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA).getDataRange().getValues();
  if (ext && ext.coment) { var ex2 = {}; Object.keys(ext).forEach(function (k) { ex2[k] = ext[k]; }); ex2.coment = _asSinRegistrados(ext.coment, datos); ext = ex2; }   // v80
  var dias = [], resumen = [], folios = {};
  try { folios = cbMapaFolios(); } catch (e) { Logger.log('cbMapaFolios: ' + e); }   // Cambios.gs (Fase 2C)
  for (var i = 0; i < 7; i++) {
    var f = _asMasDias(lunes, i), ent = _asEntradasDia(f, datos), a = _asAnalizar(f, ent, _asOmisiones(f, ext && ext.coment), _asEntradasDia(_asMasDias(f, -1), datos));
    dias.push(_asHtmlDia(f, ent, a, folios, ext));
    resumen.push(f + ': ' + a.firmas + '/6 firmas' + (a.faltan.length ? ' — faltan: ' + a.faltan.join('; ') : ''));
  }
  var html = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial;font-size:9pt;margin:0} .pag{page-break-after:always;padding:4px 14px} .pag:last-child{page-break-after:auto}' +
    'table{border-collapse:collapse;width:100%} td,th{border:1px solid #000;padding:2px 4px;vertical-align:middle}' +
    'th{font-size:8pt} .enc{text-align:center;font-style:italic} .tit{font-weight:bold;font-style:italic;font-size:12pt}' +
    '.nom{font-size:7.5pt;width:34%} .cob{font-size:8pt;height:42px} img{height:46px;max-width:100%} @page{margin:8mm}' +
    '</style></head><body>' + dias.join('') + '</body></html>';
  return {html: html, resumen: resumen};
}
function enviarListaSemana(lunes) {
  var arm = _asArmarSemana(lunes), html = arm.html, resumen = arm.resumen;
  var fin = _asMasDias(lunes, 6), estad = '';
  try { estad = cbTextoEstadistica(); } catch (e) { Logger.log('cbTextoEstadistica: ' + e); }   // Cambios.gs (Fase 2C)
  var pdf = Utilities.newBlob(html, 'text/html', 'lista.html').getAs('application/pdf')
    .setName('Lista de asistencia HUI ' + lunes + ' a ' + fin + '.pdf');
  MailApp.sendEmail({
    to: AS_CORREO,
    subject: 'Lista de asistencia HUI — semana del ' + lunes + ' al ' + fin,
    body: 'Lista de asistencia de la S.E. Huinalá, semana del ' + lunes + ' al ' + fin + '.\n\n' + resumen.join('\n') + estad +
          '\n\nLas casillas REVISÓ y VoBo quedan para firma (más adelante se firmarán en la plataforma).',
    attachments: [pdf]
  });
}
function _asPA(rpe) {   // v76: firmó otro supervisor por ausencia
  var n = {'9MCVM': 'ING ALEJANDRO I NAVARRO MONTES', '9EW1G': 'ING VICTOR RENDON LIRA'}[rpe];
  return rpe ? '<span style="font-size:7.5pt">P.A. ' + (n || rpe) + '</span><br>' : '';
}
function _asHtmlDia(fecha, ent, a, folios, ext) {
  folios = folios || {}; ext = ext || {};
  var p = fecha.split('-'), d = new Date(+p[0], +p[1] - 1, +p[2], 12);
  var dia = Utilities.formatDate(d, _asTz(), 'EEEE, d \'de\' MMMM \'de\' yyyy');
  var nombresDia = {Monday: 'lunes', Tuesday: 'martes', Wednesday: 'miércoles', Thursday: 'jueves', Friday: 'viernes', Saturday: 'sábado', Sunday: 'domingo',
    January: 'enero', February: 'febrero', March: 'marzo', April: 'abril', May: 'mayo', June: 'junio', July: 'julio', August: 'agosto',
    September: 'septiembre', October: 'octubre', November: 'noviembre', December: 'diciembre'};
  dia = dia.replace(/[A-Z][a-z]+/g, function (w) { return nombresDia[w] || w; });
  var usados = {}, filas = '';
  function marcaTxt(rpe) { return String((ext.coment || {})[fecha + '|' + String(rpe || '').toUpperCase()] || ''); }
  function marca(rpe) { var m = marcaTxt(rpe); return m.indexOf('OMISION') === 0 ? 'OMISION' : m.indexOf('FALTA') === 0 ? 'FALTA' : m.indexOf('RETARDO') === 0 ? 'RETARDO' : m.indexOf('COBERTURA') === 0 ? 'COBERTURA' : ''; }   // v58 / v62 / v76
  var marcasL = _asOmisiones(fecha, ext.coment);   // v76
  function turnoRol(nomFijo) { for (var t = 1; t <= 3; t++) { var e = _asEsperados(fecha, t); if (e && (_asNorm(e.op) === _asNorm(nomFijo) || _asNorm(e.ay) === _asNorm(nomFijo))) return t; } return 0; }
  function omOtro(f) {   // v79: omisión marcada a otra persona en el turno y puesto que le tocaban a f
    var t = turnoRol(f[1]); if (!t) return null;
    return marcasL.filter(function (o) { return o.tipo === 'OMISION' && o.rpe !== f[0] && o.t === t && o.pue === f[2] && !AS_FIJOS.some(function (x) { return x[0] === o.rpe && turnoRol(x[1]) === t; }); })[0] || null;
  }
  function celdaOmision(rpe) {   // v62: vino a trabajar pero no registró en la plataforma
    var tt = AS_TURNOS[+marcaTxt(rpe).split(' ')[1]] || ['', '', ''];
    return '<td style="text-align:center">' + tt[1] + '</td><td style="text-align:center;color:#c00;font-weight:bold;font-size:7.5pt">OMISIÓN DE REGISTRO DIGITAL</td><td style="text-align:center">' + tt[2] + '</td><td></td>';
  }
  function celda(e, t, rpeF) {
    if (!e && marca(rpeF) === 'OMISION') return celdaOmision(rpeF);
    if (!e) return marca(rpeF) === 'FALTA' ? '<td></td><td style="text-align:center;color:#c00;font-weight:bold">FALTA</td><td></td><td></td>' : '<td></td><td></td><td></td><td></td>';
    if (marca(e.rpe) === 'FALTA') return '<td></td><td style="text-align:center;color:#c00;font-weight:bold">FALTA</td><td></td><td></td>';
    var tt = AS_TURNOS[t];
    var firma = (e.fir ? '<img src="' + e.fir + '">' : '') + (marca(e.rpe) === 'RETARDO' ? '<br><b style="color:#c00;font-size:7.5pt">RETARDO</b>' : '');
    return '<td style="text-align:center">' + tt[1] + '</td><td style="text-align:center">' + firma + '</td>' +   // hora de inicio del turno, no la del registro
           '<td style="text-align:center">' + tt[2] + '</td><td style="text-align:center">' + (e.fir ? '<img src="' + e.fir + '">' : '') + '</td>';   // v79: también en la salida
  }
  AS_FIJOS.forEach(function (f) {
    var nf = _asNorm(f[1]);
    var propia = ent.filter(function (e) { return _asNorm(e.nom) === nf && !e.cubre; })[0];
    if (propia) usados[ent.indexOf(propia)] = 1;
    var cub = ent.filter(function (e) { return _asNorm(e.cubre) === nf; })[0];
    if (cub) usados[ent.indexOf(cub)] = 1;
    var pue = f[2] === 'Operador' ? 'OPERADOR DE SUBESTACIONES 400 KV' : 'AYUDANTE OPERADOR DE SUB 400 KV';
    filas += '<tr><td class="nom"><b>' + pue + '</b><br>' + f[1].toUpperCase() + ' ' + f[0] + (f[3] ? ' PLAZA (' + f[3] + ')' : '') + '</td>' +
             celda(propia, propia && propia.t, f[0]) + '<td></td></tr>';
    var txtCob = '', celdaCob = '<td></td><td></td><td></td><td></td>';
    var folio = folios[fecha + '|' + nf] || '';   // folio del cambio económico (día D o E) de la persona cubierta
    var faltaF = marcasL.filter(function (o) { return o.tipo === 'FALTA' && o.rpe === f[0]; })[0];
    var cobM = false && faltaF ? marcasL.filter(function (o) { return o.tipo === 'COBERTURA' && o.t === faltaF.t && o.pue === faltaF.pue; })[0] : null;
    var dc = (a.doblaC || []).filter(function (x) { return x.por === nf; })[0];   // v88
    var conDc = function (t, p) { return (a.doblaC || []).some(function (x) { return x.t === t && x.pue === p; }); };
    if (cub) { txtCob = cub.nom; celdaCob = celda(cub, cub.t); }
    else if (omOtro(f)) {   // v79: omisión de registro de quien lo cubrió (p. ej. personal de cobertura)
      var oo = omOtro(f); txtCob = _asNomCualquiera(oo.rpe); celdaCob = celdaOmision(oo.rpe);
    }
    else if (cobM) {   // v76: cobertura marcada por el supervisor (se quedó el del turno anterior u otro)
      var tc = AS_TURNOS[cobM.t], fe = ent.concat(a.entAnt || []).filter(function (e) { return String(e.rpe).toUpperCase() === cobM.rpe && e.fir; })[0];
      txtCob = _asNomFijo(cobM.rpe) + ' (COBERTURA)';
      celdaCob = '<td style="text-align:center">' + tc[1] + '</td><td style="text-align:center">' + (fe ? '<img src="' + fe.fir + '">' : '') + '</td><td style="text-align:center">' + tc[2] + '</td><td></td>';
    }
    else if (dc) {   // v88: se quedó del turno anterior por un cambio autorizado
      var td = AS_TURNOS[dc.t], fd = dc.reg.fir ? '<img src="' + dc.reg.fir + '">' : '';
      txtCob = dc.reg.nom + (dc.t === 2 ? ' (DOBLE TURNO)' : '');
      celdaCob = '<td style="text-align:center">' + td[1] + '</td><td style="text-align:center">' + fd + '</td><td style="text-align:center">' + td[2] + '</td><td style="text-align:center">' + fd + '</td>';
    }
    else if (a.doblaM && !conDc(2, f[2])) {   // v87: matutino sin registro: la pareja del nocturno se queda (07:00 a 15:00)
      var esp2 = _asEsperados(fecha, 2);
      if (esp2 && (_asNorm(esp2.op) === nf || _asNorm(esp2.ay) === nf)) {
        var vm = ent.filter(function (e) { return e.t === 1 && e.pue === f[2]; })[0];
        if (vm) { txtCob = vm.nom + ' (DOBLE TURNO)'; celdaCob = '<td style="text-align:center">07:00</td><td style="text-align:center">' + (vm.fir ? '<img src="' + vm.fir + '">' : '') + '</td><td style="text-align:center">15:00</td><td style="text-align:center">' + (vm.fir ? '<img src="' + vm.fir + '">' : '') + '</td>'; }
      }
    }
    else if (a.dobla && !conDc(1, f[2])) {
      // nocturno sin registro: la pareja de la tarde dobla turno
      var esp1 = _asEsperados(fecha, 1);
      if (esp1 && (_asNorm(esp1.op) === nf || _asNorm(esp1.ay) === nf)) {
        var v = (a.entAnt || []).filter(function (e) { return e.t === 3 && e.pue === f[2]; })[0];   // v66: tarde del día anterior
        if (v) { txtCob = v.nom; celdaCob = '<td style="text-align:center">23:00</td><td style="text-align:center">' + (v.fir ? '<img src="' + v.fir + '">' : '') + '</td><td style="text-align:center">07:00</td><td style="text-align:center">' + (v.fir ? '<img src="' + v.fir + '">' : '') + '</td>'; }   // dobla turno: su firma también aquí
      }
    }
    filas += '<tr><td class="cob">' + txtCob + '</td>' + celdaCob + '<td style="text-align:center">' + (cub || (dc && txtCob === dc.reg.nom + (dc.t === 2 ? ' (DOBLE TURNO)' : '')) ? folio : '') + '</td></tr>';
  });
  var extra = ent.filter(function (e, i) { return !usados[i]; }).map(function (e) { return e.nom + ' (' + AS_TURNOS[e.t][0] + ' ' + e.hr + ')'; });
  var obs = [];
  if (a.faltan.length) obs.push('Faltan firmas: ' + a.faltan.join('; ') + '.');
  if (extra.length) obs.push('Otros registros: ' + extra.join('; ') + '.');
  var marcasDia = Object.keys(ext.coment || {}).filter(function (k) { return k.indexOf(fecha + '|') === 0; }).map(function (k) {   // v58
    var r = k.split('|')[1], fx = AS_FIJOS.filter(function (x) { return x[0] === r; })[0];
    var vv = String(ext.coment[k]);
    var tn = AS_TURNOS[+vv.split(' ')[1]], tt = tn ? ' (' + tn[0] + ')' : '';
    if (vv.indexOf('OMISION') === 0) {   // v62 / v79: a quién cubría
      var oq = marcasL.filter(function (o) { return o.rpe === r && o.tipo === 'OMISION'; })[0];
      var cubreA = oq ? AS_FIJOS.filter(function (x) { return x[0] !== r && x[2] === oq.pue && turnoRol(x[1]) === oq.t; })[0] : null;
      return 'Omisión de registro digital' + tt + ': ' + _asNomCualquiera(r) + (cubreA && (!fx || turnoRol(fx[1]) !== oq.t) ? ', cubre a ' + cubreA[1] : '');
    }
    if (vv.indexOf('COBERTURA') === 0 || vv.indexOf('FALTA') === 0) return '';   // v77: la falta y la cobertura solo se marcan en su renglón, sin texto en observaciones
    return 'Retardo' + tt + ': ' + (fx ? fx[1] : r);
  });
  marcasDia = marcasDia.filter(function (x) { return x; });
  if (marcasDia.length) obs.push(marcasDia.join('; ') + '.');
  if (ext.coment && ext.coment[fecha]) obs.push(cbEsc(ext.coment[fecha]));   // 3B: comentarios de los supervisores, después de las observaciones automáticas
  var imgF = function (x) { return x ? '<div style="height:95px"><img src="' + x + '" style="height:135px;max-width:420px;display:block;margin:0 auto -40px auto;position:relative"></div>' : ''; };   // v79: firma de supervisor más grande
  return '<div class="pag"><table><tr><td class="enc" style="text-align:center;padding:6px"><img src="' + AS_LOGO_CFE + '" style="height:44px;width:auto"></td><td colspan="5" class="enc"><b>COMISION FEDERAL DE ELECTRICIDAD</b><br>GERENCIA REGIONAL DE TRANSMISION NORESTE<br>' +
    'ZONA DE TRANSMISION MONTERREY ORIENTE<br>LISTA DE ASISTENCIA DE SUBESTACION HUINALA</td></tr>' +
    '<tr><td colspan="6" style="text-align:center;font-size:13pt">' + dia + '</td></tr>' +
    '<tr><th></th><th>HORA</th><th>FIRMA DE ENTRADA</th><th>HORA</th><th>FIRMA DE SALIDA</th><th>Folio de C/E</th></tr>' + filas +
    '<tr><td colspan="6" style="font-size:7.5pt;font-style:italic"><b>OPERADOR Y/O AYUDANTE QUE NO FIRME SU ENTRADA Y SALIDA, EN LA HOJA DE ASISTENCIA Y RELATORIO SERA FALTA.</b></td></tr>' +
    '<tr><td colspan="6" style="height:40px;vertical-align:top"><b>OBSERVACIONES:</b> ' + obs.join(' ') + '</td></tr></table>' +
    '<table style="margin-top:6px"><tr><td style="border:none;text-align:center;width:50%">' + imgF(ext.reviso) + '______________________________<br>' + _asPA(ext.revisoPA) + '<b><i>ING ALEJANDRO I NAVARRO MONTES</i></b><br>REVISO</td>' +
    '<td style="border:none;text-align:center">' + imgF(ext.vobo) + '______________________________<br>' + _asPA(ext.voboPA) + '<b><i>ING VICTOR RENDON LIRA</i></b><br>VoBo</td></tr></table></div>';
}

/* ============================================================================
 * 3B — LISTA SEMANAL FIRMADA POR LOS SUPERVISORES (REVISÓ = 9MCVM, VoBo = 9EW1G)
 * Marcador LIST64, asunto LISTA_HUI. Se procesa dentro de procesarAsistencia.
 * El PDF se genera y se envía SOLO cuando están las dos firmas.
 * ============================================================================ */
function _lisHoja(ss) {
  var h = ss.getSheetByName(AS_HOJA_LIS);
  if (!h) {
    h = ss.insertSheet(AS_HOJA_LIS); h.appendRow(AS_COLS_LIS); h.setFrozenRows(1);
    ['A:A', 'F:F', 'H:H'].forEach(function (r) { h.getRange(r).setNumberFormat('@'); });
  }
  return h;
}
function _lisRol(rpe) {   // boleta SUPERVISOR = REVISÓ, AUTORIZA = VoBo
  var sup = cbSupervisor(rpe);
  return sup ? (sup[2] === 'SUPERVISOR' ? 'REVISO' : 'VOBO') : '';
}
function _lisLunesOk(l) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(l || ''));
  return !!m && new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay() === 1;
}
function _lisL(x) { return x instanceof Date ? _asF(x) : String(x || ''); }   // v76: la hoja a veces convierte el lunes en fecha
function _lisJson(x) { try { var o = JSON.parse(String(x || '{}')); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } }
/* Une los comentarios de los dos supervisores por día: sin repetir (si uno contiene al otro queda el más largo) */
function _lisMezclar(c1, c2) {
  var out = {};
  [c1 || {}, c2 || {}].forEach(function (c) {
    Object.keys(c).forEach(function (d) {
      var t = String(c[d] || '').trim(); if (!t) return;
      var p = out[d];
      if (!p) out[d] = t;
      else if (p.indexOf(t) >= 0) return;
      else if (t.indexOf(p) >= 0) out[d] = t;
      else out[d] = p + ' / ' + t;
    });
  });
  return out;
}
/* Aplica las firmas recibidas y envía las semanas completas. Devuelve true si cambió algo */
function _lisProcesar(ss, acciones) {
  var h = _lisHoja(ss), hubo = false, avisos = [];
  acciones.sort(function (x, y) { return String(x.ts || '').localeCompare(String(y.ts || '')); });
  var usr = acciones.length ? ss.getSheetByName(AS_HOJA_USR).getDataRange().getValues() : null;
  acciones.forEach(function (a) {
    try {
      var r = _lisFirmar(h, a, usr);
      if (r === true) hubo = true; else if (r) avisos.push((a.lunes || '?') + ' ' + (a.rpe || '?') + ': ' + r);
    } catch (e) { avisos.push((a.lunes || '?') + ': error ' + e); }
  });
  if (avisos.length) MailApp.sendEmail(AS_CORREO, 'LISTAS HUI: se descartaron ' + avisos.length + ' firma(s)', 'No se aplicaron:\n\n- ' + avisos.join('\n- '));
  if (_lisEnviarPendientes(ss, h)) hubo = true;
  return hubo;
}
/* true si se guardó; texto si se descartó */
function _lisFirmar(h, a, usr) {
  if (a.accion !== 'firmarLista') return 'acción desconocida';
  var rol = _lisRol(a.rpe), sup = cbSupervisor(a.rpe);
  if (!rol) return 'quien firma no es supervisor de la lista';
  if (!_supVerificar(a, usr)) return 'firma RECHAZADA por el servidor (llave/prueba)';
  if (!_lisLunesOk(a.lunes)) return 'la semana no empieza en lunes';
  if (String(a.firma || '').indexOf('data:image/png;base64,') !== 0) return 'falta la firma';
  var ts = Date.parse(a.ts);
  if (isNaN(ts)) return 'fecha de firma inválida';
  var v = h.getDataRange().getValues(), fila = 0;
  for (var i = 1; i < v.length; i++) {
    if (_lisL(v[i][0]) !== a.lunes) continue;
    if (v[i][7]) return 'la semana ya se envió (bloqueada)';
    if (String(v[i][1]) === rol) fila = i + 1;
  }
  if (fila && Date.parse(String(v[fila - 1][5])) >= ts) return 'firma anterior a la ya guardada (se ignora)';
  var validas = {}; for (var k = 0; k < 7; k++) validas[_asMasDias(a.lunes, k)] = 1;
  var com = {};
  Object.keys(a.coment || {}).forEach(function (d) {
    var t = String((a.coment || {})[d] || '').trim().slice(0, 300);
    var m = d.split('|');   // v58: "fecha|RPE" = FALTA / RETARDO
    if (m.length === 2) { if (validas[m[0]] && /^[A-Z0-9]{4,8}$/.test(m[1]) && (t === 'FALTA' || t === 'RETARDO' || /^(OMISION|FALTA|RETARDO|COBERTURA) [123] (Operador|Ayudante)$/.test(t))) com[d] = t; return; }   // v62: omisión digital
    if (validas[d] && t) com[d] = t;
  });
  var row = [a.lunes, rol, sup[1], String(a.rpe).toUpperCase(), a.firma, a.ts, JSON.stringify(com), ''];
  if (fila) h.getRange(fila, 1, 1, row.length).setValues([row]); else h.appendRow(row);
  if (a.op === 'PA') {   // v76: firma también la casilla del otro supervisor (por ausencia), si él no ha firmado
    var otro = rol === 'REVISO' ? 'VOBO' : 'REVISO', ya = false;
    for (var j = 1; j < v.length; j++) { if (_lisL(v[j][0]) === a.lunes && String(v[j][1]) === otro) ya = true; }
    if (!ya) h.appendRow([a.lunes, otro, sup[1] + ' (P.A.)', String(a.rpe).toUpperCase(), a.firma, a.ts, JSON.stringify(com), '']);
  }
  return true;
}
/* Semanas con REVISO y VOBO que aún no se han enviado: PDF + Drive + correo */
function _lisEnviarPendientes(ss, h) {
  var v = h.getDataRange().getValues(), por = {}, hubo = false;
  for (var i = 1; i < v.length; i++) {
    var l = _lisL(v[i][0]); if (!l) continue;
    por[l] = por[l] || {};
    por[l][String(v[i][1])] = {fila: i + 1, firma: String(v[i][4]), coment: _lisJson(v[i][6]), enviada: v[i][7], rpe: String(v[i][3]).toUpperCase()};
  }
  Object.keys(por).sort().forEach(function (l) {
    var w = por[l];
    if (!w.REVISO || !w.VOBO || w.REVISO.enviada || w.VOBO.enviada) return;
    try { _lisEnviar(h, l, w); hubo = true; } catch (e) { Logger.log('Lista ' + l + ': ' + e); }
  });
  return hubo;
}
function _lisEnviar(h, lunes, w) {
  var arm = _asArmarSemana(lunes, {reviso: w.REVISO.firma, vobo: w.VOBO.firma, coment: _lisMezclar(w.REVISO.coment, w.VOBO.coment),
    revisoPA: w.REVISO.rpe && w.REVISO.rpe !== '9MCVM' ? w.REVISO.rpe : '', voboPA: w.VOBO.rpe && w.VOBO.rpe !== '9EW1G' ? w.VOBO.rpe : ''});   // v76
  var fin = _asMasDias(lunes, 6), p = lunes.split('-');
  var pdf = Utilities.newBlob(arm.html, 'text/html', 'lista.html').getAs('application/pdf')
    .setName('Lista de asistencia HUI firmada ' + lunes + ' a ' + fin + '.pdf');
  var raiz = DriveApp.getFolderById(CB_CARPETA_PDFS);   // Cambios.gs: misma carpeta raíz
  var url = cbSubcarpeta(cbSubcarpeta(cbSubcarpeta(raiz, AS_CARPETA_LISTAS), p[0]), p[1] + ' - ' + CB_MESES[+p[1] - 1]).createFile(pdf).getUrl();
  MailApp.sendEmail({
    to: AS_CORREO,
    subject: 'Lista de asistencia HUI firmada — semana del ' + lunes + ' al ' + fin,
    body: 'Lista de asistencia de la S.E. Huinalá, semana del ' + lunes + ' al ' + fin + ', firmada por los dos supervisores.\n\n' +
          arm.resumen.join('\n') + '\n\nQueda en Drive: ' + AS_CARPETA_LISTAS + ' / año / mes.\n' + url,
    attachments: [pdf]
  });
  var marca = new Date().toISOString();
  h.getRange(w.REVISO.fila, 8).setValue(marca); h.getRange(w.VOBO.fila, 8).setValue(marca);
  w.REVISO.enviada = w.VOBO.enviada = marca;
}

/* ---------- estado/listas.json: últimas 12 semanas, SIN firmas ---------- */
function _lisConstruirJson(ss, ahoraMs) {
  var datos = ss.getSheetByName(AS_HOJA).getDataRange().getValues(), L = _lisHoja(ss).getDataRange().getValues();
  var hoy = _asF(new Date(ahoraMs || Date.now())), p = hoy.split('-'), dow = new Date(+p[0], +p[1] - 1, +p[2], 12).getDay();
  var lunesEsta = _asMasDias(hoy, dow === 0 ? -6 : 1 - dow), semanas = [];
  for (var k = 0; k < 12; k++) {
    var lunes = _asMasDias(lunesEsta, -7 * k), dias = [], rows = {};
    for (var j = 1; j < L.length; j++) { if (_lisL(L[j][0]) === lunes) rows[String(L[j][1])] = L[j]; }
    var comW = _lisMezclar(rows.REVISO ? _lisJson(rows.REVISO[6]) : {}, rows.VOBO ? _lisJson(rows.VOBO[6]) : {});   // v62
    comW = _asSinRegistrados(comW, datos);   // v80
    for (var d = 0; d < 7; d++) {
      var f = _asMasDias(lunes, d);
      if (f > hoy) { dias.push({fecha: f, firmas: 0, faltan: [], futuro: true}); continue; }
      var entD = _asEntradasDia(f, datos), an = _asAnalizar(f, entD, _asOmisiones(f, comW), _asEntradasDia(_asMasDias(f, -1), datos));
      dias.push({fecha: f, firmas: an.firmas, faltan: an.faltan, just: an.just, justif: an.justif,   // v76   // v59: quién ya registró (sin firmas ni horas) para verlo en cualquier equipo
        reg: entD.map(function (e) { return {t: e.t, pue: e.pue, rpe: String(e.rpe), nom: String(e.nom), cubre: String(e.cubre || ''), tipo: String(e.tipo || '')}; })});
    }
    var q = function (r) { return r ? {nom: String(r[2]), ts: String(r[5])} : null; };
    var R = rows.REVISO, V = rows.VOBO;
    semanas.push({lunes: lunes, dias: dias, reviso: q(R), vobo: q(V),
      coment: _lisMezclar(R ? _lisJson(R[6]) : {}, V ? _lisJson(V[6]) : {}), enviada: !!((R && R[7]) || (V && V[7]))});
  }
  return {generado: new Date(ahoraMs || Date.now()).toISOString(), semanas: semanas};
}
function publicarListas() {
  var json = JSON.stringify(_lisConstruirJson(SpreadsheetApp.openById(AS_SHEET_ID)), null, 1);
  return _asPublicarJson(AS_RUTA_LISTAS, json, 'Listas de asistencia actualizadas');
}
function _asPublicarJson(ruta, json, mensaje) {
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('Falta GITHUB_TOKEN en Propiedades del script.');
  var url = 'https://api.github.com/repos/' + AS_REPO + '/contents/' + ruta;
  var cab = {Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json'};
  var r = UrlFetchApp.fetch(url, {headers: cab, muteHttpExceptions: true}), sha = null;
  if (r.getResponseCode() === 200) {
    var actual = JSON.parse(r.getContentText());
    sha = actual.sha;
    var previo = _asDecodificar(String(actual.content).replace(/\s/g, ''));
    if (previo.replace(/"generado": ?"[^"]*"/, '') === json.replace(/"generado": ?"[^"]*"/, '')) return false;   // sin cambios
  }
  var cuerpo = {message: mensaje, content: Utilities.base64Encode(json, Utilities.Charset.UTF_8)};
  if (sha) cuerpo.sha = sha;
  var w = UrlFetchApp.fetch(url, {method: 'put', headers: cab, contentType: 'application/json', payload: JSON.stringify(cuerpo), muteHttpExceptions: true});
  if (w.getResponseCode() >= 300) throw new Error('GitHub respondió ' + w.getResponseCode() + ': ' + w.getContentText().slice(0, 200));
  UrlFetchApp.fetch('https://purge.jsdelivr.net/gh/' + AS_REPO + '@main/' + ruta, {muteHttpExceptions: true});
  return true;
}

/* ---------- Vista previa de la lista (NO envía correo ni marca nada) ----------
 * vistaPreviaLista()             -> semana actual (desde el lunes)
 * vistaPreviaLista('2026-11-30') -> la semana de ese lunes
 * Usa las firmas de supervisor que ya existan en la hoja Listas. Guarda el PDF en
 * Drive: LISTAS DE ASISTENCIA / VISTA PREVIA (reemplaza el de la misma semana).
 * vistasPreviasDiarias(): semana actual y anterior; borra las vistas previas de otras semanas.
 * instalarVistaPrevia(): ejecutar UNA vez; crea el trigger diario (8:00).
 * La PC de Alejandro copia esa carpeta a OneDrive CFE (OPERADORES HUI\LISTAS DE ASISTENCIA). */
function _vpCarpeta() {
  return cbSubcarpeta(cbSubcarpeta(DriveApp.getFolderById(CB_CARPETA_PDFS), AS_CARPETA_LISTAS), 'VISTA PREVIA');
}
function _vpNombre(lunes) { return 'VISTA PREVIA Lista HUI ' + lunes + ' a ' + _asMasDias(lunes, 6) + '.pdf'; }
function _vpLunes(semanasAtras) {
  var d = new Date(); d.setDate(d.getDate() - ((d.getDay() + 6) % 7) - 7 * (semanasAtras || 0));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function vistaPreviaLista(lunes) {
  if (!lunes || typeof lunes !== 'string') lunes = _vpLunes(0);
  var ext = {}, h = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA_LIS);
  if (h) {
    var v = h.getDataRange().getValues(), w = {};
    for (var i = 1; i < v.length; i++) if (_lisL(v[i][0]) === lunes) w[String(v[i][1])] = {firma: String(v[i][4]), coment: _lisJson(v[i][6])};
    ext = {reviso: w.REVISO ? w.REVISO.firma : '', vobo: w.VOBO ? w.VOBO.firma : '',
           coment: _lisMezclar(w.REVISO ? w.REVISO.coment : {}, w.VOBO ? w.VOBO.coment : {})};
  }
  var arm = _asArmarSemana(lunes, ext), nombre = _vpNombre(lunes), car = _vpCarpeta();
  var pdf = Utilities.newBlob(arm.html, 'text/html', 'lista.html').getAs('application/pdf').setName(nombre);
  var it = car.getFilesByName(nombre); while (it.hasNext()) it.next().setTrashed(true);
  var url = car.createFile(pdf).getUrl();
  Logger.log('Vista previa ' + nombre + ':\n' + arm.resumen.join('\n') + '\n' + url);
  return url;
}
function vistasPreviasDiarias() {
  var semanas = [_vpLunes(1), _vpLunes(0)], validos = {};
  semanas.forEach(function (l) { validos[_vpNombre(l)] = 1; });
  var it = _vpCarpeta().getFiles();
  while (it.hasNext()) { var f = it.next(); if (!validos[f.getName()]) f.setTrashed(true); }
  semanas.forEach(function (l) { try { vistaPreviaLista(l); } catch (e) { Logger.log('Vista previa ' + l + ': ' + e); } });
}
function instalarVistaPrevia() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'vistasPreviasDiarias') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('vistasPreviasDiarias').timeBased().everyDays(1).atHour(8).create();
  vistasPreviasDiarias();
}

/* v74: logo CFE del formato oficial (LISTA ASISTENCIA OPERADORES HUI.xlsx) para el encabezado del PDF */
var AS_LOGO_CFE = "data:image/png;base64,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";
