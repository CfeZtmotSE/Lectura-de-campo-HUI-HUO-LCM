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
function _asOmisiones(fecha, coment) {
  var out = [];
  Object.keys(coment || {}).forEach(function (k) {
    var m = k.split('|'), v = /^OMISION ([123]) (Operador|Ayudante)$/.exec(String(coment[k] || ''));
    if (m.length === 2 && m[0] === fecha && v) out.push({t: +v[1], pue: v[2], rpe: m[1]});
  });
  return out;
}
/* v66: el turno 1 del día X es la noche que TERMINA el día X (23:00 del día anterior a 07:00). entAnt = registros del día anterior:
   si nadie registró el nocturno, lo dobla la pareja de la tarde del día anterior. */
function _asAnalizar(fecha, ent, om, entAnt) {
  entAnt = entAnt || [];
  ent = ent.concat((om || []).map(function (o) { return {t: o.t, pue: o.pue, rpe: o.rpe, omision: true}; }));   // v62: la omisión cuenta como presente
  var dobla = !ent.some(function (e) { return e.t === 1; });
  var faltan = [], firmas = 0;
  [1, 2, 3].forEach(function (t) {
    var esp = _asEsperados(fecha, t);
    ['Operador', 'Ayudante'].forEach(function (p) {
      var hay = ent.filter(function (e) { return e.t === t && e.pue === p; }).length;
      if (!hay && t === 1 && dobla) hay = entAnt.filter(function (e) { return e.t === 3 && e.pue === p; }).length;
      if (hay) firmas++;
      else faltan.push(AS_TURNOS[t][0] + ' — ' + p + (esp ? ' (le tocaba a ' + (p === 'Operador' ? esp.op : esp.ay) + ')' : ''));
    });
  });
  return {dobla: dobla, faltan: faltan, firmas: firmas, entAnt: entAnt};
}

/* ================= DIARIO 9:00 ================= */
function revisarAsistenciaDiaria() {
  procesarAsistencia();
  try { publicarListas(); } catch (e) { Logger.log('publicarListas: ' + e); }
  var ayer = _asMasDias(_asF(new Date()), -1);
  var datos = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA).getDataRange().getValues();
  var ent = _asEntradasDia(ayer, datos);
  if (!ent.length) {
    MailApp.sendEmail(AS_CORREO, '⚠ ASISTENCIA HUI: no llegó la lista del ' + ayer,
      'No llegó la lista de asistencia del ' + ayer + '.\n\nPuede ser que la PC de operadores no tenga internet o que nadie haya registrado su entrada. La lista se envía sola en cuanto la PC se conecte.');
    return;
  }
  var a = _asAnalizar(ayer, ent, [], _asEntradasDia(_asMasDias(ayer, -1), datos));
  if (a.faltan.length) {
    MailApp.sendEmail(AS_CORREO, '⚠ ASISTENCIA HUI ' + ayer + ': faltan ' + a.faltan.length + ' firma(s)',
      'Lista de asistencia del ' + ayer + ': ' + a.firmas + ' de 6 firmas.\n\nFaltan:\n- ' + a.faltan.join('\n- ') +
      (a.dobla ? '\n\nNadie registró el turno nocturno: se tomó como DOBLE TURNO de la pareja de la tarde del día anterior.' : ''));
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
  var dias = [], resumen = [], folios = {};
  try { folios = cbMapaFolios(); } catch (e) { Logger.log('cbMapaFolios: ' + e); }   // Cambios.gs (Fase 2C)
  for (var i = 0; i < 7; i++) {
    var f = _asMasDias(lunes, i), ent = _asEntradasDia(f, datos), a = _asAnalizar(f, ent, _asOmisiones(f, ext && ext.coment), _asEntradasDia(_asMasDias(f, -1), datos));
    dias.push(_asHtmlDia(f, ent, a, folios, ext));
    resumen.push(f + ': ' + a.firmas + '/6 firmas' + (a.faltan.length ? ' — faltan: ' + a.faltan.join('; ') : ''));
  }
  var html = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial;font-size:9pt;margin:0} .pag{page-break-after:always;padding:10px 18px} .pag:last-child{page-break-after:auto}' +
    'table{border-collapse:collapse;width:100%} td,th{border:1px solid #000;padding:2px 4px;vertical-align:middle}' +
    'th{font-size:8pt} .enc{text-align:center;font-style:italic} .tit{font-weight:bold;font-style:italic;font-size:12pt}' +
    '.nom{font-size:7.5pt;width:34%} .cob{font-size:8pt;height:44px} img{height:44px}' +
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
  function marca(rpe) { var m = marcaTxt(rpe); return m.indexOf('OMISION') === 0 ? 'OMISION' : m.indexOf('FALTA') >= 0 ? 'FALTA' : (m ? 'RETARDO' : ''); }   // v58 / v62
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
           '<td style="text-align:center">' + tt[2] + '</td><td></td>';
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
    if (cub) { txtCob = cub.nom; celdaCob = celda(cub, cub.t); }
    else if (a.dobla) {
      // nocturno sin registro: la pareja de la tarde dobla turno
      var esp1 = _asEsperados(fecha, 1);
      if (esp1 && (_asNorm(esp1.op) === nf || _asNorm(esp1.ay) === nf)) {
        var v = (a.entAnt || []).filter(function (e) { return e.t === 3 && e.pue === f[2]; })[0];   // v66: tarde del día anterior
        if (v) { txtCob = v.nom; celdaCob = '<td style="text-align:center">23:00</td><td style="text-align:center">' + (v.fir ? '<img src="' + v.fir + '">' : '') + '</td><td style="text-align:center">07:00</td><td></td>'; }   // dobla turno: su firma también aquí
      }
    }
    filas += '<tr><td class="cob">' + txtCob + '</td>' + celdaCob + '<td style="text-align:center">' + (cub ? folio : '') + '</td></tr>';
  });
  var extra = ent.filter(function (e, i) { return !usados[i]; }).map(function (e) { return e.nom + ' (' + AS_TURNOS[e.t][0] + ' ' + e.hr + ')'; });
  var obs = [];
  if (a.faltan.length) obs.push('Faltan firmas: ' + a.faltan.join('; ') + '.');
  if (extra.length) obs.push('Otros registros: ' + extra.join('; ') + '.');
  var marcasDia = Object.keys(ext.coment || {}).filter(function (k) { return k.indexOf(fecha + '|') === 0; }).map(function (k) {   // v58
    var r = k.split('|')[1], fx = AS_FIJOS.filter(function (x) { return x[0] === r; })[0];
    var vv = String(ext.coment[k]);
    if (vv.indexOf('OMISION') === 0) return 'Omisión de registro digital (' + ((AS_TURNOS[+vv.split(' ')[1]] || ['?'])[0]) + '): ' + (fx ? fx[1] : _admNombre(SpreadsheetApp.openById(AS_SHEET_ID), r));   // v62
    return (vv.indexOf('FALTA') >= 0 ? 'Falta' : 'Retardo') + ': ' + (fx ? fx[1] : r);
  });
  if (marcasDia.length) obs.push(marcasDia.join('; ') + '.');
  if (ext.coment && ext.coment[fecha]) obs.push(cbEsc(ext.coment[fecha]));   // 3B: comentarios de los supervisores, después de las observaciones automáticas
  var imgF = function (x) { return x ? '<div style="height:36px"><img src="' + x + '" style="height:34px"></div>' : ''; };
  return '<div class="pag"><table><tr><td colspan="6" class="enc"><b>COMISION FEDERAL DE ELECTRICIDAD</b><br>GERENCIA REGIONAL DE TRANSMISION NORESTE<br>' +
    'ZONA DE TRANSMISION MONTERREY ORIENTE<br>LISTA DE ASISTENCIA DE SUBESTACION HUINALA</td></tr>' +
    '<tr><td colspan="6" style="text-align:center;font-size:13pt">' + dia + '</td></tr>' +
    '<tr><th></th><th>HORA</th><th>FIRMA DE ENTRADA</th><th>HORA</th><th>FIRMA DE SALIDA</th><th>Folio de C/E</th></tr>' + filas +
    '<tr><td colspan="6" style="font-size:7.5pt;font-style:italic"><b>OPERADOR Y/O AYUDANTE QUE NO FIRME SU ENTRADA Y SALIDA, EN LA HOJA DE ASISTENCIA Y RELATORIO SERA FALTA.</b></td></tr>' +
    '<tr><td colspan="6" style="height:55px;vertical-align:top"><b>OBSERVACIONES:</b> ' + obs.join(' ') + '</td></tr></table>' +
    '<table style="margin-top:40px"><tr><td style="border:none;text-align:center;width:50%">' + imgF(ext.reviso) + '______________________________<br><b><i>ING ALEJANDRO I NAVARRO MONTES</i></b><br>REVISO</td>' +
    '<td style="border:none;text-align:center">' + imgF(ext.vobo) + '______________________________<br><b><i>ING VICTOR RENDON LIRA</i></b><br>VoBo</td></tr></table></div>';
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
    if (String(v[i][0]) !== a.lunes) continue;
    if (v[i][7]) return 'la semana ya se envió (bloqueada)';
    if (String(v[i][1]) === rol) fila = i + 1;
  }
  if (fila && Date.parse(String(v[fila - 1][5])) >= ts) return 'firma anterior a la ya guardada (se ignora)';
  var validas = {}; for (var k = 0; k < 7; k++) validas[_asMasDias(a.lunes, k)] = 1;
  var com = {};
  Object.keys(a.coment || {}).forEach(function (d) {
    var t = String((a.coment || {})[d] || '').trim().slice(0, 300);
    var m = d.split('|');   // v58: "fecha|RPE" = FALTA / RETARDO
    if (m.length === 2) { if (validas[m[0]] && /^[A-Z0-9]{4,8}$/.test(m[1]) && (t === 'FALTA' || t === 'RETARDO' || /^OMISION [123] (Operador|Ayudante)$/.test(t))) com[d] = t; return; }   // v62: omisión digital
    if (validas[d] && t) com[d] = t;
  });
  var row = [a.lunes, rol, sup[1], String(a.rpe).toUpperCase(), a.firma, a.ts, JSON.stringify(com), ''];
  if (fila) h.getRange(fila, 1, 1, row.length).setValues([row]); else h.appendRow(row);
  return true;
}
/* Semanas con REVISO y VOBO que aún no se han enviado: PDF + Drive + correo */
function _lisEnviarPendientes(ss, h) {
  var v = h.getDataRange().getValues(), por = {}, hubo = false;
  for (var i = 1; i < v.length; i++) {
    var l = String(v[i][0]); if (!l) continue;
    por[l] = por[l] || {};
    por[l][String(v[i][1])] = {fila: i + 1, firma: String(v[i][4]), coment: _lisJson(v[i][6]), enviada: v[i][7]};
  }
  Object.keys(por).sort().forEach(function (l) {
    var w = por[l];
    if (!w.REVISO || !w.VOBO || w.REVISO.enviada || w.VOBO.enviada) return;
    try { _lisEnviar(h, l, w); hubo = true; } catch (e) { Logger.log('Lista ' + l + ': ' + e); }
  });
  return hubo;
}
function _lisEnviar(h, lunes, w) {
  var arm = _asArmarSemana(lunes, {reviso: w.REVISO.firma, vobo: w.VOBO.firma, coment: _lisMezclar(w.REVISO.coment, w.VOBO.coment)});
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
    for (var j = 1; j < L.length; j++) { if (String(L[j][0]) === lunes) rows[String(L[j][1])] = L[j]; }
    var comW = _lisMezclar(rows.REVISO ? _lisJson(rows.REVISO[6]) : {}, rows.VOBO ? _lisJson(rows.VOBO[6]) : {});   // v62
    for (var d = 0; d < 7; d++) {
      var f = _asMasDias(lunes, d);
      if (f > hoy) { dias.push({fecha: f, firmas: 0, faltan: [], futuro: true}); continue; }
      var entD = _asEntradasDia(f, datos), an = _asAnalizar(f, entD, _asOmisiones(f, comW), _asEntradasDia(_asMasDias(f, -1), datos));
      dias.push({fecha: f, firmas: an.firmas, faltan: an.faltan,   // v59: quién ya registró (sin firmas ni horas) para verlo en cualquier equipo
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
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === lunes) w[String(v[i][1])] = {firma: String(v[i][4]), coment: _lisJson(v[i][6])};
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
