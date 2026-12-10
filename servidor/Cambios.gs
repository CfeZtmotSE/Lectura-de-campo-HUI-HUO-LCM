/**
 * Cambios.gs — Cambios económicos S.E. Huinalá (Fase 2B, servidor)
 *
 * Depende de Asistencia.gs (mismas constantes AS_*, _asDecodificar, _asMasDias, publicarUsuarios).
 * Todo lo de este archivo lleva prefijo cb / CB_ para no chocar con los otros .gs (un solo espacio global).
 *
 * DECISIÓN DE ACTIVADORES (lo más simple): NO hay activadores nuevos.
 *   - procesarAsistencia() (cada 10 min) llama a procesarCambios() al final; esta lee los correos
 *     "CAMBIO_HUI", marca los Vencidos y publica estado/cambios.json si algo cambió.
 *   - Los vencidos se revisan en cada pasada (cada 10 min, más fino que cada hora).
 *
 * Correos (Web3Forms, subject "CAMBIO_HUI - <accion> - <nombre>"), cuerpo con CAMB64[base64(JSON)]FIN:
 *   crear:   {accion, id, ts, creado, vence, D, tA, nA, A, rpeA, E, tB, nB, B, rpeB, firmaA, version}
 *   firmarB: {accion, id, rpeB, ts, firmaB, version}
 *   autorizar: {accion, id (del lote), ids:[...], rpe, nom, rol, ts, firma}   (Fase 2C)
 *   rechazar:  {accion, id (del lote), ids:[...], rpe, nom, ts, motivo}
 *
 * Estados: Pendiente compañero → Pendiente autorización → Autorizado | Rechazado | Vencido
 * v45 especial: Pendiente supervisor → (autorizar) Pendiente compañero → (firmarB) Autorizado con la firma previa
 */
var CB_HOJA = 'Cambios';
var CB_RUTA = 'estado/cambios.json';
var CB_DIAS_PUB = 60;
var CB_COLS = ['Folio', 'Estado', 'Creado', 'D', 'tA', 'nA', 'A', 'rpeA', 'E', 'tB', 'nB', 'B', 'rpeB',
               'Firma A', 'Firma B', 'Firmado B', 'Autorizó', 'Firma autoriza', 'Fecha aut.', 'Motivo rechazo',
               'Pago', 'PDF', 'Id', 'Vence', 'Especial',
               'Autorizó 2', 'Firma autoriza 2', 'Fecha aut. 2',   // v46 (3B): segunda firma de supervisor
               'Modifica',   // v61: texto de la modificación (quién, cuándo y por qué)
               'Cubierto'];   // v61.3: Cubierto / No cubierto / Sin lista (B entró a cubrir el turno del día D)
var CB_I = {};
CB_COLS.forEach(function (c, i) { CB_I[c] = i; });   // índice (base 0) por nombre de columna
var CB_HOJA_EST = 'Estadistica Cambios';
var CB_CARPETA_PDFS = '1OY_pj3m4IOhHkaNSywcz5zRf84cT-9tH';   // carpeta de PDFs (la misma de las lecturas); dentro va "CAMBIOS ECONOMICOS/año/MM - Mes"
var CB_SUPERVISORES = [   // RPE, nombre en Usuarios, casilla de la boleta donde firma
  ['9MCVM', 'Alejandro I. Navarro Montes', 'SUPERVISOR'],
  ['9EW1G', 'Víctor Rendón Lira', 'AUTORIZA']
];
var CB_MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

/* ================= INSTALACIÓN (correr UNA vez, después de instalarAsistencia) ================= */
function instalarCambios() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  var h = ss.getSheetByName(CB_HOJA) || ss.insertSheet(CB_HOJA);
  if (h.getLastRow() === 0) { h.appendRow(CB_COLS); h.setFrozenRows(1); }
  // texto plano para que Sheets no convierta fechas ISO ni el folio "0001" (se aplica siempre: es seguro repetirlo)
  [CB_I['Folio'], CB_I['Creado'], CB_I['D'], CB_I['E'], CB_I['Firmado B'], CB_I['Fecha aut.'], CB_I['Fecha aut. 2'], CB_I['Vence'], CB_I['Id']].forEach(function (i) {
    h.getRange(1, i + 1, h.getMaxRows(), 1).setNumberFormat('@');
  });
  cbContexto(h, null);   // agrega los encabezados que falten (3B)
  var u = ss.getSheetByName(AS_HOJA_USR), v = u.getDataRange().getValues(), ahora = new Date();
  CB_SUPERVISORES.forEach(function (s) {
    var existe = false;
    for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === s[0]) existe = true; }
    if (existe) return;
    u.appendRow([s[0], s[1], 'Supervisor', '', 'supervisor', true, false, '', '', '', '', ahora, 'Sin contraseña: la crea en la pestaña Supervisor']);
    var fila = u.getLastRow();
    u.getRange(fila, 6, 1, 2).insertCheckboxes();
    u.getRange(fila, 6).check();
  });
  publicarUsuarios();
  cbPublicarCambios(true);
  Logger.log('Cambios instalado: pestaña "Cambios", supervisores 9MCVM y 9EW1G, cambios.json publicado. (Sin activadores nuevos: procesarAsistencia llama a procesarCambios.)');
}

/* ================= CADA 10 MIN (desde procesarAsistencia) ================= */
function procesarCambios() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  var h = ss.getSheetByName(CB_HOJA);
  if (!h) return false;
  var etiqueta = GmailApp.getUserLabelByName('CAMBIOS_OK') || GmailApp.createLabel('CAMBIOS_OK');
  var acciones = [], hilos = GmailApp.search('subject:CAMBIO_HUI -label:CAMBIOS_OK newer_than:30d', 0, 50);
  hilos.forEach(function (hilo) {
    hilo.getMessages().forEach(function (m) {
      var mm = m.getPlainBody().replace(/\s+/g, '').match(/CAMB64\[([A-Za-z0-9+\/=]+)\]FIN/);
      if (!mm) return;
      try { acciones.push({a: JSON.parse(_asDecodificar(mm[1])), hilo: hilo}); }
      catch (e) { Logger.log('No se pudo leer ' + m.getSubject() + ': ' + e); }
    });
  });
  // crear antes que firmarB (los correos llegan en cualquier orden); dentro de cada tipo, por ts
  var peso = {crear: 0, modificar: 0, firmarB: 1, firmar: 1, autorizar: 2, rechazar: 2, cancelar: 3};   // v61: modificar / firmar
  acciones.sort(function (x, y) {
    var px = peso[x.a.accion] === undefined ? 9 : peso[x.a.accion], py = peso[y.a.accion] === undefined ? 9 : peso[y.a.accion];
    return px - py || String(x.a.ts || '').localeCompare(String(y.a.ts || ''));
  });
  var ctx = cbContexto(h, ss.getSheetByName(AS_HOJA_USR)), hubo = false, sinResolver = {}, avisos = [];
  acciones.forEach(function (x, n) {
    var r;
    try { r = cbAplicarAccion(ctx, x.a); } catch (e) { r = {ok: false, msg: 'Error: ' + e}; }
    if (r.cambio) hubo = true;
    if (r.espera) sinResolver[x.hilo.getId()] = 1;               // firmarB antes de que llegue su crear: se reintenta
    else if (r.msg) avisos.push((x.a.accion || '?') + ' ' + (x.a.id || '') + ': ' + r.msg);
  });
  hilos.forEach(function (hilo) {
    if (!sinResolver[hilo.getId()]) hilo.addLabel(etiqueta).markRead().moveToArchive();
  });
  if (cbMarcarVencidos(ctx)) hubo = true;
  try { if (cbRevisarPagos(ctx)) hubo = true; } catch (e) { Logger.log('cbRevisarPagos: ' + e); avisos.push('revisión de pagos: ' + e); }
  try { cbReintentarPdfs(ctx); } catch (e) { Logger.log('cbReintentarPdfs: ' + e); }
  if (hubo) { try { cbEscribirEstadistica(ctx); } catch (e) { Logger.log('cbEscribirEstadistica: ' + e); } }
  if (avisos.length) {
    MailApp.sendEmail(AS_CORREO, 'CAMBIOS HUI: se descartaron ' + avisos.length + ' acción(es)',
      'El servidor no aplicó estas acciones de cambio económico:\n\n- ' + avisos.join('\n- '));
  }
  if (hubo) cbPublicarCambios();
  return hubo;
}

/* Lee la hoja una sola vez; ctx.filas se mantiene al día en memoria */
function cbContexto(h, usr) {
  var v = h.getDataRange().getValues(), por = {};
  if (v.length && v[0].length < CB_COLS.length) {   // 3B: encabezados nuevos al final + relleno en memoria
    h.getRange(1, 1, 1, CB_COLS.length).setValues([CB_COLS]);
    h.getRange(1, CB_I['Fecha aut. 2'] + 1, h.getMaxRows(), 1).setNumberFormat('@');
    v.forEach(function (r) { while (r.length < CB_COLS.length) r.push(''); });
  }
  for (var i = 1; i < v.length; i++) { if (v[i][CB_I['Id']]) por[String(v[i][CB_I['Id']])] = i; }
  return {h: h, v: v, por: por, usr: usr ? usr.getDataRange().getValues() : []};
}

/* Despachador. Devuelve {cambio:bool, espera:bool, msg:string} */
function cbAplicarAccion(ctx, a) {
  if (a.accion === 'crear') return cbCrear(ctx, a);
  if (a.accion === 'firmarB') return cbFirmarB(ctx, a);
  if (a.accion === 'autorizar') return cbAutorizar(ctx, a);
  if (a.accion === 'rechazar') return cbRechazar(ctx, a);
  if (a.accion === 'cancelar') return cbCancelar(ctx, a);   // v49 (v61: también A o B)
  if (a.accion === 'modificar') return cbModificar(ctx, a);   // v61
  if (a.accion === 'firmar') return cbFirmar(ctx, a);         // v61: firmas de A y B después de una modificación
  return {msg: 'acción desconocida'};
}

function cbUsuario(ctx, rpe) {
  var r = String(rpe || '').toUpperCase().trim();
  for (var i = 1; i < ctx.usr.length; i++) { if (String(ctx.usr[i][0]).toUpperCase() === r) return ctx.usr[i]; }
  return null;
}
function cbFechaOk(f) { return /^\d{4}-\d{2}-\d{2}$/.test(String(f || '')) && !isNaN(Date.parse(f + 'T12:00:00')); }

/* Validación de servidor (lo esencial; la contraseña ya la verificó el navegador). '' = válido */
function cbValidarCrear(ctx, a, mod) {
  if (!a.id || !/^[A-Za-z0-9_-]{6,40}$/.test(String(a.id))) return 'id inválido';
  if (ctx.por[String(a.id)] !== undefined) return 'duplicado'; // se ignora en silencio (reenvío)
  if (!cbFechaOk(a.D) || !cbFechaOk(a.E)) return 'fecha inválida';
  if ([1, 2, 3].indexOf(+a.tA) < 0 || [1, 2, 3].indexOf(+a.tB) < 0) return 'turno inválido';
  if (a.E < a.D || (a.E === a.D && +a.tB === +a.tA) || (!a.especial && a.E > _asMasDias(a.D, 14))) return 'el turno a pagar debe ser otro turno del mismo día o posterior, máximo 14 días después';   // v61.2: mismo día, otro turno
  if (!a.rpeA || !a.rpeB || String(a.rpeA).toUpperCase() === String(a.rpeB).toUpperCase()) return 'A y B deben ser personas distintas';
  if (!a.A || !a.B) return 'faltan nombres';
  if (isNaN(Date.parse(a.creado)) || isNaN(Date.parse(a.vence))) return 'fechas de creación/vencimiento inválidas';
  if (!mod && String(a.firmaA || '').indexOf('data:image/png;base64,') !== 0) return 'falta la firma de A';
  var ua = cbUsuario(ctx, a.rpeA), ub = cbUsuario(ctx, a.rpeB);
  if (!ua || !ub) return 'RPE desconocido en Usuarios';
  if (!ua[9]) return 'A no tiene contraseña creada'; // Hash (col. J): para firmar tuvo que existir
  return '';
}

function cbCrear(ctx, a) {
  var m = cbValidarCrear(ctx, a);
  if (m === 'duplicado') return {};
  if (m) return {msg: m};
  var fila = new Array(CB_COLS.length), t = function (k, val) { fila[CB_I[k]] = val; };
  CB_COLS.forEach(function (c, i) { fila[i] = ''; });
  t('Estado', a.especial ? 'Pendiente supervisor' : 'Pendiente compañero'); t('Especial', String(a.especial || '').slice(0, 300)); t('Creado', a.creado); t('D', a.D); t('tA', +a.tA); t('nA', a.nA === undefined ? '' : a.nA);
  t('A', a.A); t('rpeA', String(a.rpeA).toUpperCase()); t('E', a.E); t('tB', +a.tB); t('nB', a.nB === undefined ? '' : a.nB);
  t('B', a.B); t('rpeB', String(a.rpeB).toUpperCase()); t('Firma A', a.firmaA); t('Pago', 'Pendiente'); t('Id', String(a.id)); t('Vence', a.vence);
  ctx.h.appendRow(fila);
  ctx.v.push(fila); ctx.por[String(a.id)] = ctx.v.length - 1;
  return {cambio: true};
}

function cbFirmarB(ctx, a) {
  var i = ctx.por[String(a.id)];
  if (i === undefined) return {espera: true};
  var f = ctx.v[i];
  if (f[CB_I['Estado']] !== 'Pendiente compañero') return {};   // reenvío o ya vencido/avanzado: se ignora
  if (String(f[CB_I['rpeB']]).toUpperCase() !== String(a.rpeB || '').toUpperCase()) return {msg: 'la firma no corresponde a la persona B del cambio'};
  if (String(a.firmaB || '').indexOf('data:image/png;base64,') !== 0) return {msg: 'falta la firma de B'};
  var ts = Date.parse(a.ts), vence = Date.parse(f[CB_I['Vence']]);
  if (isNaN(ts) || ts > vence) return {msg: 'firmó fuera de plazo'};   // el estado lo marca Vencido cbMarcarVencidos
  var fila = i + 1;
  ctx.h.getRange(fila, CB_I['Estado'] + 1).setValue('Pendiente autorización');
  ctx.h.getRange(fila, CB_I['Firma B'] + 1, 1, 2).setValues([[a.firmaB, a.ts]]);
  f[CB_I['Estado']] = 'Pendiente autorización'; f[CB_I['Firma B']] = a.firmaB; f[CB_I['Firmado B']] = a.ts;
  if (f[CB_I['Firma autoriza']]) {   // v45: especial ya autorizado por el supervisor → queda Autorizado
    var folio = cbSiguienteFolio(ctx);   // 3B: la autorización previa cuenta como primera firma; el PDF espera a la segunda
    ctx.h.getRange(fila, CB_I['Folio'] + 1, 1, 2).setValues([[folio, 'Autorizado']]);
    f[CB_I['Folio']] = folio; f[CB_I['Estado']] = 'Autorizado';
  }
  return {cambio: true};
}

/* Pendiente compañero cuyo vence ya pasó → Vencido */
function cbMarcarVencidos(ctx, ahoraMs) {
  var ahora = ahoraMs || Date.now(), hubo = false;
  for (var i = 1; i < ctx.v.length; i++) {
    var f = ctx.v[i];
    if ((f[CB_I['Estado']] === 'Pendiente compañero' || f[CB_I['Estado']] === 'Pendiente firmas') && Date.parse(f[CB_I['Vence']]) < ahora) {
      ctx.h.getRange(i + 1, CB_I['Estado'] + 1).setValue('Vencido');
      f[CB_I['Estado']] = 'Vencido'; hubo = true;
    }
  }
  return hubo;
}
/* Para correr a mano si hace falta */
function cbRevisarVencidos() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID);
  if (cbMarcarVencidos(cbContexto(ss.getSheetByName(CB_HOJA), null))) cbPublicarCambios();
}

/* ================= ALTA AUTOMÁTICA DE COBERTURAS (la llama _asGuardarDia) ================= */
function cbAltaCoberturas(entradas) {
  var u = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA_USR), v = u.getDataRange().getValues();
  var nuevos = [];
  (entradas || []).forEach(function (e) {
    var rpe = String(e.rpe || '').toUpperCase().trim();
    if (e.tipo !== 'Cobertura' || !rpe) return;
    for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === rpe) return; }
    var fila = [rpe, e.nom || '', e.pue || '', '', 'cobertura', false, false, '', '', '', '', new Date(), 'Pendiente de alta (cobertura)'];
    u.appendRow(fila);
    var n = u.getLastRow();
    u.getRange(n, 6, 1, 2).insertCheckboxes();
    v.push(fila); nuevos.push(rpe + ' — ' + (e.nom || '') + ' (' + (e.pue || '') + ')');
  });
  if (nuevos.length) {
    MailApp.sendEmail(AS_CORREO, 'ASISTENCIA HUI: cobertura nueva pendiente de alta',
      'Se registró asistencia de una cobertura sin usuario:\n\n- ' + nuevos.join('\n- ') +
      '\n\nSe agregó a la pestaña "Usuarios" con Activo = falso. Para que pueda hacer cambios económicos, marca la casilla "Activo"; ' +
      'se publica sola y esa persona crea su contraseña en la PC de operadores.');
  }
  return nuevos.length > 0;
}

/* ================= PUBLICAR estado/cambios.json (sin firmas, últimos 60 días) ================= */
function cbConstruirJson(v, ahoraMs) {
  var desde = (ahoraMs || Date.now()) - CB_DIAS_PUB * 86400000, lista = [];
  for (var i = 1; i < v.length; i++) {
    var f = v[i];
    if (!f[CB_I['Id']]) continue;
    var cre = Date.parse(f[CB_I['Creado']]);
    if (!isNaN(cre) && cre < desde) continue;
    var g = function (k) { var x = f[CB_I[k]]; return x instanceof Date ? x.toISOString() : (x === undefined || x === null ? '' : x); };
    lista.push({id: String(g('Id')), folio: cbFolioTxt(g('Folio')), estado: g('Estado'), creado: g('Creado'), vence: g('Vence'),
      D: cbFechaCelda(f[CB_I['D']]), tA: +g('tA'), nA: g('nA'), A: g('A'), rpeA: g('rpeA'),
      E: cbFechaCelda(f[CB_I['E']]), tB: +g('tB'), nB: g('nB'), B: g('B'), rpeB: g('rpeB'),
      autorizo: g('Autorizó'), fechaAut: g('Fecha aut.'), autorizo2: g('Autorizó 2'), fechaAut2: g('Fecha aut. 2'), motivo: g('Motivo rechazo'), pago: g('Pago') || 'Pendiente', especial: g('Especial'), modif: g('Modifica'), cubierto: g('Cubierto'), firmoA: !!g('Firma A'), firmoB: !!g('Firma B'),
      pdfNom: g('PDF') ? cbPdfNombre(cbFilaACambio(f)) : '', pdfCarp: g('PDF') ? cbPdfCarpeta(g('Creado') || g('Fecha aut.')) : ''});   // v49: solo nombre y carpeta, nunca el enlace
  }
  lista.sort(function (a, b) { return String(a.creado).localeCompare(String(b.creado)); });
  return {generado: new Date(ahoraMs || Date.now()).toISOString(), cambios: lista};
}

function cbPublicarCambios(forzar) {
  var h = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(CB_HOJA);
  var json = JSON.stringify(cbConstruirJson(h.getDataRange().getValues()), null, 1);
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('Falta GITHUB_TOKEN en Propiedades del script.');
  var url = 'https://api.github.com/repos/' + AS_REPO + '/contents/' + CB_RUTA;
  var cab = {Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json'};
  var r = UrlFetchApp.fetch(url, {headers: cab, muteHttpExceptions: true}), sha = null;
  if (r.getResponseCode() === 200) {
    var actual = JSON.parse(r.getContentText());
    sha = actual.sha;
    var previo = _asDecodificar(String(actual.content).replace(/\s/g, ''));
    if (previo.replace(/"generado": ?"[^"]*"/, '') === json.replace(/"generado": ?"[^"]*"/, '')) return false; // sin cambios
  }
  var cuerpo = {message: 'Cambios económicos actualizados', content: Utilities.base64Encode(json, Utilities.Charset.UTF_8)};
  if (sha) cuerpo.sha = sha;
  var w = UrlFetchApp.fetch(url, {method: 'put', headers: cab, contentType: 'application/json', payload: JSON.stringify(cuerpo), muteHttpExceptions: true});
  if (w.getResponseCode() >= 300) throw new Error('GitHub respondió ' + w.getResponseCode() + ': ' + w.getContentText().slice(0, 200));
  UrlFetchApp.fetch('https://purge.jsdelivr.net/gh/' + AS_REPO + '@main/' + CB_RUTA, {muteHttpExceptions: true});
  return true;
}

/* ============================================================================
 * FASE 2C — autorizar / rechazar, folio, PDF de la boleta, pago y estadística
 * ============================================================================ */
function cbFolioTxt(x) {
  var n = parseInt(String(x === undefined || x === null ? '' : x).replace(/\D/g, ''), 10);
  return isNaN(n) || n <= 0 ? '' : ('0000' + n).slice(-4);
}
function cbSiguienteFolio(ctx) {
  var max = 0;
  for (var i = 1; i < ctx.v.length; i++) { var n = parseInt(cbFolioTxt(ctx.v[i][CB_I['Folio']]), 10); if (n > max) max = n; }
  return cbFolioTxt(max + 1);
}
function cbEsc(x) { return String(x === undefined || x === null ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function cbFechaTxt(iso) {
  var p = String(iso || '').slice(0, 10).split('-');
  if (/T\d\d:/.test(String(iso))) { var d = new Date(iso); if (!isNaN(d)) p = _asF(d).split('-'); }   // instantes (UTC) → fecha local de Monterrey
  return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : String(iso || '');
}
function cbSupervisor(rpe) {
  var r = String(rpe || '').toUpperCase().trim();
  for (var i = 0; i < CB_SUPERVISORES.length; i++) { if (CB_SUPERVISORES[i][0] === r) return CB_SUPERVISORES[i]; }
  return null;
}
function cbRolFirmaPorNombre(nom) {
  for (var i = 0; i < CB_SUPERVISORES.length; i++) { if (CB_SUPERVISORES[i][1] === nom) return CB_SUPERVISORES[i][2]; }
  return 'AUTORIZA';
}

/* ---------- autorizar (uno o varios, una sola firma para el lote) ---------- */
function cbAutorizar(ctx, a) {
  var sup = cbSupervisor(a.rpe), u = cbUsuario(ctx, a.rpe);
  if (!sup || !u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien autoriza no es supervisor activo: ' + a.rpe};
  if (!_supVerificar(a, ctx.usr)) return {msg: 'autorización RECHAZADA por el servidor (llave/prueba): ' + a.rpe};
  if (String(a.firma || '').indexOf('data:image/png;base64,') !== 0) return {msg: 'falta la firma de quien autoriza'};
  if (!Array.isArray(a.ids) || !a.ids.length || a.ids.length > 40) return {msg: 'lista de cambios inválida'};
  if (isNaN(Date.parse(a.ts))) return {msg: 'fecha de autorización inválida'};
  var nombre = sup[1], pend = [], lote = [], lote2 = [], msgs = [], hubo = false;
  a.ids.forEach(function (id) {
    var i = ctx.por[String(id)];
    if (i === undefined) { pend.push(id); return; }
    var f0 = ctx.v[i], est = f0[CB_I['Estado']];
    if (est === 'Pendiente supervisor') {   // v45: especial → se guarda la firma (cuenta como la primera) y ahora firma el compañero (24 h)
      var vence = new Date(Date.parse(a.ts) + 24 * 3600000).toISOString();
      ctx.h.getRange(i + 1, CB_I['Estado'] + 1).setValue('Pendiente compañero');
      ctx.h.getRange(i + 1, CB_I['Autorizó'] + 1, 1, 3).setValues([[nombre, a.firma, a.ts]]);
      ctx.h.getRange(i + 1, CB_I['Vence'] + 1).setValue(vence);
      var fx = ctx.v[i]; fx[CB_I['Estado']] = 'Pendiente compañero'; fx[CB_I['Autorizó']] = nombre; fx[CB_I['Firma autoriza']] = a.firma; fx[CB_I['Fecha aut.']] = a.ts; fx[CB_I['Vence']] = vence;
      hubo = true; return;
    }
    if (est === 'Pendiente compañero') { pend.push(id); return; }       // su firmaB aún no llega: se reintenta
    if (est === 'Pendiente autorización') lote.push(i);                 // primera firma de supervisor
    else if (est === 'Autorizado') {                                    // segunda firma (del OTRO supervisor)
      if (f0[CB_I['Firma autoriza 2']]) return;                         // ya tiene las dos: reenvío, se ignora
      if (String(f0[CB_I['Autorizó']]) === nombre) msgs.push(id + ' ya lo firmaste como primer supervisor (falta el otro)');
      else lote2.push(i);
    }
    else msgs.push(id + ' está ' + est + ' (no se autorizó)');
  });
  // por fecha del cambio y creación, para que el folio siga el orden natural
  lote.sort(function (x, y) {
    return String(ctx.v[x][CB_I['D']]).localeCompare(String(ctx.v[y][CB_I['D']])) || String(ctx.v[x][CB_I['Creado']]).localeCompare(String(ctx.v[y][CB_I['Creado']]));
  });
  lote.forEach(function (i) {   // 1/2: queda Autorizado con folio, SIN PDF
    var f = ctx.v[i], fila = i + 1, folio = cbSiguienteFolio(ctx);
    ctx.h.getRange(fila, CB_I['Folio'] + 1, 1, 2).setValues([[folio, 'Autorizado']]);
    ctx.h.getRange(fila, CB_I['Autorizó'] + 1, 1, 3).setValues([[nombre, a.firma, a.ts]]);
    f[CB_I['Folio']] = folio; f[CB_I['Estado']] = 'Autorizado'; f[CB_I['Autorizó']] = nombre; f[CB_I['Firma autoriza']] = a.firma; f[CB_I['Fecha aut.']] = a.ts;
  });
  var pdfs = [], quien = '';
  lote2.forEach(function (i) {   // 2/2: PDF con las 4 firmas, Drive y correo
    var f = ctx.v[i], fila = i + 1;
    ctx.h.getRange(fila, CB_I['Autorizó 2'] + 1, 1, 3).setValues([[nombre, a.firma, a.ts]]);
    f[CB_I['Autorizó 2']] = nombre; f[CB_I['Firma autoriza 2']] = a.firma; f[CB_I['Fecha aut. 2']] = a.ts;
    quien = String(f[CB_I['Autorizó']]) + ' y ' + nombre;
    try { var r = cbHacerPdf(ctx, i); if (r) pdfs.push(r); }
    catch (e) { msgs.push('folio ' + cbFolioTxt(f[CB_I['Folio']]) + ' con las 2 firmas pero no se pudo generar el PDF (se reintenta solo): ' + e); }
  });
  if (pdfs.length) cbCorreoBoletas(pdfs, quien);
  var res = {cambio: lote.length > 0 || lote2.length > 0 || hubo};
  if (pend.length) res.espera = true;
  if (msgs.length) res.msg = msgs.join('; ');
  return res;
}

/* ---------- rechazar ---------- */
function cbRechazar(ctx, a) {
  var sup = cbSupervisor(a.rpe), u = cbUsuario(ctx, a.rpe);
  if (!sup || !u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien rechaza no es supervisor activo: ' + a.rpe};
  if (!_supVerificar(a, ctx.usr)) return {msg: 'rechazo RECHAZADO por el servidor (llave/prueba): ' + a.rpe};
  var motivo = String(a.motivo || '').trim().slice(0, 300);
  if (!motivo) return {msg: 'falta el motivo del rechazo'};
  if (!Array.isArray(a.ids) || !a.ids.length || a.ids.length > 40) return {msg: 'lista de cambios inválida'};
  var pend = [], hubo = false;
  a.ids.forEach(function (id) {
    var i = ctx.por[String(id)];
    if (i === undefined) { pend.push(id); return; }
    var f = ctx.v[i], est = f[CB_I['Estado']];
    if (est === 'Pendiente compañero') { pend.push(id); return; }
    if (est !== 'Pendiente autorización' && est !== 'Pendiente supervisor') return;   // ya resuelto o con la primera firma de supervisor: se ignora
    if (f[CB_I['Firma autoriza']]) return;                                            // 3B: solo se rechaza antes de la primera firma
    ctx.h.getRange(i + 1, CB_I['Estado'] + 1).setValue('Rechazado');
    ctx.h.getRange(i + 1, CB_I['Motivo rechazo'] + 1).setValue(motivo);
    f[CB_I['Estado']] = 'Rechazado'; f[CB_I['Motivo rechazo']] = motivo; hubo = true;
  });
  var res = {cambio: hubo};
  if (pend.length) res.espera = true;
  return res;
}

var CB_REVERSO = [
  "NOTA: LOS CAMBIOS ECONOMICOS DEBERAN PRESENTARSE CUANDO MENOS CON 4 HORAS DE ANTICIPACIÓN POR ESCRITO EN LOS FORMATOS ESTABLECIDOS CON FIRMAS DE LAS PERSONAS QUE REALIZAN EL CAMBIO, FIRMA DEL DELEGADO SINDICAL Y ENTREGARSE A LA OFICINA DE RECURSOS HUMANOS EN HORARIO DE 8 A 16.00 DE LUNES A VIERNES.",
  "EN CASOS ESPECIALES DE LOS FINES DE SEMANA O FUERA DE HORARIO SE DIRIGIRAN COMO LO MARCA LA CLAUSULA 16 DE C.C.T. A TRAVES DE LA SECCION SINDICAL Y ESTA AVISARA A LA OFICINA DE RECURSOS HUMANOS VIA ACUERDO ENTRE ELLOS DEL MEDIO QUE UTILIZARAN PARA REALIZARLO.",
  "EL PROCEDIMIENTO PARA LA AUTORIZACIÓN DE LOS CAMBIOS ECONOMICOS SE TIENE QUE CUMPLIR CON LA CLÁUSULA 16, FRACCIÓN V, DEL CONTRATO COLECTIVO DE TRABAJO 2026 QUE DICE LO SIGUIENTE:",
  "\"V.- REGLAMENTO EN TURNOS CONTINUOS:",
  "1.- LAS PERSONAS TRABAJADORAS DE TURNOS CONTINUOS CAMBIARÁN DE TURNO SEMANARIAMENTE CON OBJETO DE LABORAR SUCESIVAMENTE EN EL PRIMERO, SEGUNDO Y TERCER TURNOS. EN CASOS ESPECIALES, PODRÁN PRESTAR TURNOS COMPLETOS SIEMPRE QUE NO EXCEDAN DE DOS TURNOS EN CADA SEMANA, MEDIANTE EL AVISO AL RESPONSABLE EN TURNO.",
  "2.- CUANDO LAS PERSONAS TRABAJADORAS DE TURNOS CONTINUOS ANTICIPEN O PROLONGUEN SU JORNADA, SE LES PAGARÁ COMO EXTRAORDINARIO TODO EL TIEMPO QUE LABOREN EN EXCESO DE SU JORNADA ORDINARIA.",
  "3.- CUANDO LAS PERSONAS TRABAJADORAS DE TURNOS CONTINUOS TENGAN NECESIDAD DE FALTAR A SUS LABORES, SOLICITARÁN EL PERMISO CORRESPONDIENTE AL RESPONSABLE EN TURNO, POR CONDUCTO DE LA REPRESENTACIÓN SINDICAL, CON ANTICIPACIÓN DE CUATRO HORAS COMO MÍNIMO; EL PERMISO LES SERÁ CONCEDIDO SI HAY POSIBILIDAD DE CONTAR CON EL RELEVO O SI LA PERSONA TRABAJADORA EN TURNO ESTÁ DE ACUERDO EN CONTINUAR TRABAJANDO, PRESTÁNDOLE EL TIEMPO A LA PERSONA INTERESADA.",
  "EN NINGÚN CASO LAS PERSONAS TRABAJADORAS DE TURNOS CONTINUOS PODRÁN LABORAR MÁS DE UN TURNO ADICIONAL, INMEDIATO ANTERIOR O INMEDIATO POSTERIOR, A SU TURNO NORMAL DE LABORES, TENIENDO EL SUTERM, LA OBLIGACIÓN DE NOMBRAR A LA PERSONA QUE LA SUSTITUYA.\""
];

/* ---------- boleta: HTML → PDF ---------- */
/* fir = {A, B, AUTORIZA, SUPERVISOR} (data-URI PNG o ''). Hoja carta HORIZONTAL: página 1 = boleta, página 2 = reverso (OBSERVACIONES). */
function cbHtmlBoleta(c, fir) {
  var v = function (x) { return '<span class="v">&nbsp;' + cbEsc(x) + '&nbsp;</span>'; };
  var img = function (s) { return s ? '<img src="' + s + '">' : ''; };
  var boleta = '<div class="bol">' +
    '<div class="nf">N&ordm; ' + cbEsc(c.folio) + '</div>' +
    '<div class="c b">ZONA DE TRANSMISION MONTERREY ORIENTE</div>' +
    '<div class="c b" style="margin-top:6px">BOLETA DE CAMBIO ECONOMICO</div>' +
    '<div class="c b" style="margin-top:8px">SUBESTACION HUINALA</div>' +
    '<div style="margin-top:14px">ING. GUILLERMO RAM&Iacute;REZ DEL ANGEL<br>SUPERINTENDENTE DE ZONA III</div>' +
    '<div style="margin-top:4px">PRESENTE.-<span style="float:right">FECHA: ' + v(cbFechaTxt(c.creado)) + '</span></div>' +
    '<p>POR MEDIO DEL PRESENTE EL SR. ' + v(c.A) + ' R.P.E ' + v(c.rpeA) + '<br>' +
    'SOLICITA LE SEA AUTORIZADO UN CAMBIO ECONOMICO DEL TURNO No. ' + v(c.tA) + ' DIA ' + v(cbFechaTxt(c.D)) + '<br>' +
    'SIENDO SU ASISTENCIA No. ' + v(c.nA) + ' MISMO QUE PAGARA EL SR. ' + v(c.B) + '<br>' +
    'R.P.E ' + v(c.rpeB) + ' CON EL TURNO No. ' + v(c.tB) + ' DEL DIA ' + v(cbFechaTxt(c.E)) + '<br>' +
    'SIENDO SU ASISTENCIA No. ' + v(c.nB) + '</p>' +
    '<div class="c" style="margin:12px 0 6px">ATENTAMENTE</div>' +
    '<table class="fi"><tr>' +
    '<td><div class="fb">' + img(fir.A) + '</div>FIRMA DEL SOLICITANTE</td>' +
    '<td><div class="fb">' + img(fir.AUTORIZA) + '</div>AUTORIZA</td>' +
    '<td><div class="fb">' + img(fir.B) + '</div>CON QUIEN SE CAMBIA</td></tr>' +
    '<tr><td><div class="fb"></div>SECRETARIO DE TRABAJO<br>SECCION 140</td>' +
    '<td><div class="fb">' + img(fir.SUPERVISOR) + '</div>SUPERVISOR</td>' +
    '<td><div class="fb"></div>Vo. Bo. OFICINA DE<br>RECURSOS HUMANOS</td></tr></table></div>';
  var reverso = '<div class="rev"><div class="c b" style="margin-bottom:14px">OBSERVACIONES</div>' +
    CB_REVERSO.map(function (t) { return '<p class="rp">' + cbEsc(t).replace(/\n/g, '<br>') + '</p>'; }).join('') + '</div>';
  return '<html><head><meta charset="utf-8"><style>' +
    '@page{size:11in 8.5in;margin:0.4in}' +
    'body{font-family:Arial;font-size:11pt;margin:0}' +
    '.bol{padding:10px 40px 0;position:relative;page-break-after:always}' +
    '.rev{padding:10px 40px 0;font-size:10.5pt}.rp{text-align:justify;line-height:1.35;margin:0 0 10px}' +
    '.c{text-align:center}.b{font-weight:bold;font-size:12pt}.nf{position:absolute;right:40px;top:10px;font-weight:bold;font-size:12pt}' +
    'p{line-height:2;margin:12px 0 0}.v{border-bottom:1px solid #000;font-weight:bold}' +
    '.fi{width:100%;border-collapse:collapse;text-align:center;font-size:9.5pt}.fi td{width:33%;padding:0 14px;vertical-align:bottom}' +
    '.fb{height:56px;border-bottom:1px solid #000;margin-bottom:2px;text-align:center}.fb img{height:52px}' +
    '</style></head><body>' + boleta + reverso + '</body></html>';
}

/* fila de la hoja → objeto plano con los nombres de la boleta */
function cbFilaACambio(f) {
  var t = function (k) { var x = f[CB_I[k]]; return x instanceof Date ? x.toISOString() : (x === undefined || x === null ? '' : x); };
  return {folio: cbFolioTxt(f[CB_I['Folio']]), creado: t('Creado'), D: t('D'), tA: t('tA'), nA: t('nA'), A: t('A'), rpeA: t('rpeA'),
    E: t('E'), tB: t('tB'), nB: t('nB'), B: t('B'), rpeB: t('rpeB'), autorizo: t('Autorizó'), fechaAut: t('Fecha aut.')};
}

/* Genera y guarda el PDF de la fila i; devuelve {blob, url, c} */
function cbHacerPdf(ctx, i) {
  var f = ctx.v[i], c = cbFilaACambio(f);
  var fir = {A: f[CB_I['Firma A']], B: f[CB_I['Firma B']], AUTORIZA: '', SUPERVISOR: ''};
  fir[cbRolFirmaPorNombre(f[CB_I['Autorizó']])] = f[CB_I['Firma autoriza']];          // cada firma en su casilla (3B: las 2)
  fir[cbRolFirmaPorNombre(f[CB_I['Autorizó 2']])] = f[CB_I['Firma autoriza 2']];
  var blob = Utilities.newBlob(cbHtmlBoleta(c, fir), 'text/html', 'boleta.html').getAs('application/pdf')
    .setName(cbPdfNombre(c));
  var url = cbGuardarEnDrive(blob, c.creado || c.fechaAut);
  ctx.h.getRange(i + 1, CB_I['PDF'] + 1).setValue(url);
  f[CB_I['PDF']] = url;
  return {blob: blob, url: url, c: c};
}

function cbPdfNombre(c) { return 'Boleta cambio economico ' + c.folio + ' - ' + c.A + ' y ' + c.B + '.pdf'; }
function cbPdfCarpeta(fechaIso) {   // misma ruta que cbGuardarEnDrive (la PC de Alejandro la copia a OneDrive CFE)
  var p = cbFechaTxt(fechaIso).split('/').reverse();
  if (p.length !== 3) p = _asF(new Date()).split('-');
  return 'CAMBIOS ECONOMICOS/' + p[0] + '/' + p[1] + ' - ' + CB_MESES[+p[1] - 1];
}
/* v49: un supervisor cancela un cambio (por error al capturarlo). Queda en la hoja como 'Cancelado' con quién, cuándo y motivo. */
function cbCancelar(ctx, a) {
  var sup = cbSupervisor(a.rpe), u = cbUsuario(ctx, a.rpe), persona = !sup;   // v61: también A o B con su contraseña
  if (persona) { if (!u || !u[9] || !u[5]) return {msg: 'quien cancela no es usuario activo con contraseña: ' + a.rpe}; }
  else {
    if (!u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien cancela no es supervisor activo: ' + a.rpe};
    if (!_supVerificar(a, ctx.usr)) return {msg: 'cancelación RECHAZADA por el servidor (llave/prueba): ' + a.rpe};
  }
  var motivo = String(a.motivo || '').trim().slice(0, 300);
  if (!motivo) return {msg: 'falta el motivo de la cancelación'};
  if (!Array.isArray(a.ids) || !a.ids.length || a.ids.length > 40) return {msg: 'lista de cambios inválida'};
  var pend = [], hubo = false, msgs = [], quien = sup ? sup[1] : String(u[1]);
  a.ids.forEach(function (id) {
    var i = ctx.por[String(id)];
    if (i === undefined) { pend.push(id); return; }
    var f = ctx.v[i], est = f[CB_I['Estado']];
    if (est === 'Cancelado') return;
    var yo = String(a.rpe).toUpperCase();
    if (persona && String(f[CB_I['rpeA']]).toUpperCase() !== yo && String(f[CB_I['rpeB']]).toUpperCase() !== yo) { msgs.push(id + ': solo lo pueden cancelar A, B o un supervisor'); return; }
    var txt = 'Cancelado por ' + quien + ' (' + _asF(new Date()) + ', estaba: ' + est + '): ' + motivo;
    ctx.h.getRange(i + 1, CB_I['Estado'] + 1).setValue('Cancelado');
    ctx.h.getRange(i + 1, CB_I['Motivo rechazo'] + 1).setValue(txt);
    f[CB_I['Estado']] = 'Cancelado'; f[CB_I['Motivo rechazo']] = txt; hubo = true;
  });
  var res = {cambio: hubo};
  if (pend.length) res.espera = true;
  else if (msgs.length) res.msg = msgs.join('; ');
  return res;
}

/* v61: MODIFICAR (A, B o supervisor; contraseña + justificación, sin firma). El original queda Cancelado
   ("Modificado por ...") y nace una versión nueva "Pendiente firmas" que A y B firman otra vez (acción firmar);
   cuando están las dos firmas queda "Pendiente autorización" y sigue el flujo normal del supervisor. */
function cbModificar(ctx, a) {
  if (ctx.por[String(a.id)] !== undefined) return {};   // reenvío
  var io = ctx.por[String(a.orig)];
  if (io === undefined) return {espera: true};
  var o = ctx.v[io], est = o[CB_I['Estado']];
  if (['Cancelado', 'Rechazado', 'Vencido'].indexOf(est) >= 0) return {msg: 'el cambio original ya está ' + est};
  var r = String(a.rpe || '').toUpperCase(), sup = cbSupervisor(r), u = cbUsuario(ctx, r), quien;
  if (sup) {
    if (!u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien modifica no es supervisor activo: ' + r};
    if (String(a.obj) !== [a.orig, a.D, a.tA, a.E, a.tB, a.rpeA, a.rpeB].join('|')) return {msg: 'modificación con datos alterados'};
    if (!_supVerificar(a, ctx.usr)) return {msg: 'modificación RECHAZADA por el servidor (llave/prueba): ' + r};
    quien = sup[1];
  } else {
    if (!u || !u[9] || !u[5]) return {msg: 'quien modifica no es usuario activo con contraseña: ' + r};
    if (r !== String(o[CB_I['rpeA']]).toUpperCase() && r !== String(o[CB_I['rpeB']]).toUpperCase()) return {msg: 'solo A, B o un supervisor pueden modificar el cambio'};
    quien = String(u[1]);
  }
  var motivo = String(a.motivo || '').trim().slice(0, 300);
  if (!motivo) return {msg: 'falta la justificación de la modificación'};
  var m = cbValidarCrear(ctx, a, true);
  if (m === 'duplicado') return {};
  if (m) return {msg: m};
  var hoy = _asF(new Date()), txtO = 'Modificado por ' + quien + ' (' + hoy + ', estaba: ' + est + '): ' + motivo;
  ctx.h.getRange(io + 1, CB_I['Estado'] + 1).setValue('Cancelado');
  ctx.h.getRange(io + 1, CB_I['Motivo rechazo'] + 1).setValue(txtO);
  o[CB_I['Estado']] = 'Cancelado'; o[CB_I['Motivo rechazo']] = txtO;
  var folioO = cbFolioTxt(o[CB_I['Folio']]);
  var fila = new Array(CB_COLS.length), t = function (k, val) { fila[CB_I[k]] = val; };
  CB_COLS.forEach(function (c, i) { fila[i] = ''; });
  t('Estado', 'Pendiente firmas'); t('Especial', String(a.especial || '').slice(0, 300)); t('Creado', a.creado); t('D', a.D); t('tA', +a.tA); t('nA', a.nA === undefined ? '' : a.nA);
  t('A', a.A); t('rpeA', String(a.rpeA).toUpperCase()); t('E', a.E); t('tB', +a.tB); t('nB', a.nB === undefined ? '' : a.nB);
  t('B', a.B); t('rpeB', String(a.rpeB).toUpperCase()); t('Pago', 'Pendiente'); t('Id', String(a.id)); t('Vence', a.vence);
  t('Modifica', 'Modifica al cambio ' + (folioO ? 'folio ' + folioO : 'del ' + (o[CB_I['D']] instanceof Date ? _asF(o[CB_I['D']]) : String(o[CB_I['D']]).slice(0, 10))) + ' · por ' + quien + ' (' + hoy + '): ' + motivo);
  ctx.h.appendRow(fila);
  ctx.v.push(fila); ctx.por[String(a.id)] = ctx.v.length - 1;
  return {cambio: true};
}

/* v61: firma de A o de B sobre una versión modificada */
function cbFirmar(ctx, a) {
  var i = ctx.por[String(a.id)];
  if (i === undefined) return {espera: true};
  var f = ctx.v[i];
  if (f[CB_I['Estado']] !== 'Pendiente firmas') return {};
  if (String(a.firma || '').indexOf('data:image/png;base64,') !== 0) return {msg: 'falta la firma'};
  var ts = Date.parse(a.ts);
  if (isNaN(ts) || ts > Date.parse(f[CB_I['Vence']])) return {msg: 'firmó fuera de plazo'};
  var r = String(a.rpe || '').toUpperCase(), fila = i + 1;
  if (r === String(f[CB_I['rpeA']]).toUpperCase()) {
    if (f[CB_I['Firma A']]) return {};
    ctx.h.getRange(fila, CB_I['Firma A'] + 1).setValue(a.firma); f[CB_I['Firma A']] = a.firma;
  } else if (r === String(f[CB_I['rpeB']]).toUpperCase()) {
    if (f[CB_I['Firma B']]) return {};
    ctx.h.getRange(fila, CB_I['Firma B'] + 1, 1, 2).setValues([[a.firma, a.ts]]); f[CB_I['Firma B']] = a.firma; f[CB_I['Firmado B']] = a.ts;
  } else return {msg: 'quien firma no es A ni B del cambio'};
  if (f[CB_I['Firma A']] && f[CB_I['Firma B']]) {
    ctx.h.getRange(fila, CB_I['Estado'] + 1).setValue('Pendiente autorización'); f[CB_I['Estado']] = 'Pendiente autorización';
  }
  return {cambio: true};
}
function cbSubcarpeta(padre, nombre) {
  var it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}
function cbGuardarEnDrive(blob, fechaIso) {
  var p = cbFechaTxt(fechaIso).split('/').reverse();
  if (p.length !== 3) p = _asF(new Date()).split('-');
  var raiz = DriveApp.getFolderById(CB_CARPETA_PDFS);
  var carpeta = cbSubcarpeta(cbSubcarpeta(cbSubcarpeta(raiz, 'CAMBIOS ECONOMICOS'), p[0]), p[1] + ' - ' + CB_MESES[+p[1] - 1]);
  return carpeta.createFile(blob).getUrl();
}
function cbCorreoBoletas(pdfs, quien) {
  var folios = pdfs.map(function (r) { return 'Nº ' + r.c.folio; });
  MailApp.sendEmail({
    to: AS_CORREO,
    subject: 'CAMBIOS HUI: ' + (pdfs.length === 1 ? 'boleta autorizada ' : pdfs.length + ' boletas autorizadas ') + folios.join(', '),
    body: 'Autorizó: ' + quien + '\n\n' + pdfs.map(function (r) {
      return 'Nº ' + r.c.folio + ' — ' + r.c.A + ' (turno ' + r.c.tA + ', ' + r.c.D + ') con ' + r.c.B + ' (paga turno ' + r.c.tB + ', ' + r.c.E + ')\n' + r.url;
    }).join('\n\n') + '\n\nQuedan en Drive: CAMBIOS ECONOMICOS / año / mes.',
    attachments: pdfs.map(function (r) { return r.blob; })
  });
}
/* Autorizados sin PDF (falló Drive o el convertidor): se reintenta en cada pasada */
function cbReintentarPdfs(ctx) {
  var pdfs = [];
  for (var i = 1; i < ctx.v.length; i++) {
    var f = ctx.v[i];
    if (f[CB_I['Estado']] === 'Autorizado' && cbFolioTxt(f[CB_I['Folio']]) && !f[CB_I['PDF']] && f[CB_I['Firma autoriza']] && f[CB_I['Firma autoriza 2']]) {
      try { var r = cbHacerPdf(ctx, i); if (r) pdfs.push(r); } catch (e) { Logger.log('PDF folio ' + f[CB_I['Folio']] + ': ' + e); }
    }
  }
  if (pdfs.length) cbCorreoBoletas(pdfs, 'reintento automático');
  return pdfs.length;
}

/* ---------- pago y cobertura: después del día se revisa la pestaña Asistencia ---------- */
/* v61.3: fecha de una celda (texto, Date o ISO) como AAAA-MM-DD de Monterrey */
function cbFechaCelda(x) {
  if (x instanceof Date) return _asF(x);
  var s = String(x || '');
  if (/T\d\d:/.test(s)) { var d = new Date(s); if (!isNaN(d)) return _asF(d); }
  return s.slice(0, 10);
}
/* ¿entró `rpe` el día `fecha` en el turno `t`, cubriendo a `nomCubierto` (o sin anotar a quién)? */
function cbEntro(asis, fecha, t, rpe, nomCubierto) {
  var turno = AS_TURNOS[+t][0], n = _asNorm(nomCubierto), r1 = String(rpe).toUpperCase(), F = cbFechaCelda(fecha);
  for (var k = 1; k < asis.length; k++) {
    var r = asis[k];
    if (cbFechaCelda(r[0]) !== F || r[1] !== turno || String(r[5]).toUpperCase() !== r1) continue;
    if (!r[9] || _asNorm(r[9]) === n) return true;
  }
  return false;
}
function cbEntroPagando(asis, c) { return cbEntro(asis, c.E, c.tB, c.rpeA, c.B); }     // A trabaja el turno de B el día E
function cbEntroCubriendo(asis, c) { return cbEntro(asis, c.D, c.tA, c.rpeB, c.A); }   // v61.3: B trabaja el turno de A el día D
function cbRevisarPagos(ctx, hoyIso) {
  var hoy = hoyIso || _asF(new Date()), cand = [];
  for (var i = 1; i < ctx.v.length; i++) {
    var f = ctx.v[i];
    if (f[CB_I['Estado']] !== 'Autorizado') continue;
    var pagoP = (f[CB_I['Pago']] || 'Pendiente') === 'Pendiente' && hoy > cbFechaCelda(f[CB_I['E']]);
    var cubP = !f[CB_I['Cubierto']] && hoy > cbFechaCelda(f[CB_I['D']]);
    if (pagoP || cubP) cand.push({i: i, pago: pagoP, cub: cubP});
  }
  if (!cand.length) return false;
  var asis = ctx.asis || SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA).getDataRange().getValues();
  var hayLista = function (F) { return asis.some(function (r, k) { return k > 0 && cbFechaCelda(r[0]) === F; }); };
  var sinPagar = [], sinCubrir = [], hubo = false;
  cand.forEach(function (x) {
    var f = ctx.v[x.i], c = cbFilaACambio(f);
    if (x.pago) {
      var E = cbFechaCelda(c.E), hayE = hayLista(E);
      if (hayE || hoy >= _asMasDias(E, 3)) {            // la lista del día E aún no llega: se espera hasta 3 días
        var pago = !hayE ? 'Sin lista' : cbEntroPagando(asis, c) ? 'Pagado' : 'Sin pagar';   // v61.3: sin lista no se acusa
        ctx.h.getRange(x.i + 1, CB_I['Pago'] + 1).setValue(pago);
        f[CB_I['Pago']] = pago; hubo = true;
        if (pago === 'Sin pagar') sinPagar.push(c);
      }
    }
    if (x.cub) {
      var D = cbFechaCelda(c.D), hay = hayLista(D);
      if (hay || hoy >= _asMasDias(D, 3)) {
        var cu = !hay ? 'Sin lista' : cbEntroCubriendo(asis, c) ? 'Cubierto' : 'No cubierto';   // sin lista (días antes del sistema): no se acusa
        ctx.h.getRange(x.i + 1, CB_I['Cubierto'] + 1).setValue(cu);
        f[CB_I['Cubierto']] = cu; hubo = true;
        if (cu === 'No cubierto') sinCubrir.push(c);
      }
    }
  });
  if (sinPagar.length) {
    MailApp.sendEmail(AS_CORREO, 'CAMBIOS HUI: ' + sinPagar.length + ' cambio(s) SIN PAGAR',
      'No se encontró la entrada de quien debía pagar el turno (revisada la pestaña Asistencia):\n\n' + sinPagar.map(function (c) {
        return '- Nº ' + c.folio + ': ' + c.A + ' debía pagar a ' + c.B + ' el turno ' + c.tB + ' (' + AS_TURNOS[+c.tB][0] + ') del ' + cbFechaCelda(c.E) +
          ' (' + c.B + ' cubrió su turno ' + c.tA + ' del ' + cbFechaCelda(c.D) + ').';
      }).join('\n') + '\n\nSi sí trabajó y solo falta el registro, corrige la pestaña Asistencia y cambia "Pago" a Pagado en la pestaña Cambios.');
  }
  if (sinCubrir.length) {
    MailApp.sendEmail(AS_CORREO, 'CAMBIOS HUI: ' + sinCubrir.length + ' cambio(s) NO CUBIERTO(S)',
      'No se encontró la entrada de quien debía cubrir el turno (revisada la pestaña Asistencia):\n\n' + sinCubrir.map(function (c) {
        return '- Nº ' + c.folio + ': ' + c.B + ' debía cubrir a ' + c.A + ' el turno ' + c.tA + ' (' + AS_TURNOS[+c.tA][0] + ') del ' + cbFechaCelda(c.D) + '.';
      }).join('\n') + '\n\nSi sí lo cubrió y solo falta el registro, corrige la pestaña Asistencia y cambia "Cubierto" a Cubierto en la pestaña Cambios.');
  }
  return hubo;
}
function cbRevisarPagosManual() {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID), ctx = cbContexto(ss.getSheetByName(CB_HOJA), null);
  if (cbRevisarPagos(ctx)) { cbEscribirEstadistica(ctx); cbPublicarCambios(); }
}

/* ---------- estadística por persona ---------- */
function cbEstadisticaDatos(v) {
  var p = {};
  function P(rpe, nom) {
    rpe = String(rpe).toUpperCase();
    if (!p[rpe]) p[rpe] = {rpe: rpe, nom: nom, pedidos: 0, cubiertos: 0, pagados: 0, leDeben: [], debe: []};
    return p[rpe];
  }
  for (var i = 1; i < v.length; i++) {
    var f = v[i];
    if (!f[CB_I['Id']] || f[CB_I['Estado']] !== 'Autorizado') continue;
    var c = cbFilaACambio(f), a = P(c.rpeA, c.A), b = P(c.rpeB, c.B), pago = f[CB_I['Pago']] || 'Pendiente';
    a.pedidos++; b.cubiertos++;
    if (pago === 'Pagado') { b.pagados++; continue; }
    var est = pago === 'Sin pagar' ? 'SIN PAGAR' : 'por pagar';
    b.leDeben.push(c.A + ' (cubrió el ' + c.D + ', debe el ' + c.E + ', ' + est + ')');
    a.debe.push(c.B + ' (el ' + c.E + ', ' + est + ')');
  }
  return Object.keys(p).map(function (k) { return p[k]; }).sort(function (x, y) { return x.nom.localeCompare(y.nom); });
}
function cbEscribirEstadistica(ctx) {
  var ss = SpreadsheetApp.openById(AS_SHEET_ID), h = ss.getSheetByName(CB_HOJA_EST) || ss.insertSheet(CB_HOJA_EST);
  var filas = [['Persona', 'RPE', 'Cambios pedidos', 'Turnos cubiertos', 'Cubiertos ya pagados', 'Le deben', 'Detalle: le deben', 'Debe pagar', 'Detalle: debe pagar']];
  cbEstadisticaDatos(ctx.v).forEach(function (x) {
    filas.push([x.nom, x.rpe, x.pedidos, x.cubiertos, x.pagados, x.leDeben.length, x.leDeben.join('; '), x.debe.length, x.debe.join('; ')]);
  });
  h.clearContents();
  h.getRange(1, 1, filas.length, filas[0].length).setValues(filas);
  h.setFrozenRows(1); h.getRange(1, 1, 1, filas[0].length).setFontWeight('bold');
}
/* Sección para el correo de los lunes */
function cbTextoEstadistica() {
  var h = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(CB_HOJA);
  if (!h) return '';
  var datos = cbEstadisticaDatos(h.getDataRange().getValues()), con = datos.filter(function (x) { return x.leDeben.length; });
  var t = '\n\nCAMBIOS ECONÓMICOS — resumen\n';
  if (!datos.length) return t + 'Todavía no hay cambios autorizados.';
  datos.forEach(function (x) { t += '- ' + x.nom + ': pidió ' + x.pedidos + ', cubrió ' + x.cubiertos + ' (' + x.pagados + ' ya pagados).\n'; });
  t += con.length ? '\nLe deben turnos:\n' + con.map(function (x) { return '- ' + x.nom + ': ' + x.leDeben.join('; '); }).join('\n') : '\nNadie tiene turnos pendientes de pago.';
  return t;
}
/* Mapa fecha|persona cubierta → folio, para la columna "Folio de C/E" de la lista de asistencia */
function cbMapaFolios() {
  var h = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(CB_HOJA), m = {};
  if (!h) return m;
  var v = h.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    var f = v[i], fo = cbFolioTxt(f[CB_I['Folio']]);
    if (!fo || f[CB_I['Estado']] !== 'Autorizado') continue;
    m[String(f[CB_I['D']]) + '|' + _asNorm(f[CB_I['A']])] = fo;   // en D, B cubre a A
    m[String(f[CB_I['E']]) + '|' + _asNorm(f[CB_I['B']])] = fo;   // en E, A cubre a B
  }
  return m;
}
