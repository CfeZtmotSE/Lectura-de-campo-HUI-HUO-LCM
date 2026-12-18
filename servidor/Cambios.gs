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
               'Cubierto',   // v61.3: Cubierto / No cubierto / Sin lista (B entró a cubrir el turno del día D)
               'Nota pago'];   // v72: quién marcó el pago a mano, cuándo y nota   // v61.3: Cubierto / No cubierto / Sin lista (B entró a cubrir el turno del día D)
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
  var peso = {crear: 0, modificar: 0, firmarB: 1, firmar: 1, autorizar: 2, rechazar: 2, cancelar: 3, pago: 4};   // v61: modificar / firmar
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
  if (a.accion === 'firmar') return cbFirmar(ctx, a);
  if (a.accion === 'reactivar') return cbReactivar(ctx, a);   // v86: el supervisor reactiva un cambio vencido
  if (a.accion === 'pago') return cbMarcarPago(ctx, a);       // v72: el supervisor marca el pago a mano         // v61: firmas de A y B después de una modificación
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
/* v64: "erick hernandez zuñiga" → "Erick Hernandez Zuñiga" (los acentos que falten se corrigen con ✏️ en Usuarios) */
function cbNombrePropio(n) {
  var men = {de: 1, del: 1, la: 1, las: 1, los: 1, y: 1};
  return String(n || '').replace(/\s+/g, ' ').trim().toLowerCase().split(' ').map(function (w, i) {
    if (i > 0 && men[w]) return w;
    return w.split('.').map(function (x) { return x.charAt(0).toUpperCase() + x.slice(1); }).join('.');
  }).join(' ');
}
function cbAltaCoberturas(entradas) {
  var u = SpreadsheetApp.openById(AS_SHEET_ID).getSheetByName(AS_HOJA_USR), v = u.getDataRange().getValues();
  var nuevos = [];
  (entradas || []).forEach(function (e) {
    var rpe = String(e.rpe || '').toUpperCase().trim();
    if (e.tipo !== 'Cobertura' || !rpe) return;
    for (var i = 1; i < v.length; i++) { if (String(v[i][0]).toUpperCase() === rpe) return; }
    var fila = [rpe, cbNombrePropio(e.nom), e.pue || '', '', 'cobertura', false, false, '', '', '', '', new Date(), 'Pendiente de alta (cobertura)'];
    u.appendRow(fila);
    var n = u.getLastRow();
    u.getRange(n, 6, 1, 2).insertCheckboxes();
    v.push(fila); nuevos.push(rpe + ' — ' + fila[1] + ' (' + (e.pue || '') + ')');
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
      autorizo: g('Autorizó'), fechaAut: g('Fecha aut.'), autorizo2: g('Autorizó 2'), fechaAut2: g('Fecha aut. 2'), motivo: g('Motivo rechazo'), pago: g('Pago') || 'Pendiente', especial: g('Especial'), modif: g('Modifica'), cubierto: g('Cubierto'), pagoNota: g('Nota pago'), firmoA: !!g('Firma A'), firmoB: !!g('Firma B'),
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
/* v61.9: logos del formato Excel CAMBIO ECONOMICO.xlsx (CFE izquierda, SUTERM derecha) */
var CB_LOGO_CFE = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAAAAAAAD/4QAuRXhpZgAATU0AKgAAAAgAAkAAAAMAAAABAAAAAEABAAEAAAABAAAAAAAAAAD/2wBDAAoHBwkHBgoJCAkLCwoMDxkQDw4ODx4WFxIZJCAmJSMgIyIoLTkwKCo2KyIjMkQyNjs9QEBAJjBGS0U+Sjk/QD3/2wBDAQsLCw8NDx0QEB09KSMpPT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT3/wAARCAEsASwDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD2WiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKq3uoWunQmW8njhT1dsf/roE2luWqK5aTxoLkldH065vcf8tMbE/M/1xVCfxLrO4h5dHsvaWcMw/Imp5kZOvBHcUlef/wDCT6l/0HdGz6YbH8qt23iXW2YCMaVf+0FwAx/An+lHOiViIs7bNFczb+NbZZRDqltcafKenmqSp+hrooJ4riJZIZFdGHDKcg000zWM4y2ZJRRRTLCig1gaj4risNTewjsrq5mRA7CFQ2AaTaJlJRV2b9Fc3/wl8n/QD1T/AL80f8JfJ/0A9U/780cyI9tDudJRXN/8JfJ/0A9U/wC/NH/CXyf9APVP+/NHMg9tDudJRXN/8JfJ/wBAPVP+/NH/AAl8n/QD1T/vzRzIPbQ7nSUVzf8Awl8n/QD1T/vzR/wl8n/QD1T/AL80cyD20O50dHNc5/wl8n/QD1T/AL81WuvHsdqVSTSr6OV/urKoXd9KXMgdaC6nW5ozXLf8Jhef9C9qH/fJ/wAKP+Ewu/8AoX9Q/wC+T/hRzIPbw7nU5ozXLf8ACYXf/Qv6h/3yf8KP+Ewu/wDoX9Q/75P+FHMg9vDudTmjNct/wmF3/wBC/qH/AHyf8KP+Ewu/+hf1D/vk/wCFHMg9vDudTmjNct/wmF3/ANC/qH/fJ/wo/wCEwu/+hf1D/vk/4UcyD28O51OaM1y3/CYXf/Qv6h/3yf8ACj/hMLv/AKF/UP8Avk/4UcyD28O51OaK5zSvFbajqwsJNPntpShc+acYHbj3ro6aaLjNSV0FFFFMoKDRXEa/rralNPZWdx9nsLf/AI/Lsc/8AX1J6Y/pSbsROagrsu6p4reSeSy0NFmmj/1tw5xFCO5J9v8AOa4y71W1jnMhY6re97i4z5Kn0VO4+uB7VSv9T+0RLaWkZt7BD8sQPLn+85/iJ/IVQrFybPLq13Jlu71S9v8AAubmRkHSMHag+ijiqYAHQAfQUtFQYNtu7CkwD1ApaKBF611m9s08oSia3PWC4HmIfwPT8MVt6NqbJL5mhu1vcdZNOlbMcvqYz6+x5+tctQCQQQSGByCDjH/16ak0XCo4s9l0PXLfW7UyQ5SVDtlib7yGtSvLNO1aZn/tS3x/aFqP9KQcC5h7v/vDv+Br0qxvYtQsorm3bdHIu4Gt4u56tGrzrzLJ6GvMdXu2L+IL1JCrPPHaxupwQBknp9BXpM8oht5ZT0RCx/AZryK/kx4es8/fu7mW4b1P8I/kambMsXKyRnfbLn/n6uP+/wA3+NH2y5/5+rj/AL/N/jUNFYnm3ZN9suf+fq4/7/N/jR9suf8An6uP+/zf41DRQF2TfbLn/n6uP+/zf40fbLn/AJ+rj/v83+NQ0UBdk32y5/5+rj/v83+NH2y5/wCfq4/7/N/jUNFAXZN9suf+fq4/7/N/jXQLGZvEWiW0rFxbwRvIXOeeZD19iK5yGJrieOFfvSsEH4nFdDJMP7c168Q/LbQSRxn0OBGKpGkPMw5dQup55Jjc3AMjl8CVgBk59ab9suf+fq4/7/N/jUAGAB6DFLU3M7sm+2XP/P1cf9/m/wAaPtlz/wA/Vx/3+b/GoaKAuyb7Zc/8/Vx/3+b/ABo+2XP/AD9XH/f5v8ahooC7Jvtlz/z9XH/f5v8AGj7Zc/8AP1cf9/m/xqGigV2TfbLn/n6uP+/zf40fart/lW6uNzHA/fN3/GoavaHD9p12xjboZlY/RfmP6CnuON20jvPDUXmeKtTkBLC2ijtlYnPQDP6rXXVy/gVTJYXl63W6uncH2/8A15rqR0reOx7FFe4vMKKKhu7mO0tZZ5mCxxqWYnsBVGzdjn/FeqzL5Wk6ewF5dggtniJO7H04zXnuqXscix2NkSLG3J2k8GV+8h9/5CtHUtQl+yT30hIvNVJCc8x24P6bjx9BXO1hJ3Z5Feq5MKKKs2FhLqNyIYSqgAs8jnCxqOrH2FQYJNuyII43mkWOFGkkY4VUGSfwFaP9gy2+P7QvLWxJ/gkffIP+ArnH44re0XSp9RDQ6JutbEfLLfMMSz+uPQewx7ntXV6d4Q0nTwCLVZ5e8k3zn9eB+FXGFzqp4ZyVzzf+zdMPA1yPd/tWrgVFcaNcQwG5heK7tl5aS3bds+o6r+Ir2BtMsmTa1nAV9DGK53VvCSxE32hZtLyP5giH5H9iP6dKp0y54Sy0PMqK1NVt45YItStYhFHKxjnhHAilHUD0B6j8qy6zascUo2dixYXkmn3sV1DgtG3Know7g+xGR+Nd/wCEbpLLU7jS0Ym2mUXdmT/cbt9R/Q15xXSaRfGG20q+z81ldG3k9TG/I/I7h+NVF2Zvh58sjvPFd19k8NX0mcHyyo/HivNNdAhewtB/y72kakejN8x/nXdeO287T7KyHW7uUTHqM8/zrz/XZhca9eyL93zSq/Qcf0p1Hqa4uV3YoUUVZ0yD7XqtrB/z0lVT9M81mcaV3Yuy+H2t3MdxqWnRSADdG8jZXIzz8vXmmf2NH/0F9M/7+P8A/E12PhvSrLWZtUvr22jnEt2wjLjOAOK3v+EV0X/oHQflWqhfVHZHDOSurWPMP7Gj/wCgvpn/AH8f/wCJo/saP/oL6Z/38f8A+Jr0/wD4RXRf+gdB+VH/AAiui/8AQOg/KjkZX1R+R5h/Y0f/AEF9M/7+P/8AE0f2NH/0F9M/7+P/APE16f8A8Irov/QOg/Kj/hFdF/6B0H5UcjD6o/I860ywtrDU7e7uNU094oH8wqjsWbHIAyvriq8RZPDV9Mx+e7uo4+e+Muf1xXo154c0W1sp5zp0GI0ZzlfQZrzi/wD3WhaXD0MpluGA9yFX9FNTJWMqlN0lrbYy6KKKg5S/aaU11Z/amurW3iLmNTOxBZgATjAPqKk/sZP+gvpn/f1//ia2tDsUurrw/ZTIrx+XLdSKwyDuJxn8FH513X/CP6Vn/kHWv/fpf8K0jC6Oynh+dXPLP7Gj/wCgvpn/AH8f/wCJo/saP/oL6Z/38f8A+Jr1T/hH9J/6Btp/36Wj/hH9J/6Btp/36FP2Zp9TfkeV/wBjR/8AQX0z/v4//wATR/Y0f/QX0z/v4/8A8TXqn/CP6T/0DbT/AL9Cj/hH9J/6Btp/36FHsw+pvyPK/wCxo/8AoL6Z/wB/H/8AiasWFtBpUk13JqVlMyW8ixpC7Fi7LtHUe5r0z/hH9J/6Btr/AN+lo/4R/Sf+gda/9+lo5GNYRp3Viv4UtfsnhqyjxgmMOf8AgXP9a2KREWNAqKFVRgAdqdWq0OyMbRSCuW8azPPDaaRA2HvpQGOeiDr/AJ9q6jNeeeINQL6zq96DxZW4toT6O/H5jLflUzdkZYiVoHL6xerfanLJHxAmIoR2CLwPz6/jVKkAAAA6AYFLXPueRJtu4V1em6M9zNDoUeVLAT6jIOo7rH+GR+J9qxdCijN+11Mu6CzQ3Dqf4iv3V/FiK9F8F6e9vpJvbnm6vmM0jH36f4/jVwV2dOGp871N62t4rW3SCBAkcY2qo7CpaKK3PV2CiiigDzrXLAQ6xrFiowl3b/a4x6OnJ/r+dcUnz42gnPIwM16p4i0XUb3VLO90x4UlhRkYycjB9u461Tj8Na+cbtWt7cekFuox+lZSi2zzqlByk7JnARWF5N/qrSd/92Mmta2069s9A1U3dtJAhWORGkG3LK3b3wTXXjwbdS/8fWv37+yNtH86kXwBpfBmlupm9XlzSUGKOFmtbGdqt39q1nQixysFs12/t8uf6V5+XMhLnqxLH8ea6/V3S3vdaaEER2dolnFk9NxA/wAa5Cpk9TGu23qFavh3Eeptct921gkn/JeP1IrKrV00eXoeqTdDII7ZSf8AabJ/RTSjuZQ3PRvBdr9l8L2YI+ZwZG+pNb1ZdlqGn2thBB9ttv3car/rV7Cp/wC19P6/bbbP/XVa6FZI9mDUYpXLtFUv7X0//n9tv+/q0f2vp/8Az+23/f1ad0VzR7l2iqX9r6f/AM/tt/39Wj+19P8A+f22/wC/q0XQcy7lDxlc/ZfC162eXUIPxOD+ma828Q4jv4bYdLa2iiI99u4/qxrtfGF7b6jFp1hbzxS/aLpAwRg2B07fWuB1e5F3q95cD7skzFfpnA/QCsaj1PPxck3oVKQ5wQOp4FLVzRrcXWt2UJ+60ylvoDk/oDWe5xpXaO78NW4Piq74+Wxto7ZfrgZ/UGuxrz3w54osNNfUJbxbjzrm4Z8rESNvb+Zrb/4T/SP7t1/35NbxaS3PUo1IKO51FFcx/wALA0j+7df9+TR/wsDSP7t1/wB+TT5l3NfbU+509Fcx/wALA0j+7df9+TR/wsDSP7t1/wB+TRzLuHtqfc6ejNcv/wAJ/pP926/78mtrStVg1iz+02u/yyxUFhjOKaaexUakZOyZeooopljJWCRsx6AZryLUZzJoaSt/rL+9knb3CjA/VjXp+vzfZ9BvpR1WB8flXlesfu7PSYf7tpvx7u7H+grOozhxcunkZdFFFYnnG5plo0ukw2y5Emp3ix/9s4+v4bm/SvWYo1ijREACqNoA7AVwXhu236/pEBHFpYecR/tPyf8A0MflXoHSt4LQ9XCxtG4tFFFWdQUUUUAFFFFABSE4Uk9BS1R1q6+xaNdz944mP6UCbsmzzLUrgyaPeT55vdRJHuqDI/mKwa1NW/c6bpNt3EDTsPd2/wABWXXNLc8So7yCr9lqptLJ7RrO1uImkEhEyk4YDH8s/nVCilexCbTujU/tiH/oDaZ/37P+NH9sQ/8AQG0z/v2f8ay6KLsvnkan9sQ/9AbTP+/Z/wAaP7Yh/wCgNpn/AH7P+NZdFF2HPI1P7Yh/6A2mf9+z/jU1jqMN3fW9sNG0z99KqcRnjJwe/pmsWtTw6Maws5+7bRSTn22qcfqRTTdxxlJtJlnTjCnim5uIY1WC1E0yKOihVOP1xWCM8Z6961dNJj0jVrk9WjSAH3dsn9FNZdD2FJ6L7wqSCeW1nSaCRopU+66nketR0UiNjT/4STWP+gjP+Yo/4STWP+gjP+YrMoouyuaXc0/+Ek1j/oIz/mKP+Ek1j/oIz/mKzKKLsOaXc0/+Ek1j/oIz/mKP+Ek1j/oIz/mKzKKLsOeXc6PR9c1KZ7x7q8llhgtJHKvjBOMD9TXeeELb7L4YskPVk3n8ea8201CNB1Fh964litlPrk5P8q9dtYRb2kMI4CIF/IVtT7nfhLt3fYmooorQ7jF8XPs8L35H/PMD8yBXmmvHF1ar2WygH/juf616V4w58K3/APuD+YrzPX/+P23P96zgP/jgrKoefjNzNpH+4fpS0jfcP0rI4Eel+Gox/wAJbqZ/54wxRD/vkf8AxNdfXKeGSP8AhKtcH97y2H5H/GurrojsezQ+AKKKKo2Ckpax/EmtPotnFJBEJppZRGkZOM5ovZEykoq7NiiuWHi28t+L7QryPB5aIb1H5VPD450aRtss727/AN2aMrilzIhVod7HRVzfjq4MXhuSNThp5FjH4n/61a1trOnXigwXkD56YkGawPFzLdapotlkFZJ/MbB7L/k0m9BVZLkdmcP4kI/tuWJfu26RwD22qP6k1l1Nd3Bur24uP+esrv8AmeKhrnerPHk7thycADJPAA71L9luP+eE3/fBq54fjWTXrQtwkb+a30Qbv6V1WiaPq+taZHfHXLqHzixCAnAGaqMbmlOk57HE/Zbj/nhN/wB8Gj7Lcf8APCb/AL4Nejf8Ijq3/QxXf6/40f8ACI6t/wBDFd/r/jT5Ga/VZdmec/Zbj/nhN/3waPstx/zwm/74Nejf8Ijq3/QxXf6/40f8Ijq3/QxXf6/40cjD6rLszzn7Lcf88Jv++DWjYRSWukatcujIWjS3QsCM7myf0Wu1/wCES1b/AKGK7/X/ABrP13wteQ6TPcXutT3EcC7wjjIz0Hf3o5GtQ+ryim7M5eT9z4XhXvc3bP8AUIoUfqxrMrT1jMVnpdt3jtRIw9C7Fj+hFZlSznnvYK0LbQtQu7aO4hiTypM7WaVVzjjuazicAn0Ga7bTNEt9S1u3sLyISQ2NggZc/wAbcn9SaIq5dKHO7HP/APCM6n/zyh/8CI/8aP8AhGdT/wCeUP8A4ER/416H/wAILoP/AD5D/vo0f8ILoP8Az5D/AL6NX7NnT9TZ55/wjOp/88of/AiP/Gj/AIRnU/8AnlD/AOBEf+Neh/8ACC6D/wA+Q/76NH/CC6D/AM+Q/wC+jR7Nh9TZ55/wjOp/88of/AiP/Gj/AIRnU/8AnlD/AOBEf+Neh/8ACC6D/wA+Q/76NH/CC6D/AM+Q/wC+jR7Nh9TZyen6e8EmjabNs8x7t7iVUcNgDgZI/GvTR2rHsPC2laZdLc2dqI5VBAbJ4rYrSMbHXRpuCsFFFFUbGX4liMvhy/UDJ8lj+XP9K8u1v500yXs9ig/FSy/0FewXESz20sTfddSp/EV5FfxMdAsy337S4ltZB3GfmH6g1nUOHFrr5GRSEZBHqMUtFYnnHoHhu7H/AAk8MpPy3+nxsD6soAP/AKCa7nrXkmlXcv2CKWHm60qQzIvd4W++PwPP0Jr1HT76HUbGK6t2DRyLn6ex963g7o9XDTTVi1RRRVnUIK4jxFqKT+JA5ObfSIWnk9DIfur9c4/Wug8Q65FotlkDzLqT5YIl6s309K831iZrW3/s8vvupJPPvXBzmTsn/Ackn3NROVjkxNRJWM2K+u4XMkd1PHIx3MUkIyTyaup4k1MLiS4Sdf7s8auP1rLorG7R5nM11N7Tbu21fUYba60qy2uSXlizGVUDJbj2BNRaPNi8vbwF/LtraV4g5ztz8q/j8wo0y3ki0yWWNSbi/b7Hbj2ON5/kv51Ncollp2sLGcoZorNWHfbkt+e3P41XmbK9k36nPgYAHoMUtFFQYGpo37uDU7nvHaMin3chR+hNep+Hrf7LoFlFjG2FSR7kZP8AOvMtMtzJopiH3r2+igGOpCjJ/VhXriYVFUDAAramj0cIuo+iiitDuCiiigArmfHkzL4dNuh+e6lSID1yf/rV01cn4rkE2v6Lat91ZGuHHsoz/wCymplsZVn7j8zhPEUivr10q/ciYRL9EAX+lZtPmlM08sp6yOWP4nNMrnerPGk7tliwtzeahbW//PWVVP5/4Zr0fwcoub7WL/8A563Plr/urXC+HAE1U3LfdtYZJz+C4H6mvRPBVsbfwxbFvvy5lP4mtKa1OvCK8kzoKKKK2PTCiiigAooooAKKKKACiiigANec63prJrOq6eB/x/Ri6t+Osi8kfj83516Ma5zxhpstzYxX1mD9rsW81Mdx3H6Z/Cpkrowrw5o+h5QDkA+vNLWlrNtH5qX9ouLS8y6gf8s3/iQ/jz9DWbWD0PIkrOxLaXUtjdR3Fu22SM5B9fY+oPTFdVompywStPogVlc7ptMdsEHuYz3H05HTBrkKPQ9wcgjtQpWKhUcHdHqK+OrNflurO9t5R1Ros4NRT+L7q8jI0nS5sY5nuv3cae/+SK4GLXNUhUJHqN0AOxkJ/nUFzfXV7j7XdTT46CSQsB+FX7RnS8XJrc173VhbzyTpc/bdTfhrvH7uEekfr6Z4A7Vg5JJJJJJySec0UVDdzllNyeoVPZ2kl/eRWsOPMkOAT0UdyfYDJ/CoACSAASScAAZzXS2GlTxEaVbAf2ldr/pTjkW0X936nqfwFCVxwjzM1/D9vFPdy6kqn+ztLiMVqD/EQMs/1PJ/EelczfyMmgWCN964mmuW9+ij+td/r0UOheCbi3txtRYvKX1O44J+vJNefa/+6ntLX/n3tIkI9CRvP/oVXJWVjprrkjbrYy6KKQ5wcdccVmcZ2Hh638y98O2+PuiW7b8Sdv6KK9JrjfDNt/xVNwMfLYWcVsPY4Gf1Brs66IKyPXw0bRCiiiqOgKKKKAEHWuC8R3O7xHqU2ciysCin0Zzj/wBmNd7Xler3Pm2utXOf+Pq+WFT/ALKAn+oqJvQ5cU7Rsc3RRRWB5Rt6JZT3OkasbWMyTSLHCFBAOCcnr7Curtdd1u0tYoE0D5Y1Cg+eOcV5xgHrRgegqoytsbQrOC0PTf8AhJte/wCgAP8Av+KP+Em17/oAD/v+K8ywPQUYHoKfOy/rU+7PTf8AhJte/wCgAP8Av+KP+Em17/oAD/v+K8ywPQUYHoKOdh9an3Z6b/wk2vf9AAf9/wAUf8JNr3/QAH/f8V5lgegowvoKOdh9an3Z6ZH4s1QalaWl1pKwG5fapMufr09K63rXnvh21zrWh22OLazadvZnJP8AhXoZrWLbWp30JOSu2FFFFUbhQaKKAOA1/Rl0WadzC82i3hzNGn3oH7OvoR/9auR1HTJLAo4dZ7SXmG4T7sg/oR6GvapI1mjaORQyMMEEcGuO1Hwnc6e00uiFJbeXmWxmGUb6Z7/kfes5Q7HDXw99YnnVFbV3YaeZjHJ9o0m47xToZIj9GHIH51D/AMI9eSc20tndL2MNypz+Bway5WcLpvbcy6K0/wDhG9X/AOfCX6hlP9aX/hG79OZxbW69zNcouP1zRZ9hckuxl1JbW013OsFtE0srdFUcn/Ae9acem6fE4Wa9kvZT0hsYyc/8DP8AQV0mneHNSv4TEIU0bT2+8iczS/7zHn88fSmotmkKMpOxj6bp7W10LbTgt5qx6yr80Vr9D3YevQdua9A0DQIdDtCoJluZDummbkufrU+l6RaaPaiCziCL3bux9zV6toxsejRoqGr3OW8dkz2djYL966ulT8O/8xXn2t3H2nXL6VTlWmYL9BwP0ArtfFeoW8HizSxdSbIbdGlJA3YY5xwPdRXIf2dph5OuISeSfsr8/rWc9WcmJvKTSMurelQfa9Xs4COJJkB+mcn9Aas/2bpn/QcT/wABX/xqzYJpumXX2xNVWeSKN/LjFu65cqQOT0wTUJanPGDur7HZ+CP38ep3xHNzdtj6Dp/M11NYXg62+zeGLQHq6+Yf+BHNbtdEdkevSVoIKKKKZoFFFFAEF7MLaynmJx5cbNn6CvI9RcpoOmRn70zS3Le+5sD9BXo/jO5+zeF7wg4Z18tfqa4C+TTL9bUjVlhWG3SEIbZ2wQOeR6nNZT7HDind28jBorU/s3TP+g4n/gK/+NH9m6Z/0HE/8BX/AMayszh9nIy6K1P7N0z/AKDif+Ar/wCNH9m6Z/0HE/8AAV/8aLMPZyMuitT+zdM/6Dif+Ar/AONH9m6Z/wBBxP8AwFf/ABosw5JGXRWp/Zumf9BxP/AV/wDGj+zdM/6Dif8AgK/+NFmHJIy6VEMjqi8sxCgfWtP+zdM/6Dif+Ar/AONTWNrpVrfQXEmsLIsThygtXG7HOPxp2Gqbvqdj4YhEnibVZh923WO1X/gIGf1Brrq5fwIhfSbi8f8A1l1cvIfz/wD111Fbx2PVoK0EFFFFUbBRRUbXEMcixvKiu33VLAE/QUASUUUUAQ3Frb3cZjuYY5UP8LqCP1rFuPBGiXB3fY/LP/TNyv6ZrfpaTSZDhGW6OXPw+0fOf9IA9BJx/KpofAuiQtuNs0hH99yf610CyLJnYytjg4OcU6lyolUaa2RVtNOs7BdtpbRQg/3EAzVqmrIjjKMGHqDmmRXEU+7yZUk2na2xgcH0NUaKy2JaKKKBleaxtbh981tDI+PvPGCf1qP+ybD/AJ8rb/v0v+FTm6gBIM0YI6gsKejLIoZWDKehByKWhNosq/2TYf8APlbf9+lo/smw/wCfK2/79LVymtIqEBmUFuACetOyDlXYERYkVEUKijAAHAp1FFBQUUU15EjxuYLngZOM0AOoopryLGAXYKD3JxQAPGsg2uoZfQjNR/Zbf/nhF/3wKmooFZEP2S3/AOeEX/fAo+yW/wDzwi/74FKbmFSVaWMEdQWHFH2iHYX81Ng6tuGKWgvdE+y2/wDzwi/74FH2W3/54Rf98CpqKY7Ih+y2/wDzwi/74FH2W3/54Rf98CpqKAsiH7Lb/wDPCL/vgUfZbf8A54Rf98CpGdUwGYKTwMnrTqAsiH7Lb/8APCL/AL4FH2W3/wCeEX/fAqQuqsFLKGPQE8mlJCgkkADuaAshERY1CooVR2AwKdTVdXUMpDA9CDmnUDCims6oQGYAnoCetOoAp6perp2mXN0wz5UZYD1PYficCuLsvCUmt6Q+qXtxK1/cgyR8gAf3R9D+gNdN4ujaXwvfLGCSEDcegIJ/QGs+HxPZad4RtbmOSOSRYkjWEPglgACPbGDzUO19TnqcrlaeyRN/bT+HdCsk1jdLfMNgjj+ZnI7/AJY/E1a0zxLa6lZXUypJE9qCZopBhlwM/wBDWO8/2nxvpcl6gh3WXmJGxztc7sj6j+lZ97drJd+KL23IMAhSDcDwzHC/j0NF2iPauO221jYj8e6ezQFoLmOKU4MrL8qn09+3T1q7pfim31S5uIBBPA8CeYRKuCy+uO3asC5s02eFdNKghsSyLjg4AY/n81Pef/iZ+Kb3/njAIVPvjH81ou+olUmt3/Vi3pWrabpGhfbLdLuT7bcMUjcBpJH6HAHbir9n4nttQsr5zFPbyWiFpY5FwwGD0/LvWEunRXWhaNZW98LbVI4/tMCnPIbk89v/AK3So31e5l8Kayl+I/tUDLC0qAfOScdupGDzSTaBVHHR7WNG01TTdB8LW32f7V/pW7yUwpmJJ6+nHH6dat+GdT05dHljs45YfsgJmjlHz+uT6k4P5dqy7WKO38V6NBckKkOnr5e7oXwc/j1/Kq11drJe+KL63IMAhWEMp4Zjhf6Gi7QKbWvysa8fjuxk+zsLe5CSsEeQp8qN6E9+OeO1dNI4jid26KCa4e/tVi8P+HNPUANcTxs2B68t/wChV1XiCf7N4fvpe4hYD6kYH86pN9TWE5WfN0OG0HQ9I1eye71S98meSViFEyrxn0Pvmuml1mw8MW9vptrFPdsse4JEAzBeTuJ/Os/Q/BOm3ei2lxdJKZpYw7EPjryP0xVeJb6PxTrDWc9rbtCqAmdScRgcY9sAZ/CpV0kYRvTina1zopvFNhFoceqbmaGThEA+Yt/d+vB/KsKTWIvEPifRUSKWJoHkeWKVcFSACP5VSt7aO3ufD0UlxFNbyXEswkQfIWyMDn0Ix+NW71luvFmrzWmC9tp7jcv9/H8+cfhQ22OVSUkvXY1P+E2sTeiEQzmAyeV9q2/u931qbVPF1ppV7LayRyvLGgbCgHcT2HvjmuVgtLu58LWds+oWENpM+I1ZTv37icfXNbuiQreeMtavHXJg2woSOnGD/wCg/rTTbKjUnKyLF74ztbO6MRtbmQxBTcNGoIhJ7E+oqDxBIt/r/h6GI7keQz8dCBgj9AawdU1K+1LRby9FxbW9rLL5QgRBvl57n6c/hW3bw7vHNnB2sbAA/Xp/7MKV29Bc7lp5o6TUtRg0qxku7liI0GTgZJ9hXGapr8XiKfS7NIJYWN4jvHKuCV7H6EE1q+NSpj0uKYgW73ieaT0x7+2Car6g0V34/slgKu9vbszY55wcA/mD+NOT1sVVk23H0Ll541srS9kg8m4kjhYJLOi5RD9a6JHWSMMpBUjINea6dDdyeFJQ1/YwWk0rLL5qneHz39+AfpXfR503Ql3sGNvb8kd9q/8A1qcW3uVSqSd7nCWGm6Treoanc6peiBjcsIwJlTIz6H8Kva1pllY6FZWGmymaK8vVO8uG3djyOMdKg8N6LoN3o0dxqkkP2mRmJDXGw4zjpn2zWhf29t/b3h7T7DBtod8y7W3DA5HPflTUpaGEV7l+rNDUvGFnpt49ssE8/kAec0S5WL0zVrU/Elnptnbz/NO1yAYY4hlpM+g9OR+dchYLenT9Xb7ZZQQyTyJc+epL5PHb6n8c1e06GO08U6dDdTIVttOBicnCtyeRn2J/KmpNlqrJ/P8AA0bnxhC3h24vbWOVJ0YxbGXJjcg4JHpx/SoNL8VQafoNg9+twWmLhpHHJI5Le4+b9Kg1/UNPuvCl7PpcYT7VcLHI+zbvYHOff61Le2kdz4v0WxYK8Nrb+YR1HHT9VFF3fcHKfNdP+rkr6jYa7qWitNDdxzFnlhT5QBtPVvb5e1Tz+N9PgvDCI53hR9j3Cr8in69/89ap6gzTeMr14vvWenMVx/eIyP8A0KmaHdaRaeEbGC+CTC7lKmMLvLPuOMj8APyou7jU5Xaual29jP4xtFlM/wBqtrdpVII8oKcg575/+tWVq/jS0vNKvreKOdVkjaOOZlwsh6HH4HP+FQXzNJqviW4hGBb2iwLjsCBn+RqPVmtj4I0ezhZTJO8e0A8553H8zj8aTb1FKo7O2n6mtHrsHh/S9OsvImuLg2yu0cS5KjHJP45rQfxTYJoS6rl/JfhUx8xb+7j14rD1LUr2W+1IWU9tZQaegVpGQNI/HQZ9xj8qzrWJYrLwtFOQIZJ3kbPQncNuf896d2tA9rJOyL82sx+IfEeixRxywvDK8kkci4ZSACPzAruMVyUJhvfiO7xEMLW1wxH97OPzw2PwrrSaqJtSTd7sayLIhVgCrDBB71g2/grR7W9F0sDEq25UZsqp+n+NdDR1ptJmjgpWujL1jQLLXEjF5GSyfddThh+NRjwzpy6QdNWIi2ZgzAMQWPqT+ArYooshckb3sUX0i1k1C3vGQ+fboUjOeAOnT8art4csGgvIij7bx983znLHOfw5rWooshuEX0MfUfDOnanbwxXETL5ACxsjYZQO2e4+tIPC2mDSv7OELC3L72Acgs3qTWxRzSsL2cb3sZer+HrLWo41u4zmP7rIdpHtTR4a05dIbTUiK2zMGYBiCx65J/AVr0U7ByRvexQm0i1uLi0mdCWs/wDU8kBeB+fQVLf2MOpWUlrcAmJ8bgDgnBz/AEq1RRYrlRFBCltBHDGMJGoRR6AcCsvVvC+naxcrcXUbeYBglG27h6GtmihpMTimrNGVqPhzT9SsYbSWHbFD/qwh2lfpRpnh2w0iSR7OLYZFCtlieB9a1aKVluLkje9jCtPCGlWeofbIoT5gbcqliVQ+oFaNhpVtpzXDW6kNcSGSQk5yxq5RQkkNQitkc8fBWjtNNKbdt0rbvvnC8549K1IdKtoNTmv0VvtEyhHYnjAx27dBV2iiyBQitkUdV0q21izNtdpuQkEEHBB7EH1qrpnhnTtJuRcWkTLKE2bi5OR1/Otiii3UHCLd7GEfCGlHU/txtzvLbym75N3rj/IrWubaO7tZbeUExyqUYA44PBqeinoCglc5v/hAtE/54Sf9/WrRg0Gyt7q3uI4mElvD5EZLHhfp+J5rToxSskJU4rZGFdeEdKvNRN5NAxkJ3MobCsfUipdX8N2Gt+WbuNt0fCsjYOPT6VsUUWQezjroZVx4e0+50hdNaHbbJyqqcFT659eT+dOs9AsrG4inhRvNihECsWJ+UVp0UWHyR7FGHSrW31C4vUQ+fcALIxOcgdOPwFULPwjpVjqP2yGBvMB3KC2VQ+wrdop2E4RfQz4NGs7drspGT9sJMwY5Ddf05NZ1t4K0i1kSRIXLxyCRWZzkEcgfSugo5pWQOnF2ujFvPCWl39+15cQFpXGGG75TxjOPWn3XhrT7zTIbCSNhDD/qyG+ZfxrYoosg9nHXQytL8Pafo8zyWcRR3UIxLE8D61q0UUWsVFJaJBRRRTGFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAf/9k=';
var CB_LOGO_SUTERM = 'data:image/jpeg;base64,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';
function cbHtmlBoleta(c, fir) {
  var v = function (x) { return '<span class="v">&nbsp;' + cbEsc(x) + '&nbsp;</span>'; };
  var img = function (s) { return s ? '<img src="' + s + '">' : ''; };
  var boleta = '<div class="bol"><table class="enc"><tr><td class="lg"><img src="' + CB_LOGO_CFE + '" style="height:90px"></td><td>' +
    '<div class="c b">ZONA DE TRANSMISION MONTERREY ORIENTE</div>' +
    '<div class="c b" style="margin-top:6px">BOLETA DE CAMBIO ECONOMICO</div>' +
    '<div class="c b" style="margin-top:8px">SUBESTACION HUINALA</div></td>' +
    '<td class="lg" style="text-align:right"><img src="' + CB_LOGO_SUTERM + '" style="height:80px"></td></tr></table>' +
    '<div class="b" style="text-align:right">N&ordm; ' + cbEsc(c.folio) + '</div>' +
    '<div style="margin-top:4px">ING. JOS&Eacute; GUADALUPE GARC&Iacute;A JR RAMOS<br>SUPERINTENDENTE DE ZONA III</div>' +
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
    '.c{text-align:center}.b{font-weight:bold;font-size:12pt}.enc{width:100%;border-collapse:collapse}.enc td{vertical-align:middle}.enc .lg{width:130px}' +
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
/* v72: un supervisor marca a mano el pago de un cambio autorizado (Pagado / Sin pagar / Pendiente).
   El valor va en a.op (queda dentro de la prueba firmada con su llave); la nota es opcional. */
function cbMarcarPago(ctx, a) {
  var u = cbUsuario(ctx, a.rpe);
  if (!u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien marca el pago no es supervisor activo: ' + a.rpe};
  if (!_supVerificar(a, ctx.usr)) return {msg: 'pago RECHAZADO por el servidor (llave/prueba): ' + a.rpe};
  var val = String(a.op || '');
  if (['Pagado', 'Sin pagar', 'Pendiente'].indexOf(val) < 0) return {msg: 'valor de pago inválido: ' + val};
  if (!Array.isArray(a.ids) || a.ids.length !== 1) return {msg: 'lista de cambios inválida'};
  var i = ctx.por[String(a.ids[0])];
  if (i === undefined) return {espera: true};
  var f = ctx.v[i];
  if (f[CB_I['Estado']] !== 'Autorizado') return {msg: a.ids[0] + ': solo se marca el pago de cambios autorizados'};
  var sup = cbSupervisor(a.rpe), quien = sup ? sup[1] : String(u[1]), nota = String(a.motivo || '').trim().slice(0, 300);
  var txt = val + ' · marcado por ' + quien + ' (' + _asF(new Date()) + ')' + (nota ? ': ' + nota : '');
  ctx.h.getRange(i + 1, CB_I['Pago'] + 1).setValue(val);
  ctx.h.getRange(i + 1, CB_I['Nota pago'] + 1).setValue(txt);
  f[CB_I['Pago']] = val; f[CB_I['Nota pago']] = txt;
  return {cambio: true};
}
/* v86: un supervisor reactiva un cambio Vencido: vuelve a quedar pendiente de firma(s) por 48 horas (aunque el turno ya haya pasado) */
function cbReactivar(ctx, a) {
  var u = cbUsuario(ctx, a.rpe);
  if (!u || String(u[4]) !== 'supervisor' || !u[5]) return {msg: 'quien reactiva no es supervisor activo: ' + a.rpe};
  if (!_supVerificar(a, ctx.usr)) return {msg: 'reactivación RECHAZADA por el servidor (llave/prueba): ' + a.rpe};
  if (!Array.isArray(a.ids) || a.ids.length !== 1) return {msg: 'lista de cambios inválida'};
  if (isNaN(Date.parse(a.ts))) return {msg: 'fecha inválida'};
  var i = ctx.por[String(a.ids[0])];
  if (i === undefined) return {espera: true};
  var f = ctx.v[i];
  if (f[CB_I['Estado']] !== 'Vencido') return {};   // reenvío o ya no está vencido: se ignora
  var est = String(f[CB_I['Modifica']] || '') ? 'Pendiente firmas' : 'Pendiente compañero';
  var vence = new Date(Date.parse(a.ts) + 48 * 3600000).toISOString();
  var sup = cbSupervisor(a.rpe), quien = sup ? sup[1] : String(u[1]), nota = String(a.motivo || '').trim().slice(0, 300);
  var txt = 'Reactivado por ' + quien + ' (' + _asF(new Date(Date.parse(a.ts))) + ')' + (nota ? ': ' + nota : '');
  ctx.h.getRange(i + 1, CB_I['Estado'] + 1).setValue(est);
  ctx.h.getRange(i + 1, CB_I['Vence'] + 1).setValue(vence);
  ctx.h.getRange(i + 1, CB_I['Motivo rechazo'] + 1).setValue(txt);
  f[CB_I['Estado']] = est; f[CB_I['Vence']] = vence; f[CB_I['Motivo rechazo']] = txt;
  return {cambio: true};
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
/* v74: ¿la persona (rpe) trabajó el turno t del día "fecha"?
   - Basta su registro en ese día y turno (ya no se exige el texto «Cubre a»: con puestos temporales el rol que cubre
     puede estar a nombre de otro, p. ej. Mario trae el rol de Tijerina).
   - Nocturno (turno 1 del día X = 23:00 del día anterior a 07:00): también cuenta su registro en el VESPERTINO del día
     anterior, porque quien dobla turno se registra una sola vez a las 15:00 y se sigue de largo. */
function cbEntro(asis, fecha, t, rpe) {
  var turno = AS_TURNOS[+t][0], r1 = String(rpe).toUpperCase(), F = cbFechaCelda(fecha), Fant = _asMasDias(F, -1);
  for (var k = 1; k < asis.length; k++) {
    var r = asis[k], fr = cbFechaCelda(r[0]);
    if (String(r[5]).toUpperCase() !== r1) continue;
    if (fr === F && r[1] === turno) return true;
    if (+t === 1 && fr === Fant && r[1] === AS_TURNOS[3][0]) return true;
  }
  return false;
}
function cbEntroPagando(asis, c) { return cbEntro(asis, c.E, c.tB, c.rpeA); }     // A trabaja el turno de B el día E
function cbEntroCubriendo(asis, c) { return cbEntro(asis, c.D, c.tA, c.rpeB); }   // v61.3: B trabaja el turno de A el día D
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
