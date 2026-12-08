/**
 * Postventa.gs  -  "Seguimiento Tramites Casas-PV" ← Help Desk (área POSTVENTA)
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026
 *
 * Qué hace el botón "Actualizar tickets":
 *  1. Mantiene la hoja "TICKETS HD" con todos los tickets de POSTVENTA (Contraloría) y los
 *     datos de su formulario: titular, desarrollo, condominio, lote, producto, tipo de trámite…
 *     Esa hoja la llena solo la herramienta: no se captura nada a mano.
 *  2. En "Seguimiento" agrega la columna "# TICKET HD". El especialista escribe ahí el número
 *     del ticket UNA vez y la herramienta llena "ESTATUS TICKET HD" y "ÚLT. RESPUESTA HD".
 *     No toca ninguna otra columna de Seguimiento.
 *  3. Deja evidencia en "BITÁCORA HD".
 */

var AREA_HD = 190;                    // POSTVENTA
var HOJA_TICKETS_HD = 'TICKETS HD';
var HOJA_SEGUIMIENTO = 'Seguimiento';
var FILA_ENC_SEGUIMIENTO = 1;
var HOJA_CONFIG = 'CONFIG HD';
var HOJA_CACHE = '_HD_CACHE';
var MAX_DETALLES_POR_CORRIDA = 60;

var ENC_TICKETS_HD = ['# TICKET', 'FECHA DEL TICKET', 'FORMULARIO', 'ASUNTO', 'NOMBRE DEL TITULAR', 'DESARROLLO',
  'CONDOMINIO', 'LOTE', 'PRODUCTO', 'TIPO DE TRÁMITE', 'MOTIVO DE SOLICITUD', 'DOCUMENTACIÓN SOLICITADA',
  'DIGITAL / FÍSICO', 'SEDE DE ENVÍO', 'FECHA DE CONTRATACIÓN', 'SOLICITANTE', 'CORREO SOLICITANTE', 'AGENTE',
  'ESTATUS', 'ÚLTIMA RESPUESTA', 'ÚLTIMO EN RESPONDER', 'FECHA DE CIERRE', '¿EN SEGUIMIENTO?', 'DESCRIPCIÓN', 'SINCRONIZADO'];
var COLS_SEGUIMIENTO = ['# TICKET HD', 'ESTATUS TICKET HD', 'ÚLT. RESPUESTA HD'];

/* ===================== Menú ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎫 Help Desk')
    .addItem('🔄 Actualizar tickets ahora', 'actualizarTickets')
    .addItem('📋 Ver tickets de Help Desk', 'verTicketsHD')
    .addItem('📋 Ver bitácora', 'verBitacora')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('⚙️ Administrador')
      .addItem('1. Guardar token', 'hdGuardarToken')
      .addItem('2. Probar conexión', 'hdProbarConexion')
      .addItem('3. Preparar hojas', 'prepararHojas')
      .addItem('4. Activar actualización automática (cada hora)', 'activarAutomatico')
      .addItem('5. Desactivar actualización automática', 'desactivarAutomatico'))
    .addToUi();
}

function verTicketsHD() { var h = SpreadsheetApp.getActive().getSheetByName(HOJA_TICKETS_HD); if (h) SpreadsheetApp.getActive().setActiveSheet(h); }
function verBitacora() {
  var h = SpreadsheetApp.getActive().getSheetByName('BITÁCORA HD');
  if (h) SpreadsheetApp.getActive().setActiveSheet(h); else hdAviso_('Bitácora', 'Todavía no hay actualizaciones registradas.');
}

/* ===================== Preparación ===================== */

function prepararHojas() {
  var ss = SpreadsheetApp.getActive();
  var c = ss.getSheetByName(HOJA_CONFIG);
  if (!c) {
    c = ss.insertSheet(HOJA_CONFIG);
    c.getRange('A1:C1').setValues([['PARÁMETRO', 'VALOR', 'PARA QUÉ SIRVE']]).setFontWeight('bold');
    c.getRange('A2:C2').setValues([['IMPORTAR TICKETS CREADOS DESDE', new Date(2026, 10, 1),
      'Solo se traen a "TICKETS HD" los tickets creados a partir de esta fecha (los que ya estén se siguen actualizando).']]);
    c.autoResizeColumns(1, 3);
  }
  hojaTicketsHD_();
  columnasSeguimiento_();
  cache_();
  hdAviso_('Listo', 'Hojas preparadas: "' + HOJA_TICKETS_HD + '", "' + HOJA_CONFIG + '" y columnas nuevas en "' + HOJA_SEGUIMIENTO + '".');
}

function config_() {
  var c = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var cfg = { desde: new Date(2026, 10, 1) };
  if (c && c.getRange('B2').getValue() instanceof Date) cfg.desde = c.getRange('B2').getValue();
  return cfg;
}

function hojaTicketsHD_() {
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(HOJA_TICKETS_HD);
  if (!h) {
    h = ss.insertSheet(HOJA_TICKETS_HD);
    h.getRange(1, 1, 1, ENC_TICKETS_HD.length).setValues([ENC_TICKETS_HD])
      .setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff').setWrap(true);
    h.setFrozenRows(1); h.setFrozenColumns(1);
  }
  return h;
}

function columnasSeguimiento_() {
  var h = SpreadsheetApp.getActive().getSheetByName(HOJA_SEGUIMIENTO);
  if (!h) throw new Error('No encontré la hoja "' + HOJA_SEGUIMIENTO + '".');
  var mapa = hdMapaColumnas_(h, FILA_ENC_SEGUIMIENTO);
  var enc = h.getRange(FILA_ENC_SEGUIMIENTO, 1, 1, h.getLastColumn()).getValues()[0];
  var ultimo = 0; enc.forEach(function (x, i) { if (String(x).trim() && String(x).trim() !== '.') ultimo = i + 1; });
  COLS_SEGUIMIENTO.forEach(function (n) {
    if (mapa[hdNormalizar_(n)]) return;
    ultimo++;
    if (ultimo > h.getMaxColumns()) h.insertColumnAfter(h.getMaxColumns());
    h.getRange(FILA_ENC_SEGUIMIENTO, ultimo).setValue(n).setFontWeight('bold').setBackground('#d9e7f5');
  });
  return h;
}

function cache_() {
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(HOJA_CACHE);
  if (!h) { h = ss.insertSheet(HOJA_CACHE); h.getRange('A1:C1').setValues([['idTicket', 'firma', 'conv']]); h.hideSheet(); }
  return h;
}

/* ===================== Proceso principal ===================== */

function actualizarTickets() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) { hdAviso_('Help Desk', 'Ya hay una actualización en curso. Intenta en un minuto.'); return; }
  var inicio = Date.now(), ss = SpreadsheetApp.getActive();
  var res = { tipo: esAutomatico_() ? 'Automática' : 'Manual', nuevos: 0, actualizados: 0, cambios: 0, segundos: 0, detalle: '' };
  try {
    var cfg = config_(), hoja = hojaTicketsHD_(), seg = columnasSeguimiento_();
    var hdTickets = hdListarTodos_({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [AREA_HD] });
    var porId = {}; hdTickets.forEach(function (t) { porId[t.idTicket] = t; });

    // Tickets que el especialista ya ligó en Seguimiento
    var mS = hdMapaColumnas_(seg, FILA_ENC_SEGUIMIENTO);
    var cT = hdCol_(mS, COLS_SEGUIMIENTO[0], true), cE = hdCol_(mS, COLS_SEGUIMIENTO[1], true), cR = hdCol_(mS, COLS_SEGUIMIENTO[2], true);
    var nSeg = Math.max(seg.getLastRow() - FILA_ENC_SEGUIMIENTO, 0);
    var segT = nSeg ? seg.getRange(FILA_ENC_SEGUIMIENTO + 1, cT, nSeg, 1).getValues() : [];
    var enSeguimiento = {};
    segT.forEach(function (r) { var n = parseInt(String(r[0]).replace(/[^0-9]/g, ''), 10); if (n) enSeguimiento[n] = true; });
    var faltan = Object.keys(enSeguimiento).filter(function (n) { return !porId[n]; }).map(Number);
    if (faltan.length) hdTicketsPorNumero_(faltan).forEach(function (t) { if (t.toIdDepartment === HD.DEPTO_CONTRALORIA) porId[t.idTicket] = t; });

    // Hoja TICKETS HD actual
    var nEnc = ENC_TICKETS_HD.length, nFil = Math.max(hoja.getLastRow() - 1, 0);
    var actual = nFil ? hoja.getRange(2, 1, nFil, nEnc).getValues() : [];
    var filaDe = {}; actual.forEach(function (r, i) { if (r[0]) filaDe[r[0]] = i; });

    var desde = hdSoloDia_(cfg.desde);
    var nuevos = Object.keys(porId).map(function (n) { return porId[n]; }).filter(function (t) {
      var f = hdFecha_(t.dateCreationDB);
      return filaDe[t.idTicket] === undefined && ((f && f >= desde) || enSeguimiento[t.idTicket]);
    }).sort(function (a, b) { return a.idTicket - b.idTicket; });
    var pendientes = Math.max(nuevos.length - MAX_DETALLES_POR_CORRIDA, 0);
    nuevos = nuevos.slice(0, MAX_DETALLES_POR_CORRIDA);

    // Caché de conversación
    var cH = cache_(), cV = cH.getLastRow() > 1 ? cH.getRange(2, 1, cH.getLastRow() - 1, 3).getValues() : [];
    var cache = {}, cFila = {};
    cV.forEach(function (r, i) { cache[r[0]] = { firma: r[1], conv: r[2] ? JSON.parse(r[2]) : {} }; cFila[r[0]] = i + 2; });
    var seguidos = Object.keys(porId).filter(function (n) { return filaDe[n] !== undefined || nuevos.some(function (t) { return t.idTicket == n; }); });
    var conCambio = seguidos.filter(function (n) { return !cache[n] || cache[n].firma !== firma_(porId[n]); });
    if (conCambio.length > MAX_DETALLES_POR_CORRIDA) { pendientes += conCambio.length - MAX_DETALLES_POR_CORRIDA; conCambio = conCambio.slice(0, MAX_DETALLES_POR_CORRIDA); }
    var convs = hdPostVarios_('/tickets/getConversationTickets', conCambio.map(function (n) { return { idTicket: +n }; }));
    conCambio.forEach(function (n, i) {
      if (convs[i]._error) return;
      var rc = hdResumenConversacion_(convs[i]);
      var ult = rc.ultAgente && rc.ultSolicitante ? (rc.ultAgente > rc.ultSolicitante ? rc.ultAgente : rc.ultSolicitante) : (rc.ultAgente || rc.ultSolicitante);
      var quien = rc.ultAgente && (!rc.ultSolicitante || rc.ultAgente >= rc.ultSolicitante) ? 'AGENTE: ' + rc.quienAgente : (rc.ultSolicitante ? 'SOLICITANTE' : '');
      cache[n] = { firma: firma_(porId[n]), conv: { ult: ult ? ult.getTime() : '', quien: quien }, _sucio: true };
    });

    // Formularios de los nuevos
    var forms = hdPostVarios_('/homeT/getNewTicketCatalogs', nuevos.map(function (t) {
      return { isTramite: null, idForm: t.idForm, idTicket: t.idTicket, desarrollo: null, condominio: null };
    }));

    var ahora = new Date();
    function filaBase(t, prev) {
      var cv = (cache[t.idTicket] && cache[t.idTicket].conv) || {};
      var f = prev ? prev.slice() : new Array(nEnc).fill('');
      f[0] = t.idTicket; f[1] = hdSoloDia_(hdFecha_(t.dateCreationDB)); f[2] = hdTxt_(t.nameForm); f[3] = hdTxt_(t.title);
      f[15] = hdTxt_(t.nameUser); f[16] = hdTxt_(t.email).toLowerCase(); f[17] = hdTxt_(t.nameAgent);
      f[18] = hdTxt_(t.nameStatus).toUpperCase();
      if (cv.ult) f[19] = new Date(cv.ult);
      if (cv.quien) f[20] = cv.quien;
      f[21] = hdFecha_(t.dateCloseLong) || '';
      f[22] = enSeguimiento[t.idTicket] ? 'SÍ' : 'NO';
      if (!f[23]) f[23] = hdTxt_(t.notes).substring(0, 2000);
      f[24] = ahora;
      return f;
    }

    // Actualizar existentes
    actual.forEach(function (r, i) {
      var t = porId[r[0]]; if (!t) return;
      if (hdNormalizar_(r[18]) !== hdNormalizar_(t.nameStatus)) res.cambios++;
      actual[i] = filaBase(t, r); res.actualizados++;
    });
    if (actual.length) hoja.getRange(2, 1, actual.length, nEnc).setValues(actual);

    // Agregar nuevos
    var filasNuevas = nuevos.map(function (t, k) {
      var f = filaBase(t, null);
      var c = forms[k] && !forms[k]._error ? hdCamposFormulario_(forms[k]) : {};
      f[4] = hdCampo_(c, ['Nombre de Titular', 'Nombre del titular', 'Titular']);
      f[5] = hdCampo_(c, ['Desarrollo', 'Proyecto']);
      f[6] = hdCampo_(c, ['Condominio']);
      f[7] = hdCampo_(c, ['Lote']);
      f[8] = hdCampo_(c, ['Producto']);
      f[9] = hdCampo_(c, ['Tipo de tramite', 'Tipo de venta', 'Origen de solicitud', 'Tipo de validacion solicitada']);
      f[10] = hdCampo_(c, ['Motivo de Solicitud', 'Motivos de Solicitud', 'Especificar otro motivo']);
      f[11] = hdCampo_(c, ['Documentacion solicitada']);
      f[12] = hdCampo_(c, ['Se solicita Digital/Fisico?']);
      f[13] = hdCampo_(c, ['Sede de envio']);
      f[14] = hdCampo_(c, ['Fecha de Contratacion', 'Fecha de apartado']);
      return f;
    });
    if (filasNuevas.length) {
      hoja.getRange(actual.length + 2, 1, filasNuevas.length, nEnc).setValues(filasNuevas);
      res.nuevos = filasNuevas.length;
    }

    // Seguimiento: solo las 2 columnas HD de las filas que tienen # TICKET HD
    if (nSeg) {
      var est = seg.getRange(FILA_ENC_SEGUIMIENTO + 1, cE, nSeg, 1).getValues();
      var ult = seg.getRange(FILA_ENC_SEGUIMIENTO + 1, cR, nSeg, 1).getValues();
      segT.forEach(function (r, i) {
        var n = parseInt(String(r[0]).replace(/[^0-9]/g, ''), 10), t = n && porId[n];
        if (!n) return;
        if (!t) { est[i][0] = 'NO ENCONTRADO EN HELP DESK'; return; }
        est[i][0] = hdTxt_(t.nameStatus).toUpperCase();
        var cv = cache[n] && cache[n].conv; if (cv && cv.ult) ult[i][0] = hdSoloDia_(new Date(cv.ult));
      });
      seg.getRange(FILA_ENC_SEGUIMIENTO + 1, cE, nSeg, 1).setValues(est);
      seg.getRange(FILA_ENC_SEGUIMIENTO + 1, cR, nSeg, 1).setValues(ult);
    }

    Object.keys(cache).forEach(function (n) {
      if (!cache[n]._sucio) return;
      var fila = [+n, cache[n].firma, JSON.stringify(cache[n].conv)];
      if (cFila[n]) cH.getRange(cFila[n], 1, 1, 3).setValues([fila]); else cH.appendRow(fila);
    });

    res.detalle = 'OK. Tickets en Help Desk (área): ' + hdTickets.length +
      (pendientes ? '. Faltan ' + pendientes + ' por detallar: vuelve a dar clic en Actualizar.' : '');
  } catch (e) {
    res.detalle = 'ERROR: ' + e.message;
  } finally {
    res.segundos = Math.round((Date.now() - inicio) / 1000);
    try { hdBitacora_(ss, res); } catch (e2) {}
    lock.releaseLock();
  }
  if (!esAutomatico_()) {
    if (res.detalle.indexOf('ERROR') === 0) hdAviso_('No se pudo actualizar', res.detalle);
    else ss.toast('Nuevos: ' + res.nuevos + ' · Actualizados: ' + res.actualizados + ' · Cambios de estatus: ' + res.cambios, 'Help Desk ✔', 8);
  }
}

/* ===================== Auxiliares ===================== */

function firma_(t) { return [t.idStatus, t.idAgent, t.lastAgentCommentDate, t.lastUserCommentDate, t.dateCloseLong].join('|'); }

function esAutomatico_() { try { SpreadsheetApp.getUi(); return false; } catch (e) { return true; } }

function activarAutomatico() {
  desactivarAutomatico(true);
  ScriptApp.newTrigger('actualizarTickets').timeBased().everyHours(1).create();
  hdAviso_('Actualización automática', 'Activada: se actualizará sola cada hora.\nSe ejecuta con la cuenta de quien la activó.');
}

function desactivarAutomatico(silencioso) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'actualizarTickets') ScriptApp.deleteTrigger(t); });
  if (silencioso !== true) hdAviso_('Actualización automática', 'Desactivada.');
}
