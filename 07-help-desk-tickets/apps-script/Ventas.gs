/**
 * Ventas.gs  -  Hoja "TICKETS" (Solicitud de Ventas) ← Help Desk
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026
 *
 * Qué hace el botón "Actualizar tickets":
 *  1. Trae de Help Desk los tickets del área SOLICITUD DE VENTAS (Contraloría).
 *  2. Tickets que YA están en la hoja: actualiza solo las columnas de Help Desk
 *     (estatus, asignación, fechas de respuesta). NUNCA toca las columnas de criterio
 *     (departamento, incidencia, comentario, TI, penalización, etc.).
 *  3. Tickets NUEVOS: agrega la fila con los datos de Help Desk y copia las fórmulas
 *     (proyecto, clúster, asistente, sede, gerente…). El especialista solo completa
 *     lo que es de su criterio.
 *  4. Deja evidencia en la hoja "BITÁCORA HD".
 */

var AREA_HD = 195;                 // SOLICITUD DE VENTAS
var HOJA_TICKETS = 'TICKETS';
var FILA_ENCABEZADOS = 2;
var HOJA_CONFIG = 'CONFIG HD';
var HOJA_AGENTES = 'AGENTES HD';
var HOJA_CACHE = '_HD_CACHE';
var MAX_DETALLES_POR_CORRIDA = 60;   // formularios / conversaciones por clic (límite de tiempo de Google)

// Estatus de Help Desk → valor de la lista de la columna RESUELTO
var ESTATUS_RESUELTO = { 1: 'ABIERTO', 2: 'PENDIENTE', 3: 'RESUELTO', 4: 'CERRADO', 7: 'ABIERTO', 8: 'REABIERTO', 9: 'CERRADO' };
var PRODUCTOS_VALIDOS = ['TERRENOS', 'UPGRADE', 'CASAS PREMIUM', 'SEGURO MADERAS', 'OOAM', 'MEMORIAL', 'MANTENIMIENTO', 'CONTRATO EXPRESS', 'LIVING MADERAS', 'MADERAS FLEX'];

// Columnas nuevas que agrega la herramienta al final (solo informativas)
var COLS_EXTRA = ['FORMULARIO HD', 'AGENTE HD', 'ÚLTIMO EN RESPONDER HD', 'DESCRIPCIÓN HD', 'SINCRONIZADO HD'];

/* ===================== Menú ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎫 Help Desk')
    .addItem('🔄 Actualizar tickets ahora', 'actualizarTickets')
    .addItem('📋 Ver bitácora', 'verBitacora')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('⚙️ Administrador')
      .addItem('1. Guardar token', 'hdGuardarToken')
      .addItem('2. Probar conexión', 'hdProbarConexion')
      .addItem('3. Preparar hojas (CONFIG y AGENTES)', 'prepararHojas')
      .addItem('4. Activar actualización automática (cada hora)', 'activarAutomatico')
      .addItem('5. Desactivar actualización automática', 'desactivarAutomatico'))
    .addToUi();
}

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
    c.getRange('A2:C4').setValues([
      ['IMPORTAR TICKETS CREADOS DESDE', new Date(2026, 11, 1), 'Solo se agregan tickets nuevos creados a partir de esta fecha.'],
      ['ACTUALIZAR COLUMNA RESUELTO', 'SI', 'SI = la columna RESUELTO toma el estatus de Help Desk. NO = se deja a mano.'],
      ['DEPARTAMENTO PARA TICKETS NUEVOS', 'SOLICITUD DE VENTAS', 'Valor inicial de la columna DEPARTAMENTO en filas nuevas (se puede cambiar después).']
    ]);
    c.autoResizeColumns(1, 3);
  }
  var a = ss.getSheetByName(HOJA_AGENTES);
  if (!a) {
    a = ss.insertSheet(HOJA_AGENTES);
    a.getRange('A1:C1').setValues([['NOMBRE EN HELP DESK', 'NOMBRE CORTO (columna ASIGNACIÓN)', 'NOTA']]).setFontWeight('bold');
    a.setColumnWidth(1, 320); a.setColumnWidth(2, 260);
  }
  cache_();
  hdAviso_('Listo', 'Hojas "' + HOJA_CONFIG + '" y "' + HOJA_AGENTES + '" preparadas.\n\n' +
    'Revisa en AGENTES HD que el nombre corto de cada agente coincida con la lista de la columna ASIGNACIÓN ' +
    '(la herramienta va agregando los agentes nuevos que encuentre).');
}

function config_() {
  var c = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var cfg = { desde: new Date(2026, 11, 1), actualizarResuelto: true, deptoNuevo: 'SOLICITUD DE VENTAS' };
  if (!c) return cfg;
  c.getRange('A2:B10').getValues().forEach(function (r) {
    var k = hdNormalizar_(r[0]);
    if (k.indexOf('importar') === 0 && r[1] instanceof Date) cfg.desde = r[1];
    if (k.indexOf('actualizar columna resuelto') === 0) cfg.actualizarResuelto = hdNormalizar_(r[1]) !== 'no';
    if (k.indexOf('departamento para') === 0) cfg.deptoNuevo = hdTxt_(r[1]);
  });
  return cfg;
}

function cache_() {
  var ss = SpreadsheetApp.getActive();
  var h = ss.getSheetByName(HOJA_CACHE);
  if (!h) {
    h = ss.insertSheet(HOJA_CACHE);
    h.getRange('A1:F1').setValues([['idTicket', 'firma', 'ultRespuesta', 'ultAgente', 'quienAgente', 'formulario']]);
    h.hideSheet();
  }
  return h;
}

/* ===================== Agentes ===================== */

function agentes_() {
  var h = SpreadsheetApp.getActive().getSheetByName(HOJA_AGENTES);
  var mapa = {};
  if (!h) return { mapa: mapa, hoja: null };
  var v = h.getLastRow() > 1 ? h.getRange(2, 1, h.getLastRow() - 1, 2).getValues() : [];
  v.forEach(function (r) { if (r[0]) mapa[hdNormalizar_(r[0])] = hdTxt_(r[1]); });
  return { mapa: mapa, hoja: h };
}

function nombreCorto_(ag, nombreHD) {
  var k = hdNormalizar_(nombreHD);
  if (!k) return '';
  if (ag.mapa[k] !== undefined) return ag.mapa[k] || hdTxt_(nombreHD);
  var corto = hdTxt_(nombreHD).split(/\s+/)[0].toUpperCase();   // propuesta: primer nombre
  ag.mapa[k] = corto;
  if (ag.hoja) ag.hoja.appendRow([hdTxt_(nombreHD), corto, 'Agregado automáticamente el ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy') + ': revisar nombre corto']);
  return corto;
}

/* ===================== Proceso principal ===================== */

function actualizarTickets() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) { hdAviso_('Help Desk', 'Ya hay una actualización en curso. Intenta en un minuto.'); return; }
  var inicio = Date.now(), ss = SpreadsheetApp.getActive();
  var res = { tipo: esAutomatico_() ? 'Automática' : 'Manual', nuevos: 0, actualizados: 0, cambios: 0, segundos: 0, detalle: '' };
  try {
    var cfg = config_();
    var hoja = ss.getSheetByName(HOJA_TICKETS);
    if (!hoja) throw new Error('No encontré la hoja "' + HOJA_TICKETS + '".');
    asegurarColumnasExtra_(hoja);
    var mapa = hdMapaColumnas_(hoja, FILA_ENCABEZADOS);
    var C = {
      resuelto: hdCol_(mapa, 'RESUELTO', true), tipo: hdCol_(mapa, 'TIPO DE SOLICITUD'),
      asignacion: hdCol_(mapa, 'ASIGNACIÓN', true), ultResp: hdCol_(mapa, 'FECHA DE ULTIMA RESPUESTA', true),
      fecha: hdCol_(mapa, 'FECHA DEL TICKET', true), ultExt: hdCol_(mapa, 'ULTIMA RESPUESTA DE AGENTE EXTERNO', true),
      ticket: hdCol_(mapa, '# TICKET', true), estatus: hdCol_(mapa, 'ESTATUS PLATAFORMA', true),
      lote: hdCol_(mapa, 'LOTE', true), asunto: hdCol_(mapa, 'ASUNTO', true), depto: hdCol_(mapa, 'DEPARTAMENTO'),
      producto: hdCol_(mapa, 'TIPO DE PRODUCTO'), correo: hdCol_(mapa, 'CORREO ASISTENTE VENTAS', true),
      xForm: hdCol_(mapa, COLS_EXTRA[0], true), xAgente: hdCol_(mapa, COLS_EXTRA[1], true),
      xQuien: hdCol_(mapa, COLS_EXTRA[2], true), xDesc: hdCol_(mapa, COLS_EXTRA[3], true), xSync: hdCol_(mapa, COLS_EXTRA[4], true)
    };

    // 1) Tickets de Help Desk del área
    var hdTickets = hdListarTodos_({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [AREA_HD] });
    var porId = {};
    hdTickets.forEach(function (t) { porId[t.idTicket] = t; });

    // 2) Leer la hoja
    var primera = FILA_ENCABEZADOS + 1;
    var ultima = Math.max(hoja.getLastRow(), primera);
    var nCols = hoja.getLastColumn();
    var rango = hoja.getRange(primera, 1, ultima - primera + 1, nCols);
    var valores = rango.getValues(), formulas = rango.getFormulas();
    var filasPorTicket = {}, ultimaConDatos = primera - 1;
    valores.forEach(function (r, i) {
      var n = parseInt(String(r[C.ticket - 1]).replace(/[^0-9]/g, ''), 10);
      if (n) { (filasPorTicket[n] = filasPorTicket[n] || []).push(i); ultimaConDatos = primera + i; }
      else if (r.some(function (x) { return x !== '' && x !== null; })) ultimaConDatos = Math.max(ultimaConDatos, primera + i);
    });

    // Tickets de la hoja que no salieron en el área (p. ej. reasignados) y siguen abiertos: buscarlos por número
    var faltan = Object.keys(filasPorTicket).filter(function (n) {
      if (porId[n]) return false;
      var est = hdNormalizar_(valores[filasPorTicket[n][0]][C.resuelto - 1]);
      return +n >= 100000 && est !== 'cerrado' && est !== 'resuelto';
    }).map(Number);
    if (faltan.length) {
      hdTicketsPorNumero_(faltan).forEach(function (t) {
        if (t.toIdDepartment === HD.DEPTO_CONTRALORIA) porId[t.idTicket] = t;   // solo si sigue siendo de Contraloría
      });
    }

    // 3) Detalle (conversación / formulario) solo de lo que cambió
    var cacheH = cache_(), cacheV = cacheH.getLastRow() > 1 ? cacheH.getRange(2, 1, cacheH.getLastRow() - 1, 6).getValues() : [];
    var cache = {}, cacheFila = {};
    cacheV.forEach(function (r, i) { cache[r[0]] = { firma: r[1], ultResp: r[2], ultAg: r[3], quien: r[4], form: r[5] }; cacheFila[r[0]] = i + 2; });

    var desde = hdSoloDia_(cfg.desde);
    var nuevos = hdTickets.filter(function (t) {
      var f = hdFecha_(t.dateCreationDB);
      return !filasPorTicket[t.idTicket] && f && f >= desde;
    }).sort(function (a, b) { return a.idTicket - b.idTicket; });

    var conCambio = Object.keys(porId).filter(function (n) {
      return (filasPorTicket[n] || nuevos.some(function (t) { return t.idTicket == n; })) &&
        (!cache[n] || cache[n].firma !== firma_(porId[n]));
    });
    var pendientes = 0;
    if (conCambio.length > MAX_DETALLES_POR_CORRIDA) { pendientes = conCambio.length - MAX_DETALLES_POR_CORRIDA; conCambio = conCambio.slice(0, MAX_DETALLES_POR_CORRIDA); }
    var convs = hdPostVarios_('/tickets/getConversationTickets', conCambio.map(function (n) { return { idTicket: +n }; }));
    conCambio.forEach(function (n, i) {
      if (convs[i]._error) return;
      var rc = hdResumenConversacion_(convs[i]);
      cache[n] = cache[n] || {};
      cache[n].firma = firma_(porId[n]);
      cache[n].ultResp = rc.ultAgente && rc.ultSolicitante ? (rc.ultAgente > rc.ultSolicitante ? rc.ultAgente : rc.ultSolicitante) : (rc.ultAgente || rc.ultSolicitante || '');
      cache[n].ultAg = rc.ultAgente || '';
      cache[n].quien = rc.ultAgente && (!rc.ultSolicitante || rc.ultAgente >= rc.ultSolicitante) ? 'AGENTE: ' + rc.quienAgente : (rc.ultSolicitante ? 'SOLICITANTE' : '');
      cache[n]._sucio = true;
    });

    // Formularios de tickets nuevos (para el LOTE)
    var nuevosLimit = nuevos.slice(0, MAX_DETALLES_POR_CORRIDA);
    if (nuevos.length > nuevosLimit.length) pendientes += nuevos.length - nuevosLimit.length;
    var forms = hdPostVarios_('/homeT/getNewTicketCatalogs', nuevosLimit.map(function (t) {
      return { isTramite: null, idForm: t.idForm, idTicket: t.idTicket, desarrollo: null, condominio: null };
    }));

    // 4) Actualizar filas existentes (solo columnas de Help Desk)
    var ag = agentes_(), ahora = new Date();
    var colsEscritas = [C.estatus, C.asignacion, C.ultResp, C.ultExt, C.xForm, C.xAgente, C.xQuien, C.xSync];
    if (cfg.actualizarResuelto) colsEscritas.push(C.resuelto);
    var tocadas = {};
    Object.keys(filasPorTicket).forEach(function (n) {
      var t = porId[n]; if (!t) return;
      filasPorTicket[n].forEach(function (i) {
        var r = valores[i];
        var estatusNuevo = hdTxt_(t.nameStatus).toUpperCase();
        if (hdNormalizar_(r[C.estatus - 1]) !== hdNormalizar_(estatusNuevo)) res.cambios++;
        r[C.estatus - 1] = estatusNuevo;
        if (cfg.actualizarResuelto) r[C.resuelto - 1] = ESTATUS_RESUELTO[t.idStatus] || estatusNuevo;
        r[C.asignacion - 1] = nombreCorto_(ag, t.nameAgent) || r[C.asignacion - 1];
        if (cache[n] && cache[n].ultResp) r[C.ultResp - 1] = hdSoloDia_(new Date(cache[n].ultResp));
        if (cache[n] && cache[n].ultAg) r[C.ultExt - 1] = hdSoloDia_(new Date(cache[n].ultAg));
        r[C.xForm - 1] = hdTxt_(t.nameForm);
        r[C.xAgente - 1] = hdTxt_(t.nameAgent);
        if (cache[n]) r[C.xQuien - 1] = cache[n].quien || r[C.xQuien - 1];
        r[C.xSync - 1] = ahora;
        tocadas[i] = true;
      });
      res.actualizados++;
    });

    // Escribir columna por columna; donde no hubo cambio se conserva la fórmula original
    colsEscritas.forEach(function (c) {
      var col = valores.map(function (r, i) {
        return [!tocadas[i] && formulas[i][c - 1] ? formulas[i][c - 1] : r[c - 1]];
      });
      hoja.getRange(primera, c, col.length, 1).setValues(col);
    });

    // 5) Agregar tickets nuevos al final
    if (nuevosLimit.length) {
      var filaIni = ultimaConDatos + 1;
      var filas = nuevosLimit.map(function (t, k) {
        var campos = forms[k] && !forms[k]._error ? hdCamposFormulario_(forms[k]) : {};
        var lote = hdCampo_(campos, ['Lote']).toUpperCase() || loteDelTexto_(t.title + ' ' + t.notes);
        var fila = new Array(nCols).fill('');
        var n = t.idTicket, ch = cache[n] || {};
        fila[C.ticket - 1] = n;
        fila[C.fecha - 1] = hdSoloDia_(hdFecha_(t.dateCreationDB));
        fila[C.asunto - 1] = hdTxt_(t.title);
        fila[C.estatus - 1] = hdTxt_(t.nameStatus).toUpperCase();
        fila[C.resuelto - 1] = ESTATUS_RESUELTO[t.idStatus] || hdTxt_(t.nameStatus).toUpperCase();
        fila[C.asignacion - 1] = nombreCorto_(ag, t.nameAgent);
        if (ch.ultResp) fila[C.ultResp - 1] = hdSoloDia_(new Date(ch.ultResp));
        if (ch.ultAg) fila[C.ultExt - 1] = hdSoloDia_(new Date(ch.ultAg));
        fila[C.lote - 1] = lote;
        fila[C.correo - 1] = hdTxt_(t.email).toLowerCase();
        if (C.tipo && t.idPriority === 4) fila[C.tipo - 1] = 'URGENTE';
        if (C.depto && cfg.deptoNuevo) fila[C.depto - 1] = cfg.deptoNuevo;
        if (C.producto && PRODUCTOS_VALIDOS.indexOf(hdTxt_(t.nameBranch).toUpperCase()) >= 0) fila[C.producto - 1] = hdTxt_(t.nameBranch).toUpperCase();
        fila[C.xForm - 1] = hdTxt_(t.nameForm);
        fila[C.xAgente - 1] = hdTxt_(t.nameAgent);
        fila[C.xQuien - 1] = ch.quien || '';
        fila[C.xDesc - 1] = hdTxt_(t.notes).substring(0, 2000);
        fila[C.xSync - 1] = ahora;
        return fila;
      });
      if (hoja.getMaxRows() < filaIni + filas.length) hoja.insertRowsAfter(hoja.getMaxRows(), filaIni + filas.length - hoja.getMaxRows());
      var destino = hoja.getRange(filaIni, 1, filas.length, nCols);
      destino.setValues(filas);
      copiarFormulas_(hoja, formulas, primera, filaIni, filas.length, colsEscritas.concat([C.ticket, C.fecha, C.asunto, C.lote, C.correo, C.tipo, C.depto, C.producto, C.xDesc]));
      res.nuevos = filas.length;
    }

    // 6) Guardar caché
    Object.keys(cache).forEach(function (n) {
      if (!cache[n]._sucio) return;
      var fila = [+n, cache[n].firma, cache[n].ultResp || '', cache[n].ultAg || '', cache[n].quien || '', ''];
      if (cacheFila[n]) cacheH.getRange(cacheFila[n], 1, 1, 6).setValues([fila]); else cacheH.appendRow(fila);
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

function loteDelTexto_(texto) {
  var m = String(texto || '').toUpperCase().match(/\b[A-Z]{6}-[A-Z]{4}-\d{2,3}\b/);
  return m ? m[0] : '';
}

function asegurarColumnasExtra_(hoja) {
  var mapa = hdMapaColumnas_(hoja, FILA_ENCABEZADOS);
  var enc = hoja.getRange(FILA_ENCABEZADOS, 1, 1, hoja.getLastColumn()).getValues()[0];
  var ultimo = 0; enc.forEach(function (h, i) { if (String(h).trim()) ultimo = i + 1; });
  COLS_EXTRA.forEach(function (nombre) {
    if (mapa[hdNormalizar_(nombre)]) return;
    ultimo++;
    if (ultimo > hoja.getMaxColumns()) hoja.insertColumnAfter(hoja.getMaxColumns());
    hoja.getRange(FILA_ENCABEZADOS, ultimo).setValue(nombre).setFontWeight('bold').setBackground('#d9e7f5');
  });
}

/** En filas nuevas copia las fórmulas de la fila con fórmula más cercana hacia arriba (misma columna). */
function copiarFormulas_(hoja, formulas, primera, filaIni, cuantas, excluir) {
  var nCols = formulas.length ? formulas[0].length : 0;
  for (var c = 1; c <= nCols; c++) {
    if (excluir.indexOf(c) >= 0) continue;
    for (var i = formulas.length - 1, vueltas = 0; i >= 0 && vueltas < 60; i--, vueltas++) {
      if (formulas[i][c - 1]) {
        var r1c1 = hoja.getRange(primera + i, c).getFormulaR1C1();
        var arr = []; for (var k = 0; k < cuantas; k++) arr.push([r1c1]);
        hoja.getRange(filaIni, c, cuantas, 1).setFormulasR1C1(arr);
        break;
      }
    }
  }
}

function esAutomatico_() {
  try { SpreadsheetApp.getUi(); return false; } catch (e) { return true; }
}

function activarAutomatico() {
  desactivarAutomatico(true);
  ScriptApp.newTrigger('actualizarTickets').timeBased().everyHours(1).create();
  hdAviso_('Actualización automática', 'Activada: la hoja se actualizará sola cada hora.\nSe ejecuta con la cuenta de quien la activó.');
}

function desactivarAutomatico(silencioso) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'actualizarTickets') ScriptApp.deleteTrigger(t);
  });
  if (silencioso !== true) hdAviso_('Actualización automática', 'Desactivada.');
}
