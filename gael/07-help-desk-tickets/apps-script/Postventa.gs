/**
 * Postventa.gs  -  Hoja "TICKETS PV" (Copia de TICKETS- POSTVENTA 2026) ← Help Desk
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026 · versión 3 (archivo correcto de PV)
 *
 * Help Desk llena SOLO las columnas A a I:
 *   FECHA · ESTATUS DE TICKET · PRIORIDAD · FOLIO (= # de ticket) · AGENTE · TIPO DE SOLICITUD ·
 *   ASUNTO · FECHA DE SEGUIMIENTO · FECHA ULTIMA RESPUESTA PV
 * De la J en adelante (DÍAS, ESTATUS PLATAFORMA, DESARROLLO, LOTE, INCIDENCIA, COMENTARIOS…)
 * las llenan los especialistas: la herramienta NUNCA las toca (solo copia las fórmulas de DÍAS y
 * ESTATUS PLATAFORMA en las filas nuevas).
 *
 * "Actualizar tickets" (botón azul, menú o automático cada minuto (horario laboral)):
 *  1. Tickets NUEVOS del área POSTVENTA (Contraloría): agrega la fila al final.
 *  2. Tickets que ya están en la hoja y NO están CERRADOS: actualiza estatus, prioridad, agente y
 *     fechas de respuesta si cambiaron en Help Desk.
 *  3. Solo lee lo nuevo y lo abierto (segundos). Deja evidencia en "BITÁCORA HD".
 */

var AREA_HD = 190;                  // POSTVENTA (departamento CONTRALORÍA)
var HOJA_TICKETS = 'TICKETS PV';
var HOJA_CONFIG = 'CONFIG HD';
var HOJA_AGENTES = 'AGENTES HD';
var HOJA_CACHE = '_HD_CACHE';
var MAX_DETALLES_POR_CORRIDA = 120;  // formularios / conversaciones por corrida (límite de tiempo de Google)

// Encabezados de las columnas que llena Help Desk (se buscan por nombre, no por letra)
var COL = {
  fecha: 'FECHA', estatus: 'ESTATUS DE TICKET', prioridad: 'PRIORIDAD', folio: 'FOLIO', agente: 'AGENTE',
  tipo: 'TIPO DE SOLICITUD', asunto: 'ASUNTO', seguimiento: 'FECHA DE SEGUIMIENTO', ultResp: 'FECHA ULTIMA RESPUESTA PV'
};
var PRIORIDADES = { 1: 'BAJA', 2: 'NORMAL', 3: 'ALTA', 4: 'URGENTE' };   // respaldo si el catálogo no responde

// Nombres cortos conocidos (columna AGENTE). Se pueden corregir en la hoja AGENTES HD.
var AGENTES_INICIALES = [
  ['LADY SKARLETT LOPEZ HERNANDEZ', 'LADY'],
  ['MARGARITA RUIZ ESPARZA ORIGEL', 'MARGARITA'],
  ['MARCO ANTONIO NOGUEZ LUGO', 'MARCO ANTONIO'],
  ['MA DE LOS ANGELES ROSAS VILLEGAS', 'ANGELES'],
  ['Trámites Postventa', 'TRÁMITES POSTVENTA']
];

/* ===================== Menú ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎫 Help Desk')
    .addItem('🔄 Actualizar tickets ahora', 'actualizarTickets')
    .addItem('📋 Ver bitácora', 'verBitacora')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('⚙️ Administrador')
      .addItem('1. Guardar token', 'hdGuardarToken')
      .addItem('2. Probar conexión', 'hdProbarConexion')
      .addItem('3. Preparar hoja y botón', 'prepararHojas')
      .addItem('4. Activar actualización automática (cada minuto)', 'activarAutomatico')
      .addItem('5. Desactivar actualización automática', 'desactivarAutomatico')
      .addSeparator()
      .addItem('Revisión completa (todos los tickets del área, tarda más)', 'revisionCompleta')
      .addItem('Diagnóstico de conexión', 'hdDiagnostico'))
    .addToUi();
}

function verBitacora() {
  var h = SpreadsheetApp.getActive().getSheetByName('BITÁCORA HD');
  if (h) SpreadsheetApp.getActive().setActiveSheet(h); else hdAviso_('Bitácora', 'Todavía no hay actualizaciones registradas.');
}

/* ===================== Preparación ===================== */

/** Fila de encabezados: la primera (de 1 a 4) que tenga "FOLIO". */
function filaEncabezados_(hoja) {
  var n = Math.min(4, hoja.getLastRow()), v = hoja.getRange(1, 1, n, Math.min(hoja.getLastColumn(), 30)).getValues();
  for (var i = 0; i < v.length; i++) {
    if (v[i].some(function (x) { return hdNormalizar_(x) === 'folio'; })) return i + 1;
  }
  throw new Error('No encontré el encabezado "FOLIO" en la hoja "' + HOJA_TICKETS + '". No cambies los encabezados.');
}

function prepararHojas() {
  var ss = SpreadsheetApp.getActive();
  var hoja = ss.getSheetByName(HOJA_TICKETS);
  if (!hoja) throw new Error('No encontré la hoja "' + HOJA_TICKETS + '".');

  // Fila para el botón arriba de los encabezados (se agrega una sola vez)
  if (filaEncabezados_(hoja) === 1) {
    hoja.insertRowBefore(1);
    hoja.setFrozenRows(2);
  }
  var filaEnc = filaEncabezados_(hoja), filaBoton = filaEnc - 1;
  hoja.showRows(filaBoton);
  hoja.setRowHeight(filaBoton, 44);
  hdPonerBoton_(hoja, filaBoton, 1, 'actualizarTickets');

  var c = ss.getSheetByName(HOJA_CONFIG);
  if (!c) {
    c = ss.insertSheet(HOJA_CONFIG);
    c.getRange('A1:C1').setValues([['PARÁMETRO', 'VALOR', 'PARA QUÉ SIRVE']]).setFontWeight('bold');
    c.getRange('A2:C2').setValues([['IMPORTAR TICKETS CREADOS DESDE', '', 'Solo se agregan tickets nuevos creados a partir de esta fecha.']]);
  }
  var fDesde = c.getRange(hdConfigFila_(c, 'IMPORTAR TICKETS CREADOS DESDE'), 2);
  hdEscribirDia_(fDesde, hdDiaDeCelda_(fDesde) || new Date(2026, 11, 1));
  hdConfigFila_(c, 'ÚLTIMA ACTUALIZACIÓN', 'Fecha y hora de la última vez que la herramienta revisó Help Desk.');
  hdConfigFila_(c, 'ACTUALIZACIÓN AUTOMÁTICA', 'ACTIVA = revisa Help Desk sola cada minuto (horario laboral).');
  c.autoResizeColumns(1, 3);

  var a = ss.getSheetByName(HOJA_AGENTES);
  if (!a) {
    a = ss.insertSheet(HOJA_AGENTES);
    a.getRange('A1:C1').setValues([['NOMBRE EN HELP DESK', 'NOMBRE CORTO (columna AGENTE)', 'NOTA']]).setFontWeight('bold');
    a.getRange(2, 1, AGENTES_INICIALES.length, 3).setValues(AGENTES_INICIALES.map(function (r) { return [r[0], r[1], 'Precargado']; }));
    a.setColumnWidth(1, 320); a.setColumnWidth(2, 260);
  }
  cache_();
  marcarColumnas_();
  estado_('hoja preparada');
  hdAviso_('Listo', 'Se preparó la hoja ' + HOJA_TICKETS + ':\n\n' +
    '• Botón azul "Actualizar tickets" arriba a la izquierda (fila nueva arriba de los encabezados).\n' +
    '• Línea VERDE bajo el encabezado = Help Desk la llena y la actualiza siempre (ESTATUS, PRIORIDAD, AGENTE y fechas).\n' +
    '• Línea AMARILLA = se llena sola al entrar un ticket nuevo; después la puedes corregir (FECHA, FOLIO, TIPO, ASUNTO).\n' +
    '• Sin línea (de DÍAS en adelante) = las llenan ustedes: la herramienta nunca las toca.\n\n' +
    'Siguiente paso: Administrador → 1. Guardar token.');
}

function config_() {
  var c = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var cfg = { desde: new Date(2026, 11, 1), base: 0 };
  if (!c) return cfg;
  var n = Math.max(c.getLastRow() - 1, 1);
  c.getRange(2, 1, n, 1).getValues().forEach(function (r, i) {
    if (hdNormalizar_(r[0]).indexOf('importar') === 0) cfg.desde = hdDiaDeCelda_(c.getRange(i + 2, 2)) || cfg.desde;
    if (hdNormalizar_(r[0]).indexOf('folio base') === 0) cfg.base = parseInt(c.getRange(i + 2, 2).getValue(), 10) || 0;
  });
  return cfg;
}

function cache_() {
  var ss = SpreadsheetApp.getActive();
  var h = ss.getSheetByName(HOJA_CACHE);
  if (!h) {
    h = ss.insertSheet(HOJA_CACHE);
    h.getRange('A1:F1').setValues([['idTicket', 'firma', 'primeraRespuestaAgente', 'ultimaRespuesta', 'agenteHD', 'agregadoPorHD']]);
    h.hideSheet();
  }
  return h;
}

/** Señala qué columnas llena la herramienta (línea verde / amarilla, sin cambiar colores). */
function marcarColumnas_() {
  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_TICKETS);
  var filaEnc = filaEncabezados_(hoja), m = hdMapaColumnas_(hoja, filaEnc);
  hdMarcarColumnas_(hoja, filaEnc, {
    auto: [COL.estatus, COL.prioridad, COL.agente, COL.seguimiento, COL.ultResp].map(function (n) { return hdCol_(m, n); }),
    inicial: [COL.fecha, COL.folio, COL.tipo, COL.asunto].map(function (n) { return hdCol_(m, n); })
  });
}

function estado_(texto) {
  var c = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  if (!c) return;
  c.getRange(hdConfigFila_(c, 'ÚLTIMA ACTUALIZACIÓN'), 2).setValue(texto);
  c.getRange(hdConfigFila_(c, 'ACTUALIZACIÓN AUTOMÁTICA'), 2).setValue(hdAutomaticoActivo_('actualizarTickets') ? 'ACTIVA (cada minuto, lunes a viernes 8:00-19:00)' : 'APAGADA');
}

/* ===================== Agentes, prioridad y tipo de solicitud ===================== */

function agentes_() {
  var h = SpreadsheetApp.getActive().getSheetByName(HOJA_AGENTES), mapa = {};
  AGENTES_INICIALES.forEach(function (r) { mapa[hdNormalizar_(r[0])] = r[1]; });
  if (!h) return { mapa: mapa, hoja: null };
  var v = h.getLastRow() > 1 ? h.getRange(2, 1, h.getLastRow() - 1, 2).getValues() : [];
  v.forEach(function (r) { if (r[0]) mapa[hdNormalizar_(r[0])] = hdTxt_(r[1]); });
  return { mapa: mapa, hoja: h };
}

/** Nombre corto del agente. Si es nuevo, usa su primer nombre y lo anota en AGENTES HD para revisarlo. */
function nombreCorto_(ag, nombreHD) {
  var k = hdNormalizar_(nombreHD);
  if (!k) return '';
  if (ag.mapa[k]) return ag.mapa[k];
  var corto = hdTxt_(nombreHD).split(/\s+/)[0].toUpperCase();
  ag.mapa[k] = corto;
  if (ag.hoja) ag.hoja.appendRow([hdTxt_(nombreHD), corto, 'Agregado automáticamente el ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy') + ': revisa el nombre corto']);
  return corto;
}

/** Nombres de prioridad desde el catálogo de Help Desk (id → nombre). */
function prioridades_() {
  var mapa = {};
  for (var k in PRIORIDADES) mapa[k] = PRIORIDADES[k];
  try {
    var d = hdPost_('/tickets/catalog'), lista = (d && (d.priorities || (d.data && d.data.priorities))) || [];
    lista.forEach(function (p) {
      var id = null, nombre = null;
      Object.keys(p).forEach(function (key) {
        var kk = key.toLowerCase();
        if (id === null && kk.indexOf('id') === 0) id = p[key];
        if (nombre === null && typeof p[key] === 'string' && (kk.indexOf('name') >= 0 || kk.indexOf('nombre') >= 0 || kk.indexOf('priority') >= 0)) nombre = p[key];
      });
      if (id !== null && nombre) mapa[id] = hdTxt_(nombre).toUpperCase();
    });
  } catch (e) { if (/token/i.test(e.message)) throw e; }
  return mapa;
}

/** TIPO DE SOLICITUD a partir del formulario de Help Desk (solo para filas nuevas; se puede corregir). */
function tipoSolicitud_(t, campos) {
  var form = hdNormalizar_(t.nameForm), doc = hdNormalizar_(hdCampo_(campos, ['Documentacion solicitada']));
  var texto = hdNormalizar_(t.title + ' ' + hdCampo_(campos, ['Motivo de Solicitud', 'Motivos de Solicitud']));
  if (form.indexOf('comision') >= 0) return 'SOLICITUD DE COMISION';
  if (form.indexOf('electrodomestico') >= 0) return 'PROMOCIÓN ELECTRODOMESTICO';
  if (form.indexOf('mantenimiento') >= 0) return 'PROMOCION MTTO GRATIS';
  if (form.indexOf('documentacion') >= 0) {
    if (doc.indexOf('contrato') >= 0) return 'SOLICITUD DE CONTRATO';
    if (doc.indexOf('rescision') >= 0) return 'SOLICITUD DE RESCISION';
    if (doc.indexOf('traspaso') >= 0) return 'SOLICITUD DE CARTA TRASPASO';
    if (doc.indexOf('escritura') >= 0) return 'SOLICITUD DE ESCRITURA';
    if (doc.indexOf('adendum') >= 0) return 'SOLICITUD DE ADENDUM';
    if (doc.indexOf('acuse') >= 0) return 'SOLICITUD DE ACUSE';
    if (texto.indexOf('pagar') >= 0) return 'SOLICITUD DE PAGARÉ';
    if (texto.indexOf('contrato') >= 0) return 'SOLICITUD DE CONTRATO';
    return 'SOLICITUD DOCUMENTACIÓN';
  }
  if (form.indexOf('validacion') >= 0) {
    if (texto.indexOf('traspaso') >= 0) return 'SOLICITUD DE CARTA TRASPASO';
    if (texto.indexOf('descuento') >= 0) return 'REVISION DESCUENTO';
    return 'VALIDACIÓN DE INFORMACIÓN';
  }
  return hdTxt_(t.nameForm).toUpperCase();
}

/**
 * Fechas de la conversación (sin notas internas):
 *  - seguimiento = PRIMERA respuesta de un agente (alguien distinto a quien creó el ticket)
 *  - ultima      = ÚLTIMA respuesta de cualquiera
 */
function fechasConversacion_(datos) {
  var conv = (datos && (datos.conversation || (datos.data && datos.data.conversation))) || [];
  var r = { seguimiento: null, ultima: null };
  conv.forEach(function (m) {
    if (m.isPrivate === 1) return;
    var f = hdFecha_(m.dateCreation);
    if (!f) return;
    if (!r.ultima || f > r.ultima) r.ultima = f;
    if (m.idUser !== m.idCreaTk && (!r.seguimiento || f < r.seguimiento)) r.seguimiento = f;
  });
  return r;
}

/* ===================== Proceso principal ===================== */

function actualizarTickets() { actualizar_(false); }
function revisionCompleta() { actualizar_(true); }

function actualizar_(completa) {
  var auto = hdEsAutomatico_();
  if (auto && hdSaltarAutomatico_()) return;
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(auto ? 1000 : 8000)) { if (!auto) hdAviso_('Help Desk', 'Ya hay una actualización en curso. Intenta en unos segundos.'); return; }
  var inicio = Date.now(), ss = SpreadsheetApp.getActive(), tiempos = [];
  HD_STATS.inicio = inicio; HD_STATS.consultas = 0;
  function marca(paso) {
    tiempos.push(paso + ' ' + ((Date.now() - inicio) / 1000).toFixed(1) + 's');
    try { estado_('EN CURSO (' + tiempos.join(' · ') + ')'); SpreadsheetApp.flush(); } catch (e) {}
  }
  var res = { tipo: auto ? 'Automática' : (completa ? 'Revisión completa' : 'Manual'), nuevos: 0, actualizados: 0, cambios: 0, segundos: 0, detalle: '' };
  if (!auto) ss.toast('Consultando Help Desk…', '🎫 Help Desk', 20);
  try {
    var cfg = config_();
    var hoja = ss.getSheetByName(HOJA_TICKETS);
    if (!hoja) throw new Error('No encontré la hoja "' + HOJA_TICKETS + '".');
    var filaEnc = filaEncabezados_(hoja), mapa = hdMapaColumnas_(hoja, filaEnc), C = {};
    Object.keys(COL).forEach(function (k) { C[k] = hdCol_(mapa, COL[k], true); });

    // 1) Leer la hoja
    var primera = filaEnc + 1, ultima = Math.max(hoja.getLastRow(), primera), nCols = hoja.getLastColumn();
    var rango = hoja.getRange(primera, 1, ultima - primera + 1, nCols);
    var valores = rango.getValues(), formulas = rango.getFormulas();
    var filasPorTicket = {}, ultimaConDatos = primera - 1, maxConocido = 0;
    valores.forEach(function (r, i) {
      var n = parseInt(String(r[C.folio - 1]).replace(/[^0-9]/g, ''), 10);
      if (n) { (filasPorTicket[n] = filasPorTicket[n] || []).push(i); if (n > maxConocido) maxConocido = n; }
      if (String(r[C.folio - 1]).trim()) ultimaConDatos = primera + i;
    });
    // Tickets VIEJOS (los que ya estaban capturados antes de conectar Help Desk): no se tocan nunca.
    // Se guarda una sola vez el folio más alto que había en la hoja.
    if (!cfg.base && maxConocido) {
      var hc = ss.getSheetByName(HOJA_CONFIG);
      if (hc) hc.getRange(hdConfigFila_(hc, 'FOLIO BASE (TICKETS VIEJOS)',
        'Los tickets con folio menor o igual a este ya estaban capturados a mano: la herramienta no los modifica.'), 2).setValue(maxConocido);
      cfg.base = maxConocido;
    }
    marca('hoja');

    // 2) Tickets nuevos del área (normalmente una sola consulta)
    var desde = hdSoloDia_(cfg.desde);
    var filtroArea = { idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [AREA_HD] };
    var hdTickets = completa ? hdListarTodos_(filtroArea) : hdListarRecientes_(filtroArea, maxConocido, desde);
    var porId = {};
    hdTickets.forEach(function (t) { porId[t.idTicket] = t; });
    marca('nuevos HD(' + hdTickets.length + ')');

    // 3) Tickets de la hoja que NO están cerrados: por número, en paralelo
    var cacheH = cache_(), cacheV = cacheH.getLastRow() > 1 ? cacheH.getRange(2, 1, cacheH.getLastRow() - 1, 6).getValues() : [];
    var cache = {}, cacheFila = {};
    cacheV.forEach(function (r, i) { cache[r[0]] = { firma: r[1], seg: r[2], ult: r[3], agente: r[4], agregado: r[5] === 'SI' }; cacheFila[r[0]] = i + 2; });
    function esViejo(n) { return +n <= cfg.base && !(cache[n] && cache[n].agregado); }
    Object.keys(porId).forEach(function (n) { if (filasPorTicket[n] && esViejo(n)) delete porId[n]; });

    var abiertos = Object.keys(filasPorTicket).filter(function (n) {
      return !porId[n] && !esViejo(n) && (completa || hdNormalizar_(valores[filasPorTicket[n][0]][C.estatus - 1]) !== 'cerrado');
    }).map(Number);
    if (abiertos.length) hdTicketsPorNumero_(abiertos).forEach(function (t) {
      if (t.toIdDepartment === HD.DEPTO_CONTRALORIA) porId[t.idTicket] = t;
    });
    marca('abiertos HD(' + abiertos.length + ')');

    // 4) Conversación solo de los tickets que cambiaron

    var nuevos = hdTickets.filter(function (t) {
      var f = hdFecha_(t.dateCreationDB);
      return !filasPorTicket[t.idTicket] && f && f >= desde;
    }).sort(function (a, b) { return a.idTicket - b.idTicket; });
    var pendientes = Math.max(nuevos.length - MAX_DETALLES_POR_CORRIDA, 0);
    nuevos = nuevos.slice(0, MAX_DETALLES_POR_CORRIDA);
    var esNuevo = {}; nuevos.forEach(function (t) { esNuevo[t.idTicket] = true; });

    var conCambio = Object.keys(porId).filter(function (n) {
      return (filasPorTicket[n] || esNuevo[n]) && (!cache[n] || cache[n].firma !== hdFirma_(porId[n]));
    });
    if (conCambio.length > MAX_DETALLES_POR_CORRIDA) { pendientes += conCambio.length - MAX_DETALLES_POR_CORRIDA; conCambio = conCambio.slice(0, MAX_DETALLES_POR_CORRIDA); }
    var convs = hdPostVarios_('/tickets/getConversationTickets', conCambio.map(function (n) { return { idTicket: +n }; }));
    conCambio.forEach(function (n, i) {
      if (convs[i]._error) return;
      var fc = fechasConversacion_(convs[i]);
      cache[n] = { firma: hdFirma_(porId[n]), seg: fc.seguimiento ? fc.seguimiento.getTime() : '', ult: fc.ultima ? fc.ultima.getTime() : '',
        agente: (cache[n] && cache[n].agente) || '', agregado: !!(cache[n] && cache[n].agregado), _sucio: true };
    });
    var forms = hdPostVarios_('/homeT/getNewTicketCatalogs', nuevos.map(function (t) {
      return { isTramite: null, idForm: t.idForm, idTicket: t.idTicket, desarrollo: null, condominio: null };
    }));
    marca('conversaciones(' + conCambio.length + ')');

    // Listas desplegables: nunca se escribe un valor fuera de la lista
    var muestra = [ultimaConDatos, ultimaConDatos - 1, primera].filter(function (f) { return f >= primera; });
    var L = {}, fuera = {};
    [C.estatus, C.prioridad, C.agente, C.tipo].forEach(function (c) { L[c] = hdListaColumna_(hoja, muestra, c); });
    function ajustar(c, v, ticket) {
      var a = hdAjustarALista_(L[c], v);
      if (a === null) fuera[v] = (fuera[v] || '') + (fuera[v] ? ', ' : '') + ticket;
      return a;
    }
    var ag = agentes_(), prio = prioridades_();
    function dia(ms) { return ms ? hdSoloDia_(new Date(ms)) : ''; }

    // 5) Filas existentes: solo columnas de Help Desk y solo lo que cambió
    var cambios = [];
    Object.keys(filasPorTicket).forEach(function (n) {
      var t = porId[n]; if (!t) return;
      var ch = cache[n] || {};
      filasPorTicket[n].forEach(function (i) {
        var r = valores[i], nuevo = {};
        nuevo[C.estatus] = hdTxt_(t.nameStatus).toUpperCase();
        if (prio[t.idPriority]) nuevo[C.prioridad] = prio[t.idPriority];
        // AGENTE: solo se cambia si la celda sigue con lo que puso la herramienta (o vacía).
        // Si el especialista escribió otro nombre, se queda el suyo para siempre.
        var corto = nombreCorto_(ag, t.nameAgent), actual = hdNormalizar_(r[C.agente - 1]);
        var puesto = ch.agente ? hdNormalizar_(nombreCorto_(ag, ch.agente)) : '';
        if (corto && (!actual || actual === puesto)) nuevo[C.agente] = corto;
        if (ch.seg) nuevo[C.seguimiento] = dia(ch.seg);
        if (ch.ult) nuevo[C.ultResp] = dia(ch.ult);
        var hubo = false;
        Object.keys(nuevo).forEach(function (c) {
          var v = L[c] ? ajustar(+c, nuevo[c], n) : nuevo[c];
          if (v === null || hdIgual_(r[c - 1], v)) return;
          cambios.push({ fila: i, col: +c, valor: v }); hubo = true;
          if (+c === C.estatus) res.cambios++;
        });
        if (hubo) res.actualizados++;
      });
    });
    escribirCambios_(hoja, primera, cambios);
    marca('escritura(' + cambios.length + ')');

    // 6) Tickets nuevos al final (solo columnas A–I; las fórmulas de DÍAS y ESTATUS PLATAFORMA se copian)
    if (nuevos.length) {
      var filaIni = ultimaConDatos + 1;
      var filas = nuevos.map(function (t, k) {
        var campos = forms[k] && !forms[k]._error ? hdCamposFormulario_(forms[k]) : {};
        var ch = cache[t.idTicket] || {}, f = new Array(nCols).fill('');
        f[C.fecha - 1] = hdSoloDia_(hdFecha_(t.dateCreationDB));
        f[C.estatus - 1] = hdTxt_(t.nameStatus).toUpperCase();
        f[C.prioridad - 1] = prio[t.idPriority] || '';
        f[C.folio - 1] = t.idTicket;
        f[C.agente - 1] = nombreCorto_(ag, t.nameAgent);
        f[C.tipo - 1] = tipoSolicitud_(t, campos);
        f[C.asunto - 1] = hdTxt_(t.title);
        f[C.seguimiento - 1] = dia(ch.seg);
        f[C.ultResp - 1] = dia(ch.ult);
        [C.estatus, C.prioridad, C.agente, C.tipo].forEach(function (c) {
          if (!L[c] || f[c - 1] === '') return;
          var a = ajustar(c, f[c - 1], t.idTicket);
          f[c - 1] = a === null ? '' : a;
        });
        return f;
      });
      if (hoja.getMaxRows() < filaIni + filas.length) hoja.insertRowsAfter(hoja.getMaxRows(), filaIni + filas.length - hoja.getMaxRows());
      var llenas = Object.keys(C).map(function (k) { return C[k]; });
      llenas.forEach(function (c) {
        hoja.getRange(filaIni, c, filas.length, 1).setValues(filas.map(function (f) { return [f[c - 1]]; }));
      });
      copiarFormulas_(hoja, formulas, primera, ultimaConDatos - primera, filaIni, filas.length, llenas);
      res.nuevos = filas.length;
      hdFilasCompactas_(hoja, filas.map(function (f, k) { return filaIni + k; }), nCols);
      nuevos.forEach(function (t) {
        var n = t.idTicket;
        cache[n] = cache[n] || { firma: '', seg: '', ult: '' };
        cache[n].agregado = true; cache[n]._sucio = true;
      });
    }
    hdArregloUnaVez_(hoja, [], nCols);   // quita el aviso de protección de versiones anteriores
    marca('nuevas filas');

    // 7) Guardar caché
    Object.keys(cache).forEach(function (n) {
      if (!cache[n]._sucio) return;
      var fila = [+n, cache[n].firma, cache[n].seg || '', cache[n].ult || '', porId[n] ? hdTxt_(porId[n].nameAgent) : '', cache[n].agregado ? 'SI' : ''];
      if (cacheFila[n]) cacheH.getRange(cacheFila[n], 1, 1, 6).setValues([fila]); else cacheH.appendRow(fila);
    });

    res.detalle = 'OK. Consultados en Help Desk: ' + Object.keys(porId).length + ' (' + HD_STATS.consultas + ' consultas; ' + tiempos.join(' · ') + ')' +
      (pendientes ? '. Faltan ' + pendientes + ' por detallar (se completan en la siguiente actualización)' : '') +
      (Object.keys(fuera).length ? '. NO se escribieron por no estar en la lista desplegable: ' +
        Object.keys(fuera).map(function (v) { return '"' + v + '" (tickets ' + fuera[v] + ')'; }).join('; ') : '');
  } catch (e) {
    res.detalle = 'ERROR: ' + e.message + ' [' + tiempos.join(' · ') + ']';
  } finally {
    res.segundos = Math.round((Date.now() - inicio) / 1000);
    try { hdBitacora_(ss, res); } catch (e2) {}
    try {
      estado_(Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd/MM/yyyy HH:mm') +
        (res.detalle.indexOf('ERROR') === 0 ? ' ✖ ' + res.detalle : ' ✔'));
    } catch (e3) {}
    lock.releaseLock();
  }
  if (!auto) {
    if (res.detalle.indexOf('ERROR') === 0) hdAviso_('No se pudo actualizar', res.detalle);
    else ss.toast('Nuevos: ' + res.nuevos + ' · Actualizados: ' + res.actualizados + ' · Cambios de estatus: ' + res.cambios +
      ' · ' + res.segundos + ' seg', 'Help Desk ✔', 6);
  }
}

/* ===================== Auxiliares ===================== */

/**
 * Escribe solo las celdas que cambiaron, agrupando filas seguidas de una misma columna.
 * Nunca reescribe celdas que no cambiaron (así no choca con valores viejos fuera de la lista).
 */
function escribirCambios_(hoja, primera, cambios) {
  var porCol = {};
  cambios.forEach(function (x) { (porCol[x.col] = porCol[x.col] || []).push(x); });
  Object.keys(porCol).forEach(function (c) {
    var l = porCol[c].sort(function (a, b) { return a.fila - b.fila; }), i = 0;
    while (i < l.length) {
      var j = i;
      while (j + 1 < l.length && l[j + 1].fila === l[j].fila + 1) j++;
      hoja.getRange(primera + l[i].fila, +c, j - i + 1, 1).setValues(l.slice(i, j + 1).map(function (x) { return [x.valor]; }));
      i = j + 1;
    }
  });
}

/**
 * Copia a las filas nuevas las fórmulas de la última fila con ticket que las tenga (DÍAS, ESTATUS
 * PLATAFORMA…), ajustadas a cada fila. No toca las columnas que llena Help Desk.
 */
function copiarFormulas_(hoja, formulas, primera, desde, filaIni, cuantas, excluir) {
  var nCols = formulas.length ? formulas[0].length : 0;
  for (var c = 1; c <= nCols; c++) {
    if (excluir.indexOf(c) >= 0) continue;
    for (var i = Math.min(desde, formulas.length - 1), v = 0; i >= 0 && v < 300; i--, v++) {
      if (!formulas[i][c - 1]) continue;
      var f = hoja.getRange(primera + i, c).getFormulaR1C1(), arr = [];
      for (var k = 0; k < cuantas; k++) arr.push([f]);
      hoja.getRange(filaIni, c, cuantas, 1).setFormulasR1C1(arr);
      break;
    }
  }
}

function activarAutomatico() {
  hdActivarAutomatico_('actualizarTickets');
  estado_('automático activado ' + Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'dd/MM/yyyy HH:mm'));
  hdAviso_('Actualización automática', 'Activada: la hoja revisa Help Desk sola cada minuto de lunes a viernes de 8:00 a 19:00, aunque nadie la tenga abierta.\n' +
    'Se ejecuta con la cuenta de quien la activó. El botón azul sigue funcionando para actualizar al momento.');
}

function desactivarAutomatico() {
  hdDesactivarAutomatico_('actualizarTickets');
  estado_('automático apagado');
  hdAviso_('Actualización automática', 'Desactivada.');
}
