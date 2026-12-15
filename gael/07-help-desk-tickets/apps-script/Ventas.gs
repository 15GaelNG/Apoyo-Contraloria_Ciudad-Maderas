/**
 * Ventas.gs  -  Hoja "TICKETS" (Solicitud de Ventas) ← Help Desk
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026 · versión 2
 *
 * Qué hace "Actualizar tickets" (botón azul, menú o automático cada minuto (horario laboral)):
 *  1. Tickets NUEVOS del área SOLICITUD DE VENTAS: agrega la fila con los datos de Help Desk
 *     y copia las fórmulas (proyecto, clúster, asistente, sede, gerente…).
 *  2. Tickets que YA están en la hoja y siguen abiertos: si cambió algo en Help Desk
 *     (estatus, agente, respuestas) actualiza SOLO las columnas de Help Desk.
 *     NUNCA toca las columnas de criterio (incidencia, comentario, TI, penalización, etc.).
 *  3. No lee toda la base: solo los tickets recientes y los abiertos de la hoja (segundos).
 *  4. Deja evidencia en la hoja "BITÁCORA HD".
 */

var AREA_HD = 195;                 // SOLICITUD DE VENTAS
var HOJA_TICKETS = 'TICKETS';
var FILA_ENCABEZADOS = 2;
var FILA_BOTON = 1;                // fila de arriba de los encabezados: botón y estado
var HOJA_CONFIG = 'CONFIG HD';
var HOJA_AGENTES = 'AGENTES HD';
var HOJA_CACHE = '_HD_CACHE';
var TICKET_MINIMO_HD = 100000;     // números menores son de otro sistema: no se buscan en Help Desk
var MAX_DETALLES_POR_CORRIDA = 120; // formularios / conversaciones por corrida (límite de tiempo de Google)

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
      .addItem('3. Preparar hojas y botón', 'prepararHojas')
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

function prepararHojas() {
  var ss = SpreadsheetApp.getActive();
  var c = ss.getSheetByName(HOJA_CONFIG);
  if (!c) {
    c = ss.insertSheet(HOJA_CONFIG);
    c.getRange('A1:C1').setValues([['PARÁMETRO', 'VALOR', 'PARA QUÉ SIRVE']]).setFontWeight('bold');
    c.getRange('A2:C4').setValues([
      ['IMPORTAR TICKETS CREADOS DESDE', '', 'Solo se agregan tickets nuevos creados a partir de esta fecha.'],
      ['ACTUALIZAR COLUMNA RESUELTO', 'SI', 'SI = la columna RESUELTO toma el estatus de Help Desk. NO = se deja a mano.'],
      ['DEPARTAMENTO PARA TICKETS NUEVOS', 'SOLICITUD DE VENTAS', 'Valor inicial de la columna DEPARTAMENTO en filas nuevas (se puede cambiar después).']
    ]);
  }
  // Fecha de importación: sin hora y sin desfase de zona horaria
  var fDesde = c.getRange(hdConfigFila_(c, 'IMPORTAR TICKETS CREADOS DESDE'), 2);
  hdEscribirDia_(fDesde, hdDiaDeCelda_(fDesde) || new Date(2026, 11, 1));
  hdConfigFila_(c, 'ÚLTIMA ACTUALIZACIÓN', 'Fecha y hora de la última vez que la herramienta revisó Help Desk.');
  hdConfigFila_(c, 'ACTUALIZACIÓN AUTOMÁTICA', 'ACTIVA = revisa Help Desk solo cada minuto (horario laboral).');
  c.autoResizeColumns(1, 3);

  var a = ss.getSheetByName(HOJA_AGENTES);
  if (!a) {
    a = ss.insertSheet(HOJA_AGENTES);
    a.getRange('A1:C1').setValues([['NOMBRE EN HELP DESK', 'NOMBRE CORTO (columna ASIGNACIÓN)', 'NOTA']]).setFontWeight('bold');
    a.setColumnWidth(1, 320); a.setColumnWidth(2, 260);
  }
  cache_();
  marcarColumnas_();
  barraSuperior_();
  hdAviso_('Listo', 'Se preparó la hoja TICKETS:\n\n' +
    '• Botón azul "Actualizar tickets" arriba a la izquierda.\n' +
    '• Línea VERDE bajo el encabezado = la herramienta la llena y la actualiza siempre (no editar).\n' +
    '• Línea AMARILLA = se llena sola solo cuando entra un ticket nuevo; después la puedes corregir.\n' +
    '• Sin línea = columnas de criterio del especialista: la herramienta nunca las toca.\n\n' +
    'Revisa en AGENTES HD que el nombre corto de cada agente coincida con la lista de la columna ASIGNACIÓN.');
}

function config_() {
  var c = SpreadsheetApp.getActive().getSheetByName(HOJA_CONFIG);
  var cfg = { desde: new Date(2026, 11, 1), actualizarResuelto: true, deptoNuevo: 'SOLICITUD DE VENTAS' };
  if (!c) return cfg;
  var n = Math.max(c.getLastRow() - 1, 1);
  c.getRange(2, 1, n, 2).getValues().forEach(function (r, i) {
    var k = hdNormalizar_(r[0]);
    if (k.indexOf('importar') === 0) cfg.desde = hdDiaDeCelda_(c.getRange(i + 2, 2)) || cfg.desde;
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

/** Señala en la hoja TICKETS qué columnas llena la herramienta (línea verde / amarilla). */
function marcarColumnas_() {
  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_TICKETS);
  asegurarColumnasExtra_(hoja);
  var m = hdMapaColumnas_(hoja, FILA_ENCABEZADOS), cfg = config_();
  var auto = ['ESTATUS PLATAFORMA', 'ASIGNACIÓN', 'FECHA DE ULTIMA RESPUESTA', 'ULTIMA RESPUESTA DE AGENTE EXTERNO']
    .concat(COLS_EXTRA).concat(cfg.actualizarResuelto ? ['RESUELTO'] : []);
  var inicial = ['# TICKET', 'FECHA DEL TICKET', 'ASUNTO', 'LOTE', 'CORREO ASISTENTE VENTAS', 'TIPO DE PRODUCTO', 'DEPARTAMENTO'];
  hdMarcarColumnas_(hoja, FILA_ENCABEZADOS, {
    auto: auto.map(function (n) { return hdCol_(m, n); }),
    inicial: inicial.map(function (n) { return hdCol_(m, n); })
  });
}

/** Fila 1: botón, estado y explicación de colores. */
function barraSuperior_() {
  var hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_TICKETS);
  hdQuitarLeyendaV1_(hoja, FILA_BOTON);
  hoja.showRows(FILA_BOTON);
  hoja.setRowHeight(FILA_BOTON, 44);
  hdPonerBoton_(hoja, FILA_BOTON, 1, 'actualizarTickets');
  // La versión 2.0 escribía textos en C1 y D1; se quitan (la explicación queda en la nota de cada encabezado)
  [3, 4].forEach(function (c) {
    var celda = hoja.getRange(FILA_BOTON, c), v = String(celda.getValue());
    if (v.indexOf('🤖 Línea VERDE') === 0 || v.indexOf('Últ. actualización') === 0) celda.clearContent();
  });
}

/** Muestra la última actualización en la hoja (para saber que la herramienta está trabajando). */
function estado_(texto) {
  var ss = SpreadsheetApp.getActive();
  var c = ss.getSheetByName(HOJA_CONFIG);
  if (c) {
    c.getRange(hdConfigFila_(c, 'ÚLTIMA ACTUALIZACIÓN'), 2).setValue(texto);
    c.getRange(hdConfigFila_(c, 'ACTUALIZACIÓN AUTOMÁTICA'), 2).setValue(hdAutomaticoActivo_('actualizarTickets') ? 'ACTIVA (cada minuto, lunes a viernes 8:00-19:00)' : 'APAGADA');
  }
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

/**
 * Nombre corto del agente para la columna ASIGNACIÓN.
 * Primero usa AGENTES HD; si el agente es nuevo, propone el nombre de la lista desplegable
 * que coincida con alguna palabra de su nombre (o el primer nombre) y lo anota en AGENTES HD.
 */
function nombreCorto_(ag, nombreHD, lista) {
  var k = hdNormalizar_(nombreHD);
  if (!k) return '';
  if (ag.mapa[k] !== undefined) return ag.mapa[k] || hdTxt_(nombreHD);
  var enLista = lista ? hdAjustarALista_(lista, nombreHD) : null;
  var corto = enLista || hdTxt_(nombreHD).split(/\s+/)[0].toUpperCase();
  ag.mapa[k] = corto;
  if (ag.hoja) ag.hoja.appendRow([hdTxt_(nombreHD), corto, 'Agregado automáticamente el ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy') + ': ' +
    (enLista || !lista ? 'revisar nombre corto' : 'NO está en la lista de ASIGNACIÓN: escribe el nombre corto correcto o agrégalo a la lista')]);
  return corto;
}

/* ===================== Proceso principal ===================== */

/** Botón, menú y automático (rápido). */
function actualizarTickets() { actualizar_(false); }

/** Lee todos los tickets del área y revisa también los cerrados. Usar solo si algo no cuadra. */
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
    try { estado_('EN CURSO (' + tiempos.join(' · ') + ')'); SpreadsheetApp.flush(); } catch (e) {}   // si Google corta, aquí queda dónde iba
  }
  var res = { tipo: auto ? 'Automática' : (completa ? 'Revisión completa' : 'Manual'), nuevos: 0, actualizados: 0, cambios: 0, segundos: 0, detalle: '' };
  if (!auto) ss.toast('Consultando Help Desk…', '🎫 Help Desk', 20);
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

    // 1) Leer la hoja
    var primera = FILA_ENCABEZADOS + 1;
    var ultima = Math.max(hoja.getLastRow(), primera);
    var nCols = hoja.getLastColumn();
    var rango = hoja.getRange(primera, 1, ultima - primera + 1, nCols);
    var valores = rango.getValues(), formulas = rango.getFormulas();
    var filasPorTicket = {}, ultimaConDatos = primera - 1, maxConocido = 0;
    valores.forEach(function (r, i) {
      var n = parseInt(String(r[C.ticket - 1]).replace(/[^0-9]/g, ''), 10);
      if (n) {
        (filasPorTicket[n] = filasPorTicket[n] || []).push(i);
        if (n >= TICKET_MINIMO_HD && n > maxConocido) maxConocido = n;
      }
      // la última fila "con datos" es la última con # TICKET (las filas vacías con fórmulas no cuentan)
      if (String(r[C.ticket - 1]).trim()) ultimaConDatos = primera + i;
    });

    // 2) Help Desk: tickets nuevos del área (normalmente una sola consulta)
    var desde = hdSoloDia_(cfg.desde);
    var filtroArea = { idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [AREA_HD] };
    marca('hoja');
    var hdTickets = completa ? hdListarTodos_(filtroArea) : hdListarRecientes_(filtroArea, maxConocido, desde);
    marca('nuevos HD(' + hdTickets.length + ')');
    var porId = {};
    hdTickets.forEach(function (t) { porId[t.idTicket] = t; });

    // 3) Tickets de la hoja que siguen abiertos: se consultan por número (en paralelo)
    var abiertos = Object.keys(filasPorTicket).filter(function (n) {
      if (porId[n] || +n < TICKET_MINIMO_HD) return false;
      var est = hdNormalizar_(valores[filasPorTicket[n][0]][C.resuelto - 1]);
      return completa || est !== 'cerrado';
    }).map(Number);
    if (abiertos.length) {
      hdTicketsPorNumero_(abiertos).forEach(function (t) {
        if (t.toIdDepartment === HD.DEPTO_CONTRALORIA) porId[t.idTicket] = t;   // solo si sigue siendo de Contraloría
      });
    }

    marca('abiertos HD(' + abiertos.length + ')');
    // 4) Detalle (conversación) solo de los tickets que cambiaron
    var cacheH = cache_(), cacheV = cacheH.getLastRow() > 1 ? cacheH.getRange(2, 1, cacheH.getLastRow() - 1, 6).getValues() : [];
    var cache = {}, cacheFila = {};
    cacheV.forEach(function (r, i) { cache[r[0]] = { firma: r[1], ultResp: r[2], ultAg: r[3], quien: r[4], form: r[5] }; cacheFila[r[0]] = i + 2; });

    var nuevos = hdTickets.filter(function (t) {
      var f = hdFecha_(t.dateCreationDB);
      return !filasPorTicket[t.idTicket] && f && f >= desde;
    }).sort(function (a, b) { return a.idTicket - b.idTicket; });
    var esNuevo = {}; nuevos.forEach(function (t) { esNuevo[t.idTicket] = true; });

    var conCambio = Object.keys(porId).filter(function (n) {
      return (filasPorTicket[n] || esNuevo[n]) && (!cache[n] || cache[n].firma !== hdFirma_(porId[n]));
    });
    var pendientes = 0;
    if (conCambio.length > MAX_DETALLES_POR_CORRIDA) { pendientes = conCambio.length - MAX_DETALLES_POR_CORRIDA; conCambio = conCambio.slice(0, MAX_DETALLES_POR_CORRIDA); }
    var convs = hdPostVarios_('/tickets/getConversationTickets', conCambio.map(function (n) { return { idTicket: +n }; }));
    conCambio.forEach(function (n, i) {
      if (convs[i]._error) return;
      var rc = hdResumenConversacion_(convs[i]);
      cache[n] = cache[n] || {};
      cache[n].firma = hdFirma_(porId[n]);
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

    marca('conversaciones(' + conCambio.length + ')');
    // 5) Filas existentes: solo se escribe lo que cambió, y solo en columnas de Help Desk
    var ag = agentes_(), ahora = new Date(), cambios = [], fuera = {};
    // Listas desplegables de la hoja: nunca se escribe un valor que no esté en la lista
    var L = {}, muestra = [ultimaConDatos, ultimaConDatos - 1, primera];
    [C.resuelto, C.asignacion, C.estatus, C.tipo, C.depto, C.producto].filter(Boolean).forEach(function (c) {
      L[c] = hdListaColumna_(hoja, muestra.filter(function (f) { return f >= primera; }), c);
    });
    function listaDe(c) { return L[c] || null; }
    function ajustar(c, i, v, ticket) {
      var lista = listaDe(c, i), a = hdAjustarALista_(lista, v);
      if (a === null) fuera[v] = (fuera[v] || '') + (fuera[v] ? ', ' : '') + ticket;
      return a;
    }
    Object.keys(filasPorTicket).forEach(function (n) {
      var t = porId[n]; if (!t) return;
      var ch = cache[n] || {};
      filasPorTicket[n].forEach(function (i) {
        var r = valores[i], nuevo = {};
        var estatusNuevo = hdTxt_(t.nameStatus).toUpperCase();
        nuevo[C.estatus] = estatusNuevo;
        if (cfg.actualizarResuelto) nuevo[C.resuelto] = ESTATUS_RESUELTO[t.idStatus] || estatusNuevo;
        var corto = nombreCorto_(ag, t.nameAgent, listaDe(C.asignacion)); if (corto) nuevo[C.asignacion] = corto;
        if (ch.ultResp) nuevo[C.ultResp] = hdSoloDia_(new Date(ch.ultResp));
        if (ch.ultAg) nuevo[C.ultExt] = hdSoloDia_(new Date(ch.ultAg));
        nuevo[C.xForm] = hdTxt_(t.nameForm);
        nuevo[C.xAgente] = hdTxt_(t.nameAgent);
        if (ch.quien) nuevo[C.xQuien] = ch.quien;
        Object.keys(nuevo).forEach(function (c) {
          if (!L[c]) return;
          var a = ajustar(+c, i, nuevo[c], n);
          if (a === null) delete nuevo[c]; else nuevo[c] = a;
        });
        var hubo = false;
        Object.keys(nuevo).forEach(function (c) {
          if (!hdIgual_(r[c - 1], nuevo[c]) || (formulas[i][c - 1] && c != C.estatus)) {
            if (hdIgual_(r[c - 1], nuevo[c]) && formulas[i][c - 1]) return;   // la fórmula ya da el mismo valor
            cambios.push({ fila: i, col: +c, valor: nuevo[c] }); hubo = true;
          }
        });
        if (hubo) {
          if (!hdIgual_(r[C.estatus - 1], estatusNuevo)) res.cambios++;
          cambios.push({ fila: i, col: C.xSync, valor: ahora });
          res.actualizados++;
        }
      });
    });
    hdEscribirCambios_(hoja, primera, valores, formulas, cambios);
    marca('escritura(' + cambios.length + ')');

    // 6) Agregar tickets nuevos al final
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
        fila[C.asignacion - 1] = nombreCorto_(ag, t.nameAgent, listaDe(C.asignacion));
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
        [C.resuelto, C.asignacion, C.estatus, C.tipo, C.depto, C.producto].filter(Boolean).forEach(function (c) {
          if (!L[c] || fila[c - 1] === '') return;
          var a = ajustar(c, undefined, fila[c - 1], n);
          fila[c - 1] = a === null ? '' : a;
        });
        return fila;
      });
      var crecio = hoja.getMaxRows() < filaIni + filas.length;
      if (crecio) hoja.insertRowsAfter(hoja.getMaxRows(), filaIni + filas.length - hoja.getMaxRows());
      // Solo se escriben las columnas con dato; las demás reciben las fórmulas
      var llenas = [C.ticket, C.fecha, C.asunto, C.estatus, C.resuelto, C.asignacion, C.ultResp, C.ultExt, C.lote, C.correo,
        C.tipo, C.depto, C.producto, C.xForm, C.xAgente, C.xQuien, C.xDesc, C.xSync].filter(Boolean);
      llenas.forEach(function (c) {
        hoja.getRange(filaIni, c, filas.length, 1).setValues(filas.map(function (f) { return [f[c - 1]]; }));
      });
      copiarFormulas_(hoja, formulas, primera, filaModelo_(formulas, ultimaConDatos - primera), filaIni, filas.length, llenas);
      res.nuevos = filas.length;
      hdFilasCompactas_(hoja, filas.map(function (f, k) { return filaIni + k; }), nCols);
    }
    // Una sola vez: filas que ya había agregado la herramienta (tienen DESCRIPCIÓN HD) a altura normal
    hdArregloUnaVez_(hoja, valores.map(function (r, i) { return String(r[C.xDesc - 1]).trim() ? primera + i : 0; }).filter(Boolean), nCols);

    // Reparar filas que agregó la herramienta y se quedaron sin fórmula (p. ej. PROYECTO y CLUSTER)
    var excluir = [C.ticket, C.fecha, C.asunto, C.estatus, C.resuelto, C.asignacion, C.ultResp, C.ultExt, C.lote, C.correo,
      C.tipo, C.depto, C.producto, C.xForm, C.xAgente, C.xQuien, C.xDesc, C.xSync].filter(Boolean);
    var reparadas = repararFormulas_(hoja, valores, formulas, primera, filaModelo_(formulas, ultimaConDatos - primera), C.xDesc, excluir);
    if (reparadas) tiempos.push('fórmulas reparadas: ' + reparadas);

    marca('nuevas filas');
    // 7) Guardar caché
    Object.keys(cache).forEach(function (n) {
      if (!cache[n]._sucio) return;
      var fila = [+n, cache[n].firma, cache[n].ultResp || '', cache[n].ultAg || '', cache[n].quien || '', ''];
      if (cacheFila[n]) cacheH.getRange(cacheFila[n], 1, 1, 6).setValues([fila]); else cacheH.appendRow(fila);
    });

    res.detalle = 'OK. Consultados en Help Desk: ' + Object.keys(porId).length + ' (' + HD_STATS.consultas + ' consultas; ' + tiempos.join(' · ') + ')' +
      (pendientes ? '. Faltan ' + pendientes + ' por detallar (se completan en la siguiente actualización)' : '') +
      (Object.keys(fuera).length ? '. NO se escribieron por no estar en la lista desplegable: ' +
        Object.keys(fuera).map(function (v) { return '"' + v + '" (tickets ' + fuera[v] + ')'; }).join('; ') +
        '. Corrige el nombre corto en AGENTES HD o agrega el valor a la lista.' : '');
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
    // mismo formato que el encabezado de al lado
    hoja.getRange(FILA_ENCABEZADOS, ultimo - 1).copyFormatToRange(hoja, ultimo, ultimo, FILA_ENCABEZADOS, FILA_ENCABEZADOS);
    hoja.getRange(FILA_ENCABEZADOS, ultimo).setValue(nombre);
  });
}

/** Fila "modelo": entre las 300 filas arriba de la última con ticket, la que tiene más fórmulas. */
function filaModelo_(formulas, desde) {
  var mejor = -1, max = 0;
  for (var i = Math.min(desde, formulas.length - 1), v = 0; i >= 0 && v < 300; i--, v++) {
    var n = formulas[i].filter(Boolean).length;
    if (n > max) { max = n; mejor = i; }
  }
  return mejor;
}

/** En filas nuevas copia las fórmulas de la fila modelo (en notación relativa, ajustadas a cada fila). */
function copiarFormulas_(hoja, formulas, primera, modelo, filaIni, cuantas, excluir) {
  if (modelo < 0) return;
  var r1c1 = hoja.getRange(primera + modelo, 1, 1, formulas[0].length).getFormulasR1C1()[0];
  r1c1.forEach(function (f, k) {
    var c = k + 1;
    if (!f || excluir.indexOf(c) >= 0) return;
    var arr = []; for (var j = 0; j < cuantas; j++) arr.push([f]);
    hoja.getRange(filaIni, c, cuantas, 1).setFormulasR1C1(arr);
  });
}

/**
 * Filas creadas por la herramienta (tienen DESCRIPCIÓN HD) a las que les falta una fórmula que sí
 * tiene la fila modelo, en una celda vacía: se la pone. Nunca toca celdas con dato escrito.
 */
function repararFormulas_(hoja, valores, formulas, primera, modelo, colDesc, excluir) {
  if (modelo < 0 || !colDesc) return 0;
  var r1c1 = hoja.getRange(primera + modelo, 1, 1, formulas[0].length).getFormulasR1C1()[0], n = 0;
  valores.forEach(function (r, i) {
    if (!String(r[colDesc - 1]).trim()) return;
    r1c1.forEach(function (f, k) {
      var c = k + 1;
      if (!f || excluir.indexOf(c) >= 0 || formulas[i][k] || (r[k] !== '' && r[k] !== null)) return;
      hoja.getRange(primera + i, c).setFormulaR1C1(f); n++;
    });
  });
  return n;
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
