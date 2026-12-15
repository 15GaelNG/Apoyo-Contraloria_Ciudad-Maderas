/**
 * HelpDesk_API.gs  -  Conexión de solo lectura con Help Desk (Ciudad Maderas)
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026 · versión 2
 *
 * Este archivo es IGUAL en los dos proyectos (Solicitud de Ventas y Postventa).
 * Solo usa consultas de LECTURA. Nunca crea, edita, asigna, cierra ni marca tickets como vistos.
 *
 * Versión 2:
 *  - Lectura rápida: ya no recorre toda la base de Help Desk. Trae solo los tickets nuevos
 *    (las primeras páginas) y consulta por número los tickets abiertos que ya están en la hoja.
 *  - Botón "Actualizar tickets" en la hoja y actualización automática cada minuto (horario laboral).
 *  - Los encabezados conservan su color original; las columnas automáticas se señalan con
 *    una línea de color debajo del encabezado.
 */

var HD = {
  BASE: 'https://helpdesk-backend.gphsis.com',
  DEPTO_CONTRALORIA: 29,
  AREA_VENTAS: 195,
  AREA_POSTVENTA: 190,
  FILAS_POR_PAGINA: 50,             // Help Desk no permite más de 50 por consulta
  MINUTOS_AUTOMATICO: 1,            // automático cada minuto en horario laboral
  HORA_INICIO: 8, HORA_FIN: 19,     // horario laboral: lunes a viernes de 8:00 a 19:00. Fuera de horario NO corre
  PROP_TOKEN: 'HD_TOKEN'
};

// Rutas permitidas (lista blanca). Cualquier otra ruta se rechaza.
var HD_RUTAS_LECTURA = [
  '/tickets/list',
  '/homeT/getNewTicketCatalogs',
  '/tickets/getConversationTickets',
  '/tickets/catalog'
];

/* ===================== Token ===================== */

function hdGuardarToken() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Token de Help Desk',
    'Pega aquí el token de Help Desk (Ctrl+V).\n\nCómo obtenerlo: abre Help Desk con tu sesión iniciada y da clic ' +
    'en el marcador "Token HD" de la barra de favoritos: el token se copia solo.\n\n' +
    'El token se guarda oculto en el script, no en la hoja.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var token = (r.getResponseText() || '').trim().replace(/^"|"$/g, '');
  if (!token) { ui.alert('No se guardó: el token está vacío.'); return; }
  PropertiesService.getScriptProperties().setProperty(HD.PROP_TOKEN, token);
  ui.alert('Token guardado. Ahora usa "Probar conexión".');
}

function hdToken_() {
  var t = PropertiesService.getScriptProperties().getProperty(HD.PROP_TOKEN);
  if (!t) throw new Error('Falta el token de Help Desk. En Help Desk da clic en el marcador "Token HD" y pégalo en: Help Desk → Administrador → 1. Guardar token.');
  return t;
}

/* ===================== Llamadas ===================== */

function hdPeticion_(ruta, cuerpo) {
  if (HD_RUTAS_LECTURA.indexOf(ruta) < 0) throw new Error('Ruta no permitida: ' + ruta);
  var opciones = {
    method: ruta === '/tickets/catalog' ? 'get' : 'post',
    contentType: 'application/json',
    headers: { authorization: hdToken_() },
    muteHttpExceptions: true
  };
  if (opciones.method === 'post') opciones.payload = JSON.stringify(cuerpo || {});
  return { url: HD.BASE + ruta, opciones: opciones };
}

function hdLeerRespuesta_(resp, ruta) {
  var code = resp.getResponseCode();
  var texto = resp.getContentText();
  if (code >= 400) throw new Error('Help Desk respondió ' + code + ' en ' + ruta + ': ' + texto.substring(0, 200));
  var datos;
  try { datos = JSON.parse(texto); } catch (e) {
    throw new Error('Respuesta no válida de Help Desk en ' + ruta + ': ' + texto.substring(0, 200));
  }
  // Help Desk responde HTTP 200 con status -2 cuando el token venció.
  if (datos && datos.status === -2) {
    throw new Error('El token de Help Desk venció. En Help Desk da clic en el marcador "Token HD" y pégalo en: Help Desk → Administrador → 1. Guardar token.');
  }
  // Help Desk rechaza la consulta con status 0 y un mensaje (p. ej. "No está permitido obtener más de 50 registros")
  if (ruta === '/tickets/list' && datos && datos.status === 0 && datos.message && !hdExtraerTickets_(datos).length) {
    throw new Error('Help Desk rechazó la consulta: ' + datos.message);
  }
  return datos;
}

// Contador de consultas y límite de tiempo (Google corta a los 6 min; se detiene antes, ordenadamente)
var HD_STATS = { consultas: 0, inicio: Date.now(), limiteMs: 270000 };
function hdSinTiempo_() { return Date.now() - HD_STATS.inicio > HD_STATS.limiteMs; }

function hdPost_(ruta, cuerpo) {
  HD_STATS.consultas++;
  var p = hdPeticion_(ruta, cuerpo);
  return hdLeerRespuesta_(UrlFetchApp.fetch(p.url, p.opciones), ruta);
}

/** Varias llamadas en paralelo (de 20 en 20). Devuelve los resultados en el mismo orden. */
function hdPostVarios_(ruta, cuerpos) {
  var salida = [];
  for (var i = 0; i < cuerpos.length; i += 20) {
    var lote = cuerpos.slice(i, i + 20).map(function (c) {
      var p = hdPeticion_(ruta, c); var o = p.opciones; o.url = p.url; return o;
    });
    HD_STATS.consultas += lote.length;
    var resps = UrlFetchApp.fetchAll(lote);
    resps.forEach(function (r) {
      try { salida.push(hdLeerRespuesta_(r, ruta)); }
      catch (e) { if (/token/i.test(e.message)) throw e; salida.push({ _error: e.message }); }
    });
  }
  return salida;
}

/* ===================== Filtros y lista ===================== */

function hdFiltros_(extra) {
  var f = {
    idDepartamento: [], idArea: [], idStatus: [], idPriority: [], idAgent: [], idBranch: [], idForm: [],
    dateCreation: null, dateCreationEnd: null, idHeadquarter: [], toIdDepartment: [], idUser: [], idCrea: [],
    idTicket: [], headC: [], firstAnswer: null, nextAnswer: null, idProyecto: null, idCondominio: null,
    idLote: null, myTickets: null, departamento: [], area: [], idDepartmentCustomer: []
  };
  for (var k in extra) f[k] = extra[k];
  return f;
}

/** Busca el arreglo de tickets sin importar cómo venga envuelto. */
function hdExtraerTickets_(datos) {
  if (!datos) return [];
  if (Array.isArray(datos.tickets)) return datos.tickets;
  if (datos.data && Array.isArray(datos.data.tickets)) return datos.data.tickets;
  if (datos.datas && Array.isArray(datos.datas.tickets)) return datos.datas.tickets;
  if (Array.isArray(datos.data)) return datos.data;
  return [];
}

/**
 * LECTURA RÁPIDA. Help Desk entrega los tickets del más nuevo al más viejo; se leen páginas
 * solo hasta llegar a un ticket que ya está en la hoja (maxConocido) o creado antes de "desde".
 * En el día a día es UNA sola consulta. Si el orden no fuera del más nuevo al más viejo,
 * sigue leyendo hasta el final para no perder tickets.
 */
function hdListarRecientes_(filtrosExtra, maxConocido, desde) {
  var todos = [], vistos = {}, ultimo = null, vueltas = 0;
  while (vueltas++ < 200 && !hdSinTiempo_()) {
    var pag = { rowsPerPage: HD.FILAS_POR_PAGINA };
    if (ultimo) pag.nextPageLastIdTicket = ultimo;
    var lote = hdExtraerTickets_(hdPost_('/tickets/list', { filters: hdFiltros_(filtrosExtra), pagination: pag }));
    var nuevos = lote.filter(function (t) { return !vistos[t.idTicket]; });
    if (!nuevos.length) break;
    nuevos.forEach(function (t) { vistos[t.idTicket] = true; todos.push(t); });
    var masViejo = lote[lote.length - 1];
    ultimo = masViejo.idTicket;
    if (lote.length < HD.FILAS_POR_PAGINA) break;
    var descendente = lote[0].idTicket > masViejo.idTicket;
    if (!descendente || (!maxConocido && !desde)) continue;
    var f = hdFecha_(masViejo.dateCreationDB);
    if ((maxConocido && masViejo.idTicket <= maxConocido) || (desde && f && f < desde)) break;
  }
  return todos;
}

/** Lectura completa del área (solo para "Revisión completa"). */
function hdListarTodos_(filtrosExtra) { return hdListarRecientes_(filtrosExtra, null, null); }

/** Tickets específicos por número, sin importar el área. Consultas en paralelo de 50 en 50. */
function hdTicketsPorNumero_(numeros) {
  var cuerpos = [];
  for (var i = 0; i < numeros.length; i += HD.FILAS_POR_PAGINA) {
    cuerpos.push({ filters: hdFiltros_({ idTicket: numeros.slice(i, i + HD.FILAS_POR_PAGINA) }), pagination: { rowsPerPage: HD.FILAS_POR_PAGINA } });
  }
  var res = [];
  hdPostVarios_('/tickets/list', cuerpos).forEach(function (d) { if (!d._error) res = res.concat(hdExtraerTickets_(d)); });
  return res;
}

/* ===================== Formulario y conversación ===================== */

function hdNormalizar_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}

/**
 * Convierte la respuesta de getNewTicketCatalogs en { "nombre normalizado del campo": valor }.
 * Los campos se reconocen por NOMBRE porque el idField cambia entre formularios.
 */
function hdCamposFormulario_(datos) {
  var fd = (datos && datos.fields && datos.fields.datas) || (datos && datos.datas) || {};
  var def = (fd.arrayForm && fd.arrayForm.fields) || [];
  var resp = fd.dataAnswer || [];
  var dep = {};
  (fd.dependentForm || []).forEach(function (d) { dep[String(d.idDependentField)] = d.title; });
  var nombrePorId = {}, tipoPorId = {};
  def.forEach(function (f) { nombrePorId[f.idField] = f.tagAgent || f.tagCustomer; tipoPorId[f.idField] = f.type; });
  var out = {};
  resp.forEach(function (a) {
    var nombre = hdNormalizar_(nombrePorId[a.idField]);
    if (!nombre) return;
    var v = a.value;
    if (tipoPorId[a.idField] === 'dependent' && dep[String(v)]) v = dep[String(v)];
    out[nombre] = v === null || v === undefined ? '' : String(v).trim();
  });
  return out;
}

/** Busca un campo del formulario por varios nombres posibles. */
function hdCampo_(campos, nombres) {
  for (var i = 0; i < nombres.length; i++) {
    var n = hdNormalizar_(nombres[i]);
    if (campos[n]) return campos[n];
  }
  return '';
}

/**
 * Resume la conversación: última respuesta del solicitante y última de otra persona
 * (agente). Ignora notas internas (isPrivate = 1).
 */
function hdResumenConversacion_(datos) {
  var conv = (datos && (datos.conversation || (datos.data && datos.data.conversation))) || [];
  var r = { ultSolicitante: null, ultAgente: null, quienAgente: '' };
  conv.forEach(function (m) {
    if (m.isPrivate === 1) return;
    var f = hdFecha_(m.dateCreation);
    if (!f) return;
    if (m.idUser === m.idCreaTk) {
      if (!r.ultSolicitante || f > r.ultSolicitante) r.ultSolicitante = f;
    } else if (!r.ultAgente || f > r.ultAgente) { r.ultAgente = f; r.quienAgente = m.nameAnswer || ''; }
  });
  return r;
}

/** Firma de un ticket: si no cambia, no se vuelve a pedir su conversación. */
function hdFirma_(t) { return [t.idStatus, t.idAgent, t.lastAgentCommentDate, t.lastUserCommentDate, t.dateCloseLong].join('|'); }

/* ===================== Utilidades ===================== */

/**
 * Convierte fechas de Help Desk a Date. Help Desk marca algunas fechas con "Z" (UTC)
 * pero en realidad son hora local, así que se ignora la zona.
 * Acepta: "2026-12-07 10:31:58", "2026-12-07T16:00:58.990Z", "07/12/2026 16:00", "1/11/2026".
 */
function hdFecha_(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  var s = String(v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/)))
    return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: (\d{1,2}):(\d{2}))?/)))
    return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
  return null;
}

function hdSoloDia_(d) { return d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : ''; }

function hdTxt_(s) { return String(s === null || s === undefined ? '' : s).replace(/\t/g, ' ').trim(); }

function hdIgual_(a, b) {
  if (a instanceof Date || b instanceof Date) {
    return a instanceof Date && b instanceof Date && a.getTime() === b.getTime();
  }
  return String(a === null || a === undefined ? '' : a) === String(b === null || b === undefined ? '' : b);
}

/**
 * Lee una fecha de CONFIG sin desfase de zona horaria: toma el día que se VE en la hoja
 * (redondeando al día más cercano) y lo devuelve a medianoche.
 */
function hdDiaDeCelda_(celda) {
  var v = celda.getValue();
  if (!(v instanceof Date)) { var d = hdFecha_(celda.getDisplayValue()); return d ? hdSoloDia_(d) : null; }
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var p = Utilities.formatDate(new Date(v.getTime() + 12 * 3600 * 1000), tz, 'yyyy-M-d').split('-');
  return new Date(+p[0], +p[1] - 1, +p[2]);
}

/** Escribe una fecha (solo día) en la celda, en la zona horaria de la hoja y con formato dd/mm/aaaa. */
function hdEscribirDia_(celda, dia) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var f = Utilities.parseDate(dia.getFullYear() + '-' + (dia.getMonth() + 1) + '-' + dia.getDate() + ' 12:00', tz, 'yyyy-M-d HH:mm');
  celda.setValue(f).setNumberFormat('dd/mm/yyyy');
}

/** Busca (o agrega) un parámetro en CONFIG HD por el texto de la columna A y escribe su valor. */
function hdConfigFila_(hojaConfig, clave, ayuda) {
  var n = Math.max(hojaConfig.getLastRow(), 1);
  var a = hojaConfig.getRange(1, 1, n, 1).getValues();
  for (var i = 0; i < a.length; i++) if (hdNormalizar_(a[i][0]) === hdNormalizar_(clave)) return i + 1;
  hojaConfig.getRange(n + 1, 1, 1, 3).setValues([[clave, '', ayuda || '']]);
  return n + 1;
}

/** Encuentra la columna por el texto del encabezado (sin importar mayúsculas/acentos). */
function hdMapaColumnas_(hoja, filaEnc) {
  var enc = hoja.getRange(filaEnc, 1, 1, hoja.getLastColumn()).getValues()[0];
  var mapa = {};
  enc.forEach(function (h, i) { var k = hdNormalizar_(h); if (k && !mapa[k]) mapa[k] = i + 1; });
  return mapa;
}

function hdCol_(mapa, nombre, obligatoria) {
  var c = mapa[hdNormalizar_(nombre)];
  if (!c && obligatoria) throw new Error('No encontré la columna "' + nombre + '". No cambies los encabezados.');
  return c || 0;
}

/**
 * Escribe solo las celdas que cambiaron. cambios = [{ fila, col, valor }].
 * Si una columna tiene muchos cambios (primera carga), la escribe completa de una vez,
 * conservando las fórmulas de las filas que no cambiaron.
 */
function hdEscribirCambios_(hoja, primera, valores, formulas, cambios) {
  var porCol = {};
  cambios.forEach(function (x) { (porCol[x.col] = porCol[x.col] || []).push(x); });
  Object.keys(porCol).forEach(function (c) {
    c = +c;
    var lista = porCol[c];
    if (lista.length > 40) {
      var cambiadas = {};
      lista.forEach(function (x) { cambiadas[x.fila] = x.valor; });
      var col = valores.map(function (r, i) {
        if (cambiadas.hasOwnProperty(i)) return [cambiadas[i]];
        return [formulas && formulas[i][c - 1] ? formulas[i][c - 1] : r[c - 1]];
      });
      hoja.getRange(primera, c, col.length, 1).setValues(col);
    } else {
      lista.forEach(function (x) { hoja.getRange(primera + x.fila, c).setValue(x.valor); });
    }
  });
}

/** Bitácora (evidencia). Las corridas automáticas solo se anotan si hubo cambios o error. */
function hdBitacora_(ss, datos) {
  if (datos.tipo === 'Automática' && !datos.nuevos && !datos.cambios && datos.detalle.indexOf('ERROR') !== 0) return;
  var h = ss.getSheetByName('BITÁCORA HD');
  if (!h) {
    h = ss.insertSheet('BITÁCORA HD');
    h.appendRow(['FECHA Y HORA', 'USUARIO', 'TIPO', 'TICKETS NUEVOS', 'TICKETS ACTUALIZADOS', 'CAMBIOS DE ESTATUS', 'DURACIÓN (seg)', 'RESULTADO / DETALLE']);
    h.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff');
    h.setFrozenRows(1);
  }
  h.appendRow([new Date(), Session.getActiveUser().getEmail() || 'automático', datos.tipo, datos.nuevos,
    datos.actualizados, datos.cambios, datos.segundos, datos.detalle]);
}

function hdAviso_(titulo, texto) {
  try { SpreadsheetApp.getUi().alert(titulo, texto, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { Logger.log(titulo + ': ' + texto); } // en ejecución automática no hay ventana
}

function hdEsAutomatico_() {
  try { SpreadsheetApp.getUi(); return false; } catch (e) { return true; }
}

/* ===================== Prueba de conexión ===================== */

function hdProbarConexion() {
  try {
    var inicio = Date.now();
    hdPost_('/tickets/catalog');
    var area = (typeof AREA_HD !== 'undefined') ? AREA_HD : HD.AREA_VENTAS;
    var datos = hdPost_('/tickets/list', {
      filters: hdFiltros_({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [area] }),
      pagination: { rowsPerPage: 5 }
    });
    if (datos && datos.status === 0 && datos.message) throw new Error('Help Desk rechazó la consulta: ' + datos.message);
    var t = hdExtraerTickets_(datos);
    hdAviso_('Conexión correcta ✔',
      'Help Desk respondió desde Google en ' + ((Date.now() - inicio) / 1000).toFixed(1) + ' seg.\n\nTickets en el área: ' +
      (datos.cantTotalTickets || '?') + '\nÚltimo ticket: #' + (t[0] ? t[0].idTicket + ' – ' + t[0].title : 'sin datos'));
  } catch (e) {
    hdAviso_('No se pudo conectar ✖', e.message);
  }
}

/* ===================== Actualización automática ===================== */

/**
 * true = esta corrida automática se salta. Solo corre en horario laboral: lunes a viernes de
 * HORA_INICIO a HORA_FIN (hora de Ciudad de México). El botón azul funciona a cualquier hora.
 */
function hdSaltarAutomatico_() {
  var ahora = new Date(), h = ahora.getHours(), d = ahora.getDay();
  return !(d >= 1 && d <= 5 && h >= HD.HORA_INICIO && h < HD.HORA_FIN);
}

function hdActivarAutomatico_(funcion) {
  hdDesactivarAutomatico_(funcion);
  ScriptApp.newTrigger(funcion).timeBased().everyMinutes(HD.MINUTOS_AUTOMATICO).create();
}

function hdDesactivarAutomatico_(funcion) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === funcion) ScriptApp.deleteTrigger(t);
  });
}

function hdAutomaticoActivo_(funcion) {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === funcion; });
}

/* ===================== Señalar columnas automáticas ===================== */

var HD_COLOR_AUTO = '#34a853';      // línea VERDE: la herramienta la llena y la actualiza siempre. NO editar
var HD_COLOR_INICIAL = '#f9ab00';   // línea AMARILLA: se llena sola SOLO al crear la fila; después se puede corregir
var HD_NOTA_AUTO = '🤖 AUTOMÁTICO – Help Desk (línea verde).\nLa herramienta llena y actualiza esta columna.\nNo la edites: cualquier cambio se reemplaza en la siguiente actualización.';
var HD_NOTA_INICIAL = '✏️ SE LLENA SOLA AL CREAR LA FILA (línea amarilla).\nCuando entra un ticket nuevo, la herramienta pone este dato una sola vez.\nSi viene mal, corrígelo: la herramienta ya no lo vuelve a cambiar.';
// Colores que puso la versión 1 en los encabezados (se regresan al color original)
var HD_COLORES_V1 = ['#c6efce', '#fff2cc', '#d9e7f5'];

/**
 * Señala las columnas de la herramienta SIN cambiar el color del encabezado:
 * agrega una línea gruesa de color debajo del encabezado, una nota explicativa y
 * protección de "solo advertencia" en las automáticas (Google avisa antes de editarlas).
 * cols: { auto: [números de columna], inicial: [números de columna] }
 */
function hdMarcarColumnas_(hoja, filaEnc, cols) {
  hoja.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
    if (p.getDescription() === 'HD-AUTO') p.remove();
  });
  var nCols = hoja.getLastColumn();
  var enc = hoja.getRange(filaEnc, 1, 1, nCols);
  var fondos = enc.getBackgrounds()[0], letras = enc.getFontColors()[0];
  var auto = (cols.auto || []).filter(Boolean), inicial = (cols.inicial || []).filter(Boolean);

  // Color original de los encabezados: el más común entre los que la herramienta no tocó
  var cuenta = {}, refF = null, refL = null, max = 0;
  fondos.forEach(function (f, i) {
    f = String(f).toLowerCase();
    if (HD_COLORES_V1.indexOf(f) >= 0 || f === '#ffffff') return;
    var k = f + '|' + letras[i];
    cuenta[k] = (cuenta[k] || 0) + 1;
    if (cuenta[k] > max) { max = cuenta[k]; refF = f; refL = letras[i]; }
  });
  // Regresar al color original los encabezados que pintó la versión 1
  fondos.forEach(function (f, i) {
    if (refF && HD_COLORES_V1.indexOf(String(f).toLowerCase()) >= 0) {
      hoja.getRange(filaEnc, i + 1).setBackground(refF).setFontColor(refL);
    }
  });

  var filas = Math.max(hoja.getMaxRows() - filaEnc, 1);
  var grueso = SpreadsheetApp.BorderStyle.SOLID_THICK;
  auto.forEach(function (c) {
    hoja.getRange(filaEnc, c).setBorder(null, null, true, null, null, null, HD_COLOR_AUTO, grueso).setNote(HD_NOTA_AUTO);
    // Sin protección: el aviso "Estás intentando editar…" estorbaba al trabajar. La línea verde y la nota bastan.
  });
  inicial.forEach(function (c) {
    hoja.getRange(filaEnc, c).setBorder(null, null, true, null, null, null, HD_COLOR_INICIAL, grueso).setNote(HD_NOTA_INICIAL);
  });
}

/** Quita la leyenda de la versión 1 (celdas sueltas en la fila indicada). */
function hdQuitarLeyendaV1_(hoja, fila) {
  var n = hoja.getLastColumn(); if (!n) return;
  var v = hoja.getRange(fila, 1, 1, n).getValues()[0];
  v.forEach(function (x, i) {
    var s = String(x);
    if (s.indexOf('🤖 AUTOMÁTICO (no editar)') === 0 || s.indexOf('✏️ SE LLENA SOLA AL CREAR') === 0) {
      hoja.getRange(fila, i + 1).clearContent().setBackground(null);
    }
  });
}

/**
 * Filas compactas: altura fija (21 px) y texto recortado, para que una descripción larga no haga
 * crecer la fila. filas = números de fila de la hoja.
 */
function hdFilasCompactas_(hoja, filas, nCols) {
  filas = filas.slice().sort(function (a, b) { return a - b; });
  var i = 0;
  while (i < filas.length) {
    var j = i;
    while (j + 1 < filas.length && filas[j + 1] === filas[j] + 1) j++;
    hoja.getRange(filas[i], 1, j - i + 1, nCols).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    hoja.setRowHeightsForced(filas[i], j - i + 1, 21);
    i = j + 1;
  }
}

/** Una sola vez por hoja: quita el aviso de protección y compacta las filas que agregó la herramienta. */
function hdArregloUnaVez_(hoja, filasHD, nCols) {
  var p = PropertiesService.getDocumentProperties();
  if (p.getProperty('HD_ARREGLO_FILAS_V1')) return;
  hoja.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (x) {
    if (x.getDescription() === 'HD-AUTO') x.remove();
  });
  if (filasHD.length) hdFilasCompactas_(hoja, filasHD, nCols);
  p.setProperty('HD_ARREGLO_FILAS_V1', new Date().toISOString());
}

/* ===================== Botón "Actualizar tickets" ===================== */

/**
 * Pone el botón azul "Actualizar tickets" (imagen con script asignado) en la celda indicada.
 * Si ya existe, lo reemplaza (no se duplica).
 */
function hdPonerBoton_(hoja, fila, col, funcion) {
  hoja.getImages().forEach(function (im) {
    try { if (im.getScript() === funcion || im.getAltTextTitle() === 'Actualizar tickets') im.remove(); } catch (e) {}
  });
  if (col > hoja.getMaxColumns()) hoja.insertColumnsAfter(hoja.getMaxColumns(), col - hoja.getMaxColumns());
  var blob = Utilities.newBlob(Utilities.base64Decode(HD_BOTON_PNG), 'image/png', 'actualizar.png');
  var img = hoja.insertImage(blob, col, fila, 4, 3);
  img.setWidth(190).setHeight(36);
  img.setAltTextTitle('Actualizar tickets');
  img.assignScript(funcion);
  return img;
}

// Imagen del botón (PNG en base64).
var HD_BOTON_PNG = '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';

/* ===================== Listas desplegables (validación de datos) ===================== */

var HD_CACHE_LISTAS = {};

/** Valores permitidos de una celda con lista desplegable que RECHAZA valores fuera de lista; si no, null. */
function hdValoresLista_(dv) {
  if (!dv || dv.getAllowInvalid()) return null;
  var tipo = dv.getCriteriaType(), v = dv.getCriteriaValues(), T = SpreadsheetApp.DataValidationCriteria;
  if (tipo === T.VALUE_IN_LIST) return v[0].map(String);
  if (tipo === T.VALUE_IN_RANGE) {
    var clave = v[0].getSheet().getName() + '!' + v[0].getA1Notation();
    if (!HD_CACHE_LISTAS[clave]) {
      HD_CACHE_LISTAS[clave] = v[0].getValues().map(function (r) { return String(r[0]); }).filter(String);
    }
    return HD_CACHE_LISTAS[clave];
  }
  return null;
}

/**
 * Lista permitida de una columna. Se lee de UNA celda de muestra (las demás filas tienen la misma
 * regla); leer la regla de miles de filas hacía muy lenta la actualización.
 */
function hdListaColumna_(hoja, filasMuestra, col) {
  if (!col) return null;
  for (var i = 0; i < filasMuestra.length; i++) {
    if (!filasMuestra[i]) continue;
    var l = hdValoresLista_(hoja.getRange(filasMuestra[i], col).getDataValidation());
    if (l) return l;
  }
  return null;
}

/**
 * Ajusta un valor a la lista desplegable: busca el mismo texto (sin importar acentos/mayúsculas)
 * o una palabra del valor que esté en la lista. Si no hay lista devuelve el valor tal cual.
 * Si hay lista y no coincide devuelve null (NO se escribe, para no romper la validación).
 */
function hdAjustarALista_(lista, valor) {
  if (!lista || valor === '' || valor === null || valor instanceof Date) return valor;
  var k = hdNormalizar_(valor), i;
  for (i = 0; i < lista.length; i++) if (hdNormalizar_(lista[i]) === k) return lista[i];
  var palabras = k.split(' ');
  for (i = 0; i < lista.length; i++) if (palabras.indexOf(hdNormalizar_(lista[i])) >= 0) return lista[i];
  return null;
}

/* ===================== Diagnóstico ===================== */

/**
 * Hace consultas de prueba a Help Desk (solo lectura) y escribe cada resultado al momento en la
 * hoja "DIAGNÓSTICO HD", para encontrar por qué no llegan tickets o por qué tarda.
 */
function hdDiagnostico() {
  var ss = SpreadsheetApp.getActive();
  var h = ss.getSheetByName('DIAGNÓSTICO HD') || ss.insertSheet('DIAGNÓSTICO HD');
  h.clear();
  h.appendRow(['PRUEBA', 'SEGUNDOS', 'RESULTADO']);
  h.getRange(1, 1, 1, 3).setFontWeight('bold');
  var area = (typeof AREA_HD !== 'undefined') ? AREA_HD : HD.AREA_VENTAS;
  function prueba(nombre, fn) {
    var t0 = Date.now(), r;
    try { r = fn(); } catch (e) { r = 'ERROR: ' + e.message; }
    h.appendRow([nombre, ((Date.now() - t0) / 1000).toFixed(1), String(r).substring(0, 45000)]);
    SpreadsheetApp.flush();
  }
  function resumen(d) {
    var t = hdExtraerTickets_(d);
    var llaves = d ? Object.keys(d).join(',') : '';
    var areas = {};
    t.forEach(function (x) { var k = (x.idArea || x.idAreaAgent || '?') + ' ' + (x.nameArea || ''); areas[k] = (areas[k] || 0) + 1; });
    return 'respuesta: {' + llaves + '} | status: ' + (d && d.status) + ' | total: ' + (d && (d.cantTotalTickets || d.totalTickets)) +
      ' | recibidos: ' + t.length + ' | ids: ' + t.slice(0, 5).map(function (x) { return x.idTicket; }).join(',') +
      (t.length > 5 ? ' … ' + t[t.length - 1].idTicket : '') + ' | áreas: ' + JSON.stringify(areas) +
      (t[0] ? ' | campos del ticket: ' + Object.keys(t[0]).join(',') + ' | ejemplo: ' + JSON.stringify(t[0]).substring(0, 1500) : '') +
      (!t.length && d ? ' | respuesta completa: ' + JSON.stringify(d).substring(0, 1500) : '');
  }
  function lista(filtros, extra) {
    var cuerpo = { filters: hdFiltros_(filtros), pagination: { rowsPerPage: HD.FILAS_POR_PAGINA } };
    for (var k in (extra || {})) cuerpo[k] = extra[k];
    return resumen(hdPost_('/tickets/list', cuerpo));
  }
  prueba('Token guardado', function () { return hdToken_() ? 'sí (' + hdToken_().length + ' caracteres)' : 'no'; });
  prueba('Catálogo', function () { var d = hdPost_('/tickets/catalog'); return 'llaves: ' + Object.keys(d || {}).join(','); });
  prueba('Lista depto 29 + área ' + area, function () { return lista({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [area] }); });
  prueba('Lista depto 29 + área ' + area + ' (isTramite false)', function () { return lista({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [area] }, { isTramite: false }); });
  prueba('Lista depto 29 + área ' + area + ' (isTramite true)', function () { return lista({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [area] }, { isTramite: true }); });
  prueba('Lista solo área ' + area, function () { return lista({ idArea: [area] }); });
  prueba('Lista solo depto 29', function () { return lista({ idDepartamento: [HD.DEPTO_CONTRALORIA] }); });
  prueba('Lista sin filtros', function () { return lista({}); });
  hdAviso_('Diagnóstico listo', 'Revisa la hoja "DIAGNÓSTICO HD" y mándale una captura a Gael/Claude.');
}
