/**
 * HelpDesk_API.gs  -  Conexión de solo lectura con Help Desk (Ciudad Maderas)
 * Contraloría · Control Interno · Gael Núñez · diciembre 2026
 *
 * Este archivo es IGUAL en los dos proyectos (Solicitud de Ventas y Postventa).
 * Solo usa consultas de LECTURA. Nunca crea, edita, asigna, cierra ni marca tickets como vistos.
 */

var HD = {
  BASE: 'https://helpdesk-backend.gphsis.com',
  DEPTO_CONTRALORIA: 29,
  AREA_VENTAS: 195,
  AREA_POSTVENTA: 190,
  FILAS_POR_PAGINA: 100,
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
    'Pega el token de Help Desk.\n\nCómo obtenerlo: abre Help Desk con tu sesión, presiona F12 → Consola, ' +
    'escribe  localStorage.getItem("token")  y copia el resultado (sin comillas).\n\n' +
    'El token se guarda oculto en el script, no en la hoja.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var token = (r.getResponseText() || '').trim().replace(/^"|"$/g, '');
  if (!token) { ui.alert('No se guardó: el token está vacío.'); return; }
  PropertiesService.getScriptProperties().setProperty(HD.PROP_TOKEN, token);
  ui.alert('Token guardado. Ahora usa "Probar conexión".');
}

function hdToken_() {
  var t = PropertiesService.getScriptProperties().getProperty(HD.PROP_TOKEN);
  if (!t) throw new Error('Falta el token de Help Desk. Menú Help Desk → Administrador → Guardar token.');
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
    throw new Error('El token de Help Desk venció o no es válido. Pide al administrador que lo renueve (Help Desk → Administrador → Guardar token).');
  }
  return datos;
}

function hdPost_(ruta, cuerpo) {
  var p = hdPeticion_(ruta, cuerpo);
  return hdLeerRespuesta_(UrlFetchApp.fetch(p.url, p.opciones), ruta);
}

/** Varias llamadas en paralelo (de 10 en 10). Devuelve los resultados en el mismo orden. */
function hdPostVarios_(ruta, cuerpos) {
  var salida = [];
  for (var i = 0; i < cuerpos.length; i += 10) {
    var lote = cuerpos.slice(i, i + 10).map(function (c) {
      var p = hdPeticion_(ruta, c); var o = p.opciones; o.url = p.url; return o;
    });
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
 * Trae TODOS los tickets que cumplan los filtros, recorriendo las páginas
 * (paginación por número de ticket: nextPageLastIdTicket).
 */
function hdListarTodos_(filtrosExtra) {
  var todos = [], vistos = {}, ultimo = null, vueltas = 0;
  while (vueltas++ < 200) {
    var pag = { rowsPerPage: HD.FILAS_POR_PAGINA };
    if (ultimo) pag.nextPageLastIdTicket = ultimo;
    var datos = hdPost_('/tickets/list', { filters: hdFiltros_(filtrosExtra), pagination: pag });
    var lote = hdExtraerTickets_(datos);
    var nuevos = lote.filter(function (t) { return !vistos[t.idTicket]; });
    if (!nuevos.length) break;
    nuevos.forEach(function (t) { vistos[t.idTicket] = true; todos.push(t); });
    ultimo = lote[lote.length - 1].idTicket;
    if (lote.length < HD.FILAS_POR_PAGINA) break;
  }
  return todos;
}

/** Tickets específicos por número (de 50 en 50), sin importar el área. */
function hdTicketsPorNumero_(numeros) {
  var res = [];
  for (var i = 0; i < numeros.length; i += 50) {
    res = res.concat(hdListarTodos_({ idTicket: numeros.slice(i, i + 50) }));
  }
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

/* ===================== Utilidades ===================== */

/**
 * Convierte fechas de Help Desk a Date. Help Desk marca algunas fechas con "Z" (UTC)
 * pero en realidad son hora local, así que se ignora la zona.
 * Acepta: "2026-12-07 10:31:58", "2026-12-07T16:00:58.990Z", "07/12/2026 16:00".
 */
function hdFecha_(v) {
  if (!v) return null;
  var s = String(v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/)))
    return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
  if ((m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})(?: (\d{2}):(\d{2}))?/)))
    return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
  return null;
}

function hdSoloDia_(d) { return d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : ''; }

function hdTxt_(s) { return String(s === null || s === undefined ? '' : s).replace(/\t/g, ' ').trim(); }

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

/** Bitácora de cada actualización (evidencia). */
function hdBitacora_(ss, datos) {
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

/* ===================== Prueba de conexión ===================== */

function hdProbarConexion() {
  try {
    var cat = hdPost_('/tickets/catalog');
    var area = (typeof AREA_HD !== 'undefined') ? AREA_HD : HD.AREA_VENTAS;
    var datos = hdPost_('/tickets/list', {
      filters: hdFiltros_({ idDepartamento: [HD.DEPTO_CONTRALORIA], idArea: [area] }),
      pagination: { rowsPerPage: 5 }
    });
    var t = hdExtraerTickets_(datos);
    hdAviso_('Conexión correcta ✔',
      'Help Desk respondió desde Google.\n\nTickets en el área: ' + (datos.cantTotalTickets || '?') +
      '\nÚltimo ticket: #' + (t[0] ? t[0].idTicket + ' – ' + t[0].title : 'sin datos'));
  } catch (e) {
    hdAviso_('No se pudo conectar ✖', e.message);
  }
}
