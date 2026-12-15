/**
 * Menú «Atrasos» de la hoja de Silvia (07/12/2026). Solo dos cosas:
 *   ✉  Crear borradores de la semana: un borrador por área en el Gmail de quien da clic (sin destinatarios), con el
 *      texto de siempre y la tabla de lotes, responsables y montos (armado de borradores/: Borradores.crear).
 *   📁 Abrir la carpeta de la semana: ligas a la carpeta de Drive y a cada Excel.
 *
 * Proyecto PEGADO a la hoja (Real y Pruebas). Lee solo la hoja: la pestaña «Seguimiento» (lotes «Por avisar») y la
 * oculta «Excel de la semana», que llena la micro página cada lunes (Evaluador.anotarExceles). Sin configuración.
 *   🔎 Ver historial del lote: todas las semanas en que salió (también antes del sistema) y sus movimientos del CRM.
 *   ➕ Agregar incidencia: un renglón «Incidencia» en «Seguimiento» (llegan por correo, el CRM no las da).
 * Solo avisos nativos y una ventana de ligas: nada llama al servidor desde HTML (eso se cuelga con varias cuentas de
 * Google abiertas en el navegador).
 */
var HOJA_ = 'Seguimiento', EXCEL_ = 'Excel de la semana';
var MESES_ = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE',
              'NOVIEMBRE', 'DICIEMBRE'];
var PUESTOS_ = [['DIRECTOR', 'Director'], ['SUBDIRECTOR', 'Subdirector'], ['GERENTE', 'Gerente'],
                ['COORDINADOR', 'Coordinador'], ['EJECUTIVO', 'Responsable (ejecutivo)']];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Atrasos')
    .addItem('✉  Crear borradores de la semana', 'menuBorradores')
    .addItem('📁  Abrir la carpeta de la semana', 'menuCarpeta')
    .addItem('➕  Agregar incidencia', 'menuIncidencia')
    .addItem('🔎  Ver historial del lote', 'menuHistorial')
    .addSeparator()
    .addItem('➜  Mandar a CH' + (CH_ID_ === CH_PRUEBAS_ ? ' (PRUEBAS)' : ''), 'menuMandarCH')
    .addSeparator()
    .addItem('🔒  Activar «ELIMINAR» (una vez)', 'menuActivarEliminar')
    .addToUi();
}

// ── DESCUENTOS CH ──────────────────────────────────────────────────────────────────────────────────
// Por ahora SIEMPRE al de PRUEBAS. Para pasar al real: CH_ID_ = CH_REAL_ y quitar el candado de menuMandarCH (con el
// visto bueno del usuario).
var CH_PRUEBAS_ = '1wJQhYTPdRTyyJtnzfQFpQXtJMbcL8aY2LokuHscuTdM';
var CH_REAL_ = '1KG4QQ6DVKdhtdXglAr_RDdNVktLXxhI9kW09Bp5O6hw';
var CH_ID_ = CH_PRUEBAS_;
var CH_PESTANA_ = 'DESC. ATRASOS CASAS';
var HOJA_REAL_ = '1Cbyi92HjkVEB6rnvnrKXr-hU9PzY5CdYM6cnwVOV9sA';   // la hoja de Silvia (Real)

function normCH_(s) { return sinAcentos_(String(s == null ? '' : s)).toUpperCase().replace(/\s+/g, ' ').trim(); }

/**
 * Los renglones de «Para CH» que de verdad faltan en DESCUENTOS CH. paraCh y existentes = [{ENCABEZADO: valor}].
 * Ya está = misma persona + mismas observaciones (el lote) + mismo asunto. Devuelve { nuevos, repetidos, sinDepto }.
 */
function nuevosCH_(paraCh, existentes) {
  var clave = function (r) { return [normCH_(r['NOMBRE']), normCH_(r['OBSERVACIONES']), normCH_(r['LINK CORREO'])].join('|'); };
  var ya = {};
  existentes.forEach(function (r) { ya[clave(r)] = true; });
  var nuevos = [], repetidos = 0, sinDepto = [];
  paraCh.forEach(function (r) {
    if (String(r['PROYECTO'] || '') !== 'CASAS PREMIUM') return;
    if (!String(r['DEPTO'] || '').trim()) sinDepto.push(r['NOMBRE']);
    if (ya[clave(r)]) { repetidos++; return; }
    ya[clave(r)] = true;
    nuevos.push(r);
  });
  return { nuevos: nuevos, repetidos: repetidos, sinDepto: sinDepto };
}

/** Por qué no hay nada que mandar: nada palomeado, o lo palomeado todavía no está «Listo para CH» (o no tiene multa). */
function explicarNada_(ss) {
  var seg = ss.getSheetByName('Seguimiento');
  var es = seg.getRange(6, 1, 1, seg.getLastColumn()).getDisplayValues()[0], ns = Math.max(seg.getLastRow() - 6, 0);
  var cM = es.indexOf('Mandar a CH'), cE = es.indexOf('Estado'), cU = es.indexOf('Multa');
  var por = {}, n = 0, sinMulta = 0;
  if (ns && cM >= 0 && cE >= 0) {
    seg.getRange(7, 1, ns, es.length).getValues().forEach(function (r) {
      if (r[cM] !== true) return;
      n++;
      var e = String(r[cE] || '').split(' · ')[0];
      if (e === 'Listo para CH' && !(Number(r[cU]) > 0)) { sinMulta++; return; }
      por[e] = (por[e] || 0) + 1;
    });
  }
  if (!n) return 'No hay ningún lote palomeado.\n\n' +
    'Qué hacer:\n1. En "Seguimiento", busca los lotes con Estado "Listo para CH".\n2. Palomea su casilla "Mandar a CH".\n' +
    '3. Vuelve a dar clic en este botón.';
  var detalle = Object.keys(por).map(function (e) { return '• ' + por[e] + ' con Estado "' + e + '"'; });
  if (sinMulta) detalle.push('• ' + sinMulta + ' "Listo para CH" pero con multa de $0 (revisa la pestaña "Tarifas")');
  return 'Palomeaste ' + n + ' lote(s), pero ninguno se puede mandar todavía:\n' + detalle.join('\n') + '\n\n' +
    'Solo se mandan los lotes con Estado "Listo para CH". Un lote llega ahí cuando ya avisaste al área y decidiste ' +
    'multar (o se venció el plazo sin respuesta).';
}

/** Los lotes que trae «Para CH» (el lote va entre paréntesis al final de OBSERVACIONES). */
function lotesDe_(filas) {
  var o = {};
  filas.forEach(function (r) { var m = /\(([^)]+)\)\s*$/.exec(r['OBSERVACIONES'] || ''); if (m) o[m[1].trim()] = true; });
  return o;
}

/**
 * Después de mandar: en «Seguimiento», los renglones «Listo para CH» palomeados de esos lotes quedan con «Registrado en
 * CH» (→ ENVIADO, «Cerrado · en CH») y sin palomita. Devuelve cuántos renglones marcó.
 */
function marcarEnviados_(ss, lotes) {
  var seg = ss.getSheetByName('Seguimiento'), es = seg.getRange(6, 1, 1, seg.getLastColumn()).getDisplayValues()[0];
  var cL = es.indexOf('Lote'), cE = es.indexOf('Estado'), cR = es.indexOf('Registrado en CH'), cM = es.indexOf('Mandar a CH');
  if (cL < 0 || cE < 0 || cR < 0 || cM < 0) throw new Error('a la pestaña "Seguimiento" le falta una de estas columnas: Lote, Estado, Mandar a CH o Registrado en CH. Avísale a Ayrton.');
  var ns = Math.max(seg.getLastRow() - 6, 0), marcados = 0;
  if (!ns) return 0;
  var v = seg.getRange(7, 1, ns, es.length).getValues();
  var reg = v.map(function (r) { return [r[cR]]; }), man = v.map(function (r) { return [r[cM]]; });
  v.forEach(function (r, i) {
    if (r[cE] !== 'Listo para CH' || r[cM] !== true || !lotes[String(r[cL]).trim()]) return;
    man[i][0] = false;
    reg[i][0] = true;
    marcados++;
  });
  if (marcados) {
    seg.getRange(7, cR + 1, ns, 1).setValues(reg);
    seg.getRange(7, cM + 1, ns, 1).setValues(man);
  }
  return marcados;
}

/** «Para CH» → al final de « DESC. ATRASOS CASAS» (solo agrega) → marca «Registrado en CH» → mensaje para la capturista. */
function menuMandarCH() {
  var ui = SpreadsheetApp.getUi(), candado = LockService.getDocumentLock();
  if (!candado.tryLock(20000)) { ui.alert('Mandar a CH', 'Otra persona está mandando a CH en este momento. Espera un minuto y vuelve a intentar.', ui.ButtonSet.OK); return; }
  try {
    if (CH_ID_ === CH_REAL_) throw new Error('todavía no está autorizado mandar al DESCUENTOS CH real.');
    var ss = SpreadsheetApp.getActiveSpreadsheet(), pc = ss.getSheetByName('Para CH');
    if (!pc) throw new Error('no encontré la pestaña "Para CH" (está oculta, no la borres). Avísale a Ayrton.');
    var enc = pc.getRange(6, 1, 1, 16).getDisplayValues()[0], n = Math.max(pc.getLastRow() - 6, 0);
    var filas = n ? pc.getRange(7, 1, n, 16).getValues().map(function (r) { var o = {}; enc.forEach(function (t, j) { o[t] = r[j]; }); return o; }) : [];
    filas = filas.filter(function (r) { return r['PROYECTO'] === 'CASAS PREMIUM'; });
    if (!filas.length) {
      ui.alert('Mandar a CH', explicarNada_(ss), ui.ButtonSet.OK);
      return;
    }

    var ch = SpreadsheetApp.openById(CH_ID_);
    var h = ch.getSheets().filter(function (x) { return x.getName().trim() === CH_PESTANA_; })[0];
    if (!h) throw new Error('el archivo DESCUENTOS CH no tiene la pestaña "' + CH_PESTANA_.trim() + '". No se mandó nada.');
    var encCh = h.getRange(1, 1, 1, h.getLastColumn()).getDisplayValues()[0].map(function (x) { return x.trim(); });
    ['NOMBRE', 'DEPTO', 'MONTO', 'OBSERVACIONES', 'LINK CORREO'].forEach(function (k) {
      if (encCh.indexOf(k) < 0) throw new Error('a la pestaña "' + CH_PESTANA_.trim() + '" de DESCUENTOS CH le falta la columna "' + k + '". No se mandó nada.');
    });
    var nCh = Math.max(h.getLastRow() - 1, 0);
    var existentes = nCh ? h.getRange(2, 1, nCh, encCh.length).getDisplayValues().map(function (r) {
      var o = {}; encCh.forEach(function (t, j) { o[t] = r[j]; }); return o;
    }) : [];
    var x = nuevosCH_(filas, existentes);
    if (x.sinDepto.length) {
      throw new Error('no sé a qué departamento pertenecen estas personas: ' + x.sinDepto.slice(0, 5).join(', ') +
        (x.sinDepto.length > 5 ? ' (y ' + (x.sinDepto.length - 5) + ' más)' : '') + '.\n\n' +
        'Qué hacer: en la pestaña "Deptos CH", escribe el nombre de cada una y su departamento. Luego vuelve a dar clic aquí. ' +
        'No se mandó nada.');
    }
    var lotes = lotesDe_(x.nuevos), todos = lotesDe_(filas);
    var total = x.nuevos.reduce(function (s, r) { return s + (Number(r['MONTO']) || 0); }, 0);
    if (!x.nuevos.length) {                                 // todo ya estaba: solo quedan como ENVIADO
      var m0 = marcarEnviados_(ss, todos);
      SpreadsheetApp.flush();
      ui.alert('Mandar a CH', 'Estos lotes ya estaban en DESCUENTOS CH, así que no se agregó nada (no se duplica).\n\n' +
        'En "Seguimiento" quedan ' + m0 + ' renglón(es) como "ENVIADO".', ui.ButtonSet.OK);
      return;
    }
    var ok = ui.alert('Mandar a CH',
      'Voy a agregar ' + x.nuevos.length + ' descuento(s) de ' + Object.keys(lotes).length + ' lote(s), por ' + dinero_(total) +
      ' en total.\n\nVan al final de la pestaña "' + CH_PESTANA_.trim() + '" del archivo:\n' + ch.getName() +
      (CH_ID_ === CH_PRUEBAS_ ? '  (de PRUEBAS)' : '') +
      (x.repetidos ? '\n\n' + x.repetidos + ' descuento(s) ya estaban ahí: esos no se repiten.' : '') +
      '\n\nNo se borra ni se cambia nada de lo que ya está. ¿Los mando?', ui.ButtonSet.OK_CANCEL);
    if (ok !== ui.Button.OK) return;

    var datos = x.nuevos.map(function (r) { return encCh.map(function (t) { return t in r ? r[t] : ''; }); });
    h.getRange(h.getLastRow() + 1, 1, datos.length, encCh.length).setValues(datos);

    // los lotes mandados (y los que ya estaban) quedan ENVIADO. Mientras el destino sea el CH de PRUEBAS, en la hoja
    // Real esto también los marca: antes de arrancar con Silvia se limpian los renglones de prueba.
    var marcados = marcarEnviados_(ss, todos);
    SpreadsheetApp.flush();
    var msg = 'Hola. Ya quedaron ' + x.nuevos.length + ' descuento(s) de atrasos de casas en DESCUENTOS CH (pestaña ' + CH_PESTANA_ +
      '), por ' + dinero_(total) + '. Lotes: ' + Object.keys(lotes).sort().join(', ') + '. ¿Me ayudas a darlos de alta? Gracias.';
    var esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;'); };
    ui.showModalDialog(HtmlService.createHtmlOutput(
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#1F2A33;line-height:1.5">' +
      '<p style="background:#D4EDDA;color:#1E5E2E;padding:8px 10px;border-radius:6px">Listo. Se agregaron ' + x.nuevos.length +
      ' descuento(s) a DESCUENTOS CH' + (CH_ID_ === CH_PRUEBAS_ ? ' (de PRUEBAS)' : '') + '. En "Seguimiento", ' + marcados +
      ' renglón(es) ya dicen "ENVIADO".</p>' +
      '<p><b>Último paso:</b> avísale a la capturista. Da clic en el texto, cópialo (Ctrl+C) y mándaselo:</p>' +
      '<textarea style="width:100%;height:110px;font:inherit;padding:6px" onclick="this.select()">' + esc(msg) + '</textarea></div>')
      .setWidth(540).setHeight(300), 'Mandar a CH');
  } catch (e) {
    ui.alert('Mandar a CH', 'No se pudo mandar: ' + e.message, ui.ButtonSet.OK);
  } finally {
    candado.releaseLock();
  }
}

// ── funciones puras (se prueban en Node) ────────────────────────────────────────────────────────────

function sinAcentos_(s) {
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '');
}

/** 'AAAA-MM-DD' (lunes) → 'DEL 30 DE NOVIEMBRE AL 04 DE DICIEMBRE 2026' (igual que el asunto de Silvia). */
function rango_(lunes) {
  var a = new Date(lunes + 'T12:00:00Z'), b = new Date(a.getTime() + 4 * 86400000);
  var dd = function (d) { return ('0' + d.getUTCDate()).slice(-2); };
  if (a.getUTCMonth() === b.getUTCMonth()) return 'DEL ' + dd(a) + ' AL ' + dd(b) + ' DE ' + MESES_[b.getUTCMonth()] + ' ' + b.getUTCFullYear();
  return 'DEL ' + dd(a) + ' DE ' + MESES_[a.getUTCMonth()] + ' AL ' + dd(b) + ' DE ' + MESES_[b.getUTCMonth()] + ' ' + b.getUTCFullYear();
}

function asunto_(lunes, area) {
  return 'ATRASOS CASAS PREMIUM | ' + sinAcentos_(area).toUpperCase() + ' | ' + rango_(lunes);
}

/**
 * Los correos por armar: un grupo por semana y área con los lotes «Por avisar». filas = [{encabezado: valor}] de la
 * hoja (fechas 'AAAA-MM-DD'); tarifas = [{ linea, puesto, monto }]. Cada lote lleva la tabla del correo: por puesto,
 * su responsable y monto = días A COBRAR × tarifa (incidencia = 1 día; contrato de obra: solo el Director).
 * Días a cobrar = «Días a cobrar» (antes «Días nuevos»): el total menos lo ya cobrado en semanas anteriores. El correo
 * enseña los dos números (08/12/2026: antes el monto salía del total y en lotes repetidos se cobraba de más).
 */
function diasACobrar_(f) {
  var v = f['Días a cobrar'] != null ? f['Días a cobrar'] : f['Días nuevos'];
  return v === '' || v == null || isNaN(Number(v)) ? null : Number(v);
}

/**
 * puestos = {ÁREA|Puesto: true} de «Línea por área» (opcional, 09/12/2026): cada área lleva en el correo solo los
 * puestos que tiene (Jurídico: Director y ejecutivo). Antes salían todos y los vacíos sumaban monto «(por confirmar)».
 */
function grupos_(filas, tarifas, puestos) {
  var g = {}, lista = [];
  filas.forEach(function (f) {
    var est = String(f['Estado'] || '');                       // también lo que se llenó antes de avisar
    if (est.indexOf('Por avisar') !== 0 && !(est.indexOf('Revisa') === 0 && est.indexOf('"Avisé el"') >= 0)) return;
    var k = f['Semana'] + '|' + f['Área'];
    if (!g[k]) { g[k] = { semana: f['Semana'], area: f['Área'], asunto: asunto_(f['Semana'], f['Área']), lotes: [] }; lista.push(g[k]); }
    var incidencia = f['Tipo'] === 'Incidencia', obra = String(f['Contrato'] || '').indexOf('Obra') === 0;
    var totalDias = Number(f['Días de atraso']) || 0, cobrar = diasACobrar_(f);
    var dias = incidencia ? 1 : (cobrar == null ? totalDias : cobrar);
    var area = normCH_(f['Área']);
    var tiene = function (x) { return !puestos || x[0] === 'EJECUTIVO' || puestos[area + '|' + x[1]]; };
    var p = PUESTOS_.filter(function (x) { return !obra || x[1] === 'Director'; }).filter(tiene).map(function (x) {
      var puesto = x[0].charAt(0) + x[0].slice(1).toLowerCase();
      var t = tarifas.filter(function (y) { return y.linea === f['Línea de negocio'] && y.puesto === puesto; })[0];
      return [x[0], String(f[x[1]] || '').trim() || '(por confirmar)', t && t.monto > 0 ? t.monto * dias : null];
    });
    g[k].lotes.push({ l: f['Lote'], e: f['Estatus CRM'], d: f['Entrada al estatus'], n: incidencia ? 'Incidencia' : f['Días de atraso'],
                    c: incidencia ? null : dias, p: p });
  });
  lista.forEach(function (x) { x.lotes.sort(function (a, b) { return a.l < b.l ? -1 : 1; }); });
  return lista.sort(function (a, b) { return (a.semana + a.area) < (b.semana + b.area) ? -1 : 1; });
}

// ── leer la hoja ──────────────────────────────────────────────────────────────────────────────────

function filas_(ss, nombre, renglonEnc) {
  var h = ss.getSheetByName(nombre);
  if (!h) return null;
  var tz = ss.getSpreadsheetTimeZone(), n = h.getLastRow() - renglonEnc;
  var enc = h.getRange(renglonEnc, 1, 1, h.getLastColumn()).getDisplayValues()[0];
  if (n < 1) return [];
  return h.getRange(renglonEnc + 1, 1, n, enc.length).getValues().map(function (r) {
    var o = {};
    enc.forEach(function (t, j) { if (t) o[t] = r[j] instanceof Date ? Utilities.formatDate(r[j], tz, 'yyyy-MM-dd') : r[j]; });
    return o;
  });
}

function tarifas_(ss) {
  var h = ss.getSheetByName('Tarifas');
  if (!h) return [];
  return h.getRange(7, 1, 10, 3).getValues().filter(function (r) { return r[0] && r[1]; })
    .map(function (r) { return { linea: String(r[0]).trim(), puesto: String(r[1]).trim(), monto: Number(r[2]) || 0 }; });
}

/** {semana|área: liga del Excel} y la carpeta de cada semana, de la pestaña oculta que llena la micro página. */
function exceles_(ss) {
  var f = filas_(ss, EXCEL_, 1) || [], excel = {}, carpeta = {};
  f.forEach(function (r) { excel[r['SEMANA'] + '|' + r['ÁREA']] = r['EXCEL']; carpeta[r['SEMANA']] = r['CARPETA']; });
  return { excel: excel, carpeta: carpeta, semanas: Object.keys(carpeta).sort() };
}

function dinero_(n) { return '$' + Math.round(Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function fechaCorta_(iso) { return String(iso).slice(8, 10) + '/' + String(iso).slice(5, 7); }

// ── las dos opciones ────────────────────────────────────────────────────────────────────────────────

function menuBorradores() {
  var ui = SpreadsheetApp.getUi();
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), filas = filas_(ss, HOJA_, 6);
    if (filas === null) throw new Error('no encontré la pestaña "Seguimiento". Avísale a Ayrton.');
    var gr = grupos_(filas, tarifas_(ss), puestosPorArea_(ss));
    if (!gr.length) {
      ui.alert('Crear borradores', 'No hay lotes pendientes de avisar (ninguno dice "Por avisar").\n\n' +
        'Si ya mandaste los correos de esta semana, no tienes que hacer nada.', ui.ButtonSet.OK);
      return;
    }
    var r = ui.alert('Crear borradores',
      'Voy a dejar en tu Gmail un correo listo por cada área (en Borradores, sin destinatario):\n\n' +
      gr.map(function (g) { return '• ' + g.area + ' · semana del ' + fechaCorta_(g.semana) + ' · ' + g.lotes.length + ' lote(s)'; }).join('\n') +
      '\n\n¿Le pego también el Excel de cada área?\n"Sí" = con Excel · "No" = solo la tabla dentro del correo', ui.ButtonSet.YES_NO_CANCEL);
    if (r !== ui.Button.YES && r !== ui.Button.NO) return;
    var ex = r === ui.Button.YES ? exceles_(ss) : null, hechos = [], avisos = [];
    gr.forEach(function (g) {
      var excelId = '';
      if (ex) {
        var m = /\/d\/([a-zA-Z0-9_-]{20,})/.exec(ex.excel[g.semana + '|' + g.area] || '');
        excelId = m ? m[1] : '';
        if (!excelId) avisos.push(g.area + ': no encontré su Excel, así que el correo lleva solo la tabla.');
      }
      var x = Borradores.crear({ area: g.area, asunto: g.asunto, lotes: g.lotes, excelId: excelId });
      hechos.push('• ' + g.area + ': ' + x.lotes + ' lote(s) · ' + dinero_(x.total) + (x.adjunto ? ' · con Excel' : ''));
      if (x.aviso) avisos.push(g.area + ': ' + x.aviso);
    });
    ui.alert('Listo: ' + hechos.length + ' correo(s) en tus Borradores', hechos.join('\n') +
      (avisos.length ? '\n\nOjo:\n' + avisos.join('\n') : '') +
      '\n\nQué sigue:\n1. Abre Gmail ▸ Borradores.\n2. En cada correo pon a quién va, revísalo y mándalo.\n' +
      '3. Aquí en "Seguimiento", pon la fecha de hoy en "Avisé el" de esos lotes.', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Crear borradores', 'No se pudieron crear los correos: ' + e.message, ui.ButtonSet.OK);
  }
}

function menuCarpeta() {
  var ui = SpreadsheetApp.getUi();
  try {
    var ex = exceles_(SpreadsheetApp.getActiveSpreadsheet());
    if (!ex.semanas.length) {
      ui.alert('Carpeta de la semana', 'Todavía no hay Excel de ninguna semana. El sistema los hace solo cada lunes en la mañana.', ui.ButtonSet.OK);
      return;
    }
    var semana = ex.semanas[ex.semanas.length - 1];
    var esc = function (s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;'); };
    var liga = function (url, texto) { return '<a href="' + esc(url) + '" target="_blank" style="color:#06263A;font-weight:bold">' + esc(texto) + '</a>'; };
    var areas = Object.keys(ex.excel).filter(function (k) { return k.indexOf(semana + '|') === 0 && ex.excel[k]; });
    var html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.7;color:#1F2A33">' +
      '<p>Semana del <b>' + fechaCorta_(semana) + '</b></p>' +
      '<p>📁 ' + liga(ex.carpeta[semana], 'Abrir la carpeta en Drive ↗') + '</p>' +
      (areas.length ? '<p style="margin-bottom:4px">O un Excel en particular:</p><ul style="margin-top:0">' +
        areas.map(function (k) { return '<li>' + liga(ex.excel[k], k.split('|')[1]) + '</li>'; }).join('') + '</ul>' : '') +
      '</div>';
    ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(380).setHeight(260), 'Carpeta de la semana');
  } catch (e) {
    ui.alert('Carpeta de la semana', 'No se pudo abrir: ' + e.message, ui.ButtonSet.OK);
  }
}

// ── 🔎 Ver historial del lote ────────────────────────────────────────────────────────────────────────
// Lo que tenía la «Ficha del lote» del Evaluador viejo: todas las semanas en que salió el lote (las del sistema y las de
// «Histórico previo», lo que Silvia reportó antes) y los movimientos del CRM. Solo muestra: no escribe nada.

/**
 * Puro. filas = renglones de «Seguimiento» y previas = de «Histórico previo» ({encabezado: valor}, fechas 'AAAA-MM-DD').
 * Devuelve { lote, semanas: [{ semana, area, estatus, dias, estado, multa, fuente }] (de la más nueva a la más vieja),
 * movimientos, rebotes, hoy } o null si el lote no aparece.
 */
function historialLote_(lote, filas, previas) {
  var k = normCH_(lote), semanas = [], ultima = null;
  (filas || []).forEach(function (f) {
    if (normCH_(f['Lote']) !== k) return;
    var num = String(f['Núm. estatus'] == null ? '' : f['Núm. estatus']).trim();
    semanas.push({ semana: String(f['Semana'] || '').slice(0, 10), area: f['Área'] || '',
                   estatus: (num ? num + ' · ' : '') + (f['Estatus CRM'] || ''),
                   dias: f['Tipo'] === 'Incidencia' ? 'Incidencia' : diasACobrar_(f) != null ? diasACobrar_(f) : f['Días de atraso'],
                   estado: f['Estado'] || '', multa: f['Multa'], fuente: 'Sistema' });
    if (!ultima || String(f['Semana']) >= String(ultima['Semana'])) ultima = f;
  });
  (previas || []).forEach(function (f) {
    if (normCH_(f['Lote']) !== k) return;
    var cobrado = String(f['Cobrado en CH'] || '').trim();
    semanas.push({ semana: String(f['Semana'] || '').slice(0, 10), area: f['Área'] || '', estatus: f['Estatus CRM'] || '',
                   dias: f['Días reportados'], estado: cobrado && !/^(no|false|0)$/i.test(cobrado) ? 'Cobrado en CH' : 'Reportado',
                   multa: f['Monto reportado'], fuente: 'Antes del sistema' });
  });
  if (!semanas.length) return null;
  semanas.sort(function (a, b) { return a.semana < b.semana ? 1 : a.semana > b.semana ? -1 : 0; });
  var conMov = (filas || []).filter(function (f) { return normCH_(f['Lote']) === k && String(f['Movimientos del lote (detalle)'] || '').trim(); })
    .sort(function (a, b) { return String(a['Semana']) < String(b['Semana']) ? 1 : -1; })[0];
  return { lote: String(lote).trim().toUpperCase(), semanas: semanas,
           movimientos: conMov ? String(conMov['Movimientos del lote (detalle)']) : '',
           estatus: conMov ? String(conMov['Estatus CRM'] || '') : '',
           rebotes: conMov ? String(conMov['Rebotes'] || '') : (ultima ? String(ultima['Rebotes'] || '') : ''),
           hoy: ultima ? String(ultima['Hoy en el CRM'] || '') : '',
           recorrido: (function () {            // el más reciente que lo traiga (08/12/2026)
             var r = (filas || []).filter(function (f) { return normCH_(f['Lote']) === k && String(f['Recorrido por estatus'] || '').trim(); })
               .sort(function (a, b) { return String(a['Semana']) < String(b['Semana']) ? 1 : -1; })[0];
             return r ? String(r['Recorrido por estatus']) : '';
           })() };
}

/**
 * Puro. «Recorrido por estatus» (renglones «dd/mm/aaaa hh:mm · Avance · 7 NOMBRE → 8 NOMBRE · [sigue · ]N d») →
 * pasos [{ cuando, tipo, deNum, de, aNum, a, dias, sigue }] y las líneas que no se entendieron.
 */
function pasosRecorrido_(texto) {
  var pasos = [], otras = [];
  var partir = function (t) { var m = /^(\d+) (.*)$/.exec(t); return m ? [Number(m[1]), m[2]] : [null, t]; };
  String(texto || '').split(/\r?\n/).forEach(function (l) {
    l = l.trim();
    if (!l) return;
    var m = /^(\d\d\/\d\d\/\d{4}(?: \d\d:\d\d)?) · ([^·]+?) · (.+?) → (.+?)(?: · (sigue · )?(\d+) d)?$/.exec(l);
    if (!m) { otras.push(l); return; }
    var de = partir(m[3]), a = partir(m[4]);
    pasos.push({ cuando: m[1], tipo: m[2].toLowerCase(), deNum: de[0], de: de[1], aNum: a[0], a: a[1],
                 dias: m[6] == null ? null : Number(m[6]), sigue: !!m[5] });
  });
  return { pasos: pasos, otras: otras };
}

/** Puro: el recorrido (HTML): la barra de estatus 1–10 y un renglón por cambio, del más viejo al más nuevo. */
function htmlRecorrido_(texto) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var r = pasosRecorrido_(texto);
  if (!r.pasos.length) {
    return '<p style="margin:0;color:#62676A">Todavía no hay recorrido para este lote: se llena cuando el sistema genera su ' +
      'semana con el historial del CRM.</p>' + (r.otras.length ? '<pre style="font-size:11px;color:#62676A;white-space:pre-wrap">' + esc(r.otras.join('\n')) + '</pre>' : '');
  }
  var COLOR = { avance: ['#DFF1E5', '#1E6B3A'], rechazo: ['#F8D7DA', '#8A1C24'], 'corrección': ['#FFE08A', '#7A5600'] };
  var ult = r.pasos[r.pasos.length - 1], visto = {};
  var cuenta = function (t) { return r.pasos.filter(function (p) { return p.tipo === t; }).length; };
  var reinicios = r.pasos.filter(function (p, i) { return i > 0 && p.deNum == null; }).length;
  r.pasos.forEach(function (p) { if (p.aNum != null) visto[p.aNum] = true; if (p.deNum != null) visto[p.deNum] = true; });
  var barra = '<div style="display:flex;gap:4px;margin:0 0 12px">';
  for (var n = 1; n <= 10; n++) {
    var actual = ult.aNum === n, paso = visto[n];
    barra += '<div title="Estatus ' + n + '" style="flex:1;text-align:center;padding:4px 0;border-radius:6px;font-size:12px;font-weight:bold;' +
      (actual ? 'background:#06263A;color:#fff' : paso ? 'background:#C9DCEB;color:#06263A' : 'background:#F4F6F7;color:#B0B7BC') + '">' + n + '</div>';
  }
  barra += '</div>';
  var num = function (x) {
    return x == null ? '' : '<span style="display:inline-block;min-width:18px;padding:0 5px;margin-right:4px;border-radius:9px;' +
      'background:#06263A;color:#fff;font-size:11px;text-align:center">' + x + '</span>';
  };
  var filas = r.pasos.map(function (p, i) {
    var c = COLOR[p.tipo] || ['#E3E7EA', '#3A4750'];
    var empieza = i > 0 && p.deNum == null;
    return '<tr style="' + (p.tipo === 'rechazo' ? 'background:#FDF1F2' : p.sigue ? 'background:#EEF4F8' : '') + '">' +
      '<td style="padding:4px 8px;border-bottom:1px solid #E3E7EA;white-space:nowrap">' + esc(p.cuando) + '</td>' +
      '<td style="padding:4px 8px;border-bottom:1px solid #E3E7EA"><span style="padding:1px 8px;border-radius:10px;font-size:10px;font-weight:bold;' +
      'text-transform:uppercase;background:' + c[0] + ';color:' + c[1] + '">' + esc(p.tipo) + '</span></td>' +
      '<td style="padding:4px 8px;border-bottom:1px solid #E3E7EA">' + num(p.aNum) + '<b>' + esc(p.a) + '</b>' +
      '<br><span style="font-size:11px;color:' + (empieza ? '#8A1C24' : '#62676A') + '">' + (empieza ? '↺ volvió a empezar desde ' : p.tipo === 'rechazo' ? 'lo regresaron desde ' : 'venía de ') +
      (p.deNum != null ? p.deNum + ' ' : '') + esc(p.de) + '</span></td>' +
      '<td style="padding:4px 8px;border-bottom:1px solid #E3E7EA;text-align:right;white-space:nowrap">' +
      (p.dias == null ? '' : p.sigue ? '<b style="color:#06263A">sigue · ' + p.dias + ' d</b>' : p.dias + ' d') + '</td></tr>';
  }).join('');
  var resumen = '<p style="margin:0 0 8px;font-size:12px;color:#3A4750">En todo el recorrido: <b>' + cuenta('rechazo') +
    '</b> rechazo(s) y <b>' + cuenta('corrección') + '</b> corrección(es)' +
    (reinicios ? ' · <b style="color:#8A1C24">volvió a empezar ' + reinicios + ' vez(veces)</b> (nuevo apartado o cancelación de por medio)' : '') +
    '.</p>';
  return barra + resumen + '<table cellspacing="0" style="border-collapse:collapse;width:100%;font-size:12px"><tr style="background:#06263A;color:#fff">' +
    ['Cuándo', 'Movimiento', 'Llegó a', 'Días ahí'].map(function (t) { return '<th style="padding:5px 8px;text-align:left">' + t + '</th>'; }).join('') +
    '</tr>' + filas + '</table>' +
    '<p style="margin:6px 0 0;font-size:11px;color:#62676A">Días hábiles que se quedó en cada estatus, hasta el siguiente cambio ' +
    '(o hasta el corte de la semana). Lo de hoy está arriba, en «Hoy en el CRM».</p>';
}

/**
 * Puro. «Movimientos del lote (detalle)» (líneas «dd/mm hh:mm entra (tipo) desde X» / «… sale (tipo) a X · N d») →
 * vueltas [{ entra: {cuando, tipo, lugar} | null, sale: {cuando, tipo, lugar, dias} | null }] y las líneas que no se
 * entendieron (se muestran tal cual).
 */
function vueltas_(texto) {
  var vueltas = [], otras = [], abierta = null;
  String(texto || '').split(/\r?\n/).forEach(function (l) {
    l = l.trim();
    if (!l) return;
    var e = /^(\d\d\/\d\d \d\d:\d\d) entra \(([^)]*)\) desde (.*)$/.exec(l);
    var s = /^(\d\d\/\d\d \d\d:\d\d) sale \(([^)]*)\) a (.*?) · (\d+) d$/.exec(l);
    if (e) {
      if (abierta) vueltas.push(abierta);
      abierta = { entra: { cuando: e[1], tipo: e[2], lugar: e[3] }, sale: null };
    } else if (s) {
      var v = abierta || { entra: null, sale: null };
      v.sale = { cuando: s[1], tipo: s[2], lugar: s[3], dias: Number(s[4]) };
      vueltas.push(v);
      abierta = null;
    } else {
      otras.push(l);
    }
  });
  if (abierta) vueltas.push(abierta);
  return { vueltas: vueltas, otras: otras };
}

/**
 * Puro: la línea de tiempo (HTML) de los movimientos. rebotes = «7 · CRM 4 d / tramos 7 d» o vacío; estatus = el estatus
 * del atraso (en el que entra y del que sale en cada vuelta; los movimientos solo traen el otro).
 */
function htmlTimeline_(movimientos, rebotes, estatus) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var COLOR = { avance: ['#DFF1E5', '#1E6B3A'], rechazo: ['#F8D7DA', '#8A1C24'], 'corrección': ['#FFE08A', '#7A5600'] };
  var chip = function (tipo) {
    var c = COLOR[tipo] || ['#E3E7EA', '#3A4750'];
    return '<span style="display:inline-block;padding:1px 8px;border-radius:10px;font-size:10px;font-weight:bold;' +
      'text-transform:uppercase;letter-spacing:.3px;background:' + c[0] + ';color:' + c[1] + '">' + esc(tipo) + '</span>';
  };
  var t = vueltas_(movimientos);
  var m = /^(\d+) · CRM (\d+) d \/ tramos (\d+) d/.exec(String(rebotes || ''));
  var stat = function (n, txt, fuerte) {
    return '<div style="flex:1;background:' + (fuerte ? '#FFF4D6' : '#F4F6F7') + ';border-radius:8px;padding:8px 10px">' +
      '<div style="font-size:20px;font-weight:bold;color:' + (fuerte ? '#7A5600' : '#06263A') + '">' + n + '</div>' +
      '<div style="font-size:11px;color:#62676A">' + txt + '</div></div>';
  };
  var html = m ? '<div style="display:flex;gap:8px;margin:0 0 12px">' + stat(m[1], 'rechazos y correcciones', Number(m[1]) >= 3) +
    stat(m[2] + ' d', 'cuenta el CRM (reinicia en cada regreso)') + stat(m[3] + ' d', 'sumando cada vuelta', Number(m[3]) > Number(m[2])) + '</div>' : '';
  if (!t.vueltas.length && !t.otras.length) {
    return html + '<p style="margin:0;color:#62676A">No lo regresaron de ' + esc(String(estatus || '').trim() || 'este estatus') +
      ' (el estatus del atraso) en los últimos 30 días. Los rechazos en otros estatus están arriba, en «Cómo avanzó por los estatus».</p>';
  }
  var est = String(estatus || '').trim() || 'este estatus';
  var lugar = function (s) { return '<b style="color:#06263A">' + esc(s) + '</b>'; };
  html += '<p style="margin:0 0 10px;font-size:12px;color:#3A4750">El atraso es en ' + lugar(est) + '. Cada vuelta: cuándo ' +
    'entró a ese estatus (y de dónde venía) y cuándo salió (y a dónde pasó).</p>';
  html += '<div style="position:relative;margin-left:10px;border-left:2px solid #C9D1D6;padding-left:18px">';
  t.vueltas.forEach(function (v, i) {
    var ultima = i === t.vueltas.length - 1, sigue = !v.sale;
    var punto = sigue ? '#06263A' : (COLOR[v.sale.tipo] || ['', '#62676A'])[1];
    html += '<div style="position:relative;margin:0 0 10px">' +
      '<span style="position:absolute;left:-26px;top:10px;width:12px;height:12px;border-radius:50%;background:' + punto +
      ';border:2px solid #fff;box-shadow:0 0 0 1px ' + punto + '"></span>' +
      '<div style="background:#fff;border:1px solid #E3E7EA;border-radius:8px;padding:8px 12px;' + (sigue ? 'border-color:#06263A;' : '') + '">' +
      '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px">' +
      '<b style="font-size:12px;color:#06263A">Vuelta ' + (i + 1) + (sigue && ultima ? ' · sigue en el estatus' : '') + '</b>' +
      (v.sale ? '<span style="font-size:12px;font-weight:bold;color:#06263A;background:#EAF0F4;border-radius:10px;padding:1px 9px">' +
        v.sale.dias + ' d</span>' : '') + '</div>' +
      '<div style="font-size:12px;line-height:1.9;color:#1F2A33">' +
      (v.entra ? '↘ <b>' + esc(v.entra.cuando) + '</b> ' + chip(v.entra.tipo) + ' entró a ' + lugar(est) +
                 '<br><span style="margin-left:16px;font-size:11px;color:#62676A">venía de ' + esc(v.entra.lugar) + '</span><br>'
               : '↘ <span style="color:#62676A">Ya estaba en ' + esc(est) + ' antes de la ventana revisada</span><br>') +
      (v.sale ? '↗ <b>' + esc(v.sale.cuando) + '</b> ' + chip(v.sale.tipo) + ' salió de ' + lugar(est) +
                '<br><span style="margin-left:16px;font-size:11px;color:#62676A">' + (v.sale.tipo === 'rechazo' ? 'lo regresaron a ' : 'pasó a ') + esc(v.sale.lugar) + '</span>'
              : '<span style="color:#06263A">● Sigue en ' + esc(est) + '</span>') +
      '</div></div></div>';
  });
  html += '</div>';
  if (t.otras.length) html += '<pre style="font-family:Consolas,monospace;font-size:11px;color:#62676A;white-space:pre-wrap">' + esc(t.otras.join('\n')) + '</pre>';
  return html;
}

/** Puro: la ventana (HTML) del historial. */
function htmlHistorial_(h) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var f = function (iso) { return /^\d{4}-\d\d-\d\d/.test(iso) ? iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4) : iso; };
  var m = function (n) { return n === '' || n == null ? '' : typeof n === 'number' ? dinero_(n) : esc(n); };
  var td = 'padding:4px 8px;border-bottom:1px solid #E3E7EA;vertical-align:top';
  var filas = h.semanas.map(function (s) {
    return '<tr' + (s.fuente !== 'Sistema' ? ' style="color:#62676A"' : '') + '><td style="' + td + ';white-space:nowrap">' + f(s.semana) +
      '</td><td style="' + td + '">' + esc(s.area) + '</td><td style="' + td + '">' + esc(s.estatus) + '</td><td style="' + td +
      ';text-align:center">' + esc(s.dias) + '</td><td style="' + td + '">' + esc(s.estado) + '</td><td style="' + td +
      ';text-align:right;white-space:nowrap">' + m(s.multa) + '</td><td style="' + td + ';font-size:11px">' + esc(s.fuente) + '</td></tr>';
  }).join('');
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#1F2A33;line-height:1.5">' +
    (h.hoy ? '<p style="margin:0 0 10px"><b>Hoy en el CRM:</b> ' + esc(h.hoy) + '</p>' : '') +
    '<p style="margin:0 0 4px"><b>Semanas en que salió</b> (' + h.semanas.length + ')</p>' +
    '<table cellspacing="0" style="border-collapse:collapse;width:100%;font-size:12px"><tr style="background:#06263A;color:#fff">' +
    ['Semana', 'Área', 'Estatus', 'Días', 'Estado', 'Multa', 'Fuente'].map(function (t) { return '<th style="padding:5px 8px;text-align:left">' + t + '</th>'; }).join('') +
    '</tr>' + filas + '</table>' +
    '<p style="margin:16px 0 8px"><b>Cómo avanzó por los estatus</b></p>' + htmlRecorrido_(h.recorrido) +
    '<p style="margin:16px 0 8px"><b>Idas y vueltas en el estatus del atraso</b></p>' + htmlTimeline_(h.movimientos, h.rebotes, h.estatus) +
    '</div>';
}

function menuHistorial() {
  var ui = SpreadsheetApp.getUi(), T = 'Historial del lote';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(HOJA_);
    if (!h) throw new Error('no encontré la pestaña "Seguimiento".');
    var lote = '', act = ss.getActiveSheet(), r = ss.getActiveRange();
    if (act.getName() === HOJA_ && r && r.getRow() >= 7) {
      var enc = h.getRange(6, 1, 1, h.getLastColumn()).getDisplayValues()[0];
      lote = String(h.getRange(r.getRow(), enc.indexOf('Lote') + 1).getValue()).trim();
    }
    if (!lote) {
      var p = ui.prompt(T, '¿Qué lote quieres ver?\n(o cierra esto, da clic en un renglón de "Seguimiento" y vuelve a abrir la opción)', ui.ButtonSet.OK_CANCEL);
      if (p.getSelectedButton() !== ui.Button.OK) return;
      lote = String(p.getResponseText()).trim();
      if (!lote) return;
    }
    var x = historialLote_(lote, (filas_(ss, HOJA_, 6) || []).concat(filas_(ss, 'Histórico', 3) || []),   // + lo ya cerrado (08/12/2026)
                           filas_(ss, 'Histórico previo', 3) || []);
    if (!x) { ui.alert(T, 'El lote ' + lote.toUpperCase() + ' no aparece en "Seguimiento" ni en lo reportado antes del sistema.', ui.ButtonSet.OK); return; }
    ui.showModalDialog(HtmlService.createHtmlOutput(htmlHistorial_(x)).setWidth(820).setHeight(520), x.lote);
  } catch (e) {
    ui.alert(T, 'No se pudo abrir: ' + e.message, ui.ButtonSet.OK);
  }
}

// ── ➕ Agregar incidencia ─────────────────────────────────────────────────────────────────────────
// Las incidencias (error en contrato, corrida u orden de compra; correo «ERROR CONTRATO CASAS | lote») no salen del
// CRM: Silvia las agrega aquí. Se escriben igual que las del histórico: Tipo «Incidencia», 1 día (la tarifa de 1 día
// por puesto), «Estatus CRM» = «INCIDENCIA: motivo». En su libro viejo el área cambia según quién se equivocó
// (Jurídico, Contraloría, Sistemas, Administración, Comercialización), así que se pregunta. Los responsables salen de
// «Línea por área» por fórmula, como en los atrasos.

/** Las áreas de «Línea por área» (columna A, sin repetir, en su orden). */
function areasDe_(columnaA) {
  var vistas = {}, o = [];
  columnaA.forEach(function (r) {
    var a = String(r[0] == null ? '' : r[0]).trim();
    if (a && !vistas[a]) { vistas[a] = true; o.push(a); }
  });
  return o;
}

/** Lo que escribió Silvia («2», «juridico», «Jurídico») → el área tal como está en la lista, o null. */
function elegirArea_(texto, areas) {
  var t = String(texto || '').trim();
  if (/^\d+$/.test(t)) return areas[Number(t) - 1] || null;
  var n = normCH_(t);
  if (!n) return null;
  var exacta = areas.filter(function (a) { return normCH_(a) === n; });
  if (exacta.length) return exacta[0];
  var empieza = areas.filter(function (a) { return normCH_(a).indexOf(n) === 0; });
  return empieza.length === 1 ? empieza[0] : null;
}

/** «05/12», «5/12/2026» o vacío (= hoy) → Date a las 00:00, o null si no se entiende o es futura. hoy = Date. */
function fechaCorreo_(texto, hoy) {
  var t = String(texto || '').trim(), d0 = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
  if (!t) return d0;
  var m = /^(\d{1,2})[\/\-.](\d{1,2})(?:[\/\-.](\d{2}|\d{4}))?$/.exec(t);
  if (!m) return null;
  var a = m[3] ? (m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3])) : hoy.getFullYear();
  var d = new Date(a, Number(m[2]) - 1, Number(m[1]));
  if (d.getDate() !== Number(m[1]) || d.getMonth() !== Number(m[2]) - 1) return null;
  if (!m[3] && d > d0) d = new Date(a - 1, Number(m[2]) - 1, Number(m[1]));   // «28/12» capturado en enero
  return d > d0 ? null : d;
}

/** El lunes de la semana de d (Date 00:00). */
function lunesDe_(d) {
  var x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  x.setDate(x.getDate() - ((x.getDay() + 6) % 7));
  return x;
}

function dma_(d) { return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear(); }

/**
 * El renglón nuevo {encabezado: valor}. x = { lote, area, motivo, correo (Date), lunes (Date), ejecutivo? }; previo = un renglón del
 * mismo lote ya en «Seguimiento» (de ahí salen ID lote, línea de negocio y contrato) o null.
 */
function filaIncidencia_(x, previo) {
  previo = previo || {};
  var o = {
    'Semana': x.lunes, 'Área': x.area, 'Lote': x.lote, 'Tipo': 'Incidencia',
    'Estatus CRM': 'INCIDENCIA: ' + x.motivo, 'Días de atraso': 1,
    'Línea de negocio': String(previo['Línea de negocio'] || '').trim() || 'Casas Premium',
    'Contrato': previo['Contrato'] || '', 'ID lote': previo['ID lote'] || '',
    'Detalle del atraso': 'Incidencia reportada por correo el ' + dma_(x.correo) + ': ' + x.motivo + '.'
  };
  if (x.ejecutivo) o['Ejecutivo correcto'] = x.ejecutivo;
  return o;
}

/** ¿Ya hay una incidencia de ese lote esa semana? filas = [{encabezado: valor}] con fechas 'AAAA-MM-DD'. */
function incidenciaRepetida_(filas, lote, lunesIso) {
  return filas.some(function (f) {
    return f['Tipo'] === 'Incidencia' && normCH_(f['Lote']) === normCH_(lote) && String(f['Semana']).slice(0, 10) === lunesIso;
  });
}

/**
 * ➕ Agregar incidencia: pregunta lote, error, ejecutivo (obligatorio, va a «Ejecutivo correcto») y fecha del correo; agrega el renglón con «Área» vacía como lista
 * desplegable (las áreas de «Línea por área»), resaltada y seleccionada para que Silvia la elija con un clic. Mientras
 * esté vacía, «Qué no cuadra» → Estado «Revisa: elige el área…»: no hay multa, ni borrador, ni CH.
 */
function menuIncidencia() {
  var ui = SpreadsheetApp.getUi(), T = 'Agregar incidencia';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(HOJA_), tz = ss.getSpreadsheetTimeZone();
    if (!h) throw new Error('no encontré la pestaña "Seguimiento". Avísale a Ayrton.');
    var la = ss.getSheetByName('Línea por área');
    var areas = la ? areasDe_(la.getRange(4, 1, 57, 1).getValues()) : [];
    if (!areas.length) throw new Error('la pestaña "Línea por área" está vacía.');
    var pide = function (texto) {
      var r = ui.prompt(T, texto, ui.ButtonSet.OK_CANCEL);
      return r.getSelectedButton() === ui.Button.OK ? r.getResponseText() : null;
    };

    var lote = pide('1 de 4 · ¿Qué lote?\n(como viene en el correo, por ejemplo CDMMNL-MAPH-017)');
    if (lote === null) return;
    lote = String(lote).trim().toUpperCase().replace(/\s+/g, '');
    if (!lote) { ui.alert(T, 'No escribiste el lote. No se agregó nada.', ui.ButtonSet.OK); return; }

    var motivo = pide('2 de 4 · ¿Cuál fue el error?\n(por ejemplo: "Corrida con fechas incorrectas", "Estado civil del cliente incorrecto")');
    if (motivo === null) return;
    motivo = String(motivo).trim().replace(/\s+/g, ' ');
    if (!motivo) { ui.alert(T, 'Falta el error. Sin eso el área no sabe qué se le cobra. No se agregó nada.', ui.ButtonSet.OK); return; }

    var ejecutivo = '';
    while (!ejecutivo) {
      var e = pide('3 de 4 · ¿Quién fue el ejecutivo que se equivocó?\n(nombre completo, como viene en el correo; es obligatorio: ' +
        'sin él la multa solo le llega al director)');
      if (e === null) return;
      ejecutivo = String(e).trim().replace(/\s+/g, ' ').toUpperCase();
      if (!ejecutivo) ui.alert(T, 'Falta el ejecutivo. Si no viene en el correo, pregúntale al área antes de agregarla.', ui.ButtonSet.OK);
    }

    var hoy = new Date(), correo = null;
    while (!correo) {
      var f = pide('4 de 4 · ¿De qué día es el correo que reportó la incidencia?\n(dd/mm; déjalo vacío si es de hoy)');
      if (f === null) return;
      correo = fechaCorreo_(f, hoy);
      if (!correo) ui.alert(T, 'No entendí la fecha "' + f + '" (o es de un día que no ha pasado). Escríbela como 05/12.', ui.ButtonSet.OK);
    }

    // La hoja está en hora de Los Ángeles y el script en la de México: el lunes se arma en la zona de la hoja, si no
    // queda como domingo (pasó el 07/12/2026).
    var lunesIso = Utilities.formatDate(lunesDe_(hoy), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var lunes = Utilities.parseDate(lunesIso, tz, 'yyyy-MM-dd');
    var filas = filas_(ss, HOJA_, 6) || [];
    if (incidenciaRepetida_(filas, lote, lunesIso) &&
        ui.alert(T, 'El lote ' + lote + ' ya tiene una incidencia esta semana.\n\n¿Agrego otra de todos modos?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    var previo = filas.filter(function (r) { return normCH_(r['Lote']) === normCH_(lote) && r['Línea de negocio']; }).pop() || null;

    var enc = h.getRange(6, 1, 1, h.getLastColumn()).getDisplayValues()[0];
    var cLote = enc.indexOf('Lote') + 1, cArea = enc.indexOf('Área') + 1;
    var fila = filaIncidencia_({ lote: lote, area: '', motivo: motivo, correo: correo, lunes: lunes, ejecutivo: ejecutivo }, previo);
    Object.keys(fila).forEach(function (k) { if (enc.indexOf(k) < 0) throw new Error('a la hoja le falta la columna "' + k + '".'); });
    var n = Math.max(h.getMaxRows() - 6, 1), lotes = h.getRange(7, cLote, n, 1).getValues(), ultima = 6;
    for (var i = 0; i < n; i++) if (String(lotes[i][0]).trim() !== '') ultima = 7 + i;
    var nueva = ultima + 1;
    if (nueva > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 50);
    Object.keys(fila).forEach(function (k) { if (k !== 'Área') h.getRange(nueva, enc.indexOf(k) + 1).setValue(fila[k]); });
    var celda = h.getRange(nueva, cArea);
    celda.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(areas, true).setAllowInvalid(false)
      .setHelpText('Elige el área que se equivocó. Si no está, agrégala primero en "Línea por área".').build())
      .setBackground(AMARILLO_AREA_);
    SpreadsheetApp.flush();
    h.setActiveRange(celda);
    ui.alert(T, 'Listo: el lote ' + lote + ' quedó en el renglón ' + nueva + '.\n\n' +
      'Ejecutivo: ' + ejecutivo + ' (quedó en "Ejecutivo correcto").\n\nAhora elige el área que se equivocó en la celda amarilla de "Área" (dale clic a la flechita ▾).\n\n' +
      'Hasta que la elijas, el renglón dice "Revisa" y no entra a los borradores ni a CH. Después sigue igual que un ' +
      'atraso: cuenta como 1 día para el ejecutivo y para cada jefe del área.' +
      '\n\nSi el área no está en la lista (por ejemplo Sistemas o Comercialización), agrégala con su gente en "Línea por área".',
      ui.ButtonSet.OK);
  } catch (e) {
    ui.alert(T, 'No se pudo agregar: ' + e.message, ui.ButtonSet.OK);
  }
}

var AMARILLO_AREA_ = '#FFF2CC';

/**
 * Primera versión (07/12/2026): el área se escribe por número en un aviso. Se queda por si la lista desplegable no
 * convence; no está en el menú.
 */
function menuIncidenciaPorNumero() {
  var ui = SpreadsheetApp.getUi(), T = 'Agregar incidencia';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(HOJA_), tz = ss.getSpreadsheetTimeZone();
    if (!h) throw new Error('no encontré la pestaña "Seguimiento". Avísale a Ayrton.');
    var la = ss.getSheetByName('Línea por área');
    var areas = la ? areasDe_(la.getRange(4, 1, 57, 1).getValues()) : [];
    if (!areas.length) throw new Error('la pestaña "Línea por área" está vacía.');
    var pide = function (texto) {
      var r = ui.prompt(T, texto, ui.ButtonSet.OK_CANCEL);
      return r.getSelectedButton() === ui.Button.OK ? r.getResponseText() : null;
    };

    var lote = pide('1 de 4 · ¿Qué lote?\n(como viene en el correo, por ejemplo CDMMNL-MAPH-017)');
    if (lote === null) return;
    lote = String(lote).trim().toUpperCase().replace(/\s+/g, '');
    if (!lote) { ui.alert(T, 'No escribiste el lote. No se agregó nada.', ui.ButtonSet.OK); return; }

    var area = null, intento = '';
    while (!area) {
      var t = pide((intento ? 'No encontré "' + intento + '" en la lista.\n\n' : '') + '2 de 4 · ¿A qué área se le cobra?\n' +
        '(la que se equivocó; escribe el número)\n\n' + areas.map(function (a, i) { return (i + 1) + '. ' + a; }).join('\n') +
        '\n\nSi es otra (por ejemplo Sistemas o Comercialización), primero agrégala con su gente en "Línea por área".');
      if (t === null) return;
      intento = String(t).trim();
      area = elegirArea_(t, areas);
    }

    var motivo = pide('3 de 4 · ¿Cuál fue el error?\n(por ejemplo: "Corrida con fechas incorrectas", "Estado civil del cliente incorrecto")');
    if (motivo === null) return;
    motivo = String(motivo).trim().replace(/\s+/g, ' ');
    if (!motivo) { ui.alert(T, 'Falta el error. Sin eso el área no sabe qué se le cobra. No se agregó nada.', ui.ButtonSet.OK); return; }

    var hoy = new Date(), correo = null;
    while (!correo) {
      var f = pide('4 de 4 · ¿De qué día es el correo que reportó la incidencia?\n(dd/mm; déjalo vacío si es de hoy)');
      if (f === null) return;
      correo = fechaCorreo_(f, hoy);
      if (!correo) ui.alert(T, 'No entendí la fecha "' + f + '" (o es de un día que no ha pasado). Escríbela como 05/12.', ui.ButtonSet.OK);
    }

    // La hoja está en hora de Los Ángeles y el script en la de México: el lunes se arma en la zona de la hoja, si no
    // queda como domingo (pasó el 07/12/2026).
    var lunesIso = Utilities.formatDate(lunesDe_(hoy), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var lunes = Utilities.parseDate(lunesIso, tz, 'yyyy-MM-dd');
    var filas = filas_(ss, HOJA_, 6) || [];
    if (incidenciaRepetida_(filas, lote, lunesIso) &&
        ui.alert(T, 'El lote ' + lote + ' ya tiene una incidencia esta semana.\n\n¿Agrego otra de todos modos?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    var previo = filas.filter(function (r) { return normCH_(r['Lote']) === normCH_(lote) && r['Línea de negocio']; }).pop() || null;

    if (ui.alert(T, 'Voy a agregar en "Seguimiento":\n\n• Lote: ' + lote + '\n• Área: ' + area + '\n• Error: ' + motivo +
        '\n• Correo del: ' + dma_(correo) + '\n• Semana del ' + Utilities.formatDate(lunes, tz, 'dd/MM') +
        '\n\nCuenta como 1 día de atraso para cada responsable del área.' +
        (previo ? '' : '\n(Este lote no tiene otros renglones en la hoja: va con la tarifa de Casas Premium.)') +
        '\n\n¿Lo agrego?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    var enc = h.getRange(6, 1, 1, h.getLastColumn()).getDisplayValues()[0];
    var cLote = enc.indexOf('Lote') + 1;
    var fila = filaIncidencia_({ lote: lote, area: area, motivo: motivo, correo: correo, lunes: lunes }, previo);
    Object.keys(fila).forEach(function (k) { if (enc.indexOf(k) < 0) throw new Error('a la hoja le falta la columna "' + k + '".'); });
    var n = Math.max(h.getMaxRows() - 6, 1), lotes = h.getRange(7, cLote, n, 1).getValues(), ultima = 6;
    for (var i = 0; i < n; i++) if (String(lotes[i][0]).trim() !== '') ultima = 7 + i;
    var nueva = ultima + 1;
    if (nueva > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 50);
    Object.keys(fila).forEach(function (k) { h.getRange(nueva, enc.indexOf(k) + 1).setValue(fila[k]); });
    SpreadsheetApp.flush();
    h.setActiveRange(h.getRange(nueva, cLote));
    ui.alert(T, 'Listo: quedó en el renglón ' + nueva + ' con Estado "Por avisar".\n\n' +
      'Sigue igual que un atraso: "✉ Crear borradores" la incluye en el correo del área ' + area +
      ', y después pones la fecha en "Avisé el".', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert(T, 'No se pudo agregar: ' + e.message, ui.ButtonSet.OK);
  }
}

/** Vacía a propósito: por si alguien instaló el activador del menú viejo (03–07/12/2026); así no falla ni manda correos de error. */
function alEditarEvaluador() {}

/**
 * Lo que no se puede capturar, se borra al momento (con aviso): la justificación solo va con ¿Se multa? = No o Una
 * parte, y los días que perdono solo con Una parte. Puro: x, j, p = columnas [[valor]] (p puede ser null).
 */
function limpiarIncoherentes_(x, j, p) {
  var qj = 0, qp = 0;
  x.forEach(function (r, i) {
    var m = String(r[0]).trim(), sp = m === 'No' || m === 'Una parte';
    if (!sp && String(j[i][0]).trim() !== '') { j[i][0] = ''; qj++; }
    if (p && m !== 'Una parte' && String(p[i][0]).trim() !== '') { p[i][0] = ''; qp++; }
  });
  return { j: j, p: p, quitadosJ: qj, quitadosP: qp };
}

// ── «ELIMINAR» en «Área» (08/12/2026) ───────────────────────────────────────────────────────────────────────────
// Elegir ELIMINAR en «Área» borra el renglón y deja constancia en la pestaña «Eliminados» (de ahí lee el motor para no
// volver a meterlo al generar otra vez la semana). Lo que ya se mandó o registró en CH no se borra.
var ELIMINAR_ = 'ELIMINAR', ELIMINADOS_ = 'Eliminados';
var ENC_ELIMINADOS_ = ['Cuándo', 'Semana', 'Área', 'Lote', 'Estatus CRM', 'Estado al eliminar', 'Quién'];

/** Puro. f = {encabezado: valor} del renglón. '' si se puede borrar; si no, por qué. */
function motivoNoEliminar_(f) {
  var reg = f['Registrado en CH'];
  if (reg === true || String(reg).toUpperCase() === 'TRUE') return 'ya está registrado en CH';
  if (String(f['En CH'] || '').trim().toUpperCase() === 'ENVIADO') return 'ya se mandó a CH';
  return '';
}

/** Puro. El renglón de «Eliminados». area = la que tenía antes de elegir ELIMINAR. */
function filaEliminado_(f, area, cuando, quien) {
  return [cuando, f['Semana'], area || '', f['Lote'] || '', f['Estatus CRM'] || '', f['Estado'] || '', quien || ''];
}

function eliminarRenglones_(e, h, enc, r0, r1, cA) {
  var ss = e.source, borrados = 0, frenados = [], vistos = 0;
  var un = r0 === r1 && e.range.getNumColumns() === 1;
  var quien = '';
  try { quien = (e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail(); } catch (x) { quien = ''; }
  for (var r = r1; r >= Math.max(r0, 7); r--) {
    var celda = h.getRange(r, cA);
    if (String(celda.getValue()).trim().toUpperCase() !== ELIMINAR_) continue;
    vistos++;
    var v = h.getRange(r, 1, 1, enc.length).getValues()[0], f = {};
    enc.forEach(function (t, i) { if (t) f[t] = v[i]; });
    var antes = un && e.oldValue != null ? e.oldValue : '';
    if (!String(f['Lote'] || '').trim()) { celda.setValue(''); continue; }    // renglón vacío: nada que borrar
    var lote = String(f['Lote']).trim();
    var no = motivoNoEliminar_(f);
    if (!no) {
      // Primero el registro y después el borrado: si el registro no se puede escribir, no se borra nada; si el
      // borrado falla, se quita el registro (08/12/2026: antes se borraba primero y, si fallaba el registro, el área
      // se regresaba en el renglón de abajo).
      var log = null, filaLog = 0;
      try {
        log = ss.getSheetByName(ELIMINADOS_);
        if (!log) {
          log = ss.insertSheet(ELIMINADOS_);
          log.getRange(1, 1, 1, ENC_ELIMINADOS_.length).setValues([ENC_ELIMINADOS_]).setFontWeight('bold');
          log.setFrozenRows(1);
        }
        log.appendRow(filaEliminado_(f, antes, new Date(), quien));
        filaLog = log.getLastRow();
      } catch (err) {
        no = 'no se pudo escribir en "Eliminados" (falta activar «ELIMINAR» desde el menú Atrasos)';
      }
      if (!no) {
        try {
          h.deleteRow(r);
          borrados++;
          continue;
        } catch (err2) {
          try { if (filaLog) log.deleteRow(filaLog); } catch (x) { /* queda el registro de un intento */ }
          no = 'no tienes permiso de borrar renglones con columnas protegidas (falta activar «ELIMINAR» desde el menú Atrasos)';
        }
      }
    }
    celda.setValue(antes);
    celda.setNote('No se eliminó: ' + no + '.');
    frenados.push(lote + ' (' + no + ')');
  }
  if (borrados) ss.toast(borrados === 1 ? 'Se eliminó el renglón. Queda registro en la pestaña "Eliminados".'
                                        : 'Se eliminaron ' + borrados + ' renglones. Queda registro en la pestaña "Eliminados".',
                         'Eliminado', 6);
  if (frenados.length) ss.toast('No se eliminó: ' + frenados.join(', ') + '.', 'No se eliminó', 10);
  return vistos;
}

/** ¿Ya está el activador de la cuenta dueña? (lo marca menuActivarEliminar; el simple solo puede leer propiedades). */
function eliminarInstalado_() {
  try { return PropertiesService.getDocumentProperties().getProperty('ELIMINAR_DUENO') === '1'; } catch (e) { return false; }
}

/**
 * Activador INSTALABLE (corre con la cuenta dueña, la que lo activó): borra los renglones con «ELIMINAR» aunque quien
 * edite no tenga permiso sobre las columnas protegidas, y escribe en «Eliminados», que está protegida para todos.
 */
function alEditarDueno(e) {
  if (!e || !e.range) return;
  var h = e.range.getSheet();
  if (h.getName() !== 'Seguimiento') return;
  var r0 = e.range.getRow(), r1 = r0 + e.range.getNumRows() - 1, c0 = e.range.getColumn(), c1 = c0 + e.range.getNumColumns() - 1;
  if (r1 < 7) return;
  var enc = h.getRange(6, 1, 1, h.getLastColumn()).getDisplayValues()[0];
  var cA = enc.indexOf('Área') + 1;
  if (!cA || cA < c0 || cA > c1) return;
  if (e.value != null && String(e.value).trim().toUpperCase() !== ELIMINAR_) return;
  eliminarRenglones_(e, h, enc, r0, r1, cA);
}

/** Una vez, con la cuenta dueña: instala alEditarDueno y deja «Eliminados» protegida (solo la dueña, es decir, el sistema). */
function menuActivarEliminar() {
  var ui = SpreadsheetApp.getUi(), T = 'Activar «ELIMINAR»';
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), yo = Session.getEffectiveUser().getEmail();
    // No hace falta la dueña de la hoja: basta una cuenta que pueda editar todo lo protegido (08/12/2026), porque el
    // activador corre con la cuenta que lo activa y tiene que poder borrar renglones con columnas protegidas.
    var sinPermiso = [];
    [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET].forEach(function (tipo) {
      ss.getProtections(tipo).forEach(function (p) {
        if (!p.canEdit()) sinPermiso.push(p.getDescription() || (tipo === SpreadsheetApp.ProtectionType.SHEET ? 'pestaña ' + p.getRange().getSheet().getName() : p.getRange().getA1Notation()));
      });
    });
    if (sinPermiso.length) {
      ui.alert(T, 'Esto se activa con una cuenta que pueda editar todo lo protegido. ' + yo + ' no puede editar: ' +
               sinPermiso.slice(0, 5).join(' · ') + (sinPermiso.length > 5 ? ' (y ' + (sinPermiso.length - 5) + ' más)' : '') +
               '. Actívalo con la cuenta dueña de la hoja o agrega esta cuenta como editora de esas protecciones.', ui.ButtonSet.OK);
      return;
    }
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'alEditarDueno') ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger('alEditarDueno').forSpreadsheet(ss).onEdit().create();
    var log = ss.getSheetByName(ELIMINADOS_);
    if (!log) {
      log = ss.insertSheet(ELIMINADOS_);
      log.getRange(1, 1, 1, ENC_ELIMINADOS_.length).setValues([ENC_ELIMINADOS_]).setFontWeight('bold');
      log.setFrozenRows(1);
    }
    var p = log.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] || log.protect();
    p.setDescription('Solo el sistema escribe aquí (ELIMINAR en «Área»)').setWarningOnly(false);
    p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== yo; }));
    if (p.canDomainEdit()) p.setDomainEdit(false);
    PropertiesService.getDocumentProperties().setProperty('ELIMINAR_DUENO', '1');
    ui.alert(T, 'Listo. Desde ahora «ELIMINAR» borra el renglón con la cuenta ' + yo + ' (aunque quien lo elija no tenga ' +
             'permiso sobre las columnas protegidas) y «Eliminados» ya no la puede editar nadie a mano.', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert(T, 'No se pudo activar: ' + e.message, ui.ButtonSet.OK);
  }
}

/** Activador simple: corre solo al editar «Seguimiento» (no pide permisos ni usa diálogos). */
function onEdit(e) {
  if (!e || !e.range) return;
  var h = e.range.getSheet();
  if (h.getName() !== 'Seguimiento') return;
  var r0 = e.range.getRow(), r1 = r0 + e.range.getNumRows() - 1, c0 = e.range.getColumn(), c1 = c0 + e.range.getNumColumns() - 1;
  if (r1 < 7) return;
  var enc = h.getRange(6, 1, 1, h.getLastColumn()).getDisplayValues()[0];
  var cX = enc.indexOf('¿Se multa?') + 1, cJ = enc.indexOf('Justificación') + 1, cP = enc.indexOf('Días que perdono') + 1;
  if (!cX || !cJ) return;
  var toca = function (c) { return c && c >= c0 && c <= c1; };
  var cA = enc.indexOf('Área') + 1, cL = enc.indexOf('Lote') + 1;
  if (toca(cA) && (e.value == null || String(e.value).trim().toUpperCase() === ELIMINAR_)) {
    if (eliminarInstalado_()) {                                   // lo hace alEditarDueno, con la cuenta dueña
      if (String(e.value || '').trim().toUpperCase() === ELIMINAR_) return;
    } else if (eliminarRenglones_(e, h, enc, r0, r1, cA)) {
      return;                                                     // se borraron renglones: lo de abajo ya no aplica
    }
  }      // se borraron renglones: lo de abajo ya no aplica
  if (toca(cA) && cL) {
    for (var fa = Math.max(r0, 7); fa <= r1; fa++) {
      var ca = h.getRange(fa, cA);
      if (String(ca.getValue()).trim() !== '' && String(ca.getBackground()).toUpperCase() === AMARILLO_AREA_) {
        ca.setBackground(h.getRange(fa, cL).getBackground());
      }
    }
  }
  if (!toca(cX) && !toca(cJ) && !toca(cP)) return;
  var desde = Math.max(r0, 7), n = r1 - desde + 1;
  var x = h.getRange(desde, cX, n, 1).getValues(), rJ = h.getRange(desde, cJ, n, 1), rP = cP ? h.getRange(desde, cP, n, 1) : null;
  var r = limpiarIncoherentes_(x, rJ.getValues(), rP ? rP.getValues() : null);
  if (r.quitadosJ) rJ.setValues(r.j);
  if (r.quitadosP) rP.setValues(r.p);
  if (r.quitadosJ || r.quitadosP) {
    var a = avisoCandado_(toca(cX), r.quitadosJ > 0, r.quitadosP > 0);
    e.source.toast(a.texto, a.titulo, 8);
  }
}

/**
 * El aviso cuando la hoja borra algo que no aplica. cambioMulta = Silvia cambió "¿Se multa?" (y se borró lo que ya no
 * va); si no, escribió en una celda bloqueada.
 */
function avisoCandado_(cambioMulta, j, p) {
  var que = j && p ? '"Justificación" y "Días que perdono"' : j ? '"Justificación"' : '"Días que perdono"';
  if (cambioMulta) {
    return { titulo: 'Se borró ' + que,
             texto: (j ? '"Justificación" solo se usa cuando perdonas ("No" o "Una parte"). ' : '') +
                    (p ? '"Días que perdono" solo se usa con "Una parte". ' : '') + 'Con lo que elegiste ya no aplica.' };
  }
  return { titulo: 'No se guardó',
           texto: j ? 'Primero elige "No" o "Una parte" en "¿Se multa?". Después ya puedes elegir la justificación.'
                    : 'Primero elige "Una parte" en "¿Se multa?". Después ya puedes poner los días que perdonas.' };
}

if (typeof module !== 'undefined') module.exports = { rango_: rango_, asunto_: asunto_, grupos_: grupos_, sinAcentos_: sinAcentos_, nuevosCH_: nuevosCH_, lotesDe_: lotesDe_, limpiarIncoherentes_: limpiarIncoherentes_, avisoCandado_: avisoCandado_, areasDe_: areasDe_, elegirArea_: elegirArea_, fechaCorreo_: fechaCorreo_, lunesDe_: lunesDe_, filaIncidencia_: filaIncidencia_, incidenciaRepetida_: incidenciaRepetida_, historialLote_: historialLote_, motivoNoEliminar_: motivoNoEliminar_, filaEliminado_: filaEliminado_, htmlHistorial_: htmlHistorial_, pasosRecorrido_: pasosRecorrido_, htmlRecorrido_: htmlRecorrido_, vueltas_: vueltas_, htmlTimeline_: htmlTimeline_ };

/** {ÁREA|Puesto: true} de «Línea por área» (09/12/2026), para que cada área lleve en el correo solo sus puestos. */
function puestosPorArea_(ss) {
  var h = ss.getSheetByName('Línea por área');
  if (!h || h.getLastRow() < 4) return null;
  var o = {}, n = 0;
  h.getRange(4, 1, h.getLastRow() - 3, 2).getValues().forEach(function (r) {
    if (String(r[0]).trim() && String(r[1]).trim()) { o[normCH_(r[0]) + '|' + String(r[1]).trim()] = true; n++; }
  });
  return n ? o : null;
}
