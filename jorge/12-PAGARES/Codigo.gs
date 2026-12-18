/**
 * CAPTURA TICKETS PV — Contraloría
 * --------------------------------
 * Se captura cada ticket UNA vez en una ventana. El libro arma los renglones con las
 * columnas exactas de "TICKETS-POSTVENTA 2026" y de "CONTROL Y SEGUIMIENTO DE PAGARÉS"
 * (pestaña Pagarés Post Venta) para copiarlos y pegarlos en bloque.
 * Los archivos .xlsx originales NO se tocan.
 */

const HOJA = {
  TICKETS: 'PARA TICKETS PV',
  CONTROL: 'PARA CONTROL',
  LISTAS: 'LISTAS',
  USUARIOS: 'USUARIOS',
};
const TIPO_PAGARE = 'SOLICITUD DE PAGARE';

// Mismo orden que TICKETS-POSTVENTA 2026 (A..T). J y K tienen fórmula en el original: NO se pegan.
const ENC_TICKETS = ['FECHA', 'ESTATUS DE TICKET', 'PRIORIDAD', 'FOLIO', 'AGENTE', 'TIPO DE SOLICITUD', 'ASUNTO',
  'FECHA DE SEGUIMIENTO', 'FECHA ULTIMA RESPUESTA PV', 'DÍAS (NO PEGAR)', 'ESTATUS PLATAFORMA (NO PEGAR)',
  'DESARROLLO', 'CLUSTER', 'LOTE', 'SOLICITUD', 'TIPO DE PROYECTO', 'SEDE', 'COMENTARIOS', 'INCIDENCIA',
  'INCIDENCIA CONTRALORIA', '', '', 'CAPTURÓ', 'FECHA DE CAPTURA', 'YA PEGADO'];
const COL_T = { FOLIO: 4, DIAS: 10, CAPTURO: 23, PEGADO: 25 };

// Mismo orden que CONTROL Y SEGUIMIENTO › PAGARÉS POST VENTA (A..L). M en adelante son fórmulas: NO se pegan.
const ENC_CONTROL = ['FECHA DE SOLICITUD POR POSTVENTA', '# DE TICKET', 'REFERENCIA', 'PROYECTO', 'CONDOMINIO',
  'LOTE', 'NOMBRE DEL TITULAR', 'MOTIVO DE SOLICITUD', 'SEDE POSTVENTA A LA QUE SE ENVIA EL PAGARÉ',
  'RESPONSABLE DE POSTVENTA QUE SOLICITA EL PAGARÉ', 'COLABORADOR DE CONTRALORIA QUE SOLICITA EL PAGARÉ A ARCHIVO',
  'FECHA DE SOLICITUD A ARCHIVO', '', 'CAPTURÓ', 'FECHA DE CAPTURA', 'YA PEGADO'];
const COL_C = { FOLIO: 2, CAPTURO: 14, PEGADO: 16 };

// Columnas de LISTAS (la A:C es el catálogo de condominios)
const LISTAS_COLS = { tipos: 5, estatus: 6, prioridad: 7, tipoProyecto: 8, sedesTicket: 9, incidencias: 10,
  motivos: 11, sedesPV: 12, responsablesPV: 13, colaboradores: 14 };
const LISTAS_TITULOS = { tipos: 'TIPO DE SOLICITUD', estatus: 'ESTATUS', prioridad: 'PRIORIDAD',
  tipoProyecto: 'TIPO DE PROYECTO', sedesTicket: 'SEDE (TICKET)', incidencias: 'INCIDENCIA', motivos: 'MOTIVO (PAGARÉ)',
  sedesPV: 'SEDE POSTVENTA (ENVÍO PAGARÉ)', responsablesPV: 'RESPONSABLE DE POSTVENTA',
  colaboradores: 'COLABORADOR DE CONTRALORÍA' };

/* =============================== MENÚ =============================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📋 Captura')
    .addItem('➕ Nuevo ticket', 'abrirCaptura')
    .addSeparator()
    .addItem('✔ Marcar filas seleccionadas como pegadas', 'marcarPegados')
    .addItem('👁 Ver solo pendientes de pegar', 'verPendientes')
    .addItem('👁 Ver todo', 'verTodo')
    .addSeparator()
    .addItem('⚙ Configurar libro (solo la primera vez)', 'configurarLibro')
    .addToUi();
}

function abrirCaptura() {
  const html = HtmlService.createHtmlOutputFromFile('Captura').setWidth(860).setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'Nuevo ticket');
}

/* ========================== CONFIGURACIÓN =========================== */

function configurarLibro() {
  const ss = SpreadsheetApp.getActive();
  const azul = '#1f3864', gris = '#d9d9d9';

  const t = obtenerOCrear_(ss, HOJA.TICKETS);
  if (t.getLastRow() === 0) {
    t.getRange(1, 1, 1, ENC_TICKETS.length).setValues([ENC_TICKETS])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground(azul).setWrap(true).setVerticalAlignment('middle');
    t.getRange(1, 10, 1, 2).setBackground('#7f7f7f');
    t.getRange(1, 21, 1, 2).setBackground('#ffffff');
    t.getRange(2, 10, t.getMaxRows() - 1, 2).setBackground(gris);
    t.setFrozenRows(1); t.setRowHeight(1, 45);
    [1, 8, 9, 24].forEach(c => t.getRange(2, c, t.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy'));
    t.setColumnWidths(1, 25, 120); t.setColumnWidth(7, 320); t.setColumnWidth(15, 260);
  }

  const c = obtenerOCrear_(ss, HOJA.CONTROL);
  if (c.getLastRow() === 0) {
    c.getRange(1, 1, 1, ENC_CONTROL.length).setValues([ENC_CONTROL])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground(azul).setWrap(true).setVerticalAlignment('middle');
    c.getRange(1, 13).setBackground('#ffffff');
    c.setFrozenRows(1); c.setRowHeight(1, 60);
    [1, 12, 15].forEach(k => c.getRange(2, k, c.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy'));
    c.getRange('C:C').setNumberFormat('0');
    c.setColumnWidths(1, 16, 130); c.setColumnWidth(5, 260); c.setColumnWidth(7, 240);
  }

  if (!ss.getSheetByName(HOJA.LISTAS)) {
    const l = ss.insertSheet(HOJA.LISTAS);
    l.getRange(1, 1, 1, 3).setValues([['CONDOMINIO', 'PROYECTO', 'PREFIJO DE LOTE']]);
    l.getRange(2, 1, CATALOGO_INICIAL.length, 3).setValues(CATALOGO_INICIAL);
    Object.keys(LISTAS_COLS).forEach(k => {
      const col = LISTAS_COLS[k], vals = LISTAS_INICIALES[k] || [];
      l.getRange(1, col).setValue(LISTAS_TITULOS[k]);
      if (vals.length) l.getRange(2, col, vals.length, 1).setValues(vals.map(v => [v]));
    });
    l.getRange(1, 1, 1, 14).setFontWeight('bold').setFontColor('#ffffff').setBackground(azul).setWrap(true);
    l.setFrozenRows(1); l.setColumnWidth(1, 300); l.setColumnWidths(5, 10, 220);
  }

  if (!ss.getSheetByName(HOJA.USUARIOS)) {
    const u = ss.insertSheet(HOJA.USUARIOS);
    u.getRange(1, 1, 1, 3).setValues([['CORREO', 'NOMBRE CORTO (AGENTE EN TICKETS PV)', 'NOMBRE COMPLETO (COLABORADOR EN CONTROL)']])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground(azul).setWrap(true);
    u.getRange(2, 1, USUARIOS_INICIALES.length, 3).setValues(USUARIOS_INICIALES);
    u.setFrozenRows(1); u.setColumnWidths(1, 3, 320);
    u.getRange(2, 4).setValue('← Llena el correo de cada persona. Así su agente y su nombre se ponen solos en la ventana.')
      .setFontColor('#c00000');
  }

  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && hoja1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(hoja1);
  ss.setActiveSheet(t);
  SpreadsheetApp.getUi().alert('Libro listo. Llena los correos en la pestaña USUARIOS y luego usa 📋 Captura › Nuevo ticket.');
}

function obtenerOCrear_(ss, nombre) {
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

/* ===================== DATOS PARA LA VENTANA ======================= */

function datosVentana() {
  const ss = SpreadsheetApp.getActive();
  const l = ss.getSheetByName(HOJA.LISTAS);
  if (!l) throw new Error('Primero ejecuta 📋 Captura › Configurar libro.');
  const ultima = Math.max(l.getLastRow(), 2);
  const valores = l.getRange(2, 1, ultima - 1, 14).getValues();
  const listas = {};
  Object.keys(LISTAS_COLS).forEach(k => {
    listas[k] = valores.map(r => String(r[LISTAS_COLS[k] - 1]).trim()).filter(String);
  });
  const catalogo = valores.filter(r => r[0] && r[2]).map(r => [String(r[0]).trim(), String(r[1]).trim(), String(r[2]).trim()]);

  const usuarios = leerUsuarios_();
  const correo = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const yo = usuarios.find(u => u.correo === correo) || {};
  return {
    catalogo, listas,
    agentes: usuarios.map(u => u.corto).filter(String),
    usuario: { correo, agente: yo.corto || '', colaborador: yo.completo || '' },
    hoy: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
  };
}

function leerUsuarios_() {
  const u = SpreadsheetApp.getActive().getSheetByName(HOJA.USUARIOS);
  if (!u || u.getLastRow() < 2) return [];
  return u.getRange(2, 1, u.getLastRow() - 1, 3).getValues()
    .map(r => ({ correo: String(r[0]).trim().toLowerCase(), corto: String(r[1]).trim(), completo: String(r[2]).trim() }));
}

/** Llamada desde la ventana al pegar el ticket, el renglón de BI o el asunto. */
function leerPegado(texto, actual) {
  const d = datosVentana();
  return leerPegado_(String(texto || '').slice(0, 60000), { catalogo: d.catalogo, listas: d.listas, usuarios: leerUsuarios_() }, actual);
}

/* ============================= GUARDAR ============================== */

function guardarTicket(d) {
  const datos = datosVentana();
  const errores = [];
  const req = (v, nombre) => { if (!String(v || '').trim()) errores.push(`Falta: ${nombre}.`); };

  d.folio = String(d.folio || '').replace(/\D/g, '');
  req(d.folio, 'Folio');
  req(d.asunto, 'Asunto');
  [['tipo', 'tipos', 'Tipo de solicitud'], ['estatus', 'estatus', 'Estatus'], ['prioridad', 'prioridad', 'Prioridad'],
    ['tipoProyecto', 'tipoProyecto', 'Tipo de proyecto']]
    .forEach(([campo, lista, nombre]) => {
      if (!datos.listas[lista].includes(d[campo])) errores.push(`${nombre}: elige una opción de la lista.`);
    });
  req(d.agente, 'Agente');

  const esPagare = d.tipo === TIPO_PAGARE;
  let cond = null, lote = '';
  if (d.condominio || d.numero || esPagare) {
    cond = datos.catalogo.find(r => r[0] === String(d.condominio || '').trim());
    if (!cond) errores.push('Condominio: elige uno de la lista (si es nuevo, agrégalo en la pestaña LISTAS).');
    const n = parseInt(d.numero, 10);
    if (!(n >= 1 && n <= 999)) errores.push('Número de lote: debe ser un número del 1 al 999.');
    if (cond && n >= 1 && n <= 999) lote = armarLote_(cond[2], n, d.tipoProyecto);
  }
  if (esPagare) {
    req(d.titular, 'Nombre del titular');
    if (!datos.listas.motivos.includes(d.motivo)) errores.push('Motivo: elige una opción de la lista.');
    if (!datos.listas.sedesPV.includes(d.sedePV)) errores.push('Sede Postventa: elige una opción de la lista.');
    req(d.responsablePV, 'Responsable de Postventa');
    if (!datos.listas.colaboradores.includes(d.colaborador)) errores.push('Colaborador de Contraloría: elige uno de la lista.');
  }
  if (errores.length) return { ok: false, errores };

  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const t = ss.getSheetByName(HOJA.TICKETS), c = ss.getSheetByName(HOJA.CONTROL);
    if (existeFolio_(t, COL_T.FOLIO, d.folio)) return { ok: false, errores: [`El folio ${d.folio} ya fue capturado en este libro.`] };
    if (esPagare && existeFolio_(c, COL_C.FOLIO, d.folio)) return { ok: false, errores: [`El folio ${d.folio} ya está en PARA CONTROL.`] };

    const ahora = new Date(), quien = datos.usuario.correo || d.agente;
    const filaT = [fecha_(d.fecha), d.estatus, d.prioridad, Number(d.folio), d.agente, d.tipo, limpio_(d.asunto),
      fecha_(d.fechaSeguimiento), fecha_(d.fechaRespuesta), '', '',
      cond ? cond[1] : '', cond ? cond[0] : '', lote, limpio_(d.solicitud), d.tipoProyecto, d.sede || '',
      limpio_(d.comentarios), d.incidencia || '', limpio_(d.incidenciaContraloria), '', '', quien, ahora, false];
    const r = agregarFila_(t, filaT, COL_T.PEGADO, [1, 8, 9, 24]);
    t.getRange(r, COL_T.DIAS).setFormula(`=H${r}-I${r}`).setNumberFormat('0');   // misma fórmula que el original

    if (esPagare) {
      const ref = String(d.referencia || '').replace(/\D/g, '');
      const filaC = [fecha_(d.fecha), Number(d.folio), ref ? Number(ref) : '', cond[1], cond[0], lote,
        limpio_(d.titular).toUpperCase(), d.motivo, d.sedePV, limpio_(d.responsablePV).toUpperCase(), d.colaborador,
        fecha_(d.fechaArchivo), '', quien, ahora, false];
      agregarFila_(c, filaC, COL_C.PEGADO, [1, 12, 15]);
    }
    return { ok: true, lote, esPagare,
      mensaje: `Ticket ${d.folio} guardado${lote ? ' · lote ' + lote : ''}${esPagare ? ' · también en PARA CONTROL' : ''}.` };
  } finally {
    lock.releaseLock();
  }
}

function armarLote_(prefijo, numero, tipoProyecto) {
  let clave = String(prefijo).toUpperCase();
  if (tipoProyecto === 'OOAM') clave = clave.replace(/H$/, 'O');        // lotes OOAM: CDMQRO-ABDO-008
  else if (tipoProyecto === 'SEGUROS') clave = clave.replace(/H$/, 'S'); // seguros: CMBQRO-RUSS-077
  return clave + '-' + String(numero).padStart(3, '0');
}

function agregarFila_(hoja, fila, colCasilla, colsFecha) {
  hoja.appendRow(fila);
  const r = hoja.getLastRow();
  colsFecha.forEach(k => hoja.getRange(r, k).setNumberFormat('dd/mm/yyyy'));
  hoja.getRange(r, colCasilla).insertCheckboxes().setValue(false);
  return r;
}

function existeFolio_(hoja, col, folio) {
  if (hoja.getLastRow() < 2) return false;
  return hoja.getRange(2, col, hoja.getLastRow() - 1, 1).getValues().some(r => String(r[0]) === String(folio));
}

function fecha_(iso) {
  const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
}

function limpio_(s) { return String(s || '').replace(/\s+/g, ' ').trim(); }

/* ======================= PEGADOS Y FILTROS ========================= */

function hojaDeTrabajo_() {
  const h = SpreadsheetApp.getActiveSheet();
  if (h.getName() === HOJA.TICKETS) return { h, col: COL_T.PEGADO, ancho: ENC_TICKETS.length };
  if (h.getName() === HOJA.CONTROL) return { h, col: COL_C.PEGADO, ancho: ENC_CONTROL.length };
  SpreadsheetApp.getUi().alert(`Ve a la pestaña "${HOJA.TICKETS}" o "${HOJA.CONTROL}".`);
  return null;
}

function marcarPegados() {
  const w = hojaDeTrabajo_(); if (!w) return;
  const lista = w.h.getActiveRangeList();
  let n = 0;
  (lista ? lista.getRanges() : []).forEach(rg => {
    for (let r = Math.max(2, rg.getRow()); r <= rg.getLastRow(); r++) {
      if (!w.h.getRange(r, 1).getValue() && !w.h.getRange(r, 4).getValue()) continue;
      w.h.getRange(r, w.col).setValue(true);
      w.h.getRange(r, 1, 1, w.ancho).setFontColor('#999999');
      n++;
    }
  });
  SpreadsheetApp.getActive().toast(`${n} fila(s) marcadas como pegadas.`, 'Captura', 4);
}

function verPendientes() {
  const w = hojaDeTrabajo_(); if (!w) return;
  const f = w.h.getFilter(); if (f) f.remove();
  if (w.h.getLastRow() < 2) return;
  const letra = w.h.getRange(1, w.col).getA1Notation().replace(/\d+/g, '');
  w.h.getRange(1, 1, w.h.getLastRow(), w.ancho).createFilter()
    .setColumnFilterCriteria(w.col, SpreadsheetApp.newFilterCriteria().whenFormulaSatisfied(`=$${letra}2<>TRUE`).build());
}

function verTodo() {
  const w = hojaDeTrabajo_(); if (!w) return;
  const f = w.h.getFilter(); if (f) f.remove();
}
