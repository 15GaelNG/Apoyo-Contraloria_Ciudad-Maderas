/**
 * OOAM - ASIGNACION Y VALIDACION DE EXPEDIENTES (Apps Script)
 * Reemplaza a MACRO.xlsm.
 *
 * INSTALACION (una sola vez):
 *   Extensiones > Apps Script > borrar lo que haya en Codigo.gs > pegar TODO este archivo >
 *   Guardar > recargar la hoja. Aparece el menu "OOAM".
 *
 * MENU OOAM:
 *   - Subir export y asignar     : sube el export del sistema y agrega los nuevos a EXPEDIENTES.
 *   - Validar expediente         : sube el PDF del contrato, revisa montos/fechas/datos contra el
 *                                  plan de ventas y registra VALIDADO o RECHAZO (con motivo).
 *   - Revisar registro           : busca inconsistencias en EXPEDIENTES / RECHAZOS.
 *   - Cargar planes de ventas    : lee el PDF mensual de planes y lo guarda en la pestana PLANES.
 *
 * Los PDF y el export se leen dentro de la ventana (navegador); no se guardan en la hoja.
 */

// ------------------------------------------------------------------ configuracion
var CONFIG = {
  HOJA_EXPEDIENTES: 'EXPEDIENTES',
  HOJA_RECHAZOS: 'RECHAZOS',
  HOJA_CONCENTRADO: 'CONCENTRADO',
  HOJA_PLANES: 'PLANES',
  FILTRO_FIRMA: 'F.DIGITAL',
  FILTRO_ESTATUS_R: 'INTEGRACION DE EXPEDIENTE',
  ESTATUS_VALIDADO_SISTEMA: 'VALIDACION DE EXPEDIENTE',
  COLUMNAS_REGISTRO: 17,          // A:Q  (FECHA ASIGNACION ... SEDE)
  FORMATO_FECHA: 'd"-"mmm"-"yyyy'
};

// Columnas de EXPEDIENTES (1 = A)
var R = { FECHA_ASIG: 1, FECHA_REV: 2, ASIGNACION: 3, FIRMA: 4, TIPO_CONTRATO: 5, ESTATUS: 6, CORTE: 7,
          REF: 8, PROYECTO: 9, CONDOMINIO: 10, LOTE: 11, CLIENTE: 12, GERENTE: 13, FECHA_CONTRATO: 14,
          PRECIO: 15, MEMORIAL: 16, SEDE: 17 };

// ------------------------------------------------------------------ menu y ventana
function onOpen() {
  SpreadsheetApp.getUi().createMenu('OOAM')
    .addItem('Subir export y asignar', 'abrirSubirExport')
    .addItem('Validar expediente (fila seleccionada o contrato)', 'abrirValidar')
    .addItem('Revisar registro', 'abrirRevisar')
    .addItem('Actualizar consulta de tomas (pendientes y vacias)', 'actualizarConsultaTomas')
    .addItem('Actualizar consulta de tomas (todo el registro)', 'actualizarConsultaTodo')
    .addSeparator()
    .addItem('Cargar planes de ventas (PDF)', 'abrirPlanes')
    .addItem('Agregar columnas de consulta de toma (una sola vez)', 'agregarColumnasConsulta')
    .addToUi();
}

// ------------------------------------------------------------------ columnas de CONSULTA dentro de EXPEDIENTES
/** Busca las columnas ESTATUS TOMA / CLIENTE TOMA / FECHA CONTRATO TOMA por encabezado (pueden moverse). */
function columnasConsulta_(sh) {
  var enc = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(norm_);
  var cols = COLS_CONSULTA.map(function (h) { return enc.indexOf(h) + 1; });
  return cols.every(function (c) { return c > 0; }) ? cols : null;
}

function leerMapaConsulta_(ss) { return construirConsulta(leerConcentradoCompacto_(ss)); }

/**
 * Lee de CONCENTRADO solo REFERENCIA, ESTATUS, CLIENTE y FECHA (4 columnas en vez de 9: la mitad de datos).
 * Devuelve [encabezados, filas...] con esas 4 columnas, listo para construirConsulta.
 */
function leerConcentradoCompacto_(ss) {
  var sh = ss.getSheetByName(CONFIG.HOJA_CONCENTRADO);
  if (!sh || sh.getLastRow() < 2) return [[]];
  var nFil = sh.getLastRow(), nCol = sh.getLastColumn();
  var nombres = ['REFERENCIA BANCARIA', 'ESTATUS CONTRATO', 'NOMBRE COMPLETO CLIENTE', 'FECHA CONTRATO'];
  var encs = sh.getRange(1, 1, Math.min(3, nFil), nCol).getValues(), filaEnc = -1, idx = null;
  for (var i = 0; i < encs.length && filaEnc < 0; i++) {
    var e = encs[i].map(norm_);
    if (e.indexOf(nombres[0]) >= 0) { filaEnc = i; idx = nombres.map(function (n) { return e.indexOf(n); }); }
  }
  if (filaEnc < 0) return [[]];
  var desde = filaEnc + 2, n = nFil - desde + 1;
  if (n < 1) return [nombres];
  var cols = idx.map(function (c) { return c >= 0 ? sh.getRange(desde, c + 1, n, 1).getValues() : null; });
  var out = [nombres];
  for (var r = 0; r < n; r++) out.push(cols.map(function (cv) { return cv ? cv[r][0] : ''; }));
  return out;
}

/** Escribe la consulta para las filas indicadas (arreglo de numeros de fila). */
function escribirConsulta_(sh, cols, filas, refs, mapa) {
  if (!filas.length) return;
  // agrupa filas consecutivas para escribir por bloques
  var bloques = [], ini = 0;
  for (var i = 1; i <= filas.length; i++) {
    if (i === filas.length || filas[i] !== filas[i - 1] + 1) { bloques.push([ini, i]); ini = i; }
  }
  bloques.forEach(function (b) {
    var vals = refs.slice(b[0], b[1]).map(function (r) { return valoresConsulta(mapa, r); });
    cols.forEach(function (col, k) {
      sh.getRange(filas[b[0]], col, vals.length, 1).setValues(vals.map(function (v) { return [v[k]]; }));
    });
    sh.getRange(filas[b[0]], cols[2], vals.length, 1).setNumberFormat(CONFIG.FORMATO_FECHA);
  });
}

/** Menu: agrega las 3 columnas despues de SEDE y las llena para todo el registro. */
function agregarColumnasConsulta() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var cols = columnasConsulta_(sh);
  if (!cols) {
    var ok = ui.alert('Agregar columnas', 'Se insertaran 3 columnas despues de SEDE (columna Q):\n\n' + COLS_CONSULTA.join(' | ') +
      '\n\nLas columnas que hoy estan a la derecha (VALIDACION ENGANCHE, ESTATUS COMISION, ...) se recorren 3 lugares.\nContinuar?', ui.ButtonSet.OK_CANCEL);
    if (ok !== ui.Button.OK) return;
    sh.insertColumnsAfter(R.SEDE, 3);
    var enc = sh.getRange(1, R.SEDE + 1, 1, 3);
    sh.getRange(1, R.SEDE).copyTo(enc, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    enc.setValues([COLS_CONSULTA]);
    sh.setColumnWidth(R.SEDE + 1, 110); sh.setColumnWidth(R.SEDE + 2, 230); sh.setColumnWidth(R.SEDE + 3, 120);
    cols = [R.SEDE + 1, R.SEDE + 2, R.SEDE + 3];
    // colores en ESTATUS TOMA
    var rango = sh.getRange(2, cols[0], sh.getMaxRows() - 1, 1);
    var reglas = sh.getConditionalFormatRules();
    [['VENDIDO', '#f4cccc'], ['CERTIFICADO', '#fce5cd'], ['CANCELADO', '#eeeeee']].forEach(function (x) {
      reglas.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(x[0]).setBackground(x[1]).setRanges([rango]).build());
    });
    sh.setConditionalFormatRules(reglas);
  }
  var n = llenarConsulta_(ss, sh, cols, false);
  ui.alert('Consulta de tomas', 'Listo: se llenaron ' + n + ' filas.\n\nAl asignar, las filas nuevas se llenan solas. ' +
    'Para refrescar los pendientes usa OOAM > Actualizar consulta de tomas.', ui.ButtonSet.OK);
}

/** Menu: refresca la consulta de las filas que aun no tienen ESTATUS VALIDACION. */
function actualizarConsultaTomas() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var cols = columnasConsulta_(sh);
  if (!cols) { ui.alert('Primero usa OOAM > Agregar columnas de consulta de toma.'); return; }
  var n = llenarConsulta_(ss, sh, cols, true);
  ui.alert('Consulta de tomas', 'Listo: se actualizaron ' + n + ' filas (las pendientes y las que tenian la consulta vacia o incompleta).', ui.ButtonSet.OK);
}

/** Menu: vuelve a llenar la consulta de TODO el registro (tarda mas; util despues de actualizar CONCENTRADO). */
function actualizarConsultaTodo() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var cols = columnasConsulta_(sh);
  if (!cols) { ui.alert('Primero usa OOAM > Agregar columnas de consulta de toma.'); return; }
  var n = llenarConsulta_(ss, sh, cols, false);
  ui.alert('Consulta de tomas', 'Listo: se actualizaron las ' + n + ' filas del registro.', ui.ButtonSet.OK);
}

/**
 * Si alguien escribe o pega a mano una REFERENCIA en EXPEDIENTES, llena su consulta de toma al momento.
 * (Disparador simple: no hay que instalar nada.) Si se pegan muchas filas, avisa que se use el menu.
 */
function onEdit(e) {
  try {
    var rg = e && e.range; if (!rg) return;
    var sh = rg.getSheet();
    if (sh.getName() !== CONFIG.HOJA_EXPEDIENTES || rg.getRow() < 2) return;
    if (rg.getColumn() > R.REF || rg.getLastColumn() < R.REF) return;
    var cols = columnasConsulta_(sh); if (!cols) return;
    if (rg.getNumRows() > 25) { e.source.toast('Se pegaron muchas filas: usa OOAM > Actualizar consulta de tomas.', 'Consulta de tomas', 8); return; }
    var refs = sh.getRange(rg.getRow(), R.REF, rg.getNumRows(), 1).getValues();
    refs.forEach(function (r, k) {
      var vals = txt_(r[0]) ? consultarToma_(e.source, r[0]) : ['', '', ''];
      cols.forEach(function (c, j) { sh.getRange(rg.getRow() + k, c).setValue(vals[j]); });
      sh.getRange(rg.getRow() + k, cols[2]).setNumberFormat(CONFIG.FORMATO_FECHA);
    });
  } catch (err) { /* nunca bloquear la edicion */ }
}

function llenarConsulta_(ss, sh, cols, soloPendientes) {
  var ultima = ultimaFilaCon_(sh, R.LOTE);
  if (ultima < 2) return 0;
  var v = sh.getRange(2, 1, ultima - 1, CONFIG.COLUMNAS_REGISTRO).getValues();
  var cv = cols.map(function (c) { return sh.getRange(2, c, ultima - 1, 1).getValues(); });
  var filas = [], refs = [];
  v.forEach(function (f, i) {
    if (!txt_(f[R.LOTE - 1])) return;
    var est = txt_(cv[0][i][0]), cli = txt_(cv[1][i][0]);
    var incompleta = !est || (/^(VENDIDO|CERTIFICADO|CANCELADO)$/i.test(est) && !cli);
    if (soloPendientes && txt_(f[R.ESTATUS - 1]) && !incompleta) return;
    filas.push(i + 2); refs.push(f[R.REF - 1]);
  });
  escribirConsulta_(sh, cols, filas, refs, leerMapaConsulta_(ss));
  return filas.length;
}

function abrirSubirExport() { abrirDialogo_(HTML_SUBIR, 920, 700, 'OOAM - Asignar expedientes'); }

/** Abre una ventana agregandole la pantalla de carga (HTML_CARGA). */
function abrirDialogo_(html, ancho, alto, titulo) {
  var conCarga = html.replace('</head>', function () { return HTML_CARGA + '</head>'; });
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(conCarga).setWidth(ancho).setHeight(alto), titulo);
}

/** Valores por defecto para la ventana. */
function datosIniciales() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var ultima = ultimaFilaCon_(sh, R.LOTE);
  var corte = '';
  var cortes = sh.getRange(Math.max(2, ultima - 200), R.CORTE, Math.min(201, ultima - 1), 1).getValues();
  for (var i = cortes.length - 1; i >= 0; i--) if (esFecha_(cortes[i][0])) { corte = fechaTxt_(cortes[i][0]); break; }
  var pr = PropertiesService.getDocumentProperties();
  var nombres = pr.getProperty('RULETA_NOMBRES') || PropertiesService.getUserProperties().getProperty('ASIGNACION') || '';
  return { asignar: nombres, corte: corte, siguiente: pr.getProperty('RULETA_SIGUIENTE') || '',
           permitidos: nombresPermitidos_(sh, ultima) };
}

/** Nombres de la lista desplegable (validacion de datos) de la columna ASIGNACION; [] si no tiene lista. */
function nombresPermitidos_(sh, ultima) {
  var filas = [ultima + 1, ultima, Math.max(2, ultima - 1)];
  for (var i = 0; i < filas.length; i++) {
    var dv = sh.getRange(filas[i], R.ASIGNACION).getDataValidation();
    if (!dv) continue;
    var tipo = dv.getCriteriaType(), args = dv.getCriteriaValues();
    if (tipo === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return args[0].map(String);
    if (tipo === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE)
      return args[0].getValues().map(function (r) { return txt_(r[0]); }).filter(String);
  }
  return [];
}

/**
 * Ajusta los nombres escritos a como estan en la lista desplegable (sin importar acentos/mayusculas).
 * Los que no estan son "nuevos" (se agregan a la lista al asignar). Si un nuevo se parece mucho a uno
 * de la lista (p.ej. <NOMBRE> mal escrito con una letra de mas o de menos, o <NOMBRE> / <NOMBRE APELLIDO>) se detiene: casi seguro es un error de dedo.
 */
function ajustarAPermitidos_(nombres, permitidos) {
  permitidos = permitidos || [];
  var nuevos = [], parecidos = [];
  var out = nombres.map(function (n) {
    for (var i = 0; i < permitidos.length; i++) if (norm_(permitidos[i]) === norm_(n)) return permitidos[i];
    var a = norm_(n), sim = permitidos.filter(function (p) {
      var b = norm_(p);
      return (Math.min(a.length, b.length) >= 4 && levenshtein_(a, b) <= (Math.min(a.length, b.length) >= 7 ? 2 : 1)) ||
             (a.length >= 3 && (b.split(' ').indexOf(a) >= 0 || a.split(' ').indexOf(b) >= 0));
    });
    if (sim.length) parecidos.push(n + ' (¿' + sim.join(' o ') + '?)');
    else if (permitidos.length) nuevos.push(n);
    return n;
  });
  if (parecidos.length) throw new Error('Revisa ' + (parecidos.length > 1 ? 'estos nombres' : 'este nombre') + ': ' + parecidos.join(', ') +
    '. Se parece a uno de la lista: si es esa persona, escribelo igual (o tocalo en los nombres de abajo del cuadro); si es otra persona, escribe su nombre con apellido.');
  return { nombres: out, nuevos: nuevos };
}

/** Agrega nombres a la lista desplegable de la columna ASIGNACION (en todas las celdas que tienen esa lista). */
function agregarALista_(sh, ultima, nuevos) {
  var DVC = SpreadsheetApp.DataValidationCriteria, dv = null;
  [ultima + 1, ultima, Math.max(2, ultima - 1)].forEach(function (f) { if (!dv) dv = sh.getRange(f, R.ASIGNACION).getDataValidation(); });
  if (!dv) return;
  var tipo = dv.getCriteriaType(), args = dv.getCriteriaValues();
  if (tipo === DVC.VALUE_IN_LIST) {
    var regla = dv.copy().requireValueInList(args[0].concat(nuevos), args[1] !== false).build();
    var rng = sh.getRange(2, R.ASIGNACION, sh.getMaxRows() - 1, 1), dvs = rng.getDataValidations(), ini = -1;
    for (var i = 0; i <= dvs.length; i++) {
      var tiene = i < dvs.length && dvs[i][0] && dvs[i][0].getCriteriaType() === DVC.VALUE_IN_LIST;
      if (tiene && ini < 0) ini = i;
      if (!tiene && ini >= 0) { sh.getRange(2 + ini, R.ASIGNACION, i - ini, 1).setDataValidation(regla); ini = -1; }
    }
  } else if (tipo === DVC.VALUE_IN_RANGE) {   // la lista sale de un rango: se escriben en sus celdas vacias
    var src = args[0], vals = src.getValues(), libres = [];
    for (var r = 0; r < vals.length; r++) if (!txt_(vals[r][0])) libres.push(r);
    if (libres.length < nuevos.length) throw new Error('La lista de nombres sale del rango ' + src.getSheet().getName() + '!' + src.getA1Notation() +
      ' y ya no tiene espacio. Agrega ahi los nombres nuevos (o amplia el rango en Datos > Validacion de datos) y vuelve a intentar.');
    nuevos.forEach(function (n, k) { src.getCell(libres[k] + 1, 1).setValue(n); });
  }
}

/**
 * Llamado desde la ventana.
 * @param payload  {archivo, total, encabezados: [...], filas: [[...]]}  (solo filas relevantes del export)
 * @param op       {asignar: '<NOMBRE>', corte: 'dd/mm/aaaa' | ''}
 * @param escribir false = solo vista previa, true = agrega a EXPEDIENTES
 */
function procesarExport(payload, op, escribir) {
  var lock = LockService.getDocumentLock();
  if (escribir && !lock.tryLock(30000)) throw new Error('Otra persona esta asignando en este momento. Intenta en un minuto.');
  try {
    var ss = SpreadsheetApp.getActive();
    var shExp = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
    var ultimaExp = ultimaFilaCon_(shExp, R.LOTE);
    var expedientes = shExp.getRange(1, 1, ultimaExp, CONFIG.COLUMNAS_REGISTRO).getValues();

    var shRech = ss.getSheetByName(CONFIG.HOJA_RECHAZOS);
    var rechazos = shRech ? shRech.getRange(1, 1, Math.max(ultimaFilaCon_(shRech, 11), 1), 15).getValues() : [[]];

    var shConc = ss.getSheetByName(CONFIG.HOJA_CONCENTRADO);
    var concentrado = leerConcentradoCompacto_(ss);

    var exportVals = [payload.encabezados].concat(convertirFechasExport_(payload.encabezados, payload.filas));

    var corte = null;
    if (op.corte) {
      var m = String(op.corte).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (!m) throw new Error('Fecha de corte no valida: ' + op.corte + ' (usa dd/mm/aaaa)');
      corte = new Date(+m[3], +m[2] - 1, +m[1]);
    }
    // Ruleta: los nombres se reparten por turno; el turno sigue donde se quedo la ultima asignacion (de cualquier usuario)
    var ajuste = ajustarAPermitidos_(listaNombres_(op.asignar), nombresPermitidos_(shExp, ultimaExp));
    var nombres = ajuste.nombres;
    if (escribir && !nombres.length) throw new Error('Escribe al menos un nombre para asignar.');
    if (escribir && ajuste.nuevos.length) {
      if (!op.agregarNombres) throw new Error('Confirma los nombres nuevos: ' + ajuste.nuevos.join(', ') + '.');
      agregarALista_(shExp, ultimaExp, ajuste.nuevos);
    }
    var props = PropertiesService.getDocumentProperties();
    var inicio = Math.max(0, nombres.indexOf(props.getProperty('RULETA_SIGUIENTE') || ''));

    var res = calcularAsignacion(exportVals, expedientes, rechazos, concentrado,
                                 { hoy: hoyDia_(), asignar: nombres, inicio: inicio, corte: corte });
    if (res.error) throw new Error(res.error);
    if (escribir && nombres.length) {
      props.setProperty('RULETA_NOMBRES', nombres.join('\n'));
      if (res.filasNuevas.length) props.setProperty('RULETA_SIGUIENTE', nombres[res.siguiente % nombres.length]);
    }

    var n = res.filasNuevas.length;
    if (escribir && n) {
      var fila0 = ultimaExp + 1;
      shExp.getRange(fila0, 1, n, CONFIG.COLUMNAS_REGISTRO).setValues(res.filasNuevas);
      shExp.getRange(fila0, R.FECHA_ASIG, n, 2).setNumberFormat(CONFIG.FORMATO_FECHA);
      shExp.getRange(fila0, R.CORTE, n, 1).setNumberFormat(CONFIG.FORMATO_FECHA);
      shExp.getRange(fila0, R.REF, n, 1).setNumberFormat('0');
      var notas = res.nuevos.map(function (x) {
        return [x.avisos ? 'Asignacion ' + fechaTxt_(hoyDia_()) + ':\n- ' + x.avisos.split(' | ').join('\n- ') : ''];
      });
      shExp.getRange(fila0, R.LOTE, n, 1).setNotes(notas);
      var colsC = columnasConsulta_(shExp);
      if (colsC) {
        var filasN = [], refsN = [];
        res.filasNuevas.forEach(function (f, i) { filasN.push(fila0 + i); refsN.push(f[R.REF - 1]); });
        escribirConsulta_(shExp, colsC, filasN, refsN, res.mapaToma);   // el mismo mapa: no se vuelve a procesar
      }
      SpreadsheetApp.flush();
    }

    // respuesta (sin objetos Date: la ventana no los acepta)
    var filaDestino = ultimaExp + 1;
    return {
      archivo: payload.archivo, total: payload.total, escrito: !!(escribir && n),
      corte: res.corte ? fechaTxt_(res.corte) : '', asignar: nombres.join(', '),
      reparto: nombres.map(function (n) { return { nombre: n, cuantos: res.nuevos.filter(function (x) { return x.asignadoA === n; }).length }; }),
      siguiente: nombres.length ? nombres[res.siguiente % nombres.length] : '', nombresNuevos: ajuste.nuevos,
      pendientes: res.pendientes.map(function (p) {
        return { lote: p.lote, ref: String(p.ref), movimiento: p.movimiento,
                 fechaEstatus: esFecha_(p.fechaEstatus) ? fechaHoraTxt_(p.fechaEstatus) : '',
                 estado: p.filaAsignada ? 'Ya asignado (fila ' + p.filaAsignada + ')' : 'NUEVO -> fila ' + (filaDestino++),
                 nuevo: !p.filaAsignada, asignadoA: p.asignadoA || '', avisos: p.avisos };
      }),
      revisar: res.revisar.map(function (r) { return { lote: r.lote, ref: String(r.ref), ubicacion: r.ubicacion, enRegistro: r.enRegistro }; }),
      nuevos: n, yaAsignados: res.yaAsignados
    };
  } finally {
    if (escribir) lock.releaseLock();
  }
}

/** "Ana, Luis\nPedro" -> ['ANA', 'LUIS', 'PEDRO'] (uno por renglon o separados por coma; sin repetidos). */
function listaNombres_(txt) {
  var out = [];
  (Array.isArray(txt) ? txt : String(txt || '').split(/[\n,;]+/)).forEach(function (n) {
    n = String(n).replace(/\s+/g, ' ').trim().toUpperCase();
    if (n && out.indexOf(n) < 0) out.push(n);
  });
  return out;
}

// La ventana manda FECHA ESTATUS como numero de serie de Excel; aqui se vuelve fecha.
function convertirFechasExport_(enc, filas) {
  var iF = enc.map(norm_).indexOf('FECHA ESTATUS');
  return filas.map(function (f) {
    var g = f.slice();
    if (iF >= 0 && typeof g[iF] === 'number') g[iF] = serialAFecha_(g[iF]);
    return g;
  });
}

function serialAFecha_(serial) {
  var ms = Math.round((serial - 25569) * 86400000);   // 25569 = 1970-01-01 en Excel
  var u = new Date(ms);
  return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds());
}

function ultimaFilaCon_(sh, col) {
  var n = sh.getLastRow();
  if (n < 1) return 1;
  var v = sh.getRange(1, col, n, 1).getValues();
  for (var i = v.length - 1; i >= 0; i--) if (String(v[i][0]).trim() !== '') return i + 1;
  return 1;
}

function hoyDia_() { var d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }

// ================================================================== LOGICA (sin dependencias de Google)
/**
 * @param exportVals   valores del export (fila 0 = encabezados)
 * @param expedientes  EXPEDIENTES A:Q (fila 0 = encabezados)
 * @param rechazos     RECHAZOS A:O
 * @param concentrado  CONCENTRADO (encabezados en las primeras filas; se detectan por nombre)
 * @param op           {hoy: Date, asignar: string, corte: Date|null}
 */
function calcularAsignacion(exportVals, expedientes, rechazos, concentrado, op) {
  var enc = exportVals[0].map(norm_);
  function c(n) { return enc.indexOf(norm_(n)); }
  var X = { firma: c('FIRMA DIGITAL'), estR: c('ESTATUS_R'), ref: c('REFERENCIA OOAM'), viv: c('VIVIENDA'),
            fEst: c('FECHA ESTATUS'), nom: c('NOMBRE'), ap: c('A_PATERNO'), am: c('A_MATERNO'),
            ger: c('GERENTE'), cond: c('CONDOMINIO'), tipoC: c('TIPO CONTRATO'), mov: c('MOVIMIENTO'),
            tipoV: c('TIPO DE VENTA'), alert: c('ALERTAS'), rel: c('RELACION'), ubic: c('UBICACION') };
  if (X.firma < 0 || X.estR < 0 || X.ref < 0 || X.viv < 0 || X.fEst < 0)
    return { error: 'Ese archivo no parece el export del sistema (faltan columnas FIRMA DIGITAL, ESTATUS_R, REFERENCIA OOAM, VIVIENDA o FECHA ESTATUS).' };

  // --- registro
  // La SEDE depende del GERENTE (oficina de ventas): 98.6% de coincidencia en el registro,
  // contra 83.6% si se toma por proyecto. Por proyecto solo se usa si el gerente no tiene historial.
  var porRef = {}, sedeGer = {}, sedeProy = {}, gerentes = {}, ultimoCorte = null;
  for (var i = 1; i < expedientes.length; i++) {
    var f = expedientes[i], k = normRef_(f[R.REF - 1]);
    if (k) (porRef[k] = porRef[k] || []).push(i + 1);
    var p = txt_(f[R.PROYECTO - 1]), s = txt_(f[R.SEDE - 1]), g = norm_(f[R.GERENTE - 1]);
    if (s) { contar_(sedeProy, p, s); contar_(sedeGer, g, s); }
    if (g) gerentes[g] = txt_(f[R.GERENTE - 1]);
    if (esFecha_(f[R.CORTE - 1])) ultimoCorte = f[R.CORTE - 1];
  }
  var sedesGer = masComun_(sedeGer), sedes = masComun_(sedeProy);
  var corte = op.corte || ultimoCorte;

  var rech = {};
  for (i = 1; i < rechazos.length; i++) {
    k = normRef_(rechazos[i][7]);
    if (k) rech[k] = { fecha: rechazos[i][0], motivo: txt_(rechazos[i][14]) };
  }

  var mapaToma = construirConsulta(concentrado), conc = {};
  Object.keys(mapaToma).forEach(function (r) {
    var t = mapaToma[r];
    if (t.estatus) conc[r] = t.estatus + ' - ' + t.cliente + (t.fecha ? ' (' + (esFecha_(t.fecha) ? fechaTxt_(t.fecha) : t.fecha) + ')' : '');
  });

  function filaRegistro(n) { return expedientes[n - 1]; }

  // --- recorrido del export
  var pendientes = [], filasNuevas = [], nuevos = [], revisar = [], yaAsignados = 0;
  var nombres = listaNombres_(op.asignar), turno = op.inicio || 0;   // ruleta
  for (i = 1; i < exportVals.length; i++) {
    var x = exportVals[i];
    var ref = normRef_(x[X.ref]);
    if (!ref) continue;
    var estR = norm_(x[X.estR]);
    var filasRef = porRef[ref] || [];

    if (estR === CONFIG.ESTATUS_VALIDADO_SISTEMA) {
      var tieneVal = filasRef.some(function (n) { return norm_(filaRegistro(n)[R.ESTATUS - 1]) === 'VALIDADO'; });
      if (!tieneVal) revisar.push({ lote: txt_(x[X.viv]), ref: numRef_(ref), ubicacion: X.ubic >= 0 ? txt_(x[X.ubic]) : '',
        enRegistro: filasRef.length ? 'Filas ' + filasRef.join(', ') + ' sin VALIDADO' : 'NO ESTA EN EL REGISTRO' });
    }
    if (txt_(x[X.firma]) !== CONFIG.FILTRO_FIRMA || estR !== CONFIG.FILTRO_ESTATUS_R) continue;

    var fEst = x[X.fEst];
    var filaYa = 0;
    for (var j = 0; j < filasRef.length && !filaYa; j++) {
      var fr = filaRegistro(filasRef[j]);
      var est = norm_(fr[R.ESTATUS - 1]);
      if (esFecha_(fr[R.FECHA_ASIG - 1]) && esFecha_(fEst) &&
          dia_(fr[R.FECHA_ASIG - 1]) >= dia_(fEst) && (est === '' || est === 'PENDIENTE')) filaYa = filasRef[j];
    }

    var viv = txt_(x[X.viv]);
    var avisos = [];
    if (norm_(x[X.mov]).indexOf('CORRECC') === 0) avisos.push('CORRECCION (regresa despues de rechazo)');
    var previas = filasRef.filter(function (n) { return n !== filaYa; });
    if (previas.length) avisos.push('Ya estuvo en EXPEDIENTES: ' + previas.map(function (n) {
      return 'fila ' + n + ' ' + (txt_(filaRegistro(n)[R.ESTATUS - 1]) || 'sin estatus'); }).join(', '));
    if (rech[ref]) avisos.push('Ultimo rechazo (' + fechaTxt_(rech[ref].fecha) + '): ' + (rech[ref].motivo || '(sin motivo capturado en RECHAZOS)'));
    if (conc[ref]) avisos.push('CONSULTA: toma ' + conc[ref]);
    if (X.tipoV >= 0 && txt_(x[X.tipoV]) && txt_(x[X.tipoV]) !== 'Venta normal') avisos.push('Tipo de venta: ' + txt_(x[X.tipoV]));
    if (X.alert >= 0 && txt_(x[X.alert])) avisos.push('Alerta sistema: ' + txt_(x[X.alert]));
    if (X.rel >= 0 && txt_(x[X.rel]) && txt_(x[X.rel]) !== 'Titular lote') avisos.push(txt_(x[X.rel]));

    var pend = { lote: viv, ref: numRef_(ref), movimiento: txt_(x[X.mov]), fechaEstatus: esFecha_(fEst) ? fEst : '',
                 toma: conc[ref] || 'Sin registro', filaAsignada: filaYa, avisos: '' };

    if (filaYa) {
      yaAsignados++;
    } else {
      var proyecto = viv.indexOf('-') > 0 ? viv.split('-')[0] : '';
      var tc = norm_(x[X.tipoC]);
      var sede = sedesGer[norm_(x[X.ger])] || '';
      if (!sede && sedes[proyecto]) { sede = sedes[proyecto]; avisos.push('SEDE tomada por proyecto (gerente sin historial): verificar'); }
      if (!sede) avisos.push('SEDE desconocida: llenar a mano');
      var fila = [];
      for (var q = 0; q < CONFIG.COLUMNAS_REGISTRO; q++) fila.push('');
      fila[R.FECHA_ASIG - 1] = op.hoy;
      fila[R.FECHA_REV - 1] = op.hoy;
      pend.asignadoA = nombres.length ? nombres[turno % nombres.length] : '';
      turno++;
      fila[R.ASIGNACION - 1] = pend.asignadoA;
      fila[R.FIRMA - 1] = 'DIGITAL';
      fila[R.TIPO_CONTRATO - 1] = tc.indexOf('DIG') === 0 ? 'DIGITAL' : (tc.indexOf('FIS') === 0 ? 'FISICO' : '');
      fila[R.CORTE - 1] = corte || '';
      fila[R.REF - 1] = numRef_(ref);
      fila[R.PROYECTO - 1] = proyecto;
      fila[R.CONDOMINIO - 1] = txt_(x[X.cond]);
      fila[R.LOTE - 1] = viv;
      fila[R.CLIENTE - 1] = [x[X.nom], x[X.ap], x[X.am]].map(txt_).filter(String).join(' ').toUpperCase();
      fila[R.GERENTE - 1] = gerentes[norm_(x[X.ger])] || txt_(x[X.ger]).toUpperCase();
      fila[R.SEDE - 1] = sede;
      filasNuevas.push(fila);
    }
    pend.avisos = avisos.join(' | ');
    if (!filaYa) nuevos.push(pend);
    pendientes.push(pend);
  }
  return { pendientes: pendientes, filasNuevas: filasNuevas, nuevos: nuevos, revisar: revisar,
           yaAsignados: yaAsignados, corte: corte, siguiente: turno, mapaToma: mapaToma };
}

// ------------------------------------------------------------------ utilidades puras
// ------------------------------------------------------------------ CONSULTA de tomas (misma logica que la pestana CONSULTA)
var COLS_CONSULTA = ['ESTATUS TOMA', 'CLIENTE TOMA', 'FECHA CONTRATO TOMA'];

/** CONCENTRADO -> {referencia: {estatus, cliente, fecha}} (encabezados detectados por nombre). */
function construirConsulta(concentrado) {
  var mapa = {}, cRef = -1, cEst = -1, cCli = -1, cFec = -1, ini = 0;
  for (var i = 0; i < Math.min(3, concentrado.length) && cRef < 0; i++) {
    var e = concentrado[i].map(norm_);
    if (e.indexOf('REFERENCIA BANCARIA') >= 0) {
      cRef = e.indexOf('REFERENCIA BANCARIA'); cEst = e.indexOf('ESTATUS CONTRATO');
      cCli = e.indexOf('NOMBRE COMPLETO CLIENTE'); cFec = e.indexOf('FECHA CONTRATO'); ini = i + 1;
    }
  }
  if (cRef < 0) return mapa;
  for (i = ini; i < concentrado.length; i++) {
    var k = normRef_(concentrado[i][cRef]);
    if (!k) continue;
    var f = cFec >= 0 ? concentrado[i][cFec] : '';
    var nuevo = { estatus: txt_(concentrado[i][cEst]).toUpperCase(), cliente: txt_(concentrado[i][cCli]),
                  fecha: esFecha_(f) ? f : txt_(f) };
    var prev = mapa[k];
    if (!prev || ganaToma_(nuevo, prev)) {
      nuevo.renglones = (prev ? prev.renglones : 0) + 1;
      mapa[k] = nuevo;
    } else prev.renglones++;
  }
  return mapa;
}
/**
 * La misma referencia puede tener varios renglones en CONCENTRADO (venta cancelada + venta nueva).
 * Gana la de FECHA DE CONTRATO mas reciente; si es el mismo dia (o falta alguna fecha), gana la venta
 * activa (VENDIDO / CERTIFICADO) sobre la CANCELADA, y cualquier venta sobre un renglon sin estatus.
 */
function ganaToma_(a, b) {
  var pa = prioridadToma_(a.estatus), pb = prioridadToma_(b.estatus);
  if (!pa || !pb) return pa >= pb;                    // renglon sin venta: nunca le gana a una venta
  var fa = fechaNum_(a.fecha), fb = fechaNum_(b.fecha);
  if (fa && fb && fa !== fb) return fa > fb;          // fechas distintas: la mas reciente
  return pa >= pb;                                    // mismo dia o sin fecha: activa sobre cancelada
}
function prioridadToma_(est) { est = norm_(est); return est === 'VENDIDO' || est === 'CERTIFICADO' ? 3 : est === 'CANCELADO' ? 1 : est ? 2 : 0; }
function fechaNum_(f) {
  if (esFecha_(f)) return f.getTime();
  var m = String(f || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1]).getTime() : 0;
}

/** Valores para las columnas ESTATUS TOMA / CLIENTE TOMA / FECHA CONTRATO TOMA.
 *  "Sin registro" = la referencia no esta en CONCENTRADO; "Sin venta" = esta, pero sin estatus. */
function valoresConsulta(mapa, ref) {
  var t = mapa[normRef_(ref)];
  if (!t) return ['Sin registro', '', ''];
  return [t.estatus || 'Sin venta', t.cliente, t.fecha || ''];
}

/** Punto "Venta duplicada" para la ventana de validacion. */
function checkVentaDuplicada(valores, propietario) {
  var est = valores[0], cli = valores[1], fec = valores[2];
  var txtFec = esFecha_(fec) ? fechaTxt_(fec) : (fec || 's/f');
  if (est === 'Sin registro' || est === 'Sin venta') return { estado: 'ok', titulo: 'Venta duplicada', detalle: 'CONSULTA: ' + est + ' (la toma no tiene otra venta registrada).' };
  if (est === 'CANCELADO') return { estado: 'ok', titulo: 'Venta duplicada', detalle: 'CONSULTA: venta anterior CANCELADA (' + cli + ', ' + txtFec + ').' };
  var a = norm_(cli).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String), b = norm_(propietario).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String);
  var corto = a.length <= b.length ? a : b, largo = a.length <= b.length ? b : a;
  var mismo = corto.length > 0 && corto.every(function (w) { return largo.indexOf(w) >= 0; });
  if (mismo) return { estado: 'ok', titulo: 'Venta duplicada', detalle: 'CONSULTA: ' + est + ' a nombre del mismo cliente (' + cli + ', ' + txtFec + ').' };
  return { estado: 'warn', titulo: 'Venta duplicada', detalle: 'CONSULTA: toma ' + est + ' a ' + (cli || '(sin nombre)') + ' (' + txtFec +
           '), distinto al propietario del contrato. Revisar historial en Post Venta: posible venta duplicada.' };
}

function contar_(mapa, clave, valor) {
  if (!clave || !valor) return;
  mapa[clave] = mapa[clave] || {};
  mapa[clave][valor] = (mapa[clave][valor] || 0) + 1;
}
function masComun_(mapa) {
  var r = {};
  Object.keys(mapa).forEach(function (k) {
    var b = null;
    Object.keys(mapa[k]).forEach(function (v) { if (!b || mapa[k][v] > mapa[k][b]) b = v; });
    r[k] = b;
  });
  return r;
}
function txt_(v) { return (v === null || v === undefined) ? '' : String(v).trim(); }
function norm_(v) { return txt_(v).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function normRef_(v) {
  var s = txt_(v);
  if (!s) return '';
  if (/^\d+(\.0+)?$/.test(s)) return String(parseInt(s, 10));
  return isFinite(Number(s)) ? String(Math.round(Number(s))) : s;
}
function numRef_(ref) { return /^\d+$/.test(ref) ? Number(ref) : ref; }
function esFecha_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()); }
function dia_(d) { return d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate(); }
function dos_(n) { return ('0' + n).slice(-2); }
function fechaTxt_(d) { return esFecha_(d) ? dos_(d.getDate()) + '/' + dos_(d.getMonth() + 1) + '/' + d.getFullYear() : 's/f'; }
function fechaHoraTxt_(d) { return fechaTxt_(d) + ' ' + dos_(d.getHours()) + ':' + dos_(d.getMinutes()); }

// ================================================================== VENTANA (HTML)
// El archivo se lee en el navegador con SheetJS; al servidor solo viajan las filas
// con ESTATUS_R "Integracion de Expediente" o "Validacion de Expediente".
var HTML_SUBIR = String.raw`<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
 *{box-sizing:border-box}
 body{font-family:Arial,sans-serif;font-size:13px;color:#2b2b2b;margin:0;background:#f6f4f9}
 .cont{padding:14px 16px 80px}
 .titulo{font-size:18px;font-weight:bold;color:#4b1f6f;margin:0 0 2px}
 .sub{color:#666;margin:0 0 12px}
 .paso{background:#fff;border:1px solid #e3dbec;border-radius:10px;padding:12px 14px;margin-bottom:10px}
 .paso h3{margin:0 0 8px;font-size:14px;display:flex;align-items:center;gap:8px;color:#333}
 .num{display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;border-radius:50%;background:#7030a0;color:#fff;font-size:12px}
 .paso.hecho .num{background:#1e7d3a}
 .ayuda{color:#777;font-size:12px;margin:0 0 8px}
 .archivo{display:flex;align-items:center;gap:12px;flex-wrap:wrap}
 .zona{flex:1;min-width:260px;border:2px dashed #c9b3dc;border-radius:8px;padding:12px;text-align:center;color:#6b4a86;cursor:pointer;background:#fbf8fe}
 .zona:hover,.zona.sobre{background:#f1e8f8}
 .zona b{color:#4b1f6f}
 input[type=file]{display:none}
 .corte label{display:block;font-size:12px;font-weight:bold;color:#555;margin-bottom:3px}
 .corte input{padding:6px 8px;width:120px;border:1px solid #ccc;border-radius:6px}
 .chips{display:flex;flex-wrap:wrap;gap:6px}
 .chip{padding:5px 11px;border:1px solid #c9b3dc;border-radius:16px;background:#fff;color:#4b1f6f;cursor:pointer;user-select:none;font-size:12px}
 .chip:hover{background:#f6f0fb}
 .chip.sel{background:#7030a0;border-color:#7030a0;color:#fff}
 .chip.sel:before{content:"\2713  "}
 .chip.nuevo{border-style:dashed}
 .otra{display:flex;gap:6px;margin-top:8px}
 .otra input{flex:0 0 220px;padding:6px 8px;border:1px solid #ccc;border-radius:6px}
 .turnos{margin-top:10px;padding:8px 10px;background:#f6f0fb;border-radius:8px;font-size:12px;color:#4b1f6f;line-height:1.9}
 .turno{display:inline-block;background:#fff;border:1px solid #e3dbec;border-radius:12px;padding:1px 8px;margin-right:2px}
 .turno.primero{background:#ffe9a8;border-color:#e6c25a;font-weight:bold}
 button{padding:9px 16px;border:0;border-radius:6px;background:#7030a0;color:#fff;font-weight:bold;cursor:pointer;font-size:13px}
 button:disabled{background:#bbb;cursor:default}
 button.sec{background:#eee;color:#333} button.chico{padding:6px 10px;font-size:12px}
 #msg{margin:0 0 10px;padding:9px 12px;border-radius:8px;display:none}
 .ok{background:#e6f4ea;color:#1e6b35} .err{background:#fde8e8;color:#9b1c1c} .info{background:#eef3fb;color:#1a4a8a} .warnm{background:#fff4e5;color:#8a4b00}
 .tarjetas{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px}
 .tarjeta{flex:1;min-width:110px;background:#fff;border:1px solid #e3dbec;border-radius:10px;padding:8px 10px}
 .tarjeta .n{font-size:22px;font-weight:bold;color:#4b1f6f} .tarjeta .t{font-size:11px;color:#777;text-transform:uppercase}
 .tarjeta.verde .n{color:#1e7d3a}
 .reparto{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px}
 .persona{display:flex;align-items:center;gap:6px;background:#fff;border:1px solid #e3dbec;border-radius:16px;padding:3px 10px 3px 4px;font-size:12px}
 .bola{width:22px;height:22px;border-radius:50%;display:inline-flex;align-items:center;justify-content:center;color:#fff;font-weight:bold;font-size:11px}
 .tabs{display:flex;gap:4px;margin-bottom:6px}
 .tab{padding:6px 12px;border-radius:6px 6px 0 0;background:#e9e2f1;color:#4b1f6f;cursor:pointer;font-size:12px;font-weight:bold}
 .tab.act{background:#7030a0;color:#fff}
 .caja{max-height:300px;overflow:auto;border:1px solid #e3dbec;border-radius:0 8px 8px 8px;background:#fff}
 table{border-collapse:collapse;width:100%}
 th{background:#f1eaf7;color:#4b1f6f;text-align:left;padding:6px;font-size:11px;text-transform:uppercase;position:sticky;top:0}
 td{border-top:1px solid #eee;padding:6px;vertical-align:top;font-size:12px}
 .lote{font-weight:bold;white-space:nowrap} .ref{color:#888;font-size:11px}
 .et{display:inline-block;padding:1px 7px;border-radius:10px;font-size:11px;font-weight:bold}
 .et.n{background:#e6f4ea;color:#1e6b35} .et.c{background:#fff1d6;color:#8a4b00} .et.g{background:#eee;color:#666}
 .avisos{margin:0;padding-left:16px;color:#8a4b00} .avisos li{margin-bottom:2px}
 .sin{color:#aaa}
 details{margin-top:10px;background:#fff;border:1px solid #e3dbec;border-radius:8px;padding:8px 10px}
 summary{cursor:pointer;font-weight:bold;color:#4b1f6f}
 .pie{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:1px solid #e3dbec;padding:10px 16px;display:flex;gap:10px;align-items:center}
 .pie .txt{flex:1;color:#666;font-size:12px}
</style></head><body><div class="cont">
<p class="titulo">Asignar expedientes</p>
<p class="sub">Sube el export del sistema, elige quién recibe hoy y la herramienta reparte los expedientes nuevos por turnos.</p>
<div id="msg"></div>

<div class="paso" id="paso1">
  <h3><span class="num">1</span> Sube el export del sistema</h3>
  <p class="ayuda">En el sistema OOAM: Validación de expediente &gt; Exportar todos a Excel.</p>
  <div class="archivo">
    <label class="zona" id="zona" for="archivo"><span id="zonaTxt"><b>Haz clic aquí</b> o arrastra el archivo .xlsx</span></label>
    <input type="file" id="archivo" accept=".xlsx,.xls">
    <div class="corte"><label for="corte">Fecha de corte</label><input type="text" id="corte" placeholder="dd/mm/aaaa"></div>
  </div>
</div>

<div class="paso" id="paso2">
  <h3><span class="num">2</span> ¿Quién recibe expedientes hoy?</h3>
  <p class="ayuda">Toca los nombres para seleccionarlos. Los expedientes se reparten por turnos en el orden que aparece abajo.</p>
  <div class="chips" id="chips"><span class="sin">Cargando nombres...</span></div>
  <div class="otra"><input type="text" id="otra" placeholder="Otra persona (nombre y apellido)"><button class="chico sec" onclick="agregarOtra()">+ Agregar</button></div>
  <div class="turnos" id="turnos"></div>
</div>

<div id="resultado"></div>
</div>
<div class="pie">
  <div class="txt" id="pieTxt">Sube el export para ver los expedientes nuevos.</div>
  <button class="sec" onclick="google.script.host.close()">Cerrar</button>
  <button id="btnAgregar" disabled onclick="agregar()">Asignar</button>
</div>
<script>
var permitOrig = [], ultimoEscribir = false, payload = null, lista = [], sel = [], siguiente = "", nombresNuevos = [], hecho = false, ultimo = null, filtro = "nuevos";
var COLORES = ["#7030a0","#1f77b4","#e07b00","#2a9d4b","#c0392b","#00838f","#8e5a2b","#d63384","#546e7a","#6d4c41"];
function msg(t, c){ carga(t, c); var m=document.getElementById("msg"); m.className=c; m.style.display=(t && c!=="info")?"block":"none"; m.innerHTML=t; }
function esc(s){ return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c];}); }
function norm(s){ return String(s==null?"":s).replace(/\s+/g," ").trim().toUpperCase().normalize("NFD").replace(/[̀-ͯ]/g,""); }
function color(n){ var i = sel.map(norm).indexOf(norm(n)); return COLORES[(i < 0 ? 0 : i) % COLORES.length]; }
function inicial(n){ return esc(String(n).trim().charAt(0)); }

// ---------- nombres (ruleta)
google.script.run.withSuccessHandler(function(d){
  document.getElementById("corte").value = d.corte || "";
  siguiente = d.siguiente || "";
  lista = (d.permitidos || []).slice(); permitOrig = (d.permitidos || []).slice();
  sel = String(d.asignar || "").split(/[\n,;]+/).map(function(x){ return x.replace(/\s+/g," ").trim().toUpperCase(); }).filter(String);
  sel = sel.filter(function(n, i){ return sel.map(norm).indexOf(norm(n)) === i; });
  sel.forEach(function(n){ if (lista.map(norm).indexOf(norm(n)) < 0) lista.push(n); });
  pintarNombres();
}).withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); }).datosIniciales();

function pintarNombres(){
  var permit = lista.length ? lista : [];
  var h = permit.length ? "" : "<span class='sin'>No hay lista de nombres en la columna ASIGNACIÓN: agrega a las personas abajo.</span>";
  permit.forEach(function(n, i){
    var s = sel.map(norm).indexOf(norm(n)) >= 0;
    h += "<span class='chip" + (s ? " sel" : "") + "' data-i='" + i + "'>" + esc(n) + "</span>";
  });
  document.getElementById("chips").innerHTML = h;
  var t = "";
  if (!sel.length) t = "Aún no eliges a nadie.";
  else {
    var ini = Math.max(0, sel.map(norm).indexOf(norm(siguiente)));
    var orden = sel.slice(ini).concat(sel.slice(0, ini));
    t = "<b>Orden de la ruleta:</b> " + orden.map(function(n, k){ return "<span class='turno" + (k === 0 ? " primero" : "") + "'>" + (k + 1) + ". " + esc(n) + "</span>"; }).join(" ") +
        (sel.length > 1 ? "<br>Le toca primero a <b>" + esc(orden[0]) + "</b> porque ahí se quedó la ruleta la última vez." : "");
  }
  document.getElementById("turnos").innerHTML = t;
  document.getElementById("paso2").className = "paso" + (sel.length ? " hecho" : "");
  actualizarPie();
}
document.getElementById("chips").addEventListener("click", function(ev){
  var c = ev.target.closest(".chip"); if (!c || hecho) return;
  var n = lista[+c.getAttribute("data-i")], k = sel.map(norm).indexOf(norm(n));
  if (k >= 0) sel.splice(k, 1); else sel.push(n);
  pintarNombres(); recalcular();
});
function agregarOtra(){
  var inp = document.getElementById("otra"), n = inp.value.replace(/\s+/g," ").trim().toUpperCase();
  if (!n || hecho) return;
  if (lista.map(norm).indexOf(norm(n)) < 0) lista.push(n);
  if (sel.map(norm).indexOf(norm(n)) < 0) sel.push(n);
  inp.value = ""; pintarNombres(); recalcular();
}
document.getElementById("otra").addEventListener("keydown", function(ev){ if (ev.key === "Enter") agregarOtra(); });
document.getElementById("corte").addEventListener("change", recalcular);
var reloj = null;
function recalcular(){ if (!payload || hecho || !ultimo) return; aplicarRuleta(ultimo); pintar(ultimo, false); }
// Misma regla que el servidor: los nuevos, en orden, por turnos empezando donde se quedo la ruleta.
function aplicarRuleta(r){
  var ini = Math.max(0, sel.map(norm).indexOf(norm(siguiente))), k = 0;
  r.pendientes.forEach(function(p){ if (p.nuevo) { p.asignadoA = sel.length ? sel[(ini + k) % sel.length] : ""; k++; } });
  r.reparto = sel.map(function(n){ return { nombre: n, cuantos: r.pendientes.filter(function(p){ return p.nuevo && p.asignadoA === n; }).length }; });
  r.siguiente = sel.length ? sel[(ini + k) % sel.length] : "";
  r.nombresNuevos = permitOrig.length ? sel.filter(function(n){ return permitOrig.map(norm).indexOf(norm(n)) < 0; }) : [];
  var c = document.getElementById("corte").value.trim(); if (c) r.corte = c;
  nombresNuevos = r.nombresNuevos;
}

// ---------- archivo
var zona = document.getElementById("zona");
["dragover","dragenter"].forEach(function(e){ zona.addEventListener(e, function(ev){ ev.preventDefault(); zona.classList.add("sobre"); }); });
["dragleave","drop"].forEach(function(e){ zona.addEventListener(e, function(ev){ ev.preventDefault(); zona.classList.remove("sobre"); }); });
zona.addEventListener("drop", function(ev){ if (ev.dataTransfer.files[0]) leer(ev.dataTransfer.files[0]); });
document.getElementById("archivo").addEventListener("change", function(ev){ if (ev.target.files[0]) leer(ev.target.files[0]); });
function leer(f){
  hecho = false; payload = null; ultimo = null;
  document.getElementById("resultado").innerHTML = ""; actualizarPie();
  document.getElementById("zonaTxt").innerHTML = "&#128196; <b>" + esc(f.name) + "</b> &nbsp; <small>(clic para cambiar)</small>";
  msg("Leyendo el export " + esc(f.name) + "...", "info");
  var lector = new FileReader();
  lector.onload = function(e){
    try {
      var wb = XLSX.read(new Uint8Array(e.target.result), {type:"array"});
      var filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {header:1, raw:true, defval:""});
      var enc = filas[0].map(norm); var iE = enc.indexOf("ESTATUS_R");
      if (iE < 0 || enc.indexOf("FIRMA DIGITAL") < 0) { msg("Ese archivo no parece el export del sistema (no tiene FIRMA DIGITAL / ESTATUS_R).", "err"); return; }
      var utiles = filas.slice(1).filter(function(r){ var v = norm(r[iE]); return v==="INTEGRACION DE EXPEDIENTE" || v==="VALIDACION DE EXPEDIENTE"; });
      payload = { archivo: f.name, total: filas.length-1, encabezados: filas[0], filas: utiles };
      document.getElementById("paso1").className = "paso hecho";
      llamar(false);
    } catch(err) { msg("No pude leer el archivo: " + esc(err.message), "err"); }
  };
  lector.readAsArrayBuffer(f);
}

// ---------- servidor
function opciones(escribir){ return { asignar: sel.join("\n"), corte: document.getElementById("corte").value, agregarNombres: !!escribir && nombresNuevos.length > 0 }; }
function llamar(escribir){
  msg(escribir ? "Asignando y escribiendo en EXPEDIENTES..." : "Comparando contra el registro (EXPEDIENTES, RECHAZOS y CONCENTRADO)...", "info");
  document.getElementById("btnAgregar").disabled = true;
  google.script.run.withSuccessHandler(function(r){ mostrar(r, escribir); })
    .withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); actualizarPie(); })
    .procesarExport(payload, opciones(escribir), escribir);
}
function agregar(){
  if (!payload || hecho) return;
  if (!sel.length) { msg("Elige al menos una persona en el paso 2.", "warnm"); return; }
  if (nombresNuevos.length && !confirm("Estas personas no están en la lista de ASIGNACIÓN y se van a agregar:\n\n" + nombresNuevos.join("\n") + "\n\n¿Están bien escritas?")) return;
  llamar(true);
}
function actualizarPie(){
  var b = document.getElementById("btnAgregar"), t = document.getElementById("pieTxt");
  if (hecho) { b.disabled = true; b.textContent = "Asignado ✓"; t.textContent = "Listo. Puedes cerrar esta ventana."; return; }
  var n = ultimo ? ultimo.nuevos : 0;
  b.textContent = n ? "Asignar " + n + " expediente" + (n > 1 ? "s" : "") : "Asignar";
  b.disabled = !payload || !ultimo || !n || !sel.length;
  t.textContent = !payload ? "Sube el export para ver los expedientes nuevos." : !ultimo ? "" : !n ? "No hay expedientes nuevos por asignar." :
                  !sel.length ? "Elige a quién se le asigna (paso 2)." : "Revisa la lista y presiona Asignar.";
}

// ---------- resultado
function mostrar(r, escribir){
  ultimo = r;
  if (escribir) { hecho = true; siguiente = r.siguiente; pintarNombres(); }
  if (escribir) nombresNuevos = []; else aplicarRuleta(r);
  if (escribir) msg(r.escrito ? "&#10004; Se asignaron <b>" + r.nuevos + "</b> expedientes y se agregaron al final de EXPEDIENTES. Los avisos quedaron como nota en la celda LOTE OOAM." + (r.siguiente ? "<br>La próxima vez la ruleta empieza con <b>" + esc(r.siguiente) + "</b>." : "") : "No habia expedientes nuevos que agregar.", "ok");
  else msg("", "");
  ultimoEscribir = escribir; pintar(r, escribir);
}
function pintar(r, escribir){
  var nCorr = r.pendientes.filter(function(p){ return p.nuevo && /CORRECC/i.test(p.movimiento); }).length;
  var h = "<div class='tarjetas'>" +
    tarjeta(r.total, "en el export") + tarjeta(r.pendientes.length, "pendientes") +
    tarjeta(r.yaAsignados, "ya asignados antes") + tarjeta(r.nuevos, escribir ? "asignados ahora" : "nuevos por asignar", "verde") +
    (nCorr ? tarjeta(nCorr, "son correcciones") : "") + tarjeta(r.corte || "-", "fecha de corte") + "</div>";
  if (r.nombresNuevos && r.nombresNuevos.length) h += "<div class='warnm' style='padding:8px 12px;border-radius:8px;margin-bottom:10px'>" +
    (escribir ? "Se agregaron a la lista de ASIGNACIÓN: " : "Personas nuevas (se agregan a la lista de ASIGNACIÓN al asignar): ") + "<b>" + r.nombresNuevos.map(esc).join(", ") + "</b></div>";
  if (r.nuevos && r.reparto.length) {
    h += "<div class='reparto'>";
    r.reparto.forEach(function(x){ h += "<span class='persona'><span class='bola' style='background:" + color(x.nombre) + "'>" + inicial(x.nombre) + "</span>" + esc(x.nombre) + " <b>" + x.cuantos + "</b></span>"; });
    h += "</div>";
  }
  var nNuevos = r.pendientes.filter(function(p){ return p.nuevo; }).length, nYa = r.pendientes.length - nNuevos;
  if (!nNuevos && filtro === "nuevos") filtro = "todos";
  h += "<div class='tabs'><span class='tab" + (filtro === "nuevos" ? " act" : "") + "' data-f='nuevos'>Nuevos (" + nNuevos + ")</span>" +
       "<span class='tab" + (filtro === "ya" ? " act" : "") + "' data-f='ya'>Ya asignados (" + nYa + ")</span>" +
       "<span class='tab" + (filtro === "todos" ? " act" : "") + "' data-f='todos'>Todos (" + r.pendientes.length + ")</span></div>";
  h += "<div class='caja'><table><tr><th>Lote</th><th>Para</th><th>Tipo</th><th>Fecha estatus</th><th>Avisos</th></tr>";
  var filas = r.pendientes.filter(function(p){ return filtro === "todos" || (filtro === "nuevos" ? p.nuevo : !p.nuevo); });
  filas.forEach(function(p){
    var para = p.nuevo ? (p.asignadoA ? "<span class='persona' style='border:0;padding:0'><span class='bola' style='background:" + color(p.asignadoA) + "'>" + inicial(p.asignadoA) + "</span>" + esc(p.asignadoA) + "</span>" : "<span class='sin'>sin asignar</span>")
                       : "<span class='et g'>" + esc(p.estado) + "</span>";
    var tipo = /CORRECC/i.test(p.movimiento) ? "<span class='et c'>Corrección</span>" : "<span class='et n'>" + esc(p.movimiento || "Nuevo") + "</span>";
    var av = p.avisos.split(" | ").filter(function(a){ return a && !/^CORRECCION \(/.test(a); }).length ? "<ul class='avisos'>" + p.avisos.split(" | ").filter(function(a){ return !/^CORRECCION \(/.test(a); }).map(function(a){ return "<li>" + esc(a) + "</li>"; }).join("") + "</ul>" : "<span class='sin'>Sin avisos</span>";
    h += "<tr><td><div class='lote'>" + esc(p.lote) + "</div><div class='ref'>ref " + esc(p.ref) + "</div></td><td>" + para + "</td><td>" + tipo + "</td><td>" + esc(p.fechaEstatus) + "</td><td>" + av + "</td></tr>";
  });
  if (!filas.length) h += "<tr><td colspan='5' class='sin' style='text-align:center;padding:14px'>Nada en esta lista.</td></tr>";
  h += "</table></div>";
  if (r.revisar.length) {
    h += "<details><summary>" + r.revisar.length + " lote(s) validados en el sistema que NO dicen VALIDADO en el registro</summary>" +
         "<p class='ayuda' style='margin-top:6px'>No se asignan; revísalos y actualiza el registro si hace falta.</p><div class='caja' style='border-radius:8px'><table><tr><th>Lote</th><th>Referencia</th><th>Dónde está en el sistema</th><th>En el registro</th></tr>";
    r.revisar.forEach(function(x){ h += "<tr><td class='lote'>" + esc(x.lote) + "</td><td>" + esc(x.ref) + "</td><td>" + esc(x.ubicacion) + "</td><td>" + esc(x.enRegistro) + "</td></tr>"; });
    h += "</table></div></details>";
  }
  document.getElementById("resultado").innerHTML = h;
  actualizarPie();
}
function tarjeta(n, t, cls){ return "<div class='tarjeta " + (cls || "") + "'><div class='n'>" + esc(n) + "</div><div class='t'>" + esc(t) + "</div></div>"; }
document.getElementById("resultado").addEventListener("click", function(ev){
  var t = ev.target.closest(".tab"); if (!t || !ultimo) return;
  filtro = t.getAttribute("data-f"); pintar(ultimo, ultimoEscribir);
});
</script></body></html>`;

// ##################################################################################
// 2) VALIDAR EXPEDIENTE  (contrato PDF + registrar VALIDADO / RECHAZO)
// ##################################################################################
var REGLAS = {
  TOLERANCIA_PESOS: 1.5,        // diferencias de centavos/redondeo se aceptan
  TOLERANCIA_ENGANCHE: 25,      // el enganche del sistema difiere unos pesos del calculo
  DIAS_GERENTE: 30,             // > 30 dias: autorizacion del gerente
  DIAS_SUBDIRECTOR: 75,         // 76 a 100: subdirector
  DIAS_DIRECTOR: 100            // > 100: director general
};

function abrirValidar() {
  abrirDialogo_(HTML_VALIDAR, 960, 720, 'OOAM - Validar expediente');
}

/** Fila seleccionada en EXPEDIENTES (si la hay). */
function datosValidar() {
  var sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== CONFIG.HOJA_EXPEDIENTES) return null;
  var fila = sh.getActiveRange().getRow();
  if (fila < 2) return null;
  return infoFila_(sh, fila);
}

function infoFila_(sh, fila) {
  var v = sh.getRange(fila, 1, 1, CONFIG.COLUMNAS_REGISTRO).getValues()[0];
  if (!txt_(v[R.LOTE - 1])) return null;
  return { fila: fila, ref: normRef_(v[R.REF - 1]), lote: txt_(v[R.LOTE - 1]), cliente: txt_(v[R.CLIENTE - 1]),
           proyecto: txt_(v[R.PROYECTO - 1]), condominio: txt_(v[R.CONDOMINIO - 1]), estatus: txt_(v[R.ESTATUS - 1]),
           asignacion: txt_(v[R.ASIGNACION - 1]), gerente: txt_(v[R.GERENTE - 1]), sede: txt_(v[R.SEDE - 1]),
           fechaContrato: esFecha_(v[R.FECHA_CONTRATO - 1]) ? fechaTxt_(v[R.FECHA_CONTRATO - 1]) : '',
           precioNeto: typeof v[R.PRECIO - 1] === 'number' ? v[R.PRECIO - 1] : '' };
}

/** Recibe el texto del contrato (y opcionalmente las paginas del expediente) y devuelve la revision. */
function validarContratoServidor(texto, filaSeleccionada, paginasExpediente, paginasContrato) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var c = parseContrato(texto);
  if (!c.referencia) throw new Error('No encontre la REFERENCIA BANCARIA en el PDF. Es el contrato (solicitud de contrato OOAM)?');

  var ultima = ultimaFilaCon_(sh, R.LOTE);
  var refs = sh.getRange(1, R.REF, ultima, 1).getValues();
  var ests = sh.getRange(1, R.ESTATUS, ultima, 1).getValues();
  var candidatas = [];
  for (var i = 1; i < ultima; i++) if (normRef_(refs[i][0]) === c.referencia) candidatas.push(i + 1);
  var avisoFila = '';
  var fila = 0;
  if (filaSeleccionada && candidatas.indexOf(filaSeleccionada) >= 0) fila = filaSeleccionada;
  else if (candidatas.length) {
    var sinEstatus = candidatas.filter(function (n) { return !txt_(ests[n - 1][0]); });
    fila = sinEstatus.length ? sinEstatus[sinEstatus.length - 1] : candidatas[candidatas.length - 1];
    if (filaSeleccionada) avisoFila = 'La fila seleccionada (' + filaSeleccionada + ') es de otra referencia; se uso la fila ' + fila + '.';
  }
  if (!fila) throw new Error('La referencia ' + c.referencia + ' del contrato no esta en EXPEDIENTES. Primero asignala.');

  var info = infoFila_(sh, fila);
  var planes = leerPlanesHoja_(ss);
  var rev = validarContrato(c, info, planes, hoyDia_());
  if (paginasContrato && paginasContrato.length) {   // folio y codigo al margen: van despues del punto 'Lote'
    var fol = revisarFoliosContrato_(paginasContrato, c), pos = 0;
    rev.checks.forEach(function (k, i) { if (k.titulo === 'Lote') pos = i + 1; });
    Array.prototype.splice.apply(rev.checks, [pos, 0].concat(fol));
    fol.filter(function (k) { return k.estado === 'error'; }).forEach(function (k) {
      rev.motivo = (rev.motivo ? rev.motivo + '; ' : '') + k.titulo.toUpperCase() + ': ' + k.detalle;
    });
  }
  if (avisoFila) rev.checks.unshift({ estado: 'warn', titulo: 'Fila', detalle: avisoFila });
  // Venta duplicada: misma busqueda que la pestana CONSULTA (con TextFinder, sin leer todo CONCENTRADO)
  var vc = consultarToma_(ss, c.referencia);
  rev.checks.splice(3, 0, checkVentaDuplicada(vc, c.propietario));
  var colsC = columnasConsulta_(sh);
  if (colsC) {   // de paso, deja la consulta al dia en la fila
    colsC.forEach(function (col, k) { sh.getRange(fila, col).setValue(vc[k]); });
    sh.getRange(fila, colsC[2]).setNumberFormat(CONFIG.FORMATO_FECHA);
  }
  if (candidatas.length > 1) rev.checks.push({ estado: 'info', titulo: 'Historial', detalle: 'Esta referencia aparece en las filas ' + candidatas.join(', ') + ' de EXPEDIENTES.' });
  var manual = rev.manual;
  if (paginasExpediente && paginasExpediente.length) {
    var ex = analizarExpediente(paginasExpediente, c, info, hoyDia_(), rev.extras);
    conciliarDescuentos(rev.checks, rev.extras, c, ex);
    rev.checks.push({ estado: 'info', titulo: 'EXPEDIENTE', detalle: paginasExpediente.length + ' paginas revisadas (' +
      paginasExpediente.filter(function (p) { return p.fuente === 'ocr'; }).length + ' por OCR). Lo leido por OCR nunca rechaza solo: si algo sale en amarillo, verificalo.' });
    rev.checks = rev.checks.concat(ex.checks);
    manual = ex.manual.concat(rev.manual.filter(function (t) { return /antiguedad/i.test(t); }));
    rev.checks.filter(function (k) { return k.titulo === 'Descuentos adicionales' && k.estado === 'warn'; })
      .forEach(function (k) { manual.push('Descuentos adicionales: ' + k.detalle); });
  }
  return { info: info, contrato: serializable_(c), checks: rev.checks, sugerido: rev.sugerido, motivo: rev.motivo, manual: manual,
           conExpediente: !!(paginasExpediente && paginasExpediente.length) };
}

/** Escribe el resultado en EXPEDIENTES (y RECHAZOS si es rechazo). */
function guardarResultado(fila, loteEsperado, accion, fechaContratoTxt, precioNeto, motivo) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('Otra persona esta guardando en este momento. Intenta de nuevo.');
  try {
    var ss = SpreadsheetApp.getActive();
    var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
    var v = sh.getRange(fila, 1, 1, CONFIG.COLUMNAS_REGISTRO).getValues()[0];
    if (txt_(v[R.LOTE - 1]) !== loteEsperado) throw new Error('La fila ' + fila + ' ya no es ' + loteEsperado + ' (alguien movio filas). Vuelve a abrir la ventana.');
    var hoy = hoyDia_();
    var fc = null;
    if (fechaContratoTxt) {
      fc = parseFechaTxt_(fechaContratoTxt);
      if (!fc) throw new Error('Fecha de contrato no valida: ' + fechaContratoTxt + ' (usa dd/mm/aaaa)');
    }
    var pn = (precioNeto === '' || precioNeto === null || precioNeto === undefined) ? null : Number(String(precioNeto).replace(/[$,\s]/g, ''));
    if (pn !== null && isNaN(pn)) throw new Error('Precio neto no valido: ' + precioNeto);

    if (accion === 'VALIDADO') {
      if (!fc || pn === null) throw new Error('Para VALIDAR se necesitan la fecha de contrato y el precio neto.');
      sh.getRange(fila, R.ESTATUS).setValue('VALIDADO');
    } else if (accion === 'RECHAZO') {
      motivo = String(motivo || '').trim();
      if (motivo.length < 5) throw new Error('Para RECHAZAR escribe el motivo (se guarda en RECHAZOS).');
      sh.getRange(fila, R.ESTATUS).setValue('RECHAZO');
      var shR = ss.getSheetByName(CONFIG.HOJA_RECHAZOS);
      var fR = ultimaFilaCon_(shR, 11) + 1;
      shR.getRange(fR, 1, 1, 15).setValues([[v[R.FECHA_ASIG - 1], hoy, v[R.ASIGNACION - 1], v[R.FIRMA - 1], v[R.TIPO_CONTRATO - 1],
        'RECHAZO', v[R.CORTE - 1], v[R.REF - 1], v[R.PROYECTO - 1], v[R.CONDOMINIO - 1], v[R.LOTE - 1], v[R.CLIENTE - 1],
        v[R.GERENTE - 1], v[R.SEDE - 1], motivo.toUpperCase()]]);
      shR.getRange(fR, 1, 1, 2).setNumberFormat(CONFIG.FORMATO_FECHA);
      shR.getRange(fR, 7).setNumberFormat(CONFIG.FORMATO_FECHA);
      shR.getRange(fR, 8).setNumberFormat('0');
    } else {
      throw new Error('Accion desconocida: ' + accion);
    }
    sh.getRange(fila, R.FECHA_REV).setValue(hoy).setNumberFormat(CONFIG.FORMATO_FECHA);
    if (fc) sh.getRange(fila, R.FECHA_CONTRATO).setValue(fc).setNumberFormat(CONFIG.FORMATO_FECHA);
    if (pn !== null) sh.getRange(fila, R.PRECIO).setValue(pn).setNumberFormat('"$"#,##0.00');
    var celdaLote = sh.getRange(fila, R.LOTE);
    var nota = celdaLote.getNote();
    celdaLote.setNote((nota ? nota + '\n\n' : '') + accion + ' ' + fechaTxt_(hoy) + (accion === 'RECHAZO' ? ': ' + motivo : ''));
    var txtConc = '';
    if (accion === 'VALIDADO') {
      try { txtConc = '\n' + actualizarConcentrado_(ss, v, fc, fila); }
      catch (e) { txtConc = '\nATENCION: no se pudo actualizar CONCENTRADO (' + e.message + '). Hazlo a mano.'; }
    }
    SpreadsheetApp.flush();
    return accion + ' guardado en la fila ' + fila + (accion === 'RECHAZO' ? ' y en RECHAZOS (fila ' + fR + ')' : '') + '.' + txtConc;
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------------ CONCENTRADO al validar
/** Encabezados de CONCENTRADO -> indice (0 = A) de cada columna que se usa. */
function columnasConcentrado_(enc) {
  enc = enc.map(norm_);
  return { ref: enc.indexOf('REFERENCIA BANCARIA'), est: enc.indexOf('ESTATUS CONTRATO'), proy: enc.indexOf('PROYECTO'),
           cond: enc.indexOf('CONDOMINIO'), num: enc.indexOf('LOTE'), lote: enc.indexOf('LOTE SISTEMA'),
           cli: enc.indexOf('NOMBRE COMPLETO CLIENTE'), fec: enc.indexOf('FECHA CONTRATO') };
}
function mismoCliente_(a, b) {
  a = norm_(a).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String); b = norm_(b).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String);
  var corto = a.length <= b.length ? a : b, largo = a.length <= b.length ? b : a;
  return corto.length > 0 && corto.every(function (w) { return largo.indexOf(w) >= 0; });
}
/**
 * Decide que escribir en la fila de CONCENTRADO de un lote VALIDADO.
 *  - toma sin venta, CANCELADA u otro estatus -> referencia + VENDIDO (+ cliente y fecha de contrato)
 *  - ya VENDIDA/CERTIFICADA al mismo cliente -> solo completa lo que falte
 *  - con otra referencia, o vendida a otra persona -> no toca nada y avisa
 * @param r  valores de la fila de CONCENTRADO;  C  columnas (columnasConcentrado_);  d  {ref, cliente, fecha}
 */
function decidirConcentrado_(r, C, d) {
  var refC = normRef_(r[C.ref]), estC = norm_(r[C.est]), cliC = C.cli >= 0 ? txt_(r[C.cli]) : '';
  if (refC && refC !== normRef_(d.ref))
    return { cambios: [], aviso: true, texto: 'trae otra referencia (' + refC + '; el contrato trae ' + d.ref + '). No se modifico: revisar a mano.' };
  var vendida = estC === 'VENDIDO' || estC === 'CERTIFICADO';
  if (vendida && cliC && !mismoCliente_(cliC, d.cliente))
    return { cambios: [], aviso: true, texto: 'ya esta ' + estC + ' a ' + cliC + ' (el contrato es de ' + d.cliente + '). No se modifico: posible venta duplicada, revisar con Post Venta.' };
  var cambios = [];
  if (!refC) cambios.push([C.ref, numRef_(normRef_(d.ref))]);
  if (!vendida) cambios.push([C.est, 'VENDIDO']);
  if (C.cli >= 0 && d.cliente && (!cliC || !vendida)) cambios.push([C.cli, d.cliente]);
  if (C.fec >= 0 && d.fecha && (!txt_(r[C.fec]) || !vendida)) cambios.push([C.fec, d.fecha]);
  var antes = estC ? estC + (cliC ? ' - ' + cliC : '') : 'sin venta';
  return { cambios: cambios, aviso: false, antes: antes,
           texto: !cambios.length ? 'ya estaba ' + estC + ' con la referencia ' + d.ref + ' (sin cambios).' :
                  vendida ? 'ya estaba ' + estC + '; se completaron los datos que faltaban.' :
                  'quedo VENDIDO con la referencia ' + d.ref + ' (antes: ' + antes + ').' };
}
/** Al validar: busca el lote en CONCENTRADO (por referencia, luego por LOTE SISTEMA, luego proyecto+condominio+numero) y lo marca VENDIDO. */
function actualizarConcentrado_(ss, v, fc, filaExp) {
  var sh = ss.getSheetByName(CONFIG.HOJA_CONCENTRADO);
  if (!sh) return 'ATENCION: no existe la hoja CONCENTRADO.';
  var nCol = sh.getLastColumn(), nFil = sh.getLastRow();
  var C = columnasConcentrado_(sh.getRange(1, 1, 1, nCol).getValues()[0]);
  if (C.ref < 0 || C.est < 0) return 'ATENCION: CONCENTRADO no tiene las columnas REFERENCIA BANCARIA y ESTATUS CONTRATO; no se actualizo.';
  var ref = normRef_(v[R.REF - 1]), lote = txt_(v[R.LOTE - 1]);
  function buscar(col, valor) {
    if (col < 0 || !valor || nFil < 2) return [];
    return sh.getRange(2, col + 1, nFil - 1, 1).createTextFinder(String(valor)).matchEntireCell(true).findAll()
      .map(function (c) { return c.getRow(); });
  }
  var filas = buscar(C.ref, ref), como = 'referencia';
  if (!filas.length) { filas = buscar(C.lote, lote); como = 'lote'; }
  if (!filas.length && C.proy >= 0 && C.cond >= 0 && C.num >= 0) {   // el LOTE SISTEMA a veces abrevia distinto el condominio
    var num = parseInt((lote.split('-').pop() || '').replace(/\D/g, ''), 10);
    var datos = sh.getRange(2, 1, nFil - 1, Math.max(C.proy, C.cond, C.num) + 1).getValues();
    for (var i = 0; i < datos.length; i++)
      if (norm_(datos[i][C.proy]) === norm_(v[R.PROYECTO - 1]) && norm_(datos[i][C.cond]) === norm_(v[R.CONDOMINIO - 1]) &&
          parseInt(datos[i][C.num], 10) === num) filas.push(i + 2);
    como = 'proyecto, condominio y numero';
  }
  if (!filas.length) return 'ATENCION: ' + lote + ' (ref. ' + ref + ') no esta en CONCENTRADO. Agregalo a mano con estatus VENDIDO.';
  if (filas.length > 1 && como !== 'referencia') return 'ATENCION: ' + lote + ' aparece ' + filas.length + ' veces en CONCENTRADO (filas ' + filas.join(', ') + '). No se modifico: actualizalo a mano.';
  var f = filas[0];
  var r = sh.getRange(f, 1, 1, nCol).getValues()[0];
  var dec = decidirConcentrado_(r, C, { ref: ref, cliente: txt_(v[R.CLIENTE - 1]), fecha: fc });
  dec.cambios.forEach(function (cv) {
    var celda = sh.getRange(f, cv[0] + 1).setValue(cv[1]);
    if (cv[0] === C.ref) celda.setNumberFormat('0');
    if (cv[0] === C.fec) celda.setNumberFormat('dd/mm/yyyy');
  });
  if (dec.cambios.length) {
    var ce = sh.getRange(f, C.est + 1), nota = ce.getNote();
    ce.setNote((nota ? nota + '\n' : '') + 'VALIDADO OOAM ' + fechaTxt_(hoyDia_()) + ' (EXPEDIENTES fila ' + filaExp + '). Antes: ' + dec.antes);
  }
  return (dec.aviso ? 'ATENCION: ' : '') + 'CONCENTRADO fila ' + f + ' (' + lote + '): ' + dec.texto;
}

/** Busca una sola referencia en CONCENTRADO (rapido) y devuelve [estatus, cliente, fecha]. */
function consultarToma_(ss, ref) {
  var sh = ss.getSheetByName(CONFIG.HOJA_CONCENTRADO);
  if (!sh || !ref) return ['Sin registro', '', ''];
  var enc = sh.getRange(1, 1, 3, Math.min(sh.getLastColumn(), 9)).getValues();
  var hallado = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 9)).createTextFinder(String(ref)).matchEntireCell(true).findAll();
  var filas = hallado.map(function (c) { return sh.getRange(c.getRow(), 1, 1, Math.min(sh.getLastColumn(), 9)).getValues()[0]; });
  var mapa = construirConsulta(enc.concat(filas));
  return mapa[normRef_(ref)] ? valoresConsulta(mapa, ref) : ['Sin registro', '', ''];
}

function leerPlanesHoja_(ss) {
  var sh = ss.getSheetByName(CONFIG.HOJA_PLANES);
  if (!sh || sh.getLastRow() < 2) return [];
  return leerPlanesValores(sh.getRange(1, 1, sh.getLastRow(), 10).getValues());
}

function serializable_(o) {
  var r = {};
  Object.keys(o).forEach(function (k) { r[k] = esFecha_(o[k]) ? fechaTxt_(o[k]) : o[k]; });
  return r;
}

// ##################################################################################
// 3) REVISAR REGISTRO
// ##################################################################################
function abrirRevisar() {
  abrirDialogo_(HTML_REVISAR, 960, 680, 'OOAM - Revisar registro');
}

function revisarRegistroServidor(dias) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_EXPEDIENTES);
  var exp = sh.getRange(1, 1, ultimaFilaCon_(sh, R.LOTE), CONFIG.COLUMNAS_REGISTRO).getValues();
  var shR = ss.getSheetByName(CONFIG.HOJA_RECHAZOS);
  var rech = shR.getRange(1, 1, Math.max(ultimaFilaCon_(shR, 11), 1), 15).getValues();
  var desde = null;
  if (dias > 0) { desde = hoyDia_(); desde.setDate(desde.getDate() - dias); }
  return revisarCalidad(exp, rech, leerPlanesHoja_(ss), desde);
}

function irAFila(hoja, fila) {
  var sh = SpreadsheetApp.getActive().getSheetByName(hoja);
  sh.activate();
  sh.setActiveRange(sh.getRange(fila, 1, 1, CONFIG.COLUMNAS_REGISTRO));
}

// ##################################################################################
// 4) CARGAR PLANES DE VENTAS (PDF)
// ##################################################################################
function abrirPlanes() {
  abrirDialogo_(HTML_PLANES, 960, 680, 'OOAM - Cargar planes de ventas');
}

/** paginas = arreglo de arreglos de textos (items de pdf.js por pagina). */
function previsualizarPlanes(paginas) { return parsePlanes(paginas); }

function guardarPlanes(planes) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(CONFIG.HOJA_PLANES);
  var enc = ['MES', 'GRUPO', 'PROYECTOS', 'PLAZO (0=CONTADO)', 'PRECIO LISTA', 'DESC %', 'ENG %', 'ENGANCHE $', 'MSI', 'PAGO TOTAL'];
  if (!sh) {
    sh = ss.insertSheet(CONFIG.HOJA_PLANES);
    sh.getRange(1, 1, 1, enc.length).setValues([enc]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#7030a0');
    sh.setFrozenRows(1);
  }
  var meses = {};
  planes.forEach(function (p) { meses[p.mes] = true; });
  var datos = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, enc.length).getValues() : [];
  var quedan = datos.filter(function (r) { return !meses[txt_(r[0])]; });   // reemplaza el mes si ya existia
  var nuevas = planes.map(function (p) {
    return [p.mes, p.grupo, p.proyectos.join(', '), p.plazo, p.lista, p.desc, p.eng, p.enganche, p.msi, p.total];
  });
  var todo = quedan.concat(nuevas);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, enc.length).clearContent();
  if (todo.length) {
    sh.getRange(2, 1, todo.length, enc.length).setValues(todo);
    sh.getRange(2, 1, todo.length, 1).setNumberFormat('@');
    sh.getRange(2, 5, todo.length, 1).setNumberFormat('"$"#,##0.00');
    sh.getRange(2, 8, todo.length, 3).setNumberFormat('"$"#,##0.00');
  }
  return 'Se guardaron ' + nuevas.length + ' renglones de ' + Object.keys(meses).join(', ') + ' en la pestana PLANES.';
}

// ==================================================================================
// LOGICA PURA: contratos, planes y revision (sin dependencias de Google)
// ==================================================================================
var MESES_ES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];

function dinero_(s) { return s === undefined || s === null ? null : Number(String(s).replace(/[$,\s]/g, '')); }
function redondea2_(n) { return Math.round(n * 100) / 100; }
function pesos_(n) { return n === null || n === undefined || isNaN(n) ? '-' : '$' + Number(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function parseFechaTxt_(t) {
  var m = String(t || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  m = String(t || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  return null;
}
function diasEntre_(a, b) { return Math.round((Date.UTC(b.getFullYear(), b.getMonth(), b.getDate()) - Date.UTC(a.getFullYear(), a.getMonth(), a.getDate())) / 86400000); }

/** Extrae los datos de la "Solicitud de contrato" OOAM (texto de pdf.js). */
function parseContrato(texto) {
  var t = String(texto || '').replace(/\r/g, '');
  function m(re) { var r = t.match(re); return r ? r[1].trim() : ''; }
  function campo(etq) {   // valor despues de "ETIQUETA:" hasta 2+ espacios o salto; vacio si lo que sigue es otra etiqueta
    var r = t.match(new RegExp(etq + ':[ \\t]*([^\\n]*?)(?:[ \\t]{2,}|\\n|$)'));
    if (!r) return '';
    var v = r[1].trim();
    return /:\s*$/.test(v) || /^[A-ZÁÉÍÓÚ. ]+:/.test(v) ? '' : v;
  }
  var c = {};
  var fol = t.match(/FOLIO:\s*([A-Z0-9]+)\s+(\d+)/);
  c.folioProyecto = fol ? fol[1] : '';
  c.folio = fol ? fol[1] + ' ' + fol[2] : '';
  var f = t.match(/FECHA:\s*(\d{1,2})\s+de\s+([A-Za-zÁÉÍÓÚáéíóú]+)\s+de(?:l)?\s+(\d{4})/i);
  c.fecha = f ? new Date(+f[3], MESES_ES.indexOf(norm_(f[2])), +f[1]) : null;
  c.desarrollo = campo('DESARROLLO');
  c.cluster = campo('CL[ÚU]STER');
  c.condominio = campo('CONDOMINIO');
  c.numero = m(/\bNo\.:\s*(\d+)/);
  c.interior = m(/INTERIOR:\s*(\d+)/);
  c.propietario = campo('PROPIETARIO');
  c.rfc = m(/RFC:\s*([A-Z&Ñ0-9]{12,13})/);
  c.plan = m(/PLAN CONTRATADO:\s*(\S+)/);
  var p = c.plan.match(/^(\d{4})-(\d{2})\/([^:]+):(\d+)\s*MSI/i);
  c.planMes = p ? p[1] + '-' + p[2] : (c.plan.match(/^(\d{4}-\d{2})/) || [])[1] || '';
  c.planClave = p ? p[3] : '';
  c.plazo = p ? +p[4] : (/CONTADO/i.test(c.plan) ? 0 : null);
  var pr = t.match(/PROMOCI[ÓO]N:\s*([\s\S]*?)(?:Porcentaje de enganche|PRECIO:)/);
  c.promocion = pr ? pr[1].replace(/\s+/g, ' ').trim() : '';
  var pe = m(/Porcentaje de enganche:\s*([\d.]+)\s*%/);
  c.engPct = pe === '' ? null : Number(pe);
  c.descTotal = [];
  var re = /Descuento al total:\s*([\d.]+)\s*%/g, x;
  while ((x = re.exec(t))) c.descTotal.push(Number(x[1]));
  c.descEnganche = Number(m(/Descuento al enganche:\s*([\d.]+)\s*%/)) || 0;
  c.precio = dinero_(m(/\bPRECIO:\s*\$?\s*([\d,]+\.\d{2})/));
  c.descuentos = dinero_(m(/DESCUENTOS\s*\(\$\):\s*\$?\s*([\d,]+\.\d{2})/));
  c.enganche = dinero_(m(/ENGANCHE\s*\(\$\):\s*\$?\s*([\d,]+\.\d{2})/));
  c.precioNeto = dinero_(m(/PRECIO NETO:\s*\$?\s*([\d,]+\.\d{2})/));
  c.mensualidad = dinero_(m(/MENSUALIDAD:\s*\$?\s*([\d,]+\.\d{2})/));
  var pp = m(/FECHA DE PRIMER PAGO:\s*([\d\/-]+)/);
  c.primerPago = parseFechaTxt_(pp);
  c.referencia = normRef_(m(/REFERENCIA BANCARIA:\s*(\d+)/));
  // clausulado (pag. 2): "se identifica con INE numero XXXX ... con CURP XXXX"
  // INE, o para extranjeros "Residencia", "ID Extranjeras", "Pasaporte"...
  var ineM = t.match(/identifica\s+con\s+([^\n]{1,40}?)\s+n[úu]mero\s+([^\s,;]*)/i);
  c.idTipo = ineM ? ineM[1].replace(/\s+/g, ' ').trim() : null;
  c.ineNumero = ineM ? ineM[2].replace(/[.,;]+$/, '') : null;      // null = no esta la frase; '' = vacio
  var cuM = t.match(/con\s+(?:CURP|Clave\s+[ÚU]nica\s+de\s+Registro\s+Poblacional)\s+([^\s,;]*)/i);
  c.curp = cuM ? cuM[1].replace(/[.,;]+$/, '') : null;
  if (cuM && !/^[A-Z]{4}\d{6}/i.test(c.curp)) {   // por si se cruzo texto de la otra columna
    var cerca = t.slice(cuM.index, cuM.index + 600).match(/\b([A-Z]{4}\d{6}[HMX][A-Z]{5}[A-Z0-9]\d)\b/i);
    if (cerca) c.curp = cerca[1];
  }
  return c;
}

// ---------- CURP / INE
/** Para comparar lo leido por OCR: O->0, I/L->1, S->5, B->8, Z->2 (confusiones tipicas). */
function canonOcr_(s) { return String(s || '').toUpperCase().replace(/O/g, '0').replace(/[IL]/g, '1').replace(/S/g, '5').replace(/B/g, '8').replace(/Z/g, '2'); }
function levenshtein_(a, b) {
  var d = [], i, j;
  for (i = 0; i <= a.length; i++) { d[i] = [i]; }
  for (j = 1; j <= b.length; j++) d[0][j] = j;
  for (i = 1; i <= a.length; i++) for (j = 1; j <= b.length; j++)
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1));
  return d[a.length][b.length];
}
/** Busca "aguja" en texto OCR tolerando confusiones y hasta maxErr letras distintas. */
function contieneOcr_(texto, aguja, maxErr) {
  var t = canonOcr_(texto).replace(/[-–_.\/]/g, '').replace(/[^A-Z0-9]/g, ' '), g = canonOcr_(aguja).replace(/[^A-Z0-9]/g, '');
  if (t.replace(/ /g, '').indexOf(g) >= 0) return true;
  var toks = t.split(/\s+/).filter(function (x) { return x.length >= g.length - 2; });
  for (var i = 0; i < toks.length; i++) {
    for (var k = 0; k + g.length - 2 <= toks[i].length; k++)
      for (var L = g.length - 1; L <= g.length + 1; L++)
        if (k + L <= toks[i].length && levenshtein_(toks[i].substr(k, L), g) <= (maxErr || 0)) return true;
  }
  return false;
}
var PARTICULAS_ = ['DA', 'DAS', 'DE', 'DEL', 'DER', 'DI', 'DIE', 'DD', 'EL', 'LA', 'LOS', 'LAS', 'LE', 'LES', 'MAC', 'MC', 'VAN', 'VON', 'Y'];
var RE_CURP_ = /^[A-Z][A-Z]{3}\d{6}[HMX][A-Z]{2}[A-Z]{3}[A-Z0-9]\d$/;
function palabrasNombre_(s) {
  return norm_(s).replace(/Ñ/g, 'X').replace(/[^A-Z ]/g, ' ').split(/\s+/).filter(function (w) { return w && PARTICULAS_.indexOf(w) < 0; });
}
/** Digito verificador de la CURP (algoritmo RENAPO). */
function curpDigitoOk_(curp) {
  var dic = '0123456789ABCDEFGHIJKLMNÑOPQRSTUVWXYZ', s = 0;
  for (var i = 0; i < 17; i++) s += dic.indexOf(curp.charAt(i)) * (18 - i);
  return (10 - s % 10) % 10 === Number(curp.charAt(17));
}
/** Primeras 4 letras de la CURP a partir de apellidos y nombres (arreglos de palabras ya sin particulas). */
function curpIniciales_(apellidos, nombres) {
  if (!apellidos.length || !nombres.length) return '';
  var ap1 = apellidos[0], ap2 = apellidos[1] || '';
  var nom = nombres.length > 1 && /^(MARIA|MA|JOSE|J)$/.test(nombres[0]) ? nombres[1] : nombres[0];
  var vocal = (ap1.slice(1).match(/[AEIOU]/) || ['X'])[0];
  return ap1.charAt(0) + vocal + (ap2 ? ap2.charAt(0) : 'X') + nom.charAt(0);
}
/** Compara letras (la RENAPO cambia la 2a letra por X en palabras altisonantes). */
function curpInicialesOk_(curp, ini) {
  if (!ini) return true;
  for (var i = 0; i < 4; i++) if (curp.charAt(i) !== ini.charAt(i) && !(i === 1 && curp.charAt(1) === 'X')) return false;
  return true;
}
/** Nombre del contrato "NOMBRE(S) APELLIDO1 APELLIDO2" -> se asume que las 2 ultimas palabras son los apellidos. */
function curpDesdeNombreCompleto_(nombre) {
  var p = palabrasNombre_(nombre);
  return p.length >= 3 ? curpIniciales_(p.slice(-2), p.slice(0, -2)) : '';
}

/** Lee la pestana PLANES (fila 0 = encabezados). */
function leerPlanesValores(vals) {
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!txt_(r[0])) continue;
    out.push({ mes: txt_(r[0]), grupo: txt_(r[1]), proyectos: txt_(r[2]).split(/[,\s]+/).filter(String),
               plazo: Number(r[3]), lista: Number(r[4]), desc: Number(r[5]) || 0, descs: String(r[5] === null ? '' : r[5]).split('+').map(Number).filter(function (d) { return d > 0; }), eng: Number(r[6]) || 0,
               enganche: Number(r[7]) || 0, msi: Number(r[8]) || 0, total: Number(r[9]) || 0 });
  }
  return out;
}

function buscarPlan_(planes, mes, proyecto, plazo) {
  for (var i = 0; i < planes.length; i++) {
    var p = planes[i];
    if (p.mes === mes && p.plazo === plazo && p.proyectos.indexOf(proyecto) >= 0) return p;
  }
  return null;
}

/** Primer pago ("FECHA DE PRIMER PAGO" del contrato):
 *  contrato del 1 al 15  -> dia 25 del mes siguiente (regla indicada por el area).
 *  contrato del 16 al 31 -> dia 15 del segundo mes (asi vienen los contratos reales: 30-oct -> 15-dic). */
function primerPagoEsperado_(fc) {
  if (fc.getDate() >= 16) return { fecha: new Date(fc.getFullYear(), fc.getMonth() + 2, 15), confirmada: true };
  return { fecha: new Date(fc.getFullYear(), fc.getMonth() + 1, 25), confirmada: true };
}

/**
 * Compara el contrato contra la fila del registro y el plan de ventas.
 * checks: {estado: 'ok'|'error'|'warn'|'info', titulo, detalle}
 */
function validarContrato(c, info, planes, hoy) {
  var checks = [];
  function add(estado, titulo, detalle) { checks.push({ estado: estado, titulo: titulo, detalle: detalle }); }

  // --- identidad
  if (!c.referencia) add('error', 'Referencia', 'El contrato NO trae REFERENCIA BANCARIA (campo vacio). Registro: ' + info.ref);
  else add(c.referencia === info.ref ? 'ok' : 'error', 'Referencia', 'Contrato ' + c.referencia + ' / registro ' + info.ref);
  var numLote = parseInt((info.lote.split('-').pop() || '').replace(/\D/g, ''), 10);
  var numContrato = parseInt(c.interior || c.numero, 10);
  var condContrato = c.condominio || c.cluster;
  var okLote = numLote === numContrato && norm_(condContrato) === norm_(info.condominio) && (!c.folioProyecto || c.folioProyecto === info.proyecto);
  add(okLote ? 'ok' : 'error', 'Lote', 'Contrato: ' + (c.folioProyecto || '?') + ' ' + condContrato + ' No./Int. ' + (c.interior || c.numero) +
      ' / registro: ' + info.lote + ' (' + info.condominio + ')');
  var nc = norm_(c.propietario).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String);
  var nr = norm_(info.cliente).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String);
  var iguales = nc.join(' ') === nr.join(' ');
  var corto = nc.length <= nr.length ? nc : nr, largo = nc.length <= nr.length ? nr : nc;
  var contenido = corto.length > 0 && corto.every(function (w) { return largo.indexOf(w) >= 0; });
  add(iguales ? 'ok' : (contenido ? 'warn' : 'error'), 'Propietario', 'Contrato: ' + c.propietario + ' / registro: ' + info.cliente);

  // --- identificacion y CURP del clausulado (motivos de rechazo frecuentes: falta, invertidos, minusculas)
  var tipoId = c.idTipo || 'INE', esIne = /^INE$|ELECTORAL|CREDENCIAL/i.test(tipoId);
  if (c.curp === null && c.ineNumero === null)
    add('info', 'CURP / identificacion', 'Este formato de contrato no trae el parrafo "se identifica con ... con CURP" (p. ej. contratos de Peninsula/CIB o persona moral). Revisar la INE a mano.');
  else if (c.curp !== undefined) {
    var curp = c.curp || '', ineN = c.ineNumero || '';
    var pareceCurp = function (v) { return /^[A-Z]{4}\d{6}/i.test(v); };
    if (pareceCurp(ineN) && curp && !pareceCurp(curp)) add('error', 'CURP / INE', 'CURP e ' + tipoId + ' INVERTIDOS en el clausulado (' + tipoId + ': ' + ineN + ', CURP: ' + curp + ').');
    else {
      if (!curp) add('error', 'CURP', 'No viene la CURP en el clausulado del contrato.');
      else if (/^X+$/i.test(curp) && !esIne) add('warn', 'CURP', 'Extranjero sin CURP (' + curp + '): se identifica con ' + tipoId + '. Verificar el documento migratorio en el expediente.');
      else if (curp !== curp.toUpperCase()) add('error', 'CURP', curp + ' viene en minusculas: debe ir en MAYUSCULAS.');
      else if (!RE_CURP_.test(curp)) add('error', 'CURP', curp + ' no tiene formato de CURP (18 caracteres).');
      else if (!curpDigitoOk_(curp)) add('error', 'CURP', curp + ': el digito verificador no cuadra (CURP mal capturada).');
      else {
        var ini = curpDesdeNombreCompleto_(c.propietario);
        add(curpInicialesOk_(curp, ini) ? 'ok' : 'warn', 'CURP', curp + (curpInicialesOk_(curp, ini) ? ' (coincide con ' + c.propietario + ')' :
            ': las iniciales ' + curp.slice(0, 4) + ' no corresponden a ' + c.propietario + ' (se esperaba ' + ini + '; revisar, puede ser nombre compuesto)'));
      }
      var etq = esIne ? 'INE (clausulado)' : 'Identificacion (clausulado)';
      if (!ineN) add('error', etq, 'No viene el numero de ' + tipoId + ' en el clausulado del contrato.');
      else if (pareceCurp(ineN)) add('error', etq, 'En el lugar del numero de ' + tipoId + ' viene una CURP: ' + ineN + '.');
      else add(esIne ? 'ok' : 'warn', etq, esIne ? 'Numero ' + ineN + ' (se compara contra la INE del expediente)' :
               'Se identifica con ' + tipoId + ' numero ' + ineN + ' (extranjero): verificar ese documento en el expediente.');
    }
  }

  // --- plan de ventas (se busca primero: da el % de enganche si el contrato no lo trae)
  var plan = null, planPorNombre = false;
  if (c.planMes && c.plazo !== null) {
    plan = buscarPlan_(planes, c.planMes, info.proyecto, c.plazo);
    if (!plan && c.planClave) {   // p. ej. CHAAGS no viene en el PDF, pero su plan dice HAGUASCALIENTES -> AGUASCALIENTES
      var clave = norm_(c.planClave).replace(/[^A-Z]/g, '');
      plan = planes.filter(function (p) { var g = norm_(p.grupo).replace(/BUEN FIN|[^A-Z]/g, ''); return p.mes === c.planMes && p.plazo === c.plazo && g && clave.indexOf(g) >= 0; })[0] || null;
      planPorNombre = !!plan;
    }
  }

  // --- fechas
  if (!c.fecha) add('error', 'Fecha de contrato', 'No se pudo leer la fecha del contrato.');
  else {
    add('ok', 'Fecha de contrato', fechaTxt_(c.fecha));
    var mesContrato = c.fecha.getFullYear() + '-' + dos_(c.fecha.getMonth() + 1);
    if (c.planMes) add(c.planMes === mesContrato ? 'ok' : 'warn', 'Plan del mes',
      'Plan ' + c.plan + (c.planMes === mesContrato ? '' : ' es de ' + c.planMes + ' pero el contrato es de ' + mesContrato + ' (revisar vigencia/autorizacion)'));
    if (c.plazo === 0) add('ok', 'Primer pago', 'Contado: no lleva mensualidades ni fecha de primer pago');
    else if (c.primerPago) {
      var esp = primerPagoEsperado_(c.fecha);
      var okPP = dia_(esp.fecha) === dia_(c.primerPago);
      add(okPP ? 'ok' : (esp.confirmada ? 'error' : 'warn'), 'Primer pago',
          'Contrato ' + fechaTxt_(c.primerPago) + ' / esperado ' + fechaTxt_(esp.fecha) + (esp.confirmada ? '' : ' (regla del 1 al 15 por confirmar)'));
    } else add('warn', 'Primer pago', 'No se pudo leer la fecha de primer pago.');
    var dias = diasEntre_(c.fecha, hoy);
    var quien = dias > REGLAS.DIAS_DIRECTOR ? 'DIRECTOR GENERAL' : dias > REGLAS.DIAS_SUBDIRECTOR ? 'SUBDIRECTOR' : dias > REGLAS.DIAS_GERENTE ? 'GERENTE' : '';
    add(quien ? 'warn' : 'ok', 'Antiguedad', dias + ' dias desde el contrato' + (quien ? ': requiere autorizacion por tiempo del ' + quien + ' (verificar en expediente)' : ''));
  }

  // --- montos
  var neto = null, engPct = c.engPct;
  if (engPct === null && c.plazo === 0) engPct = 0;
  if (engPct === null && plan) {
    engPct = plan.eng;
    add('warn', 'Enganche %', 'El contrato no trae "Porcentaje de enganche"; se uso el del plan (' + plan.eng + '%) para calcular.');
  }
  if (c.precio && engPct !== null) {
    var factor = c.descTotal.reduce(function (a, d) { return a * (1 - d / 100); }, 1);
    var base = c.precio * factor;
    var engBruto = base * engPct / 100;
    neto = redondea2_(base - engBruto * c.descEnganche / 100);
    add(Math.abs(neto - c.precioNeto) <= REGLAS.TOLERANCIA_PESOS ? 'ok' : 'error', 'Precio neto',
        'Contrato ' + pesos_(c.precioNeto) + ' / calculado ' + pesos_(neto) + ' (precio ' + pesos_(c.precio) + (c.descTotal.length ? ', desc. ' +
        c.descTotal.join('% + ') + '%' : '') + (c.descEnganche ? ', ' + c.descEnganche + '% al enganche' : '') + ')');
    if (c.descuentos !== null) add(Math.abs(c.precio - c.precioNeto - c.descuentos) <= REGLAS.TOLERANCIA_PESOS ? 'ok' : 'error', 'Descuentos ($)',
        'Contrato ' + pesos_(c.descuentos) + ' / precio - neto = ' + pesos_(c.precio - c.precioNeto));
    if (c.plazo === 0) {
      if (c.enganche !== null) add(c.enganche === 0 ? 'ok' : 'error', 'Enganche', 'Contado: enganche ' + pesos_(c.enganche) + (c.enganche === 0 ? '' : ' (deberia ser $0.00)'));
    } else if (c.enganche !== null && c.plazo && c.precioNeto) {
      // el sistema trunca la mensualidad a pesos y el enganche absorbe la diferencia
      var engAprox = engBruto * (1 - c.descEnganche / 100);
      var mensEsp = Math.floor((c.precioNeto - engAprox) / c.plazo);
      var engEsp = c.precioNeto - mensEsp * c.plazo;
      add(Math.abs(engEsp - c.enganche) <= REGLAS.TOLERANCIA_PESOS ? 'ok' : (Math.abs(engEsp - c.enganche) <= REGLAS.TOLERANCIA_ENGANCHE ? 'warn' : 'error'), 'Enganche',
          'Contrato ' + pesos_(c.enganche) + ' / calculado ' + pesos_(engEsp) + ' (' + engPct + '% = ' + pesos_(engAprox) + ' + ajuste por mensualidad cerrada a ' + pesos_(mensEsp) + ')');
    }
  } else add('error', 'Montos', 'No se pudieron leer precio / porcentaje de enganche del contrato.');
  if (c.plazo && c.precioNeto && c.enganche !== null && c.mensualidad) {
    var mens = (c.precioNeto - c.enganche) / c.plazo;
    add(Math.abs(mens - c.mensualidad) <= REGLAS.TOLERANCIA_PESOS ? 'ok' : 'error', 'Mensualidad',
        'Contrato ' + pesos_(c.mensualidad) + ' / (neto - enganche) / ' + c.plazo + ' = ' + pesos_(mens));
  }

  // --- contra el plan de ventas
  var extras = c.descTotal.slice();
  if (!planes.length) add('warn', 'Plan de ventas', 'No hay planes cargados (OOAM > Cargar planes de ventas).');
  else if (!plan) add('warn', 'Plan de ventas', 'No hay plan cargado para ' + (c.planMes || '?') + ' / ' + info.proyecto + ' / ' + (c.plazo === 0 ? 'CONTADO' : c.plazo + ' MSI') + '. Carga el PDF de ese mes.');
  else {
    if (planPorNombre) add('warn', 'Plan de ventas', info.proyecto + ' no aparece en el PDF de planes; se uso ' + plan.grupo + ' por el nombre del plan (' + c.planClave + '). Confirmar.');
    add(Math.abs(plan.lista - c.precio) <= REGLAS.TOLERANCIA_PESOS ? 'ok' : 'error', 'Precio de lista',
        'Contrato ' + pesos_(c.precio) + ' / plan ' + plan.grupo + ' ' + plan.mes + ' ' + pesos_(plan.lista));
    if (c.engPct !== null) add(plan.eng === c.engPct ? 'ok' : 'error', 'Enganche %', 'Contrato ' + c.engPct + '% / plan ' + plan.eng + '%');
    (plan.descs || (plan.desc ? [plan.desc] : [])).forEach(function (d) {
      var i = extras.indexOf(d);
      add(i >= 0 ? 'ok' : 'error', 'Descuento del plan', d + '% del plan ' + (c.plazo ? 'a ' + c.plazo + ' MSI ' : 'de contado ') + (i >= 0 ? 'aplicado' : 'NO aparece en el contrato'));
      if (i >= 0) extras.splice(i, 1);
    });
  }
  // sin plan cargado no se sabe cual es el descuento del plan: se asume el primero (asi vienen los contratos)
  if (!plan && extras.length > 1) extras = extras.slice(1);
  // descuentos adicionales: necesitan flyer o autorizacion
  if (extras.length || c.descEnganche) {
    var det = [];
    if (extras.length) det.push('descuento extra ' + extras.join('% + ') + '%');
    if (c.descEnganche) det.push(c.descEnganche + '% al enganche');
    var vig = c.promocion.match(/(\d{2})-(\d{2})-(\d{2})\s+AL\s+(\d{2})-(\d{2})-(\d{2})/i);
    var txtVig = '';
    if (vig && c.fecha) {
      var ini = new Date(2000 + +vig[3], +vig[2] - 1, +vig[1]), fin = new Date(2000 + +vig[6], +vig[5] - 1, +vig[4]);
      var dentro = dia_(c.fecha) >= dia_(ini) && dia_(c.fecha) <= dia_(fin);
      txtVig = ' Promocion vigente del ' + fechaTxt_(ini) + ' al ' + fechaTxt_(fin) + ': contrato ' + (dentro ? 'DENTRO' : 'FUERA') + ' de vigencia.';
      if (!dentro) add('error', 'Vigencia promocion', 'El contrato (' + fechaTxt_(c.fecha) + ') esta fuera de la vigencia de la promocion.');
    }
    add('warn', 'Descuentos adicionales', det.join(' y ') + ': requiere flyer o autorizacion en el expediente' +
        (c.descEnganche ? ' (flyer del evento con la misma fecha del contrato)' : '') + '.' + txtVig + (c.promocion ? ' Promocion: ' + c.promocion : ''));
  }

  var errores = checks.filter(function (k) { return k.estado === 'error'; });
  var manual = ['INE vigente y a nombre del propietario',
                'Ticket / comprobante de enganche: monto, fecha y referencia coinciden con el contrato',
                'Contrato y pagare firmados'];
  if (extras.length || c.descEnganche) manual.push('Flyer o autorizacion de los descuentos adicionales');
  if (checks.some(function (k) { return k.titulo === 'Antiguedad' && k.estado === 'warn'; })) manual.push('Autorizacion por tiempo (antiguedad)');
  if (/\bXAXX010101000\b/.test(c.rfc || '') === false && c.rfc) manual.push('Constancia de situacion fiscal (trae RFC)');
  return {
    checks: checks,
    sugerido: { fechaContrato: c.fecha ? fechaTxt_(c.fecha) : '', precioNeto: c.precioNeto },
    motivo: errores.map(function (k) { return k.titulo.toUpperCase() + ': ' + k.detalle; }).join('; '),
    manual: manual,
    extras: extras
  };
}

/**
 * Revisa el EXPEDIENTE (INE, ticket, comprobantes, flyer, autorizacion) a partir del texto de
 * cada pagina: texto del PDF cuando lo trae, o OCR (Tesseract) hecho en el navegador.
 * Una pagina puede traer varios documentos (ej. INE + flyer + autorizacion escaneados juntos):
 * el texto se divide en SEGMENTOS donde empieza cada documento y cada revision usa su segmento.
 * Como el OCR puede leer mal, estas revisiones solo dan 'ok' o 'warn' (nunca rechazo automatico).
 * @param paginas [{texto, fuente: 'pdf'|'ocr'}]
 */
var TIPOS_DOC = [
  // el OCR deforma textos: "NSTITONACONACELECTORAL", "ONDMEX...", "TICMET", "CIUDADMADERA o. SUCURSA"
  { tipo: 'INE', re: /INSTITUTO NACIONAL ELECTORAL|NACIONAL\s?ELECTORAL|NACONACELECTORAL|CREDENCIAL PARA VOTAR|CLAVE\s?DE\s?ELECTOR|\bSEXO\s?[HM]\b|\wDMEX\d|IDMEX|<<\d{13}/g },
  { tipo: 'IDEXT', re: /PASSPORT|PASAPORTE|P<[A-Z]{3}[A-Z]+<|RESIDENTE PERMANENTE|RESIDENCIA PERMANENTE|TARJETA DE RESIDENTE|INSTITUTO NACIONAL DE MIGRACION|UNITED STATES OF AMERICA|OF THE UNITED STATES/g },
  { tipo: 'TICKET', re: /(?:^|[^A-Z@])CIUDADMADERAS\.COM|LIQUIDACION DE\s*ENGANCHE|TIC[KM]ET\s*N[°'O]?\W|CIUDAD\s?MADERAS?[\W0O]{0,12}SUCURSA|EXPEDIDO EN/g },
  { tipo: 'BANCO', re: /COMPROBANTE DE (PAGO|TRANSFERENCIA|OPERACION|LA OPERACION)|RETIRO\/COMPRA|SE REALIZO LA SIGUIENTE OPERACION|LA TRANSACCION SE HA REALIZADO|TRANSFERENCIA A OTROS BANCOS|PAYMENT SENT|PAYMENT DETAILS|ZELLE|MULTIPAGOS|PAGOS\.BB\.COM|CONCEPTO\W{0,3}(ENGANCHE|APARTADO) OOAM|DEPOSITO EN EFECTIVO|PAGO EN LINEA|TRANSFERENCIA (INTERBANCARIA|SPEI|EXITOSA)|\bSPEI\b|BANAMEX|BBVA|BANORTE|SANTANDER|HSBC|BANBAJIO|BANCO DEL BAJIO|SCOTIABANK|BANCOPPEL|BANCO AZTECA|INBURSA/g },
  { tipo: 'FLYER', re: /TE INVITA|INVITA AL EVENTO|AL EVENTO|\d{1,2}:\d{2}\s*AM\s?A\s?\d{1,2}:\d{2}\s*PM/g },
  { tipo: 'AUT', re: /SOLICITUD DE AUTORIZACION|AUTORIZACION PARA|AUTORIZ\w*\s+POR\s+TIEMPO|AUTORIZACION PARA (PODER )?OTORGAR|SE AUTORIZA|SOLICITO (DE )?TU (VALIOSA )?AUTORIZACION|ME APOYAS AUTORIZANDO|AUTORIZADO|AUTORIZO\b/g },
  { tipo: 'CONTRATO', re: /PLAN CONTRATADO|PRECIO NETO|FECHA DE PRIMER PAGO|DATOS DEL USUARIO/g }
];
var SEDES_SIN_CONTRATO_ANEXO = ['CDMX'];   // CDMX solo sube el contrato digital del sistema

/** Busca en el contrato anexo (escaneado) los datos clave del contrato del sistema. */
function compararContratoAnexo_(u, c) {
  var montos = {};
  (u.match(/\d[\d,.\s]*\d/g) || []).forEach(function (tk) { montos[tk.replace(/\D/g, '')] = true; });
  function hayMonto(v) {   // el OCR a veces lee el signo $ como 5, 8 o S
    if (v === null || v === undefined) return true;
    var k = String(Math.round(v * 100));
    return !!(montos[k] || montos['5' + k] || montos['8' + k]);
  }
  function hayFecha(d) {
    if (!d) return true;
    var dd = dos_(d.getDate()), mm = dos_(d.getMonth() + 1), a = String(d.getFullYear());
    return new RegExp(a + '\\W?' + mm + '\\W?' + dd + '|' + dd + '\\W?' + mm + '\\W?(' + a + '|' + a.slice(2) + ')\\b|\\b' + d.getDate() +
                      '\\s*DE\\s*' + MESES_ES[d.getMonth()]).test(u);
  }
  var campos = [
    ['referencia', !c.referencia || u.replace(/\s+/g, '').indexOf(c.referencia) >= 0],
    ['propietario', palabrasNombre_(c.propietario).every(function (w) { return u.indexOf(w) >= 0; })],
    ['fecha de contrato', hayFecha(c.fecha)],
    ['plan', !c.plan || u.replace(/\s+/g, '').indexOf(norm_(c.plan).replace(/\s+/g, '')) >= 0 || !c.plazo || new RegExp('\\b' + c.plazo + '\\s*MSI').test(u)],
    ['precio', hayMonto(c.precio)],
    ['precio neto', hayMonto(c.precioNeto)],
    ['enganche', hayMonto(c.enganche)],
    ['mensualidad', hayMonto(c.mensualidad)],
    ['fecha de primer pago', hayFecha(c.primerPago)]
  ];
  return { ok: campos.filter(function (x) { return x[1]; }).map(function (x) { return x[0]; }),
           faltan: campos.filter(function (x) { return !x[1]; }).map(function (x) { return x[0]; }) };
}
// ---------- Folios del contrato
// El contrato del sistema trae el FOLIO arriba (pags. 1 y 2, p.ej. "FOLIO: CPPYUC 3831") y un codigo de 24
// caracteres al margen de cada hoja (p.ej. 6b008b0a287bcc2fa6092f97). La ultima hoja (constancia de firma) no lo trae.
var RE_CODIGO_MARGEN_ = /\b(?=[0-9a-f]*[a-f])(?=[0-9a-f]*\d)[0-9a-f]{24}\b/gi;
function foliosDeTexto_(t) {
  var out = [], re = /FOLIO:\s*([A-Z]{4,8})\s+(\d+)/gi, x;
  while ((x = re.exec(t))) out.push(x[1].toUpperCase() + ' ' + x[2]);
  return out;
}
function codigosMargen_(t) { return (String(t).match(RE_CODIGO_MARGEN_) || []).map(function (s) { return s.toLowerCase(); }); }
function unicos_(a) { return a.filter(function (v, i) { return a.indexOf(v) === i; }); }

/** Revisa que todas las hojas del contrato del sistema traigan el mismo folio y el mismo codigo al margen. */
function revisarFoliosContrato_(paginas, c) {
  var checks = [];
  function add(estado, titulo, detalle) { checks.push({ estado: estado, titulo: titulo, detalle: detalle }); }
  var folios = [], codigos = [], sinCodigo = [];
  paginas.forEach(function (t, i) {
    var f = foliosDeTexto_(t), k = codigosMargen_(t);
    folios = folios.concat(f); codigos = codigos.concat(k);
    var constancia = /[0-9a-f]{40,}/i.test(t) || /HUELLA DIGITAL|FECHA DE FIRMA|CONSTANCIA/i.test(t);
    if (!k.length && !constancia && String(t).replace(/\s/g, '').length > 300) sinCodigo.push(i + 1);
  });
  var uf = unicos_(folios), uk = unicos_(codigos);
  if (!uf.length) add('error', 'Folio', 'El contrato no trae FOLIO.');
  else add(uf.length === 1 ? 'ok' : 'error', 'Folio', uf.length === 1 ? uf[0] + (folios.length > 1 ? ' (igual en las ' + folios.length + ' veces que aparece)' : '') :
           'El contrato trae folios distintos: ' + uf.join(' / ') + '. Hojas de otro contrato mezcladas.');
  if (!uk.length) add('warn', 'Codigo al margen', 'No encontre el codigo al margen en ninguna hoja. Revisar a mano.');
  else if (uk.length > 1) add('error', 'Codigo al margen', 'Las hojas traen codigos distintos: ' + uk.join(' / ') + '. Hojas de otro contrato (o de otra version) mezcladas.');
  else add(sinCodigo.length ? 'warn' : 'ok', 'Codigo al margen', uk[0] + (sinCodigo.length ? ' (pags. ' + sinCodigo.join(', ') + ' sin codigo: revisar a mano)' :
           (codigos.length > 1 ? ' (igual en las ' + codigos.length + ' hojas)' : '')));
  c.folio = uf.length === 1 ? uf[0] : c.folio;
  c.codigoMargen = uk.length === 1 ? uk[0] : '';
  return checks;
}

/** Folio y codigo al margen del contrato anexo en el expediente vs los del contrato del sistema. */
function compararFoliosAnexo_(segsContrato, c) {
  var res = [];
  var texto = segsContrato.map(function (s) { return s.u; }).join('\n');
  var esPdf = segsContrato.some(function (s) { return s.fuente !== 'ocr'; });   // texto real del PDF (no OCR): confiable
  var ns = unicos_(segsContrato.map(function (s) { return s.n; })), pags = (ns.length > 1 ? 's. ' : '. ') + ns.join(', ');
  [['Folio', c.folio, foliosDeTexto_(texto), 1], ['Codigo al margen', c.codigoMargen, codigosMargen_(texto), 3]].forEach(function (d) {
    var titulo = d[0] + ' (contrato anexo)', esperado = d[1], vistos = unicos_(d[2]);
    if (!esperado) return;
    var exacto = vistos.indexOf(d[0] === 'Folio' ? esperado : esperado.toLowerCase()) >= 0;
    var otros = vistos.filter(function (v) { return v !== (d[0] === 'Folio' ? esperado : esperado.toLowerCase()); });
    if (otros.length && !exacto) res.push({ estado: esPdf ? 'error' : 'warn', titulo: titulo, detalle: 'Pag' + pags + ': el anexo trae ' + otros.join(' / ') +
        ' y el contrato del sistema ' + esperado + '. Es otro contrato u otra version.' });
    else if (otros.length) res.push({ estado: esPdf ? 'error' : 'warn', titulo: titulo, detalle: 'Pag' + pags + ': el anexo mezcla hojas: ' + vistos.join(' / ') +
        ' (sistema: ' + esperado + ').' });
    else if (exacto || contieneOcr_(texto, esperado, d[3])) res.push({ estado: 'ok', titulo: titulo, detalle: 'Pag' + pags + ': ' + esperado + ' (igual al del sistema)' });
    else res.push({ estado: 'warn', titulo: titulo, detalle: 'Pag' + pags + ': no pude leer el ' + d[0].toLowerCase() + ' en el anexo. Comparar a mano: debe ser ' + esperado + '.' });
  });
  return res;
}

var DIAS_SEMANA = '(LUNES|MARTES|MIERCOLES|JUEVES|VIERNES|SABADO|DOMINGO)';

function segmentarExpediente_(paginas) {
  var segs = [];
  paginas.forEach(function (p, i) {
    var u = norm_(p.texto);
    // paginas del contrato (caratula, clausulado, pagare): todo es CONTRATO aunque mencione bancos o autorizaciones
    if ((/SOLICITUD DE CONTRATO|PLAN CONTRATADO|C\s?L\s?A\s?U\s?S\s?U\s?L\s?A\s?S|DECLARACIONES|PAGARE|EL OPERADOR|EL USUARIO/.test(u) && u.replace(/\s/g, '').length > 1200) ||
        (/HUELLA DIGITAL/.test(u) && /FECHA DE FIRMA/.test(u))) {
      segs.push({ n: i + 1, tipo: 'CONTRATO', u: u, fuente: p.fuente }); return;
    }
    var marcas = [];
    TIPOS_DOC.forEach(function (td) {
      var re = new RegExp(td.re.source, 'g'), x;
      while ((x = re.exec(u))) marcas.push({ pos: x.index, tipo: td.tipo });
    });
    marcas.sort(function (a, b) { return a.pos - b.pos; });
    var limpias = [];                              // une marcas seguidas del mismo tipo
    marcas.forEach(function (m) { if (!limpias.length || limpias[limpias.length - 1].tipo !== m.tipo) limpias.push(m); });
    if (!limpias.length) { segs.push({ n: i + 1, tipo: 'OTRO', u: u }); return; }
    limpias.forEach(function (m, k) {
      var ini = k === 0 ? 0 : m.pos, fin = k + 1 < limpias.length ? limpias[k + 1].pos : u.length;
      segs.push({ n: i + 1, tipo: m.tipo, u: u.substring(ini, fin) });
    });
  });
  return segs;
}

function analizarExpediente(paginas, c, info, hoy, extrasContrato) {
  var checks = [], manual = [];
  function add(estado, titulo, detalle) { checks.push({ estado: estado, titulo: titulo, detalle: detalle }); }
  var segs = segmentarExpediente_(paginas);
  function de(tipo) { return segs.filter(function (s) { return s.tipo === tipo; }); }
  function junta(lista) { return lista.length ? { n: lista.map(function (s) { return s.n; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', '), u: lista.map(function (s) { return s.u; }).join('\n') } : null; }
  var enganche = c.plazo === 0 ? c.precioNeto : c.enganche;   // de contado se paga todo el precio neto
  var anio = c.fecha ? c.fecha.getFullYear() : hoy.getFullYear();

  // ---------- INE (zona de lectura mecanica del reverso: es lo que el OCR lee mejor)
  var ine = junta(de('INE'));
  var esExtranjero = c.idTipo && !/^INE$|ELECTORAL|CREDENCIAL/i.test(c.idTipo);
  if (esExtranjero) {
    var idx = junta(de('IDEXT'));
    if (!idx) add('warn', 'Identificacion', 'El contrato dice ' + c.idTipo + ' y no se encontro pasaporte/residencia en el expediente. Revisar a mano.');
    else {
      var apell = palabrasNombre_(c.propietario).slice(-2), plIdx = idx.u.replace(/[^A-Z]/g, '');
      var vistos = apell.filter(function (w) { return plIdx.indexOf(w) >= 0; });
      add(vistos.length ? 'ok' : 'warn', 'Identificacion', 'Pag. ' + idx.n + ': documento de extranjero (' + c.idTipo + ')' +
          (vistos.length ? ', aparece ' + vistos.join(' ') : ', no se pudo leer el nombre') + '. Verificar vigencia a mano.');
    }
  }
  if (!ine && !esExtranjero) add('warn', 'INE', 'No se encontro la INE en el expediente (o no se pudo leer). Revisar a mano.');
  else if (ine) {
    var lineas = ine.u.split('\n').map(function (l) { return l.replace(/\s+/g, ''); });
    var mrzNombre = lineas.map(function (l) { return /\d/.test(l.split('<<')[0]) ? '' : (l.match(/([A-Z]{2,}(?:<[A-Z]+)*<<[A-Z]{2,}(?:<[A-Z]+)*)/) || [])[1]; }).filter(Boolean)[0];
    var mrzFechas = ine.u.replace(/\s+/g, '').match(/(\d{6})\d[HMF<](\d{6})\dMEX/);
    if (mrzNombre) {
      var partes = mrzNombre.replace(/<+$/, '').split('<<');
      var nombreIne = (partes[1] || '').split('<').concat(partes[0].split('<')).filter(String);
      var prop = norm_(c.propietario).replace(/[^A-Z ]/g, '').split(/\s+/).filter(String);
      var faltan = prop.filter(function (w) { return !nombreIne.some(function (x) { return x === w || (x.length >= 5 && w.indexOf(x) === 0) || (w.length >= 5 && levenshtein_(x, w) <= 1); }); });
      add(faltan.length ? 'warn' : 'ok', 'INE: nombre', 'Pag. ' + ine.n + ': ' + nombreIne.join(' ') + ' / contrato: ' + c.propietario +
          (faltan.length ? ' (no coincide: ' + faltan.join(', ') + '; puede ser error de lectura, revisar)' : ''));
    } else add('warn', 'INE: nombre', 'INE encontrada (pag. ' + ine.n + ') pero no se pudo leer el nombre. Revisar a mano.');
    var vence = null;
    if (mrzFechas) vence = new Date(2000 + +mrzFechas[2].slice(0, 2), +mrzFechas[2].slice(2, 4) - 1, +mrzFechas[2].slice(4, 6));
    else { var vg = ine.u.match(/VIGENCIA\D{0,10}(\d{4})\s*[-–]\s*(\d{4})/); if (vg) vence = new Date(+vg[2], 11, 31); }
    if (vence) add(dia_(vence) >= dia_(hoy) ? 'ok' : 'warn', 'INE: vigencia', (dia_(vence) >= dia_(hoy) ? 'Vigente hasta ' : 'VENCIDA desde ') + fechaTxt_(vence));
    else add('warn', 'INE: vigencia', 'No se pudo leer la vigencia. Revisar a mano.');

    // numero de INE del clausulado vs reverso (IDMEX + CIC + << + identificador de 13 digitos) o clave de elector
    var plano = ine.u.toUpperCase().replace(/\s+/g, '');
    if (c.ineNumero && (!c.idTipo || /^INE$|ELECTORAL|CREDENCIAL/i.test(c.idTipo))) {
      var mrz1 = plano.match(/\wDMEX(\w{9})\w<+(\w{13})/) || plano.match(/<<(\d{13})/) && [null, '', plano.match(/<<(\d{13})/)[1]];
      var nIne = c.ineNumero.toUpperCase();
      var encontrado = contieneOcr_(plano, nIne, 1);
      add(encontrado ? 'ok' : 'warn', 'INE: numero', encontrado ? 'El numero del contrato (' + nIne + ') coincide con la INE (pag. ' + ine.n + ')' :
          'Contrato: ' + nIne + ' / INE: ' + (mrz1 ? mrz1[2] + ' (CIC ' + mrz1[1] + ')' : 'no se pudo leer') + '. Revisar a mano (puede ser error de lectura).');
    }
    // CURP del contrato vs fecha de nacimiento y sexo del reverso de la INE
    var mrz2 = plano.match(/(\d{6})\d([HM<])(\d{6})\dMEX/);
    if (c.curp && RE_CURP_.test(c.curp)) {
      var difs = [];
      var nac = ine.u.match(/NACIMIENTO[^0-9]{0,40}(\d{2})\/(\d{2})\/(\d{4})/);
      if (!mrz2 && nac) mrz2 = [null, nac[3].slice(2) + nac[2] + nac[1], '<'];
      if (contieneOcr_(ine.u, c.curp, 2)) add('ok', 'INE: CURP', 'La CURP del contrato aparece en la INE');
      else if (mrz2) {
        if (mrz2[1] !== c.curp.slice(4, 10)) difs.push('nacimiento INE ' + mrz2[1].slice(4) + '/' + mrz2[1].slice(2, 4) + '/' + mrz2[1].slice(0, 2) +
            ' vs CURP ' + c.curp.slice(8, 10) + '/' + c.curp.slice(6, 8) + '/' + c.curp.slice(4, 6));
        if (mrz2[2] !== '<' && mrz2[2] !== c.curp.charAt(10)) difs.push('sexo INE ' + mrz2[2] + ' vs CURP ' + c.curp.charAt(10));
        if (mrzNombre) {
          var pm = mrzNombre.replace(/<+$/, '').split('<<');
          var iniIne = curpIniciales_(palabrasNombre_(pm[0].replace(/</g, ' ')).slice(0, 2), palabrasNombre_((pm[1] || '').replace(/</g, ' ')));
          if (!curpInicialesOk_(c.curp, iniIne)) difs.push('iniciales CURP ' + c.curp.slice(0, 4) + ' vs nombre INE ' + iniIne);
        }
        add(difs.length ? 'warn' : 'ok', 'INE: CURP', difs.length ? 'La CURP del contrato no cuadra con la INE: ' + difs.join('; ') + '. Revisar.' :
            c.curp + ' cuadra con la INE (nombre, fecha de nacimiento y sexo)');
      } else add('warn', 'INE: CURP', 'No se pudo leer la fecha de nacimiento de la INE para comparar la CURP. Revisar a mano.');
    }
  }

  // ---------- Tickets OOAM (puede haber varios: apartado / complemento / liquidacion de enganche)
  var tks = de('TICKET').map(function (sg) {
    var u = sg.u.replace(/(\d[.,]\d)[CO]\b/g, '$10');                         // "1,000.0C" -> "1,000.00"
    var tot = (u.match(/TOTAL\W{0,3}([$S]?\s*[\d][\d.,]*\d)/) || u.match(/ENGANCHE[^$]{0,40}\$\s*([\d][\d.,]*\d)/) || [])[1] || '';
    var cand = [];
    tot = tot.replace(/[$S\s]/g, '');
    if (tot) {
      cand.push(montoTexto_(tot));
      if (/^[8659]\d/.test(tot)) cand.push(montoTexto_(tot.slice(1)));            // "$3,657" leido como "83,657"
    }
    var tf = u.match(/FECHA\W{0,3}(\d{4})-(\d{2})-(\d{2})/);
    return { n: sg.n, cand: cand.filter(function (x) { return x; }), ref: (u.match(/REFERENCIA\W{0,3}(\d{8,10})/) || [])[1] || '',
             lote: (u.match(/LOTE\W{0,4}([A-Z0-9]{6}-[A-Z0-9]{3,4}-?\s?\w{3})/) || [])[1] || '',
             fecha: tf ? new Date(+tf[1], +tf[2] - 1, +tf[3]) : null, u: u };
  });
  if (!tks.length) add('warn', 'Ticket OOAM', 'No se encontro el ticket de enganche de OOAM. Revisar a mano.');
  else {
    var prob = [];
    var refs = tks.map(function (t) { return t.ref || (t.u.replace(/\s/g, '').indexOf(c.referencia) >= 0 ? c.referencia : ''); });
    var refMal = refs.filter(function (r) { return r && r !== c.referencia && !contieneOcr_(r, c.referencia, 1); });
    if (!refs.some(function (r) { return r === c.referencia || (r && contieneOcr_(r, c.referencia, 1)); })) prob.push('referencia ' + (refs.filter(String)[0] || 'ilegible'));
    else if (refMal.length) prob.push('otra referencia ' + refMal.join(', '));
    var lotes = tks.map(function (t) { return t.lote; }).filter(String);
    if (!lotes.some(function (l) { return norm_(l) === norm_(info.lote) || contieneOcr_(l, info.lote, 2); })) prob.push('lote ' + (lotes[0] || 'ilegible'));
    // monto: un ticket por el total, o varios que sumen el total
    var montoOk = null;
    tks.forEach(function (t) { t.cand.forEach(function (m) { if (Math.abs(m - enganche) <= REGLAS.TOLERANCIA_PESOS) montoOk = [{ t: t, m: m }]; }); });
    if (!montoOk) (function busca(i, suma, sel) {
      if (montoOk) return;
      if (sel.length >= 2 && Math.abs(suma - enganche) <= REGLAS.TOLERANCIA_PESOS) { montoOk = sel.slice(); return; }
      if (i >= tks.length || suma > enganche + 1) return;
      tks[i].cand.forEach(function (m) { if (m < enganche) busca(i + 1, suma + m, sel.concat([{ t: tks[i], m: m }])); });
      busca(i + 1, suma, sel);
    })(0, 0, []);
    if (!montoOk) prob.push('monto: se leyo ' + tks.map(function (t) { return t.cand.length ? pesos_(t.cand[t.cand.length - 1]) : 'ilegible'; }).join(' + ') + ' y el ' + (c.plazo === 0 ? 'precio neto' : 'enganche') + ' es ' + pesos_(enganche));
    var pags = tks.map(function (t) { return t.n; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', ');
    add(prob.length ? 'warn' : 'ok', 'Ticket OOAM', 'Pag. ' + pags + ': ' + (montoOk ? montoOk.map(function (x) { return pesos_(x.m) + (x.t.fecha ? ' (' + fechaTxt_(x.t.fecha) + ')' : ''); }).join(' + ') : '') +
        (prob.length ? '. No coincide o no se leyo: ' + prob.join('; ') + '.' : '. Referencia, lote y monto coinciden con el contrato.'));
  }

  // ---------- Comprobantes bancarios del enganche (un segmento BANCO = un comprobante; puede ir en varios pagos)
  var comp = de('BANCO').map(function (sg) {
    var montos = [], re = /\$\s*([\d][\d.,]*)/g, x;
    while ((x = re.exec(sg.u))) { var mm = montoTexto_(x[1]); if (mm !== null && mm > 0 && montos.indexOf(mm) < 0) montos.push(mm); }
    var imp = sg.u.match(/(?:IMPORTE|MONTO)\W{0,3}\$?\s*([\d][\d.,]*)/);
    if (imp && montoTexto_(imp[1])) montos.unshift(montoTexto_(imp[1]));
    return { n: sg.n, montos: montos.slice(0, 6), fecha: fechaLibre_(sg.u), ref: sg.u.replace(/\s/g, '').indexOf(c.referencia) >= 0,
             banco: (sg.u.match(/BANAMEX|BBVA|BANORTE|SANTANDER|HSBC|BANBAJIO|BAJIO|BANREGIO|SCOTIABANK|INBURSA|AZTECA|BANCOPPEL|MULTIPAGOS|SPEI/) || ['Comprobante'])[0] };
  });
  var pagos = [];
  comp.forEach(function (g) { if (g.montos.some(function (m) { return Math.abs(m - enganche) <= REGLAS.TOLERANCIA_PESOS; })) pagos.push(g); });
  var parciales = null;
  if (!pagos.length && enganche) {   // apartado + liquidacion: combinaciones de 2 o 3 comprobantes que sumen el enganche
    (function busca(i, suma, sel) {
      if (parciales) return;
      if (sel.length >= 2 && Math.abs(suma - enganche) <= REGLAS.TOLERANCIA_PESOS) { parciales = sel.slice(); return; }
      if (i >= comp.length || sel.length >= 3 || suma > enganche + 1) return;
      comp[i].montos.forEach(function (m) { if (m < enganche) busca(i + 1, suma + m, sel.concat([{ g: comp[i], m: m }])); });
      busca(i + 1, suma, sel);
    })(0, 0, []);
  }
  if (parciales) add('ok', 'Pago del enganche', 'En ' + parciales.length + ' pagos que suman ' + pesos_(enganche) + ': ' + parciales.map(function (p) {
    return pesos_(p.m) + ' (pag. ' + p.g.n + ', ' + (p.g.fecha ? fechaTxt_(p.g.fecha) : 'fecha ilegible') + ')'; }).join(' + ') + '.');
  else if (!pagos.length) add('warn', 'Comprobante de pago', 'No se encontro comprobante bancario por ' + pesos_(enganche) +
      (comp.length ? ' (se leyeron ' + comp.length + ' comprobantes: ' + comp.map(function (g) { return 'pag. ' + g.n + ' ' + (g.montos.length ? g.montos.map(pesos_).join('/') : 'sin monto legible'); }).join('; ') + ')' : '') + '. Revisar a mano.');
  pagos.forEach(function (g) {
    var igual = g.fecha && c.fecha && dia_(g.fecha) === dia_(c.fecha);
    add(igual ? 'ok' : 'warn', 'Pago ' + g.banco, 'Pag. ' + g.n + ': ' + pesos_(enganche) + ', ' + (g.fecha ? fechaTxt_(g.fecha) : 'fecha ilegible') +
        (igual ? ' (misma fecha del contrato)' : g.fecha ? ' -> fecha distinta al contrato (' + fechaTxt_(c.fecha) + ')' : '') +
        (g.ref ? ', trae la referencia ' + c.referencia : ''));
  });
  if (pagos.length > 1) add('warn', 'Pagos duplicados', pagos.length + ' comprobantes por el mismo monto (' + pesos_(enganche) + '): ' +
      pagos.map(function (g) { return 'pag. ' + g.n + ' (' + (g.fecha ? fechaTxt_(g.fecha) : '?') + ')'; }).join(', ') + '. Posible doble cobro: avisar a Administracion.');

  // ---------- Autorizaciones (cada segmento AUT por separado: descuento, descuento al enganche, por tiempo, otras)
  var extras = extrasContrato || c.descTotal.filter(function (d, i) { return i > 0; });   // sin plan: el primero suele ser el del plan
  var auts = de('AUT').map(function (sg) {
    var u = sg.u;
    var pct = +((u.match(/DESCUENTO DEL\s*(\d{1,2})\s*%|(\d{1,2})\s*%\s*DE DESCUENTO/) || []).slice(1).filter(Boolean)[0] || 0);
    var ah = u.match(/HASTA EL\s*(\d{1,2})\s*DE\s*([A-Z]+)(?:\s*(?:DE(?:L)?\s*)?(\d{4}))?/);
    var hasta = ah && MESES_ES.indexOf(ah[2]) >= 0 ? new Date(+(ah[3] || anio), MESES_ES.indexOf(ah[2]), +ah[1]) : null;
    var pagina = norm_(paginas[sg.n - 1].texto);   // en chats la frase queda en otro renglon/segmento
    var tipo = /AUTORIZ\w*\s+POR\s+TIEMPO|POR\s+TIEMPO|DIAS\s+DE\s+RETRASO|CON\s+MAS\s+DE\s+\d+\s+DIAS/.test(pagina) && !/DESCUENTO/.test(u) ? 'TIEMPO' : pct && /ENGANCHE/.test(u) ? 'ENGANCHE' : pct ? 'DESC' : 'OTRA';
    return { n: sg.n, tipo: tipo, pct: pct, hasta: hasta, vigente: !!(hasta && c.fecha && dia_(c.fecha) <= dia_(hasta)), u: u };
  });
  var resAut = null, resFlyer = null;
  var autDesc = auts.filter(function (x) { return x.tipo === 'DESC'; });
  if (autDesc.length) {
    var ad = autDesc.filter(function (x) { return extras.indexOf(x.pct) >= 0; })[0] || autDesc[0];
    resAut = { pct: ad.pct, hasta: ad.hasta, vigente: ad.hasta ? ad.vigente : true, pag: ad.n };
    var okPct = extras.indexOf(ad.pct) >= 0;
    add(okPct && (ad.vigente || !ad.hasta) ? 'ok' : 'warn', 'Autorizacion de descuento', 'Pag. ' + ad.n + ': ' + ad.pct + '%' + (ad.hasta ? ' hasta ' + fechaTxt_(ad.hasta) : '') +
        '. ' + (okPct ? 'Cubre el ' + ad.pct + '% del contrato' : 'No coincide con los descuentos extra del contrato (' + (extras.join('%, ') || 'ninguno') + '%)') +
        (ad.hasta ? (ad.vigente ? ', contrato dentro de vigencia.' : ', contrato FUERA de vigencia.') : '.') + ' Verificar firma.');
  } else if (extras.length) add('warn', 'Autorizacion de descuento', 'El contrato trae descuento extra (' + extras.join('%, ') + '%) y no se encontro la autorizacion. Revisar a mano.');
  var autEng = auts.filter(function (x) { return x.tipo === 'ENGANCHE'; })[0] || null;
  if (autEng) add(autEng.pct === c.descEnganche ? 'ok' : 'warn', 'Autorizacion descuento al enganche', 'Pag. ' + autEng.n + ': ' + autEng.pct + '% al enganche' +
      (autEng.pct === c.descEnganche ? ' (cubre el del contrato). Verificar firma.' : ' / contrato ' + (c.descEnganche || 0) + '%.'));
  var autTiempo = auts.filter(function (x) { return x.tipo === 'TIEMPO'; })[0] || null;
  if (autTiempo) add('ok', 'Autorizacion por tiempo', 'Pag. ' + autTiempo.n + ': se encontro solicitud/autorizacion por antiguedad. Verificar quien la autoriza.');
  var autOtras = auts.filter(function (x) { return x.tipo === 'OTRA'; });
  if (autOtras.length) add('info', 'Otras autorizaciones', 'Pags. ' + autOtras.map(function (x) { return x.n; }).join(', ') + ': autorizaciones o chats (p. ej. firma digital, identificacion de extranjero). Revisar.');

  // ---------- Flyer del evento: su fecha (ej. "VIERNES 30 DE OCTUBRE") debe ser la FECHA del contrato
  var flyer = junta(de('FLYER'));
  if (c.descEnganche || flyer) {
    if (!flyer) add('warn', 'Flyer del evento', 'El contrato trae ' + c.descEnganche + '% al enganche y no se encontro el flyer. Revisar a mano.');
    else {
      var fm = flyer.u.match(new RegExp(DIAS_SEMANA + '\\W{0,3}(\\d{1,2})\\s*DE\\s*([A-Z]+)(?:\\s*(?:DE(?:L)?\\s*)?(\\d{4}))?'));
      var fFecha = fm && MESES_ES.indexOf(fm[3]) >= 0 ? new Date(+(fm[4] || anio), MESES_ES.indexOf(fm[3]), +fm[2]) : fechaLibre_(flyer.u, anio);
      resFlyer = { fecha: fFecha, mismaFecha: !!(fFecha && c.fecha && dia_(fFecha) === dia_(c.fecha)), pag: flyer.n };
      if (fFecha) add(c.fecha && dia_(fFecha) === dia_(c.fecha) ? 'ok' : 'warn', 'Flyer del evento', 'Pag. ' + flyer.n + ': evento ' +
          (fm ? fm[1] + ' ' : '') + fechaTxt_(fFecha) + ' / contrato ' + fechaTxt_(c.fecha) +
          (c.fecha && dia_(fFecha) === dia_(c.fecha) ? ' (misma fecha)' : ' -> NO es la fecha del contrato'));
      else add('warn', 'Flyer del evento', 'Flyer encontrado (pag. ' + flyer.n + ') pero no se pudo leer la fecha. Verificar que sea el ' + fechaTxt_(c.fecha) + '.');
    }
  }

  var otras = segs.filter(function (s) { return s.tipo === 'OTRO'; }).map(function (s) { return s.n; });
  if (otras.length) add('info', 'Otras paginas', 'Pags. ' + otras.join(', ') + ' no se identificaron (revisar si traen algo relevante).');

  manual.push('Foto de la INE corresponde al cliente (revision visual)');
  manual.push('Contrato y pagare firmados');
  checks.filter(function (k) { return k.estado === 'warn'; }).forEach(function (k) { manual.push(k.titulo + ': ' + k.detalle); });
  // ---------- Contrato anexo (sedes distintas de CDMX suben tambien el contrato fisico)
  var anexo = junta(de('CONTRATO'));
  var sedeSinAnexo = info && info.sede && SEDES_SIN_CONTRATO_ANEXO.indexOf(norm_(info.sede).trim()) >= 0;
  if (anexo) {
    compararFoliosAnexo_(de('CONTRATO'), c).forEach(function (k) { checks.push(k); if (k.estado === 'warn') manual.push(k.titulo + ': ' + k.detalle); });
    var cmp = compararContratoAnexo_(anexo.u, c);
    add(cmp.faltan.length ? 'warn' : 'ok', 'Contrato anexo vs sistema', 'Pag. ' + anexo.n + ': ' + (cmp.faltan.length ?
        'no se encontro en el anexo (o no coincide): ' + cmp.faltan.join(', ') + '. Comparar a mano contra el contrato del sistema.' +
        (cmp.ok.length ? ' Si coinciden: ' + cmp.ok.join(', ') + '.' : '') :
        'coincide con el contrato del sistema (' + cmp.ok.join(', ') + ')'));
  } else if (info && info.sede && !sedeSinAnexo)
    add('warn', 'Contrato anexo', 'Sede ' + info.sede + ': no se encontro el contrato anexo en el expediente (solo CDMX no lo anexa). Revisar a mano.');

  return { checks: checks, manual: manual, autorizacion: resAut, flyer: resFlyer, autEnganche: autEng && { pct: autEng.pct, pag: autEng.n }, autTiempo: autTiempo && { pag: autTiempo.n } };
}

/**
 * Cruza el punto "Descuentos adicionales" del contrato con lo encontrado en el expediente:
 *  - cada descuento extra al total debe estar cubierto por una autorizacion del mismo % y vigente
 *  - el descuento al enganche (especial de evento) debe tener flyer con la MISMA fecha del contrato
 * Si todo esta cubierto, el punto pasa a 'ok'; si no, queda 'warn' diciendo que falta.
 */
function conciliarDescuentos(checksContrato, extras, c, ex) {
  var ka = checksContrato.filter(function (x) { return x.titulo === 'Antiguedad' && x.estado === 'warn'; })[0];
  if (ka && ex.autTiempo) { ka.estado = 'ok'; ka.detalle += '. Autorizacion por tiempo en el expediente (pag. ' + ex.autTiempo.pag + '): verificar que sea de quien corresponde.'; }
  var k = checksContrato.filter(function (x) { return x.titulo === 'Descuentos adicionales'; })[0];
  if (!k) return;
  var cubierto = [], falta = [];
  (extras || []).forEach(function (pct) {
    var a = ex.autorizacion;
    if (a && a.pct === pct && a.vigente) cubierto.push(pct + '% con autorizacion (pag. ' + a.pag + ', vigente hasta ' + fechaTxt_(a.hasta) + ')');
    else if (a && a.pct === pct) falta.push(pct + '%: la autorizacion (pag. ' + a.pag + ') no cubre la fecha del contrato');
    else falta.push(pct + '%: no se encontro autorizacion de ese porcentaje');
  });
  if (c.descEnganche) {
    var f = ex.flyer;
    if (ex.autEnganche && ex.autEnganche.pct === c.descEnganche) cubierto.push(c.descEnganche + '% al enganche con autorizacion (pag. ' + ex.autEnganche.pag + ')');
    else if (f && f.mismaFecha) cubierto.push(c.descEnganche + '% al enganche con flyer del ' + fechaTxt_(f.fecha) + ' (pag. ' + f.pag + ')');
    else if (f && f.fecha) falta.push(c.descEnganche + '% al enganche: el flyer (pag. ' + f.pag + ') es del ' + fechaTxt_(f.fecha) + ', no del ' + fechaTxt_(c.fecha));
    else if (f) falta.push(c.descEnganche + '% al enganche: no se pudo leer la fecha del flyer (pag. ' + f.pag + ')');
    else falta.push(c.descEnganche + '% al enganche: no se encontro flyer del evento');
  }
  if (!falta.length) {
    k.estado = 'ok';
    k.detalle = 'Justificado en el expediente: ' + cubierto.join('; ') + '.';
  } else {
    k.detalle = 'Falta justificar: ' + falta.join('; ') + '.' + (cubierto.length ? ' Si esta justificado: ' + cubierto.join('; ') + '.' : '');
  }
}

// "4,046.00" / "4,046,00" / "4.046,00" -> 4046
function montoTexto_(s) {
  if (!s) return null;
  s = String(s).replace(/[^\d.,]/g, '');
  var m = s.match(/^(.*?)[.,](\d{2})$/);
  var ent = m ? m[1] : s, dec = m ? m[2] : '00';
  ent = ent.replace(/[.,]/g, '');
  return ent ? Number(ent + '.' + dec) : null;
}

// Busca una fecha en texto libre: 2026-11-14 | 30 Octubre 2026 | Oct 30, 2026 | 30/10/2026 | 30 DE OCTUBRE
function fechaLibre_(t, anioDefault) {
  var u = norm_(t), m;
  if ((m = u.match(/(\d{4})-(\d{2})-(\d{2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  if ((m = u.match(/(\d{1,2})\s*(?:DE\s*)?(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)\s*(?:DE(?:L)?\s*)?(\d{4})?/)) && (m[3] || anioDefault))
    return new Date(+(m[3] || anioDefault), MESES_ES.indexOf(m[2]), +m[1]);
  var cortos = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  if ((m = u.match(/\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\w*\s+(\d{1,2}),?\s+(\d{4})/))) return new Date(+m[3], cortos.indexOf(m[1]), +m[2]);
  if ((m = u.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}

/** Lee los PDF de planes: paginas = [[items de texto de pdf.js], ...] */
function parsePlanes(paginas) {
  var out = [], avisos = [];
  paginas.forEach(function (items, n) {
    // el PDF a veces parte los numeros: "$6, 507.04", "4 0 , 669.00"
    var t = items.join('').replace(/\d[\d ,]*\.\s?\d\s?\d/g, function (x) { return x.replace(/\s+/g, ''); });
    var mm = norm_(t).match(/(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)\s*(\d{4})/);
    if (!mm) {
      if (/MESES SIN INTERESES|PAGO DE CONTADO/.test(t))
        avisos.push('Pagina ' + (n + 1) + ': tiene planes pero no se lee el encabezado (mes y proyectos); NO se cargo. Capturala a mano en PLANES.');
      return;
    }
    var mes = mm[2] + '-' + dos_(MESES_ES.indexOf(mm[1]) + 1);
    var nt = norm_(t);
    var ini = nt.indexOf(mm[0]) + mm[0].length, finEnc = nt.indexOf('PLAN DE PAGOS');
    var enc = t.substring(ini, finEnc > 0 ? finEnc : ini + 120);
    var par = enc.match(/\(([^)]*)\)/);
    var grupo = norm_(enc.split(/[:(]/)[0]).replace(/[^A-Z0-9 ]/g, '').trim();
    var lista = par ? par[1] : enc.substring(enc.indexOf(':') + 1);
    var proyectos = lista.split(/[\s,.;()]+|\bY\b/).map(function (s) { return s.trim(); })
      .filter(function (s) { return /^[A-Z][A-Z0-9]{3,6}$/.test(s) && s !== 'Y'; });
    var lp = t.match(/PAGO DE CONTADO\s*\$\s*([\d,]+\.\d{2})/);
    if (!lp || !proyectos.length) { avisos.push('Pagina ' + (n + 1) + ': no pude leer ' + (!lp ? 'el precio de contado' : 'los proyectos')); return; }
    var listaP = dinero_(lp[1]);
    var tras = t.substring(t.indexOf(lp[0]) + lp[0].length);
    var cont = tras.match(/(\d{1,2})\s*%((?:\s*\+\s*\d{1,2}\s*%)*)\s*\$\s*([\d,]+\.\d{2})\s*\$?\s*([\d,]+\.\d{2})/);
    if (cont) {
      var dc = [+cont[1]].concat((cont[2].match(/\d{1,2}/g) || []).map(Number));
      out.push({ mes: mes, grupo: grupo, proyectos: proyectos, plazo: 0, lista: listaP, desc: dc.length > 1 ? dc.join(' + ') : dc[0], descs: dc, eng: 0, enganche: 0, msi: 0, total: dinero_(cont[4]) });
    }
    leerBloques(t, { mes: mes, grupo: grupo, proyectos: proyectos, lista: listaP }, n);
  });
  function leerBloques(t, g, n) {
    var re = /(\d{2})\s*MESES SIN INTERESES/g, x, pos = [];
    while ((x = re.exec(t))) pos.push({ plazo: +x[1], i: x.index, fin: x.index + x[0].length });
    pos.forEach(function (b, k) {
      var cortes = [t.length, t.indexOf('PAGO DE CONTADO', b.fin)].concat(pos.filter(function (o) { return o.i > b.i; }).map(function (o) { return o.i; }))
        .filter(function (v) { return v > b.fin; });
      var bloque = t.substring(b.fin, Math.min.apply(null, cortes));
      var pct = [], mny = [], y;
      var rp = /(\d{1,2})\s*%/g; while ((y = rp.exec(bloque))) pct.push(+y[1]);
      var rm = /\$?\s*(\d{1,3}(?:,\d{3})*\.\d{2})/g; while ((y = rm.exec(bloque))) mny.push(dinero_(y[1]));
      if (pct.length < 1 || mny.length < 3) { avisos.push('Pagina ' + (n + 1) + ': no pude leer el plan a ' + b.plazo + ' MSI'); return; }
      var ds = pct.slice(1);
      var r = { mes: g.mes, grupo: g.grupo, proyectos: g.proyectos, plazo: b.plazo, lista: g.lista, eng: pct[0], desc: ds.length > 1 ? ds.join(' + ') : (ds[0] || 0), descs: ds,
                enganche: mny[0], msi: mny[1], total: mny[2] };
      if (Math.abs(r.enganche + r.msi * r.plazo - r.total) > 2) avisos.push('Pagina ' + (n + 1) + ' ' + b.plazo + ' MSI: enganche + mensualidades no cuadra con el total, revisar.');
      out.push(r);
    });
  }
  // el pago total debe ser el precio de lista con los descuentos del plan (detecta errores de captura en el PDF)
  out.forEach(function (r) {
    var esp = r.lista * (r.descs || []).reduce(function (a, d) { return a * (1 - d / 100); }, 1);
    if (Math.abs(esp - r.total) > 2) avisos.push(r.grupo + ' ' + (r.plazo ? r.plazo + ' MSI' : 'CONTADO') + ': el pago total ' + pesos_(r.total) +
      ' no corresponde al precio ' + pesos_(r.lista) + ' con ' + r.desc + '% de descuento (' + pesos_(esp) + '). Revisar el PDF.');
  });
  return { planes: out, avisos: avisos };
}

/** Busca inconsistencias. desde = Date o null (todo). */
function revisarCalidad(exp, rech, planes, desde) {
  var problemas = [];
  function add(tipo, hoja, fila, lote, detalle) { problemas.push({ tipo: tipo, hoja: hoja, fila: fila, lote: lote, detalle: detalle }); }
  function enPeriodo(f) { return !desde || (esFecha_(f) && dia_(f) >= dia_(desde)); }

  // sede habitual por gerente (la sede es la oficina de ventas del gerente)
  var cnt = {};
  for (var i = 1; i < exp.length; i++) contar_(cnt, norm_(exp[i][R.GERENTE - 1]), txt_(exp[i][R.SEDE - 1]));
  var sedeHab = masComun_(cnt);
  // ultimo precio de lista por proyecto (de PLANES)
  var listaProy = {};
  planes.filter(function (pl) { return pl.plazo === 0; }).sort(function (a, b) { return a.mes < b.mes ? -1 : 1; })
    .forEach(function (pl) { pl.proyectos.forEach(function (pr) { listaProy[pr] = pl; }); });
  // rechazos por referencia
  var rechRef = {};
  for (i = 1; i < rech.length; i++) {
    var k = normRef_(rech[i][7]);
    if (k) (rechRef[k] = rechRef[k] || []).push({ fila: i + 1, motivo: txt_(rech[i][14]) });
  }
  var porRef = {}, porFechaPrecio = {};
  for (i = 1; i < exp.length; i++) {
    var f = exp[i], fila = i + 1, lote = txt_(f[R.LOTE - 1]);
    if (!lote) continue;
    var ref = normRef_(f[R.REF - 1]), est = norm_(f[R.ESTATUS - 1]), proy = txt_(f[R.PROYECTO - 1]);
    (porRef[ref] = porRef[ref] || []).push({ fila: fila, lote: lote, est: est, f: f });
    if (!enPeriodo(f[R.FECHA_ASIG - 1])) continue;
    var sede = txt_(f[R.SEDE - 1]), ger = norm_(f[R.GERENTE - 1]);
    if (sede && sedeHab[ger] && sede !== sedeHab[ger]) add('Sede distinta', CONFIG.HOJA_EXPEDIENTES, fila, lote, 'El gerente ' + txt_(f[R.GERENTE - 1]) + ' casi siempre es ' + sedeHab[ger] + ', aqui dice "' + sede + '"');
    if (est === 'VALIDADO' && (!esFecha_(f[R.FECHA_CONTRATO - 1]) || typeof f[R.PRECIO - 1] !== 'number'))
      add('Validado incompleto', CONFIG.HOJA_EXPEDIENTES, fila, lote, 'VALIDADO sin ' + (!esFecha_(f[R.FECHA_CONTRATO - 1]) ? 'fecha de contrato' : 'precio neto'));
    if (est === 'RECHAZO') {
      var rr = rechRef[ref] || [];
      if (!rr.length) add('Rechazo sin registrar', CONFIG.HOJA_EXPEDIENTES, fila, lote, 'RECHAZO en EXPEDIENTES pero no esta en RECHAZOS');
      else if (!rr[rr.length - 1].motivo) add('Rechazo sin motivo', CONFIG.HOJA_RECHAZOS, rr[rr.length - 1].fila, lote, 'El ultimo rechazo no tiene MOTIVO DE RECHAZO');
    }
    var pn = f[R.PRECIO - 1];
    if (typeof pn === 'number' && listaProy[proy]) {
      var ratio = pn / listaProy[proy].lista;
      if (ratio < 0.7 || ratio > 1.01) add('Precio fuera de rango', CONFIG.HOJA_EXPEDIENTES, fila, lote,
        'Precio neto ' + pesos_(pn) + ' vs lista ' + pesos_(listaProy[proy].lista) + ' de ' + listaProy[proy].grupo + ' (' + Math.round(ratio * 100) + '%). Posible dato de otro lote o reestructura.');
    }
    if (typeof pn === 'number' && esFecha_(f[R.FECHA_CONTRATO - 1])) {
      var kk = dia_(f[R.FECHA_CONTRATO - 1]) + '|' + pn;
      (porFechaPrecio[kk] = porFechaPrecio[kk] || []).push({ fila: fila, lote: lote, proy: proy, ref: ref });
    }
  }
  // misma fecha de contrato y precio neto en proyectos con DISTINTO precio de lista: casi seguro
  // es un dato copiado de otra fila (ej. CPBQRO-TULO-132 con los datos de CSJQRO-ARUO-060)
  Object.keys(porFechaPrecio).forEach(function (kk) {
    var g = porFechaPrecio[kk];
    g.forEach(function (x) {
      var otros = g.filter(function (o) {
        return o.ref !== x.ref && listaProy[o.proy] && listaProy[x.proy] &&
               Math.abs(listaProy[o.proy].lista - listaProy[x.proy].lista) > REGLAS.TOLERANCIA_PESOS;
      });
      if (otros.length) add('Posible copiado', CONFIG.HOJA_EXPEDIENTES, x.fila, x.lote, 'Misma fecha de contrato y precio neto que ' +
        otros.map(function (o) { return o.lote + ' (fila ' + o.fila + ')'; }).join(', ') + ', aunque sus planes tienen precio de lista distinto');
    });
  });
  // referencia asignada dos veces sin resultado / referencia con lotes distintos
  Object.keys(porRef).forEach(function (ref) {
    var g = porRef[ref];
    var abiertas = g.filter(function (x) { return !x.est || x.est === 'PENDIENTE'; });
    if (abiertas.length > 1 && abiertas.some(function (x) { return enPeriodo(x.f[R.FECHA_ASIG - 1]); }))
      abiertas.forEach(function (x) { add('Asignado dos veces', CONFIG.HOJA_EXPEDIENTES, x.fila, x.lote, 'La referencia ' + ref + ' esta abierta en las filas ' + abiertas.map(function (o) { return o.fila; }).join(', ')); });
    var lotes = {}; g.forEach(function (x) { lotes[x.lote] = true; });
    if (Object.keys(lotes).length > 1 && g.some(function (x) { return enPeriodo(x.f[R.FECHA_ASIG - 1]); }))
      add('Referencia con lotes distintos', CONFIG.HOJA_EXPEDIENTES, g[g.length - 1].fila, g[g.length - 1].lote, 'La referencia ' + ref + ' aparece con: ' + Object.keys(lotes).join(', '));
  });
  // rechazos sin motivo dentro del periodo
  for (i = 1; i < rech.length; i++) {
    if (txt_(rech[i][10]) && !txt_(rech[i][14]) && enPeriodo(rech[i][0]))
      add('Rechazo sin motivo', CONFIG.HOJA_RECHAZOS, i + 1, txt_(rech[i][10]), 'Fila de RECHAZOS sin MOTIVO DE RECHAZO');
  }
  // quitar duplicados exactos y ordenar
  var vistos = {};
  problemas = problemas.filter(function (x) { var k = x.tipo + x.hoja + x.fila; if (vistos[k]) return false; vistos[k] = true; return true; });
  problemas.sort(function (a, b) { return a.tipo < b.tipo ? -1 : a.tipo > b.tipo ? 1 : a.fila - b.fila; });
  return problemas;
}

// ================================================================== VENTANAS (HTML)
var HTML_ESTILO = String.raw`
<style>
 *{box-sizing:border-box}
 body{font-family:Arial,sans-serif;font-size:13px;color:#2b2b2b;margin:0;background:#f6f4f9}
 .cont{padding:14px 16px 80px}
 .titulo{font-size:18px;font-weight:bold;color:#4b1f6f;margin:0 0 2px}
 .sub{color:#666;margin:0 0 12px}
 .paso{background:#fff;border:1px solid #e3dbec;border-radius:10px;padding:12px 14px;margin-bottom:10px}
 .paso h3{margin:0 0 8px;font-size:14px;display:flex;align-items:center;gap:8px;color:#333}
 .num{display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;border-radius:50%;background:#7030a0;color:#fff;font-size:12px;flex:none}
 .paso.hecho .num{background:#1e7d3a}
 .ayuda{color:#777;font-size:12px;margin:0 0 8px}
 .dos{display:flex;gap:10px;flex-wrap:wrap} .dos > *{flex:1;min-width:260px}
 .zona{display:block;border:2px dashed #c9b3dc;border-radius:8px;padding:12px;text-align:center;color:#6b4a86;cursor:pointer;background:#fbf8fe}
 .zona:hover,.zona.sobre{background:#f1e8f8} .zona b{color:#4b1f6f}
 .zona.lleno{border-style:solid;border-color:#9fd3ae;background:#f2faf4;color:#1e6b35}
 input[type=file]{display:none}
 .campo{display:flex;flex-direction:column;gap:3px;font-size:12px;font-weight:bold;color:#555}
 .campo input,.campo select,.campo textarea{padding:7px 8px;border:1px solid #ccc;border-radius:6px;font:inherit;font-weight:normal;color:#222}
 .campo textarea{min-height:64px;resize:vertical}
 .fila{display:flex;gap:12px;align-items:flex-end;flex-wrap:wrap}
 button{padding:9px 16px;border:0;border-radius:6px;background:#7030a0;color:#fff;font-weight:bold;cursor:pointer;font-size:13px}
 button:disabled{background:#bbb;cursor:default}
 button.sec{background:#eee;color:#333} button.verde{background:#1e7d3a} button.rojo{background:#b42318}
 button.verde:disabled,button.rojo:disabled{background:#bbb}
 #msg{margin:0 0 10px;padding:9px 12px;border-radius:8px;display:none}
 .ok{background:#e6f4ea;color:#1e6b35} .err{background:#fde8e8;color:#9b1c1c} .info{background:#eef3fb;color:#1a4a8a} .warnm{background:#fff4e5;color:#8a4b00}
 .tarjetas{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px}
 .tarjeta{flex:1;min-width:110px;background:#fff;border:1px solid #e3dbec;border-radius:10px;padding:8px 10px}
 .tarjeta .n{font-size:22px;font-weight:bold;color:#4b1f6f} .tarjeta .t{font-size:11px;color:#777;text-transform:uppercase}
 .tarjeta.verde .n{color:#1e7d3a} .tarjeta.amar .n{color:#b26b00} .tarjeta.rojo .n{color:#b42318}
 .tarjeta.click{cursor:pointer} .tarjeta.click:hover{background:#f6f0fb} .tarjeta.act{border-color:#7030a0;box-shadow:0 0 0 1px #7030a0}
 .tabs{display:flex;gap:4px}
 .tab{padding:6px 12px;border-radius:6px 6px 0 0;background:#e9e2f1;color:#4b1f6f;cursor:pointer;font-size:12px;font-weight:bold}
 .tab.act{background:#7030a0;color:#fff}
 .caja{max-height:300px;overflow:auto;border:1px solid #e3dbec;border-radius:0 8px 8px 8px;background:#fff}
 .caja.redonda{border-radius:8px}
 table{border-collapse:collapse;width:100%}
 th{background:#f1eaf7;color:#4b1f6f;text-align:left;padding:6px;font-size:11px;text-transform:uppercase;position:sticky;top:0}
 td{border-top:1px solid #eee;padding:6px;vertical-align:top;font-size:12px}
 .ico{display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;color:#fff;font-size:11px;font-weight:bold}
 .ico.ok{background:#1e7d3a;color:#fff} .ico.error{background:#b42318} .ico.warn{background:#e09a00} .ico.info{background:#8aa4c8}
 tr.r-error td{background:#fff6f5} tr.r-warn td{background:#fffaf0}
 .tit{font-weight:bold;white-space:nowrap}
 .et{display:inline-block;padding:1px 8px;border-radius:10px;font-size:11px;font-weight:bold;background:#eee;color:#555}
 .et.v{background:#e6f4ea;color:#1e6b35} .et.r{background:#fde8e8;color:#9b1c1c} .et.a{background:#fff1d6;color:#8a4b00}
 .sin{color:#aaa}
 tr.click{cursor:pointer} tr.click:hover td{background:#f3ecfa}
 .lote{font-weight:bold;white-space:nowrap}
 .ficha{display:flex;gap:16px;align-items:center;flex-wrap:wrap;background:#fff;border:1px solid #e3dbec;border-left:4px solid #7030a0;border-radius:10px;padding:10px 14px;margin-bottom:10px}
 .ficha .grande{font-size:16px;font-weight:bold;color:#4b1f6f}
 .ficha .dato{font-size:12px;color:#555} .ficha .dato b{color:#222}
 .check{display:flex;gap:8px;align-items:flex-start;padding:6px 4px;border-top:1px solid #f0ecf4;cursor:pointer}
 .check:first-of-type{border-top:0}
 .check input{margin-top:2px;width:16px;height:16px;accent-color:#1e7d3a}
 .check.listo span{color:#999;text-decoration:line-through}
 .pie{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:1px solid #e3dbec;padding:10px 16px;display:flex;gap:10px;align-items:center;z-index:5}
 .pie .txt{flex:1;color:#666;font-size:12px}
 details{background:#fff;border:1px solid #e3dbec;border-radius:8px;padding:8px 10px;margin-top:10px}
 summary{cursor:pointer;font-weight:bold;color:#4b1f6f}
</style>`;

// Pantalla de carga: se inyecta en el <head> de todas las ventanas (ver abrirDialogo_).
// msg(texto, "info") la muestra; cualquier otro msg la cierra con "Listo" (o sin el, si fue error).
var HTML_CARGA = String.raw`
<style>
 #carga{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(255,255,255,.9);display:none;align-items:center;justify-content:center;z-index:9999;font-family:Arial,sans-serif}
 #carga .cg-cc{background:#fff;border:1px solid #ddd;border-radius:10px;box-shadow:0 4px 18px rgba(0,0,0,.15);padding:22px 28px;min-width:340px;max-width:80%;text-align:center}
 #carga .cg-sp{width:44px;height:44px;border:5px solid #e8dcf3;border-top-color:#7030a0;border-radius:50%;margin:0 auto 12px;animation:gira .9s linear infinite}
 #carga .cg-ok{display:none;font-size:44px;line-height:44px;color:#1e7d3a;margin-bottom:8px}
 #carga.listo .cg-sp{display:none} #carga.listo .cg-ok{display:block}
 #carga .cg-t{font-size:14px;font-weight:bold;color:#333} #carga .cg-s{font-size:12px;color:#777;margin-top:8px}
 #carga .cg-b{height:8px;background:#eee;border-radius:4px;margin-top:12px;overflow:hidden;display:none}
 #carga .cg-b div{height:100%;width:0;background:#7030a0;transition:width .3s}
 @keyframes gira{to{transform:rotate(360deg)}}
</style>
<script>
var CARGA = {el: null, t0: 0, reloj: null, ocultar: null};
function cargaEl(){
  if (CARGA.el) return CARGA.el;
  var d = document.createElement("div"); d.id = "carga";
  d.innerHTML = '<div class="cg-cc"><div class="cg-sp"></div><div class="cg-ok">&#10004;</div><div class="cg-t"></div><div class="cg-b"><div></div></div><div class="cg-s"></div></div>';
  document.body.appendChild(d); CARGA.el = d; return d;
}
function carga(t, c){
  var d = cargaEl();
  clearTimeout(CARGA.ocultar);
  if (t && c === "info") {
    if (d.style.display !== "flex") { CARGA.t0 = Date.now(); d.querySelector(".cg-b").style.display = "none"; }
    d.className = ""; d.style.display = "flex";
    d.querySelector(".cg-t").innerHTML = t;
    clearInterval(CARGA.reloj);
    var s = d.querySelector(".cg-s");
    var tic = function(){ s.textContent = "Trabajando... " + Math.round((Date.now() - CARGA.t0) / 1000) + " s  (no cierres esta ventana)"; };
    tic(); CARGA.reloj = setInterval(tic, 1000);
    return;
  }
  clearInterval(CARGA.reloj);
  if (d.style.display !== "flex") return;
  if (!t || /^(Error|No pude|No encontr|Ese archivo)/.test(String(t))) { d.style.display = "none"; return; }
  d.className = "listo";
  d.querySelector(".cg-t").innerHTML = "Listo";
  d.querySelector(".cg-b").style.display = "none";
  d.querySelector(".cg-s").textContent = "Termino en " + Math.round((Date.now() - CARGA.t0) / 1000) + " s";
  CARGA.ocultar = setTimeout(function(){ d.style.display = "none"; }, 1000);
}
function cargaProgreso(i, n){
  var b = cargaEl().querySelector(".cg-b");
  b.style.display = "block"; b.firstChild.style.width = Math.round(100 * i / n) + "%";
}
</script>`;

var HTML_COMUN_JS = String.raw`
function msg(t, c){ carga(t, c); var m=document.getElementById("msg"); m.className=c; m.style.display=(t && c!=="info")?"block":"none"; m.innerHTML=t; }
function esc(s){ return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c];}); }
function prepararZona(id){
  var inp = document.getElementById(id), z = document.querySelector("label[for='" + id + "']");
  if (!inp || !z) return;
  ["dragover","dragenter"].forEach(function(e){ z.addEventListener(e, function(ev){ ev.preventDefault(); z.classList.add("sobre"); }); });
  ["dragleave","drop"].forEach(function(e){ z.addEventListener(e, function(ev){ ev.preventDefault(); z.classList.remove("sobre"); }); });
  z.addEventListener("drop", function(ev){ if (!ev.dataTransfer.files.length) return; inp.files = ev.dataTransfer.files; inp.dispatchEvent(new Event("change")); });
  inp.addEventListener("change", function(){ var f = inp.files[0]; if (!f) return; z.classList.add("lleno"); z.querySelector(".zt").innerHTML = "&#128196; <b>" + esc(f.name) + "</b> &nbsp; <small>(clic para cambiar)</small>"; });
}
var PDFJS_URL = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/";
var pdfListo = null;
function prepararPdf(){
  if (pdfListo) return pdfListo;
  pdfListo = fetch(PDFJS_URL + "pdf.worker.min.js").then(function(r){ return r.text(); }).then(function(t){
    pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([t], {type:"text/javascript"}));
  });
  return pdfListo;
}
// devuelve [[items de la pag 1], [items pag 2], ...]
function leerPdf(archivo, maxPaginas){
  return prepararPdf().then(function(){ return archivo.arrayBuffer(); })
    .then(function(buf){ return pdfjsLib.getDocument({data: new Uint8Array(buf)}).promise; })
    .then(function(doc){
      var n = Math.min(doc.numPages, maxPaginas || doc.numPages), tareas = [];
      for (var i = 1; i <= n; i++) tareas.push(doc.getPage(i).then(function(p){ return p.getTextContent(); }));
      return Promise.all(tareas);
    })
    .then(function(contenidos){ return contenidos.map(function(tc){ return tc.items; }); });
}`;

var HTML_VALIDAR = String.raw`<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js"></script>` + HTML_ESTILO + String.raw`
</head><body><div class="cont">
<p class="titulo">Validar expediente</p>
<p class="sub">Sube el contrato y el expediente: la herramienta los compara contra el registro y el plan de ventas, y te dice qué revisar.</p>
<div id="msg"></div>
<div id="filaInfo" class="ficha"><span class="sin">Cargando la fila seleccionada...</span></div>

<div class="dos">
  <div class="paso" id="paso1">
    <h3><span class="num">1</span> Contrato</h3>
    <p class="ayuda">El PDF del sistema que empieza con "signed-OOAM_..."</p>
    <label class="zona" for="pdf"><span class="zt"><b>Haz clic aquí</b> o arrastra el PDF</span></label>
    <input type="file" id="pdf" accept=".pdf">
  </div>
  <div class="paso" id="paso2">
    <h3><span class="num">2</span> Expediente <span class="sin" style="font-weight:normal;font-size:12px">(opcional, pero recomendado)</span></h3>
    <p class="ayuda">El PDF con INE, ticket, comprobantes, flyer, autorizaciones...</p>
    <label class="zona" for="pdfExp"><span class="zt"><b>Haz clic aquí</b> o arrastra el PDF</span></label>
    <input type="file" id="pdfExp" accept=".pdf">
  </div>
</div>

<div id="revision"></div>
<div id="manual"></div>

<div class="paso" id="paso3">
  <h3><span class="num">3</span> Resultado</h3>
  <div class="fila" style="margin-bottom:8px">
    <label class="campo">Fecha de contrato<input type="text" id="fecha" placeholder="dd/mm/aaaa" style="width:130px"></label>
    <label class="campo">Precio neto<input type="text" id="precio" placeholder="0.00" style="width:130px"></label>
  </div>
  <label class="campo">Motivo de rechazo <span style="font-weight:normal;color:#888">(solo si vas a rechazar; ya viene prellenado con lo que no coincide y lo puedes editar)</span><textarea id="motivo"></textarea></label>
</div>
</div>
<div class="pie">
  <div class="txt" id="pieTxt">Sube el contrato para empezar.</div>
  <button class="sec" onclick="google.script.host.close()">Cerrar</button>
  <button class="rojo" id="btnRech" disabled onclick="guardar('RECHAZO')">&#10008; Rechazar</button>
  <button class="verde" id="btnVal" disabled onclick="guardar('VALIDADO')">&#10004; Validar</button>
</div>
<script>` + HTML_COMUN_JS + String.raw`
var actual = null, filaSel = null, ultimaRev = null, filtroRev = "revisar";
var ICON = {ok:"&#10004;", error:"&#10008;", warn:"!", info:"i"};
prepararZona("pdf"); prepararZona("pdfExp");
function badgeEstatus(e){ var u = String(e || "").toUpperCase(); return "<span class='et " + (u === "VALIDADO" ? "v" : u === "RECHAZO" ? "r" : u ? "a" : "") + "'>" + esc(e || "sin estatus") + "</span>"; }
function pintarFila(i){
  actual = i;
  var f = document.getElementById("filaInfo");
  if (!i) { f.innerHTML = "<span class='dato'>No hay una fila de EXPEDIENTES seleccionada. Sube el contrato y la busco por su referencia (o cierra, selecciona la fila y vuelve a abrir).</span>"; return; }
  f.innerHTML = "<div><div class='grande'>" + esc(i.lote) + "</div><div class='dato'>Fila " + i.fila + " de EXPEDIENTES</div></div>" +
    "<div class='dato'>Referencia<br><b>" + esc(i.ref) + "</b></div><div class='dato'>Cliente<br><b>" + esc(i.cliente) + "</b></div>" +
    (i.asignacion ? "<div class='dato'>Asignado a<br><b>" + esc(i.asignacion) + "</b></div>" : "") +
    (i.sede ? "<div class='dato'>Sede<br><b>" + esc(i.sede) + "</b></div>" : "") +
    "<div class='dato'>Estatus<br>" + badgeEstatus(i.estatus) + "</div>";
  if (i.fechaContrato && !document.getElementById("fecha").value) document.getElementById("fecha").value = i.fechaContrato;
  if (i.precioNeto !== "" && !document.getElementById("precio").value) document.getElementById("precio").value = i.precioNeto;
  document.getElementById("btnVal").disabled = false; document.getElementById("btnRech").disabled = false;
}
msg("Cargando la fila seleccionada...", "info");
google.script.run.withSuccessHandler(function(i){ msg("", ""); filaSel = i ? i.fila : null; pintarFila(i); })
  .withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); }).datosValidar();
var textoContrato = null, paginasExp = null, paginasContrato = null;
function itemsATexto(items){ return items.map(function(it){ return it.str + (it.hasEOL ? "\n" : " "); }).join(""); }
function analizar(){
  if (!textoContrato) { msg("Expediente leído. Ahora sube el contrato (paso 1).", "warnm"); document.getElementById("pieTxt").textContent = "Falta el contrato (paso 1)."; return; }
  msg("Comparando contra el registro y el plan de ventas" + (paginasExp ? ", y revisando el expediente" : "") + "...", "info");
  google.script.run.withSuccessHandler(mostrar).withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); })
    .validarContratoServidor(textoContrato, filaSel, paginasExp, paginasContrato);
}
document.getElementById("pdf").addEventListener("change", function(ev){
  var f = ev.target.files[0]; if (!f) return;
  msg("Leyendo el contrato...", "info"); document.getElementById("revision").innerHTML = "";
  leerPdf(f).then(function(paginas){
    paginasContrato = paginas.map(itemsATexto);              // todas las hojas: folio y codigo al margen
    textoContrato = paginasContrato.slice(0, 2).join("\n");  // datos del contrato: pags. 1 y 2
    document.getElementById("paso1").className = "paso hecho";
    analizar();
  }).catch(function(e){ msg("No pude leer el PDF: " + esc(e.message), "err"); });
});
// Expediente: si la pagina trae texto se usa; si es imagen se lee con OCR (Tesseract) aqui mismo.
// Para que sea mas rapido: el lector se prepara en cuanto se abre la ventana (mientras eliges los archivos)
// y se leen hasta 3 paginas a la vez (varios lectores en paralelo, segun los nucleos de la computadora).
var OCR_LECTORES = Math.min(3, Math.max(1, (navigator.hardwareConcurrency || 2) - 1)), ocrSched = null;   // 3 si la compu tiene 4+ nucleos
function obtenerOcr(){
  if (!ocrSched) {
    var ws = []; for (var k = 0; k < OCR_LECTORES; k++) ws.push(Tesseract.createWorker("spa"));
    ocrSched = Promise.all(ws).then(function(lst){ var s = Tesseract.createScheduler(); lst.forEach(function(w){ s.addWorker(w); }); return s; })
      .catch(function(e){ ocrSched = null; throw e; });
  }
  return ocrSched;
}
function leerConOcr(img){ return obtenerOcr().then(function(s){ return s.addJob("recognize", img); }); }
window.addEventListener("load", function(){ setTimeout(function(){ prepararPdf(); obtenerOcr().catch(function(){}); }, 400); });
function leerPaginaExp(doc, i){
  return doc.getPage(i).then(function(p){
    return p.getTextContent().then(function(tc){
      var t = itemsATexto(tc.items);
      if (t.replace(/\s/g, "").length > 150) return {texto: t, fuente: "pdf"};
      var vp = p.getViewport({scale: 2}), cv = document.createElement("canvas");
      cv.width = vp.width; cv.height = vp.height;
      return p.render({canvasContext: cv.getContext("2d"), viewport: vp}).promise
        .then(function(){ return leerConOcr(cv); })
        .then(function(r){
          var t1 = r.data.text;
          // Flyer: la fecha grande y estilizada se lee mejor en imagen chica (~500 px). Segunda pasada.
          var esFlyer = /INVITA|EVENTO/i.test(t1);
          var conFecha = /(LUNES|MARTES|MI.RCOLES|JUEVES|VIERNES|S.BADO|DOMINGO)\W{0,3}\d{1,2}\s*DE/i.test(t1);
          if (!esFlyer || conFecha) return {texto: t1, fuente: "ocr"};
          var chico = document.createElement("canvas"), k = 500 / cv.width;
          chico.width = 500; chico.height = Math.round(cv.height * k);
          chico.getContext("2d").drawImage(cv, 0, 0, chico.width, chico.height);
          return leerConOcr(chico).then(function(r2){ return {texto: t1 + "\n" + r2.data.text, fuente: "ocr"}; });
        });
    });
  });
}
document.getElementById("pdfExp").addEventListener("change", function(ev){
  var f = ev.target.files[0]; if (!f) return;
  paginasExp = null;
  msg("Abriendo el expediente...", "info");
  prepararPdf().then(function(){ return f.arrayBuffer(); })
    .then(function(buf){ return pdfjsLib.getDocument({data: new Uint8Array(buf)}).promise; })
    .then(function(doc){
      var n = doc.numPages, out = new Array(n), siguientePag = 1, listas = 0, conOcr = 0;
      msg("Leyendo el expediente: 0 de " + n + " páginas", "info");
      cargaProgreso(0, n);
      function avanza(){                       // cada "carril" toma la siguiente pagina libre
        if (siguientePag > n) return Promise.resolve();
        var i = siguientePag++;
        return leerPaginaExp(doc, i).then(function(r){
          out[i - 1] = r; listas++; if (r.fuente === "ocr") conOcr++;
          msg("Leyendo el expediente: " + listas + " de " + n + " páginas" + (conOcr ? "<br><small>(" + conOcr + " eran imagen: lectura con OCR)</small>" : ""), "info");
          cargaProgreso(listas, n);
          return avanza();
        });
      }
      var carriles = []; for (var k = 0; k < OCR_LECTORES; k++) carriles.push(avanza());
      return Promise.all(carriles).then(function(){ return out; });
    })
    .then(function(pags){ cargaProgreso(1, 1); paginasExp = pags; document.getElementById("paso2").className = "paso hecho"; analizar(); })
    .catch(function(e){ msg("No pude leer el expediente: " + esc(e.message), "err"); });
});
function mostrar(r){
  ultimaRev = r;
  pintarFila(r.info);
  var nErr = r.checks.filter(function(c){ return c.estado==="error"; }).length;
  var nWarn = r.checks.filter(function(c){ return c.estado==="warn"; }).length;
  var nOk = r.checks.filter(function(c){ return c.estado==="ok"; }).length;
  msg(nErr ? "&#10008; <b>" + nErr + " punto(s) NO coinciden</b>: se sugiere RECHAZAR. El motivo ya quedó escrito en el paso 3." :
      (nWarn ? "&#9888; Montos y datos correctos. Hay <b>" + nWarn + " punto(s)</b> que debes verificar tú en el expediente." : "&#10004; <b>Todo coincide.</b>"), nErr ? "err" : (nWarn ? "warnm" : "ok"));
  filtroRev = (nErr + nWarn) ? "revisar" : "todo";
  pintarRevision();
  var m = "<div class='paso'><h3>&#9997; " + (r.conExpediente ? "Pendiente de revisar a mano" : "Revisar a mano en el expediente <span class='sin' style='font-weight:normal;font-size:12px'>(o sube el PDF del expediente en el paso 2)</span>") +
          " <span class='et' id='cuenta' style='margin-left:auto'></span></h3><p class='ayuda'>Márcalos conforme los revises. Si validas con alguno sin marcar, te lo preguntará.</p>";
  r.manual.forEach(function(t){ m += "<label class='check'><input type='checkbox'><span>" + esc(t) + "</span></label>"; });
  document.getElementById("manual").innerHTML = m + "</div>";
  contarManual();
  document.getElementById("fecha").value = r.sugerido.fechaContrato || "";
  document.getElementById("precio").value = r.sugerido.precioNeto || "";
  document.getElementById("motivo").value = r.motivo || "";
  document.getElementById("paso3").className = "paso hecho";
  document.getElementById("pieTxt").innerHTML = nErr ? "Sugerencia: <b style='color:#b42318'>Rechazar</b>" : "Sugerencia: <b style='color:#1e7d3a'>Validar</b>" + (nWarn ? " (después de revisar lo amarillo)" : "");
}
function pintarRevision(){
  var r = ultimaRev; if (!r) return;
  var cuenta = function(e){ return r.checks.filter(function(c){ return c.estado === e; }).length; };
  var nErr = cuenta("error"), nWarn = cuenta("warn"), nOk = cuenta("ok");
  var h = "<div class='tarjetas'>" +
    "<div class='tarjeta verde'><div class='n'>" + nOk + "</div><div class='t'>coinciden</div></div>" +
    "<div class='tarjeta amar'><div class='n'>" + nWarn + "</div><div class='t'>para verificar</div></div>" +
    "<div class='tarjeta rojo'><div class='n'>" + nErr + "</div><div class='t'>no coinciden</div></div></div>";
  h += "<div class='tabs'><span class='tab" + (filtroRev === "revisar" ? " act" : "") + "' data-f='revisar'>Lo que hay que ver (" + (nErr + nWarn) + ")</span>" +
       "<span class='tab" + (filtroRev === "todo" ? " act" : "") + "' data-f='todo'>Todo (" + r.checks.length + ")</span></div>";
  h += "<div class='caja' style='max-height:340px'><table><tr><th style='width:28px'></th><th>Punto</th><th>Detalle</th></tr>";
  var lista = r.checks.filter(function(c){ return filtroRev === "todo" || c.estado === "error" || c.estado === "warn"; });
  lista.forEach(function(c){ h += "<tr class='r-" + c.estado + "'><td><span class='ico " + c.estado + "'>" + ICON[c.estado] + "</span></td><td class='tit'>" + esc(c.titulo) + "</td><td>" + esc(c.detalle) + "</td></tr>"; });
  if (!lista.length) h += "<tr><td colspan='3' class='sin' style='text-align:center;padding:14px'>Nada pendiente: todo coincide.</td></tr>";
  document.getElementById("revision").innerHTML = "<div class='paso'><h3>&#128270; Revisión automática</h3>" + h + "</table></div></div>";
}
document.getElementById("revision").addEventListener("click", function(ev){ var t = ev.target.closest(".tab"); if (!t) return; filtroRev = t.getAttribute("data-f"); pintarRevision(); });
function contarManual(){
  var todos = document.querySelectorAll("#manual input[type=checkbox]"), hechos = document.querySelectorAll("#manual input[type=checkbox]:checked");
  var c = document.getElementById("cuenta"); if (c) { c.textContent = hechos.length + " de " + todos.length + " revisados"; c.className = "et" + (todos.length && hechos.length === todos.length ? " v" : ""); }
  Array.prototype.forEach.call(todos, function(x){ x.parentNode.className = "check" + (x.checked ? " listo" : ""); });
}
document.getElementById("manual").addEventListener("change", contarManual);
function guardar(accion){
  if (!actual) return;
  if (accion === "VALIDADO" && document.querySelectorAll("#manual input[type=checkbox]:not(:checked)").length &&
      !confirm("Hay revisiones a mano sin marcar. ¿Validar de todos modos?")) return;
  if (accion === "RECHAZO" && document.getElementById("motivo").value.trim().length < 5) { msg("Para rechazar escribe el motivo en el paso 3.", "warnm"); document.getElementById("motivo").focus(); return; }
  document.getElementById("btnVal").disabled = true; document.getElementById("btnRech").disabled = true;
  msg(accion === "VALIDADO" ? "Guardando VALIDADO en EXPEDIENTES (y CONCENTRADO)..." : "Guardando RECHAZO en EXPEDIENTES y RECHAZOS...", "info");
  google.script.run.withSuccessHandler(function(t){
      msg((accion === "VALIDADO" ? "&#10004; " : "&#10008; ") + esc(t).split(String.fromCharCode(10)).join("<br>"), /ATENCION/.test(t) ? "warnm" : "ok");
      document.getElementById("pieTxt").innerHTML = "<b>" + (accion === "VALIDADO" ? "Validado" : "Rechazado") + "</b>. Puedes cerrar esta ventana.";
      if (actual) { actual.estatus = accion; pintarFila(actual); document.getElementById("btnVal").disabled = true; document.getElementById("btnRech").disabled = true; }
    })
    .withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); document.getElementById("btnVal").disabled = false; document.getElementById("btnRech").disabled = false; })
    .guardarResultado(actual.fila, actual.lote, accion, document.getElementById("fecha").value, document.getElementById("precio").value, document.getElementById("motivo").value);
}
</script></body></html>`;

var HTML_REVISAR = String.raw`<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">` + HTML_ESTILO + String.raw`
</head><body><div class="cont">
<p class="titulo">Revisar registro</p>
<p class="sub">Busca errores de captura en EXPEDIENTES y RECHAZOS. Haz clic en un renglón para ir a esa fila.</p>
<div id="msg"></div>
<div class="paso">
  <div class="fila">
    <label class="campo">¿Qué periodo reviso? (por fecha de asignación)
      <select id="dias"><option value="30">Últimos 30 días</option><option value="90">Últimos 90 días</option><option value="0">Todo el registro</option></select>
    </label>
    <button onclick="revisar()">&#128270; Revisar</button>
  </div>
</div>
<div id="res"></div>
</div>
<div class="pie"><div class="txt" id="pieTxt"></div><button class="sec" onclick="google.script.host.close()">Cerrar</button></div>
<script>` + HTML_COMUN_JS + String.raw`
var puntos = [], filtroTipo = "";
var EXPLICA = {
  "Sede distinta": "La sede no corresponde a la que normalmente tiene ese gerente.",
  "Validado incompleto": "Dice VALIDADO pero le falta la fecha de contrato o el precio neto.",
  "Rechazo sin registrar": "Dice RECHAZO en EXPEDIENTES pero no se copió a la hoja RECHAZOS.",
  "Rechazo sin motivo": "Está en RECHAZOS pero sin motivo escrito.",
  "Precio fuera de rango": "El precio neto es muy distinto al de los planes de ventas.",
  "Posible copiado": "Misma fecha de contrato y precio neto que otro lote cuyo plan tiene otro precio: puede ser un copiar/pegar.",
  "Asignado dos veces": "El mismo lote se asignó dos veces sin resultado.",
  "Referencia con lotes distintos": "La misma referencia aparece con lotes diferentes."
};
function revisar(){
  msg("Revisando el registro...", "info"); document.getElementById("res").innerHTML = ""; filtroTipo = "";
  google.script.run.withSuccessHandler(function(p){
    puntos = p;
    if (!p.length) { msg("&#10004; Sin problemas en el periodo.", "ok"); document.getElementById("pieTxt").textContent = ""; return; }
    msg("", ""); pintar();
  }).withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); }).revisarRegistroServidor(Number(document.getElementById("dias").value));
}
function pintar(){
  var tipos = {}; puntos.forEach(function(x){ tipos[x.tipo] = (tipos[x.tipo] || 0) + 1; });
  var h = "<div class='tarjetas'><div class='tarjeta click" + (!filtroTipo ? " act" : "") + "' data-t=''><div class='n'>" + puntos.length + "</div><div class='t'>Todos</div></div>";
  Object.keys(tipos).forEach(function(t){ h += "<div class='tarjeta click amar" + (filtroTipo === t ? " act" : "") + "' data-t='" + esc(t) + "' title='" + esc(EXPLICA[t] || "") + "'><div class='n'>" + tipos[t] + "</div><div class='t'>" + esc(t) + "</div></div>"; });
  h += "</div>";
  if (filtroTipo && EXPLICA[filtroTipo]) h += "<p class='ayuda'>&#8505; " + esc(EXPLICA[filtroTipo]) + "</p>";
  h += "<div class='caja redonda' style='max-height:420px'><table><tr><th>Tipo</th><th>Hoja</th><th>Fila</th><th>Lote</th><th>Detalle</th></tr>";
  puntos.filter(function(x){ return !filtroTipo || x.tipo === filtroTipo; }).forEach(function(x){
    h += "<tr class='click' data-h='" + esc(x.hoja) + "' data-f='" + x.fila + "'><td><span class='et a'>" + esc(x.tipo) + "</span></td><td>" + esc(x.hoja) + "</td><td>" + x.fila + "</td><td class='lote'>" + esc(x.lote) + "</td><td>" + esc(x.detalle) + "</td></tr>";
  });
  document.getElementById("res").innerHTML = h + "</table></div>";
  document.getElementById("pieTxt").textContent = puntos.length + " punto(s) por corregir. Toca una tarjeta para filtrar.";
}
document.getElementById("res").addEventListener("click", function(ev){
  var t = ev.target.closest(".tarjeta"); if (t) { filtroTipo = t.getAttribute("data-t"); pintar(); return; }
  var f = ev.target.closest("tr.click"); if (f) ir(f.getAttribute("data-h"), Number(f.getAttribute("data-f")));
});
function ir(hoja, fila){ google.script.run.irAFila(hoja, fila); }
revisar();
</script></body></html>`;

var HTML_PLANES = String.raw`<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>` + HTML_ESTILO + String.raw`
</head><body><div class="cont">
<p class="titulo">Cargar planes de ventas</p>
<p class="sub">Lee el PDF de planes del mes y lo guarda en la pestaña PLANES. Con eso la validación compara los montos de cada contrato.</p>
<div id="msg"></div>
<div class="paso" id="paso1">
  <h3><span class="num">1</span> Sube el PDF de planes</h3>
  <p class="ayuda">El archivo "PLANES DE VENTAS OOAM - MES AAAA".</p>
  <label class="zona" for="pdf"><span class="zt"><b>Haz clic aquí</b> o arrastra el PDF</span></label>
  <input type="file" id="pdf" accept=".pdf">
</div>
<div id="res"></div>
</div>
<div class="pie">
  <div class="txt" id="pieTxt">Sube el PDF para ver los planes.</div>
  <button class="sec" onclick="google.script.host.close()">Cerrar</button>
  <button id="btnG" disabled onclick="guardar()">Guardar en PLANES</button>
</div>
<script>` + HTML_COMUN_JS + String.raw`
var leidos = null;
prepararZona("pdf");
function dinero(n){ return n === "" || n === null || n === undefined || isNaN(n) ? "" : "$" + Number(n).toLocaleString("es-MX", {minimumFractionDigits: 2, maximumFractionDigits: 2}); }
document.getElementById("pdf").addEventListener("change", function(ev){
  var f = ev.target.files[0]; if (!f) return;
  msg("Leyendo los planes de ventas...", "info"); document.getElementById("btnG").disabled = true;
  leerPdf(f).then(function(paginas){
    var txt = paginas.map(function(items){ return items.map(function(it){ return it.str; }); });
    google.script.run.withSuccessHandler(function(r){
      leidos = r.planes;
      if (!r.planes.length) { msg("No encontré planes en el PDF.", "err"); return; }
      document.getElementById("paso1").className = "paso hecho";
      msg(r.avisos.length ? "&#9888; Revisa estos avisos antes de guardar:<ul style='margin:4px 0 0'>" + r.avisos.map(function(a){ return "<li>" + esc(a) + "</li>"; }).join("") + "</ul>" : "", r.avisos.length ? "warnm" : "");
      var meses = {}, grupos = {}; r.planes.forEach(function(p){ meses[p.mes] = 1; grupos[p.grupo] = 1; });
      var h = "<div class='tarjetas'><div class='tarjeta verde'><div class='n'>" + r.planes.length + "</div><div class='t'>renglones leídos</div></div>" +
              "<div class='tarjeta'><div class='n'>" + Object.keys(grupos).length + "</div><div class='t'>grupos de proyectos</div></div>" +
              "<div class='tarjeta'><div class='n'>" + esc(Object.keys(meses).join(", ")) + "</div><div class='t'>mes</div></div>" +
              (r.avisos.length ? "<div class='tarjeta amar'><div class='n'>" + r.avisos.length + "</div><div class='t'>avisos</div></div>" : "") + "</div>";
      h += "<div class='caja redonda' style='max-height:380px'><table><tr><th>Mes</th><th>Grupo</th><th>Proyectos</th><th>Plazo</th><th>Lista</th><th>Desc.</th><th>Eng.</th><th>Enganche</th><th>Mensualidad</th><th>Total</th></tr>";
      r.planes.forEach(function(p){ h += "<tr><td class='tit'>" + esc(p.mes) + "</td><td class='tit'>" + esc(p.grupo) + "</td><td>" + esc(p.proyectos.join(", ")) + "</td><td>" + (p.plazo ? p.plazo + " MSI" : "<span class='et v'>Contado</span>") + "</td><td>" + dinero(p.lista) + "</td><td class='tit'>" + esc(p.desc) + "%</td><td>" + esc(p.eng) + "%</td><td>" + dinero(p.enganche) + "</td><td>" + dinero(p.msi) + "</td><td><b>" + dinero(p.total) + "</b></td></tr>"; });
      document.getElementById("res").innerHTML = h + "</table></div>";
      document.getElementById("pieTxt").textContent = "Compara contra el PDF y presiona Guardar.";
      document.getElementById("btnG").disabled = false;
    }).withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); }).previsualizarPlanes(txt);
  }).catch(function(e){ msg("No pude leer el PDF: " + esc(e.message), "err"); });
});
function guardar(){
  document.getElementById("btnG").disabled = true;
  msg("Guardando en la pestaña PLANES...", "info");
  google.script.run.withSuccessHandler(function(t){ msg("&#10004; " + esc(t), "ok"); document.getElementById("pieTxt").textContent = "Listo. Puedes cerrar esta ventana."; })
    .withFailureHandler(function(e){ msg("Error: " + esc(e.message), "err"); document.getElementById("btnG").disabled = false; }).guardarPlanes(leidos);
}
</script></body></html>`;

// Para pruebas fuera de Google (Node.js)
if (typeof module !== 'undefined') module.exports = {
  calcularAsignacion: calcularAsignacion, convertirFechasExport_: convertirFechasExport_, HTML_SUBIR: HTML_SUBIR,
  parseContrato: parseContrato, parsePlanes: parsePlanes, leerPlanesValores: leerPlanesValores,
  validarContrato: validarContrato, revisarCalidad: revisarCalidad, analizarExpediente: analizarExpediente, conciliarDescuentos: conciliarDescuentos, construirConsulta: construirConsulta, valoresConsulta: valoresConsulta, checkVentaDuplicada: checkVentaDuplicada,
  curpDigitoOk_: curpDigitoOk_, compararContratoAnexo_: compararContratoAnexo_, segmentarExpediente_: segmentarExpediente_, curpDesdeNombreCompleto_: curpDesdeNombreCompleto_, primerPagoEsperado_: primerPagoEsperado_, decidirConcentrado_: decidirConcentrado_, columnasConcentrado_: columnasConcentrado_, listaNombres_: listaNombres_, ajustarAPermitidos_: ajustarAPermitidos_, revisarFoliosContrato_: revisarFoliosContrato_, compararFoliosAnexo_: compararFoliosAnexo_,
  HTML_VALIDAR: HTML_VALIDAR, HTML_REVISAR: HTML_REVISAR, HTML_PLANES: HTML_PLANES, HTML_CARGA: HTML_CARGA
};
