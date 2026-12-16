/**
 * Validador del Kardex Casas Upgrade (H-030, mejora 6).
 * Lee el Kardex y el inventario de lotes (solo lectura, no los modifica) y escribe el reporte en esta hoja.
 * Las reglas están en Reglas.gs.
 */

var KARDEX_ORIGINAL_ID = '1rHG29SPRmhYXQ5alBu7B9IYS4tC23HpORp_XMDtGJyk';
var HOJA_CONFIG = 'Config';
var HOJA_REPORTE = 'Validación';
var HOJA_RESUMEN = 'Resumen';

var COLORES = { OK: '#d9ead3', AVISO: '#fff2cc', ERROR: '#f4cccc', 'N/A': '#efefef' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Upgrade')
    .addItem('Validar Kardex', 'validarKardexMenu')
    .addItem('Ir al registro en Validación…', 'irARegistroValidacion')
    .addSeparator()
    .addItem('Generar corrida del registro seleccionado', 'abrirPanelCorrida')
    .addItem('Generar OC de la corrida seleccionada', 'generarOCSeleccionada')
    .addSeparator()
    .addItem('Programar validación diaria (7:00)', 'programarValidacionDiaria')
    .addItem('Quitar validación programada', 'quitarValidacionProgramada')
    .addToUi();
}

/* ------------------------- Vigencias de inicio / entrega de obra ------------------------- */

var HOJA_VIGENCIAS = 'Vigencias obra';

/**
 * Tabla de porcentajes de inicio y entrega de obra por fecha de apartado (hoja "Vigencias obra").
 * Si la hoja no existe se crea con la política vigente (VIGENCIAS_OBRA). Regresa [{hasta, inicio, entrega}].
 */
function leerVigenciasObra_() {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_VIGENCIAS);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA_VIGENCIAS);
    var filas = [['Vigente hasta (fecha de apartado)', '% inicio de obra', '% entrega de obra',
      'Porcentaje del saldo consolidado que el cliente debe llevar pagado. El último renglón, sin fecha, es el vigente a la fecha.']]
      .concat(VIGENCIAS_OBRA.map(function (v) {
        var f = v.hasta ? v.hasta.split('-') : null;
        return [f ? new Date(Number(f[0]), Number(f[1]) - 1, Number(f[2])) : '', v.inicio, v.entrega, ''];
      }));
    hoja.getRange(1, 1, filas.length, 4).setValues(filas);
    hoja.getRange(1, 1, 1, 4).setFontWeight('bold');
    hoja.getRange(2, 1, filas.length - 1, 1).setNumberFormat('dd/mm/yyyy');
    hoja.getRange(2, 2, filas.length - 1, 2).setNumberFormat('0.000000000%');
    hoja.setColumnWidth(1, 230);
    hoja.setColumnWidths(2, 2, 140);
    hoja.setColumnWidth(4, 480);
  }
  var datos = hoja.getRange(2, 1, Math.max(1, hoja.getLastRow() - 1), 3).getValues()
    .filter(function (f) { return f[1] !== '' && f[1] !== null; });
  var pct = function (x) { var v = Number(x); return v > 1 ? v / 100 : v; };
  var tabla = datos.map(function (f) {
    var hasta = f[0] instanceof Date ? isoDia_(f[0]) : String(f[0] || '').trim();
    return { hasta: hasta, inicio: pct(f[1]), entrega: pct(f[2]) };
  });
  var malos = tabla.filter(function (v) {
    return !(v.inicio > 0 && v.inicio <= 1 && v.entrega > 0 && v.entrega <= 1) || (v.hasta && !/^\d{4}-\d{2}-\d{2}$/.test(v.hasta));
  });
  if (!tabla.length || malos.length || tabla[tabla.length - 1].hasta) {
    throw new Error('Revisa la hoja "' + HOJA_VIGENCIAS + '": fechas en la columna A (la última vacía = a la fecha) y porcentajes en B y C.');
  }
  return tabla;
}

/* ----------------------------- Ir a un registro ----------------------------- */

/**
 * Pide la fila del Kardex, un lote (completo o parcial, ej. "CONH-017") o el nombre del cliente,
 * y selecciona el renglón en la hoja Validación. Si hay varios, los selecciona todos.
 */
function irARegistroValidacion() {
  var ui = SpreadsheetApp.getUi();
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_REPORTE);
  if (!hoja || hoja.getLastRow() < 2) {
    ui.alert('Todavía no hay validación. Corre primero Upgrade → Validar Kardex.');
    return;
  }
  var resp = ui.prompt('Ir al registro en Validación',
    'Escribe la fila del Kardex (ej. 152), el lote (ej. CONH-017) o el nombre del cliente:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var buscado = resp.getResponseText().trim();
  if (!buscado) return;

  var datos = hoja.getRange(2, 1, hoja.getLastRow() - 1, 4).getValues();
  var renglones = buscarEnValidacion_(datos, buscado);
  if (!renglones.length) {
    ui.alert('No encontré "' + buscado + '" en la hoja ' + HOJA_REPORTE + '.\n\n' +
      'Si es un registro nuevo, corre Upgrade → Validar Kardex. Solo aparecen los registros con lote origen y lote destino.');
    return;
  }
  var ultimaCol = hoja.getLastColumn();
  libro.setActiveSheet(hoja);
  var rangos = renglones.map(function (i) { return hoja.getRange(i + 2, 1, 1, ultimaCol).getA1Notation(); });
  if (rangos.length === 1) hoja.setActiveRange(hoja.getRange(rangos[0]));
  else hoja.setActiveRangeList(hoja.getRangeList(rangos));
  libro.toast(renglones.length === 1 ? 'Fila ' + datos[renglones[0]][0] + ' del Kardex' :
    renglones.length + ' registros: filas ' + renglones.map(function (i) { return datos[i][0]; }).join(', ') + ' del Kardex',
    'Registro encontrado', 6);
}

/**
 * Renglones (índice desde 0) de la hoja Validación que corresponden a lo buscado.
 * datos: columnas Fila Kardex, Lote origen, Cliente, Lote destino.
 */
function buscarEnValidacion_(datos, buscado) {
  var q = String(buscado).trim();
  var res = [];
  if (/^\d+$/.test(q)) {
    datos.forEach(function (f, i) { if (Number(f[0]) === Number(q)) res.push(i); });
    return res;
  }
  // Lote: sin espacios, mayúsculas y sin ceros a la izquierda ("CONH-17" = "CONH-017")
  var clave = function (v) { return String(v || '').toUpperCase().replace(/\s+/g, '').replace(/-0+(\d)/g, '-$1'); };
  var ql = clave(q), qn = normalizarNombre_(q);
  datos.forEach(function (f, i) {
    var porLote = ql.length >= 3 && (clave(f[1]).indexOf(ql) >= 0 || clave(f[3]).indexOf(ql) >= 0);
    var porCliente = qn.length >= 3 && normalizarNombre_(f[2]).indexOf(qn) >= 0;
    if (porLote || porCliente) res.push(i);
  });
  return res;
}

/* -------------------------------- Configuración -------------------------------- */

function leerConfig_() {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_CONFIG);
  if (!hoja) hoja = crearConfig_(libro);
  else completarConfig_(hoja);
  var valores = hoja.getRange(1, 1, hoja.getLastRow(), 2).getValues();
  var cfg = {};
  valores.forEach(function (f) { if (f[0] !== '') cfg[String(f[0]).trim()] = f[1]; });

  var p = {};
  Object.keys(PARAMETROS_DEFAULT).forEach(function (k) {
    p[k] = cfg[k] === undefined || cfg[k] === '' ? PARAMETROS_DEFAULT[k] : Number(cfg[k]);
  });
  return {
    kardexId: extraerId_(String(cfg['ID o enlace del Kardex'] || KARDEX_ORIGINAL_ID)),
    hojaKardex: String(cfg['Hoja del Kardex'] || 'TRÁMITES').trim(),
    inventarioId: cfg['ID o enlace del inventario'] ? extraerId_(String(cfg['ID o enlace del inventario'])) : '',
    hojaInventario: String(cfg['Hoja del inventario'] || '').trim(),
    simuladorId: extraerId_(String(cfg['ID o enlace del simulador'] || SIMULADOR_DEFAULT_ID)),
    machoteId: extraerId_(String(cfg['ID o enlace del machote OC'] || MACHOTE_OC_DEFAULT_ID)),
    simuladorPenPenId: cfg['ID o enlace del simulador Península → Península'] ? extraerId_(String(cfg['ID o enlace del simulador Península → Península'])) : '',
    simuladorPenOtrosId: cfg['ID o enlace del simulador Península → otros desarrollos'] ? extraerId_(String(cfg['ID o enlace del simulador Península → otros desarrollos'])) : '',
    carpetaId: cfg['Carpeta de corridas'] ? extraerId_(String(cfg['Carpeta de corridas'])) : '',
    parametros: p
  };
}

function filasConfig_() {
  return [
    ['ID o enlace del Kardex', KARDEX_ORIGINAL_ID, 'Pega aquí el enlace del Kardex que se va a validar (basta con permiso de lectura).'],
    ['Hoja del Kardex', 'TRÁMITES', 'Nombre de la pestaña con los registros.'],
    ['ID o enlace del inventario', '', 'Enlace de la hoja con el inventario de lotes. Vacío = no se valida contra el inventario.'],
    ['Hoja del inventario', '', 'Pestaña del inventario. Vacío = la primera pestaña.'],
    ['ID o enlace del simulador', SIMULADOR_DEFAULT_ID, 'Plantilla del simulador en Google Sheets. Se copia para cada corrida; no se modifica.'],
    ['ID o enlace del machote OC', MACHOTE_OC_DEFAULT_ID, 'Plantilla de la orden de compra en Google Sheets. Se copia para cada OC; no se modifica.'],
    ['ID o enlace del simulador Península → Península', '', 'Plantilla "CASAS PENÍNSULA A CASAS PENÍNSULA" en Google Sheets (casa Península a otra casa Península).'],
    ['ID o enlace del simulador Península → otros desarrollos', '', 'Plantilla "CASAS PENÍNSULA A CMP NORMAL Y OTROS DESARROLLOS" en Google Sheets.'],
    ['Carpeta de corridas', '', 'Enlace de la carpeta de Drive donde se guardan. Vacío = carpeta "Corridas Upgrade" junto a esta hoja.'],
    ['MSI_EXTRA', PARAMETROS_DEFAULT.MSI_EXTRA, 'Meses sin intereses que se agregan por Upgrade.'],
    ['MSI_TOPE', PARAMETROS_DEFAULT.MSI_TOPE, 'Tope de meses sin intereses acumulados.'],
    ['TOLERANCIA_PESOS', PARAMETROS_DEFAULT.TOLERANCIA_PESOS, 'Diferencia aceptada en montos ($).'],
    ['TOLERANCIA_M2', PARAMETROS_DEFAULT.TOLERANCIA_M2, 'Diferencia aceptada en precio por m² ($).'],
    ['TOLERANCIA_SUPERFICIE', PARAMETROS_DEFAULT.TOLERANCIA_SUPERFICIE, 'Diferencia aceptada en superficie contra el inventario (m²).'],
    ['EXIGIR_ESTADO_CUENTA', PARAMETROS_DEFAULT.EXIGIR_ESTADO_CUENTA, '1 = no se genera la corrida sin los estados de cuenta de Neodata; 0 = opcionales.'],
    ['EXIGIR_RESUMEN_ADITIVAS', PARAMETROS_DEFAULT.EXIGIR_RESUMEN_ADITIVAS, '1 = no se genera la corrida sin el resumen de aditivas (PDF); 0 = opcional.'],
    ['EXIGIR_CORRIDA_ORIGEN', PARAMETROS_DEFAULT.EXIGIR_CORRIDA_ORIGEN, '1 = no se genera la corrida sin la corrida del sistema del lote origen (.xlsx); 0 = opcional.']
  ];
}

/** Agrega a una hoja Config ya existente las filas nuevas (de versiones posteriores del script). */
function completarConfig_(hoja) {
  var ultima = hoja.getLastRow();
  var existentes = ultima ? hoja.getRange(1, 1, ultima, 1).getValues().map(function (f) { return String(f[0]).trim(); }) : [];
  var nuevas = filasConfig_().filter(function (f) { return existentes.indexOf(f[0]) < 0; });
  if (nuevas.length) {
    hoja.getRange(ultima + 1, 1, nuevas.length, 3).setValues(nuevas);
    hoja.getRange(ultima + 1, 1, nuevas.length, 1).setFontWeight('bold');
    hoja.getRange(ultima + 1, 3, nuevas.length, 1).setFontColor('#666666');
  }
}

function crearConfig_(libro) {
  var hoja = libro.insertSheet(HOJA_CONFIG);
  var filas = filasConfig_();
  hoja.getRange(1, 1, filas.length, 3).setValues(filas);
  hoja.getRange(1, 1, filas.length, 1).setFontWeight('bold');
  hoja.getRange(1, 3, filas.length, 1).setFontColor('#666666');
  hoja.setColumnWidth(1, 190);
  hoja.setColumnWidth(2, 380);
  hoja.setColumnWidth(3, 480);
  return hoja;
}

function extraerId_(texto) {
  var m = texto.match(/\/(?:d|folders)\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : texto.trim();
}

/* ---------------------------------- Validación ---------------------------------- */

/** Abre el Kardex y ubica el encabezado y las columnas. */
function leerKardex_(cfg) {
  var kardex = SpreadsheetApp.openById(cfg.kardexId);
  var hoja = kardex.getSheetByName(cfg.hojaKardex);
  if (!hoja) throw new Error('No existe la pestaña "' + cfg.hojaKardex + '" en el Kardex. Revisa la hoja Config.');

  var datos = hoja.getDataRange().getValues();
  var filaEnc = -1;
  for (var i = 0; i < Math.min(10, datos.length); i++) {
    if (datos[i].some(function (v) { return String(v).trim() === COLUMNAS.loteOrigen; })) { filaEnc = i; break; }
  }
  if (filaEnc < 0) throw new Error('No se encontró el encabezado "' + COLUMNAS.loteOrigen + '" en las primeras 10 filas del Kardex.');

  var encabezados = datos[filaEnc].map(function (v) { return String(v).trim(); });
  var idx = {}, faltan = [];
  Object.keys(COLUMNAS).forEach(function (campo) {
    idx[campo] = encabezados.indexOf(COLUMNAS[campo]);
    if (idx[campo] < 0) faltan.push(COLUMNAS[campo]);
  });
  if (faltan.length) throw new Error('Faltan columnas en el Kardex: ' + faltan.join(', '));
  // Columnas que solo usa el generador de corridas (si no están, se capturan en el panel)
  Object.keys(COLUMNAS_OPCIONALES).forEach(function (campo) {
    idx[campo] = encabezados.indexOf(COLUMNAS_OPCIONALES[campo]);
  });
  return { kardex: kardex, hoja: hoja, datos: datos, filaEnc: filaEnc, idx: idx };
}

/** Valores de un renglón del Kardex (número de fila de la hoja) por campo. */
function filaKardex_(k, filaHoja) {
  var datos = k.datos[filaHoja - 1];
  if (!datos || filaHoja - 1 <= k.filaEnc) throw new Error('La fila ' + filaHoja + ' no es un registro del Kardex.');
  var fila = {};
  Object.keys(k.idx).forEach(function (campo) { fila[campo] = k.idx[campo] >= 0 ? datos[k.idx[campo]] : ''; });
  return fila;
}

/**
 * Ventana de carga (Carga.html): aparece al instante con un indicador y un contador de segundos, llama a la función
 * del servidor `accion` con `args` y muestra su resultado ({titulo, mensaje, tipo: ok|aviso|error, url, textoUrl}).
 */
function mostrarCarga_(titulo, mensaje, accion, args) {
  var t = HtmlService.createTemplateFromFile('Carga');
  t.mensaje = mensaje;
  t.accion = accion;
  t.args = JSON.stringify(args || []);
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(400).setHeight(200), titulo);
}

/** Menú Upgrade → Validar Kardex: con ventana de carga. */
function validarKardexMenu() {
  mostrarCarga_('Validar Kardex', 'Leyendo el Kardex y el inventario y validando…', 'validarKardexDesdeCarga', []);
}

function validarKardexDesdeCarga() {
  var r = validarKardex_();
  return { titulo: 'Validación terminada', tipo: r.errores ? 'aviso' : 'ok',
    mensaje: r.total + ' registros · ' + r.errores + ' con error · ' + r.avisos + ' con aviso.\nEl resultado está en la pestaña ' + HOJA_REPORTE + '.' };
}

/** La usa la validación programada (7:00) y las pruebas. */
function validarKardex() {
  var r = validarKardex_();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(r.total + ' registros · ' + r.errores + ' con error · ' + r.avisos + ' con aviso', 'Validación terminada', 8);
  } catch (e) { /* sin interfaz (ejecución programada) */ }
  return r;
}

function validarKardex_() {
  var cfg = leerConfig_();
  var k = leerKardex_(cfg);
  var kardex = k.kardex, hoja = k.hoja, datos = k.datos, filaEnc = k.filaEnc, idx = k.idx;

  // Registros con caso y los lotes que hay que buscar en el inventario
  var casos = [], lotes = {};
  for (var r = filaEnc + 1; r < datos.length; r++) {
    var fila = filaKardex_(k, r + 1);
    if (!filaConCaso(fila)) continue;
    casos.push({ filaHoja: r + 1, fila: fila });
    lotes[normalizarLote_(fila.loteOrigen)] = true;
    lotes[normalizarLote_(fila.loteDestino)] = true;
  }
  var inventario = cargarInventario_(cfg, lotes);

  var enlaceBase = kardex.getUrl() + '#gid=' + hoja.getSheetId() + '&range=A';
  var filas = [], niveles = [], enlaces = [], conteo = { OK: 0, AVISO: 0, ERROR: 0 };
  var porValidacion = {};
  VALIDACIONES.forEach(function (v) { porValidacion[v.id] = { ERROR: 0, AVISO: 0, 'N/A': 0 }; });

  casos.forEach(function (caso) {
    var fila = caso.fila;
    var inv = inventario ? {
      origen: inventario.lotes[normalizarLote_(fila.loteOrigen)] || null,
      destino: inventario.lotes[normalizarLote_(fila.loteDestino)] || null
    } : undefined;
    var v = validarFila(fila, cfg.parametros, inv);
    conteo[v.estado]++;
    enlaces.push(enlaceBase + caso.filaHoja);
    var salida = [
      caso.filaHoja,
      texto_(fila.loteOrigen), texto_(fila.cliente), texto_(fila.loteDestino),
      texto_(fila.estatusUpgrade), texto_(fila.estatusCasas),
      v.estado, v.errores, v.avisos
    ];
    var colores = [null, null, null, null, null, null, COLORES[v.estado], null, null];
    VALIDACIONES.forEach(function (val) {
      var res = v.resultados[val.id];
      if (porValidacion[val.id][res.nivel] !== undefined) porValidacion[val.id][res.nivel]++;
      salida.push(res.nivel + (res.mensaje ? ': ' + res.mensaje : ''));
      colores.push(COLORES[res.nivel]);
    });
    filas.push(salida);
    niveles.push(colores);
  });

  escribirReporte_(filas, niveles, enlaces);
  escribirResumen_(kardex, cfg, inventario, filas.length, conteo, porValidacion);
  return { total: filas.length, errores: conteo.ERROR, avisos: conteo.AVISO };
}

/**
 * Lee del inventario solo los lotes buscados. Regresa null si no está configurado.
 * Lee columna por columna para no cargar las demás columnas del inventario.
 */
function cargarInventario_(cfg, lotesBuscados) {
  if (!cfg.inventarioId) return null;
  var libro = SpreadsheetApp.openById(cfg.inventarioId);
  var hoja = cfg.hojaInventario ? libro.getSheetByName(cfg.hojaInventario) : libro.getSheets()[0];
  if (!hoja) throw new Error('No existe la pestaña "' + cfg.hojaInventario + '" en el inventario. Revisa la hoja Config.');

  var ultimaFila = hoja.getLastRow(), ultimaCol = hoja.getLastColumn();
  var cabecera = hoja.getRange(1, 1, Math.min(10, ultimaFila), ultimaCol).getValues();
  var limpiar = function (x) { return String(x).replace(/\s+/g, ' ').trim().toUpperCase(); };
  var filaEnc = -1;
  for (var i = 0; i < cabecera.length; i++) {
    if (cabecera[i].some(function (x) { return limpiar(x) === COLUMNAS_INVENTARIO.lote; })) { filaEnc = i; break; }
  }
  if (filaEnc < 0) throw new Error('No se encontró el encabezado "LOTE" en las primeras 10 filas del inventario.');
  var encabezados = cabecera[filaEnc].map(limpiar);
  var idx = {}, faltan = [];
  Object.keys(COLUMNAS_INVENTARIO).forEach(function (campo) {
    idx[campo] = encabezados.indexOf(COLUMNAS_INVENTARIO[campo]);
    if (idx[campo] < 0) faltan.push(COLUMNAS_INVENTARIO[campo]);
  });
  if (faltan.length) throw new Error('Faltan columnas en el inventario: ' + faltan.join(', '));

  var total = ultimaFila - filaEnc - 1, lotes = {};
  if (total > 0) {
    var col = {};
    Object.keys(idx).forEach(function (campo) {
      col[campo] = hoja.getRange(filaEnc + 2, idx[campo] + 1, total, 1).getValues();
    });
    for (var j = 0; j < total; j++) {
      var clave = normalizarLote_(col.lote[j][0]);
      if (!clave || !lotesBuscados[clave]) continue;
      lotes[clave] = { superficie: col.superficie[j][0], total: col.total[j][0], estatus: col.estatus[j][0], cliente: col.cliente[j][0] };
    }
  }
  return { lotes: lotes, filas: total, nombre: libro.getName() + ' (pestaña ' + hoja.getName() + ')' };
}

function texto_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/[\r\n\t]+/g, ' ').trim();
}

/* ----------------------------------- Reporte ----------------------------------- */

function escribirReporte_(filas, colores, enlaces) {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_REPORTE) || libro.insertSheet(HOJA_REPORTE, 0);
  if (hoja.getFilter()) hoja.getFilter().remove();
  hoja.clear();

  var encabezado = ['Fila Kardex', 'Lote origen', 'Cliente', 'Lote destino', 'Estatus Upgrade', 'Estatus Casas',
    'Resultado', 'Errores', 'Avisos'].concat(VALIDACIONES.map(function (v) { return v.titulo; }));
  var ancho = encabezado.length;
  hoja.getRange(1, 1, 1, ancho).setValues([encabezado])
    .setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  hoja.setRowHeight(1, 48);
  // Las validaciones contra el inventario llevan otro color de encabezado
  VALIDACIONES.forEach(function (v, k) {
    if (v.fuente === 'inventario') hoja.getRange(1, 10 + k).setBackground('#274e13');
  });

  if (filas.length) {
    var rango = hoja.getRange(2, 1, filas.length, ancho);
    rango.setValues(filas).setVerticalAlignment('top').setWrap(true);
    rango.setBackgrounds(colores);
    // Número de fila con vínculo al registro en el Kardex
    hoja.getRange(2, 1, filas.length, 1).setRichTextValues(filas.map(function (f, i) {
      return [SpreadsheetApp.newRichTextValue().setText(String(f[0])).setLinkUrl(enlaces[i]).build()];
    }));
    hoja.getRange(1, 1, filas.length + 1, ancho).createFilter();
  }
  hoja.setFrozenRows(1);
  hoja.setFrozenColumns(4);
  hoja.setColumnWidth(1, 70);
  hoja.setColumnWidth(2, 150);
  hoja.setColumnWidth(3, 200);
  hoja.setColumnWidth(4, 150);
  hoja.setColumnWidths(5, 2, 110);
  hoja.setColumnWidth(7, 85);
  hoja.setColumnWidths(8, 2, 60);
  hoja.setColumnWidths(10, VALIDACIONES.length, 230);
}

function escribirResumen_(kardex, cfg, inventario, total, conteo, porValidacion) {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_RESUMEN) || libro.insertSheet(HOJA_RESUMEN, 1);
  hoja.clear();
  var zona = Session.getScriptTimeZone();
  var filas = [
    ['Validación del Kardex Casas Upgrade', '', '', ''],
    ['Fecha de ejecución', Utilities.formatDate(new Date(), zona, 'dd/MM/yyyy HH:mm'), '', ''],
    ['Kardex validado', kardex.getName() + ' (pestaña ' + cfg.hojaKardex + ')', '', ''],
    ['Inventario', inventario ? inventario.nombre + ' · ' + inventario.filas + ' lotes' :
      'No configurado: las validaciones de inventario salen como N/A', '', ''],
    ['Registros con caso', total, '', ''],
    ['Sin observaciones', conteo.OK, '', ''],
    ['Con aviso', conteo.AVISO, '', ''],
    ['Con error', conteo.ERROR, '', ''],
    ['', '', '', ''],
    ['Validación', 'Errores', 'Avisos', 'No aplica']
  ];
  VALIDACIONES.forEach(function (v) {
    var c = porValidacion[v.id];
    filas.push([v.titulo, c.ERROR, c.AVISO, c['N/A']]);
  });
  hoja.getRange(1, 1, filas.length, 4).setValues(filas);
  hoja.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  hoja.getRange(2, 1, 7, 1).setFontWeight('bold');
  hoja.getRange(6, 2).setBackground(COLORES.OK);
  hoja.getRange(7, 2).setBackground(COLORES.AVISO);
  hoja.getRange(8, 2).setBackground(COLORES.ERROR);
  hoja.getRange(10, 1, 1, 4).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
  hoja.getRange(11, 2, VALIDACIONES.length, 1).setBackground(COLORES.ERROR);
  hoja.getRange(11, 3, VALIDACIONES.length, 1).setBackground(COLORES.AVISO);
  hoja.setColumnWidth(1, 380);
  hoja.setColumnWidths(2, 3, 110);
}

/* ------------------------------ Ejecución programada ------------------------------ */

function programarValidacionDiaria() {
  quitarValidacionProgramada();
  ScriptApp.newTrigger('validarKardex').timeBased().everyDays(1).atHour(7).create();
  SpreadsheetApp.getActiveSpreadsheet().toast('El Kardex se validará todos los días alrededor de las 7:00.', 'Programado', 6);
}

function quitarValidacionProgramada() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'validarKardex') ScriptApp.deleteTrigger(t);
  });
}
