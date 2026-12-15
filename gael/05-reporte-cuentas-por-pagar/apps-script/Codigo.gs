/**
 * ============================================================
 *  REPORTE DE CUENTAS POR PAGAR — Menú y hojas
 *  Ciudad Maderas · Control Interno → Contraloría (Comisiones)
 *  Elaboró: Jesús Gael Núñez Gutiérrez
 * ------------------------------------------------------------
 *  Menú "Cuentas por pagar" del Sheet SEGUIMIENTO DE FACTURAS:
 *   1. Importar exportación de CxP
 *   2. Cuadre del mes
 *   3. Pendientes de comprobación
 *   4. Catálogo de equivalencias
 * ============================================================
 */

var HOJA_CXP = '_CXP_ULTIMA';
var HOJA_BITACORA = '_BITACORA_IMPORTACION';
var HOJA_EQUIV = 'CAT_EQUIVALENCIAS';
var HOJA_CUADRE = 'CUADRE';
var HOJA_PENDIENTES = 'PENDIENTES';
var COLOR_REVISAR = '#FFF2CC';   // amarillo suave: dato que hay que revisar
var COLOR_ENCABEZADO = '#1F3864'; // azul marino
var ZONA = 'America/Mexico_City';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cuentas por pagar')
    .addItem('1. Importar exportación de CxP…', 'abrirImportador')
    .addItem('2. Cuadre del mes…', 'abrirCuadre')
    .addItem('3. Pendientes de comprobación', 'generarPendientes')
    .addItem('4. Validar facturas (XML)…', 'abrirValidadorFacturas')
    .addItem('5. Datos para el reporte mensual…', 'abrirDatosReporte')
    .addSeparator()
    .addItem('Catálogo de equivalencias', 'abrirEquivalencias')
    .addItem('Ayuda', 'mostrarAyuda')
    .addToUi();
}

/* ---------------------------- utilidades ---------------------------- */

function hoyTexto_() { return Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy'); }

/** Lee las filas de datos (desde la fila 6) de la hoja del año. */
function leerHojaAnio_(hoja) {
  var ultima = hoja.getLastRow();
  if (ultima <= CXP.FILA_ENCABEZADO) return [];
  var datos = hoja.getRange(CXP.FILA_ENCABEZADO + 1, 1, ultima - CXP.FILA_ENCABEZADO, CXP.TOTAL_COLUMNAS).getValues();
  // Quita filas vacías al final
  var n = datos.length;
  while (n > 0 && String(datos[n - 1][CXP.COL.SOLICITUD]).trim() === '') n--;
  return datos.slice(0, n).map(function (f) {
    return f.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, ZONA, 'dd-MM-yyyy') : v; });
  });
}

function hojaAnio_(anio) {
  return SpreadsheetApp.getActive().getSheetByName(String(anio));
}

function filasEquivalencias_() {
  var h = SpreadsheetApp.getActive().getSheetByName(HOJA_EQUIV);
  if (!h || h.getLastRow() < 2) return CXP.EQUIVALENCIAS_INICIALES;
  return h.getRange(2, 1, h.getLastRow() - 1, 5).getValues();
}

function asegurarHoja_(nombre, encabezados, oculta) {
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre, ss.getSheets().length);
    if (encabezados) {
      h.getRange(1, 1, 1, encabezados.length).setValues([encabezados])
        .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COLOR_ENCABEZADO);
      h.setFrozenRows(1);
    }
    if (oculta) h.hideSheet();
  }
  return h;
}

/* ---------------------------- 1. Importador ---------------------------- */

function abrirImportador() {
  var t = HtmlService.createTemplateFromFile('Importador');
  t.codigoCliente = [cxpNormalizar, cxpLeerCsv, cxpFilasExportacion].map(String).join('\n') +
                    '\nvar CXP = ' + JSON.stringify({ DEPARTAMENTO: CXP.DEPARTAMENTO }) + ';' +
                    '\nvar CXP_ALIAS_COLUMNAS = ' + JSON.stringify(CXP_ALIAS_COLUMNAS) + ';';
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(620).setHeight(560), 'Importar exportación de Cuentas por pagar');
}

/** Agrupa las filas de CxP por año (según FECHA FACTURA). */
function agruparPorAnio_(filasCxp) {
  var g = {};
  filasCxp.forEach(function (r) {
    var anio = String(cxpFechaDrive(r['FECHA FACTURA'])).slice(6, 10) || 'SIN AÑO';
    (g[anio] = g[anio] || []).push(r);
  });
  return g;
}

/** Vista previa: no escribe nada. */
function previsualizarImportacion(filasCxp) {
  var grupos = agruparPorAnio_(filasCxp), salida = [];
  Object.keys(grupos).sort().forEach(function (anio) {
    var hoja = hojaAnio_(anio);
    if (!hoja) { salida.push({ anio: anio, error: 'No existe la hoja "' + anio + '"', leidas: grupos[anio].length }); return; }
    var plan = cxpPlanImportacion(grupos[anio], leerHojaAnio_(hoja), filasEquivalencias_(), hoyTexto_());
    var r = plan.resumen; r.anio = anio;
    r.detalleNuevas = plan.nuevas.slice(0, 50).map(function (n) {
      return { solicitud: n.fila[CXP.COL.SOLICITUD], proveedor: n.fila[CXP.COL.PROVEEDOR], cantidad: n.fila[CXP.COL.CANTIDAD],
               moneda: n.fila[CXP.COL.MONEDA], revisar: n.revisar.join(', ') };
    });
    salida.push(r);
  });
  return salida;
}

/** Aplica la importación: agrega filas nuevas y completa las existentes. */
function aplicarImportacion(filasCxp) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('Otra persona está importando en este momento. Intenta en un minuto.');
  try {
    var hoy = hoyTexto_(), usuario = Session.getActiveUser().getEmail() || 'usuario';
    var grupos = agruparPorAnio_(filasCxp), resultados = [];
    var C = CXP.COL;
    Object.keys(grupos).sort().forEach(function (anio) {
      var hoja = hojaAnio_(anio);
      if (!hoja) { resultados.push({ anio: anio, error: 'No existe la hoja "' + anio + '"' }); return; }
      var drive = leerHojaAnio_(hoja);
      var plan = cxpPlanImportacion(grupos[anio], drive, filasEquivalencias_(), hoy);
      var primeraFila = CXP.FILA_ENCABEZADO + 1;

      // a) Completar filas existentes (solo celdas vacías)
      plan.actualizaciones.forEach(function (a) {
        Object.keys(a.cambios).forEach(function (col) {
          var celda = hoja.getRange(primeraFila + a.indice, Number(col) + 1);
          if (Number(col) !== C.CANTIDAD) celda.setNumberFormat('@');
          celda.setValue(a.cambios[col]).setNote('Completado desde CxP el ' + hoy);
        });
      });

      // b) Agregar filas nuevas al final, con el formato de la última fila
      if (plan.nuevas.length) {
        var inicio = primeraFila + drive.length;
        var rango = hoja.getRange(inicio, 1, plan.nuevas.length, CXP.TOTAL_COLUMNAS);
        if (drive.length) hoja.getRange(inicio - 1, 1, 1, CXP.TOTAL_COLUMNAS).copyFormatToRange(hoja, 1, CXP.TOTAL_COLUMNAS, inicio, inicio + plan.nuevas.length - 1);
        // Fechas y textos como texto (igual que en la hoja actual); la cantidad como número
        [C.FECHA_SOLICITUD, C.FECHA_PAGO, C.FECHA_DISPERSION, C.FECHA_CARGA].forEach(function (c) {
          hoja.getRange(inicio, c + 1, plan.nuevas.length, 1).setNumberFormat('@');
        });
        rango.setValues(plan.nuevas.map(function (n) { return n.fila; })).setBackground(null);
        plan.nuevas.forEach(function (n, i) {
          hoja.getRange(inicio + i, C.SOLICITUD + 1).setNote('Agregada desde CxP el ' + hoy);
          n.revisar.forEach(function (campo) {
            var col = C[campo];
            if (col === undefined) return;
            hoja.getRange(inicio + i, col + 1).setBackground(COLOR_REVISAR)
              .setNote('Revisar: el valor de CxP no está en el catálogo. Corrígelo aquí y, si se repite, agrégalo en CAT_EQUIVALENCIAS.');
          });
        });
      }

      // c) Bitácora
      var bit = asegurarHoja_(HOJA_BITACORA, ['FECHA', 'USUARIO', 'HOJA', 'LEÍDAS', 'NUEVAS', 'COMPLETADAS', 'PARA REVISAR', 'SOLICITUDES NUEVAS'], false);
      bit.appendRow([Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy HH:mm'), usuario, anio, plan.resumen.leidas, plan.resumen.nuevas,
                     plan.resumen.actualizadas, plan.resumen.conRevision,
                     plan.nuevas.map(function (n) { return n.fila[C.SOLICITUD]; }).join(', ')]);
      var r = plan.resumen; r.anio = anio; resultados.push(r);
    });

    guardarUltimaExportacion_(filasCxp);
    return resultados;
  } finally { lock.releaseLock(); }
}

/** Guarda la última exportación de CxP (oculta) para el cuadre. */
function guardarUltimaExportacion_(filasCxp) {
  var campos = ['# SOLICITUD', 'FECHA FACTURA', 'PROVEEDOR', 'CAPTURISTA', 'EMPRESA', 'CANTIDAD', 'MONEDA', 'ESTATUS', 'FOLIO', 'UUID', 'FECHA DISPERSION', 'JUSTIFICACION'];
  var h = asegurarHoja_(HOJA_CXP, null, true);
  h.clearContents();
  h.getRange(1, 1, 1, campos.length).setValues([campos]);
  if (filasCxp.length) {
    h.getRange(2, 1, filasCxp.length, campos.length).setNumberFormat('@')
      .setValues(filasCxp.map(function (r) { return campos.map(function (c) { return r[c] || ''; }); }));
  }
  PropertiesService.getDocumentProperties().setProperty('CXP_ULTIMA_FECHA', Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy HH:mm'));
}

function leerUltimaExportacion_() {
  var h = SpreadsheetApp.getActive().getSheetByName(HOJA_CXP);
  if (!h || h.getLastRow() < 2) throw new Error('Primero importa una exportación de CxP (menú Cuentas por pagar → 1).');
  var v = h.getDataRange().getValues(), enc = v[0];
  return v.slice(1).map(function (f) { var o = {}; enc.forEach(function (k, i) { o[k] = String(f[i]); }); return o; });
}

/* ---------------------------- 2. Cuadre ---------------------------- */

function abrirCuadre() {
  var t = HtmlService.createTemplateFromFile('Cuadre');
  t.ultima = PropertiesService.getDocumentProperties().getProperty('CXP_ULTIMA_FECHA') || '';
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(420).setHeight(300), 'Cuadre del mes contra Cuentas por pagar');
}

function generarCuadre(mes, anio) {
  mes = Number(mes); anio = Number(anio);
  var hoja = hojaAnio_(anio);
  if (!hoja) throw new Error('No existe la hoja "' + anio + '".');
  var q = cxpCuadreMes(leerUltimaExportacion_(), leerHojaAnio_(hoja), mes, anio);
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(HOJA_CUADRE) || ss.insertSheet(HOJA_CUADRE);
  h.clear(); h.clearNotes();
  var nombreMes = CXP.MESES[mes - 1];
  var ultima = PropertiesService.getDocumentProperties().getProperty('CXP_ULTIMA_FECHA') || '';
  var filas = [
    ['CUADRE ' + nombreMes + ' ' + anio + ' — Drive contra Cuentas por pagar', '', '', '', ''],
    ['Exportación de CxP usada: ' + ultima + ' · Generado: ' + Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy HH:mm'), '', '', '', ''],
    ['', '', '', '', ''],
    ['MONEDA', 'TOTAL CxP', 'TOTAL DRIVE', 'DIFERENCIA', ''],
    ['MXN', q.totales.cxp.MXN, q.totales.drive.MXN, q.totales.drive.MXN - q.totales.cxp.MXN, ''],
    ['USD', q.totales.cxp.USD, q.totales.drive.USD, q.totales.drive.USD - q.totales.cxp.USD, ''],
    ['', '', '', '', ''],
    ['Solicitudes que coinciden: ' + q.coinciden.length + ' · Faltan en el Drive: ' + q.soloCxp.length +
     ' · Solo en el Drive: ' + q.soloDrive.length + ' · Monto distinto: ' + q.montoDistinto.length, '', '', '', '']
  ];
  h.getRange(1, 1, filas.length, 5).setValues(filas);
  h.getRange(1, 1).setFontSize(14).setFontWeight('bold').setFontColor(COLOR_ENCABEZADO);
  h.getRange(4, 1, 1, 4).setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COLOR_ENCABEZADO);
  h.getRange(5, 2, 2, 3).setNumberFormat('#,##0.00');
  h.getRange(8, 1).setFontWeight('bold');
  var fila = 10;
  function bloque(titulo, enc, datos, nota) {
    h.getRange(fila, 1).setValue(titulo).setFontWeight('bold').setFontSize(11);
    if (nota) h.getRange(fila, 2).setValue(nota).setFontStyle('italic').setFontColor('#666666');
    fila++;
    h.getRange(fila, 1, 1, enc.length).setValues([enc]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COLOR_ENCABEZADO);
    fila++;
    if (datos.length) { h.getRange(fila, 1, datos.length, enc.length).setValues(datos); fila += datos.length; }
    else { h.getRange(fila, 1).setValue('Sin diferencias').setFontColor('#38761D'); fila++; }
    fila++;
  }
  bloque('1. Están en CxP y faltan en el Drive', ['SOLICITUD', 'PROVEEDOR', 'CAPTURISTA', 'MONTO', 'MONEDA', 'FECHA', 'ESTATUS CxP'],
         q.soloCxp.map(function (x) { return [x.solicitud, x.proveedor, x.capturista, x.monto, x.moneda, x.fecha, x.estatus]; }),
         'Se agregan solas con "1. Importar exportación de CxP".');
  bloque('2. Están en el Drive y no en la exportación de CxP', ['SOLICITUD', 'PROVEEDOR', 'CAPTURISTA', 'MONTO', 'MONEDA', 'FECHA', 'ESTATUS DRIVE'],
         q.soloDrive.map(function (x) { return [x.solicitud, x.proveedor, x.capturista, x.monto, x.moneda, x.fecha, x.estatus]; }),
         'Puede ser una solicitud cancelada, aún sin autorizar o con otra fecha en CxP.');
  bloque('3. El monto no coincide', ['SOLICITUD', 'PROVEEDOR', 'MONTO CxP', 'MONTO DRIVE', 'MONEDA'],
         q.montoDistinto.map(function (x) { return [x.solicitud, x.proveedor, x.montoCxp, x.montoDrive, x.moneda]; }), '');
  h.autoResizeColumns(1, 7);
  h.setColumnWidth(1, 110);   // el título no debe ensanchar la columna SOLICITUD
  h.getRange('D:D').setNumberFormat('#,##0.00');
  ss.setActiveSheet(h);
  return { coinciden: q.coinciden.length, soloCxp: q.soloCxp.length, soloDrive: q.soloDrive.length, montoDistinto: q.montoDistinto.length };
}

/* ---------------------------- 3. Pendientes ---------------------------- */

function generarPendientes() {
  var ss = SpreadsheetApp.getActive();
  var anio = new Date().getFullYear();
  var hoja = hojaAnio_(anio) || hojaAnio_(anio - 1);
  var datos = cxpPendientes(leerHojaAnio_(hoja), new Date());
  var h = ss.getSheetByName(HOJA_PENDIENTES) || ss.insertSheet(HOJA_PENDIENTES);
  h.clear();
  var enc = ['SOLICITUD', 'MES', 'PROVEEDOR', 'EMPRESA', 'CONCEPTO', 'CANTIDAD', 'MONEDA', 'FECHA DE DISPERSIÓN', 'DÍAS DESDE LA DISPERSIÓN', 'CAPTURISTA'];
  h.getRange(1, 1).setValue('PENDIENTES DE COMPROBACIÓN — hoja ' + hoja.getName() + ' — ' + Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy HH:mm'))
    .setFontSize(14).setFontWeight('bold').setFontColor(COLOR_ENCABEZADO);
  h.getRange(3, 1, 1, enc.length).setValues([enc]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground(COLOR_ENCABEZADO);
  if (datos.length) {
    h.getRange(4, 1, datos.length, enc.length).setValues(datos);
    h.getRange(4, 6, datos.length, 1).setNumberFormat('#,##0.00');
    var reglas = [
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(20).setBackground('#F4CCCC').setRanges([h.getRange(4, 9, datos.length, 1)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(11, 20).setBackground('#FFF2CC').setRanges([h.getRange(4, 9, datos.length, 1)]).build()
    ];
    h.setConditionalFormatRules(reglas);
  } else h.getRange(4, 1).setValue('No hay solicitudes pendientes de comprobación.');
  h.setFrozenRows(3);
  h.autoResizeColumns(1, enc.length);
  h.setColumnWidth(1, 110);   // el título no debe ensanchar la columna SOLICITUD
  ss.setActiveSheet(h);
}

/* ---------------------------- Catálogo y ayuda ---------------------------- */

function abrirEquivalencias() {
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(HOJA_EQUIV);
  if (!h) {
    h = asegurarHoja_(HOJA_EQUIV, ['CAMPO', 'VALOR EN CxP', 'VALOR EN EL DRIVE', 'SERVICIO A USAR (opcional)', 'NOTA'], false);
    h.getRange(2, 1, CXP.EQUIVALENCIAS_INICIALES.length, 5).setValues(CXP.EQUIVALENCIAS_INICIALES);
    h.getRange(2, 1, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['PROYECTO', 'SERVICIO', 'CONCEPTO'], true).build());
    h.autoResizeColumns(1, 5);
  }
  ss.setActiveSheet(h);
}

function mostrarAyuda() {
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;font-size:13px;line-height:1.5">' +
    '<p><b>1. Importar exportación de CxP</b><br>En Cuentas por pagar ve a Historial → Solicitudes → Proveedor, en Tipo de fecha elige <i>Fecha factura</i>, pon el rango de fechas del mes, da clic en Buscar y luego en Exportar Excel. Aquí selecciona ese archivo (sirve el Excel nuevo o el CSV del sistema anterior). Se agregan las solicitudes que faltan y se completan estatus y factura de las que ya están. Nunca se borra ni se cambia algo que ya escribiste.</p>' +
    '<p><b>2. Cuadre del mes</b><br>Compara el mes del Drive contra la última exportación importada, solicitud por solicitud, con totales en pesos y en dólares por separado.</p>' +
    '<p><b>3. Pendientes de comprobación</b><br>Lista lo que aún no tiene estatus, ordenado por días desde la dispersión (rojo: más de 20 días).</p>' +
    '<p><b>4. Validar facturas (XML)</b><br>Descarga del correo los XML de las facturas (Internomex, Sindicato, etc.) a tu carpeta de Descargas y selecciónalos aquí. La herramienta revisa en el SAT que estén vigentes, busca la solicitud en el Drive por empresa y monto, y con un clic registra CARGADA, NO. FACTURA y fecha. Todo queda en la hoja VALIDACION_FACTURAS.</p>' +
    '<p><b>5. Datos para el reporte mensual</b><br>Elige el mes y descarga el archivo DATOS_REPORTE_CPP. Después abre el Excel REPORTE TOTAL DE PAGOS CPP y da clic en Datos → Actualizar todo: el tablero se llena solo, con pesos y dólares por separado.</p>' +
    '<p><b>Celdas amarillas</b>: valores de CxP que no están en el catálogo. Corrígelos en la hoja y, si se repiten, agrégalos en CAT_EQUIVALENCIAS.</p></div>')
    .setWidth(580).setHeight(540);
  SpreadsheetApp.getUi().showModalDialog(html, 'Ayuda — Cuentas por pagar');
}
