/**
 * ============================================================
 *  REPORTE DE CUENTAS POR PAGAR — Datos para el reporte mensual
 *  Ciudad Maderas · Control Interno → Contraloría (Comisiones)
 *  Elaboró: Jesús Gael Núñez Gutiérrez
 * ------------------------------------------------------------
 *  Arma el archivo DATOS_REPORTE_CPP_AAAA-MM.csv con las solicitudes
 *  del mes elegido (las mismas columnas del Drive). El Excel
 *  "REPORTE TOTAL DE PAGOS CPP" lo toma solo de la carpeta Descargas
 *  y actualiza sus tablas dinámicas: ya no hay que copiar ni ajustar rangos.
 * ============================================================
 */

var RPT_ENCABEZADOS = ['MES', 'No. SOLICITUD', 'PROYECTO / DPTO', 'TIPO DE VALIDACION', 'SERVICIO /PARTIDA', 'PROVEEDOR',
  'EMPRESA', 'CONCEPTO / REGIMEN', 'FECHA DE SOLICITUD', 'CAPTURISTA', 'CANTIDAD', 'MONEDA', 'FORMA DE PAGO',
  'FECHA DE PAGO', 'JUSTIFICACION', 'FECHA DE DISPERSION', 'COMENTARIOS ADICIONALES', 'ESTATUS', 'NO. FACTURA',
  'FECHA DE CARGA', 'AÑO'];

/* ---------------------------- funciones puras ---------------------------- */

/** Filas del mes (1..12) en el orden del Drive, limpias. Devuelve también los totales por moneda. */
function rptFilasMes(filasDrive, mes, anio) {
  var C = CXP.COL, nombreMes = CXP.MESES[mes - 1], filas = [];
  var resumen = { solicitudes: 0, MXN: 0, USD: 0, pagosMXN: 0, pagosUSD: 0, sinConcepto: 0 };
  filasDrive.forEach(function (f) {
    if (cxpNormalizar(f[C.MES]) !== nombreMes || !String(f[C.SOLICITUD]).trim()) return;
    var fila = [];
    for (var c = 0; c < CXP.TOTAL_COLUMNAS; c++) {
      var v = f[c] === null || f[c] === undefined ? '' : f[c];
      if (c === C.CANTIDAD) v = cxpNumero(v);
      else if (c === C.MES || c === C.MONEDA) v = cxpNormalizar(v);
      else v = String(v).replace(/\s+/g, ' ').trim();
      fila.push(v);
    }
    if (fila[C.MONEDA] !== 'USD') fila[C.MONEDA] = 'MXN';
    fila.push(anio);
    filas.push(fila);
    resumen.solicitudes++;
    if (fila[C.MONEDA] === 'USD') { resumen.USD += fila[C.CANTIDAD]; resumen.pagosUSD++; }
    else { resumen.MXN += fila[C.CANTIDAD]; resumen.pagosMXN++; }
    if (!fila[C.CONCEPTO]) resumen.sinConcepto++;
  });
  resumen.MXN = Math.round(resumen.MXN * 100) / 100;
  resumen.USD = Math.round(resumen.USD * 100) / 100;
  return { encabezados: RPT_ENCABEZADOS, filas: filas, resumen: resumen,
           archivo: 'DATOS_REPORTE_CPP_' + anio + '-' + ('0' + mes).slice(-2) + '.csv' };
}

/** Convierte a CSV (UTF-8, separado por comas, con comillas cuando hace falta). */
function rptCsv(encabezados, filas) {
  function celda(v) {
    var s = typeof v === 'number' ? String(v) : String(v === null || v === undefined ? '' : v);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  return [encabezados].concat(filas).map(function (f) { return f.map(celda).join(','); }).join('\r\n') + '\r\n';
}

/* ---------------------------- Apps Script ---------------------------- */

function abrirDatosReporte() {
  var t = HtmlService.createTemplateFromFile('VentanaReporte');
  var hoy = new Date(), mesAnterior = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  t.mesSugerido = hoy.getDate() <= 20 ? mesAnterior.getMonth() + 1 : hoy.getMonth() + 1;
  t.anioSugerido = hoy.getDate() <= 20 ? mesAnterior.getFullYear() : hoy.getFullYear();
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(560).setHeight(470), 'Datos para el reporte mensual');
}

/** Lo llama la ventana: regresa el CSV del mes y su resumen. */
function datosReporte(mes, anio) {
  mes = Number(mes); anio = Number(anio);
  var hoja = hojaAnio_(anio);
  if (!hoja) throw new Error('No existe la hoja ' + anio + ' en este archivo.');
  var r = rptFilasMes(leerHojaAnio_(hoja), mes, anio);
  if (!r.filas.length) throw new Error('La hoja ' + anio + ' no tiene solicitudes de ' + CXP.MESES[mes - 1] + '.');
  return { archivo: r.archivo, csv: rptCsv(r.encabezados, r.filas), resumen: r.resumen, mes: CXP.MESES[mes - 1], anio: anio };
}

if (typeof module !== 'undefined') {
  module.exports = { rptFilasMes: rptFilasMes, rptCsv: rptCsv, RPT_ENCABEZADOS: RPT_ENCABEZADOS };
}
