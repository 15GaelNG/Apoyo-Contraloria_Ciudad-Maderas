/**
 * ============================================================
 *  REPORTE DE CUENTAS POR PAGAR — Núcleo (reglas de negocio)
 *  Ciudad Maderas · Control Interno → Contraloría (Comisiones)
 *  Elaboró: Jesús Gael Núñez Gutiérrez
 * ------------------------------------------------------------
 *  Aquí viven las reglas para convertir una fila de la
 *  exportación de Cuentas por pagar (CxP) en una fila del
 *  Drive "SEGUIMIENTO DE FACTURAS TERRENOS".
 *  No usa SpreadsheetApp: se puede probar fuera de Google.
 * ============================================================
 */

var CXP = {
  // Columnas del Drive (A..T). El índice es la posición (0 = A).
  COL: {
    MES: 0, SOLICITUD: 1, PROYECTO: 2, TIPO: 3, SERVICIO: 4, PROVEEDOR: 5,
    EMPRESA: 6, CONCEPTO: 7, FECHA_SOLICITUD: 8, CAPTURISTA: 9, CANTIDAD: 10,
    MONEDA: 11, FORMA_PAGO: 12, FECHA_PAGO: 13, JUSTIFICACION: 14,
    FECHA_DISPERSION: 15, COMENTARIOS: 16, ESTATUS: 17, NO_FACTURA: 18, FECHA_CARGA: 19
  },
  TOTAL_COLUMNAS: 20,
  FILA_ENCABEZADO: 5,          // los encabezados están en la fila 5; los datos empiezan en la 6
  DEPARTAMENTO: 'CONTRALORIA', // filtro de la exportación de CxP
  MESES: ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO',
          'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'],

  // Valores que ya existen en el Drive. Lo que no esté aquí se marca para revisar.
  CONOCIDOS: {
    PROYECTO: ['COMERCIALIZACION'],
    TIPO: ['VALIDACION DE COMISIONES', 'VALIDACION DE COMISIONES EXTEMPORANEA',
           'SOLICITUD DE RECURSO', 'RETENCION DE NOMINA PENSION ALIMENTICIA'],
    SERVICIO: ['TERRENOS WOOD CITY', 'TERRENOS', 'UPGRADE', 'CASAS PREMIUM', 'OOAM',
               'SEGURO MADERAS', 'MEMORIAL MADERAS', 'CASAS PREMIUM WOOD CITY',
               'A CUENTA DE COMISIONES', 'MADERAS REWARDS', 'MADERAS FLEX',
               'CASAS PREMIUM VENTAS', 'MANTENIMIENTO', 'SALES FORCE', 'PREDIALES GPH'],
    CONCEPTO: ['PAGO EN DOLARES', 'REMANENTE', 'SINDICATO', 'FACTURA', 'IAS', 'PENSION',
               'SINDICATO APOYO', 'ARQ RIGEL SILVA', 'REMANENTE APOYO', 'PAGO EN EFECTIVO',
               'IAS APOYO', 'BONO DE RECOMPENSA', 'FACTURA APOYO', 'COMISION BANCARIA']
  },

  // Equivalencias iniciales (se copian a la hoja CAT_EQUIVALENCIAS la primera vez).
  // [CAMPO, VALOR EN CxP, VALOR EN DRIVE, SERVICIO A USAR (opcional), NOTA]
  EQUIVALENCIAS_INICIALES: [
    ['CONCEPTO', 'PENSIÓN', 'PENSION', '', 'Acento'],
    ['CONCEPTO', 'PENSIONES', 'PENSION', '', 'Plural'],
    ['CONCEPTO', 'FACTURAS', 'FACTURA', '', 'Plural'],
    ['CONCEPTO', 'REMENTE', 'REMANENTE', '', 'Error de captura'],
    ['CONCEPTO', 'REMANENTE APOYOS', 'REMANENTE APOYO', '', 'Plural'],
    ['CONCEPTO', 'SINDICATO APOYOS', 'SINDICATO APOYO', '', 'Plural'],
    ['CONCEPTO', 'APOYOS SINDICATO', 'SINDICATO APOYO', '', 'Orden de palabras'],
    ['CONCEPTO', 'ARQ RIGEL', 'ARQ RIGEL SILVA', '', 'Confirmado por Víctor (01-dic-2026)'],
    ['CONCEPTO', 'MADERAS REWARDS', 'REMANENTE', 'MADERAS REWARDS', 'En CxP el servicio viene como TERRENOS'],
    ['SERVICIO', 'CASAS WOOD CITY', 'CASAS PREMIUM WOOD CITY', '', ''],
    ['SERVICIO', 'MTTO', 'MANTENIMIENTO', '', 'Abreviatura'],
    ['SERVICIO', 'SALESFORCE', 'SALES FORCE', '', ''],
    ['PROYECTO', 'MEMORIAL MADERAS', 'COMERCIALIZACION', 'MEMORIAL MADERAS', 'El proyecto va como servicio']
  ]
};

/** Quita acentos, espacios dobles y espacios al inicio/fin; pasa a mayúsculas. */
function cxpNormalizar(texto) {
  if (texto === null || texto === undefined) return '';
  return String(texto)
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

/** "2026-11-25" o "2026-11-25 04:53:43" → "25-11-2026". Si ya viene dd-mm-aaaa la deja igual. */
function cxpFechaDrive(valor) {
  if (!valor) return '';
  var s = String(valor).trim();
  if (/^(NA|N\/A|-)$/i.test(s)) return '';
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/);
  if (m) return ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) + '-' + m[3];
  return s;
}

/** Convierte "dd-mm-aaaa" a objeto Date (o null). */
function cxpFechaADate(texto) {
  var m = String(texto || '').trim().match(/^(\d{2})-(\d{2})-(\d{4})/);
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
}

/** Número desde "1,234.56", " $ 1.234,56 " o un número. */
function cxpNumero(valor) {
  if (typeof valor === 'number') return valor;
  var s = String(valor || '').replace(/[$\s]/g, '');
  if (!s) return 0;
  if (/,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); // formato 1.234,56
  else s = s.replace(/,/g, '');                                         // formato 1,234.56
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/** Lector de CSV (respeta comillas y saltos de línea dentro de campos). */
function cxpLeerCsv(texto) {
  texto = String(texto || '').replace(/^\uFEFF/, '');
  var filas = [], fila = [], campo = '', comillas = false;
  for (var i = 0; i < texto.length; i++) {
    var c = texto[i];
    if (comillas) {
      if (c === '"') {
        if (texto[i + 1] === '"') { campo += '"'; i++; } else { comillas = false; }
      } else { campo += c; }
    } else if (c === '"') { comillas = true; }
    else if (c === ',') { fila.push(campo); campo = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && texto[i + 1] === '\n') i++;
      fila.push(campo); filas.push(fila); fila = []; campo = '';
    } else { campo += c; }
  }
  if (campo !== '' || fila.length) { fila.push(campo); filas.push(fila); }
  return filas.filter(function (f) { return f.length > 1 || (f[0] || '').trim() !== ''; });
}

/**
 * Nombres de columna del CxP nuevo (Excel) → nombres que usa esta herramienta
 * (los del CxP anterior, CSV). Así funciona con cualquiera de los dos archivos.
 */
var CXP_ALIAS_COLUMNAS = {
  'USUARIO (CAPTURISTA)': 'CAPTURISTA',
  'F FACTURA': 'FECHA FACTURA',
  'F DISPERSADO': 'FECHA DISPERSION',
  'F CAPTURA': 'FECHA CAPTURA',
  'F COBRO': 'F_COBRO',
  'FORMA DE PAGO': 'FORMA_DE_PAGO',
  'FOLIO FISCAL': 'FOLIO_FISCAL'
};

/** Convierte las filas (CSV o Excel) en objetos {encabezado: valor} y se queda solo con Contraloría. */
function cxpFilasExportacion(filasCsv, departamento) {
  if (!filasCsv.length) return [];
  var enc = filasCsv[0].map(function (h) { var n = cxpNormalizar(h); return CXP_ALIAS_COLUMNAS[n] || n; });
  var obligatorias = ['# SOLICITUD', 'JUSTIFICACION', 'PROVEEDOR', 'CANTIDAD', 'DEPARTAMENTO', 'FECHA FACTURA'];
  obligatorias.forEach(function (o) {
    if (enc.indexOf(o) < 0) throw new Error('El archivo no parece una exportación de Cuentas por pagar: falta la columna "' + o + '".');
  });
  var depto = cxpNormalizar(departamento || CXP.DEPARTAMENTO);
  var out = [];
  for (var i = 1; i < filasCsv.length; i++) {
    var o = {};
    enc.forEach(function (h, j) {
      var v = filasCsv[i][j];
      v = (v === null || v === undefined) ? '' : String(v).trim();
      if (/^(NA|N\/A)$/i.test(v) && h !== 'FOLIO' && h !== 'UUID') v = '';   // el CxP nuevo pone NA en fechas vacías
      o[h] = v;
    });
    if (o['UUID']) o['UUID'] = o['UUID'].toUpperCase();
    if (cxpNormalizar(o['DEPARTAMENTO']) === depto) out.push(o);
  }
  return out;
}

/** Arma el índice de equivalencias {CAMPO|VALOR_NORMALIZADO: {valor, servicio}}. */
function cxpIndiceEquivalencias(filas) {
  var idx = {};
  (filas || []).forEach(function (f) {
    if (!f[0] || !f[1]) return;
    idx[cxpNormalizar(f[0]) + '|' + cxpNormalizar(f[1])] = {
      valor: cxpNormalizar(f[2]), servicio: cxpNormalizar(f[3] || '')
    };
  });
  return idx;
}

/**
 * Regla de comprobación (ESTATUS / NO. FACTURA / FECHA DE CARGA).
 * Devuelve null si todavía no hay comprobación.
 *   - Rosutel: movimiento entre cuentas → N/A, NO TENDRA FACTURA.
 *   - Dólares (Wood City): el invoice va desde la solicitud → CARGADA, INVOICE.
 *   - Efectivo, pensiones e IAS: N/A, NO TENDRA FACTURA (regla del histórico; validar).
 *   - Con folio en CxP: CARGADA. Internomex usa "IC - folio"; los demás, el folio tal cual.
 *   - Sin folio pero con UUID: CARGADA con el folio de otra solicitud que comparta UUID,
 *     o con el UUID si no hay folio (caso Maderas Rewards).
 */
function cxpReglaComprobacion(r, mapaUuidFolio, hoyTexto, extra) {
  extra = extra || {};
  var prov = cxpNormalizar(r['PROVEEDOR']);
  var moneda = cxpNormalizar(r['MONEDA']);
  var forma = cxpNormalizar(r['FORMA_DE_PAGO']);
  var folio = (r['FOLIO'] || '').trim();
  var uuid = (r['UUID'] || '').trim();
  if (/^(NA|N\/A|SF)$/i.test(folio)) folio = '';
  if (/^(NA|N\/A|SF)$/i.test(uuid)) uuid = '';

  if (prov.indexOf('ROSUTEL') >= 0) return { estatus: 'N/A', factura: 'NO TENDRA FACTURA', fecha: 'N/A', regla: 'Rosutel' };
  if (moneda === 'USD' || forma === 'MAN') return { estatus: 'CARGADA', factura: 'INVOICE', fecha: cxpFechaDrive(r['FECHA CAPTURA']), regla: 'Wood City' };
  // Sin factura por naturaleza del pago (regla tomada del histórico 2026 del Drive; validar con Víctor)
  if (forma === 'EFEC') return { estatus: 'N/A', factura: 'NO TENDRA FACTURA', fecha: 'N/A', regla: 'Efectivo' };
  if (extra.tipo === 'RETENCION DE NOMINA PENSION ALIMENTICIA' || ['PENSION', 'IAS', 'IAS APOYO'].indexOf(extra.concepto) >= 0)
    return { estatus: 'N/A', factura: 'NO TENDRA FACTURA', fecha: 'N/A', regla: 'Pensión / IAS' };
  if (!folio && uuid && mapaUuidFolio && mapaUuidFolio[uuid]) folio = mapaUuidFolio[uuid];
  if (folio) {
    var nf = prov.indexOf('INTERNOMEX') >= 0 ? 'IC - ' + folio : folio;
    return { estatus: 'CARGADA', factura: nf, fecha: hoyTexto, regla: 'Factura en CxP' };
  }
  if (uuid) return { estatus: 'CARGADA', factura: uuid, fecha: hoyTexto, regla: 'UUID en CxP' };
  return null;
}

/** Mapa UUID → folio para las facturas que cubren varias solicitudes (Sindicato). */
function cxpMapaUuidFolio(filasCxp) {
  var m = {};
  filasCxp.forEach(function (r) {
    var u = (r['UUID'] || '').trim(), f = (r['FOLIO'] || '').trim();
    if (u && !/^(SF|NA)$/i.test(u) && f && !/^(NA|N\/A)$/i.test(f)) m[u] = f;
  });
  return m;
}

/**
 * Convierte una fila de CxP en una fila del Drive (arreglo de 20 columnas)
 * y devuelve la lista de columnas que hay que revisar.
 */
function cxpMapearFila(r, idxEq, mapaUuidFolio, hoyTexto) {
  var C = CXP.COL;
  var just = String(r['JUSTIFICACION'] || '').trim();
  var p = just.split('||').map(function (x) { return x.trim(); });
  var revisar = [];
  if (p.length < 6) { revisar.push('JUSTIFICACION'); while (p.length < 6) p.push(''); }

  var proyecto = cxpNormalizar(p[0]), tipo = cxpNormalizar(p[2]);
  var servicio = cxpNormalizar(p[3]), concepto = cxpNormalizar(p[4]);

  function aplicar(campo, valor) {
    var e = idxEq[campo + '|' + valor];
    if (e) { if (e.servicio) servicio = e.servicio; return e.valor; }
    return valor;
  }
  proyecto = aplicar('PROYECTO', proyecto);
  concepto = aplicar('CONCEPTO', concepto);
  servicio = aplicar('SERVICIO', servicio);

  if (CXP.CONOCIDOS.PROYECTO.indexOf(proyecto) < 0) revisar.push('PROYECTO');
  if (CXP.CONOCIDOS.TIPO.indexOf(tipo) < 0) revisar.push('TIPO');
  if (CXP.CONOCIDOS.SERVICIO.indexOf(servicio) < 0) revisar.push('SERVICIO');
  if (CXP.CONOCIDOS.CONCEPTO.indexOf(concepto) < 0) revisar.push('CONCEPTO');

  var fFact = cxpFechaDrive(r['FECHA FACTURA']);
  var mesNum = Number(fFact.slice(3, 5));
  var fila = new Array(CXP.TOTAL_COLUMNAS).fill('');
  fila[C.MES] = CXP.MESES[mesNum - 1] || '';
  fila[C.SOLICITUD] = Number(r['# SOLICITUD']) || r['# SOLICITUD'];
  fila[C.PROYECTO] = proyecto;
  fila[C.TIPO] = tipo;
  fila[C.SERVICIO] = servicio;
  fila[C.PROVEEDOR] = String(r['PROVEEDOR'] || '').replace(/\s+/g, ' ').trim();
  fila[C.EMPRESA] = String(r['EMPRESA'] || '').trim();
  fila[C.CONCEPTO] = concepto;
  fila[C.FECHA_SOLICITUD] = fFact;
  fila[C.CAPTURISTA] = String(r['CAPTURISTA'] || '').trim();
  fila[C.CANTIDAD] = cxpNumero(r['CANTIDAD']);
  fila[C.MONEDA] = cxpNormalizar(r['MONEDA']) || 'MXN';
  fila[C.FORMA_PAGO] = cxpNormalizar(r['FORMA_DE_PAGO']);
  fila[C.FECHA_PAGO] = cxpFechaDrive(p[5]);
  fila[C.JUSTIFICACION] = just;
  fila[C.FECHA_DISPERSION] = cxpFechaDrive(r['FECHA DISPERSION']);

  var comp = cxpReglaComprobacion(r, mapaUuidFolio, hoyTexto, { tipo: tipo, concepto: concepto });
  if (comp) {
    fila[C.ESTATUS] = comp.estatus;
    fila[C.NO_FACTURA] = comp.factura;
    fila[C.FECHA_CARGA] = comp.fecha;
  }
  return { fila: fila, revisar: revisar, comprobacion: comp };
}

/**
 * Compara la exportación de CxP contra las filas del Drive y decide qué hacer.
 * filasDrive: arreglo de filas (20 columnas) tal como están en la hoja.
 * Devuelve { nuevas:[{fila,revisar}], actualizaciones:[{indice, cambios:{col:valor}}], resumen }.
 * Nunca sobrescribe una celda que ya tenga dato en el Drive.
 */
function cxpPlanImportacion(filasCxp, filasDrive, filasEquivalencias, hoyTexto) {
  var C = CXP.COL;
  var idxEq = cxpIndiceEquivalencias(filasEquivalencias && filasEquivalencias.length ? filasEquivalencias : CXP.EQUIVALENCIAS_INICIALES);
  var mapaUF = cxpMapaUuidFolio(filasCxp);
  var porSolicitud = {};
  filasDrive.forEach(function (f, i) {
    var s = String(f[C.SOLICITUD]).trim();
    if (s) porSolicitud[s] = i;
  });

  var nuevas = [], actualizaciones = [], vistas = {};
  var resumen = { leidas: filasCxp.length, nuevas: 0, conRevision: 0, actualizadas: 0, comprobadas: 0, sinCambios: 0, porDispersar: 0 };

  filasCxp.forEach(function (r) {
    var sol = String(r['# SOLICITUD']).trim();
    if (!sol || vistas[sol]) return;
    vistas[sol] = true;
    var m = cxpMapearFila(r, idxEq, mapaUF, hoyTexto);
    if (!m.fila[C.FECHA_DISPERSION]) resumen.porDispersar++;

    if (porSolicitud[sol] === undefined) {
      nuevas.push({ fila: m.fila, revisar: m.revisar });
      resumen.nuevas++;
      if (m.revisar.length) resumen.conRevision++;
      return;
    }
    var idx = porSolicitud[sol], actual = filasDrive[idx], cambios = {};
    function vacia(col) { return String(actual[col] === undefined ? '' : actual[col]).trim() === ''; }
    if (vacia(C.FECHA_DISPERSION) && m.fila[C.FECHA_DISPERSION]) cambios[C.FECHA_DISPERSION] = m.fila[C.FECHA_DISPERSION];
    if (vacia(C.ESTATUS) && m.comprobacion) {
      cambios[C.ESTATUS] = m.fila[C.ESTATUS];
      if (vacia(C.NO_FACTURA)) cambios[C.NO_FACTURA] = m.fila[C.NO_FACTURA];
      if (vacia(C.FECHA_CARGA)) cambios[C.FECHA_CARGA] = m.fila[C.FECHA_CARGA];
      resumen.comprobadas++;
    }
    if (Object.keys(cambios).length) { actualizaciones.push({ indice: idx, solicitud: sol, cambios: cambios }); resumen.actualizadas++; }
    else resumen.sinCambios++;
  });
  return { nuevas: nuevas, actualizaciones: actualizaciones, resumen: resumen };
}

/**
 * Cuadre del mes: cruza por número de solicitud.
 * mes: 1..12, anio: 2026. Usa la FECHA FACTURA de CxP (mismo filtro que el sistema)
 * y la columna MES del Drive.
 */
function cxpCuadreMes(filasCxp, filasDrive, mes, anio) {
  var C = CXP.COL, nombreMes = CXP.MESES[mes - 1];
  var cxp = {}, drive = {};
  filasCxp.forEach(function (r) {
    var f = cxpFechaDrive(r['FECHA FACTURA']);
    if (Number(f.slice(3, 5)) === mes && Number(f.slice(6, 10)) === anio) cxp[String(r['# SOLICITUD']).trim()] = r;
  });
  filasDrive.forEach(function (f) {
    if (cxpNormalizar(f[C.MES]) === nombreMes && String(f[C.SOLICITUD]).trim()) drive[String(f[C.SOLICITUD]).trim()] = f;
  });
  var res = { coinciden: [], soloCxp: [], soloDrive: [], montoDistinto: [],
              totales: { cxp: { MXN: 0, USD: 0 }, drive: { MXN: 0, USD: 0 } } };
  Object.keys(cxp).forEach(function (s) {
    var r = cxp[s], mon = cxpNormalizar(r['MONEDA']) === 'USD' ? 'USD' : 'MXN', monto = cxpNumero(r['CANTIDAD']);
    res.totales.cxp[mon] += monto;
    if (!drive[s]) { res.soloCxp.push({ solicitud: s, proveedor: r['PROVEEDOR'], capturista: r['CAPTURISTA'], monto: monto, moneda: mon, fecha: cxpFechaDrive(r['FECHA FACTURA']), estatus: r['ESTATUS'] }); return; }
    var md = cxpNumero(drive[s][C.CANTIDAD]);
    if (Math.abs(md - monto) > 0.005) res.montoDistinto.push({ solicitud: s, proveedor: r['PROVEEDOR'], montoCxp: monto, montoDrive: md, moneda: mon });
    else res.coinciden.push(s);
  });
  Object.keys(drive).forEach(function (s) {
    var f = drive[s], mon = cxpNormalizar(f[C.MONEDA]) === 'USD' ? 'USD' : 'MXN', monto = cxpNumero(f[C.CANTIDAD]);
    res.totales.drive[mon] += monto;
    if (!cxp[s]) res.soloDrive.push({ solicitud: s, proveedor: f[C.PROVEEDOR], capturista: f[C.CAPTURISTA], monto: monto, moneda: mon, fecha: f[C.FECHA_SOLICITUD], estatus: f[C.ESTATUS] });
  });
  return res;
}

/** Pendientes de comprobación: sin ESTATUS, con días desde la dispersión. */
function cxpPendientes(filasDrive, hoy) {
  var C = CXP.COL, out = [];
  filasDrive.forEach(function (f) {
    if (!String(f[C.SOLICITUD]).trim()) return;
    if (String(f[C.ESTATUS] || '').trim() !== '') return;
    var fd = cxpFechaADate(f[C.FECHA_DISPERSION]);
    var dias = fd ? Math.floor((hoy - fd) / 86400000) : '';
    out.push([f[C.SOLICITUD], f[C.MES], f[C.PROVEEDOR], f[C.EMPRESA], f[C.CONCEPTO], cxpNumero(f[C.CANTIDAD]),
              f[C.MONEDA], f[C.FECHA_DISPERSION], dias, f[C.CAPTURISTA]]);
  });
  out.sort(function (a, b) { return (b[8] || 0) - (a[8] || 0); });
  return out;
}

// Permite probar este archivo con Node.js (no afecta a Apps Script).
if (typeof module !== 'undefined') {
  module.exports = { CXP: CXP, cxpNormalizar: cxpNormalizar, cxpFechaDrive: cxpFechaDrive, cxpNumero: cxpNumero,
    cxpLeerCsv: cxpLeerCsv, cxpFilasExportacion: cxpFilasExportacion, cxpPlanImportacion: cxpPlanImportacion,
    cxpCuadreMes: cxpCuadreMes, cxpPendientes: cxpPendientes, cxpMapearFila: cxpMapearFila,
    cxpIndiceEquivalencias: cxpIndiceEquivalencias, cxpMapaUuidFolio: cxpMapaUuidFolio };
}
