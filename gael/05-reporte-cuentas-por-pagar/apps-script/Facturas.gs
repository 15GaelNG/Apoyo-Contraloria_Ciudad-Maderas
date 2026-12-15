/**
 * ============================================================
 *  REPORTE DE CUENTAS POR PAGAR — Validador de facturas (CFDI)
 *  Ciudad Maderas · Control Interno → Contraloría (Comisiones)
 *  Elaboró: Jesús Gael Núñez Gutiérrez
 * ------------------------------------------------------------
 *  1. El especialista selecciona los XML que descargó (Internomex, Sindicato, etc.).
 *  2. Se leen UUID, serie, folio, RFC emisor/receptor, total y fecha.
 *  3. Se consulta el estatus en el SAT (mismo servicio que la página del código QR).
 *  4. Se busca la solicitud en el Drive (empresa + monto, o UUID ya registrado).
 *  5. Con un clic se registra en el Drive: CARGADA, NO. FACTURA y FECHA DE CARGA.
 *  No lee el correo de nadie: solo los archivos que el usuario elige.
 * ============================================================
 */

var SAT_URL = 'https://consultaqr.facturaelectronica.sat.gob.mx/ConsultaCFDIService.svc';
var HOJA_VALIDACION = 'VALIDACION_FACTURAS';

/* ---------------------------- funciones puras ---------------------------- */

/** Lee un XML de CFDI (3.3 o 4.0) y devuelve sus datos principales. */
function cxfParsearXml(texto, nombreArchivo) {
  texto = String(texto || '');
  function etiqueta(nombre) {
    var m = texto.match(new RegExp('<(?:[A-Za-z0-9]+:)?' + nombre + '\\b([^>]*)>', 'i'));
    return m ? m[1] : '';
  }
  function atributo(fragmento, nombre) {
    var m = fragmento.match(new RegExp('\\s' + nombre + '\\s*=\\s*"([^"]*)"'));
    return m ? m[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&apos;/g, "'") : '';
  }
  var comp = etiqueta('Comprobante'), emi = etiqueta('Emisor'), rec = etiqueta('Receptor'), tfd = etiqueta('TimbreFiscalDigital');
  var f = {
    archivo: nombreArchivo || '',
    version: atributo(comp, 'Version'),
    serie: atributo(comp, 'Serie'),
    folio: atributo(comp, 'Folio'),
    fecha: atributo(comp, 'Fecha'),
    total: atributo(comp, 'Total'),
    subtotal: atributo(comp, 'SubTotal'),
    moneda: atributo(comp, 'Moneda') || 'MXN',
    tipo: atributo(comp, 'TipoDeComprobante'),
    metodoPago: atributo(comp, 'MetodoPago'),
    sello8: atributo(comp, 'Sello').slice(-8),
    rfcEmisor: atributo(emi, 'Rfc'),
    nombreEmisor: atributo(emi, 'Nombre'),
    rfcReceptor: atributo(rec, 'Rfc'),
    nombreReceptor: atributo(rec, 'Nombre'),
    uuid: atributo(tfd, 'UUID').toUpperCase(),
    fechaTimbrado: atributo(tfd, 'FechaTimbrado')
  };
  f.error = !comp ? 'No es un XML de factura (CFDI).' : (!f.uuid ? 'La factura no está timbrada (no tiene UUID).' : '');
  return f;
}

/** Texto que va en NO. FACTURA: "IC - 2966", o el folio, o el UUID si no hay folio. */
function cxfNoFactura(f) {
  if (f.serie && f.folio) return f.serie + ' - ' + f.folio;
  return f.folio || f.uuid;
}

/** Expresión impresa (la misma que trae el código QR de la factura). */
function cxfExpresionImpresa(f, totalSeisDecimales) {
  var tt = totalSeisDecimales ? Number(f.total).toFixed(6) : f.total;
  return '?re=' + f.rfcEmisor + '&rr=' + f.rfcReceptor + '&tt=' + tt + '&id=' + f.uuid;
}

/** Interpreta la respuesta del SAT. */
function cxfInterpretarSat(xml) {
  function tag(n) { var m = String(xml || '').match(new RegExp('<(?:[A-Za-z0-9]+:)?' + n + '>([^<]*)<')); return m ? m[1].trim() : ''; }
  return { codigo: tag('CodigoEstatus'), estado: tag('Estado'), cancelable: tag('EsCancelable'),
           estatusCancelacion: tag('EstatusCancelacion'), efos: tag('ValidacionEFOS') };
}

/**
 * Busca la solicitud que corresponde a la factura.
 * filas: [{hoja, fila, datos:[20 columnas]}]
 * Orden: 1) solicitudes que ya tienen esta factura (UUID o NO. FACTURA); 2) misma empresa y mismo monto sin factura.
 */
function cxfBuscarSolicitud(f, filas) {
  var C = CXP.COL, nf = cxpNormalizar(cxfNoFactura(f)), uuid = f.uuid, total = Number(f.total);
  var empresa = cxpNormalizar(f.rfcReceptor).slice(0, 3);
  var emisor = cxpNormalizar(f.nombreEmisor).split(' ')[0] || '';
  var yaRegistradas = [], candidatas = [];
  filas.forEach(function (x) {
    var d = x.datos, crudo = String(d[C.NO_FACTURA] || '').trim().toUpperCase();
    var fac = cxpNormalizar(crudo).replace(/\s*-\s*/g, ' - ');
    if (crudo && (crudo === uuid || fac === nf.replace(/\s*-\s*/g, ' - '))) { yaRegistradas.push(x); return; }
    var mismoMonto = Math.abs(cxpNumero(d[C.CANTIDAD]) - total) <= 0.01;
    var mismaEmpresa = cxpNormalizar(d[C.EMPRESA]).slice(0, 3) === empresa;
    var sinFactura = !String(d[C.NO_FACTURA] || '').trim();
    if (mismoMonto && mismaEmpresa && sinFactura) candidatas.push(x);
  });
  if (candidatas.length > 1 && emisor) {
    var porEmisor = candidatas.filter(function (x) { return cxpNormalizar(x.datos[C.PROVEEDOR]).indexOf(emisor) >= 0; });
    if (porEmisor.length) candidatas = porEmisor;
  }
  return { yaRegistradas: yaRegistradas, candidatas: candidatas };
}

/** Arma el resultado final de una factura (texto y si se puede registrar). */
function cxfResultado(f, sat, busqueda) {
  var C = CXP.COL, r = { factura: f, sat: sat, solicitud: '', hoja: '', fila: '', accion: '', mensaje: '', ok: false, registrable: false };
  if (f.error) { r.mensaje = f.error; return r; }
  var vigente = sat && /vigente/i.test(sat.estado);
  if (sat && sat.estado && !vigente) { r.mensaje = 'En el SAT aparece como: ' + sat.estado + '. No la cargues.'; return r; }
  if (busqueda.yaRegistradas.length) {
    var x = busqueda.yaRegistradas[0], montoDrive = cxpNumero(x.datos[C.CANTIDAD]);
    r.solicitud = busqueda.yaRegistradas.map(function (y) { return y.datos[C.SOLICITUD]; }).join(', ');
    r.hoja = x.hoja; r.fila = x.fila;
    var regUuid = String(x.datos[C.NO_FACTURA]).trim().toUpperCase() === f.uuid && cxfNoFactura(f) !== f.uuid;
    if (busqueda.yaRegistradas.length === 1 && Math.abs(montoDrive - Number(f.total)) > 0.01) {
      r.mensaje = 'Ya está registrada en la solicitud ' + r.solicitud + ', pero el monto no coincide (Drive ' + montoDrive.toFixed(2) + ' contra factura ' + Number(f.total).toFixed(2) + ').';
      return r;
    }
    r.ok = !!vigente || !sat || !sat.estado;
    if (regUuid) { r.accion = 'CAMBIAR_UUID_POR_FOLIO'; r.registrable = true; r.mensaje = 'Registrada con el UUID; se puede cambiar por el folio ' + cxfNoFactura(f) + '.'; }
    else r.mensaje = 'Correcta: ya está registrada en la solicitud ' + r.solicitud + '.';
    return r;
  }
  if (busqueda.candidatas.length === 1) {
    var c = busqueda.candidatas[0];
    r.solicitud = c.datos[C.SOLICITUD]; r.hoja = c.hoja; r.fila = c.fila;
    r.ok = true; r.registrable = true; r.accion = 'REGISTRAR';
    r.mensaje = 'Coincide con la solicitud ' + r.solicitud + ' (' + c.datos[C.EMPRESA] + ', ' + Number(f.total).toFixed(2) + ').';
    return r;
  }
  if (busqueda.candidatas.length > 1) {
    r.solicitud = busqueda.candidatas.map(function (y) { return y.datos[C.SOLICITUD]; }).join(', ');
    r.mensaje = 'Hay ' + busqueda.candidatas.length + ' solicitudes con la misma empresa y monto: ' + r.solicitud + '. Regístrala a mano en la correcta.';
    return r;
  }
  r.mensaje = 'No se encontró una solicitud sin factura con la misma empresa (' + f.rfcReceptor.slice(0, 3) + ') y monto ' + Number(f.total).toFixed(2) +
              '. Si la factura cubre varias solicitudes (por ejemplo Sindicato), regístrala a mano.';
  return r;
}

/* ---------------------------- Apps Script ---------------------------- */

function abrirValidadorFacturas() {
  var t = HtmlService.createTemplateFromFile('VentanaFacturas');
  t.codigoCliente = [cxfParsearXml].map(String).join('\n');
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(900).setHeight(620), 'Validar facturas (XML) contra el SAT y el Drive');
}

/** Consulta el estatus de la factura en el SAT. */
function consultarSat_(f) {
  function llamar(expresion) {
    var cuerpo = '<?xml version="1.0" encoding="utf-8"?>' +
      '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/" xmlns:tem="http://tempuri.org/">' +
      '<soapenv:Header/><soapenv:Body><tem:Consulta><tem:expresionImpresa><![CDATA[' + expresion + ']]></tem:expresionImpresa>' +
      '</tem:Consulta></soapenv:Body></soapenv:Envelope>';
    var resp = UrlFetchApp.fetch(SAT_URL, {
      method: 'post', contentType: 'text/xml; charset=utf-8', payload: cuerpo, muteHttpExceptions: true,
      headers: { SOAPAction: 'http://tempuri.org/IConsultaCFDIService/Consulta' }
    });
    if (resp.getResponseCode() !== 200) throw new Error('El SAT respondió ' + resp.getResponseCode());
    return cxfInterpretarSat(resp.getContentText());
  }
  try {
    var r = llamar(cxfExpresionImpresa(f, false));
    if (/no encontrado/i.test(r.estado)) {
      var r6 = llamar(cxfExpresionImpresa(f, true));
      if (!/no encontrado/i.test(r6.estado)) r = r6;
    }
    return r;
  } catch (e) {
    return { codigo: '', estado: '', error: 'No se pudo consultar el SAT: ' + e.message };
  }
}

/** Filas de la hoja del año de la factura y del año anterior. */
function filasParaFacturas_(anios) {
  var out = [];
  anios.forEach(function (anio) {
    var h = hojaAnio_(anio);
    if (!h) return;
    leerHojaAnio_(h).forEach(function (d, i) { out.push({ hoja: String(anio), fila: CXP.FILA_ENCABEZADO + 1 + i, datos: d }); });
  });
  return out;
}

/** Valida la lista de facturas que mandó el diálogo. No escribe en el Drive. */
function validarFacturas(facturas) {
  var anios = {};
  facturas.forEach(function (f) { var a = Number(String(f.fecha).slice(0, 4)) || new Date().getFullYear(); anios[a] = 1; anios[a - 1] = 1; });
  var filas = filasParaFacturas_(Object.keys(anios).map(Number).sort());
  var resultados = facturas.map(function (f) {
    var sat = f.error ? null : consultarSat_(f);
    var r = cxfResultado(f, sat, cxfBuscarSolicitud(f, filas));
    if (sat && sat.error) r.mensaje = sat.error + ' ' + r.mensaje;
    return r;
  });
  registrarValidacion_(resultados);
  return resultados;
}

/** Guarda la evidencia de cada validación. */
function registrarValidacion_(resultados) {
  var h = asegurarHoja_(HOJA_VALIDACION, ['FECHA', 'USUARIO', 'ARCHIVO', 'NO. FACTURA', 'UUID', 'EMISOR', 'RECEPTOR', 'TOTAL', 'FECHA FACTURA',
                                          'ESTADO SAT', 'CÓDIGO SAT', 'EFOS', 'SOLICITUD', 'RESULTADO'], false);
  var ahora = Utilities.formatDate(new Date(), ZONA, 'dd-MM-yyyy HH:mm'), usuario = Session.getActiveUser().getEmail() || 'usuario';
  var filas = resultados.map(function (r) {
    var f = r.factura, s = r.sat || {};
    return [ahora, usuario, f.archivo, cxfNoFactura(f), f.uuid, f.rfcEmisor + ' ' + f.nombreEmisor, f.rfcReceptor + ' ' + f.nombreReceptor,
            Number(f.total) || '', String(f.fecha).slice(0, 10), s.estado || '', s.codigo || '', s.efos || '', String(r.solicitud), r.mensaje];
  });
  if (filas.length) h.getRange(h.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
}

/** Registra en el Drive las facturas que el usuario marcó. Solo llena celdas vacías (o cambia UUID por folio). */
function registrarFacturas(seleccion) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('Otra persona está guardando en este momento. Intenta en un minuto.');
  try {
    var C = CXP.COL, hoy = hoyTexto_(), hechas = 0, omitidas = [];
    seleccion.forEach(function (r) {
      var h = hojaAnio_(r.hoja);
      if (!h) { omitidas.push(r.factura.uuid + ': no existe la hoja ' + r.hoja); return; }
      var filasDestino = [];
      if (r.accion === 'CAMBIAR_UUID_POR_FOLIO') {
        // Todas las solicitudes que tengan este UUID en NO. FACTURA
        leerHojaAnio_(h).forEach(function (d, i) { if (String(d[C.NO_FACTURA]).trim().toUpperCase() === r.factura.uuid) filasDestino.push(CXP.FILA_ENCABEZADO + 1 + i); });
      } else filasDestino.push(Number(r.fila));
      filasDestino.forEach(function (fila) {
        var rango = h.getRange(fila, 1, 1, CXP.TOTAL_COLUMNAS), d = rango.getValues()[0];
        if (String(d[C.SOLICITUD]) !== String(r.solicitud).split(',')[0].trim() && r.accion === 'REGISTRAR') { omitidas.push(r.factura.uuid + ': la fila cambió, vuelve a validar'); return; }
        var nf = cxfNoFactura(r.factura);
        var facActual = String(d[C.NO_FACTURA]).trim();
        if (r.accion === 'REGISTRAR' && facActual) { omitidas.push(d[C.SOLICITUD] + ': ya tenía NO. FACTURA'); return; }
        h.getRange(fila, C.NO_FACTURA + 1).setNumberFormat('@').setValue(nf).setNote('Validada en el SAT y registrada el ' + hoy + ' (UUID ' + r.factura.uuid + ')');
        if (!String(d[C.ESTATUS]).trim()) h.getRange(fila, C.ESTATUS + 1).setValue('CARGADA');
        if (!String(d[C.FECHA_CARGA]).trim()) h.getRange(fila, C.FECHA_CARGA + 1).setNumberFormat('@').setValue(hoy);
        hechas++;
      });
    });
    return { registradas: hechas, omitidas: omitidas };
  } finally { lock.releaseLock(); }
}

/** Prueba de conexión con el SAT (se puede correr desde el editor). */
function probarConexionSat() {
  // Datos de ejemplo: reemplázalos por los de una factura real antes de ejecutar (no se suben datos reales al repositorio).
  var f = { rfcEmisor: 'RFC_EMISOR', rfcReceptor: 'RFC_RECEPTOR', total: '0.00', uuid: '00000000-0000-0000-0000-000000000000', sello8: 'XXXXXXXX' };
  var r = consultarSat_(f);
  Logger.log(JSON.stringify(r));
  return r;
}

if (typeof module !== 'undefined') {
  module.exports = { cxfParsearXml: cxfParsearXml, cxfNoFactura: cxfNoFactura, cxfExpresionImpresa: cxfExpresionImpresa,
                     cxfInterpretarSat: cxfInterpretarSat, cxfBuscarSolicitud: cxfBuscarSolicitud, cxfResultado: cxfResultado };
}
