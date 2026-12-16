/**
 * Estados de cuenta de Neodata (nivel 3 de validación).
 * Neodata exporta el estado de cuenta como HTML con extensión .xls. Este archivo lo lee como texto,
 * obtiene el resumen (capital pagado, traspasos) y los documentos (mensualidades, abonos) y compara
 * contra el Kardex. No usa servicios de Google, para poder probarlo fuera de Apps Script.
 */

/** Validaciones contra los estados de cuenta (se muestran en el panel de la corrida). */
var VALIDACIONES_NEODATA = [
  { id: 'neoContrato', titulo: 'Estado de cuenta del lote origen y del cliente' },
  { id: 'neoAportadoCasa', titulo: 'Aportado casa = capital pagado (Plan Casa)' },
  { id: 'neoAportadoTerreno', titulo: 'Aportado terreno = capital pagado (Plan Lote)' },
  { id: 'neoMsiTotales', titulo: 'MSI totales origen' },
  { id: 'neoMsiCubiertos', titulo: 'MSI cubiertos (mensualidades pagadas)' },
  { id: 'neoPlazo', titulo: 'Plazo total origen' },
  { id: 'neoFecha', titulo: 'Fecha última aportación' },
  { id: 'neoInicio', titulo: 'Inicio de mensualidad = siguiente mensualidad pendiente' },
  { id: 'neoTraspaso', titulo: 'Traspaso interno' }
];

/* ------------------------------------ Lectura ------------------------------------ */

function dineroNeodata_(s) {
  var x = leerNumero_(s);
  return x && !isNaN(x.valor) ? x.valor : 0;
}

/** "19/03/2025" → Date (o null). */
function fechaNeodata_(s) {
  var m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '').trim());
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
}

/** Filas de la tabla HTML como listas de textos (sin celdas vacías). */
function filasHtml_(html) {
  var t = String(html).replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<!--[\s\S]*?-->/g, '');
  var filas = [], reFila = /<tr[^>]*>([\s\S]*?)<\/tr>/gi, f;
  while ((f = reFila.exec(t))) {
    var celdas = [], reCelda = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi, c;
    while ((c = reCelda.exec(f[1]))) {
      var x = decodificarHtml_(c[1].replace(/<[^>]+>/g, '')).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
      if (x) celdas.push(x);
    }
    if (celdas.length) filas.push(celdas);
  }
  return filas;
}

function decodificarHtml_(s) {
  var nombres = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", aacute: 'á', eacute: 'é', iacute: 'í',
    oacute: 'ó', uacute: 'ú', ntilde: 'ñ', Aacute: 'Á', Eacute: 'É', Iacute: 'Í', Oacute: 'Ó', Uacute: 'Ú', Ntilde: 'Ñ', uuml: 'ü' };
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, function (todo, e) {
    if (e.charAt(0) === '#') return String.fromCharCode(e.charAt(1).toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
    return nombres[e] !== undefined ? nombres[e] : todo;
  });
}

/**
 * Lee un estado de cuenta. Regresa null si el texto no es un estado de cuenta de Neodata.
 * { cliente, contrato, fechaSaldo, casa: {totalCredito, saldo, capitalPagado, traspasoInterno} | null,
 *   lote: {...} | null, documentos: [{seccion, n, capital, interes, monto, fecha, pagado, fechaPago}] }
 */
function leerEstadoCuenta(html) {
  var filas = filasHtml_(html);
  if (!filas.length || !filas.some(function (c) { return c[0] === 'Estado de cuenta'; })) return null;
  var r = { cliente: '', contrato: '', fechaSaldo: null, casa: null, lote: null, documentos: [] };
  var doc = null;
  for (var i = 0; i < filas.length; i++) {
    var c = filas[i];
    if (c[0] === 'Cliente:') r.cliente = c[1] === 'Dirección:' ? '' : (c[1] || '');
    else if (c[0] === 'Contrato:') r.contrato = c[1] || '';
    else if (/^Plan (Casa|Lote)/.test(c[0]) && /Total del cr[eé]dito/.test(c[0]) && filas[i + 1]) {
      var v = filas[i + 1];
      var plan = {
        totalCredito: dineroNeodata_(v[0]), saldo: dineroNeodata_(v[1]), capitalPagado: dineroNeodata_(v[2]),
        traspasoInterno: v.length > 8 ? dineroNeodata_(v[8]) : 0
      };
      var fs = leerFecha_(v[5]);
      if (fs && fs.valor) r.fechaSaldo = fs.valor;
      if (/^Plan Casa/.test(c[0])) r.casa = plan; else r.lote = plan;
    } else {
      var m = /^(.*?)- (\d+)$/.exec(c[0]);
      if (m && c.length >= 5 && fechaNeodata_(c[4])) {
        // Cargo: concepto, monto capital, monto interés, monto documento, fecha documento
        doc = { seccion: m[1].trim(), n: Number(m[2]), capital: dineroNeodata_(c[1]), interes: dineroNeodata_(c[2]),
          monto: dineroNeodata_(c[3]), fecha: fechaNeodata_(c[4]), pagado: 0, fechaPago: null };
        r.documentos.push(doc);
      } else if (doc && c[0] !== 'TOTAL' && c[0] !== 'Concepto') {
        // Abono al cargo anterior: [días de retraso], total, a capital, a interés, a moratorios, fecha de pago, ...
        // Se ancla en la fecha de pago (días de retraso puede venir vacío).
        for (var k = 3; k < c.length; k++) {
          var fp = fechaNeodata_(c[k]);
          if (fp && /^\$/.test(c[k - 3])) {
            doc.pagado += dineroNeodata_(c[k - 3]);
            if (!doc.fechaPago || fp > doc.fechaPago) doc.fechaPago = fp;
            break;
          }
        }
      }
    }
  }
  return r;
}

/* ------------------------------------ Análisis ------------------------------------ */

/**
 * Junta uno o dos estados de cuenta (casa y terreno, o ambos en uno) y obtiene los datos del Kardex.
 */
function analizarEstadosCuenta(estados) {
  estados = estados.filter(function (e) { return e; });
  var conCasa = estados.filter(function (e) { return e.casa; })[0];
  var conLote = estados.filter(function (e) { return e.lote; })[0];
  if (!conCasa) return { error: 'Falta el estado de cuenta de la casa (el que trae "Plan Casa").' };

  var pagada = function (d) { return d.pagado >= d.monto - 0.5; };
  var docs = conCasa.documentos.filter(function (d) { return /CASA/.test(d.seccion); });
  var mens = docs.filter(function (d) { return /^(PLAN DE CREDITO|ENGANCHE DIFERIDO)/.test(d.seccion); })
    .sort(function (a, b) { return a.fecha - b.fecha; });
  var abonos = docs.filter(function (d) { return /^ABONO CAPITAL/.test(d.seccion); });

  var planes = [], porSeccion = {};
  mens.forEach(function (d) {
    var p = porSeccion[d.seccion];
    if (!p) { p = porSeccion[d.seccion] = { seccion: d.seccion, meses: 0, pagadas: 0, monto: d.monto, conInteres: false }; planes.push(p); }
    p.meses++;
    if (pagada(d)) p.pagadas++;
    if (d.interes > 0) p.conInteres = true;
  });
  var msi = mens.filter(function (d) { return !porSeccion[d.seccion].conInteres; });
  var pagadas = mens.filter(pagada);
  var pendientes = mens.filter(function (d) { return !pagada(d); });
  var ultimaPagada = pagadas.length ? pagadas[pagadas.length - 1] : null;
  var fechasPago = docs.map(function (d) { return d.fechaPago; }).filter(function (f) { return f; });

  return {
    cliente: conCasa.cliente,
    contratos: estados.map(function (e) { return e.contrato; }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }),
    fechaSaldo: conCasa.fechaSaldo,
    capitalCasa: conCasa.casa.capitalPagado,
    capitalTerreno: conLote ? conLote.lote.capitalPagado : null,
    traspasoInterno: conCasa.casa.traspasoInterno,
    plazoOrigen: mens.length,
    msiTotales: msi.length,
    msiCubiertos: pagadas.length,
    vencimientoUltimaPagada: ultimaPagada ? ultimaPagada.fecha : null,
    ultimoPago: fechasPago.length ? new Date(Math.max.apply(null, fechasPago)) : null,
    siguienteMensualidad: pendientes.length ? pendientes[0].fecha : null,
    // Primera mensualidad del plan original (la fecha de apartado suele ser 2 meses antes)
    primeraMensualidadPlan: mens.length ? mens[0].fecha : null,
    // Mensualidades sin intereses que faltan, en orden: base del plan de la corrida destino
    msiPendientes: pendientes.filter(function (d) { return !porSeccion[d.seccion].conInteres; })
      .map(function (d) { return { fecha: d.fecha, monto: d.monto }; }),
    abonosPendientes: abonos.filter(function (d) { return !pagada(d); }).map(function (d) { return { fecha: d.fecha, monto: d.monto }; }),
    planes: planes
  };
}

/* ----------------------------------- Validación ----------------------------------- */

/**
 * Compara la fila del Kardex con el análisis de los estados de cuenta. neo = null → no hay estados de cuenta.
 * opciones: { reubicacion } (ver esReubicacion_). En reubicación el enganche es solo lo aportado a la casa y pueden
 * haberse condonado mensualidades: las diferencias de terreno y de MSI cubiertos quedan como aviso.
 */
function validarNeodata(fila, neo, p, opciones) {
  p = p || PARAMETROS_DEFAULT;
  var reubicacion = opciones && typeof opciones.reubicacion === 'boolean' ? opciones.reubicacion : esReubicacion_(fila).si;
  var r0 = validarNeodataBase_(fila, neo, p);
  if (!reubicacion || !neo || neo.error) return r0;
  var r = r0.resultados;
  var suavizar = function (id, nota) {
    if (r[id].nivel === NIVEL.ERROR) r[id] = resultado_(NIVEL.AVISO, r[id].mensaje + ' (reubicación: ' + nota + ')');
  };
  // Contratos anteriores (2022): el estado de cuenta separa el apartado ($10,000 en "terreno") del capital de la casa,
  // y el Kardex registra los dos juntos como aportado casa.
  var x = leerNumero_(fila.aportadoCasa), casa = x && !isNaN(x.valor) ? x.valor : null;
  if (r.neoAportadoCasa.nivel === NIVEL.ERROR && casa !== null && neo.capitalCasa !== null && neo.capitalTerreno !== null &&
      Math.abs(casa - (neo.capitalCasa + neo.capitalTerreno)) <= p.TOLERANCIA_PESOS) {
    r.neoAportadoCasa = resultado_(NIVEL.OK, 'Casa $' + formatoNumero_(neo.capitalCasa) + ' + apartado $' + formatoNumero_(neo.capitalTerreno) +
      ' = $' + formatoNumero_(casa));
  }
  suavizar('neoAportadoTerreno', 'el enganche es solo lo aportado a la casa');
  suavizar('neoMsiCubiertos', 'puede incluir mensualidades condonadas');
  return resumirNeodata_(r);
}

function validarNeodataBase_(fila, neo, p) {
  var r = {};
  if (!neo || neo.error) {
    // Sin estados de cuenta: si se exigen (Config), es un error que bloquea la corrida
    var motivo = neo && neo.error ? neo.error : 'Sin estados de cuenta en la carpeta del caso';
    VALIDACIONES_NEODATA.forEach(function (v) { r[v.id] = resultado_(NIVEL.NA, motivo); });
    if (p.EXIGIR_ESTADO_CUENTA) r.neoContrato = resultado_(NIVEL.ERROR, motivo + ' (requerido)');
    return resumirNeodata_(r);
  }
  var num = function (campo) { var x = leerNumero_(fila[campo]); return x && !isNaN(x.valor) ? x.valor : null; };

  // Que el estado de cuenta sea del lote origen y del cliente
  var lote = normalizarLote_(fila.loteOrigen);
  var contratos = neo.contratos.map(normalizarLote_);
  if (contratos.length && contratos.indexOf(lote) < 0) {
    r.neoContrato = resultado_(NIVEL.ERROR, 'El estado de cuenta es del contrato ' + neo.contratos.join(', ') + ', no del lote ' + lote);
  } else if (neo.cliente && !mismoCliente_(normalizarNombre_(fila.cliente), normalizarNombre_(neo.cliente))) {
    r.neoContrato = resultado_(NIVEL.ERROR, 'El estado de cuenta es de ' + neo.cliente);
  } else {
    r.neoContrato = resultado_(NIVEL.OK, neo.fechaSaldo ? 'Saldo al ' + formatoFecha_(neo.fechaSaldo) : '');
  }

  var compararMonto = function (capturado, esperado, nombre) {
    if (esperado === null) return resultado_(NIVEL.AVISO, 'Falta el estado de cuenta del terreno (el que trae "Plan Lote")');
    if (capturado === null) return resultado_(NIVEL.ERROR, nombre + ' vacío en el Kardex; estado de cuenta $' + formatoNumero_(esperado));
    return Math.abs(capturado - esperado) <= p.TOLERANCIA_PESOS ? resultado_(NIVEL.OK) :
      resultado_(NIVEL.ERROR, 'Estado de cuenta $' + formatoNumero_(esperado) + ' / Kardex $' + formatoNumero_(capturado));
  };
  r.neoAportadoCasa = compararMonto(num('aportadoCasa'), neo.capitalCasa, 'Aportado casa');
  r.neoAportadoTerreno = compararMonto(num('aportadoTerreno'), neo.capitalTerreno, 'Aportado terreno');

  var compararEntero = function (capturado, esperado) {
    if (capturado === null) return resultado_(NIVEL.ERROR, 'Vacío en el Kardex; estado de cuenta ' + esperado);
    return capturado === esperado ? resultado_(NIVEL.OK) : resultado_(NIVEL.ERROR, 'Estado de cuenta ' + esperado + ' / Kardex ' + capturado);
  };
  r.neoMsiTotales = compararEntero(num('msiTotales'), neo.msiTotales);
  r.neoMsiCubiertos = compararEntero(num('msiCubiertos'), neo.msiCubiertos);
  r.neoPlazo = compararEntero(num('plazoOrigen'), neo.plazoOrigen);

  // Fecha última aportación: se acepta el vencimiento de la última mensualidad pagada o la fecha del último pago
  var f = leerFecha_(fila.fechaUltimaAportacion);
  var capturada = f ? f.valor : null;
  if (!capturada) {
    r.neoFecha = resultado_(NIVEL.AVISO, 'Sin fecha en el Kardex');
  } else if ((neo.vencimientoUltimaPagada && mismaFecha_(capturada, neo.vencimientoUltimaPagada)) ||
             (neo.ultimoPago && mismaFecha_(capturada, neo.ultimoPago))) {
    r.neoFecha = resultado_(NIVEL.OK, neo.ultimoPago && !mismaFecha_(capturada, neo.ultimoPago) ?
      'Es el vencimiento; el pago fue el ' + formatoFecha_(neo.ultimoPago) : '');
  } else {
    r.neoFecha = resultado_(NIVEL.AVISO, 'Kardex ' + formatoFecha_(capturada) + ' / vencimiento de la última pagada ' +
      formatoFecha_(neo.vencimientoUltimaPagada) + ', último pago ' + formatoFecha_(neo.ultimoPago));
  }

  var fi = leerFecha_(fila.fechaInicioMensualidad);
  if (!neo.siguienteMensualidad) {
    r.neoInicio = resultado_(NIVEL.NA, 'No hay mensualidades pendientes en el estado de cuenta');
  } else if (!fi || !fi.valor) {
    r.neoInicio = resultado_(NIVEL.AVISO, 'Sin fecha de inicio en el Kardex; siguiente mensualidad ' + formatoFecha_(neo.siguienteMensualidad));
  } else {
    r.neoInicio = mismaFecha_(fi.valor, neo.siguienteMensualidad) ? resultado_(NIVEL.OK) :
      resultado_(NIVEL.AVISO, 'Kardex ' + formatoFecha_(fi.valor) + ' / siguiente mensualidad pendiente ' + formatoFecha_(neo.siguienteMensualidad));
  }

  r.neoTraspaso = neo.traspasoInterno > 0 ?
    resultado_(NIVEL.AVISO, 'El capital pagado de la casa incluye un traspaso interno de $' + formatoNumero_(neo.traspasoInterno) +
      ': confirmar que no se cuente dos veces') : resultado_(NIVEL.OK);
  return resumirNeodata_(r);
}

function resumirNeodata_(r) {
  var errores = 0, avisos = 0;
  VALIDACIONES_NEODATA.forEach(function (v) {
    if (r[v.id].nivel === NIVEL.ERROR) errores++;
    if (r[v.id].nivel === NIVEL.AVISO) avisos++;
  });
  return { estado: errores ? NIVEL.ERROR : (avisos ? NIVEL.AVISO : NIVEL.OK), errores: errores, avisos: avisos, resultados: r };
}
