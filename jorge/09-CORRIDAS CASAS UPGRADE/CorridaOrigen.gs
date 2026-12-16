/**
 * Corrida del lote origen que se descarga del sistema (Excel "CPPYUC_CPP062_….xlsx").
 * Recibe los valores de la hoja (Drive convierte el .xlsx; ver Generador.gs), obtiene los datos, los compara con el
 * Kardex y con los estados de cuenta, y propone el "% enganche origen" del simulador.
 * No usa servicios de Google, para poder probarlo fuera de Apps Script.
 */

var VALIDACIONES_CORRIDA_ORIGEN = [
  { id: 'coLectura', titulo: 'Corrida legible (plazo, plan y tasa)' },
  { id: 'coLote', titulo: 'Corrida del lote origen' },
  { id: 'coPlazo', titulo: 'Plazo = Kardex y estado de cuenta' },
  { id: 'coMsi', titulo: 'MSI totales = Kardex y estado de cuenta' },
  { id: 'coSuperficie', titulo: 'Superficie del lote = Kardex' },
  { id: 'coModelo', titulo: 'Modelo de casa = Kardex' },
  { id: 'coDiaPago', titulo: 'Día de pago = inicio de mensualidad del Kardex' },
  { id: 'coAbonos', titulo: 'Pagos a capital pendientes = estado de cuenta' },
  { id: 'coEnganche', titulo: '% enganche origen y tasa' }
];

/* ------------------------------------ Lectura ------------------------------------ */

function celdaTexto_(v) {
  return v === null || v === undefined ? '' : sinAcentos_(String(v)).toUpperCase().replace(/\s+/g, ' ').trim();
}

function esNumero_(v) {
  return typeof v === 'number' && !isNaN(v);
}

/** Fecha de la corrida ("28-01-2026", "28/01/2026" o fecha de Sheets) → "2026-01-28". */
function fechaIso_(v) {
  if (v instanceof Date || (v && typeof v.getFullYear === 'function')) {
    return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
  }
  var m = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec(String(v || '').trim());
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v || '').trim());
  return m ? m[1] + '-' + m[2] + '-' + m[3] : '';
}

function fechaLegible_(iso) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
  return m ? m[3] + '/' + m[2] + '/' + m[1] : '—';
}

/**
 * Lee la corrida a partir de la matriz de valores de su hoja. Busca por etiquetas (no por celdas fijas).
 * Regresa null si no parece una corrida del sistema. El resultado se puede pasar a JSON (fechas como "aaaa-mm-dd").
 */
function leerCorridaOrigen(filas) {
  if (!filas || !filas.length) return null;
  var T = filas.map(function (f) { return f.map(celdaTexto_); });
  var buscar = function (prueba, desdeFila) {
    for (var i = desdeFila || 0; i < T.length; i++) {
      for (var j = 0; j < T[i].length; j++) if (prueba(T[i][j], i, j)) return { f: i, c: j };
    }
    return null;
  };
  var igual = function (etiqueta) { return function (t) { return t === etiqueta; }; };
  var derecha = function (p) {
    if (!p) return '';
    for (var j = p.c + 1; j < filas[p.f].length; j++) if (filas[p.f][j] !== '' && filas[p.f][j] !== null) return filas[p.f][j];
    return '';
  };
  var abajo = function (p) { return p && p.f + 1 < filas.length ? filas[p.f + 1][p.c] : ''; };
  var numero = function (v) { if (esNumero_(v)) return v; var x = leerNumero_(v); return x && !isNaN(x.valor) ? x.valor : null; };
  // Encabezados en un renglón y valores en el siguiente: "Modelo | Sup. Casa | …" / "Aura 7 | 79 | …"
  var tabla = function (pEnc) {
    var r = {};
    if (!pEnc || pEnc.f + 1 >= filas.length) return r;
    T[pEnc.f].forEach(function (t, j) { if (t && !(t in r)) r[t] = filas[pEnc.f + 1][j]; });   // gana la primera columna
    return r;
  };

  var pPlazo = buscar(igual('PLAZO'));
  var pTabla = buscar(function (t, i) { return t === 'PAGO A CAPITAL' && T[i].indexOf('MES') >= 0; });
  // Formato anterior del CRM ("CASAS CIUDAD MADERAS", 2022): FECHAS | MES | CAPITAL | INTERESES | AMORT | SALDO
  if (!pTabla) pTabla = buscar(function (t, i) { return t === 'MES' && T[i].indexOf('SALDO') >= 0 && T[i].indexOf('PAGO A CAPITAL') < 0; });
  if (!pPlazo && !pTabla) return null;
  var formatoAnterior = pTabla && T[pTabla.f][pTabla.c] === 'MES';
  // Valor a la derecha de la etiqueta o, si no hay, debajo (en el formato anterior "Plazo" es encabezado de tabla)
  var valorDe = function (p, valido) {
    if (!p) return null;
    valido = valido || function (x) { return x !== null; };
    var v = numero(derecha(p));
    if (valido(v)) return v;
    var w = numero(abajo(p));
    return valido(w) ? w : null;
  };
  var esPlazo = function (x) { return x !== null && x === Math.round(x) && x >= 1 && x <= 480; };
  var esTasa = function (x) { return x !== null && x > 0 && x < 1; };

  var casa = tabla(buscar(function (t, i) { return t === 'MODELO' && T[i].indexOf('SUP. CASA') >= 0; }));
  var lote = tabla(buscar(function (t, i) { return t === 'LOTE' && (T[i].indexOf('SUPERFICIE LOTE') >= 0 || T[i].indexOf('SUP. LOTE') >= 0); }));
  // Formato de casas 2025 ("CORRIDA_CASAS_…"): Condominio | Lote | Superficie | Precio m2 | Precio/Saldo Lote | Plazo
  var lote2 = tabla(buscar(function (t, i) { return t === 'CONDOMINIO' && T[i].indexOf('LOTE') >= 0 && T[i].indexOf('SUPERFICIE') >= 0; }));
  if (!lote.LOTE && lote2.CONDOMINIO) {
    lote = { LOTE: lote2.CONDOMINIO, NO: lote2.LOTE, 'SUP. LOTE': lote2.SUPERFICIE, 'PRECIO M2 LOTE': lote2['PRECIO M2'],
      'PRECIO/SALDO LOTE': lote2['PRECIO/SALDO LOTE'], PLAZO: lote2.PLAZO };
  }
  var pEnganche = buscar(function (t) { return /^ENGANCHE:?\s*\d+(\.\d+)?\s*%/.test(t); });   // "Enganche 5%" (no "Enganche 1")
  var mEnganche = pEnganche ? /(\d+(?:\.\d+)?)\s*%/.exec(T[pEnganche.f][pEnganche.c]) : null;
  // Formato anterior: "Enganche | 0.00% | $10,000.00" (el % es una celda numérica)
  var pEngancheSolo = !pEnganche ? buscar(igual('ENGANCHE')) : null;
  var pctSolo = pEngancheSolo ? valorDe(pEngancheSolo, function (x) { return x !== null && x >= 0 && x <= 1; }) : null;
  var pPrimer = buscar(igual('PRIMER MENSUALIDAD')) || buscar(igual('1ER MENSUALIDAD'));
  var pPlan = buscar(igual('PLAN DE VENTA'));

  var r = {
    desarrollo: String(filas[0].concat(filas[1] || []).filter(function (v) { return v !== '' && v !== null; })[0] || '').trim(),
    modelo: String(casa.MODELO || '').trim(), supCasa: numero(casa['SUP. CASA']),
    precioCasa: numero(casa['PRECIO CASA']), aditivas: numero(casa.ADITIVAS), costoCasa: numero(casa['COSTO CASA']),
    cluster: String(lote.LOTE || '').trim(), numeroLote: numero(lote.NO),
    supLote: numero(lote['SUPERFICIE LOTE'] !== undefined ? lote['SUPERFICIE LOTE'] : lote['SUP. LOTE']),
    m2Lote: numero(lote['PRECIO M2 LOTE']), precioLote: numero(lote['PRECIO/SALDO LOTE']),
    plan: pPlan ? String(abajo(pPlan) || '').trim() : '',
    plazo: numero(lote.PLAZO) !== null && esPlazo(numero(lote.PLAZO)) ? numero(lote.PLAZO) : valorDe(pPlazo, esPlazo),
    apartado: valorDe(buscar(igual('APARTADO'))),
    precioTotal: numero(derecha(buscar(igual('PRECIO TOTAL')))),
    enganchePct: mEnganche ? Math.round(Number(mEnganche[1]) * 100) / 10000 :
      (pctSolo !== null && pctSolo >= 0 && pctSolo <= 1 ? Math.round(pctSolo * 10000) / 10000 : null),
    engancheMonto: pEnganche ? numero(derecha(pEnganche)) : null,
    saldoFinanciar: numero(derecha(buscar(igual('SALDO A FINANCIAR')))),
    tasaMensual: valorDe(buscar(igual('TASA MENSUAL')) || buscar(igual('INTERES MENSUAL')), esTasa),
    tasaAnual: valorDe(buscar(igual('TASA ANUAL')) || buscar(igual('INTERES ANUAL')), esTasa),
    primerMensualidad: pPrimer ? fechaIso_(derecha(pPrimer) || abajo(pPrimer)) : '',
    // Tipo de corrida: las del CRM dicen "Version | CrediFlex"; las CrediFlex llevan inicio y entrega de obra
    crediflex: buscar(function (t) { return /CREDIFLEX/.test(t); }) !== null,
    tramos: [], pagosCapital: [], mesesTabla: 0
  };

  // Plan: "Enganche Diferido 6 $14,893.59", "Mensualidad S/Interés 12 $10,000", "Mensualidad C/Interés 186 $18,043.47"
  // Formato anterior: "Mensualidad sin/Int. | 22" y "Mensualidad Con/Int. 1.108% SSI | 218", con una sola
  // mensualidad fija en "MENSUALIDAD | $15,558.31" (lo que sigue a la derecha es la tasa, no el monto).
  var mensualidadFija = formatoAnterior ? numero(derecha(buscar(igual('MENSUALIDAD')))) : null;
  var finPlan = pTabla ? pTabla.f : T.length, planTerminado = false;
  for (var i = 0; i < finPlan && !planTerminado; i++) {
    for (var j = 0; j < T[i].length; j++) {
      var tipo = /^(MENSUALIDAD )?ENGANCHE DIF/.test(T[i][j]) ? 'enganche' : /^MENSUALIDAD S(IN)?\/ ?INT/.test(T[i][j]) ? 'msi' :
        /^MENSUALIDAD C(ON)?\/ ?INT/.test(T[i][j]) ? 'conInteres' : '';
      if (!tipo) continue;
      var nums = filas[i].slice(j + 1).filter(esNumero_);
      // Los meses son el primer entero (en el formato 2025 antes va la tasa mensual: "0.0124 | 192 | $15,397.37")
      var iMeses = -1;
      for (var q = 0; q < nums.length; q++) if (esPlazo(nums[q])) { iMeses = q; break; }
      if (iMeses < 0) break;
      if (formatoAnterior && mensualidadFija !== null) {
        r.tramos.push({ tipo: tipo, meses: nums[iMeses], monto: Math.round(mensualidadFija * 100) / 100 });
      } else if (iMeses + 1 < nums.length) {
        // "Mensualidad Enganche Dif. | 6 | $0" no es un tramo
        if (nums[iMeses + 1] > 0) r.tramos.push({ tipo: tipo, meses: nums[iMeses], monto: Math.round(nums[iMeses + 1] * 100) / 100 });
      }
      // El formato 2025 repite el plan abajo, desglosado (11 + 1 meses): se toma solo el primero
      if (tipo === 'conInteres') planTerminado = true;
      break;
    }
  }

  // Tabla de pagos: FECHAS | MES | … | PAGO A CAPITAL
  if (pTabla) {
    // En el formato 2025 hay dos columnas MES (la del año y la acumulada): se usa la última
    var cMes = T[pTabla.f].lastIndexOf('MES'), cFecha = T[pTabla.f].indexOf('FECHAS');
    if (cFecha < 0) cFecha = T[pTabla.f].indexOf('FECHA');
    var cPago = T[pTabla.f].indexOf('PAGO');
    // Sin columna "PAGO A CAPITAL": un pago mayor a la mensualidad de su tramo es un pago a capital (ej. 12° mes $68,000 = $18,000 + $50,000)
    var mensualidadDelMes = function (mes) {
      var acum = 0;
      for (var t = 0; t < r.tramos.length; t++) { acum += r.tramos[t].meses; if (mes <= acum) return r.tramos[t].monto; }
      return null;
    };
    for (var k = pTabla.f + 1; k < filas.length; k++) {
      var mes = filas[k][cMes];
      if (!esNumero_(mes) || mes < 1) continue;
      r.mesesTabla = Math.max(r.mesesTabla, mes);
      var abono = !formatoAnterior ? filas[k][pTabla.c] : null;
      if (formatoAnterior && cPago >= 0 && esNumero_(filas[k][cPago]) && mensualidadDelMes(mes) !== null) {
        abono = Math.round((filas[k][cPago] - mensualidadDelMes(mes)) * 100) / 100;
        if (abono < 1) abono = null;
      }
      if (esNumero_(abono) && abono > 0) {
        r.pagosCapital.push({ mes: mes, fecha: cFecha >= 0 ? fechaIso_(filas[k][cFecha]) : '', monto: Math.round(abono * 100) / 100 });
      }
    }
  }
  r.msiTotales = r.tramos.filter(function (t) { return t.tipo !== 'conInteres'; }).reduce(function (s, t) { return s + t.meses; }, 0);
  r.revision = revisarCorridaOrigen_(r);
  return r;
}

function revisarCorridaOrigen_(r) {
  var fallas = [];
  if (r.plazo === null) fallas.push('no se encontró el plazo');
  if (!r.tramos.length) fallas.push('no se encontró el plan (enganche diferido / mensualidades)');
  if (r.tasaAnual === null) fallas.push('no se encontró la tasa anual');
  if (r.enganchePct === null) fallas.push('no se encontró el % de enganche');
  if (!r.cluster || r.numeroLote === null) fallas.push('no se encontró el lote');
  var sumaTramos = r.tramos.reduce(function (s, t) { return s + t.meses; }, 0);
  if (r.plazo !== null && r.tramos.length && sumaTramos !== r.plazo) fallas.push('los meses del plan (' + sumaTramos + ') no suman el plazo (' + r.plazo + ')');
  if (r.plazo !== null && r.mesesTabla && r.mesesTabla !== r.plazo) fallas.push('la tabla de pagos tiene ' + r.mesesTabla + ' meses y el plazo es ' + r.plazo);
  return fallas;
}

/* ----------------------------------- Validación ----------------------------------- */

/** El "% enganche origen" del simulador solo escoge la tasa (I26 = BUSCARV(G12, N61:O64)). */
function engancheParaSimulador(co) {
  if (!co) return null;
  var opciones = OPCIONES_CORRIDA.engancheOrigen;
  var porTasa = opciones.filter(function (e) {
    return co.tasaAnual !== null && Math.abs(OPCIONES_CORRIDA.tasas[String(e)] - co.tasaAnual) < 1e-6;
  })[0];
  var porPct = opciones.filter(function (e) { return co.enganchePct !== null && Math.abs(e - co.enganchePct) < 1e-6; })[0];
  // El % de enganche es el de la corrida del sistema (regla de Valeria, dic-2026); la tasa va aparte, directo en I26.
  // Solo si el % no es opción del simulador se usa la opción que tiene la misma tasa.
  return { valor: porPct !== undefined ? porPct : (porTasa !== undefined ? porTasa : null), porTasa: porTasa, porPct: porPct };
}

function claveCluster_(s) {
  return sinAcentos_(String(s || '')).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

/** Compara la corrida del sistema con el registro del Kardex y con los estados de cuenta (neo puede ser null). */
function validarCorridaOrigen(fila, co, neo, p) {
  p = p || PARAMETROS_DEFAULT;
  var r = {};
  if (!co) {
    var motivo = 'Sin corrida del sistema en la carpeta del caso';
    VALIDACIONES_CORRIDA_ORIGEN.forEach(function (v) { r[v.id] = resultado_(NIVEL.NA, motivo); });
    if (p.EXIGIR_CORRIDA_ORIGEN) r.coLectura = resultado_(NIVEL.ERROR, motivo + ' (requerida)');
    return resumirLista_(VALIDACIONES_CORRIDA_ORIGEN, r);
  }
  var num = function (campo) { var x = leerNumero_(fila[campo]); return x && !isNaN(x.valor) ? x.valor : null; };
  var hayNeo = neo && !neo.error;
  r.coLectura = co.revision.length ? resultado_(NIVEL.ERROR, 'No se pudo leer bien: ' + co.revision.join('; ')) :
    resultado_(NIVEL.OK, [co.plan, co.desarrollo].filter(String).join(' · '));

  // Lote: "CPPYUC-TUNA-HABITACIONAL" + 62 contra el cluster y lote origen del Kardex
  var leido = co.cluster + ' lote ' + co.numeroLote;
  var mismo = function (cluster, loteKardex) {
    if (co.numeroLote !== numeroLote_(loteKardex)) return false;
    if (co.cluster.indexOf('-') < 0) {
      // Formato anterior del CRM: solo el nombre ("LAMAY"). Se busca en el cluster del Kardex
      // ("CMPYUC-LAMAY CASAS-HABITACIONAL") o, si no hay, en el código del lote (LAMH-039 → "LAM…").
      // ("PRIVADA SAGUARO" en el formato 2025 → "SAGUARO")
      var nombre = claveCluster_(co.cluster.replace(/^\s*(PRIVADA|PREMIUM)\s+/i, ''));
      if (!nombre) return false;
      var parte = vacio_(cluster) ? '' : String(cluster).split('-')[1] || '';
      parte = claveCluster_(String(parte).replace(/^\s*(PREMIUM|PRIVADA)\s+/i, ''));
      if (parte) return parte.indexOf(nombre) === 0;
      var codigo = (normalizarLote_(loteKardex).split('-')[1] || '').replace(/H$/, '');
      return !!codigo && nombre.indexOf(codigo) === 0;
    }
    if (!vacio_(cluster)) return claveCluster_(cluster) === claveCluster_(co.cluster);
    return claveCluster_(co.cluster.split('-')[0]) === codigoDesarrollo_('', loteKardex);
  };
  r.coLote = mismo(fila.clusterOrigen, fila.loteOrigen) ? resultado_(NIVEL.OK, leido) :
    (mismo(fila.clusterDestino, fila.loteDestino) ? resultado_(NIVEL.ERROR, 'Es la corrida del lote DESTINO (' + leido + '); se necesita la del lote origen ' + normalizarLote_(fila.loteOrigen)) :
      resultado_(NIVEL.ERROR, 'La corrida es de otro lote (' + leido + '); el origen es ' + normalizarLote_(fila.loteOrigen)));

  var contra = function (valor, nombre, kardex, deNeo) {
    var difs = [];
    if (kardex !== null && kardex !== valor) difs.push('Kardex ' + kardex);
    if (deNeo !== null && deNeo !== undefined && deNeo !== valor) difs.push('estado de cuenta ' + deNeo);
    return difs.length ? resultado_(NIVEL.ERROR, 'Corrida ' + valor + ' ' + nombre + ' / ' + difs.join(' / ')) : resultado_(NIVEL.OK);
  };
  r.coPlazo = co.plazo === null ? resultado_(NIVEL.NA, 'Sin plazo') : contra(co.plazo, 'meses', num('plazoOrigen'), hayNeo ? neo.plazoOrigen : null);
  r.coMsi = !co.tramos.length ? resultado_(NIVEL.NA, 'Sin plan') :
    contra(co.msiTotales, 'MSI', num('msiTotales'), hayNeo ? neo.msiTotales : null);
  if (r.coMsi.nivel === NIVEL.OK) {
    r.coMsi = resultado_(NIVEL.OK, co.tramos.filter(function (t) { return t.tipo !== 'conInteres'; })
      .map(function (t) { return t.meses + '×$' + formatoNumero_(t.monto); }).join(' + '));
  }

  var sup = num('supOrigen');
  r.coSuperficie = co.supLote === null || sup === null ? resultado_(NIVEL.NA, 'Sin superficie para comparar') :
    (Math.abs(co.supLote - sup) <= p.TOLERANCIA_SUPERFICIE ? resultado_(NIVEL.OK) :
      resultado_(NIVEL.AVISO, 'Corrida ' + co.supLote + ' m² / Kardex ' + sup + ' m²'));

  var a = partesModelo_(co.modelo), b = partesModelo_(fila.modeloOrigen);
  r.coModelo = !a || !b ? resultado_(NIVEL.NA, 'Corrida "' + co.modelo + '" / Kardex "' + String(fila.modeloOrigen || '') + '"') :
    (a.familia === b.familia && (!a.numero || !b.numero || a.numero === b.numero) ? resultado_(NIVEL.OK, co.modelo + (co.supCasa ? ' (' + co.supCasa + ' m²)' : '')) :
      resultado_(NIVEL.AVISO, 'Corrida "' + co.modelo + '" / Kardex "' + String(fila.modeloOrigen) + '"'));

  var inicio = leerFecha_(fila.fechaInicioMensualidad);
  var diaCorrida = co.primerMensualidad ? Number(co.primerMensualidad.slice(8, 10)) : null;
  r.coDiaPago = !inicio || !diaCorrida ? resultado_(NIVEL.NA, 'Sin fechas para comparar') :
    (inicio.valor.getDate() === diaCorrida ? resultado_(NIVEL.OK, 'Día ' + diaCorrida) :
      resultado_(NIVEL.AVISO, 'La corrida paga el día ' + diaCorrida + ' y el Kardex inicia mensualidades el ' + formatoFecha_(inicio.valor)));

  if (!hayNeo) r.coAbonos = resultado_(NIVEL.NA, 'Sin estado de cuenta para comparar');
  else {
    var mesDe = function (iso) { return iso.slice(0, 7); };
    var saldo = neo.fechaSaldo ? fechaIso_(neo.fechaSaldo) : '';
    var deCorrida = co.pagosCapital.filter(function (x) { return x.fecha && x.fecha > saldo; }).map(function (x) { return mesDe(x.fecha); });
    var deNeo = neo.abonosPendientes.map(function (x) { return mesDe(fechaIso_(x.fecha)); });
    var faltan = deNeo.filter(function (m) { return deCorrida.indexOf(m) < 0; });
    var sobran = deCorrida.filter(function (m) { return deNeo.indexOf(m) < 0; });
    r.coAbonos = !faltan.length && !sobran.length ?
      resultado_(NIVEL.OK, deCorrida.length ? co.pagosCapital.filter(function (x) { return x.fecha > saldo; })
        .map(function (x) { return fechaLegible_(x.fecha) + ' $' + formatoNumero_(x.monto); }).join(', ') : 'Sin pagos a capital pendientes') :
      resultado_(NIVEL.AVISO, (sobran.length ? 'Solo en la corrida: ' + sobran.join(', ') + '. ' : '') +
        (faltan.length ? 'Solo en el estado de cuenta: ' + faltan.join(', ') + '.' : ''));
  }

  var e = engancheParaSimulador(co), pct = function (x) { return Math.round(x * 1000) / 10 + '%'; };
  // Enganche y tasa son los de la corrida del sistema: la tasa se escribe directo en I26 (no la busca la plantilla)
  var pct3 = function (x) { return Math.round(x * 100000) / 1000 + '%'; };
  if (co.tasaAnual === null) {
    r.coEnganche = resultado_(NIVEL.AVISO, 'La corrida no trae tasa: la plantilla la tomará según el % de enganche (' +
      (e.valor === null ? 'elígelo en el panel' : pct(e.valor)) + ')');
  } else if (e.porPct !== undefined) {
    r.coEnganche = resultado_(NIVEL.OK, 'Enganche ' + pct(e.porPct) + ' y tasa ' + pct3(co.tasaAnual) + ' de la corrida del sistema');
  } else {
    r.coEnganche = resultado_(NIVEL.AVISO, 'El enganche de la corrida (' + (co.enganchePct === null ? 'sin dato' : pct(co.enganchePct)) +
      ') no es opción del simulador; elige el % en el panel. La tasa ' + pct3(co.tasaAnual) + ' de la corrida se usa igual');
  }
  return resumirLista_(VALIDACIONES_CORRIDA_ORIGEN, r);
}
