/**
 * Generación de corridas y órdenes de compra (OC): lógica sin servicios de Google.
 * Reproduce las cuentas del simulador "NUEVOS SIMULADORES CRM Casas Upgrade 2026" (pestaña Nuevo Crediflex)
 * para sugerir el plan de MSI y revisar el resultado. El cálculo oficial sigue siendo el de la hoja.
 */

var HOJA_SIMULADOR = 'Nuevo Crediflex';
var HOJA_SIMULADOR_OCULTA = 'Corrida Nueva';
var HOJA_OC = 'OC';
var HOJA_PRECIOS_OC = 'Precios 2026';

/** Listas del simulador (se leen de la plantilla; estas son las de respaldo). */
var OPCIONES_CORRIDA = {
  costoM2Casa: [11500, 12500, 13500],
  tramitologia: [0, 30000],
  utilidad: [0.5, 0.425, 0.35],
  engancheOrigen: [0, 0.05, 0.1, 0.15],
  tasas: { '0': 0.179, '0.05': 0.169, '0.1': 0.159, '0.15': 0.149 },
  indirectos: 0.087
};

/**
 * Porcentajes del saldo consolidado (I9) que el cliente debe llevar pagados al inicio y a la entrega de la obra,
 * según la fecha de apartado de su compra original (política confirmada con Valeria, dic-2026).
 * Respaldo de la hoja "Vigencias obra", que es donde se actualizan. hasta = último día de vigencia ('' = a la fecha).
 */
var VIGENCIAS_OBRA = [
  { hasta: '2025-08-03', inicio: 0.75, entrega: 1 },
  { hasta: '2025-10-31', inicio: 0.46, entrega: 0.62 },
  { hasta: '', inicio: 0.304537792, entrega: 0.402717056 }
];

/** Fecha (Date o 'AAAA-MM-DD') → 'AAAA-MM-DD'; '' si no hay. */
function isoDia_(f) {
  if (!f) return '';
  if (typeof f === 'string') return f.slice(0, 10);
  var dos = function (n) { return (n < 10 ? '0' : '') + n; };
  return f.getFullYear() + '-' + dos(f.getMonth() + 1) + '-' + dos(f.getDate());
}

/**
 * Porcentajes de inicio y entrega de obra para una fecha de apartado. Sin fecha: los vigentes (último renglón).
 * Regresa { inicio, entrega, hasta, fechaApartado }.
 */
function porcentajesObra(fechaApartado, tabla) {
  tabla = tabla && tabla.length ? tabla : VIGENCIAS_OBRA;
  var iso = isoDia_(fechaApartado);
  var v = tabla.filter(function (x) { return iso && x.hasta && iso <= x.hasta; })[0] || tabla[tabla.length - 1];
  return { inicio: v.inicio, entrega: v.entrega, hasta: v.hasta, fechaApartado: iso };
}

/** Celdas que se pueden borrar de la plantilla antes de capturar (pagos a capital de ejemplo). */
var RANGO_PAGOS_CAPITAL = 'J29:J394';
var MAX_TRAMOS_MSI = 5;   // G17:G21

/** Desarrollos cuyo nombre en el simulador ya se confirmó. Los demás se eligen en el panel y se recuerdan. */
var DESARROLLOS_CONOCIDOS = {
  CMPYUC: 'Ciudad Maderas Peninsula',
  CMCQRO: 'Ciudad Maderas Corregidora'
};

/* ------------------------------ Datos del registro ------------------------------ */

/**
 * "CMPYUC-ARAUCARIA-HABITACIONAL" → "ARAUCARIA". "CMPYUC-PREMIUM CONIFERAS-HABITACIONAL" → "CONIFERAS"
 * (así viene en la corrida real de CONH-017).
 */
function clusterDe_(cluster, lote) {
  var s = vacio_(cluster) ? '' : String(cluster).trim().toUpperCase();
  var partes = s.split('-');
  if (partes.length >= 3) return partes.slice(1, -1).join('-').replace(/^PREMIUM\s+/, '');
  if (s) return s;
  return '';
}

/** "CMPYUC-ARAH-095" → 95. */
function numeroLote_(lote) {
  var m = normalizarLote_(lote).match(/-(\d+)$/);
  return m ? Number(m[1]) : null;
}

/** "CMPYUC-ARAH-095" → "CMPYUC". */
function codigoDesarrollo_(desarrollo, lote) {
  var s = vacio_(desarrollo) ? '' : String(desarrollo).trim().toUpperCase();
  if (/^[A-Z0-9]{6}$/.test(s)) return s;
  return normalizarLote_(lote).split('-')[0] || s;
}

function esCorregidora_(s) {
  return /CORREGIDORA|\bCMC\b/i.test(String(s || ''));
}

/** Familia, número, roof y variante Corregidora de un nombre de modelo. */
function partesModelo_(texto) {
  if (vacio_(texto)) return null;
  var s = String(texto).toUpperCase();
  var m = s.match(/(ALBA|AURA|NOVA|STELLA|AQUA|LUCERO|ANTARA|DOMUM|DOMUN)\s*-?\s*(\d+)?/);
  if (!m) return null;
  return {
    familia: m[1] === 'DOMUN' ? 'DOMUM' : m[1],
    numero: m[2] || '',
    roof: /ROOF/.test(s) && !/SIN ROOF|ROOF\s*\(NO INCLUYE\)/.test(s),
    cmc: esCorregidora_(s)
  };
}

/**
 * Busca en una lista de nombres el modelo equivalente a `texto`.
 * Ej. "NOVA 7 C/ ROOF" → "Nova 7+Roof"; "AURA 7 v. Corregidora" → "Aura 7 CMC". Regresa '' si no hay uno solo.
 */
function buscarModelo_(texto, lista) {
  var a = partesModelo_(texto);
  if (!a) return '';
  var candidatos = lista.filter(function (nombre) {
    var b = partesModelo_(nombre);
    return b && b.familia === a.familia && b.roof === a.roof && b.cmc === a.cmc &&
      (b.numero === a.numero || !b.numero || !a.numero);
  });
  if (candidatos.length > 1) {
    var exactos = candidatos.filter(function (n) { return partesModelo_(n).numero === a.numero; });
    if (exactos.length === 1) return exactos[0];
  }
  return candidatos.length === 1 ? candidatos[0] : '';
}

/* ------------------------------ Cuentas del simulador ------------------------------ */

/**
 * Reproduce el encabezado del simulador.
 * d: { supCasa, costoM2Casa, tramitologia, utilidad, cimentacion, barda, terrenoExcedente, techumbre (opcional),
 *      supLote, m2Lote, plazo, aportado }
 */
function calcularCorrida(d) {
  var ind = OPCIONES_CORRIDA.indirectos;
  var M4 = d.supCasa === 1 ? d.tramitologia : d.costoM2Casa * d.supCasa + d.tramitologia;
  var O4 = M4 * d.utilidad, P4 = (M4 + O4) * ind, Q4 = M4 + O4 + P4;
  var aditivas = d.cimentacion + d.barda + d.terrenoExcedente + (d.techumbre || 0);
  var O7 = aditivas * d.utilidad, P7 = (aditivas + O7) * ind, Q7 = aditivas + O7 + P7;
  var I4 = Q4 + Q7, I7 = d.supLote * d.m2Lote, I9 = I4 + I7;
  return {
    M4: M4, Q4: Q4, Q7: Q7, I4: I4, I7: I7, I9: I9,
    I28: I9 - d.aportado,                 // saldo a financiar
    factorAditivas: (1 + d.utilidad) * (1 + ind),
    lotePorMes: I7 / d.plazo,
    aportado: d.aportado
  };
}

/**
 * Revisa un plan de MSI como lo hacen las celdas O17, O18, O20 y O21.
 * plan: { tramos: [{meses, monto}], pagosCapital: [{mes, monto}] }
 */
function revisarPlan(c, plan, pct) {
  // pct = null: corrida normal (sin inicio ni entrega de obra); sin pasar: los % vigentes
  if (pct === undefined) pct = porcentajesObra(null);
  var S = plan.tramos.reduce(function (s, t) { return s + t.meses; }, 0);
  var M24 = (c.M4 + c.Q7 - c.aportado) / S + c.lotePorMes;
  var pagado = function (k) {
    var total = 0, mes = 0;
    plan.tramos.forEach(function (t) {
      for (var i = 0; i < t.meses; i++) { mes++; if (mes <= k) total += t.monto; }
    });
    (plan.pagosCapital || []).forEach(function (p) { if (p.mes <= k) total += p.monto; });
    return total;
  };
  var t1 = plan.tramos[0], t2 = plan.tramos[1];
  // Saldo consolidado × % de la vigencia (E25 / E26 de la corrida generada)
  var inicio = pct ? c.I9 * pct.inicio : 0;
  var entrega = pct ? c.I9 * pct.entrega : 0;
  var noAplica = { ok: true, noAplica: true, texto: 'No aplica (corrida normal)' };
  return {
    mesesMSI: S,
    mensualidadBase: M24,
    O17: { ok: !!t1 && t1.monto >= M24 / 2, minimo: M24 / 2, texto: 'Tramo 1 ≥ 50% de la mensualidad base' },
    O18: { ok: !!t2 && t2.monto >= M24 * 0.75, minimo: M24 * 0.75, texto: 'Tramo 2 ≥ 75% de la mensualidad base' },
    O20: !pct ? noAplica : { ok: pagado(S - 12) + c.aportado >= inicio - 1e-6, minimo: inicio, pagado: pagado(S - 12) + c.aportado,
      texto: 'Pagado al inicio de obra (mes ' + (S - 12) + ') ≥ monto de inicio' },
    O21: !pct ? noAplica : { ok: pagado(S) + c.aportado >= entrega - 1e-6, minimo: entrega, pagado: pagado(S) + c.aportado,
      texto: 'Pagado a la entrega (mes ' + S + ') ≥ monto de entrega' }
  };
}

/**
 * Plan sugerido: los meses del Kardex en tramos (el sobrante primero y luego de 12) y un mismo monto
 * en todos, redondeado a $100, que cumpla las validaciones del simulador. Es un punto de partida:
 * el analista lo ajusta en la corrida.
 */
function sugerirPlan(c, mesesMSI, pct) {
  if (pct === undefined) pct = porcentajesObra(null);
  var tramos = [], resto = mesesMSI % 12;
  if (resto) tramos.push(resto);
  for (var i = 0; i < Math.floor(mesesMSI / 12); i++) tramos.push(12);
  if (tramos.length > MAX_TRAMOS_MSI) throw new Error(mesesMSI + ' MSI no caben en ' + MAX_TRAMOS_MSI + ' tramos del simulador');
  var redondear = function (x) { return Math.ceil(x / 100 - 1e-9) * 100; };
  var M24 = (c.M4 + c.Q7 - c.aportado) / mesesMSI + c.lotePorMes;
  var monto = redondear(M24);
  var mesesInicio = mesesMSI - 12;
  if (pct && mesesInicio > 0) {
    monto = Math.max(monto, redondear((c.I9 * pct.inicio - c.aportado) / mesesInicio));
  }
  if (pct) monto = Math.max(monto, redondear((c.I9 * pct.entrega - c.aportado) / mesesMSI));
  var plan = { tramos: tramos.map(function (m) { return { meses: m, monto: monto }; }), pagosCapital: [], origen: 'sugerido' };
  plan.revision = revisarPlan(c, plan, pct);
  return plan;
}

/**
 * Plan a partir del estado de cuenta (regla observada en SAGUARO 018 → ARAUCARIA 95): las mensualidades sin
 * intereses que le faltan al cliente, en el mismo orden y monto, y los meses adicionales con el último monto.
 * Tramos: montos iguales consecutivos, en bloques de hasta 12 meses. Los abonos a capital pendientes
 * se pasan al mes que les corresponde en la corrida nueva.
 * Regresa null si no hay mensualidades pendientes o si el plan no cabe en los tramos del simulador.
 */
function planDesdeEstadoCuenta(c, neo, mesesMSI, primeraMensualidad, pct) {
  if (!neo || !neo.msiPendientes || !neo.msiPendientes.length) return null;
  var montos = neo.msiPendientes.map(function (d) { return d.monto; });
  var ultimo = montos[montos.length - 1];
  while (montos.length < mesesMSI) montos.push(ultimo);
  montos = montos.slice(0, mesesMSI);

  // Tramos anuales con el sobrante primero (59 MSI → 11 + 12 + 12 + 12 + 12, como LOBH-002); si el monto cambia
  // dentro de un año, se abre otro tramo
  var primero = mesesMSI % 12 || 12;
  var tramos = [];
  montos.forEach(function (m, i) {
    var t = tramos[tramos.length - 1];
    var cambiaAnio = i > 0 && (i === primero || (i > primero && (i - primero) % 12 === 0));
    if (t && Math.abs(t.monto - m) < 0.005 && !cambiaAnio) t.meses++;
    else tramos.push({ meses: 1, monto: m });
  });
  if (tramos.length > MAX_TRAMOS_MSI) return null;

  var pagosCapital = [];
  (neo.abonosPendientes || []).forEach(function (a) {
    var mes = (a.fecha.getFullYear() - primeraMensualidad.getFullYear()) * 12 + (a.fecha.getMonth() - primeraMensualidad.getMonth()) + 1;
    if (mes >= 1 && mes <= 366) pagosCapital.push({ mes: mes, monto: a.monto, fecha: a.fecha });
  });
  var plan = { tramos: tramos, pagosCapital: pagosCapital, origen: 'estado de cuenta' };
  // Si los montos del estado de cuenta no alcanzan O17/O18 (p. ej. con terreno excedente), se suben el tramo 1 al 50% y
  // el tramo 2 al 75% de la mensualidad base, como se ajustó a mano LOBH-002 (dic-2026). Los demás tramos no cambian.
  // La mensualidad base (M24) solo depende del total de meses, así que no se mueve con el ajuste.
  var rev = revisarPlan(c, plan, pct);
  var ajustes = [];
  [['O17', 0, 0.5, '50%'], ['O18', 1, 0.75, '75%']].forEach(function (a) {
    var t = tramos[a[1]];
    if (!t || rev[a[0]].ok) return;
    var antes = t.monto;
    t.monto = Math.ceil(rev.mensualidadBase * a[2] * 100 - 1e-6) / 100;
    ajustes.push('tramo ' + (a[1] + 1) + ' de $' + antes.toFixed(2) + ' a $' + t.monto.toFixed(2) + ' (' + a[3] + ' de la mensualidad base)');
  });
  plan.ajuste = ajustes.join(' y ');
  plan.revision = ajustes.length ? revisarPlan(c, plan, pct) : rev;
  return plan;
}

/**
 * Plan de una reubicación (condiciones de la compra original, caso LAMH-039 → CONH-017): una sola mensualidad
 * fija para todo el plazo. Los meses sin intereses pagan lo mismo que los meses con interés, así que el monto es
 * el que deja en cero el saldo: X = saldo / (MSI + anualidad(tasa, meses con interés)).
 * Con la corrida real de CONH-017 da $23,019.73 (12 MSI + 174 con interés al 13.3%).
 */
function planReubicacion(c, mesesMSI, plazo, tasaAnual) {
  var conInteres = plazo - mesesMSI;
  if (!(plazo > 0) || mesesMSI < 0 || conInteres < 0) throw new Error('Plazo de ' + plazo + ' meses con ' + mesesMSI + ' MSI: no cuadra');
  if (!(tasaAnual > 0 && tasaAnual < 1)) throw new Error('Tasa anual inválida: ' + tasaAnual);
  var i = tasaAnual / 12;
  var anualidad = conInteres ? (1 - Math.pow(1 + i, -conInteres)) / i : 0;
  var monto = c.I28 / (mesesMSI + anualidad);
  var tramos = [];
  for (var resto = mesesMSI; resto > 0; resto -= 12) tramos.push({ meses: Math.min(12, resto), monto: monto });
  if (tramos.length > MAX_TRAMOS_MSI) throw new Error(mesesMSI + ' MSI no caben en ' + MAX_TRAMOS_MSI + ' tramos del simulador');
  return { tramos: tramos, pagosCapital: [], origen: 'reubicación', revision: null,
    mensualidad: monto, mesesConInteres: conInteres, tasaAnual: tasaAnual };
}

/**
 * Agrega la techumbre (K7) a una fórmula que suma las aditivas L7+M7+N7 (O7, P7, Q7, P21, E25 y E26 de la plantilla).
 * El simulador solo tiene cimentación, barda y terreno excedente; la corrida real de CONH-017 agregó la techumbre así.
 */
function formulaConTechumbre_(f) {
  return String(f).replace(/(\$?)L(\$?)7\+(\$?)M(\$?)7\+(\$?)N(\$?)7/g, function (m, a, b) { return a + 'K' + b + '7+' + m; });
}

/**
 * % de inicio o entrega de obra como fórmula que lo busca en la tabla de vigencias según la fecha de apartado (P22,
 * o celdaFecha):
 * IF($P$22<=DATE(2025,8,3),75%,IF($P$22<=DATE(2025,10,31),46%,30.4537792%)). Los % con decimales se escriben como
 * fracción (304537792/1000000000) para no depender del separador decimal de la hoja.
 */
function formulaPctObra_(campo, tabla, celdaFecha) {
  tabla = tabla && tabla.length ? tabla : VIGENCIAS_OBRA;
  celdaFecha = celdaFecha || '$P$22';
  var numero = function (x) {
    var pct = Math.round(x * 1e9) / 1e7;
    return pct === Math.round(pct) ? pct + '%' : Math.round(x * 1e9) + '/1000000000';
  };
  var f = numero(tabla[tabla.length - 1][campo]);
  for (var i = tabla.length - 2; i >= 0; i--) {
    var d = String(tabla[i].hasta).split('-');
    f = 'IF(' + celdaFecha + '<=DATE(' + Number(d[0]) + ',' + Number(d[1]) + ',' + Number(d[2]) + '),' + numero(tabla[i][campo]) + ',' + f + ')';
  }
  return f;
}

/** 'AAAA-MM-DD' → Date a mediodía (para escribirla en la hoja sin que cambie de día por la zona horaria). */
function fechaDeIso_(iso) {
  var d = String(iso || '').split('-');
  return d.length === 3 ? new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), 12) : '';
}

/* ------------------------------ Captura en el simulador ------------------------------ */

/**
 * Valores a escribir en la pestaña Nuevo Crediflex de la copia del simulador.
 * r: datos del registro y del panel (ver Generador.gs). Regresa [[celda, valor]]; los textos que empiezan
 * con "=" son fórmulas.
 */
function capturaCorrida(r, plan) {
  var celdas = [
    ['C2', r.desarrollo],
    ['D4', r.modelo],
    ['J4', !r.reubicacion && r.plazoOrigen !== null && r.msiCubiertos !== null ? '=' + r.plazoOrigen + '-' + r.msiCubiertos : r.plazo],
    ['L4', r.costoM2Casa],
    ['N4', r.tramitologia],
    ['O3', r.utilidad],
    ['E7', r.cluster],
    ['F7', r.lote],
    ['G7', r.supLote],
    ['H7', r.m2Lote],
    ['I7', '=G7*H7'],
    ['L7', r.cimentacion],
    ['M7', r.barda],
    ['N7', r.terrenoExcedente],
    ['G10', r.aportado],
    ['I11', r.aportado],
    ['D17', r.primeraMensualidad],
    ['G16', 0]
  ];
  // La tasa es la de la compra original (corrida del sistema): va directo en I26, no la de la lista del simulador.
  // El % de enganche origen (G12) solo se escribe si es una opción de la lista; sin tasa, la plantilla la busca con él.
  if (!r.reubicacion && OPCIONES_CORRIDA.engancheOrigen.indexOf(r.engancheOrigen) >= 0) celdas.push(['G12', r.engancheOrigen]);
  if (r.tasaAnual) celdas.push(['I26', r.tasaAnual]);
  // Inicio y entrega de obra: saldo consolidado × % de la vigencia según la fecha de apartado. Reemplaza las
  // fórmulas de la plantilla (E25 usaba 75% del costo y D20, que está vacía; P20/O20 el 46%; P21/O21 otra base).
  if (r.pctObra) {
    var pagadoAlMes = function (resta) {
      return '($I$28-VLOOKUP(($G$16+$G$17+$G$18+$G$19+$G$20+$G$21' + resta + '),$E$27:$I$394,5,FALSE))+IF($G$16<1,$I$11,$G$10)';
    };
    celdas.push(['F25', r.pctObra.inicio], ['E25', '=$I$9*F25'], ['F26', r.pctObra.entrega], ['E26', '=$I$9*F26'],
      // Doble validación: P20/P21 calculan el monto por su lado, con el % de la tabla de vigencias según la fecha de
      // apartado (P22), sin usar F25/F26. O22 revisa que coincidan con E25/E26 (si alguien cambió el % a mano, sale FALSO).
      ['P20', '=$I$9*' + formulaPctObra_('inicio', r.vigenciasObra)], ['P21', '=$I$9*' + formulaPctObra_('entrega', r.vigenciasObra)],
      ['P22', fechaDeIso_(r.pctObra.fechaApartado)], ['Q22', '*Fecha de apartado (% de obra)'],
      ['O22', '=AND(ROUND($E$25,2)=ROUND($P$20,2),ROUND($E$26,2)=ROUND($P$21,2))'],
      // Sin números con punto decimal: en hojas con coma decimal (es) Sheets no los entiende y marca #ERROR!.
      // Se compara a centavos con ROUND.
      ['O20', '=ROUND(' + pagadoAlMes('-12') + ',2)>=ROUND($E$25,2)'], ['O21', '=ROUND(' + pagadoAlMes('') + ',2)>=ROUND($E$26,2)']);
  } else if (r.corridaNormal) {
    // Corrida normal: no lleva montos ni porcentajes de inicio y entrega de obra (ni sus validaciones)
    ['D24', 'E24', 'F24', 'D25', 'E25', 'F25', 'D26', 'E26', 'F26', 'O20', 'O21', 'O22', 'P20', 'P21', 'P22', 'Q20', 'Q21', 'Q22']
      .forEach(function (c) { celdas.push([c, '']); });
  }
  if (r.techumbre) celdas.push(['K6', '4. Techumbre'], ['K7', r.techumbre]);
  for (var i = 0; i < MAX_TRAMOS_MSI; i++) {
    var t = plan.tramos[i];
    celdas.push(['G' + (17 + i), t ? t.meses : '']);
    celdas.push(['H' + (17 + i), t ? t.monto : '']);
  }
  // Abonos a capital: columna J, fila 28 + mes (la fila 29 es la mensualidad 1)
  (plan.pagosCapital || []).forEach(function (pc) { celdas.push(['J' + (28 + pc.mes), pc.monto]); });
  return celdas;
}

/* ------------------------------------ OC ------------------------------------ */

/**
 * Valores a escribir en la pestaña OC del machote, a partir de la corrida terminada.
 * v: valores de la corrida { C2, D4, E7, F7, G7, Q4, K7 (techumbre, puede faltar), L7, M7, N7, O6, P6, I7, I9 }
 * extra: { cliente, numeroOC, fecha, prototipo }
 */
function capturaOC(v, extra) {
  var factor = (1 + Number(v.O6)) * (1 + Number(v.P6));
  var redondear = function (x) { return Math.round(x * 100) / 100; };
  var cim = redondear(Number(v.L7 || 0) * factor);
  var barda = redondear(Number(v.M7 || 0) * factor);
  var excedente = redondear(Number(v.N7 || 0) * factor);
  var techumbre = redondear(Number(v.K7 || 0) * factor);
  var construccion = redondear(Number(v.Q4));
  var terreno = redondear(Number(v.I7));
  var total = construccion + cim + barda + excedente + techumbre + terreno;
  return {
    celdas: [
      ['I3', extra.numeroOC || ''],
      ['H7', extra.fecha],
      ['C12', extra.cliente],
      ['H12', v.E7],
      ['C14', v.C2],
      ['H14', v.F7],
      ['D20', v.G7],
      ['H20', extra.prototipo],
      ['F33', construccion],
      ['F35', cim],
      ['F36', barda || ''],
      ['F38', excedente || '']
    ].concat(techumbre ? [['C37', 'Techumbre'], ['F37', techumbre]] : [['F37', '']]).concat([['F41', terreno]]),
    total: total,
    diferenciaContraCorrida: total - Number(v.I9)
  };
}

/** Para pruebas fuera de Apps Script. */
if (typeof module !== 'undefined') {
  module.exports = { calcularCorrida: calcularCorrida, revisarPlan: revisarPlan, sugerirPlan: sugerirPlan,
    planReubicacion: planReubicacion, formulaConTechumbre_: formulaConTechumbre_,
    porcentajesObra: porcentajesObra, VIGENCIAS_OBRA: VIGENCIAS_OBRA,
    capturaCorrida: capturaCorrida, capturaOC: capturaOC, buscarModelo_: buscarModelo_,
    clusterDe_: clusterDe_, numeroLote_: numeroLote_, codigoDesarrollo_: codigoDesarrollo_,
    formulaPctObra_: formulaPctObra_, fechaDeIso_: fechaDeIso_ };
}
