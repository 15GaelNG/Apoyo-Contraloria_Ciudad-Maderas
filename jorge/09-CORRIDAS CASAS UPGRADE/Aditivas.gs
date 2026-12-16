/**
 * Resumen de presupuesto de aditivas (PDF de Proyectos).
 * Recibe el texto del PDF (Drive lo convierte; ver Generador.gs), obtiene los datos, revisa que sus cuentas
 * cuadren y los compara con el registro. No usa servicios de Google, para poder probarlo fuera de Apps Script.
 */

var VALIDACIONES_ADITIVAS = [
  { id: 'adiLote', titulo: 'Resumen del lote destino' },
  { id: 'adiCuentas', titulo: 'Cuentas del resumen (utilidad, indirectos, totales)' },
  { id: 'adiPrototipo', titulo: 'Prototipo en la lista del simulador' },
  { id: 'adiM2', titulo: 'm² del prototipo = superficie del simulador' },
  { id: 'adiCosto', titulo: 'Costo m², tramitología, utilidad e indirectos del simulador' },
  { id: 'adiConceptos', titulo: 'Aditivas que acepta el simulador' }
];

/* ------------------------------------ Lectura ------------------------------------ */

/** Montos con espacios sueltos como "$ 1 ,328,595.00" → 1328595. */
function montoTexto_(s) {
  var t = String(s || '');
  if (t.indexOf('$') >= 0) t = t.slice(t.indexOf('$') + 1);
  // Quita los espacios dentro del número: "1 ,328,595.00", "1 00,495.50", "2 , 166 , 274 . 15"
  t = t.replace(/^\s+/, '').replace(/(\d)\s+(?=[\d,.])/g, '$1').replace(/([,.])\s+(?=\d)/g, '$1');
  var m = /\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?/.exec(t);
  return m ? Number(m[0].replace(/,/g, '')) : null;
}

var RE_MONTO_ = /\d{1,3}(?:\s?,\s?\d{3})+(?:\.\d+)?|\d+\.\d+|\d+/;

/**
 * Busca la primera línea entre `desde` y `hasta` que empieza con la etiqueta.
 * Regresa { resto, linea, siguiente }: el texto que sigue a la etiqueta y la primera de las 3 líneas siguientes
 * con un número (Drive a veces separa la etiqueta y el monto al convertir tablas).
 */
function buscarEtiqueta_(lineas, etiqueta, desde, hasta) {
  hasta = hasta === undefined ? lineas.length : hasta;
  for (var i = desde || 0; i < hasta; i++) {
    var m = etiqueta.exec(lineas[i]);
    if (!m) continue;
    var siguiente = '';
    for (var j = i + 1; j < Math.min(hasta, i + 4); j++) {
      if (RE_MONTO_.test(lineas[j]) && !/^[A-Z]/.test(lineas[j].replace(/^[\s$]+/, ''))) { siguiente = lineas[j]; break; }
    }
    return { resto: lineas[i].slice(m.index + m[0].length).replace(/^[\s:]+/, ''), antes: lineas[i].slice(0, m.index),
      linea: i, siguiente: siguiente, proxima: i + 1 < hasta ? lineas[i + 1] : '' };
  }
  return null;
}

function tipoAditiva_(titulo) {
  var t = sinAcentos_(titulo).toUpperCase();
  if (/CIMENTACION/.test(t)) return 'cimentacion';
  if (/BARDA/.test(t)) return 'barda';
  if (/TERRENO EXC|EXCEDENTE/.test(t)) return 'terrenoExcedente';
  if (/TECHUMBRE/.test(t)) return 'techumbre';   // CONÍFERAS 017: "4. Techumbre" (va en K7 de la corrida)   // el PDF de SAGUARO 18 dice "TERRENO EXCENTE" 
  return 'otra';
}

/** Lee el texto del resumen. Regresa null si no parece un resumen de presupuesto de aditivas. */
function leerResumenAditivas(texto) {
  var lineas = String(texto || '').replace(/\r/g, '').split('\n')
    .map(function (l) { return l.replace(/ /g, ' ').replace(/[ \t]+/g, ' ').trim(); })
    .filter(function (l) { return l; });
  var norm = lineas.map(function (l) { return sinAcentos_(l).toUpperCase(); });
  var iResumen = norm.findIndex(function (l) { return /RESUMEN DE PRESUPUESTO/.test(l); });
  if (iResumen < 0) return null;
  var iAditivas = norm.findIndex(function (l, i) { return i > iResumen && /^ADITIVAS$/.test(l); });
  var iTotalAdi = norm.findIndex(function (l) { return /TOTAL DE ADITIVAS/.test(l); });
  var finConstruccion = iAditivas >= 0 ? iAditivas : lineas.length;
  // Encabezado: "LOTE 95" o (conversión de Google) "LOTE" y en el renglón siguiente "95"
  var textoDe = function (re) {
    var v = buscarEtiqueta_(norm, re, 0, iResumen);
    if (!v) return '';
    if (v.resto) return lineas[v.linea].slice(lineas[v.linea].length - v.resto.length).trim();
    var etiquetas = /^(DESARROLLO|CONDOMINIO|LOTE|PROTOTIPO|CONSTRUCTOR|FECHA|FOLIO|RESUMEN)\b/;
    return v.proxima && !etiquetas.test(v.proxima) ? lineas[v.linea + 1] : '';
  };
  var monto = function (re, desde, hasta) {
    var v = buscarEtiqueta_(norm, re, desde, hasta);
    if (!v) return null;
    var x = montoTexto_(v.resto.replace(/^[^\d$]*(?=\$)/, ''));
    return x !== null && /\d/.test(v.resto) ? x : montoTexto_(v.siguiente);
  };
  // "UTILIDAD 50% $ 664,297.50", o en renglones: "UTILIDAD" / "50%" / "$ 664,297.50"
  var pct = function (re, desde, hasta) {
    var v = buscarEtiqueta_(norm, re, desde, hasta);
    if (!v) return null;
    var tope = hasta === undefined ? norm.length : hasta;
    var texto = v.resto, j = v.linea + 1;
    while (!/%/.test(texto) && j < Math.min(tope, v.linea + 3)) texto += ' ' + norm[j++];
    var m = /^\s*(\d+(?:\.\d+)?)\s*%\s*(.*)$/.exec(texto);
    if (!m) return null;
    var resto = m[2];
    while (!/\d/.test(resto) && j < Math.min(tope, v.linea + 5)) resto += ' ' + norm[j++];
    return { pct: Number(m[1]) / 100, monto: montoTexto_(resto) };
  };
  // Totales: el monto puede venir después de la etiqueta, antes ("160,527.09$ TOTAL DE ADITIVAS"),
  // en el renglón siguiente o en el anterior; si hay duda se toma el que cuadra con la suma
  var total = function (re, desde, suma) {
    var v = buscarEtiqueta_(norm, re, desde);
    if (!v) return null;
    if (/\d/.test(v.resto)) return montoTexto_(v.resto);
    if (/\d/.test(v.antes)) return montoTexto_(v.antes.replace(/\$/g, ''));
    var candidatos = [];
    if (v.siguiente) candidatos.push(montoTexto_(v.siguiente));
    for (var k = v.linea - 1; k >= Math.max(0, v.linea - 3); k--) {
      if (/^[\s$]*\d/.test(norm[k])) { candidatos.push(montoTexto_(norm[k])); break; }
      if (/[A-Z]/.test(norm[k])) break;
    }
    var cuadra = candidatos.filter(function (x) { return suma !== null && Math.abs(x - suma) <= 0.05; })[0];
    return cuadra !== undefined ? cuadra : (candidatos.length ? candidatos[0] : null);
  };

  var r = {
    desarrollo: textoDe(/^DESARROLLO\b/), condominio: textoDe(/^CONDOMINIO\b/), lote: textoDe(/^LOTE\b/),
    prototipo: textoDe(/^PROTOTIPO\b/), fecha: textoDe(/^FECHA\b/), folio: textoDe(/^FOLIO\b/),
    m2: monto(/^M2 PROYECTO\b/, iResumen, finConstruccion),
    costoM2: monto(/^COSTO X M2\b/, iResumen, finConstruccion),
    tramitologia: monto(/^TRAMITOLOGIA\b/, iResumen, finConstruccion) || 0,
    costo: monto(/^COSTO CONSTRUCCION\b/, iResumen, finConstruccion),
    utilidad: pct(/^UTILIDAD\b/, iResumen, finConstruccion),
    indirectos: pct(/^INDIRECTOS\b/, iResumen, finConstruccion),
    totalConstruccion: monto(/^TOTAL DE CONSTRUCCION(?! \+)/, iResumen, finConstruccion),
    aditivas: [],
    totalAditivas: 0,
    totalGeneral: null
  };

  // Aditivas: "1. CIMENTACIÓN ...", "2. BARDA PERIMETRAL", ... cada una con costo, utilidad, indirectos y total
  if (iAditivas >= 0) {
    var fin = iTotalAdi >= 0 ? iTotalAdi : lineas.length;
    var inicios = [];
    for (var i = iAditivas + 1; i < fin; i++) if (/^\d+\s*[.)-]\s*[A-Z]/.test(norm[i])) inicios.push(i);
    inicios.forEach(function (ini, k) {
      var hasta = k + 1 < inicios.length ? inicios[k + 1] : fin;
      var titulo = lineas[ini].replace(/^\d+\s*[.)-]\s*/, '');
      var u = pct(/^UTILIDAD\b/, ini, hasta), ind = pct(/^INDIRECTOS\b/, ini, hasta);
      var iTotal = buscarEtiqueta_(norm, /^TOTAL\b/, ini, hasta);
      r.aditivas.push({
        nombre: titulo, tipo: tipoAditiva_(titulo), costo: monto(/^COSTO CONSTRUCCION\b/, ini, hasta),
        utilidad: u, indirectos: ind, total: iTotal ? monto(/^TOTAL\b/, iTotal.linea, hasta) : null
      });
    });
  }
  var sumaAditivas = r.aditivas.reduce(function (s, a) { return s + (a.total || 0); }, 0);
  if (iTotalAdi >= 0) r.totalAditivas = total(/TOTAL DE ADITIVAS/, iTotalAdi, sumaAditivas);
  r.totalGeneral = total(/TOTAL DE CONSTRUCCION \+ ADITIVAS/, 0,
    r.totalConstruccion === null ? null : r.totalConstruccion + (r.totalAditivas || 0));
  r.revision = revisarCuentasResumen_(r);
  return r;
}

/** Revisa que las cuentas del resumen cuadren (si no, se leyó mal o el resumen trae un error). */
function revisarCuentasResumen_(r) {
  var fallas = [];
  var cerca = function (a, b) { return a !== null && b !== null && Math.abs(a - b) <= 0.05; };
  var bloque = function (nombre, base, u, ind, total) {
    if (base === null || !u || !ind || total === null) { fallas.push(nombre + ': no se pudo leer completo'); return; }
    if (!cerca(base * u.pct, u.monto)) fallas.push(nombre + ': utilidad ' + formatoNumero_(u.monto) + ' ≠ ' + formatoNumero_(base * u.pct));
    if (!cerca((base + u.monto) * ind.pct, ind.monto)) fallas.push(nombre + ': indirectos ' + formatoNumero_(ind.monto) + ' ≠ ' + formatoNumero_((base + u.monto) * ind.pct));
    if (!cerca(base + u.monto + ind.monto, total)) fallas.push(nombre + ': total ' + formatoNumero_(total) + ' ≠ ' + formatoNumero_(base + u.monto + ind.monto));
  };
  if (r.m2 === null || r.costoM2 === null) fallas.push('No se leyeron los m² o el costo por m²');
  else if (!cerca(r.m2 * r.costoM2, r.costo)) fallas.push('Costo construcción ' + formatoNumero_(r.costo) + ' ≠ m² × costo m² ' + formatoNumero_(r.m2 * r.costoM2));
  bloque('Construcción', r.costo === null ? null : r.costo + r.tramitologia, r.utilidad, r.indirectos, r.totalConstruccion);
  var suma = 0;
  r.aditivas.forEach(function (a) { bloque(a.nombre, a.costo, a.utilidad, a.indirectos, a.total); suma += a.total || 0; });
  if (!cerca(suma, r.totalAditivas || 0)) fallas.push('Total de aditivas ' + formatoNumero_(r.totalAditivas) + ' ≠ suma ' + formatoNumero_(suma));
  if (!cerca((r.totalConstruccion || 0) + (r.totalAditivas || 0), r.totalGeneral)) fallas.push('Total construcción + aditivas no cuadra');
  return fallas;
}

/* ----------------------------------- Validación ----------------------------------- */

/**
 * Compara el resumen con el registro y con las listas del simulador.
 * listas: { modelos: [{nombre, superficie}] }
 */
function validarResumenAditivas(fila, ra, listas, p) {
  p = p || PARAMETROS_DEFAULT;
  var r = {};
  if (!ra) {
    var motivo = 'Sin resumen de aditivas en la carpeta del caso';
    VALIDACIONES_ADITIVAS.forEach(function (v) { r[v.id] = resultado_(NIVEL.NA, motivo); });
    if (p.EXIGIR_RESUMEN_ADITIVAS) r.adiLote = resultado_(NIVEL.ERROR, motivo + ' (requerido)');
    return resumirLista_(VALIDACIONES_ADITIVAS, r);
  }
  // Que sea del lote destino: desarrollo, condominio y número de lote
  var lote = normalizarLote_(fila.loteDestino);
  var codigo = codigoDesarrollo_(fila.desarrolloDestino, fila.loteDestino);
  var difs = [];
  if (ra.desarrollo && ra.desarrollo.replace(/[^A-Z0-9]/gi, '').toUpperCase() !== codigo) difs.push('desarrollo ' + ra.desarrollo);
  var cluster = clusterDe_(fila.clusterDestino, fila.loteDestino);
  var cond = sinAcentos_(ra.condominio || '').toUpperCase().replace(/^PREMIUM\s+/, '').trim();
  if (cond && cluster && cond !== sinAcentos_(cluster).toUpperCase()) difs.push('condominio ' + ra.condominio);
  if (montoTexto_(ra.lote) !== numeroLote_(fila.loteDestino)) difs.push('lote ' + ra.lote);
  var deOrigen = ra.desarrollo.replace(/[^A-Z0-9]/gi, '').toUpperCase() === codigoDesarrollo_('', fila.loteOrigen) &&
    montoTexto_(ra.lote) === numeroLote_(fila.loteOrigen);
  var leido = [ra.desarrollo, ra.condominio, ra.lote && 'lote ' + ra.lote].filter(String).join(' ') || 'sin datos del lote';
  r.adiLote = deOrigen ? resultado_(NIVEL.ERROR, 'Es el resumen del lote ORIGEN (' + leido + (ra.fecha ? ', del ' + ra.fecha : '') +
      '); se necesita el resumen de aditivas del lote destino ' + lote) :
    difs.length ? resultado_(NIVEL.ERROR, 'El resumen es de otro lote (' + leido + '); el destino es ' + lote) :
    resultado_(NIVEL.OK, (ra.folio ? 'Folio ' + ra.folio + ' · ' : '') + (ra.fecha ? 'del ' + ra.fecha : ''));

  r.adiCuentas = ra.revision.length ? resultado_(NIVEL.ERROR, ra.revision.join(' · ') + ' — captura los montos a mano') : resultado_(NIVEL.OK);

  var modelo = buscarModelo_(ra.prototipo, listas.modelos.map(function (m) { return m.nombre; }));
  var deLista = listas.modelos.filter(function (m) { return m.nombre === modelo; })[0];
  r.adiPrototipo = modelo ? resultado_(NIVEL.OK, ra.prototipo + ' → ' + modelo) :
    resultado_(NIVEL.AVISO, 'No se encontró "' + ra.prototipo + '" en la lista del simulador: elige el modelo en el panel');
  var modeloKardex = buscarModelo_(fila.modeloDestino, listas.modelos.map(function (m) { return m.nombre; }));
  if (modelo && modeloKardex && modeloKardex !== modelo) {
    r.adiPrototipo = resultado_(NIVEL.AVISO, 'El resumen es de ' + modelo + ' y el Kardex dice ' + String(fila.modeloDestino || '').trim());
  }
  r.adiM2 = !deLista || ra.m2 === null ? resultado_(NIVEL.NA, 'Sin modelo para comparar') :
    (Math.abs(deLista.superficie - ra.m2) <= 0.01 ? resultado_(NIVEL.OK) :
      resultado_(NIVEL.ERROR, 'Resumen ' + ra.m2 + ' m² / simulador ' + deLista.superficie + ' m² (' + modelo + ')'));

  var fuera = [];
  if (OPCIONES_CORRIDA.costoM2Casa.indexOf(ra.costoM2) < 0) fuera.push('costo m² ' + formatoNumero_(ra.costoM2));
  if (OPCIONES_CORRIDA.tramitologia.indexOf(ra.tramitologia) < 0) fuera.push('tramitología ' + formatoNumero_(ra.tramitologia));
  if (!ra.utilidad || OPCIONES_CORRIDA.utilidad.indexOf(ra.utilidad.pct) < 0) fuera.push('utilidad ' + (ra.utilidad ? ra.utilidad.pct * 100 + '%' : '—'));
  if (!ra.indirectos || Math.abs(ra.indirectos.pct - OPCIONES_CORRIDA.indirectos) > 1e-9) fuera.push('indirectos ' + (ra.indirectos ? ra.indirectos.pct * 100 + '%' : '—'));
  r.adiCosto = fuera.length ? resultado_(NIVEL.ERROR, 'No están en las opciones del simulador: ' + fuera.join(', ')) : resultado_(NIVEL.OK);

  var otras = ra.aditivas.filter(function (a) { return a.tipo === 'otra'; });
  var repetidas = ['cimentacion', 'barda', 'terrenoExcedente', 'techumbre'].filter(function (t) {
    return ra.aditivas.filter(function (a) { return a.tipo === t; }).length > 1;
  });
  r.adiConceptos = otras.length || repetidas.length ? resultado_(NIVEL.ERROR,
    (otras.length ? 'El simulador solo tiene cimentación, barda, terreno excedente y techumbre; el resumen trae: ' + otras.map(function (a) { return a.nombre; }).join(', ') : '') +
    (repetidas.length ? ' Conceptos repetidos: ' + repetidas.join(', ') : '')) :
    resultado_(NIVEL.OK, ra.aditivas.map(function (a) { return a.nombre.toLowerCase() + ' $' + formatoNumero_(a.costo); }).join(' · '));
  return resumirLista_(VALIDACIONES_ADITIVAS, r);
}

/** Valores del panel a partir del resumen (solo si sus cuentas cuadran). */
function valoresDesdeResumen(ra, listas) {
  if (!ra || ra.revision.length) return null;
  var suma = function (tipo) {
    return ra.aditivas.filter(function (a) { return a.tipo === tipo; }).reduce(function (s, a) { return s + a.costo; }, 0);
  };
  return {
    modelo: buscarModelo_(ra.prototipo, listas.modelos.map(function (m) { return m.nombre; })),
    costoM2Casa: ra.costoM2, tramitologia: ra.tramitologia, utilidad: ra.utilidad ? ra.utilidad.pct : null,
    cimentacion: suma('cimentacion'), barda: suma('barda'), terrenoExcedente: suma('terrenoExcedente'), techumbre: suma('techumbre'),
    totalGeneral: ra.totalGeneral
  };
}

function resumirLista_(lista, r) {
  var errores = 0, avisos = 0;
  lista.forEach(function (v) {
    if (r[v.id].nivel === NIVEL.ERROR) errores++;
    if (r[v.id].nivel === NIVEL.AVISO) avisos++;
  });
  return { estado: errores ? NIVEL.ERROR : (avisos ? NIVEL.AVISO : NIVEL.OK), errores: errores, avisos: avisos, resultados: r };
}
