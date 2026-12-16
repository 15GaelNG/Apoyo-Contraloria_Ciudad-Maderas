/**
 * Reglas de validación del Kardex Casas Upgrade.
 * Este archivo no usa servicios de Google: solo recibe los valores de una fila
 * y regresa los hallazgos, para poder probarlo fuera de Apps Script.
 */

var NIVEL = { OK: 'OK', AVISO: 'AVISO', ERROR: 'ERROR', NA: 'N/A' };

/** Parámetros de la política. Se pueden cambiar en la hoja "Config". */
var PARAMETROS_DEFAULT = {
  MSI_EXTRA: 12,          // meses sin intereses adicionales por Upgrade
  MSI_TOPE: 60,           // tope de meses sin intereses acumulados
  TOLERANCIA_PESOS: 5,    // diferencia aceptada en montos ($)
  TOLERANCIA_M2: 0.05,    // diferencia aceptada en precio por m² ($)
  TOLERANCIA_SUPERFICIE: 0.01, // diferencia aceptada en superficie contra el inventario (m²)
  EXIGIR_ESTADO_CUENTA: 1,    // 1 = no se genera la corrida sin estados de cuenta de Neodata; 0 = opcional
  EXIGIR_RESUMEN_ADITIVAS: 1, // 1 = no se genera la corrida sin el resumen de aditivas; 0 = opcional
  EXIGIR_CORRIDA_ORIGEN: 1    // 1 = no se genera la corrida sin la corrida del sistema del lote origen; 0 = opcional
};

/** Encabezados del inventario de lotes que usa el validador (se buscan por nombre). */
var COLUMNAS_INVENTARIO = {
  lote: 'LOTE',
  superficie: 'SUPERFICIE',
  total: 'TOTAL CON DESCUENTOS',
  estatus: 'ESTATUS',
  cliente: 'CLIENTE'
};

/** Encabezados del Kardex que usa el validador (se buscan por nombre). */
var COLUMNAS = {
  fusion: 'FUSION',
  loteOrigen: 'LOTE ORIGEN',
  cliente: 'NOMBRE DE CLIENTE',
  fechaEntregaOrigen: 'FECHA DE ENTREGA LOTE ORIGEN',
  fechaInicioConstruccion: 'FECHA DE INICIO DE CONTRUCCION',
  modeloOrigen: 'MODELO DE CASA ORIGEN',
  supOrigen: 'SUPERFICIE LOTE ORIGEN',
  m2Origen: '$M2 ORIGEN',
  costoOrigen: 'COSTO TOTAL ORIGEN',
  msiTotales: 'MSI TOTALES ORIGEN',
  msiCubiertos: 'MSI CUBIERTOS ORIGEN',
  msiRestantes: 'MSI RESTANTES',
  plazoOrigen: 'PLAZO TOTAL ORIGEN',
  aportadoTerreno: 'APORTADO TERRENO',
  aportadoCasa: 'APORTADO CASA',
  totalAportado: 'TOTAL APORTADO',
  capitalPagado: 'CAPITAL PAGADO',
  fechaUltimaAportacion: 'FECHA ULTIMA APORTACION',
  loteDestino: 'LOTE DESTINO',
  modeloDestino: 'MODELO CASA DESTINO',
  supDestino: 'SUPERFICIE LOTE DESTINO',
  supGratis: 'SUPERFICIE GRATIS',
  esquema: 'ESQUEMA',
  m2Destino: '$M2 DESTINO',
  costoDestino: 'COSTO FINAL DESTINO',
  msiDestino: 'MSI TOTALES DESTINO',
  plazoDestino: 'PLAZO FINAL DESTINO',
  fechaInicioMensualidad: 'FECHA DE INICIO DE MENSUALIDAD',
  estatusUpgrade: 'ESTATUS UPGRADE',
  estatusCasas: 'ESTATUS CASAS'
};

/** Columnas del Kardex que solo usa el generador de corridas (no son obligatorias). */
var COLUMNAS_OPCIONALES = {
  clusterOrigen: 'CLUSTER ORIGEN',
  desarrolloDestino: 'DESARROLLO DESTINO',
  clusterDestino: 'CLUSTER DESTINO',
  numeroOC: 'NO. DE ORDEN DE COMPRA'
};

/** Validaciones, en el orden en que salen como columnas del reporte. */
var VALIDACIONES = [
  { id: 'formato', titulo: 'Formato de captura' },
  { id: 'msiRestantes', titulo: 'MSI restantes = totales − cubiertos' },
  { id: 'msiDestino', titulo: 'MSI destino = restantes + 12 (tope 60)' },
  { id: 'plazoDestino', titulo: 'Plazo destino = plazo origen − cubiertos' },
  { id: 'totalAportado', titulo: 'Total aportado = terreno + casa' },
  { id: 'capitalPagado', titulo: 'Capital pagado = total aportado' },
  { id: 'costoOrigen', titulo: 'Costo origen = superficie × $m²' },
  { id: 'costoDestino', titulo: 'Costo destino = $m² origen × menor superficie' },
  { id: 'm2Destino', titulo: '$m² destino = costo destino ÷ superficie' },
  { id: 'superficie', titulo: 'Superficie destino contra esquema' },
  { id: 'fechaInicio', titulo: 'Inicio mensualidad = mes siguiente a última aportación' },
  { id: 'modelo', titulo: 'Mismo modelo de casa' },
  // Nivel 2: contra el inventario de lotes
  { id: 'invSupOrigen', titulo: 'Inventario: superficie lote origen', fuente: 'inventario' },
  { id: 'invClienteOrigen', titulo: 'Inventario: cliente del lote origen', fuente: 'inventario' },
  { id: 'invCostoOrigen', titulo: 'Inventario: costo origen = total con descuentos', fuente: 'inventario' },
  { id: 'invSupDestino', titulo: 'Inventario: superficie lote destino', fuente: 'inventario' },
  { id: 'invEstatusDestino', titulo: 'Inventario: lote destino disponible para el cliente', fuente: 'inventario' }
];

var CAMPOS_NUMERICOS = ['supOrigen', 'm2Origen', 'costoOrigen', 'msiTotales', 'msiCubiertos',
  'msiRestantes', 'plazoOrigen', 'aportadoTerreno', 'aportadoCasa', 'totalAportado',
  'capitalPagado', 'supDestino', 'm2Destino', 'costoDestino', 'msiDestino', 'plazoDestino'];
var CAMPOS_FECHA = ['fechaUltimaAportacion', 'fechaInicioMensualidad', 'fechaInicioConstruccion'];

var NOMBRES_CAMPO = {
  supOrigen: 'Sup. origen', m2Origen: '$m² origen', costoOrigen: 'Costo origen',
  msiTotales: 'MSI totales', msiCubiertos: 'MSI cubiertos', msiRestantes: 'MSI restantes',
  plazoOrigen: 'Plazo origen', aportadoTerreno: 'Aportado terreno', aportadoCasa: 'Aportado casa',
  totalAportado: 'Total aportado', capitalPagado: 'Capital pagado', supDestino: 'Sup. destino',
  m2Destino: '$m² destino', costoDestino: 'Costo destino', msiDestino: 'MSI destino',
  plazoDestino: 'Plazo destino', fechaUltimaAportacion: 'Fecha última aportación',
  fechaInicioMensualidad: 'Fecha inicio mensualidad', fechaInicioConstruccion: 'Fecha inicio construcción'
};

/* ----------------------------- Lectura de valores ----------------------------- */

function esFecha_(v) {
  return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
}

function vacio_(v) {
  return v === null || v === undefined || (typeof v === 'string' && v.replace(/\s/g, '') === '');
}

/**
 * Convierte un valor del Kardex en número.
 * Acepta números y textos como "$1,028,970.58", "$1.028.970,58", "683,070.48" o "112,6".
 * Regresa { valor, texto } (texto = venía capturado como texto) o null si está vacío.
 * valor es NaN si no es un número (por ejemplo "N/A" o "LIQUIDADO").
 */
function leerNumero_(v) {
  if (vacio_(v)) return null;
  if (typeof v === 'number') return { valor: v, texto: false };
  if (esFecha_(v)) return { valor: NaN, texto: false };
  var s = String(v).replace(/[$\s]|m2|m²/gi, '');
  if (!/^-?[\d.,]+$/.test(s)) return { valor: NaN, texto: true };
  var punto = s.lastIndexOf('.'), coma = s.lastIndexOf(',');
  if (punto >= 0 && coma >= 0) {
    // El separador que aparece al final es el decimal
    s = punto > coma ? s.replace(/,/g, '') : s.replace(/\./g, '').replace(',', '.');
  } else if (coma >= 0) {
    var decimales = s.length - coma - 1;
    var variasComas = s.indexOf(',') !== coma;
    s = (decimales === 3 || variasComas) ? s.replace(/,/g, '') : s.replace(',', '.');
  } else if (punto >= 0 && s.indexOf('.') !== punto) {
    s = s.replace(/\./g, ''); // "1.028.970" = miles
  }
  return { valor: Number(s), texto: true };
}

var MESES_ = { ene: 0, feb: 1, mar: 2, abr: 3, may: 4, jun: 5, jul: 6, ago: 7, sep: 8, oct: 9, nov: 10, dic: 11 };

/** Convierte un valor en fecha. Acepta fechas y textos "dd/mm/aaaa", "dd-mm-aaaa" o "09-sep-26". */
function leerFecha_(v) {
  if (vacio_(v)) return null;
  if (esFecha_(v)) return { valor: v, texto: false };
  var s = String(v).trim().toLowerCase(), m;
  if ((m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})$/))) {
    return { valor: new Date(anio_(m[3]), Number(m[2]) - 1, Number(m[1])), texto: true };
  }
  if ((m = s.match(/^(\d{1,2})[\/-]([a-z]{3})[a-z]*[\/-](\d{2,4})$/)) && MESES_[m[2]] !== undefined) {
    return { valor: new Date(anio_(m[3]), MESES_[m[2]], Number(m[1])), texto: true };
  }
  return { valor: null, texto: true };
}

function anio_(s) {
  var n = Number(s);
  return n < 100 ? 2000 + n : n;
}

/* ------------------------------ Utilidades ------------------------------ */

function formatoNumero_(n, decimales) {
  if (n === null || n === undefined || isNaN(n)) return '—';
  var d = decimales === undefined ? 2 : decimales;
  var partes = Math.abs(n).toFixed(d).split('.');
  partes[0] = partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (n < 0 ? '−' : '') + partes.join('.');
}

function formatoFecha_(f) {
  if (!f) return '—';
  var dd = ('0' + f.getDate()).slice(-2), mm = ('0' + (f.getMonth() + 1)).slice(-2);
  return dd + '/' + mm + '/' + f.getFullYear();
}

function mismaFecha_(a, b) {
  return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

/** Suma meses conservando el día (como EDATE de Excel). */
function sumarMeses_(f, meses) {
  var r = new Date(f.getFullYear(), f.getMonth() + meses, 1);
  var ultimoDia = new Date(r.getFullYear(), r.getMonth() + 1, 0).getDate();
  r.setDate(Math.min(f.getDate(), ultimoDia));
  return r;
}

function sinAcentos_(s) {
  return String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

/** Clave del lote: "cmpyuc-arah-095 -R" → "CMPYUC-ARAH-095". */
function normalizarLote_(v) {
  if (vacio_(v)) return '';
  var s = String(v).toUpperCase().replace(/\s+/g, '');
  var m = s.match(/[A-Z0-9]+-[A-Z0-9]+-\d+/);
  return m ? m[0] : s;
}

function normalizarNombre_(v) {
  if (vacio_(v)) return '';
  return sinAcentos_(String(v).toUpperCase()).replace(/[^A-Z\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

/** Mismo cliente: iguales, uno contiene al otro, o todas las palabras del nombre corto están en el largo. */
function mismoCliente_(a, b) {
  if (!a || !b) return false;
  if (a === b || a.indexOf(b) >= 0 || b.indexOf(a) >= 0) return true;
  var pa = a.split(' '), pb = b.split(' ');
  var corto = pa.length <= pb.length ? pa : pb, largo = corto === pa ? pb : pa;
  return corto.length >= 2 && corto.every(function (x) { return largo.indexOf(x) >= 0; });
}

/** Tipo de estatus del lote en el inventario. */
function clasificarEstatus_(estatus) {
  var s = sinAcentos_(estatus || '').toLowerCase().replace(/\s+/g, ' ').trim();
  if (/^bloqueado por solicitud de documentacion/.test(s)) return 'reservado';
  if (/^(apartado|contratado|intercambio)/.test(s)) return 'ocupado';
  if (/^disponible/.test(s)) return 'disponible';
  return 'otro';
}

function textoEstatus_(e) {
  return String(e || '').replace(/\s+/g, ' ').trim();
}

function resultado_(nivel, mensaje) {
  return { nivel: nivel, mensaje: mensaje || '' };
}

function comparar_(esperado, capturado, tolerancia, decimales) {
  if (Math.abs(esperado - capturado) <= tolerancia) return resultado_(NIVEL.OK);
  return resultado_(NIVEL.ERROR, 'Esperado ' + formatoNumero_(esperado, decimales) +
    ' / capturado ' + formatoNumero_(capturado, decimales));
}

/** Modelo base de la casa: familia + número + si lleva roof. Ej. "NOVA 7 ROOF". */
function modeloBase_(texto) {
  if (vacio_(texto)) return null;
  var s = String(texto).toUpperCase();
  var m = s.match(/(ALBA|AURA|NOVA|STELLA|AQUA|LUCERO|ANTARA|DOMUM|DOMUN)\s*-?\s*(\d+)?/);
  if (!m) return null;
  var familia = m[1] === 'DOMUN' ? 'DOMUM' : m[1];
  // "ROOF (NO INCLUYE)" y "SIN ROOF" no llevan roof; "C/ROOF", "+ROOF", "ROOF (SI INCLUYE)" sí
  var roof = /ROOF/.test(s) && !/SIN ROOF|ROOF\s*\(NO INCLUYE\)/.test(s);
  return familia + (m[2] ? ' ' + m[2] : '') + (roof ? ' ROOF' : '');
}

/* ------------------------------ Reubicación ------------------------------ */

/**
 * Reubicación de casa: lotes del listado de obra suspendida (LIRIO / LAMAY), a los que se les respetan las
 * condiciones de su compra original (caso LAMH-039 → CONH-017). En el Kardex se reconocen porque la fecha de
 * entrega del lote origen dice "DENTRO DE LISTADO …". Es una sugerencia: en el panel se puede activar o quitar.
 * Regresa { si, motivo }.
 */
function esReubicacion_(fila) {
  var entrega = vacio_(fila.fechaEntregaOrigen) || esFecha_(fila.fechaEntregaOrigen) ? '' : String(fila.fechaEntregaOrigen).trim();
  if (/LISTADO/i.test(entrega)) return { si: true, motivo: 'Lote origen del listado de obra suspendida ("' + entrega + '")' };
  return { si: false, motivo: '' };
}

/* ------------------------------ Validación ------------------------------ */

/**
 * Valida una fila del Kardex.
 * @param {Object} fila  valores por campo (llaves de COLUMNAS), tal como vienen de la hoja
 * @param {Object} p     parámetros (PARAMETROS_DEFAULT)
 * @param {Object} inv   opcional: { origen, destino } del inventario (ver validarInventario_)
 * @param {Object} opciones opcional: { reubicacion: true/false }; sin valor se usa esReubicacion_
 * @return {Object} { estado, errores, avisos, resultados: { idValidacion: {nivel, mensaje} } }
 */
function validarFila(fila, p, inv, opciones) {
  p = p || PARAMETROS_DEFAULT;
  var reubicacion = opciones && typeof opciones.reubicacion === 'boolean' ? opciones.reubicacion : esReubicacion_(fila).si;
  var r = {};
  var n = {}, textoNum = [], noNumericos = [];

  CAMPOS_NUMERICOS.forEach(function (c) {
    var x = leerNumero_(fila[c]);
    n[c] = x && !isNaN(x.valor) ? x.valor : null;
    if (x && x.texto && !isNaN(x.valor)) textoNum.push(NOMBRES_CAMPO[c]);
    if (x && isNaN(x.valor)) noNumericos.push(NOMBRES_CAMPO[c] + ' ("' + String(fila[c]).trim() + '")');
  });
  var f = {}, textoFecha = [];
  CAMPOS_FECHA.forEach(function (c) {
    var x = leerFecha_(fila[c]);
    f[c] = x ? x.valor : null;
    if (x && x.texto) textoFecha.push(NOMBRES_CAMPO[c]);
  });

  // 1. Formato de captura
  var avisosFormato = [];
  if (textoNum.length) avisosFormato.push('Números capturados como texto: ' + textoNum.join(', '));
  if (textoFecha.length) avisosFormato.push('Fechas capturadas como texto: ' + textoFecha.join(', '));
  if (noNumericos.length) avisosFormato.push('Sin valor numérico: ' + noNumericos.join(', '));
  r.formato = avisosFormato.length ? resultado_(NIVEL.AVISO, avisosFormato.join(' · ')) : resultado_(NIVEL.OK);

  // Las fusiones (2 lotes en 1 o 1 en 2) cambian las cuentas: solo se revisa el formato
  var fusion = leerNumero_(fila.fusion);
  if (fusion && !isNaN(fusion.valor)) {
    var motivo = 'Fusión ' + fusion.valor + ': revisión manual';
    VALIDACIONES.forEach(function (v) { if (v.id !== 'formato') r[v.id] = resultado_(NIVEL.NA, motivo); });
    return resumir_(r);
  }

  // Si el cliente ya cubrió todos sus MSI, los restantes son 0 (no negativos)
  var restantesEsperados = n.msiTotales !== null && n.msiCubiertos !== null ?
    Math.max(0, n.msiTotales - n.msiCubiertos) : null;

  // 2. MSI restantes
  if (restantesEsperados === null || n.msiRestantes === null) {
    r.msiRestantes = resultado_(NIVEL.NA, 'Faltan MSI totales, cubiertos o restantes');
  } else {
    r.msiRestantes = comparar_(restantesEsperados, n.msiRestantes, 0, 0);
    if (r.msiRestantes.nivel === NIVEL.ERROR && n.msiRestantes < 0) {
      r.msiRestantes.mensaje += ' (no puede ser negativo: el cliente ya cubrió todos sus MSI)';
    }
  }

  // 3. MSI destino
  if (restantesEsperados === null || n.msiDestino === null) {
    r.msiDestino = resultado_(NIVEL.NA, 'Faltan MSI origen o MSI destino');
  } else {
    var sinTope = restantesEsperados + p.MSI_EXTRA;
    var esperado = Math.min(sinTope, p.MSI_TOPE);
    r.msiDestino = comparar_(esperado, n.msiDestino, 0, 0);
    if (r.msiDestino.nivel === NIVEL.ERROR && n.msiDestino > p.MSI_TOPE) {
      r.msiDestino.mensaje += ' (rebasa el tope de ' + p.MSI_TOPE + ')';
    }
  }

  // 4. Plazo destino
  if (n.plazoOrigen === null || n.msiCubiertos === null || n.plazoDestino === null) {
    r.plazoDestino = resultado_(NIVEL.NA, 'Faltan plazo origen, MSI cubiertos o plazo destino');
  } else {
    r.plazoDestino = comparar_(n.plazoOrigen - n.msiCubiertos, n.plazoDestino, 0, 0);
  }

  // 5. Total aportado
  if (n.totalAportado === null || (n.aportadoTerreno === null && n.aportadoCasa === null)) {
    r.totalAportado = resultado_(NIVEL.NA, 'Faltan aportaciones');
  } else {
    r.totalAportado = comparar_((n.aportadoTerreno || 0) + (n.aportadoCasa || 0), n.totalAportado, p.TOLERANCIA_PESOS);
    if (r.totalAportado.nivel === NIVEL.OK && n.aportadoTerreno === null) {
      r.totalAportado = resultado_(NIVEL.AVISO, 'Aportado terreno vacío: confirmar si el cliente no tiene pagos de terreno');
    }
  }
  if (reubicacion) {
    // En la reubicación el enganche de la corrida es solo lo aportado a la casa: la suma con el terreno no bloquea
    var prefijo = 'Reubicación: el enganche es lo aportado a la casa';
    if (n.aportadoCasa === null) {
      r.totalAportado = resultado_(NIVEL.ERROR, prefijo + ' y APORTADO CASA está vacío');
    } else if (r.totalAportado.nivel === NIVEL.OK) {
      r.totalAportado = resultado_(NIVEL.OK, prefijo + ' ($' + formatoNumero_(n.aportadoCasa) + ')');
    } else {
      r.totalAportado = resultado_(NIVEL.AVISO, prefijo + ' ($' + formatoNumero_(n.aportadoCasa) + '). ' + r.totalAportado.mensaje);
    }
  }

  // 6. Capital pagado (si está capturado debe coincidir con el total aportado; en reubicación, con lo aportado a la casa)
  if (reubicacion && n.capitalPagado !== null && n.aportadoCasa !== null) {
    r.capitalPagado = comparar_(n.aportadoCasa, n.capitalPagado, p.TOLERANCIA_PESOS);
    if (r.capitalPagado.nivel === NIVEL.ERROR) r.capitalPagado = resultado_(NIVEL.AVISO, 'Contra aportado casa: ' + r.capitalPagado.mensaje);
  } else if (n.capitalPagado === null || n.totalAportado === null) {
    r.capitalPagado = resultado_(NIVEL.NA, n.capitalPagado === null ? 'Sin capturar' : 'Falta total aportado');
  } else {
    r.capitalPagado = comparar_(n.totalAportado, n.capitalPagado, p.TOLERANCIA_PESOS);
    if (r.capitalPagado.nivel === NIVEL.ERROR) r.capitalPagado.nivel = NIVEL.AVISO;
  }

  // 7. Costo total origen
  if (n.supOrigen === null || n.m2Origen === null || n.costoOrigen === null) {
    r.costoOrigen = resultado_(NIVEL.NA, 'Faltan superficie, $m² o costo origen');
  } else {
    r.costoOrigen = comparar_(n.supOrigen * n.m2Origen, n.costoOrigen, p.TOLERANCIA_PESOS);
  }

  // 8. Costo final destino (regla observada; confirmar con Upgrade)
  var esquema = vacio_(fila.esquema) ? '' : String(fila.esquema).trim().toUpperCase();
  if (esquema !== 'COSTO OPERACION' && esquema !== 'SUPERFICIE MENOR') {
    r.costoDestino = resultado_(NIVEL.NA, esquema ? 'Esquema "' + esquema + '": regla por confirmar' : 'Sin esquema');
  } else if (n.m2Origen === null || n.supOrigen === null || n.supDestino === null || n.costoDestino === null) {
    r.costoDestino = resultado_(NIVEL.NA, 'Faltan $m² origen, superficies o costo destino');
  } else {
    r.costoDestino = comparar_(n.m2Origen * Math.min(n.supOrigen, n.supDestino), n.costoDestino, p.TOLERANCIA_PESOS);
  }

  // 9. $m² destino
  if (n.costoDestino === null || n.supDestino === null || n.m2Destino === null || n.supDestino === 0) {
    r.m2Destino = resultado_(NIVEL.NA, 'Faltan costo, superficie o $m² destino');
  } else {
    r.m2Destino = comparar_(n.costoDestino / n.supDestino, n.m2Destino, p.TOLERANCIA_M2);
    if (r.m2Destino.nivel === NIVEL.ERROR) r.m2Destino.nivel = NIVEL.AVISO;
  }

  // 10. Superficie destino contra el esquema
  if (n.supOrigen === null || n.supDestino === null || !esquema) {
    r.superficie = resultado_(NIVEL.NA, 'Faltan superficies o esquema');
  } else {
    var gratis = leerNumero_(fila.supGratis);
    var pctGratis = gratis && !isNaN(gratis.valor) ? gratis.valor : 0;
    if (pctGratis > 1) pctGratis = pctGratis / 100;
    var limite = n.supOrigen * (1 + pctGratis);
    if (n.supDestino < n.supOrigen && esquema !== 'SUPERFICIE MENOR') {
      r.superficie = resultado_(NIVEL.AVISO, 'Destino (' + n.supDestino + ' m²) menor que origen (' + n.supOrigen + ' m²) pero el esquema es ' + esquema);
    } else if (n.supDestino > limite + 0.001 && esquema === 'COSTO OPERACION') {
      r.superficie = resultado_(NIVEL.AVISO, 'Destino (' + n.supDestino + ' m²) rebasa la superficie gratis (' +
        formatoNumero_(limite) + ' m² con ' + Math.round(pctGratis * 100) + '%)');
    } else if (n.supDestino >= n.supOrigen && esquema === 'SUPERFICIE MENOR') {
      r.superficie = resultado_(NIVEL.AVISO, 'Esquema SUPERFICIE MENOR pero el destino no es menor que el origen');
    } else {
      r.superficie = resultado_(NIVEL.OK);
    }
  }

  // 11. Fecha de inicio de mensualidad
  if (!f.fechaUltimaAportacion || !f.fechaInicioMensualidad) {
    r.fechaInicio = resultado_(NIVEL.NA, 'Faltan fechas o no se pudieron leer');
  } else {
    var esperada = sumarMeses_(f.fechaUltimaAportacion, 1);
    r.fechaInicio = mismaFecha_(esperada, f.fechaInicioMensualidad) ? resultado_(NIVEL.OK) :
      resultado_(NIVEL.AVISO, 'Esperada ' + formatoFecha_(esperada) + ' / capturada ' + formatoFecha_(f.fechaInicioMensualidad));
  }

  // 12. Modelo de casa
  var mo = modeloBase_(fila.modeloOrigen), md = modeloBase_(fila.modeloDestino);
  if (!mo || !md) {
    r.modelo = resultado_(NIVEL.NA, 'No se reconoce el modelo' + (!mo ? ' origen' : '') + (!md ? ' destino' : ''));
  } else if (mo !== md) {
    r.modelo = resultado_(NIVEL.AVISO, 'Origen ' + mo + ' / destino ' + md + ': si cambia, requiere autorización de DG');
  } else {
    r.modelo = resultado_(NIVEL.OK);
  }

  // 13–17. Contra el inventario de lotes
  validarInventario_(fila, n, inv, p, r);

  return resumir_(r);
}

/**
 * Nivel 2: compara la fila con el inventario de lotes.
 * inv = { origen, destino } con los registros del inventario ({superficie, total, estatus, cliente}) o null
 * si el lote no está; inv sin definir = inventario no configurado.
 */
function validarInventario_(fila, n, inv, p, r) {
  var ids = VALIDACIONES.filter(function (v) { return v.fuente === 'inventario'; }).map(function (v) { return v.id; });
  if (!inv) {
    ids.forEach(function (id) { r[id] = resultado_(NIVEL.NA, 'Inventario no configurado (hoja Config)'); });
    return;
  }
  var cliente = normalizarNombre_(fila.cliente);
  var o = inv.origen, d = inv.destino;

  // Lote origen
  if (!o) {
    var faltaO = 'El lote ' + normalizarLote_(fila.loteOrigen) + ' no está en el inventario cargado';
    r.invSupOrigen = resultado_(NIVEL.AVISO, faltaO + ' · Kardex ' + textoSuperficie_(n.supOrigen));
    r.invClienteOrigen = resultado_(NIVEL.NA, faltaO);
    r.invCostoOrigen = resultado_(NIVEL.NA, faltaO);
  } else {
    r.invSupOrigen = compararSuperficie_(n.supOrigen, o.superficie, p);

    var clienteO = normalizarNombre_(o.cliente);
    var ambosClientes = 'Kardex: ' + (cliente || '(vacío)') + ' / Inventario: ' + (clienteO || '(vacío)');
    if (!clienteO || clienteO === 'SIN ESPECIFICAR') {
      r.invClienteOrigen = resultado_(NIVEL.NA, 'Lote sin cliente en el inventario (estatus: ' + textoEstatus_(o.estatus) + ') · ' + ambosClientes);
    } else if (!cliente) {
      r.invClienteOrigen = resultado_(NIVEL.NA, 'Sin nombre de cliente en el Kardex · ' + ambosClientes);
    } else {
      r.invClienteOrigen = mismoCliente_(cliente, clienteO) ? resultado_(NIVEL.OK, ambosClientes) :
        resultado_(NIVEL.AVISO, 'Otro cliente · ' + ambosClientes);
    }

    var total = leerNumero_(o.total);
    var ambosCostos = 'Kardex ' + (n.costoOrigen === null ? '(vacío)' : '$' + formatoNumero_(n.costoOrigen)) +
      ' / Inventario ' + (total && !isNaN(total.valor) ? '$' + formatoNumero_(total.valor) : '(vacío)');
    if (/ casa/i.test(textoEstatus_(o.estatus))) {
      r.invCostoOrigen = resultado_(NIVEL.NA, 'El inventario trae el precio del paquete terreno + casa · ' + ambosCostos);
    } else if (!total || isNaN(total.valor) || total.valor <= 0) {
      r.invCostoOrigen = resultado_(NIVEL.NA, 'Sin total con descuentos en el inventario · ' + ambosCostos);
    } else if (n.costoOrigen === null) {
      r.invCostoOrigen = resultado_(NIVEL.NA, 'Sin costo origen en el Kardex · ' + ambosCostos);
    } else if (n.costoOrigen === 0) {
      r.invCostoOrigen = resultado_(NIVEL.AVISO, 'Costo origen en 0 en el Kardex · ' + ambosCostos);
    } else if (Math.abs(total.valor - n.costoOrigen) <= p.TOLERANCIA_PESOS) {
      r.invCostoOrigen = resultado_(NIVEL.OK, ambosCostos);
    } else {
      r.invCostoOrigen = resultado_(NIVEL.ERROR, ambosCostos + ' (diferencia $' + formatoNumero_(Math.abs(total.valor - n.costoOrigen)) + ')');
    }
  }

  // Lote destino
  if (!d) {
    var faltaD = 'El lote ' + normalizarLote_(fila.loteDestino) + ' no está en el inventario cargado';
    r.invSupDestino = resultado_(NIVEL.AVISO, faltaD + ' · Kardex ' + textoSuperficie_(n.supDestino));
    r.invEstatusDestino = resultado_(NIVEL.NA, faltaD);
    return;
  }
  r.invSupDestino = compararSuperficie_(n.supDestino, d.superficie, p);

  var estatus = textoEstatus_(d.estatus), tipo = clasificarEstatus_(d.estatus);
  var clienteD = normalizarNombre_(d.cliente);
  var deOtro = clienteD && clienteD !== 'SIN ESPECIFICAR' ? ' a nombre de ' + clienteD : '';
  var rechazado = /RECHAZ/i.test(String(fila.estatusUpgrade || '') + ' ' + String(fila.estatusCasas || ''));
  var avanza = /AVANZ/i.test(String(fila.estatusUpgrade || ''));

  var datosEstatus = 'Kardex: estatus Upgrade ' + (textoEstatus_(fila.estatusUpgrade) || '(vacío)') +
    ' / Inventario: ' + (estatus || '(sin estatus)') + deOtro;
  if (deOtro && mismoCliente_(cliente, clienteD)) {
    r.invEstatusDestino = resultado_(NIVEL.OK, 'A nombre del cliente · ' + datosEstatus);
  } else if (tipo === 'reservado') {
    r.invEstatusDestino = resultado_(NIVEL.OK, datosEstatus);
  } else if (rechazado) {
    r.invEstatusDestino = resultado_(NIVEL.NA, 'Registro rechazado · ' + datosEstatus);
  } else if (tipo === 'ocupado') {
    r.invEstatusDestino = resultado_(avanza ? NIVEL.ERROR : NIVEL.AVISO, 'Lote destino ocupado · ' + datosEstatus);
  } else if (tipo === 'disponible') {
    r.invEstatusDestino = resultado_(avanza ? NIVEL.ERROR : NIVEL.AVISO,
      'No está bloqueado para el Upgrade · ' + datosEstatus);
  } else {
    r.invEstatusDestino = resultado_(NIVEL.AVISO, 'Estatus no reconocido · ' + datosEstatus);
  }
}

function compararSuperficie_(capturada, delInventario, p) {
  var inv = leerNumero_(delInventario);
  var valorInv = inv && !isNaN(inv.valor) ? inv.valor : null;
  var ambos = 'Kardex ' + textoSuperficie_(capturada) + ' / Inventario ' + textoSuperficie_(valorInv);
  if (valorInv === null) return resultado_(NIVEL.NA, 'Sin superficie en el inventario · ' + ambos);
  if (capturada === null) return resultado_(NIVEL.NA, 'Sin superficie en el Kardex · ' + ambos);
  if (Math.abs(valorInv - capturada) <= p.TOLERANCIA_SUPERFICIE) return resultado_(NIVEL.OK, ambos);
  return resultado_(NIVEL.ERROR, ambos);
}

function textoSuperficie_(x) {
  return x === null || x === undefined ? '(vacío)' : formatoNumero_(x) + ' m²';
}

function resumir_(r) {
  var errores = 0, avisos = 0;
  VALIDACIONES.forEach(function (v) {
    if (r[v.id].nivel === NIVEL.ERROR) errores++;
    if (r[v.id].nivel === NIVEL.AVISO) avisos++;
  });
  return {
    estado: errores ? NIVEL.ERROR : (avisos ? NIVEL.AVISO : NIVEL.OK),
    errores: errores,
    avisos: avisos,
    resultados: r
  };
}

/** Indica si la fila tiene un caso que validar (lote origen y lote destino reales). */
function filaConCaso(fila) {
  var destino = vacio_(fila.loteDestino) ? '' : String(fila.loteDestino).replace(/[-\s]/g, '');
  return !vacio_(fila.loteOrigen) && destino !== '';
}

/** Para pruebas fuera de Apps Script. */
if (typeof module !== 'undefined') {
  module.exports = { validarFila: validarFila, filaConCaso: filaConCaso, leerNumero_: leerNumero_,
    leerFecha_: leerFecha_, modeloBase_: modeloBase_, COLUMNAS: COLUMNAS, VALIDACIONES: VALIDACIONES,
    PARAMETROS_DEFAULT: PARAMETROS_DEFAULT, COLUMNAS_INVENTARIO: COLUMNAS_INVENTARIO, esReubicacion_: esReubicacion_,
    normalizarLote_: normalizarLote_, mismoCliente_: mismoCliente_, normalizarNombre_: normalizarNombre_ };
}
