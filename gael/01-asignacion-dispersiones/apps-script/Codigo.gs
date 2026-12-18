/**
 * ASIGNADOR DE DISPERSIONES DE COMISIONES — Lógica (reglas y reparto)
 * Contraloría · Ciudad Maderas
 *
 * Esta parte no lee ni escribe en Drive: recibe tablas (arreglos 2D) y devuelve
 * la asignación, los excluidos y el resumen. Así se puede probar fuera de Apps Script.
 */

var MESES_ = { ENE: 0, FEB: 1, MAR: 2, ABR: 3, MAY: 4, JUN: 5, JUL: 6, AGO: 7, SEP: 8, OCT: 9, NOV: 10, DIC: 11 };
var MESES_TXT_ = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'];

/** Encabezados de la hoja del día (mismo orden que el archivo de asignaciones). */
var ENCABEZADOS_DIA_ = ['1 PROYECTO', '2 CONDOMINIO', '3 LOTE', '4 ID ÚNICO', '5 ID LOTE', '6 CLIENTE', '7 ID CLIENTE',
  '8 TIPO VENTA', '9 MODALIDAD', '10 ASESOR', '11 COORDINADOR', '12 GERENTE', '13 SUBDIRECTOR', '14 REGIONAL',
  '15 CONTRATACIÓN', '16 PLAN DE VENTA', '17 TIPO MENSUALIDAD', '12 ASIGNACION APOYO', '13 TIPO DE INCIDENCIA'];
var ENCABEZADOS_EXTRA_ = ['PANEL', 'CATEGORÍA', 'NOTA'];

/** Colores de las filas asignadas: casas en verde y terrenos en azul (sin importar si son del 7% o del 8%). */
var COLOR_CASAS_ = '#d9ead3';
var COLOR_TERRENOS_ = '#c9daf8';

/** Devuelve la matriz de colores de fondo para las filas, según el panel (CASAS… o TERRENOS…). */
function coloresPorPanel_(paneles, ancho) {
  return paneles.map(function (p) {
    var color = String(p).toUpperCase().indexOf('CASAS') === 0 ? COLOR_CASAS_ : COLOR_TERRENOS_;
    var fila = [];
    for (var i = 0; i < ancho; i++) fila.push(color);
    return fila;
  });
}

/* ----------------------------------------------------------------- utilidades */

function norm_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ').trim().toUpperCase();
}

function num_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).replace(/[$,\s]/g, '');
  if (s === '' || s === '—' || s === '-') return NaN;
  var n = Number(s);
  return isNaN(n) ? NaN : n;
}

function idLote_(v) {
  var n = num_(v);
  return isNaN(n) ? null : Math.round(n);
}

function contieneAlguno_(texto, lista) {
  var t = norm_(texto);
  for (var i = 0; i < lista.length; i++) {
    var p = norm_(lista[i]);
    if (p && t.indexOf(p) !== -1) return lista[i];
  }
  return null;
}

/**
 * Convierte un arreglo 2D en tabla: busca la fila de encabezados (la primera, dentro de
 * las primeras 8, que tenga una celda igual a "ancla") y regresa un lector por nombre de columna.
 */
function tabla_(valores, ancla) {
  var a = norm_(ancla), fila = -1;
  for (var r = 0; r < Math.min(8, valores.length); r++) {
    if (valores[r].some(function (c) { return norm_(c) === a; })) { fila = r; break; }
  }
  if (fila === -1) throw new Error('No encontré la columna "' + ancla + '" en los primeros renglones.');
  var enc = valores[fila].map(norm_);
  var filas = valores.slice(fila + 1).filter(function (f) {
    return f.some(function (c) { return String(c == null ? '' : c).trim() !== ''; });
  });
  return {
    enc: enc,
    filas: filas,
    col: function (nombres) {
      nombres = [].concat(nombres).map(norm_);
      for (var i = 0; i < nombres.length; i++) {
        var k = enc.indexOf(nombres[i]);
        if (k !== -1) return k;
      }
      return -1;
    },
    colIncluye: function (texto) {
      var t = norm_(texto);
      for (var i = 0; i < enc.length; i++) if (enc[i].indexOf(t) !== -1) return i;
      return -1;
    }
  };
}

function lector_(t, fila) {
  return function (nombres) {
    var k = t.col(nombres);
    return k === -1 ? '' : fila[k];
  };
}

/* ------------------------------------------------------- fechas de las hojas */

/** "17-NOV" -> Date (año deducido respecto a hoy). null si el nombre no es de fecha. */
function fechaDeHoja_(nombre, hoy) {
  var m = /^\s*(\d{1,2})\s*-\s*([A-Za-z]{3})\s*$/.exec(String(nombre));
  if (!m) return null;
  var mes = MESES_[norm_(m[2])];
  if (mes === undefined) return null;
  var f = new Date(hoy.getFullYear(), mes, Number(m[1]));
  var dias = (f - hoy) / 86400000;
  if (dias > 180) f.setFullYear(f.getFullYear() - 1);
  if (dias < -180) f.setFullYear(f.getFullYear() + 1);
  return f;
}

function nombreHojaDia_(fecha) {
  var d = fecha.getDate();
  return (d < 10 ? '0' + d : '' + d) + '-' + MESES_TXT_[fecha.getMonth()];
}

/* ---------------------------------------------- incidencias y asignaciones */

/** Mapa ID LOTE -> [{cliente, tipo}] a partir de una hoja de incidencias. */
function mapaIncidencias_(valores) {
  var mapa = {};
  if (!valores || !valores.length) return mapa;
  var t = tabla_(valores, 'ID LOTE');
  var cId = t.col('ID LOTE'), cCli = t.col('CLIENTE'), cTipo = t.col('TIPO DE INCIDENCIA');
  t.filas.forEach(function (f) {
    var id = idLote_(f[cId]);
    if (id === null) return;
    (mapa[id] = mapa[id] || []).push({ cliente: norm_(cCli === -1 ? '' : f[cCli]), tipo: cTipo === -1 ? '' : String(f[cTipo]).trim() });
  });
  return mapa;
}

/**
 * Lee las hojas de días anteriores (hasta "dias" hojas con datos, con fecha <= hoy)
 * y regresa dos mapas separados: terrenos y casas, ID LOTE -> nombre de la hoja.
 */
function asignacionesPrevias_(hojas, hoy, dias) {
  var fechadas = [];
  hojas.forEach(function (h) {
    var f = fechaDeHoja_(h.nombre, hoy);
    if (f && f < hoy) fechadas.push({ nombre: h.nombre, fecha: f, valores: h.valores });
  });
  fechadas.sort(function (a, b) { return b.fecha - a.fecha; });

  var res = { terrenos: {}, casas: {}, hojasUsadas: [] };
  for (var i = 0; i < fechadas.length && res.hojasUsadas.length < dias; i++) {
    var h = fechadas[i], t;
    try { t = tabla_(h.valores, '1 PROYECTO'); } catch (e) { continue; }
    if (!t.filas.length) continue;
    var cId = t.colIncluye('ID LOTE'), cUnico = t.colIncluye('ID UNICO'), cTipo = t.colIncluye('TIPO VENTA');
    t.filas.forEach(function (f) {
      var id = idLote_(f[cId]);
      // Si capturaron la hoja a mano solo con el ID ÚNICO ("101784-170775"), el ID de lote es la parte de antes del guion.
      if (id === null && cUnico !== -1) id = idLote_(String(f[cUnico] == null ? '' : f[cUnico]).split('-')[0]);
      if (id === null) return;
      var esCasa = norm_(f[cTipo]).indexOf('CREDITO') !== -1 || String(f[cUnico] == null ? '' : f[cUnico]).trim() === '';
      var destino = esCasa ? res.casas : res.terrenos;
      if (!destino[id]) destino[id] = h.nombre;
    });
    res.hojasUsadas.push(h.nombre);
  }
  return res;
}

/* ------------------------------------------------- huella de montos por lote */

/**
 * Columnas de montos que forman la "huella" de un lote. Si cualquiera cambia entre la asignación anterior
 * y hoy (pago nuevo, dispersión, comisión de empresa), se considera que el lote tuvo movimiento.
 * No se usa FECHA ACTUALIZACIÓN porque cambia aunque no haya movimiento.
 */
var COLS_HUELLA_ = [
  ['APLICADO DETECTADO'],
  ['IMPORTE COMISION EMPRESA'],
  ['IMPORTE COMISION PAGADA(S.E.)', 'IMPORTE COMISION PAGADA'],
  ['A DISPERSAR HOY']
];

/** Monto normalizado para la huella: "NO REGISTRADO", "—" o vacío cuentan como 0; dos decimales. */
function montoHuella_(v) {
  var n = num_(v);
  if (isNaN(n)) n = 0;
  return (Math.round(n * 100) / 100).toFixed(2);
}

/**
 * true si el texto de CONTRATACIÓN indica que ya está contratado. Terrenos: "CONTRATADO…" (no "NO CONTRATADO");
 * casas: "FINALIZADO…" (antes pasa por "VALIDACION DE CONTRATO").
 */
function estaContratado_(v) {
  var t = norm_(v);
  if (/^(NO|SIN)\b/.test(t)) return false;
  return t.indexOf('CONTRATADO') !== -1 || t.indexOf('FINALIZADO') === 0;
}

/** Huella de un lote: montos de COLS_HUELLA_ + bandera de contratación. g = lector_ de la fila. */
function huella_(g) {
  return COLS_HUELLA_.map(function (c) { return montoHuella_(g(c)); }).join('|') +
    '|' + (estaContratado_(g('CONTRATACION')) ? 1 : 0);
}

/** Disponible = aplicado detectado − comisión empresa, solo si ambos son números. */
function disponible_(g) {
  var a = num_(g('APLICADO DETECTADO')), e = num_(g('IMPORTE COMISION EMPRESA'));
  return (isNaN(a) || isNaN(e)) ? '' : Math.round((a - e) * 100) / 100;
}

/** true si la base trae aplicado y comisión empresa como números y aplicado <= empresa + 0.01 (nada por dispersar). */
function sinDisponible_(g) {
  var a = num_(g('APLICADO DETECTADO')), e = num_(g('IMPORTE COMISION EMPRESA'));
  return !isNaN(a) && !isNaN(e) && a <= e + 0.01;
}

/** Nombre normalizado de una hoja de día ("2-DIC" -> "02-DIC") para buscar huellas. */
function claveHoja_(nombre, hoy) {
  var f = fechaDeHoja_(nombre, hoy);
  return f ? nombreHojaDia_(f) : norm_(nombre);
}

/**
 * Regla "ya asignado" con huella. Regresa null si el lote no salió en días anteriores,
 * { motivo } si se excluye, o { nota } si tuvo movimiento y se vuelve a asignar.
 * Si tuvo movimiento pero la base trae aplicado y comisión empresa como números y no queda disponible
 * (aplicado <= empresa + 0.01), no se reasigna: típico cuando el movimiento fue la dispersión misma.
 */
function reglaYaAsignado_(prevMapa, huellas, tipo, id, huellaHoy, hoy, g) {
  var hojaPrev = prevMapa[id];
  if (!hojaPrev) return null;
  var porHoja = (huellas || {})[claveHoja_(hojaPrev, hoy)];
  var guardada = porHoja && porHoja[tipo] ? porHoja[tipo][id] : undefined;
  // Una huella guardada con otro formato de base (CRM anterior vs. CRM nuevo) no se puede comparar.
  if (guardada !== undefined && guardada !== null && guardada !== '' &&
      esHuellaCrmNuevo_(guardada) !== esHuellaCrmNuevo_(huellaHoy)) guardada = '';
  if (guardada === undefined || guardada === null || guardada === '') {
    return { motivo: 'Ya asignado el ' + hojaPrev + ' (sin montos guardados para comparar)' };
  }
  if (String(guardada) === huellaHoy) return { motivo: 'Ya asignado el ' + hojaPrev };
  if (g && sinDisponible_(g)) return { motivo: 'Ya asignado el ' + hojaPrev + ' (con movimiento, sin disponible)' };
  return { nota: 'Movimiento nuevo desde la asignación del ' + hojaPrev };
}

/* ------------------------------------------- bases del CRM Terrenos nuevo */
/*
 * CRM Terrenos (https://crmterrenos.gphsis.com) › Contraloría › Comisiones › Dispersión.
 * Dos descargas con las mismas columnas:
 *   - Esquema histórico (archivo "dispersion-anterior"): panel normal, comisión 8 %.
 *   - Esquema vigente   (archivo "dispersion-motor"):    panel nuevo, comisión 7 %.
 * Columnas: ID (id lote-id cliente), DESARROLLO, CONDOMINIO, LOTE, CLIENTE, ESTADO, DISPERSIÓN,
 * TIPO VENTA, MODALIDAD, ASESOR, GERENTE, SUBDIRECTOR, DIRECTOR DE ZONA, CONTRATACIÓN, PLAN DE VENTA,
 * ID PLAN, % ENGANCHE, ENGANCHE, FECHA APARTADO, PRECIO LOTE, % COMISIÓN, COMISIÓN TOTAL, PAGADO,
 * PENDIENTE, APLICADO NEODATA, ÚLTIMA LECTURA, MENSUALIDAD, SEDE.
 */
var VERSION_HUELLA_CRM_ = 'CRM2';

/** true si los encabezados (ya normalizados) son los de la descarga del CRM Terrenos nuevo. */
function esFormatoCrmNuevo_(enc) {
  return enc.indexOf('ID') !== -1 && enc.indexOf('DESARROLLO') !== -1 && enc.indexOf('DISPERSION') !== -1 &&
    enc.indexOf('TIPO CREDITO') === -1;
}

function esHuellaCrmNuevo_(h) { return String(h).indexOf(VERSION_HUELLA_CRM_ + '|') === 0; }

/**
 * Huella del CRM nuevo: lo aplicado en Neodata (pagos del cliente) + si ya está contratado.
 * No se usa PAGADO ni PENDIENTE porque cambian con la dispersión misma; así un lote que solo se dispersó
 * no se vuelve a asignar, y uno con pago nuevo del cliente (sube APLICADO NEODATA) o recién contratado sí.
 */
function huellaCrmNuevo_(g) {
  return VERSION_HUELLA_CRM_ + '|' + montoHuella_(g('APLICADO NEODATA')) + '|' + (estaContratado_(g('CONTRATACION')) ? 1 : 0);
}

/** PRIMERA -> PRIMERA DISPERSIÓN, REDISPERSION -> REDISPERSIÓN; cualquier otro valor se respeta (ej. OOAM). */
function categoriaCrmNuevo_(v) {
  var t = norm_(v);
  if (t === 'PRIMERA') return 'PRIMERA DISPERSIÓN';
  if (t === 'REDISPERSION') return 'REDISPERSIÓN';
  return t || 'SIN DATO';
}

/** "CNCQRO-ROSH-083 (CMNQRO-HUIH-025)" -> { lote: 'CNCQRO-ROSH-083', origen: 'CMNQRO-HUIH-025' }. */
function loteCrmNuevo_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = /^(.*?)\s*\(([^)]*)\)\s*$/.exec(s);
  return m ? { lote: m[1].trim(), origen: m[2].trim() } : { lote: s, origen: '' };
}

/** En el CRM nuevo CONTRATACIÓN trae "Contratado" o el número de paso del proceso ("10"). */
function contratacionCrmNuevo_(v) {
  var s = String(v == null ? '' : v).trim();
  return /^\d+$/.test(s) ? 'Paso ' + s + ' (en proceso)' : s;
}

/**
 * Decide si una descarga del CRM nuevo es el esquema histórico (8 %) o el vigente (7 %).
 * 1) Por el nombre del archivo ("anterior"/"histórico" o "motor"/"vigente").
 * 2) Si el nombre no lo dice: los planes del esquema vigente traen "· motor"; si no, por el % de comisión.
 */
function panelCrmNuevo_(t, nombreArchivo) {
  var n = norm_(nombreArchivo);
  if (/ANTERIOR|HISTORIC/.test(n)) return 'terrenosNormal';
  if (/MOTOR|VIGENTE/.test(n)) return 'terrenosNuevo';
  var cPlan = t.col('PLAN DE VENTA'), cPct = t.col('% COMISION'), motor = 0, ocho = 0, siete = 0;
  t.filas.forEach(function (f) {
    if (norm_(f[cPlan]).indexOf('MOTOR') !== -1) motor++;
    var pct = num_(f[cPct]);
    if (pct >= 8) ocho++; else if (pct > 0) siete++;
  });
  if (motor > 0) return 'terrenosNuevo';
  return ocho >= siete ? 'terrenosNormal' : 'terrenosNuevo';
}

/*
 * CRM Casas nuevo (desde 16-dic-2026): https://crm-casas-app-634286126485.us-central1.run.app/comisiones/dispersion
 * Comisiones > Dispersión, dos descargas con las mismas columnas:
 *   - Esquema histórico (archivo "DISPERSION_ANTERIOR"): casas normal, comisión 8 %.
 *   - Esquema vigente   (archivo "DISPERSION_MOTOR"):    casas panel nuevo, comisión 7 %.
 * Columnas: ID (id lote-id cliente), PROYECTO, CONDOMINIO, LOTE, CLIENTE, ESTADO, DISPERSIÓN, TIPO CRÉDITO,
 * MODALIDAD, ASESOR, GERENTE, SUBDIRECTOR, DIRECTOR, CONTRATACIÓN, PLAN DE VENTA, ID PLAN, FECHA APARTADO,
 * COSTO CONSTRUCCIÓN, % COMISIÓN, COMISIÓN TOTAL, PAGADO, PENDIENTE, APLICADO NEODATA, FECHA ACTUALIZACIÓN, SEDE.
 * Los nombres de archivo se parecen a los de terrenos, por eso casas/terrenos se distingue por las columnas
 * (casas trae PROYECTO y TIPO CRÉDITO; terrenos trae DESARROLLO).
 */
function esFormatoCasasNuevo_(enc) {
  // Desde el 17-dic-2026 el CRM Casas llama DESARROLLO a la columna que antes era PROYECTO; se aceptan las dos.
  // Lo que distingue casas de terrenos es TIPO CRÉDITO (terrenos trae TIPO VENTA).
  return enc.indexOf('ID') !== -1 && enc.indexOf('DISPERSION') !== -1 && enc.indexOf('TIPO CREDITO') !== -1 &&
    (enc.indexOf('PROYECTO') !== -1 || enc.indexOf('DESARROLLO') !== -1) && enc.indexOf('ID LOTE') === -1;
}

/** Histórico (8 %) -> casasNormal; vigente (7 %) -> casasNuevo. Por nombre de archivo y, si no lo dice, por el % de comisión. */
function panelCasasNuevo_(t, nombreArchivo) {
  var n = norm_(nombreArchivo);
  if (/ANTERIOR|HISTORIC/.test(n)) return 'casasNormal';
  if (/MOTOR|VIGENTE/.test(n)) return 'casasNuevo';
  var cPct = t.col('% COMISION'), ocho = 0, siete = 0;
  t.filas.forEach(function (f) {
    var pct = num_(f[cPct]);
    if (pct >= 8) ocho++; else if (pct > 0) siete++;
  });
  return ocho >= siete ? 'casasNormal' : 'casasNuevo';
}

/** Comisión pendiente de la base (para la columna de EXCLUIDOS). */
function pendiente_(g) {
  var v = num_(g(['PENDIENTE', 'IMPORTE COMISION PENDIENTE(S.E.)', 'IMPORTE COMISION PENDIENTE']));
  return isNaN(v) ? '' : Math.round(v * 100) / 100;
}

/* -------------------------------------------------------------------- reglas */

/**
 * Reconoce qué panel es una base por sus columnas (no por el nombre del archivo).
 * Regresa 'terrenosNormal', 'terrenosNuevo', 'casasNormal', 'casasNuevo' o null.
 */
function detectarPanel_(valores, nombreArchivo) {
  for (var r = 0; r < Math.min(8, valores.length); r++) {
    var enc = valores[r].map(norm_);
    var has = function (n) { return enc.indexOf(n) !== -1; };
    if (esFormatoCasasNuevo_(enc)) return panelCasasNuevo_(tabla_(valores, 'TIPO CREDITO'), nombreArchivo);
    if (esFormatoCrmNuevo_(enc)) return panelCrmNuevo_(tabla_(valores, 'DESARROLLO'), nombreArchivo);
    if (!has('PROYECTO') || !has('ID LOTE')) continue;
    if (has('TIPO CREDITO')) return has('FECHA APARTADO') ? 'casasNuevo' : 'casasNormal';
    if (has('PLAN DE COMISION') || has('A DISPERSAR HOY') || has('LECTURA DE NEODATA')) return 'terrenosNuevo';
    if (has('PLAN DE VENTA') && has('TIPO DE VENTA')) return 'terrenosNormal';
  }
  return null;
}

function esRewards_(plan, cfg) {
  return !!contieneAlguno_(plan, cfg.patronesRewards) || /ESQUEMA \d/.test(norm_(plan));
}

/** En el panel normal basta el ID de lote; en el panel nuevo también debe coincidir el cliente. */
function revisarIncidencia_(mapa, id, cliente, validarCliente) {
  var lista = mapa[id];
  if (!lista) return { excluye: false };
  if (!validarCliente) return { excluye: true, tipo: lista[0].tipo };
  var c = norm_(cliente);
  for (var i = 0; i < lista.length; i++) if (lista[i].cliente === c) return { excluye: true, tipo: lista[i].tipo };
  return { excluye: false, nota: 'Incidencia registrada a otro cliente (' + lista[0].tipo + '); no aplica' };
}

function procesarAsignacion(entrada) {
  var cfg = entrada.cfg, hoy = entrada.hoy;
  if (!entrada.personal || !entrada.personal.length) throw new Error('No hay personal activo para repartir.');

  var incT = mapaIncidencias_(entrada.incidenciasTerrenos);
  var incC = mapaIncidencias_(entrada.incidenciasCasas);
  var prev = asignacionesPrevias_(entrada.hojasAsignacion || [], hoy, cfg.diasAtras);

  var candidatos = [], excluidos = [], vistosT = {}, vistosC = {};
  var coordinadores = {}, huellas = entrada.huellas || {};

  function excluir(panel, id, lote, cliente, plan, motivo, disponible) {
    excluidos.push([panel, id, lote, cliente, plan, motivo, disponible === undefined ? '' : disponible]);
  }

  /*
   * Terrenos con la descarga del CRM nuevo (mismas columnas en los dos esquemas).
   * grupo: 'T1' histórico 8 % / 'T2' vigente 7 %. En el vigente la incidencia también debe coincidir en cliente.
   */
  function procesarCrmNuevo(valores, grupo, panel, validarCliente) {
    var t = tabla_(valores, 'DESARROLLO');
    t.filas.forEach(function (f) {
      var g = lector_(t, f), unico = String(g('ID')).trim(), partes = unico.split('-');
      var id = idLote_(partes[0]);
      if (id === null) return;
      var idCliente = partes.length > 1 ? partes[1] : '';
      var lt = loteCrmNuevo_(g('LOTE'));
      var plan = g('PLAN DE VENTA'), tipo = g('TIPO VENTA'), estado = g('ESTADO');
      var categoria = categoriaCrmNuevo_(g('DISPERSION'));
      var motivo = (estado !== '' && norm_(estado) !== 'LISTA') ? 'Estado: ' + estado : null;
      if (!motivo && categoria === 'OOAM') motivo = 'Dispersión OOAM: no se asigna';
      motivo = motivo || motivoTerrenos_(cfg, tipo, plan, '', categoria === 'REDISPERSIÓN');
      var inc = revisarIncidencia_(incT, id, g('CLIENTE'), validarCliente);
      if (!motivo && inc.excluye) motivo = 'Incidencia: ' + inc.tipo;
      var hue = huellaCrmNuevo_(g), ya = motivo ? null : reglaYaAsignado_(prev.terrenos, huellas, 'T', id, hue, hoy, g);
      if (ya && ya.motivo) motivo = ya.motivo;
      if (!motivo && vistosT[id]) motivo = 'Repetido en las bases de hoy';
      if (motivo) return excluir(panel, id, lt.lote, g('CLIENTE'), plan, motivo, pendiente_(g));
      vistosT[id] = true;
      var notas = [];
      if (esRewards_(plan, cfg)) notas.push('Maderas Rewards: subir incidencia al encargado');
      if (lt.origen && norm_(lt.origen) !== norm_(lt.lote)) notas.push('Lote anterior: ' + lt.origen);
      if (inc.nota) notas.push(inc.nota);
      if (ya && ya.nota) notas.push(ya.nota);
      candidatos.push({
        grupo: grupo, panel: panel, categoria: categoria, tipo: 'T', id: id, huella: hue,
        nota: notas.join(' · '),
        orden: norm_(g('DESARROLLO')) + '|' + norm_(lt.lote),
        fila: [g('DESARROLLO'), g('CONDOMINIO'), lt.lote, unico, id, g('CLIENTE'), idCliente,
          tipo, g('MODALIDAD'), g('ASESOR'), '', g('GERENTE'), g('SUBDIRECTOR'), g('DIRECTOR DE ZONA'),
          contratacionCrmNuevo_(g('CONTRATACION')), plan, g('MENSUALIDAD')]
      });
    });
  }
  function esCrmNuevo(valores) {
    for (var r = 0; r < Math.min(8, valores.length); r++) if (esFormatoCrmNuevo_(valores[r].map(norm_))) return true;
    return false;
  }

  /* --- Terrenos panel normal / esquema histórico (8%) --- */
  if (entrada.paneles.terrenosNormal && esCrmNuevo(entrada.paneles.terrenosNormal)) {
    procesarCrmNuevo(entrada.paneles.terrenosNormal, 'T1', 'TERRENOS HISTÓRICO 8%', false);
  } else if (entrada.paneles.terrenosNormal) {
    var t1 = tabla_(entrada.paneles.terrenosNormal, 'PROYECTO');
    t1.filas.forEach(function (f) {
      var g = lector_(t1, f), id = idLote_(g('ID LOTE'));
      if (id === null) return;
      if (g('COORDINADOR')) coordinadores[String(g('ID UNICO')).trim()] = g('COORDINADOR');
      var plan = g('PLAN DE VENTA'), tipo = g('TIPO DE VENTA'), panel = 'TERRENOS NORMAL';
      var motivo = motivoTerrenos_(cfg, tipo, plan, g('DETALLES'), num_(g(['IMPORTE COMISION PAGADA(S.E.)', 'IMPORTE COMISION PAGADA'])) > 0);
      var inc = revisarIncidencia_(incT, id, g('CLIENTE'), false);
      if (!motivo && inc.excluye) motivo = 'Incidencia: ' + inc.tipo;
      var hue = huella_(g), ya = motivo ? null : reglaYaAsignado_(prev.terrenos, huellas, 'T', id, hue, hoy, g);
      if (ya && ya.motivo) motivo = ya.motivo;
      if (!motivo && vistosT[id]) motivo = 'Repetido en las bases de hoy';
      if (motivo) return excluir(panel, id, g('LOTE'), g('CLIENTE'), plan, motivo, pendiente_(g));
      vistosT[id] = true;
      var pagada = num_(g(['IMPORTE COMISION PAGADA(S.E.)', 'IMPORTE COMISION PAGADA']));
      var notas1 = [];
      if (esRewards_(plan, cfg)) notas1.push('Maderas Rewards: subir incidencia al encargado');
      if (ya && ya.nota) notas1.push(ya.nota);
      candidatos.push({
        grupo: 'T1', panel: panel, categoria: pagada === 0 ? 'NUEVA' : 'NORMAL', tipo: 'T', id: id, huella: hue,
        nota: notas1.join(' · '),
        orden: norm_(g('PROYECTO')) + '|' + norm_(g('LOTE')),
        fila: [g('PROYECTO'), g('CONDOMINIO'), g('LOTE'), g('ID UNICO'), id, g('CLIENTE'), g('ID CLIENTE'),
          tipo, g('MODALIDAD'), g('ASESOR'), g('COORDINADOR'), g('GERENTE'), g('SUBDIRECTOR'), g('REGIONAL'),
          g('CONTRATACION'), plan, g('TIPO MENSUALIDAD')]
      });
    });
  }

  /* --- Terrenos panel nuevo / esquema vigente (7%) --- */
  if (entrada.paneles.terrenosNuevo && esCrmNuevo(entrada.paneles.terrenosNuevo)) {
    procesarCrmNuevo(entrada.paneles.terrenosNuevo, 'T2', 'TERRENOS VIGENTE 7%', true);
  } else if (entrada.paneles.terrenosNuevo) {
    var t2 = tabla_(entrada.paneles.terrenosNuevo, 'PROYECTO');
    t2.filas.forEach(function (f) {
      var g = lector_(t2, f), id = idLote_(g('ID LOTE'));
      if (id === null) return;
      var plan = g(['PLAN DE COMISION', 'PLAN DE VENTA']), tipo = g('TIPO DE VENTA'), panel = 'TERRENOS NUEVO';
      var estado = g('ESTADO');
      var motivo = (estado !== '' && norm_(estado) !== 'LISTA') ? 'Estado: ' + estado : null;
      motivo = motivo || motivoTerrenos_(cfg, tipo, plan, '', norm_(g('DETALLES')).indexOf('REDISPERSION') !== -1);
      var inc = revisarIncidencia_(incT, id, g('CLIENTE'), true);
      if (!motivo && inc.excluye) motivo = 'Incidencia: ' + inc.tipo;
      var hue = huella_(g), ya = motivo ? null : reglaYaAsignado_(prev.terrenos, huellas, 'T', id, hue, hoy, g);
      if (ya && ya.motivo) motivo = ya.motivo;
      if (!motivo && vistosT[id]) motivo = 'Repetido en las bases de hoy';
      if (motivo) return excluir(panel, id, g('LOTE'), g('CLIENTE'), plan, motivo, pendiente_(g));
      vistosT[id] = true;
      var notas = [];
      if (esRewards_(plan, cfg)) notas.push('Maderas Rewards: subir incidencia al encargado');
      if (inc.nota) notas.push(inc.nota);
      if (ya && ya.nota) notas.push(ya.nota);
      var unico = String(g('ID UNICO')).trim();
      candidatos.push({
        grupo: 'T2', panel: panel, tipo: 'T', id: id, huella: hue,
        categoria: norm_(g('DETALLES')).indexOf('REDISPERSION') !== -1 ? 'REDISPERSIÓN' : 'PRIMERA DISPERSIÓN',
        nota: notas.join(' · '),
        orden: norm_(g('PROYECTO')) + '|' + norm_(g('LOTE')),
        fila: [g('PROYECTO'), g('CONDOMINIO'), g('LOTE'), unico, id, g('CLIENTE'), g('ID CLIENTE'),
          tipo, g('MODALIDAD'), g('ASESOR'), coordinadores[unico] || '', g('GERENTE'), g('SUBDIRECTOR'), g('REGIONAL'),
          g('CONTRATACION'), plan, g('TIPO MENSUALIDAD')]
      });
    });
  }

  /*
   * Casas con la descarga del CRM Casas nuevo (mismas columnas en los dos esquemas).
   * grupo: 'C1' histórico 8 % / 'C2' vigente 7 %. En el vigente la incidencia también debe coincidir en cliente.
   */
  function procesarCasasNuevo(valores, grupo, panel, validarCliente) {
    var t = tabla_(valores, 'TIPO CREDITO');
    t.filas.forEach(function (f) {
      var g = lector_(t, f), unico = String(g('ID')).trim(), partes = unico.split('-');
      var id = idLote_(partes[0]);
      if (id === null) return;
      var idCliente = partes.length > 1 ? partes[1] : '';
      var lt = loteCrmNuevo_(g('LOTE'));
      var plan = g('PLAN DE VENTA'), estado = g('ESTADO');
      var categoria = categoriaCrmNuevo_(g('DISPERSION'));
      var motivo = (estado !== '' && norm_(estado) !== 'LISTA') ? 'Estado: ' + estado : null;
      if (!motivo && categoria === 'OOAM') motivo = 'Dispersión OOAM: no se asigna';
      if (!motivo && contieneAlguno_(plan, cfg.planesExcluidos)) motivo = 'Plan de venta excluido: ' + plan;
      var inc = revisarIncidencia_(incC, id, g('CLIENTE'), validarCliente);
      if (!motivo && inc.excluye) motivo = 'Incidencia: ' + inc.tipo;
      var hue = huellaCrmNuevo_(g), ya = motivo ? null : reglaYaAsignado_(prev.casas, huellas, 'C', id, hue, hoy, g);
      if (ya && ya.motivo) motivo = ya.motivo;
      if (!motivo && vistosC[id]) motivo = 'Repetido en las bases de hoy';
      if (motivo) return excluir(panel, id, lt.lote, g('CLIENTE'), plan, motivo, pendiente_(g));
      vistosC[id] = true;
      var notas = [];
      if (lt.origen && norm_(lt.origen) !== norm_(lt.lote)) notas.push('Lote anterior: ' + lt.origen);
      if (inc.nota) notas.push(inc.nota);
      if (ya && ya.nota) notas.push(ya.nota);
      candidatos.push({
        grupo: grupo, panel: panel, categoria: categoria, tipo: 'C', id: id, huella: hue,
        nota: notas.join(' · '),
        orden: norm_(g(['PROYECTO', 'DESARROLLO'])) + '|' + norm_(lt.lote),
        fila: [g(['PROYECTO', 'DESARROLLO']), g('CONDOMINIO'), lt.lote, unico, id, g('CLIENTE'), idCliente,
          g('TIPO CREDITO'), g('MODALIDAD'), g('ASESOR'), '', g('GERENTE'), g('SUBDIRECTOR'), g('DIRECTOR'),
          g('CONTRATACION'), plan, '']
      });
    });
  }
  function esCasasNuevo(valores) {
    for (var r = 0; r < Math.min(8, valores.length); r++) if (esFormatoCasasNuevo_(valores[r].map(norm_))) return true;
    return false;
  }

  /* --- Casas (8% histórico/normal y 7% vigente/nuevo) --- */
  [['casasNormal', 'CASAS NORMAL', 'C1', false], ['casasNuevo', 'CASAS NUEVO', 'C2', true]].forEach(function (p) {
    if (!entrada.paneles[p[0]]) return;
    if (esCasasNuevo(entrada.paneles[p[0]])) {
      return procesarCasasNuevo(entrada.paneles[p[0]], p[2], p[0] === 'casasNormal' ? 'CASAS HISTÓRICO 8%' : 'CASAS VIGENTE 7%', p[3]);
    }
    var t = tabla_(entrada.paneles[p[0]], 'PROYECTO');
    t.filas.forEach(function (f) {
      var g = lector_(t, f), id = idLote_(g('ID LOTE'));
      if (id === null) return;
      var plan = g('PLAN DE VENTA'), panel = p[1];
      var motivo = null;
      var pe = contieneAlguno_(plan, cfg.planesExcluidos);
      if (pe) motivo = 'Plan de venta excluido: ' + plan;
      var inc = revisarIncidencia_(incC, id, g('CLIENTE'), p[3]);
      if (!motivo && inc.excluye) motivo = 'Incidencia: ' + inc.tipo;
      var hue = huella_(g), ya = motivo ? null : reglaYaAsignado_(prev.casas, huellas, 'C', id, hue, hoy, g);
      if (ya && ya.motivo) motivo = ya.motivo;
      if (!motivo && vistosC[id]) motivo = 'Repetido en las bases de hoy';
      if (motivo) return excluir(panel, id, g('LOTE'), g('CLIENTE'), plan, motivo, pendiente_(g));
      vistosC[id] = true;
      var pagada = num_(g('IMPORTE COMISION PAGADA'));
      var notasC = [];
      if (inc.nota) notasC.push(inc.nota);
      if (ya && ya.nota) notasC.push(ya.nota);
      candidatos.push({
        grupo: p[2], panel: panel, tipo: 'C', id: id, huella: hue,
        categoria: (pagada === 0 || isNaN(pagada)) ? 'NUEVA' : 'NORMAL',
        nota: notasC.join(' · '),
        orden: norm_(g('PROYECTO')) + '|' + norm_(g('LOTE')),
        fila: [g('PROYECTO'), g('CONDOMINIO'), g('LOTE'), '', id, g('CLIENTE'), '',
          g('TIPO CREDITO'), g('MODALIDAD'), '', '', '', '', '',
          g('CONTRATACION'), plan, '']
      });
    });
  });

  /* --- Reparto equitativo --- */
  var personal = entrada.personal.slice();
  var totales = {};
  personal.forEach(function (p) { totales[p] = 0; });
  var ordenGrupos = [['T1', 'NUEVA'], ['T1', 'NORMAL'], ['T1', 'PRIMERA DISPERSIÓN'], ['T1', 'REDISPERSIÓN'],
    ['T2', 'PRIMERA DISPERSIÓN'], ['T2', 'REDISPERSIÓN'],
    ['C1', 'NUEVA'], ['C1', 'NORMAL'], ['C1', 'PRIMERA DISPERSIÓN'], ['C1', 'REDISPERSIÓN'],
    ['C2', 'NUEVA'], ['C2', 'NORMAL'], ['C2', 'PRIMERA DISPERSIÓN'], ['C2', 'REDISPERSIÓN']];
  // Cualquier otra categoría que traiga la base (ej. OOAM) se reparte al final de su grupo; nunca se pierde un lote.
  ['T1', 'T2', 'C1', 'C2'].forEach(function (gr) {
    candidatos.forEach(function (c) {
      if (c.grupo !== gr) return;
      if (!ordenGrupos.some(function (og) { return og[0] === gr && og[1] === c.categoria; })) {
        var ultimo = -1;
        ordenGrupos.forEach(function (og, i) { if (og[0] === gr) ultimo = i; });
        ordenGrupos.splice(ultimo + 1, 0, [gr, c.categoria]);
      }
    });
  });
  var salida = [];
  ordenGrupos.forEach(function (og) {
    var lista = candidatos.filter(function (c) { return c.grupo === og[0] && c.categoria === og[1]; })
      .sort(function (a, b) { return a.orden < b.orden ? -1 : a.orden > b.orden ? 1 : 0; });
    if (!lista.length) return;
    var k = personal.length, base = Math.floor(lista.length / k), extra = lista.length % k;
    var prioridad = personal.slice().sort(function (a, b) {
      return totales[a] - totales[b] || personal.indexOf(a) - personal.indexOf(b);
    });
    var cuota = {};
    personal.forEach(function (p) { cuota[p] = base; });
    for (var e = 0; e < extra; e++) cuota[prioridad[e]]++;
    var i = 0;
    personal.forEach(function (p) {
      for (var n = 0; n < cuota[p]; n++, i++) {
        var c = lista[i];
        salida.push(c.fila.concat([p, '', c.panel, c.categoria, c.nota]));
      }
      totales[p] += cuota[p];
    });
  });

  var huellasHoy = { T: {}, C: {} };
  candidatos.forEach(function (c) { huellasHoy[c.tipo][c.id] = c.huella; });

  return {
    asignacion: salida,
    excluidos: excluidos,
    hojasRevisadas: prev.hojasUsadas,
    nombreHojaHoy: nombreHojaDia_(hoy),
    huellasHoy: huellasHoy
  };
}

/** Closer: solo se excluye en primera dispersión; si ya es redispersión (ya tiene comisión pagada), el plan está listo y se asigna. */
function motivoTerrenos_(cfg, tipo, plan, detalles, esRedispersion) {
  var tv = norm_(tipo);
  if (cfg.tiposVenta.map(norm_).indexOf(tv) === -1) return 'Tipo de venta: ' + (tipo || '(vacío)');
  var pe = contieneAlguno_(plan, cfg.planesExcluidos);
  if (pe) return 'Plan de venta excluido: ' + plan;
  if (contieneAlguno_(detalles, cfg.detallesExcluidos)) return 'Maderas Flex: no abre el panel';
  if (!cfg.closerSeAsigna && !esRedispersion && norm_(plan).indexOf('CLOSER') !== -1) return 'Closer en primera dispersión: marcar como incidencia hasta que el plan esté listo';
  return null;
}


/**
 * ASIGNADOR DE DISPERSIONES DE COMISIONES — Panel, lectura de Drive y escritura de resultados
 * Requiere el servicio avanzado "Drive API" (v3) y el archivo HTML "Panel".
 */

var HOJAS_ = {
  CONFIG: 'CONFIG',
  PERSONAL: 'PERSONAL',
  DIA: 'ASIGNACION DEL DIA',
  EXCLUIDOS: 'EXCLUIDOS',
  RESUMEN: 'RESUMEN',
  BITACORA: 'BITACORA',
  HUELLAS: 'HUELLAS'
};
var DIAS_CONSERVAR_HUELLAS_ = 45;
var MESES_LARGOS_ = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
var DIAS_SEMANA_ = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
var ETIQUETAS_PANEL_ = {
  terrenosNormal: 'Terrenos esquema histórico (8%)',
  terrenosNuevo: 'Terrenos esquema vigente (7%)',
  casasNormal: 'Casas esquema histórico (8%)',
  casasNuevo: 'Casas esquema vigente (7%)'
};

var CONFIG_INICIAL_ = [
  ['PARÁMETRO', 'VALOR', 'DESCRIPCIÓN'],
  ['ID_CARPETA_DESCARGAS', '1hxXD7xm-hdVRCTE7z1ckVDIYLmKu5VaX', 'Carpeta de bases del CRM (enlace o ID). Adentro se crea sola una subcarpeta por día: 20-NOV, 23-NOV…'],
  ['IDS_ARCHIVOS_ASIGNACIONES', '1kjGfLc_-MpAEswvsfGChBagCaHDKJSj8', 'Carpeta "Asignaciones" (con subcarpetas 2026, 2027…) o enlaces de los archivos del mes separados con coma. Se toman los 3 archivos "ASIGNACION DE DISPERSIONES" más recientes'],
  ['ID_ARCHIVO_INCIDENCIAS', '1d2kXr4mvCJeDMyhHWBov1Rhdx6_p62Fu', 'Archivo SEGUIMIENTO DE INCIDENCIAS COMISIONES (enlace o ID)'],
  ['HOJA_INCIDENCIAS_TERRENOS', 'INCIDENCIAS DE COMISIONES', 'Hoja de incidencias de terrenos (8% y 7%)'],
  ['HOJA_INCIDENCIAS_CASAS', 'INCIDENCIAS CASAS', 'Hoja de incidencias de casas (8% y 7%)'],
  ['DIAS_HACIA_ATRAS', 2, 'Cuántas hojas de días anteriores se revisan para no repetir asignaciones'],
  ['DIAS_CONSERVAR_BASES', 4, 'Las carpetas de bases por día con más de estos días se mandan a la papelera al generar (se pueden recuperar 30 días desde la papelera)'],
  ['TIPOS_VENTA_PERMITIDOS', 'NORMAL, SIN DEFINIR', 'Solo estos tipos de venta se asignan (terrenos)'],
  ['PLANES_EXCLUIDOS', 'REESTRUCTURA, REUBICACION, MARKETING, MKTD, PARTICULAR', 'Si el plan de venta contiene alguno de estos textos, no se asigna. Agrega aquí los esquemas nuevos sin información'],
  ['DETALLES_EXCLUIDOS', 'MADERAS FLEX', 'Si la columna DETALLES contiene alguno, no se asigna'],
  ['CLOSER_SE_ASIGNA', 'NO', 'NO: los Closer de primera dispersión no se asignan (los de redispersión sí). SI: se asignan todos'],
  ['PATRONES_MADERAS_REWARDS', 'REWARDS', 'Se asignan y se marcan para subir incidencia al encargado de Maderas Rewards (también "ESQUEMA 1", "ESQUEMA 5", etc.)']
];
var CONFIG_OBSOLETA_ = ['MOVER_BASES_A_HISTORICO'];

/* ------------------------------------------------------------- menú y panel */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Asignación')
    .addItem('Abrir panel de asignación', 'abrirPanel')
    .addSeparator()
    .addItem('Generar asignación de hoy (sin panel)', 'generarAsignacion')
    .addItem('Configurar herramienta (administrador)', 'configurarHerramienta')
    .addItem('Organizar carpetas de Asignaciones (una sola vez)', 'organizarCarpetas')
    .addItem('Crear carpetas de los días (archivo del mes)', 'crearCarpetasDeDias')
    .addItem('Limpiar bases de días anteriores', 'limpiarBasesViejas')
    .addSeparator()
    .addItem('Transferir propiedad a Coordinación de Contraloría', 'transferirPropiedad')
    .addToUi();
}

function abrirPanel() {
  var html = HtmlService.createHtmlOutputFromFile('Panel').setTitle('Asignación de dispersiones');
  SpreadsheetApp.getUi().showSidebar(html);
}

function configurarHerramienta() {
  var ss = SpreadsheetApp.getActive();
  var cfg = hoja_(ss, HOJAS_.CONFIG);
  if (cfg.getLastRow() < 2) {
    cfg.getRange(1, 1, CONFIG_INICIAL_.length, 3).setValues(CONFIG_INICIAL_);
  } else {
    CONFIG_INICIAL_.slice(1).forEach(function (f) { escribirConfig_(ss, f[0], null, f[2], f[1]); });
    var vals = cfg.getRange(1, 1, cfg.getLastRow(), 1).getValues();
    for (var i = vals.length - 1; i >= 1; i--) {
      if (CONFIG_OBSOLETA_.indexOf(String(vals[i][0]).trim()) !== -1) cfg.deleteRow(i + 1);
    }
  }
  formatoEncabezado_(cfg.getRange(1, 1, 1, 3));
  cfg.setColumnWidth(1, 240).setColumnWidth(2, 380).setColumnWidth(3, 560).setFrozenRows(1);

  var per = hoja_(ss, HOJAS_.PERSONAL);
  if (per.getLastRow() < 2) {
    per.getRange(1, 1, 1, 2).setValues([['NOMBRE', 'ACTIVO HOY']]);
    guardarPersonal([
      { nombre: 'JEHIELI ITZEL TORRES SERRANO', activo: true },
      { nombre: 'MIRIAM PAOLA JIMENEZ FIGUEROA', activo: true },
      { nombre: 'SAUL EDUARDO HERNANDEZ CISNEROS', activo: true }
    ]);
    per.setColumnWidth(1, 340).setFrozenRows(1);
  }
  formatoEncabezado_(per.getRange(1, 1, 1, 2));

  [HOJAS_.DIA, HOJAS_.EXCLUIDOS, HOJAS_.RESUMEN, HOJAS_.BITACORA].forEach(function (n) { hoja_(ss, n); });
  var bit = ss.getSheetByName(HOJAS_.BITACORA);
  if (bit.getLastRow() < 1) {
    bit.getRange(1, 1, 1, 7).setValues([['FECHA', 'USUARIO', 'ASIGNADOS', 'EXCLUIDOS', 'HOJAS REVISADAS', 'ARCHIVOS USADOS / AVISOS', 'RESULTADO']]);
    formatoEncabezado_(bit.getRange(1, 1, 1, 7));
  }
  var def = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  ss.getSheetByName(HOJAS_.DIA).activate();
  cfg.hideSheet();
  per.hideSheet();
  abrirPanel();
}

/* -------------------------------------------------------- funciones del panel */

function panelEstado(fechaIso) {
  var ss = SpreadsheetApp.getActive(), temporales = [];
  try {
    var cfg = leerConfig_(ss);
    var fecha = fechaObjetivo_(fechaIso);
    var dia = nombreHojaDia_(fecha);
    var r = {
      dia: dia,
      diaLargo: DIAS_SEMANA_[fecha.getDay()] + ' ' + fecha.getDate() + ' de ' + MESES_LARGOS_[fecha.getMonth()].toLowerCase() + ' de ' + fecha.getFullYear(),
      mes: MESES_LARGOS_[fecha.getMonth()] + ' ' + fecha.getFullYear(),
      personal: leerPersonalCompleto_(ss),
      config: { bases: String(cfg.ID_CARPETA_DESCARGAS || ''), asignaciones: String(cfg.IDS_ARCHIVOS_ASIGNACIONES || ''), incidencias: String(cfg.ID_ARCHIVO_INCIDENCIAS || '') },
      ultima: ultimaCorrida_(ss)
    };

    try { r.carpetasCreadas = asegurarCarpetasDeDias_(cfg, temporales, false); } catch (e) {}

    try {
      var carpeta = carpetaBasesDelDia_(cfg, fecha, temporales);
      var encontradas = {}, otros = [], it = carpeta.getFiles();
      while (it.hasNext()) {
        var f = it.next();
        if (/^TMP_ASIGNADOR_/.test(f.getName())) continue;
        var p = adivinarPanelPorNombre_(f.getName());
        if (!p && (f.getMimeType() === MimeType.GOOGLE_SHEETS || /\.(xlsx|xls|csv)$/i.test(f.getName()))) p = panelDeArchivo_(f, temporales);
        if (p) encontradas[p] = f.getName(); else otros.push(f.getName());
      }
      r.carpeta = { nombre: carpeta.getName(), url: carpeta.getUrl() };
      r.bases = Object.keys(ETIQUETAS_PANEL_).map(function (k) { return { etiqueta: ETIQUETAS_PANEL_[k], archivo: encontradas[k] || '' }; });
      r.otros = otros;
    } catch (e) { r.errorBases = 'No pude abrir la carpeta de bases. Revisa el enlace en Configuración. (' + e.message + ')'; }

    try {
      r.asignaciones = archivosAsignaciones_(cfg, fecha).map(function (f) {
        return { nombre: f.getName(), url: f.getUrl(), carpeta: CARPETA_MES_[f.getId()] ? CARPETA_MES_[f.getId()].getName() : '', tieneDia: nombresDeHojas_(f, temporales).some(function (n) { return mismaFecha_(n, fecha); }) };
      });
      r.hojaDelDia = r.asignaciones.some(function (a) { return a.tieneDia; });
      if (modoCarpeta_(cfg)) {
        var raiz = DriveApp.getFolderById(extraerId_(lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES)[0]));
        r.raiz = { nombre: raiz.getName(), url: raiz.getUrl() };
      }
    } catch (e) { r.errorAsignaciones = e.message; }

    try {
      var fi = DriveApp.getFileById(extraerId_(cfg.ID_ARCHIVO_INCIDENCIAS));
      r.incidencias = { nombre: fi.getName(), url: fi.getUrl() };
    } catch (e) { r.errorIncidencias = 'No pude abrir el archivo de incidencias. Revisa el enlace en Configuración.'; }

    return r;
  } finally {
    borrarTemporales_(temporales);
  }
}

function guardarPersonal(lista) {
  var ss = SpreadsheetApp.getActive();
  var h = hoja_(ss, HOJAS_.PERSONAL);
  if (h.getLastRow() < 1) h.getRange(1, 1, 1, 2).setValues([['NOMBRE', 'ACTIVO HOY']]);
  var filas = (lista || []).filter(function (p) { return String(p.nombre || '').trim(); })
    .map(function (p) { return [String(p.nombre).trim().toUpperCase(), p.activo === true]; });
  var ultima = Math.max(h.getLastRow(), 2);
  h.getRange(2, 1, ultima - 1, 2).clearContent().clearDataValidations();
  if (filas.length) {
    h.getRange(2, 2, filas.length, 1).insertCheckboxes();
    h.getRange(2, 1, filas.length, 2).setValues(filas);
  }
  return true;
}

function guardarConfiguracion(datos) {
  var ss = SpreadsheetApp.getActive();
  var bases = String(datos.bases || '').trim(), asig = String(datos.asignaciones || '').trim(), inc = String(datos.incidencias || '').trim();
  try { DriveApp.getFolderById(extraerId_(bases)).getName(); }
  catch (e) { throw new Error('El enlace de la carpeta de bases no es válido o no tienes acceso.'); }
  lista_(asig).forEach(function (v) {
    try { Drive.Files.get(extraerId_(v), { fields: 'id', supportsAllDrives: true }); }
    catch (e) { throw new Error('No tengo acceso a: ' + v); }
  });
  try { DriveApp.getFileById(extraerId_(inc)).getName(); }
  catch (e) { throw new Error('El enlace del archivo de incidencias no es válido o no tienes acceso.'); }
  escribirConfig_(ss, 'ID_CARPETA_DESCARGAS', bases);
  escribirConfig_(ss, 'IDS_ARCHIVOS_ASIGNACIONES', asig);
  escribirConfig_(ss, 'ID_ARCHIVO_INCIDENCIAS', inc);
  return true;
}

/**
 * Pasa la asignación de la hoja ASIGNACION DEL DIA (columnas A a S) a la hoja del día del archivo de
 * asignaciones. Funciona con .xlsx: convierte una copia, escribe, la exporta a .xlsx y reemplaza el contenido
 * del archivo original (mismo enlace). Antes guarda la versión anterior para siempre en el historial de versiones
 * y, si alguien modificó el archivo mientras tanto, cancela sin guardar.
 * modo: 'revisar' (solo dice si la hoja ya tiene datos), 'agregar' (abajo de lo que hay) o 'reemplazar'.
 */
function pasarAHojaDelDia(fechaIso, modo) {
  var ss = SpreadsheetApp.getActive(), temporales = [];
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('Otra persona está pasando una asignación en este momento. Intenta en un minuto.');
  try {
    var cfg = leerConfig_(ss), fecha = fechaObjetivo_(fechaIso), dia = nombreHojaDia_(fecha);
    var hDia = ss.getSheetByName(HOJAS_.DIA);
    if (!hDia || hDia.getLastRow() < 2) throw new Error('Primero genera la asignación (paso 5).');
    if (hDia.getRange(1, 1).getNote().indexOf('hoja ' + dia + ' ·') === -1) {
      throw new Error('La asignación que está en la hoja ASIGNACION DEL DIA no es del ' + dia + '. Genera primero la de ese día.');
    }
    var filas = hDia.getRange(2, 1, hDia.getLastRow() - 1, ENCABEZADOS_DIA_.length).getValues();
    var colores = coloresPorPanel_(hDia.getRange(2, ENCABEZADOS_DIA_.length + 1, filas.length, 1).getValues()
      .map(function (f) { return f[0]; }), ENCABEZADOS_DIA_.length);

    var destino = null;
    archivosAsignaciones_(cfg, fecha).some(function (f) {
      if (nombresDeHojas_(f, temporales).some(function (n) { return mismaFecha_(n, fecha); })) { destino = f; return true; }
      return false;
    });
    if (!destino) throw new Error('No encontré la hoja ' + dia + ' en los archivos de asignaciones. Falta que suban el archivo del mes.');

    var esXlsx = destino.getMimeType() !== MimeType.GOOGLE_SHEETS;
    var antes = DriveApp.getFileById(destino.getId()).getLastUpdated().getTime();
    var libro = esXlsx ? abrirComoSheets_(destino.getId(), temporales) : SpreadsheetApp.openById(destino.getId());
    var hoja = libro.getSheets().filter(function (h) { return mismaFecha_(h.getName().trim(), fecha); })[0];
    if (!hoja) throw new Error('No encontré la hoja ' + dia + ' dentro de ' + destino.getName() + '.');
    var ocupadas = Math.max(hoja.getLastRow() - 1, 0);

    if (modo === 'revisar') {
      return { necesitaConfirmar: ocupadas > 0, ocupadas: ocupadas, filas: filas.length, archivo: destino.getName(), hoja: hoja.getName() };
    }
    if (ocupadas > 0 && modo !== 'agregar' && modo !== 'reemplazar') throw new Error('La hoja ya tiene datos: elige agregar o reemplazar.');

    var inicio = 2;
    if (ocupadas > 0 && modo === 'reemplazar') hoja.getRange(2, 1, ocupadas, Math.max(hoja.getLastColumn(), ENCABEZADOS_DIA_.length)).clearContent().setBackground(null);
    if (ocupadas > 0 && modo === 'agregar') inicio = hoja.getLastRow() + 1;
    hoja.getRange(inicio, 1, filas.length, ENCABEZADOS_DIA_.length).setValues(filas).setBackgrounds(colores);
    SpreadsheetApp.flush();

    if (esXlsx) {
      if (DriveApp.getFileById(destino.getId()).getLastUpdated().getTime() !== antes) {
        throw new Error('Alguien modificó ' + destino.getName() + ' mientras se pasaba la asignación. No se guardó nada; vuelve a intentarlo.');
      }
      try {
        var revs = (Drive.Revisions.list(destino.getId(), { fields: 'revisions(id)' }).revisions) || [];
        if (revs.length) Drive.Revisions.update({ keepForever: true }, destino.getId(), revs[revs.length - 1].id);
      } catch (e) {}
      var url = 'https://docs.google.com/spreadsheets/d/' + libro.getId() + '/export?format=xlsx';
      var blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob()
        .setName(destino.getName()).setContentType(MimeType.MICROSOFT_EXCEL);
      Drive.Files.update({}, destino.getId(), blob, { supportsAllDrives: true });
    }
    bitacora_(ss, [new Date(), Session.getActiveUser().getEmail(), filas.length, '', '', destino.getName() + ' › ' + hoja.getName(),
      'PASADO A ' + dia + (modo === 'agregar' ? ' (agregado abajo)' : '')]);
    return { ok: true, filas: filas.length, archivo: destino.getName(), hoja: hoja.getName(), url: destino.getUrl() };
  } finally {
    lock.releaseLock();
    borrarTemporales_(temporales);
  }
}

function generarDesdePanel(fechaIso) {
  return generar_(fechaObjetivo_(fechaIso));
}

function generarAsignacion() {
  var ui = SpreadsheetApp.getUi();
  var r = generar_(hoy_());
  if (!r.ok) { ui.alert('No se pudo generar la asignación:\n\n' + r.error); return; }
  ui.alert('Listo: ' + r.asignados + ' asignados y ' + r.excluidos + ' excluidos (hoja ' + r.dia + ').' +
    (r.avisos.length ? '\n\nAvisos:\n• ' + r.avisos.join('\n• ') : ''));
}

/* ------------------------------------------------------------------ proceso */

function generar_(hoy) {
  var ss = SpreadsheetApp.getActive();
  var temporales = [], avisos = [], archivosUsados = [];
  var usuario = Session.getActiveUser().getEmail();
  try {
    var cfg = leerConfig_(ss);
    var personal = leerPersonal_(ss);
    var nombreDia = nombreHojaDia_(hoy);

    try { asegurarCarpetasDeDias_(cfg, temporales, false); } catch (e) {}
    var lectura = leerBasesDeCarpeta_(carpetaBasesDelDia_(cfg, hoy, temporales), temporales);
    var paneles = lectura.paneles;
    archivosUsados = lectura.archivos;
    avisos = avisos.concat(lectura.avisos);
    if (!Object.keys(paneles).length) {
      throw new Error('No encontré bases en la carpeta ' + nombreDia + '. Sube ahí las descargas del CRM tal cual salen del sistema.');
    }
    var faltan = Object.keys(ETIQUETAS_PANEL_).filter(function (k) { return !paneles[k]; }).map(function (k) { return ETIQUETAS_PANEL_[k]; });
    if (faltan.length) avisos.push('Se generó sin estas bases: ' + faltan.join(', '));

    var inc = abrirComoSheets_(extraerId_(cfg.ID_ARCHIVO_INCIDENCIAS), temporales);
    var incT = valoresDeHoja_(inc, cfg.HOJA_INCIDENCIAS_TERRENOS);
    var incC = valoresDeHoja_(inc, cfg.HOJA_INCIDENCIAS_CASAS);

    var hojasAsig = [], porNombre = {}, nombresHojas = [];
    archivosAsignaciones_(cfg, hoy).forEach(function (f) {
      abrirComoSheets_(f.getId(), temporales).getSheets().forEach(function (h) {
        var n = h.getName().trim().toUpperCase();
        nombresHojas.push(n);
        if (!/^\d{1,2}-[A-Z]{3}$/.test(n) || h.getLastRow() < 2) return;
        var v = h.getDataRange().getValues();
        if (porNombre[n]) porNombre[n].valores = porNombre[n].valores.concat(v.slice(1));
        else { porNombre[n] = { nombre: n, valores: v }; hojasAsig.push(porNombre[n]); }
      });
    });
    if (!nombresHojas.some(function (n) { return mismaFecha_(n, hoy); })) {
      avisos.push('No encontré la hoja ' + nombreDia + ' en los archivos de asignaciones. Si ya existe el archivo de ' +
        MESES_LARGOS_[hoy.getMonth()] + ', súbelo a la carpeta Asignaciones.');
    }

    var res = procesarAsignacion({
      paneles: paneles,
      incidenciasTerrenos: incT,
      incidenciasCasas: incC,
      hojasAsignacion: hojasAsig,
      huellas: leerHuellas_(ss),
      personal: personal,
      hoy: hoy,
      cfg: {
        tiposVenta: lista_(cfg.TIPOS_VENTA_PERMITIDOS),
        planesExcluidos: lista_(cfg.PLANES_EXCLUIDOS),
        detallesExcluidos: lista_(cfg.DETALLES_EXCLUIDOS),
        closerSeAsigna: norm_(cfg.CLOSER_SE_ASIGNA) === 'SI',
        patronesRewards: lista_(cfg.PATRONES_MADERAS_REWARDS),
        diasAtras: Number(cfg.DIAS_HACIA_ATRAS) || 2
      }
    });

    escribirDia_(ss, res);
    escribirExcluidos_(ss, res);
    escribirResumen_(ss, res);
    try { guardarHuellas_(ss, nombreDia, res.huellasHoy, hoy); }
    catch (e) { avisos.push('No se pudieron guardar los montos de hoy para comparar mañana: ' + e.message); }
    ss.getSheetByName(HOJAS_.DIA).activate();

    var porPersona = personal.map(function (p) {
      return [p, res.asignacion.filter(function (f) { return f[17] === p; }).length];
    });
    try {
      var limpieza = limpiarCarpetasViejas_(cfg);
      if (limpieza.borradas.length) avisos.push('Se mandaron a la papelera las bases de: ' + limpieza.borradas.join(', '));
      if (limpieza.sinPermiso.length) avisos.push('No pude borrar estas carpetas porque las creó otra persona (se borrarán cuando esa persona genere): ' + limpieza.sinPermiso.join(', '));
    } catch (e) { avisos.push('No se pudo limpiar las bases viejas: ' + e.message); }

    bitacora_(ss, [new Date(), usuario, res.asignacion.length, res.excluidos.length, res.hojasRevisadas.join(', '),
      archivosUsados.concat(avisos).join(' | '), 'OK ' + nombreDia]);
    return {
      ok: true, dia: nombreDia, asignados: res.asignacion.length, excluidos: res.excluidos.length,
      porPersona: porPersona, hojasRevisadas: res.hojasRevisadas, avisos: avisos
    };
  } catch (e) {
    bitacora_(ss, [new Date(), usuario, '', '', '', archivosUsados.concat(avisos).join(' | '), 'ERROR: ' + e.message]);
    return { ok: false, error: e.message };
  } finally {
    borrarTemporales_(temporales);
  }
}

/* ------------------------------------------------------- lectura de Drive */

function extraerId_(texto) {
  var t = String(texto == null ? '' : texto).trim();
  var m = /\/d\/([a-zA-Z0-9_-]{20,})/.exec(t) || /\/folders\/([a-zA-Z0-9_-]{20,})/.exec(t) || /[?&]id=([a-zA-Z0-9_-]{20,})/.exec(t);
  return m ? m[1] : t;
}

var CARPETA_MES_ = {};   // id del archivo -> carpeta de su mes (se llena en archivosAsignaciones_)
var MODO_CARPETA_ = null;

/** true si la configuración apunta a la carpeta "Asignaciones" (estructura año / mes). */
function modoCarpeta_(cfg) {
  if (MODO_CARPETA_ === null) {
    var primero = lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES).map(extraerId_)[0];
    MODO_CARPETA_ = !!primero && Drive.Files.get(primero, { fields: 'mimeType', supportsAllDrives: true }).mimeType === 'application/vnd.google-apps.folder';
  }
  return MODO_CARPETA_;
}

/**
 * Carpeta donde se suben las bases del día. Con la estructura Asignaciones / año / mes se crea dentro de
 * la carpeta del mes cuyo archivo tiene la hoja de ese día (los cortes no son por mes calendario).
 */
/**
 * Crea las carpetas de bases de todos los días que tiene cada archivo mensual (una por hoja DD-MMM),
 * de hoy en adelante, dentro del mes calendario (ej. 2026 / 12 DICIEMBRE / 08-DIC). No duplica las que ya
 * existen aunque tengan otro formato (8-DIC, 8 DIC). Solo vuelve a revisar un archivo cuando éste cambia.
 * Se ejecuta sola al abrir el panel y al generar; también desde el menú.
 */
function asegurarCarpetasDeDias_(cfg, temporales, forzar) {
  if (!modoCarpeta_(cfg)) return [];
  var hoy = hoy_(), props = PropertiesService.getScriptProperties(), creadas = [];
  var raiz = DriveApp.getFolderById(extraerId_(lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES)[0]));
  var enUnMes = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 1);
  var archivos;
  try { archivos = archivosAsignaciones_(cfg, enUnMes); } catch (e) { return []; }
  archivos.forEach(function (f) {
    var clave = 'CARPETAS_DIAS_' + f.getId(), marca = String(f.getLastUpdated().getTime());
    if (!forzar && props.getProperty(clave) === marca) return;
    var porMes = {};
    nombresDeHojas_(f, temporales).forEach(function (n) {
      var d = fechaDeHoja_(n, hoy);
      if (!d || d < hoy) return;
      var k = d.getFullYear() + '-' + d.getMonth();
      (porMes[k] = porMes[k] || []).push(d);
    });
    Object.keys(porMes).forEach(function (k) {
      var d0 = porMes[k][0];
      var mes = subcarpeta_(subcarpeta_(raiz, String(d0.getFullYear())), etiquetaMes_(d0.getMonth()));
      var existentes = {}, it = mes.getFolders();
      while (it.hasNext()) {
        var fc = fechaDeCarpeta_(it.next().getName(), d0);
        if (fc) existentes[fc.getTime()] = true;
      }
      porMes[k].forEach(function (d) {
        if (existentes[d.getTime()]) return;
        mes.createFolder(nombreHojaDia_(d));
        existentes[d.getTime()] = true;
        creadas.push(nombreHojaDia_(d));
      });
    });
    props.setProperty(clave, marca);
  });
  return creadas;
}

/** Menú: crea ahora las carpetas de los días que faltan, según las hojas de los archivos mensuales. */
function crearCarpetasDeDias() {
  var temporales = [], msg;
  try {
    var creadas = asegurarCarpetasDeDias_(leerConfig_(SpreadsheetApp.getActive()), temporales, true);
    msg = creadas.length
      ? 'Se crearon ' + creadas.length + ' carpetas: ' + creadas.join(', ')
      : 'No faltaba ninguna carpeta: ya existen las de todos los días de hoy en adelante.';
  } catch (e) {
    msg = 'No se pudieron crear las carpetas: ' + e.message;
  } finally {
    borrarTemporales_(temporales);
  }
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert('Carpetas de los días', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) {}
}

/** Fecha de una carpeta de bases por día. Acepta "02-DIC", "2-DIC", "1 DIC", "3_DIC", etc. */
function fechaDeCarpeta_(nombre, hoy) {
  var m = /^\s*(\d{1,2})\s*[-_.\s]?\s*([A-Za-z]{3})\s*$/.exec(String(nombre));
  return m ? fechaDeHoja_(m[1] + '-' + m[2], hoy) : null;
}

/** true si la carpeta tiene al menos un Excel / Hoja de Google / CSV (bases del CRM). */
function tieneBases_(carpeta) {
  var it = carpeta.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (/^TMP_ASIGNADOR_/.test(f.getName())) continue;
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS || /\.(xlsx|xls|csv)$/i.test(f.getName())) return true;
  }
  return false;
}

/**
 * Carpeta de bases del día. Busca una carpeta con la fecha del día (02-DIC, 2-DIC, 1 DIC…) en:
 *   1) la carpeta del mes calendario (ej. 2026 / 12 DICIEMBRE) y
 *   2) la carpeta del mes del archivo que tiene la hoja del día (ej. 2026 / 11 NOVIEMBRE, por el corte).
 * Usa la que ya tenga bases; si ninguna tiene, usa la que exista; si no existe, la crea en el mes calendario.
 */
function carpetaBasesDelDia_(cfg, fecha, temporales) {
  var nombre = nombreHojaDia_(fecha);
  if (!modoCarpeta_(cfg)) return subcarpeta_(DriveApp.getFolderById(extraerId_(cfg.ID_CARPETA_DESCARGAS)), nombre);
  var raiz = DriveApp.getFolderById(extraerId_(lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES)[0]));
  var mesCalendario = subcarpeta_(subcarpeta_(raiz, String(fecha.getFullYear())), etiquetaMes_(fecha.getMonth()));
  var padres = [mesCalendario];
  try {
    var archivos = archivosAsignaciones_(cfg, fecha), elegido = null;
    for (var i = 0; i < archivos.length && !elegido; i++) {
      if (nombresDeHojas_(archivos[i], temporales).some(function (n) { return mismaFecha_(n, fecha); })) elegido = archivos[i];
    }
    var mesArchivo = elegido ? CARPETA_MES_[elegido.getId()] : null;
    if (mesArchivo && mesArchivo.getId() !== mesCalendario.getId()) padres.push(mesArchivo);
  } catch (e) {}
  var candidatas = [];
  padres.forEach(function (p) {
    var it = p.getFolders();
    while (it.hasNext()) {
      var c = it.next(), f = fechaDeCarpeta_(c.getName(), fecha);
      if (f && f.getTime() === fecha.getTime()) candidatas.push(c);
    }
  });
  var conBases = candidatas.filter(tieneBases_);
  if (conBases.length) return conBases[0];
  if (candidatas.length) return candidatas[0];
  return mesCalendario.createFolder(nombre);
}

/**
 * Archivos "ASIGNACION DE DISPERSIONES" a revisar. Cada valor de configuración puede ser un archivo o una
 * carpeta; en carpetas se busca en subcarpetas (año / mes), incluidos accesos directos, y se toman los 3 más recientes.
 */
function archivosAsignaciones_(cfg, fecha) {
  var vistos = {}, salida = [];
  function agregar(f, carpeta) { if (!vistos[f.getId()]) { vistos[f.getId()] = true; salida.push(f); CARPETA_MES_[f.getId()] = carpeta; } }
  lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES).map(extraerId_).forEach(function (id) {
    var info = Drive.Files.get(id, { fields: 'mimeType', supportsAllDrives: true });
    if (info.mimeType !== 'application/vnd.google-apps.folder') {
      var archivo = DriveApp.getFileById(id), padres = archivo.getParents();
      agregar(archivo, padres.hasNext() ? padres.next() : DriveApp.getRootFolder());
      return;
    }
    var raiz = DriveApp.getFolderById(id), encontrados = [], unicos = {};
    buscarAsignacionesEnCarpeta_(raiz, 0, encontrados);
    encontrados.sort(function (a, b) { return b.f.getLastUpdated() - a.f.getLastUpdated(); });
    encontrados = encontrados.filter(function (e) { if (unicos[e.f.getId()]) return false; unicos[e.f.getId()] = true; return true; });
    if (fecha) {
      var objetivo = fecha.getFullYear() * 12 + fecha.getMonth();
      var cercanos = encontrados.filter(function (e) {
        var m = mesDeArchivo_(e.f.getName());
        if (!m) return true;
        var d = objetivo - (m.anio * 12 + m.mes);
        return d >= 0 && d <= 2;
      });
      if (cercanos.length) encontrados = cercanos;
    }
    encontrados.slice(0, 3).forEach(function (e) { agregar(e.f, carpetaDelMes_(raiz, e.carpeta, e.f.getName())); });
  });
  if (!salida.length) throw new Error('No encontré archivos "ASIGNACION DE DISPERSIONES" con el enlace de Configuración.');
  return salida;
}

function buscarAsignacionesEnCarpeta_(carpeta, nivel, lista) {
  var it = carpeta.getFiles();
  while (it.hasNext()) {
    var f = it.next(), n = f.getName();
    if (!/ASIGNACION DE DISPERSIONES/i.test(n) || /^TMP_ASIGNADOR_/.test(n)) continue;
    if (f.getMimeType() === MimeType.SHORTCUT) {
      try { f = DriveApp.getFileById(f.getTargetId()); n = f.getName(); } catch (e) { continue; }
    }
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS || /\.xlsx?$/i.test(n)) lista.push({ f: f, carpeta: carpeta });
  }
  if (nivel >= 2) return;
  var sub = carpeta.getFolders();
  while (sub.hasNext()) {
    var c = sub.next();
    if (/^\d{1,2}-[A-Za-z]{3}$/.test(c.getName().trim())) continue; // carpetas de bases por día
    buscarAsignacionesEnCarpeta_(c, nivel + 1, lista);
  }
}

/** Mes y año que dice el nombre del archivo (ej. "ASIGNACION DE DISPERSIONES JULIO 2026 - 2"). */
function mesDeArchivo_(nombre) {
  var n = norm_(nombre);
  for (var i = 0; i < MESES_LARGOS_.length; i++) {
    if (n.indexOf(MESES_LARGOS_[i]) !== -1) {
      var a = /(20\d{2})/.exec(n);
      return { mes: i, anio: a ? Number(a[1]) : new Date().getFullYear() };
    }
  }
  return null;
}

function etiquetaMes_(mes) { return (mes < 9 ? '0' : '') + (mes + 1) + ' ' + MESES_LARGOS_[mes]; }

/** Si el archivo ya está en una carpeta de mes ("11 NOVIEMBRE") se usa esa; si no, se crea año / mes dentro de la raíz. */
function carpetaDelMes_(raiz, carpetaEncontrada, nombreArchivo) {
  if (/^\d{2} [A-Z]+$/i.test(carpetaEncontrada.getName().trim())) return carpetaEncontrada;
  var m = mesDeArchivo_(nombreArchivo);
  if (!m) return carpetaEncontrada;
  return subcarpeta_(subcarpeta_(raiz, String(m.anio)), etiquetaMes_(m.mes));
}

/* ------------------------------------------- organización inicial (una sola vez) */

var RAIZ_ASIGNACIONES_ = 'https://drive.google.com/drive/folders/1c8vPj5Ppb-4UyoNPe81oxSEQzWqVtX3L';
var ARCHIVOS_A_ORGANIZAR_ = [
  '17lTpFmSmyYWB_p9rKEvmgd0xsqAVBvui', // MAYO
  '1wqkQUtagJYr42D9XiEAR5h4w8ERr5whd', // JUNIO
  '1LIXyQvPGe6Ls13wymvEAKhdZxDblm6wU', // JULIO
  '1FJl1pJrVAPSfa8VRHMc4uO87nvdF2F4O', // AGOSTO
  '1d0NCOzoMtR406xGZizzQzrjjmIDEOAMM', // SEPTIEMBRE
  '1MA3DVMuJ1WPA8gQkDcWzeG7nXUDmHCNo', // OCTUBRE
  '1kjGfLc_-MpAEswvsfGChBagCaHDKJSj8'  // NOVIEMBRE
];

/**
 * Crea Asignaciones Comisiones / 2026 y 2027 / "MM MES", pone cada archivo mensual en su mes (lo mueve o,
 * si es de otra persona, deja un acceso directo), pasa las carpetas de bases por día al mes que les toca,
 * mueve esta hoja a la carpeta principal y actualiza la configuración. Se puede correr más de una vez.
 */
function organizarCarpetas() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi(), temporales = [], log = [];
  try {
    var cfg = leerConfig_(ss);
    var raiz = DriveApp.getFolderById(extraerId_(RAIZ_ASIGNACIONES_));
    subcarpeta_(raiz, '2026');
    subcarpeta_(raiz, '2027');
    log.push('✔ Carpetas 2026 y 2027 listas en ' + raiz.getName());

    var destinoPorArchivo = {};
    ARCHIVOS_A_ORGANIZAR_.forEach(function (id) {
      var f = DriveApp.getFileById(id), mm = mesDeArchivo_(f.getName());
      if (!mm) { log.push('⚠ No reconocí el mes de ' + f.getName()); return; }
      var ruta = mm.anio + ' / ' + etiquetaMes_(mm.mes);
      var carpetaMes = subcarpeta_(subcarpeta_(raiz, String(mm.anio)), etiquetaMes_(mm.mes));
      destinoPorArchivo[id] = carpetaMes;
      if (yaEsta_(carpetaMes, id)) { log.push('• ' + f.getName() + ': ya estaba en ' + ruta); return; }
      try { f.moveTo(carpetaMes); log.push('✔ Movido: ' + f.getName() + ' → ' + ruta); }
      catch (e) { carpetaMes.createShortcut(id); log.push('✔ Acceso directo: ' + f.getName() + ' → ' + ruta + ' (es de otra persona)'); }
    });

    try {
      var vieja = DriveApp.getFolderById(extraerId_(cfg.ID_CARPETA_DESCARGAS));
      if (vieja.getId() !== raiz.getId()) {
        var hojasPorArchivo = ARCHIVOS_A_ORGANIZAR_.filter(function (id) { return destinoPorArchivo[id]; })
          .map(function (id) { return { id: id, hojas: nombresDeHojas_(DriveApp.getFileById(id), temporales) }; });
        var dias = [], it = vieja.getFolders();
        while (it.hasNext()) dias.push(it.next());
        dias.forEach(function (c) {
          var n = c.getName().trim().toUpperCase();
          if (!/^\d{1,2}-[A-Z]{3}$/.test(n)) return;
          var fecha = fechaDeHoja_(n, hoy_());
          var arch = hojasPorArchivo.filter(function (a) { return a.hojas.some(function (h) { return mismaFecha_(h, fecha); }); })[0];
          if (!arch) return;
          var destino = destinoPorArchivo[arch.id], existente = destino.getFoldersByName(n);
          if (existente.hasNext()) { var d = existente.next(), fs = c.getFiles(); while (fs.hasNext()) fs.next().moveTo(d); }
          else c.moveTo(destino);
          log.push('✔ Carpeta de bases ' + n + ' → ' + destino.getName());
        });
      }
    } catch (e) { log.push('⚠ Carpetas de bases: ' + e.message); }

    try { DriveApp.getFileById(ss.getId()).moveTo(raiz); log.push('✔ Esta hoja se movió a ' + raiz.getName()); }
    catch (e) { log.push('⚠ No pude mover esta hoja: ' + e.message); }

    escribirConfig_(ss, 'IDS_ARCHIVOS_ASIGNACIONES', raiz.getUrl());
    log.push('✔ La herramienta ahora usa la carpeta ' + raiz.getName() + ' (año / mes / día)');
    ui.alert('Organización terminada', log.join('\n'), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('No se pudo organizar:\n\n' + e.message + (log.length ? '\n\n' + log.join('\n') : ''));
  } finally {
    borrarTemporales_(temporales);
  }
}

/* ---------------------------------------- limpieza de carpetas de bases por día */

/**
 * Manda a la papelera las carpetas de bases por día (20-NOV, 23-NOV…) con más de DIAS_CONSERVAR_BASES días
 * respecto a hoy (4 por defecto). No toca los archivos de asignaciones ni las carpetas de año o mes.
 */
function limpiarCarpetasViejas_(cfg) {
  var v = cfg.DIAS_CONSERVAR_BASES;
  var dias = (v === '' || v === null || v === undefined || isNaN(Number(v))) ? 4 : Number(v);
  var hoy = hoy_(), limite = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() - dias);
  var res = { borradas: [], sinPermiso: [] };
  var raiz = modoCarpeta_(cfg)
    ? DriveApp.getFolderById(extraerId_(lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES)[0]))
    : DriveApp.getFolderById(extraerId_(cfg.ID_CARPETA_DESCARGAS));
  (function revisar(carpeta, nivel) {
    var lista = [], it = carpeta.getFolders();
    while (it.hasNext()) lista.push(it.next());
    lista.forEach(function (c) {
      var n = c.getName().trim();
      var f = fechaDeCarpeta_(n, hoy);
      if (f) {
        if (f < limite) {
          try { c.setTrashed(true); res.borradas.push(n); } catch (e) { res.sinPermiso.push(n); }
        }
      } else if (nivel < 2) {
        revisar(c, nivel + 1);
      }
    });
  })(raiz, 0);
  return res;
}

/** Menú: limpia ahora las carpetas de bases viejas. */
function limpiarBasesViejas() {
  var ui = SpreadsheetApp.getUi();
  try {
    var r = limpiarCarpetasViejas_(leerConfig_(SpreadsheetApp.getActive()));
    ui.alert('Limpieza de bases',
      (r.borradas.length ? 'Se mandaron a la papelera: ' + r.borradas.join(', ') : 'No había carpetas viejas para borrar.') +
      (r.sinPermiso.length ? '\n\nNo pude borrar (las creó otra persona): ' + r.sinPermiso.join(', ') : ''), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('No se pudo limpiar: ' + e.message);
  }
}

/* ---------------------------------------------- transferencia de propiedad */

var NUEVO_DUENO_ = 'coord.contraloria2@ciudadmaderas.com';

/**
 * Transfiere a la Coordinación de Contraloría todo lo que es del usuario actual dentro de la carpeta
 * Asignaciones Comisiones (años, meses, carpetas de día, bases y esta hoja). El dueño anterior queda como editor.
 * Lo que es de otras personas no se toca.
 */
function transferirPropiedad() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var yo = Session.getEffectiveUser().getEmail();
  var cfg = leerConfig_(ss);
  var raiz = DriveApp.getFolderById(extraerId_(lista_(cfg.IDS_ARCHIVOS_ASIGNACIONES)[0] || RAIZ_ASIGNACIONES_));
  var propios = [];
  function esMio(item) { try { return item.getOwner() && item.getOwner().getEmail() === yo; } catch (e) { return false; } }
  (function recorrer(c) {
    if (esMio(c)) propios.push(c);
    var fs = c.getFiles();
    while (fs.hasNext()) { var f = fs.next(); if (esMio(f)) propios.push(f); }
    var sub = c.getFolders();
    while (sub.hasNext()) recorrer(sub.next());
  })(raiz);
  var hoja = DriveApp.getFileById(ss.getId());
  if (esMio(hoja) && !propios.some(function (x) { return x.getId() === hoja.getId(); })) propios.push(hoja);

  if (!propios.length) { ui.alert('No hay nada a tu nombre dentro de ' + raiz.getName() + '.'); return; }
  var r = ui.alert('Transferir propiedad',
    'Se transferirán ' + propios.length + ' elementos tuyos de "' + raiz.getName() + '" (carpetas, bases y esta hoja) a:\n\n' +
    NUEVO_DUENO_ + '\n\nTú quedarás como editor. Lo que es de otras personas no se toca. ¿Continuar?', ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;

  var ok = 0, errores = [];
  propios.reverse().forEach(function (item) {
    try { item.setOwner(NUEVO_DUENO_); ok++; }
    catch (e) { errores.push(item.getName() + ': ' + e.message); }
  });
  ui.alert('Transferencia terminada',
    'Transferidos: ' + ok + ' de ' + propios.length + '.' +
    (errores.length ? '\n\nNo se pudieron transferir:\n• ' + errores.slice(0, 15).join('\n• ') + (errores.length > 15 ? '\n• …' : '') : ''),
    ui.ButtonSet.OK);
}

function yaEsta_(carpeta, idArchivo) {
  var it = carpeta.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (f.getId() === idArchivo || (f.getMimeType() === MimeType.SHORTCUT && f.getTargetId() === idArchivo)) return true;
  }
  return false;
}

function nombresDeHojas_(f, temporales) {
  var cache = CacheService.getDocumentCache();
  var clave = 'hojas_' + f.getId() + '_' + f.getLastUpdated().getTime();
  var c = cache.get(clave);
  if (c) return JSON.parse(c);
  var nombres = abrirComoSheets_(f.getId(), temporales).getSheets().map(function (h) { return h.getName().trim().toUpperCase(); });
  cache.put(clave, JSON.stringify(nombres), 21600);
  return nombres;
}

function adivinarPanelPorNombre_(nombre) {
  var n = norm_(nombre).replace(/_/g, ' ');
  // "dispersion-anterior" / "dispersion-motor" existen en terrenos y en casas: esos se reconocen por sus columnas (panelDeArchivo_).
  if (/DISPERSION.?ANTERIOR|DISPERSION.?MOTOR|HISTORIC|VIGENTE/.test(n)) return null;
  if (n.indexOf('REPORTE COMISIONES') !== -1) return 'terrenosNormal';
  if (n.indexOf('COMISIONES DISPERSION PLANES') !== -1) return 'casasNuevo';
  if (n.indexOf('COMISIONES DISPERSION') !== -1) return 'casasNormal';
  if (n.indexOf('DISPERSION DE COMISIONES') !== -1) return 'terrenosNuevo';
  return null;
}

/** Panel de un archivo leyendo sus columnas (con caché por archivo y fecha de modificación). */
function panelDeArchivo_(f, temporales) {
  var cache = CacheService.getDocumentCache();
  var clave = 'panel2_' + f.getId() + '_' + f.getLastUpdated().getTime();
  var c = cache.get(clave);
  if (c) return c === '-' ? null : c;
  var p = null;
  try { p = detectarPanel_(abrirComoSheets_(f.getId(), temporales).getSheets()[0].getDataRange().getValues(), f.getName()); } catch (e) {}
  cache.put(clave, p || '-', 21600);
  return p;
}

function leerBasesDeCarpeta_(carpeta, temporales) {
  var paneles = {}, nombres = {}, archivos = [], avisos = [], lista = [];
  var it = carpeta.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (/^TMP_ASIGNADOR_/.test(f.getName())) continue;
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS || /\.(xlsx|xls|csv)$/i.test(f.getName())) lista.push(f);
  }
  lista.sort(function (a, b) { return a.getLastUpdated() - b.getLastUpdated(); });
  lista.forEach(function (f) {
    var valores;
    try { valores = abrirComoSheets_(f.getId(), temporales).getSheets()[0].getDataRange().getValues(); }
    catch (e) { avisos.push('No pude leer ' + f.getName()); return; }
    var panel = detectarPanel_(valores, f.getName());
    if (!panel) { avisos.push('No reconocí las columnas de ' + f.getName() + ' (no se usó)'); return; }
    if (paneles[panel]) avisos.push('Había dos bases de ' + ETIQUETAS_PANEL_[panel] + '; se usó la más reciente: ' + f.getName());
    paneles[panel] = valores;
    nombres[panel] = f.getName();
  });
  Object.keys(nombres).forEach(function (k) { archivos.push(ETIQUETAS_PANEL_[k] + ': ' + nombres[k]); });
  return { paneles: paneles, archivos: archivos, avisos: avisos };
}

function abrirComoSheets_(idArchivo, temporales) {
  var archivo = DriveApp.getFileById(idArchivo);
  if (archivo.getMimeType() === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.openById(idArchivo);
  var copia = Drive.Files.copy({ name: 'TMP_ASIGNADOR_' + archivo.getName(), mimeType: MimeType.GOOGLE_SHEETS }, idArchivo, { supportsAllDrives: true });
  temporales.push(copia.id);
  return SpreadsheetApp.openById(copia.id);
}

function borrarTemporales_(temporales) {
  temporales.forEach(function (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {} });
}

function valoresDeHoja_(libro, nombre) {
  var h = libro.getSheetByName(nombre);
  if (!h) throw new Error('No existe la hoja "' + nombre + '" en el archivo de incidencias.');
  return h.getDataRange().getValues();
}

function subcarpeta_(padre, nombre) {
  var it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}

/* ---------------------------------------------------------- configuración */

function leerConfig_(ss) {
  var h = ss.getSheetByName(HOJAS_.CONFIG);
  if (!h) throw new Error('Primero hay que correr "Configurar herramienta" desde el menú Asignación.');
  var cfg = {};
  h.getDataRange().getValues().slice(1).forEach(function (f) { if (f[0]) cfg[String(f[0]).trim()] = f[1]; });
  return cfg;
}

function escribirConfig_(ss, clave, valor, descripcion, valorInicial) {
  var h = hoja_(ss, HOJAS_.CONFIG);
  var vals = h.getRange(1, 1, Math.max(h.getLastRow(), 1), 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === clave) {
      if (valor !== null && valor !== undefined) h.getRange(i + 1, 2).setValue(valor);
      if (descripcion) h.getRange(i + 1, 3).setValue(descripcion);
      return;
    }
  }
  h.appendRow([clave, valor !== null && valor !== undefined ? valor : (valorInicial === undefined ? '' : valorInicial), descripcion || '']);
}

function leerPersonalCompleto_(ss) {
  var h = ss.getSheetByName(HOJAS_.PERSONAL);
  if (!h || h.getLastRow() < 2) return [];
  return h.getRange(2, 1, h.getLastRow() - 1, 2).getValues()
    .filter(function (f) { return String(f[0]).trim(); })
    .map(function (f) { return { nombre: String(f[0]).trim(), activo: f[1] === true }; });
}

function leerPersonal_(ss) {
  var nombres = leerPersonalCompleto_(ss).filter(function (p) { return p.activo; }).map(function (p) { return p.nombre; });
  if (!nombres.length) throw new Error('Marca en el panel quién trabaja hoy.');
  return nombres;
}

function lista_(texto) {
  return String(texto == null ? '' : texto).split(',').map(function (s) { return s.trim(); }).filter(String);
}

/** true si el nombre de hoja (ej. "1-DIC" o "01-DIC") corresponde a la fecha. */
function mismaFecha_(nombreHoja, fecha) {
  var f = fechaDeHoja_(nombreHoja, fecha);
  return !!f && f.getTime() === fecha.getTime();
}

function hoy_() {
  var d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function fechaObjetivo_(iso) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : hoy_();
}

function ultimaCorrida_(ss) {
  var h = ss.getSheetByName(HOJAS_.BITACORA);
  if (!h || h.getLastRow() < 2) return null;
  var f = h.getRange(h.getLastRow(), 1, 1, 7).getValues()[0];
  return {
    fecha: f[0] instanceof Date ? Utilities.formatDate(f[0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(f[0]),
    usuario: String(f[1]), asignados: f[2], resultado: String(f[6])
  };
}

/* ---------------------------------------------------------------- salida */

function escribirDia_(ss, res) {
  var h = hoja_(ss, HOJAS_.DIA);
  h.clear();
  var enc = ENCABEZADOS_DIA_.concat(ENCABEZADOS_EXTRA_);
  h.getRange(1, 1, 1, enc.length).setValues([enc]);
  formatoEncabezado_(h.getRange(1, 1, 1, ENCABEZADOS_DIA_.length));
  h.getRange(1, ENCABEZADOS_DIA_.length - 1, 1, 2).setBackground('#7f7f7f');
  h.getRange(1, ENCABEZADOS_DIA_.length + 1, 1, ENCABEZADOS_EXTRA_.length)
    .setBackground('#fff2cc').setFontWeight('bold').setFontColor('#000000');
  if (res.asignacion.length) {
    h.getRange(2, 1, res.asignacion.length, enc.length).setValues(res.asignacion)
      .setBackgrounds(coloresPorPanel_(res.asignacion.map(function (f) { return f[ENCABEZADOS_DIA_.length]; }), enc.length));
  }
  h.getRange(1, 1, 1, enc.length).setWrap(true).setVerticalAlignment('middle');
  h.setRowHeight(1, 42);
  h.setFrozenRows(1);
  h.getRange('A:Z').setFontFamily('Calibri').setFontSize(10);
  h.getRange(1, 1).setNote('Asignación para la hoja ' + res.nombreHojaHoy + ' · Copiar columnas A a S y pegar en el archivo de asignaciones. ' +
    'Hojas revisadas para no repetir: ' + res.hojasRevisadas.join(', '));
}

function escribirExcluidos_(ss, res) {
  var h = hoja_(ss, HOJAS_.EXCLUIDOS);
  if (h.getFilter()) h.getFilter().remove();
  h.clear();
  h.getRange(1, 1, 1, 7).setValues([['PANEL', 'ID LOTE', 'LOTE', 'CLIENTE', 'PLAN DE VENTA', 'MOTIVO', 'COMISIÓN PENDIENTE']]);
  formatoEncabezado_(h.getRange(1, 1, 1, 7));
  h.getRange(1, 7).setNote('COMISIÓN PENDIENTE = columna PENDIENTE de la base del CRM (comisión que falta por pagar del lote).');
  if (res.excluidos.length) {
    h.getRange(2, 1, res.excluidos.length, 7).setValues(res.excluidos);
    h.getRange(2, 7, res.excluidos.length, 1).setNumberFormat('$#,##0.00');
  }
  h.setFrozenRows(1);
  h.getRange(1, 1, Math.max(res.excluidos.length + 1, 2), 7).createFilter();
}

function escribirResumen_(ss, res) {
  var h = hoja_(ss, HOJAS_.RESUMEN);
  h.getPivotTables().forEach(function (p) { p.remove(); });
  h.clear();
  if (!res.asignacion.length) return;
  var dia = ss.getSheetByName(HOJAS_.DIA);
  var origen = dia.getRange(1, 1, res.asignacion.length + 1, ENCABEZADOS_DIA_.length + ENCABEZADOS_EXTRA_.length);
  h.getRange('A1').setValue('Resumen de la asignación · ' + res.nombreHojaHoy).setFontWeight('bold');
  var pt = h.getRange('A3').createPivotTable(origen);
  pt.addRowGroup(18);
  pt.addColumnGroup(20);
  pt.addColumnGroup(21);
  pt.addPivotValue(5, SpreadsheetApp.PivotTableSummarizeFunction.COUNTA).setDisplayName('Lotes');
}

/* ------------------------------------------------ huellas (hoja oculta HUELLAS) */

var ENCABEZADOS_HUELLAS_ = ['HOJA', 'TIPO', 'ID LOTE', 'HUELLA', 'FECHA REGISTRO'];

/** Lee la hoja HUELLAS: { '02-DIC': { T: { id: huella }, C: { … } } }. */
function leerHuellas_(ss) {
  var h = ss.getSheetByName(HOJAS_.HUELLAS), salida = {};
  if (!h || h.getLastRow() < 2) return salida;
  h.getRange(2, 1, h.getLastRow() - 1, 4).getValues().forEach(function (f) {
    var hoja = f[0] instanceof Date ? nombreHojaDia_(f[0]) : norm_(f[0]), tipo = norm_(f[1]).charAt(0), id = idLote_(f[2]);
    if (!hoja || (tipo !== 'T' && tipo !== 'C') || id === null) return;
    var porHoja = salida[hoja] = salida[hoja] || { T: {}, C: {} };
    porHoja[tipo][id] = String(f[3]);
  });
  return salida;
}

/**
 * Guarda las huellas de los lotes asignados para la hoja "nombreDia". Si ya había filas de esa hoja
 * (se generó dos veces el mismo día) se reemplazan. Borra filas con más de DIAS_CONSERVAR_HUELLAS_ días.
 */
function guardarHuellas_(ss, nombreDia, huellasHoy, fechaRegistro) {
  var h = ss.getSheetByName(HOJAS_.HUELLAS);
  if (!h) {
    h = ss.insertSheet(HOJAS_.HUELLAS);
    h.getRange(1, 1, 1, ENCABEZADOS_HUELLAS_.length).setValues([ENCABEZADOS_HUELLAS_]);
    formatoEncabezado_(h.getRange(1, 1, 1, ENCABEZADOS_HUELLAS_.length));
    h.setFrozenRows(1);
    h.hideSheet();
  }
  var limite = new Date(hoy_().getTime() - DIAS_CONSERVAR_HUELLAS_ * 86400000);
  var dia = norm_(nombreDia);
  var viejas = h.getLastRow() > 1 ? h.getRange(2, 1, h.getLastRow() - 1, 5).getValues() : [];
  var quedan = viejas.filter(function (f) {
    if (norm_(f[0]) === dia) return false;
    return !(f[4] instanceof Date) || f[4] >= limite;
  });
  var registro = fechaRegistro || new Date();
  ['T', 'C'].forEach(function (tipo) {
    Object.keys((huellasHoy || {})[tipo] || {}).forEach(function (id) {
      quedan.push([dia, tipo === 'T' ? 'TERRENOS' : 'CASAS', Number(id), huellasHoy[tipo][id], registro]);
    });
  });
  if (viejas.length) h.getRange(2, 1, viejas.length, 5).clearContent();
  if (quedan.length + 1 > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), quedan.length + 1 - h.getMaxRows());
  if (quedan.length) {
    h.getRange(2, 1, quedan.length, 5).setNumberFormats(quedan.map(function () { return ['@', '@', '0', '@', 'dd/MM/yyyy'] }))
      .setValues(quedan);
  }
  return quedan.length;
}

function bitacora_(ss, fila) {
  var h = ss.getSheetByName(HOJAS_.BITACORA);
  if (h) h.appendRow(fila);
}

function hoja_(ss, nombre) {
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function formatoEncabezado_(rango) {
  rango.setBackground('#002060').setFontColor('#ffffff').setFontWeight('bold').setFontFamily('Calibri').setFontSize(10);
}



