/**
 * Generador de corridas y OC.
 * 1. En la pestaña Validación se selecciona un registro → Upgrade → Generar corrida del registro seleccionado.
 * 2. El panel muestra la validación del registro (niveles 1 y 2), recibe los estados de cuenta de Neodata
 *    (nivel 3, se guardan en la carpeta del caso) y pide lo que no está en el Kardex.
 * 3. Se copia el simulador y se capturan los datos y el plan de MSI: el del estado de cuenta (lo que le falta
 *    al cliente + los meses nuevos) o, sin estado de cuenta, uno sugerido. El analista lo revisa y ajusta.
 * 4. En la pestaña Generadas se selecciona la corrida → Upgrade → Generar OC de la corrida seleccionada.
 * Las plantillas (simulador y machote) nunca se modifican: siempre se trabaja sobre copias.
 */

var SIMULADOR_DEFAULT_ID = '11qMHAqEyKZ_sUyhLVjBA0o1ted3lJvYNZhXgIVc7x7E';
var MACHOTE_OC_DEFAULT_ID = '1qEyP-7jVhDOKv_m0gBRx2pD1_bstFYjFsZUSwjHDOpc';
var HOJA_GENERADAS = 'Generadas';
var CARPETA_DEFAULT = 'Corridas Upgrade';
var ENCABEZADO_GENERADAS = ['Fecha', 'Generó', 'Fila Kardex', 'Lote origen', 'Lote destino', 'Cliente',
  'Validación', 'Plan MSI', 'Corrida', 'OC', 'No. OC', 'ID corrida', 'ID OC'];
var COL_GEN = {};
/** Versión del lector de corridas del sistema: súbela cuando cambie CorridaOrigen.gs. */
var VERSION_LECTOR_CORRIDA = 3;
ENCABEZADO_GENERADAS.forEach(function (n, i) { COL_GEN[n] = i + 1; });

/* ------------------------------------ Panel ------------------------------------ */

function abrirPanelCorrida() {
  var ui = SpreadsheetApp.getUi();
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (hoja.getName() !== HOJA_REPORTE) {
    ui.alert('Selecciona el registro en la pestaña "' + HOJA_REPORTE + '" (si no existe, corre primero Upgrade → Validar Kardex).');
    return;
  }
  var fila = hoja.getActiveRange().getRow();
  var filaKardex = fila >= 2 ? Number(hoja.getRange(fila, 1).getValue()) : 0;
  if (!filaKardex) { ui.alert('Selecciona el renglón de un registro (no el encabezado).'); return; }
  var t = HtmlService.createTemplateFromFile('Panel');
  t.filaKardex = filaKardex;
  ui.showSidebar(t.evaluate().setTitle('Corrida · fila ' + filaKardex + ' del Kardex'));
}

/**
 * Datos que muestra el panel (se llama desde Panel.html).
 * reubicacion: true/false si el analista lo eligió en el panel; null = lo que sugiere el Kardex (esReubicacion_).
 */
function datosPanel(filaKardex, reubicacion) {
  var p = prepararRegistro_(filaKardex, reubicacion);
  var n = p.numeros, f = p.fila, co = p.docs.corridaOrigen;
  var listas = p.listas;
  var delResumen = valoresDesdeResumen(p.docs.resumen, listas) || {};
  var enganche = engancheParaSimulador(p.docs.corridaOrigen);
  enganche = enganche && enganche.valor !== null ? enganche.valor : null;
  var codigo = codigoDesarrollo_(f.desarrolloDestino, f.loteDestino);
  var apartado = fechaApartadoSugerida_(co, p.docs.neo);
  return {
    filaKardex: filaKardex,
    cliente: texto_(f.cliente),
    loteOrigen: texto_(f.loteOrigen),
    loteDestino: texto_(f.loteDestino),
    validacion: resumenValidacion_(p.v),
    faltan: n.faltan,
    documentos: {
      carpeta: p.docs.carpeta ? p.docs.carpeta.getUrl() : '',
      archivos: p.docs.archivos,
      validacion: resumenNeodata_UI_(p.vNeo),
      exigidos: !!p.cfg.parametros.EXIGIR_ESTADO_CUENTA,
      aditivas: resumenLista_UI_(VALIDACIONES_ADITIVAS, p.vAdi),
      aditivasExigido: !!p.cfg.parametros.EXIGIR_RESUMEN_ADITIVAS,
      delResumen: valoresDesdeResumen(p.docs.resumen, listas) ? true : false,
      corridaOrigen: resumenLista_UI_(VALIDACIONES_CORRIDA_ORIGEN, p.vCo),
      corridaOrigenExigida: !!p.cfg.parametros.EXIGIR_CORRIDA_ORIGEN,
      deCorridaOrigen: enganche ? true : false
    },
    kardex: [
      ['Superficie lote destino', formatoNumero_(n.supLote) + ' m²'],
      ['$m² lote destino', '$' + formatoNumero_(n.m2Lote)],
      ['Plazo', n.plazoOrigen !== null && n.msiCubiertos !== null ?
        n.plazoOrigen + ' − ' + n.msiCubiertos + ' = ' + (n.plazoOrigen - n.msiCubiertos) + ' meses' : (n.plazo || '—') + ' meses'],
      [p.reubicacion.activo ? 'Aportado casa (enganche de la reubicación)' : 'Total aportado (enganche)', '$' + formatoNumero_(n.aportado)],
      ['MSI destino', n.mesesMSI === null ? '—' : String(n.mesesMSI)],
      ['Primera mensualidad', formatoFecha_(n.primeraMensualidad)],
      ['Modelo en el Kardex', texto_(f.modeloDestino) || '—']
    ],
    listas: {
      desarrollos: listas.desarrollos,
      modelos: listas.modelos.map(function (m) { return m.nombre; }),
      costoM2Casa: OPCIONES_CORRIDA.costoM2Casa,
      tramitologia: OPCIONES_CORRIDA.tramitologia,
      utilidad: OPCIONES_CORRIDA.utilidad,
      engancheOrigen: OPCIONES_CORRIDA.engancheOrigen
    },
    sugeridos: {
      codigoDesarrollo: codigo,
      desarrollo: desarrolloGuardado_(codigo) || DESARROLLOS_CONOCIDOS[codigo] || '',
      modelo: delResumen.modelo || buscarModelo_(f.modeloDestino, listas.modelos.map(function (m) { return m.nombre; })),
      cluster: clusterDe_(f.clusterDestino, f.loteDestino),
      lote: numeroLote_(f.loteDestino),
      costoM2Casa: delResumen.costoM2Casa === undefined ? null : delResumen.costoM2Casa,
      tramitologia: delResumen.tramitologia === undefined ? null : delResumen.tramitologia,
      utilidad: delResumen.utilidad === undefined ? null : delResumen.utilidad,
      cimentacion: delResumen.cimentacion === undefined ? null : delResumen.cimentacion,
      barda: delResumen.barda === undefined ? null : delResumen.barda,
      terrenoExcedente: delResumen.terrenoExcedente === undefined ? null : delResumen.terrenoExcedente,
      techumbre: delResumen.techumbre === undefined ? null : delResumen.techumbre,
      engancheOrigen: enganche,
      tipoCorrida: co ? (co.crediflex ? 'crediflex' : 'normal') : '',
      fechaApartado: apartado ? apartado.fecha : '',
      fechaApartadoOrigen: apartado ? apartado.origen : ''
    },
    vigenciasObra: leerVigenciasObra_(),
    tasaOrigen: co && co.tasaAnual ? Math.round(co.tasaAnual * 100000) / 1000 : null,
    // Casa Península (el tipo de caso se elige a mano en el panel): datos del Kardex sin reglas de reubicación
    peninsula: (function () {
      var n0 = numerosRegistro_(f, false);
      return {
        tipos: TIPOS_PENINSULA,
        aportado: n0.aportado,
        plazoRestante: n0.plazoOrigen !== null && n0.msiCubiertos !== null ? n0.plazoOrigen - n0.msiCubiertos : n0.plazo,
        plazo: n0.plazo !== null ? n0.plazo : (n0.plazoOrigen !== null && n0.msiCubiertos !== null ? n0.plazoOrigen - n0.msiCubiertos : null),
        primeraMensualidad: n0.primeraMensualidad ? fechaIso_(n0.primeraMensualidad) : '',
        tasa: co && co.tasaAnual ? Math.round(co.tasaAnual * 100000) / 1000 : null,
        mesesMSI: PEN_MSI_OMISION
      };
    })(),
    reubicacion: {
      activo: p.reubicacion.activo,
      detectado: p.reubicacion.detectado,
      motivo: p.reubicacion.motivo,
      // Condiciones de la compra original: la tasa de la corrida del sistema del lote origen
      tasa: co && co.tasaAnual ? Math.round(co.tasaAnual * 100000) / 1000 : null,
      plazo: n.plazoOrigen !== null && n.msiCubiertos !== null ? n.plazoOrigen - n.msiCubiertos : n.plazo,
      primeraMensualidad: n.primeraMensualidad ? fechaIso_(n.primeraMensualidad) : '',
      // Última mensualidad del plan original: el plazo se ajusta para terminar en la misma fecha
      finOriginal: co && co.primerMensualidad && co.plazo ? fechaIso_(sumarMeses_(new Date(co.primerMensualidad + 'T12:00:00'), co.plazo - 1)) : ''
    }
  };
}

/** Genera la corrida (se llama desde Panel.html). */
function generarCorrida(filaKardex, form) {
  if (TIPOS_PENINSULA[form.tipoCaso]) return generarCorridaPeninsula_(filaKardex, form);
  var reubicacion = form.reubicacion === true || form.reubicacion === 'true';
  var p = prepararRegistro_(filaKardex, reubicacion);
  if (p.v.estado === NIVEL.ERROR) {
    throw new Error('El registro tiene errores de validación. Corrígelos en el Kardex, vuelve a validar y genera de nuevo.');
  }
  if (p.vNeo.estado === NIVEL.ERROR) {
    throw new Error('El Kardex no cuadra con los estados de cuenta (o faltan). Revisa la sección Documentos del panel.');
  }
  if (p.vAdi.estado === NIVEL.ERROR) {
    throw new Error('El resumen de aditivas falta o no corresponde al registro. Revisa la sección Documentos del panel.');
  }
  if (p.vCo.estado === NIVEL.ERROR) {
    throw new Error('La corrida del sistema del lote origen falta o no cuadra con el registro. Revisa la sección Documentos del panel.');
  }
  if (p.numeros.faltan.length) throw new Error('Faltan datos en el Kardex: ' + p.numeros.faltan.join(', '));
  var listas = p.listas;
  var modelo = listas.modelos.filter(function (m) { return m.nombre === form.modelo; })[0];
  if (!modelo) throw new Error('Elige el modelo de la lista del simulador.');
  if (listas.desarrollos.indexOf(form.desarrollo) < 0) throw new Error('Elige el desarrollo de la lista del simulador.');
  var lote = Number(form.lote);
  if (!String(form.cluster || '').trim() || !lote) throw new Error('Falta el clúster o el número de lote.');

  var n = p.numeros;
  var condiciones = reubicacion ? condicionesReubicacion_(form) : null;
  var r = {
    desarrollo: form.desarrollo, modelo: modelo.nombre, supCasa: modelo.superficie,
    cluster: String(form.cluster).trim().toUpperCase(), lote: lote,
    plazoOrigen: n.plazoOrigen, msiCubiertos: n.msiCubiertos,
    plazo: n.plazoOrigen !== null && n.msiCubiertos !== null ? n.plazoOrigen - n.msiCubiertos : n.plazo,
    costoM2Casa: Number(form.costoM2Casa), tramitologia: Number(form.tramitologia), utilidad: Number(form.utilidad),
    engancheOrigen: Number(form.engancheOrigen),
    supLote: n.supLote, m2Lote: n.m2Lote, aportado: n.aportado, primeraMensualidad: n.primeraMensualidad,
    cimentacion: montoPanel_(form.cimentacion, 'Cimentación'),
    barda: montoPanel_(form.barda, 'Barda perimetral'),
    terrenoExcedente: montoPanel_(form.terrenoExcedente, 'Terreno excedente'),
    techumbre: montoPanel_(form.techumbre, 'Techumbre')
  };
  if (condiciones) {
    r.reubicacion = true;
    r.plazo = condiciones.plazo;
    r.primeraMensualidad = condiciones.primeraMensualidad;
    r.tasaAnual = condiciones.tasaAnual;
  }
  // Tipo de corrida: solo la CrediFlex lleva inicio y entrega de obra (% según la fecha de apartado)
  var crediflex = !condiciones && form.tipoCorrida === 'crediflex';
  if (!condiciones && form.tipoCorrida !== 'crediflex' && form.tipoCorrida !== 'normal') throw new Error('Elige el tipo de corrida: normal o CrediFlex.');
  r.pctObra = null;
  r.corridaNormal = !condiciones && !crediflex;
  if (crediflex) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(form.fechaApartado || ''));
    if (!m) throw new Error('Captura la fecha de apartado de la compra original: define los % de inicio y entrega de obra.');
    r.vigenciasObra = leerVigenciasObra_();
    r.pctObra = porcentajesObra(m[0], r.vigenciasObra);
  }
  // Fuera de la reubicación, la tasa también es la de la corrida del sistema del lote origen
  var co = p.docs.corridaOrigen;
  if (!condiciones && co && co.tasaAnual > 0 && co.tasaAnual < 1) r.tasaAnual = co.tasaAnual;
  var calculo = calcularCorrida(r);
  // Con resumen de aditivas: el precio de construcción + aditivas de la corrida (I4) debe ser el total del resumen
  if (p.docs.resumen && p.docs.resumen.totalGeneral !== null && Math.abs(calculo.I4 - p.docs.resumen.totalGeneral) > 1) {
    throw new Error('Con estos datos la construcción + aditivas da $' + formatoNumero_(calculo.I4) + ' y el resumen de aditivas dice $' +
      formatoNumero_(p.docs.resumen.totalGeneral) + '. Revisa modelo, costo m², tramitología, utilidad y aditivas.');
  }
  var plan = reubicacion ? planReubicacion(calculo, n.mesesMSI, r.plazo, r.tasaAnual) :
    planDesdeEstadoCuenta(calculo, p.docs.neo, n.mesesMSI, n.primeraMensualidad, r.pctObra) || sugerirPlan(calculo, n.mesesMSI, r.pctObra);

  var carpeta = carpetaCaso_(p.cfg, p.fila, true);
  var nombre = 'CORRIDA_' + normalizarLote_(p.fila.loteDestino) + '_' + fechaArchivo_(new Date());
  var archivo = DriveApp.getFileById(p.cfg.simuladorId).makeCopy(nombre, carpeta);
  var libro = SpreadsheetApp.openById(archivo.getId());
  var hoja = libro.getSheetByName(HOJA_SIMULADOR);
  if (!hoja) throw new Error('La plantilla del simulador no tiene la pestaña "' + HOJA_SIMULADOR + '".');

  limpiarPagosCapital_(hoja);
  // Las fórmulas se escriben con comas; si la hoja usa punto y coma (configuración regional con coma decimal) se convierten
  var sep = separadorFormulas_(hoja);
  capturaCorrida(r, plan).forEach(function (x) {
    var celda = hoja.getRange(x[0]);
    if (typeof x[1] === 'string' && x[1].charAt(0) === '=') celda.setFormula(formulaConSeparador_(x[1], sep));
    else celda.setValue(x[1]);
  });
  if (r.techumbre) agregarTechumbre_(hoja);
  if (r.pctObra) hoja.getRange('P22').setNumberFormat('dd/mm/yyyy');
  var oculta = libro.getSheetByName(HOJA_SIMULADOR_OCULTA);
  if (oculta) oculta.hideSheet();
  libro.setActiveSheet(hoja);
  SpreadsheetApp.flush();

  // Lo que calcula la hoja (es lo oficial) y la comparación con el cálculo del script
  var enHoja = {};
  ['O17', 'O18', 'O20', 'O21', 'O22', 'M24', 'I9'].forEach(function (c) { enHoja[c] = hoja.getRange(c).getValue(); });
  var revision = reubicacion ? [] : ['O17', 'O18'].concat(crediflex ? ['O20', 'O21', 'O22'] : []).map(function (c) {
    var texto = c === 'O22' ? 'Montos de inicio y entrega de obra (E25/E26) = los de la tabla de vigencias por fecha de apartado (P20/P21)' :
      plan.revision[c].texto;
    return { celda: c, texto: texto, ok: enHoja[c] === true };
  });
  var avisoCalculo = Math.abs(Number(enHoja.I9) - calculo.I9) > 1 ?
    'El saldo consolidado de la hoja (' + formatoNumero_(Number(enHoja.I9)) + ') no coincide con el del script (' +
    formatoNumero_(calculo.I9) + '): revisa la plantilla.' : '';
  var engancheCorrida = engancheParaSimulador(p.docs.corridaOrigen);
  if (reubicacion && co && co.tasaAnual && Math.abs(co.tasaAnual - r.tasaAnual) > 1e-9) {
    avisoCalculo += (avisoCalculo ? ' ' : '') + 'Se usó una tasa de ' + Math.round(r.tasaAnual * 100000) / 1000 +
      '%, distinta a la de la corrida del sistema (' + Math.round(co.tasaAnual * 100000) / 1000 + '%).';
  }
  if (!reubicacion && engancheCorrida && engancheCorrida.valor !== null && Math.abs(engancheCorrida.valor - r.engancheOrigen) > 1e-9) {
    avisoCalculo += (avisoCalculo ? ' ' : '') + 'Se usó ' + Math.round(r.engancheOrigen * 1000) / 10 +
      '% de enganche origen, distinto al de la corrida del sistema (' + Math.round(engancheCorrida.valor * 1000) / 10 + '%).';
  }
  if (!reubicacion && !r.tasaAnual) {
    avisoCalculo += (avisoCalculo ? ' ' : '') + 'Sin tasa en la corrida del sistema: la tomó la plantilla según el % de enganche (' +
      Math.round(Number(hoja.getRange('I26').getValue()) * 1000) / 10 + '%).';
  }

  guardarDesarrollo_(codigoDesarrollo_(p.fila.desarrolloDestino, p.fila.loteDestino), form.desarrollo);
  var planTexto = plan.tramos.map(function (t) { return t.meses + ' × $' + formatoNumero_(t.monto); }).join(' + ') +
    (reubicacion ? (plan.tramos.length ? ' + ' : '') + plan.mesesConInteres + ' × $' + formatoNumero_(plan.mensualidad) +
      ' con interés al ' + Math.round(r.tasaAnual * 100000) / 1000 + '%' : '') +
    (plan.pagosCapital.length ? ' · abonos a capital: ' + plan.pagosCapital.map(function (x) {
      return 'mes ' + x.mes + ' $' + formatoNumero_(x.monto);
    }).join(', ') : '') + ' (' + plan.origen + (plan.ajuste ? '; se subió el ' + plan.ajuste : '') + ')' + (reubicacion ? '' : crediflex ? ' · CrediFlex' : ' · corrida normal');
  registrarGenerada_(filaKardex, p, planTexto, libro.getUrl(), archivo.getId());

  return {
    url: libro.getUrl(), nombre: nombre, carpeta: carpeta.getUrl(), plan: planTexto, origenPlan: plan.origen,
    mensualidadBase: formatoNumero_(Number(enHoja.M24)), revision: revision, avisoCalculo: avisoCalculo,
    reubicacion: reubicacion,
    obra: !r.pctObra ? (reubicacion ? '' : 'Corrida normal: sin inicio ni entrega de obra') :
      'CrediFlex · apartado ' + formatoFecha_(new Date(r.pctObra.fechaApartado + 'T12:00:00')) + ': inicio de obra ' +
      Math.round(r.pctObra.inicio * 1e6) / 1e4 + '% y entrega ' + Math.round(r.pctObra.entrega * 1e6) / 1e4 + '% del saldo consolidado'
  };
}

/**
 * Fecha de apartado de la compra original: normalmente 2 meses antes de la primera mensualidad (Valeria, dic-2026).
 * Se toma de la corrida del sistema y, si no, del estado de cuenta. En el panel se puede corregir.
 */
function fechaApartadoSugerida_(co, neo) {
  if (co && co.primerMensualidad) {
    return { fecha: fechaIso_(sumarMeses_(new Date(co.primerMensualidad + 'T12:00:00'), -2)), origen: 'corrida del sistema' };
  }
  if (neo && !neo.error && neo.primeraMensualidadPlan) {
    return { fecha: fechaIso_(sumarMeses_(neo.primeraMensualidadPlan, -2)), origen: 'estado de cuenta' };
  }
  return null;
}

/* ------------------------------ Casa Península ------------------------------ */

/** ID de la plantilla Península según el tipo de caso (hoja Config). */
function plantillaPeninsulaId_(cfg, tipo) {
  var id = tipo === 'pen-pen' ? cfg.simuladorPenPenId : cfg.simuladorPenOtrosId;
  if (!id) throw new Error('Falta en la hoja Config el "ID o enlace del simulador ' +
    (tipo === 'pen-pen' ? 'Península → Península' : 'Península → otros desarrollos') + '".');
  return id;
}

/**
 * Pestaña de corrida de un libro Península: la VISIBLE que tiene "Total consolidado" en G9 ("Corrida Nueva" en la de
 * otros desarrollos, "CMMPYUC-LAMH-058" en la de Península → Península). Las pestañas ocultas las ocultó Valeria a
 * propósito (otros cálculos): no se usan ni se tocan.
 */
function hojaPeninsula_(libro) {
  var hojas = libro.getSheets().filter(function (h) {
    return !h.isSheetHidden() && esHojaPeninsula_(h.getRange('G9').getValue());
  });
  return hojas[0] || null;
}

/** Modelos (K15:L32) y desarrollos (K47:K77) de la plantilla Península (se llama desde Panel.html al elegir el tipo). */
function listasPeninsula(tipo) {
  if (!TIPOS_PENINSULA[tipo]) throw new Error('Tipo de caso desconocido: ' + tipo);
  var hoja = hojaPeninsula_(SpreadsheetApp.openById(plantillaPeninsulaId_(leerConfig_(), tipo)));
  if (!hoja) throw new Error('La plantilla ' + TIPOS_PENINSULA[tipo] + ' no tiene una pestaña de corrida ("Total consolidado" en G9).');
  var modelos = hoja.getRange('K15:L32').getValues()
    .filter(function (x) { return String(x[0]).trim() !== '' && typeof x[1] === 'number' && x[1] > 1; })
    .map(function (x) { return { nombre: String(x[0]).trim(), superficie: x[1] }; });
  var desarrollos = hoja.getRange('K47:K77').getValues()
    .map(function (x) { return String(x[0]).trim(); }).filter(function (x) { return x !== ''; });
  return { modelos: modelos, desarrollos: desarrollos };
}

/** Número del panel: obligatorio y > 0 (entero si se pide). */
function numeroPanel_(v, nombre, entero) {
  var x = vacio_(v) ? null : leerNumero_(String(v));
  var n = x && !isNaN(x.valor) ? x.valor : NaN;
  if (!(n > 0) || (entero && Math.round(n) !== n)) throw new Error(nombre + ': captura ' + (entero ? 'un número entero' : 'un número') + ' mayor que 0.');
  return n;
}

/** Corrida de casa Península (Península → Península o → otros desarrollos). */
function generarCorridaPeninsula_(filaKardex, form) {
  var tipo = form.tipoCaso;
  var p = prepararRegistro_(filaKardex, false);
  if (p.v.estado === NIVEL.ERROR) {
    throw new Error('El registro tiene errores de validación. Corrígelos en el Kardex, vuelve a validar y genera de nuevo.');
  }
  if (p.vNeo.estado === NIVEL.ERROR) {
    throw new Error('El Kardex no cuadra con los estados de cuenta (o faltan). Revisa la sección Documentos del panel.');
  }
  var n = p.numeros;
  if (n.supLote === null || n.m2Lote === null) throw new Error('Faltan en el Kardex la superficie o el $m² del lote destino.');
  if (vacio_(form.desarrollo) || vacio_(form.modelo)) throw new Error('Elige el desarrollo y el modelo.');
  if (!String(form.cluster || '').trim() || !Number(form.lote)) throw new Error('Falta el clúster o el número de lote.');
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(form.primeraMensualidad || ''));
  if (!m) throw new Error('Captura la fecha de la primera mensualidad.');
  var r = {
    tipo: tipo, desarrollo: String(form.desarrollo), modelo: String(form.modelo),
    cluster: String(form.cluster).trim().toUpperCase(), lote: Number(form.lote), supLote: n.supLote, m2Lote: n.m2Lote,
    plazo: numeroPanel_(form.plazo, 'Plazo (meses)', true),
    mesesMSI: numeroPanel_(form.mesesMSI, 'MSI', true),
    aportado: numeroPanel_(form.aportado, 'Enganche (total aportado)'),
    primeraMensualidad: new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12)
  };
  if (r.mesesMSI > r.plazo) throw new Error('Los MSI (' + r.mesesMSI + ') no pueden ser más que el plazo (' + r.plazo + ').');
  if (!vacio_(form.tasa)) {
    var t = leerNumero_(String(form.tasa).replace('%', ''));
    r.tasaAnual = t && !isNaN(t.valor) ? (t.valor >= 1 ? t.valor / 100 : t.valor) : NaN;
    if (!(r.tasaAnual > 0 && r.tasaAnual < 1)) throw new Error('Tasa anual inválida: "' + form.tasa + '" (ej. 13.3).');
  }
  if (tipo === 'pen-pen') {
    r.supCasa = numeroPanel_(form.supCasa, 'Superficie de la casa (m²)');
    r.precioM2Casa = numeroPanel_(form.precioM2Casa, 'Precio m² de la casa (compra original)');
  } else {
    r.techumbre = montoPanel_(form.techumbre, 'Techumbre');
    r.cimentacion = montoPanel_(form.cimentacion, 'Cimentación');
    r.barda = montoPanel_(form.barda, 'Barda perimetral');
    r.terrenoExcedente = montoPanel_(form.terrenoExcedente, 'Terreno excedente');
    var a = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(form.fechaApartado || ''));
    if (!a) throw new Error('Captura la fecha de apartado de la compra original: define los % de inicio y entrega de obra.');
    r.vigenciasObra = leerVigenciasObra_();
    r.pctObra = porcentajesObra(a[0], r.vigenciasObra);
  }

  var carpeta = carpetaCaso_(p.cfg, p.fila, true);
  var nombre = 'CORRIDA_' + normalizarLote_(p.fila.loteDestino) + '_' + fechaArchivo_(new Date());
  var archivo = DriveApp.getFileById(plantillaPeninsulaId_(p.cfg, tipo)).makeCopy(nombre, carpeta);
  var libro = SpreadsheetApp.openById(archivo.getId());
  var hoja = hojaPeninsula_(libro);
  if (!hoja) throw new Error('La plantilla ' + TIPOS_PENINSULA[tipo] + ' no tiene una pestaña de corrida ("Total consolidado" en G9).');
  // Se llena la pestaña visible; las ocultas de la plantilla se quedan como están
  libro.setActiveSheet(hoja);
  if (tipo === 'pen-pen') hoja.setName(normalizarLote_(p.fila.loteDestino));

  var sep = separadorFormulas_(hoja);
  capturaPeninsula(r).forEach(function (x) {
    var celda = hoja.getRange(x[0]);
    if (typeof x[1] === 'string' && x[1].charAt(0) === '=') celda.setFormula(formulaConSeparador_(x[1], sep));
    else celda.setValue(x[1]);
  });
  // Tabla de amortización del tamaño del plazo (la de la plantilla es la del ejemplo)
  var faltanFilas = PEN_FILA_TABLA + PEN_MAX_FILAS - 1 - hoja.getMaxRows();
  if (faltanFilas > 0) hoja.insertRowsAfter(hoja.getMaxRows(), faltanFilas);
  hoja.getRange(PEN_FILA_TABLA, 1, PEN_MAX_FILAS, 8).clearContent();
  // Fórmulas en A:C y E:H; el número de mensualidad (D) es valor
  var tabla = tablaPeninsula(r.plazo).map(function (fila) {
    return fila.map(function (x) { return typeof x === 'string' ? formulaConSeparador_(x, sep) : x; });
  });
  hoja.getRange(PEN_FILA_TABLA, 1, r.plazo, 3).setFormulas(tabla.map(function (f) { return f.slice(0, 3); }));
  hoja.getRange(PEN_FILA_TABLA, 4, r.plazo, 1).setValues(tabla.map(function (f) { return [f[3]]; }));
  hoja.getRange(PEN_FILA_TABLA, 5, r.plazo, 4).setFormulas(tabla.map(function (f) { return f.slice(4); }));
  hoja.getRange(PEN_FILA_TABLA, 3, r.plazo, 1).setNumberFormat('dd/mm/yyyy');
  if (r.pctObra) hoja.getRange('H18').setNumberFormat('dd/mm/yyyy');
  SpreadsheetApp.flush();

  var enHoja = {};
  ['H4', 'H9', 'H13', 'H16', 'D20', 'D21', 'F20', 'F21', 'I20', 'I21'].forEach(function (c) { enHoja[c] = hoja.getRange(c).getValue(); });
  var revision = tipo === 'pen-otros' ? [
    { celda: 'I20', texto: 'Pagado al inicio de obra (mes ' + Math.max(0, r.mesesMSI - 12) + ') ≥ monto de inicio (D20)', ok: enHoja.I20 === true },
    { celda: 'I21', texto: 'Pagado a la entrega (mes ' + r.mesesMSI + ') ≥ monto de entrega (D21)', ok: enHoja.I21 === true }
  ] : [];
  var avisoCalculo = '';
  if (tipo === 'pen-otros' && p.docs.resumen && p.docs.resumen.totalGeneral !== null &&
      Math.abs(Number(enHoja.H4) - p.docs.resumen.totalGeneral) > 1) {
    avisoCalculo = 'La construcción + aditivas de la corrida (H4: $' + formatoNumero_(Number(enHoja.H4)) +
      ') no es el total del resumen de aditivas ($' + formatoNumero_(p.docs.resumen.totalGeneral) + '): revisa modelo y aditivas.';
  }
  var planTexto = TIPOS_PENINSULA[tipo] + ': ' + r.mesesMSI + ' MSI + ' + (r.plazo - r.mesesMSI) + ' con interés' +
    (r.tasaAnual ? ' al ' + Math.round(r.tasaAnual * 100000) / 1000 + '%' : '') +
    ' · mensualidad $' + formatoNumero_(Number(enHoja.H16)) + ' · enganche $' + formatoNumero_(r.aportado);
  registrarGenerada_(filaKardex, p, planTexto, libro.getUrl(), archivo.getId());

  return {
    url: libro.getUrl(), nombre: nombre, carpeta: carpeta.getUrl(), plan: planTexto, peninsula: true, tipo: tipo,
    tipoTexto: TIPOS_PENINSULA[tipo], revision: revision, avisoCalculo: avisoCalculo,
    saldoConsolidado: formatoNumero_(Number(enHoja.H9)), mensualidad: formatoNumero_(Number(enHoja.H16)),
    obra: !r.pctObra ? 'Sin inicio ni entrega de obra' :
      'Apartado ' + formatoFecha_(new Date(r.pctObra.fechaApartado + 'T12:00:00')) + ': inicio de obra ' +
      Math.round(r.pctObra.inicio * 1e6) / 1e4 + '% ($' + formatoNumero_(Number(enHoja.D20)) + ') y entrega ' +
      Math.round(r.pctObra.entrega * 1e6) / 1e4 + '% ($' + formatoNumero_(Number(enHoja.D21)) + ') del saldo consolidado'
  };
}

/**
 * Plazo, primera mensualidad y tasa que se capturan en el panel para una reubicación.
 * La tasa se acepta como 13.3, "13.3%" o 0.133.
 */
function condicionesReubicacion_(form) {
  var t = leerNumero_(String(form.tasa === undefined ? '' : form.tasa).replace('%', ''));
  var tasa = t && !isNaN(t.valor) ? (t.valor >= 1 ? t.valor / 100 : t.valor) : NaN;
  if (!(tasa > 0 && tasa < 1)) throw new Error('Reubicación: captura la tasa anual de la compra original (por ejemplo 13.3).');
  var plazo = Number(form.plazo);
  if (!(plazo >= 1 && plazo <= 360 && Math.round(plazo) === plazo)) throw new Error('Reubicación: el plazo debe ser un número de meses entre 1 y 360.');
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(form.primeraMensualidad || ''));
  if (!m) throw new Error('Reubicación: captura la fecha de la primera mensualidad.');
  return { tasaAnual: tasa, plazo: plazo, primeraMensualidad: new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) };
}

/**
 * Separador de argumentos de las fórmulas de la hoja: se toma de las fórmulas que ya trae la plantilla
 * (p. ej. I26 =VLOOKUP($G$12;$N$61:$O$64;2;FALSE) en una hoja con coma decimal). Regresa ';' o ','.
 */
function separadorFormulas_(hoja) {
  var formulas = hoja.getRange('A1:Q30').getFormulas();
  for (var i = 0; i < formulas.length; i++) {
    for (var j = 0; j < formulas[i].length; j++) {
      var f = String(formulas[i][j] || '');
      if (!/\(/.test(f)) continue;
      if (f.indexOf(';') >= 0) return ';';
      if (f.indexOf(',') >= 0) return ',';
    }
  }
  return ',';
}

/** Cambia las comas que separan argumentos por el separador de la hoja (las fórmulas del script no llevan textos ni decimales). */
function formulaConSeparador_(f, sep) {
  return sep === ';' ? String(f).replace(/,/g, ';') : f;
}

/** Suma la techumbre (K7) en las fórmulas de la copia que suman las aditivas (O7, P7, Q7, P21, E25, E26). */
function agregarTechumbre_(hoja) {
  var rango = hoja.getRange('A1:Q27');
  var formulas = rango.getFormulas();
  for (var i = 0; i < formulas.length; i++) {
    for (var j = 0; j < formulas[i].length; j++) {
      if (!formulas[i][j]) continue;
      var nueva = formulaConTechumbre_(formulas[i][j]);
      if (nueva !== formulas[i][j]) hoja.getRange(i + 1, j + 1).setFormula(nueva);
    }
  }
}

/* ------------------------------------- OC ------------------------------------- */

function generarOCSeleccionada() {
  var ui = SpreadsheetApp.getUi();
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var fila = hoja.getActiveRange().getRow();
  if (hoja.getName() !== HOJA_GENERADAS || fila < 2) {
    ui.alert('Selecciona la corrida en la pestaña "' + HOJA_GENERADAS + '".');
    return;
  }
  var datos = hoja.getRange(fila, 1, 1, ENCABEZADO_GENERADAS.length).getValues()[0];
  var g = function (n) { return datos[COL_GEN[n] - 1]; };
  var corridaId = String(g('ID corrida'));
  if (!corridaId) { ui.alert('Ese renglón no tiene corrida.'); return; }
  SpreadsheetApp.getActiveSpreadsheet().toast('Revisando la corrida…', 'OC', 20);

  // Bitácora de tiempos: aparece en Extensiones → Apps Script → Ejecuciones, para ver qué paso tarda
  var inicio = Date.now();
  var paso = function (n) { console.log('OC · ' + n + ' · ' + Math.round((Date.now() - inicio) / 1000) + ' s'); };
  paso('inicio');
  var libroCorrida = SpreadsheetApp.openById(corridaId);
  var corrida = libroCorrida.getSheetByName(HOJA_SIMULADOR);
  // Casa Península (Península → Península / → otros desarrollos): otra plantilla, con otro acomodo de celdas
  var peninsula = !corrida;
  if (peninsula) corrida = hojaPeninsula_(libroCorrida);
  if (!corrida) { ui.alert('La corrida no tiene la pestaña "' + HOJA_SIMULADOR + '" ni una pestaña de corrida Península.'); return; }
  paso('corrida abierta');
  // Una sola lectura del bloque A1:Q22 en vez de una por celda (cada lectura de la corrida espera su recálculo)
  var bloque = corrida.getRange('A1:Q22').getValues();
  var v = {};
  if (peninsula) v = valoresOCPeninsula(bloque);
  else ['C2', 'D4', 'E7', 'F7', 'G7', 'Q4', 'K7', 'L7', 'M7', 'N7', 'O6', 'P6', 'I7', 'I9', 'O17', 'O18', 'O20', 'O21', 'O22']
    .forEach(function (c) {
      var m = /^([A-Q])(\d+)$/.exec(c);
      v[c] = bloque[Number(m[2]) - 1][m[1].charCodeAt(0) - 65];
    });
  paso('corrida leída');
  // La reubicación respeta el plan de la compra original: no aplican las validaciones de MSI del Upgrade
  var reubicacion = /reubicaci/i.test(String(g('Plan MSI')));
  // La corrida normal no lleva inicio ni entrega de obra (O20, O21)
  var normal = /corrida normal/i.test(String(g('Plan MSI')));
  // Península → Península: sin validaciones; → otros desarrollos: inicio y entrega de obra (I20, I21)
  var pendientes = (peninsula ? (v.I20 === '' && v.I21 === '' ? [] :
      [['I20', 'Pagado al inicio de obra ≥ monto de inicio (D20)'], ['I21', 'Pagado a la entrega ≥ monto de entrega (D21)']]) :
    reubicacion ? [] : [['O17', 'Tramo 1 ≥ 50% de la mensualidad base'], ['O18', 'Tramo 2 ≥ 75% de la mensualidad base']]
    .concat(normal ? [] : [['O20', 'Monto pagado al inicio de obra'], ['O21', 'Monto pagado a la entrega']])
    // O22 (doble validación de los % de obra) solo existe en las corridas CrediFlex generadas desde dic-2026
    .concat(normal || v.O22 === '' || v.O22 === null ? [] :
      [['O22', 'Los % de inicio/entrega de obra (F25/F26) no son los de la tabla de vigencias para la fecha de apartado (P22)']]))
    .filter(function (x) { return v[x[0]] !== true; });
  if (pendientes.length) {
    ui.alert('La corrida todavía no cumple', 'Ajusta el plan de pagos en la corrida hasta que estas validaciones salgan en VERDADERO:\n\n' +
      pendientes.map(function (x) { return '• ' + x[0] + ': ' + x[1]; }).join('\n'), ui.ButtonSet.OK);
    return;
  }

  var cfg = leerConfig_();
  var machote = SpreadsheetApp.openById(cfg.machoteId);
  var precios = machote.getSheetByName(HOJA_PRECIOS_OC).getRange('A2:A80').getValues()
    .map(function (x) { return x[0]; }).filter(function (x) { return x !== '' && x !== null; });
  paso('machote leído');
  var prototipo = buscarModelo_(v.D4, precios);
  if (!prototipo) {
    var resp = ui.prompt('Prototipo para la OC', 'No encontré "' + v.D4 + '" en ' + HOJA_PRECIOS_OC +
      '. Escribe el prototipo tal como aparece ahí:\n' + precios.join(', '), ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    prototipo = precios.filter(function (x) { return String(x).trim().toUpperCase() === resp.getResponseText().trim().toUpperCase(); })[0];
    if (!prototipo) { ui.alert('Ese prototipo no está en ' + HOJA_PRECIOS_OC + '.'); return; }
  }
  var numeroKardex = texto_(g('No. OC'));
  var respOC = ui.prompt('Número de OC', 'Número de la orden de compra' +
    (numeroKardex ? ' (en el Kardex: ' + numeroKardex + '; deja vacío para usarlo)' : '') + ':', ui.ButtonSet.OK_CANCEL);
  if (respOC.getSelectedButton() !== ui.Button.OK) return;
  var numeroOC = respOC.getResponseText().trim() || numeroKardex;
  paso('número de OC capturado');
  // Lo pesado (copiar el machote y llenarlo) corre en otra ejecución, detrás de la ventana de carga
  mostrarCarga_('Generar OC', 'Copiando el machote y llenando la OC…', 'crearOC', [fila, v, prototipo, numeroOC]);
}

/** Crea la OC (la llama la ventana de carga de generarOCSeleccionada). v: celdas leídas de la corrida. */
function crearOC(fila, v, prototipo, numeroOC) {
  var inicio = Date.now();
  var paso = function (n) { console.log('OC · ' + n + ' · ' + Math.round((Date.now() - inicio) / 1000) + ' s'); };
  var cfg = leerConfig_();
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_GENERADAS);
  var datos = hoja.getRange(fila, 1, 1, ENCABEZADO_GENERADAS.length).getValues()[0];
  var g = function (n) { return datos[COL_GEN[n] - 1]; };
  var corridaId = String(g('ID corrida'));
  var oc = capturaOC(v, { cliente: texto_(g('Cliente')), numeroOC: numeroOC, fecha: new Date(), prototipo: prototipo });
  var carpeta = DriveApp.getFileById(corridaId).getParents().next();
  var nombre = (numeroOC || 'OC') + '_' + normalizarLote_(g('Lote destino')) + '_' + fechaArchivo_(new Date());
  var archivo = DriveApp.getFileById(cfg.machoteId).makeCopy(nombre, carpeta);
  paso('machote copiado');
  var libroOC = SpreadsheetApp.openById(archivo.getId());
  var hojaOC = libroOC.getSheetByName(HOJA_OC);
  // Se escribe todo y se fuerza un solo guardado al final
  oc.celdas.forEach(function (x) { hojaOC.getRange(x[0]).setValue(x[1]); });
  // Las notas del machote (G33:G41: "PRECIO CASA SIMULADOR OCULTO", "PRESUPUESTO DE PROYECTOS"…) van sin color en la OC
  hojaOC.getRange('G33:G41').setBackground(null);
  SpreadsheetApp.flush();
  paso('OC llenada');

  paso('actualizando Generadas');
  hoja.getRange(fila, COL_GEN['OC']).setRichTextValue(enlace_('Abrir OC', libroOC.getUrl()));
  hoja.getRange(fila, COL_GEN['No. OC']).setValue(numeroOC);
  hoja.getRange(fila, COL_GEN['ID OC']).setValue(archivo.getId());
  var cuadre = Math.abs(oc.diferenciaContraCorrida) <= 1 ? 'El total cuadra con el saldo consolidado de la corrida ($' +
    formatoNumero_(oc.total) + ').' : 'ATENCIÓN: el total de la OC ($' + formatoNumero_(oc.total) +
    ') no cuadra con el saldo consolidado de la corrida ($' + formatoNumero_(Number(v.I9)) + ').';
  paso('listo');
  return { titulo: 'OC generada', tipo: Math.abs(oc.diferenciaContraCorrida) <= 1 ? 'ok' : 'aviso',
    mensaje: nombre + '\n\n' + cuadre + '\n\nEl enlace también quedó en la pestaña ' + HOJA_GENERADAS + '.',
    url: libroOC.getUrl(), textoUrl: 'Abrir OC' };
}

/* ---------------------------------- Auxiliares ---------------------------------- */

/**
 * Lee y valida (niveles 1 y 2) un registro del Kardex.
 * reubicacion: true/false (elegido en el panel) o null/undefined (lo que sugiere el Kardex).
 */
function prepararRegistro_(filaKardex, reubicacion) {
  var cfg = leerConfig_();
  var k = leerKardex_(cfg);
  var fila = filaKardex_(k, Number(filaKardex));
  if (!filaConCaso(fila)) throw new Error('La fila ' + filaKardex + ' del Kardex no tiene lote origen y destino.');
  var lotes = {};
  lotes[normalizarLote_(fila.loteOrigen)] = true;
  lotes[normalizarLote_(fila.loteDestino)] = true;
  var inventario = cargarInventario_(cfg, lotes);
  var inv = inventario ? {
    origen: inventario.lotes[normalizarLote_(fila.loteOrigen)] || null,
    destino: inventario.lotes[normalizarLote_(fila.loteDestino)] || null
  } : undefined;
  var docs = documentosCaso_(cfg, fila);
  var listas = listasSimulador_(cfg);
  var detectada = esReubicacion_(fila);
  var reub = typeof reubicacion === 'boolean' ? reubicacion : detectada.si;
  var opciones = { reubicacion: reub };
  return { cfg: cfg, fila: fila, v: validarFila(fila, cfg.parametros, inv, opciones), numeros: numerosRegistro_(fila, reub), listas: listas,
    reubicacion: { activo: reub, detectado: detectada.si, motivo: detectada.motivo },
    docs: docs, vNeo: validarNeodata(fila, docs.neo, cfg.parametros, opciones),
    vAdi: validarResumenAditivas(fila, docs.resumen, listas, cfg.parametros),
    vCo: validarCorridaOrigen(fila, docs.corridaOrigen, docs.neo, cfg.parametros) };
}

/* ------------------------------ Estados de cuenta ------------------------------ */

/**
 * Lee los estados de cuenta de Neodata que haya en la carpeta del caso.
 * Regresa { carpeta, archivos: [{nombre, tipo, contrato, fechaSaldo, url}], neo } (neo = null si no hay).
 */
function documentosCaso_(cfg, fila) {
  var carpeta = carpetaCaso_(cfg, fila, false);
  var r = { carpeta: carpeta, archivos: [], neo: null, resumen: null, corridaOrigen: null };
  if (!carpeta) return r;
  var estados = [], resumenes = [], corridas = [], archivos = carpeta.getFiles();
  while (archivos.hasNext()) {
    var a = archivos.next();
    if (/\.xlsx$/i.test(a.getName())) {
      var co = null, falla = '';
      try { co = corridaDeExcel_(a); } catch (err) { falla = 'No se pudo leer: ' + err.message; }
      r.archivos.push({
        id: a.getId(), nombre: a.getName(), url: a.getUrl(),
        tipo: falla || (co ? 'Corrida del sistema · ' + co.modelo + ' · ' + co.plazo + ' meses' : 'Excel (no es corrida del sistema)'),
        contrato: co ? co.cluster + ' ' + co.numeroLote : '', fechaSaldo: ''
      });
      if (co) corridas.push({ corrida: co, fecha: a.getLastUpdated() });
      continue;
    }
    if (/\.pdf$/i.test(a.getName())) {
      var ra = null, problema = '';
      try { ra = leerResumenAditivas(textoDePdf_(a)); } catch (err) { problema = 'No se pudo leer: ' + err.message; }
      r.archivos.push({
        id: a.getId(), nombre: a.getName(), url: a.getUrl(),
        tipo: problema || (ra ? 'Resumen de aditivas' + (ra.prototipo ? ' · ' + ra.prototipo : '') : 'PDF (no es resumen de aditivas)'),
        contrato: ra ? (ra.folio || [ra.condominio, ra.lote].join(' ')) : '', fechaSaldo: ra ? ra.fecha : ''
      });
      if (ra) resumenes.push({ resumen: ra, fecha: a.getLastUpdated() });
      continue;
    }
    if (!/\.(xls|html?)$/i.test(a.getName())) continue;
    var e = null;
    try { e = leerEstadoCuenta(a.getBlob().getDataAsString('UTF-8')); } catch (err) { e = null; }
    r.archivos.push({
      id: a.getId(), nombre: a.getName(), url: a.getUrl(),
      tipo: !e ? 'No es un estado de cuenta de Neodata' : (e.casa && e.lote ? 'Casa y terreno' : (e.casa ? 'Casa' : (e.lote ? 'Terreno' : 'Sin resumen'))),
      contrato: e ? e.contrato : '', fechaSaldo: e && e.fechaSaldo ? formatoFecha_(e.fechaSaldo) : ''
    });
    if (e) estados.push(e);
  }
  if (estados.length) {
    // Si hay varios del mismo tipo, se usa el más reciente
    estados.sort(function (x, y) { return (y.fechaSaldo || 0) - (x.fechaSaldo || 0); });
    r.neo = analizarEstadosCuenta(estados);
  }
  if (resumenes.length) {
    // Si hay varios resúmenes, se usa el último que se subió
    resumenes.sort(function (x, y) { return y.fecha - x.fecha; });
    r.resumen = resumenes[0].resumen;
  }
  if (corridas.length) {
    corridas.sort(function (x, y) { return y.fecha - x.fecha; });
    r.corridaOrigen = corridas[0].corrida;
  }
  return r;
}

/**
 * Copia temporal de un archivo convertida a formato de Google (documento u hoja) con la API de Drive.
 * Regresa { id, borrar }. Si Drive no convierte al copiar, sube el archivo como nuevo (también lo convierte).
 */
function convertirConDrive_(archivo, mimeGoogle, mimeOrigen) {
  var api = 'https://www.googleapis.com/drive/v3/files';
  var encabezados = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var metadatos = { name: 'temporal - ' + archivo.getName(), mimeType: mimeGoogle };
  var resp = UrlFetchApp.fetch(api + '/' + archivo.getId() + '/copy?ocrLanguage=es&fields=id', {
    method: 'post', contentType: 'application/json', headers: encabezados, payload: JSON.stringify(metadatos), muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    var limite = 'limite' + Date.now();
    var inicio = '--' + limite + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(metadatos) +
      '\r\n--' + limite + '\r\nContent-Type: ' + mimeOrigen + '\r\n\r\n';
    var cuerpo = Utilities.newBlob(inicio).getBytes().concat(archivo.getBlob().getBytes())
      .concat(Utilities.newBlob('\r\n--' + limite + '--').getBytes());
    resp = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=es&fields=id', {
      method: 'post', contentType: 'multipart/related; boundary=' + limite, headers: encabezados, payload: cuerpo, muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) throw new Error('Drive no pudo convertir el archivo (' + resp.getResponseCode() + ')');
  }
  var id = JSON.parse(resp.getContentText()).id;
  return {
    id: id, encabezados: encabezados,
    borrar: function () { UrlFetchApp.fetch(api + '/' + id, { method: 'delete', headers: encabezados, muteHttpExceptions: true }); }
  };
}

/**
 * Corrida del sistema (.xlsx): Drive la convierte a hoja de Google, se leen sus valores y se borra la copia.
 * Lo leído se guarda en la descripción del archivo para no convertirlo cada vez que se abre el panel.
 */
function corridaDeExcel_(archivo) {
  // Al cambiar el lector (CorridaOrigen.gs) se sube la versión y lo guardado con otra versión se vuelve a leer
  var PREFIJO = 'corrida-origen-v' + VERSION_LECTOR_CORRIDA + ':';
  var guardado = archivo.getDescription && archivo.getDescription();
  if (guardado && guardado.indexOf(PREFIJO) === 0) {
    var previo = JSON.parse(guardado.slice(PREFIJO.length));
    return previo && previo.esCorrida === false ? null : previo;
  }
  var temporal = convertirConDrive_(archivo, 'application/vnd.google-apps.spreadsheet',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  var co;
  try {
    var hojas = SpreadsheetApp.openById(temporal.id).getSheets();
    co = null;
    for (var i = 0; i < hojas.length && !co; i++) co = leerCorridaOrigen(hojas[i].getDataRange().getValues());
  } finally {
    temporal.borrar();
  }
  try { archivo.setDescription(PREFIJO + JSON.stringify(co || { esCorrida: false })); } catch (e) { /* sin permiso: se convierte cada vez */ }
  return co;
}

/**
 * Texto de un PDF: Drive lo convierte a documento de Google, se exporta como texto y se borra la copia.
 * El texto se guarda en la descripción del archivo para no convertirlo cada vez que se abre el panel.
 */
function textoDePdf_(archivo) {
  var PREFIJO = 'texto-pdf:';
  var guardado = archivo.getDescription && archivo.getDescription();
  if (guardado && guardado.indexOf(PREFIJO) === 0) return guardado.slice(PREFIJO.length);

  var temporal = convertirConDrive_(archivo, 'application/vnd.google-apps.document', 'application/pdf');
  try {
    var texto = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + temporal.id + '/export?mimeType=text/plain',
      { headers: temporal.encabezados, muteHttpExceptions: true });
    if (texto.getResponseCode() !== 200) throw new Error('Drive no pudo exportar el texto del PDF (' + texto.getResponseCode() + ')');
    var contenido = texto.getContentText('UTF-8');
    try { archivo.setDescription(PREFIJO + contenido); } catch (e) { /* sin permiso para editar el archivo: se convierte cada vez */ }
    return contenido;
  } finally {
    temporal.borrar();
  }
}

function resumenLista_UI_(lista, v) {
  var de = function (nivel) {
    return lista.filter(function (x) { return v.resultados[x.id].nivel === nivel; })
      .map(function (x) { return x.titulo + (v.resultados[x.id].mensaje ? ': ' + v.resultados[x.id].mensaje : ''); });
  };
  return { estado: v.estado, errores: de(NIVEL.ERROR), avisos: de(NIVEL.AVISO), ok: de(NIVEL.OK) };
}

/** Guarda en la carpeta del caso un archivo subido desde el panel (se llama desde Panel.html). */
function subirDocumento(filaKardex, nombre, base64, tipo) {
  var cfg = leerConfig_();
  var fila = filaKardex_(leerKardex_(cfg), Number(filaKardex));
  var carpeta = carpetaCaso_(cfg, fila, true);
  var anteriores = carpeta.getFilesByName(nombre);
  while (anteriores.hasNext()) anteriores.next().setTrashed(true);   // reemplaza el archivo con el mismo nombre
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), tipo || 'application/octet-stream', nombre);
  carpeta.createFile(blob);
  return nombre;
}

/**
 * Manda a la papelera de Drive un archivo de la carpeta del caso (se llama desde Panel.html).
 * Solo busca dentro de la carpeta del caso, así que no puede quitar ningún otro archivo.
 */
function quitarDocumento(filaKardex, idArchivo) {
  var cfg = leerConfig_();
  var fila = filaKardex_(leerKardex_(cfg), Number(filaKardex));
  var carpeta = carpetaCaso_(cfg, fila, false);
  if (!carpeta) throw new Error('El caso no tiene carpeta de documentos.');
  var archivos = carpeta.getFiles();
  while (archivos.hasNext()) {
    var a = archivos.next();
    if (a.getId() === idArchivo) {
      a.setTrashed(true);
      return a.getName();
    }
  }
  throw new Error('El archivo ya no está en la carpeta del caso.');
}

function resumenNeodata_UI_(v) {
  var lista = function (nivel) {
    return VALIDACIONES_NEODATA.filter(function (x) { return v.resultados[x.id].nivel === nivel; })
      .map(function (x) { return x.titulo + (v.resultados[x.id].mensaje ? ': ' + v.resultados[x.id].mensaje : ''); });
  };
  return { estado: v.estado, errores: lista(NIVEL.ERROR), avisos: lista(NIVEL.AVISO), ok: lista(NIVEL.OK) };
}

/** Datos del Kardex que van a la corrida. En reubicación el enganche es lo aportado a la casa. */
function numerosRegistro_(fila, reubicacion) {
  var num = function (campo) { var x = leerNumero_(fila[campo]); return x && !isNaN(x.valor) ? x.valor : null; };
  var fecha = leerFecha_(fila.fechaInicioMensualidad);
  var n = {
    supLote: num('supDestino'), m2Lote: num('m2Destino'), plazoOrigen: num('plazoOrigen'),
    msiCubiertos: num('msiCubiertos'), plazo: num('plazoDestino'), aportado: num(reubicacion ? 'aportadoCasa' : 'totalAportado'),
    mesesMSI: num('msiDestino'), primeraMensualidad: fecha ? fecha.valor : null
  };
  var faltan = [];
  if (n.supLote === null) faltan.push(COLUMNAS.supDestino);
  if (n.m2Lote === null) faltan.push(COLUMNAS.m2Destino);
  if (n.aportado === null) faltan.push(reubicacion ? COLUMNAS.aportadoCasa : COLUMNAS.totalAportado);
  if (n.mesesMSI === null) faltan.push(COLUMNAS.msiDestino);
  if (!n.primeraMensualidad) faltan.push(COLUMNAS.fechaInicioMensualidad);
  if ((n.plazoOrigen === null || n.msiCubiertos === null) && n.plazo === null) faltan.push(COLUMNAS.plazoDestino);
  n.faltan = faltan;
  return n;
}

function resumenValidacion_(v) {
  var lista = function (nivel) {
    return VALIDACIONES.filter(function (x) { return v.resultados[x.id].nivel === nivel; })
      .map(function (x) { return x.titulo + (v.resultados[x.id].mensaje ? ': ' + v.resultados[x.id].mensaje : ''); });
  };
  return { estado: v.estado, errores: lista(NIVEL.ERROR), avisos: lista(NIVEL.AVISO) };
}

/** Modelos (con su superficie) y desarrollos de las listas del simulador. */
function listasSimulador_(cfg) {
  var hoja = SpreadsheetApp.openById(cfg.simuladorId).getSheetByName(HOJA_SIMULADOR);
  if (!hoja) throw new Error('La plantilla del simulador no tiene la pestaña "' + HOJA_SIMULADOR + '". Revisa la hoja Config.');
  var modelos = hoja.getRange('L29:M55').getValues()
    .filter(function (x) { return x[0] !== '' && typeof x[1] === 'number'; })
    .map(function (x) { return { nombre: String(x[0]), superficie: x[1] }; });
  var desarrollos = hoja.getRange('P61:P91').getValues()
    .map(function (x) { return String(x[0]); }).filter(function (x) { return x !== ''; });
  return { modelos: modelos, desarrollos: desarrollos };
}

function montoPanel_(v, nombre) {
  if (vacio_(v)) return 0;
  var x = leerNumero_(v);
  if (!x || isNaN(x.valor) || x.valor < 0) throw new Error(nombre + ': "' + v + '" no es un monto válido.');
  return x.valor;
}

/** Borra los pagos a capital que trae la plantilla de ejemplo (sin tocar fórmulas). */
function limpiarPagosCapital_(hoja) {
  var rango = hoja.getRange(RANGO_PAGOS_CAPITAL);
  var valores = rango.getValues(), formulas = rango.getFormulas();
  var fila0 = rango.getRow(), col = rango.getColumn();
  for (var i = 0; i < valores.length; i++) {
    if (formulas[i][0] === '' && valores[i][0] !== '') hoja.getRange(fila0 + i, col).clearContent();
  }
}

/**
 * Carpeta del caso: <carpeta de corridas>/<lote origen> → <lote destino> (<cliente>).
 * crear = false: regresa null si todavía no existe.
 */
function carpetaCaso_(cfg, fila, crear) {
  var base;
  if (cfg.carpetaId) {
    base = DriveApp.getFolderById(cfg.carpetaId);
  } else {
    var padres = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
    var padre = padres.hasNext() ? padres.next() : DriveApp.getRootFolder();
    var existentes = padre.getFoldersByName(CARPETA_DEFAULT);
    if (existentes.hasNext()) base = existentes.next();
    else if (crear) base = padre.createFolder(CARPETA_DEFAULT);
    else return null;
  }
  var nombre = normalizarLote_(fila.loteOrigen) + ' → ' + normalizarLote_(fila.loteDestino) + ' (' + texto_(fila.cliente) + ')';
  var caso = base.getFoldersByName(nombre);
  if (caso.hasNext()) return caso.next();
  return crear ? base.createFolder(nombre) : null;
}

function registrarGenerada_(filaKardex, p, planTexto, url, id) {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_GENERADAS);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA_GENERADAS);
    hoja.getRange(1, 1, 1, ENCABEZADO_GENERADAS.length).setValues([ENCABEZADO_GENERADAS])
      .setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
    hoja.setFrozenRows(1);
    hoja.hideColumns(COL_GEN['ID corrida'], 2);
  }
  var fila = hoja.getLastRow() + 1;
  var usuario = '';
  try { usuario = Session.getActiveUser().getEmail(); } catch (e) { /* sin permiso para ver el correo */ }
  var valores = [new Date(), usuario, filaKardex, texto_(p.fila.loteOrigen), texto_(p.fila.loteDestino), texto_(p.fila.cliente),
    'Kardex: ' + p.v.estado + (p.v.avisos ? ' (' + p.v.avisos + ' avisos)' : '') + ' · Edo. de cuenta: ' +
      (p.docs.neo ? p.vNeo.estado + (p.vNeo.avisos ? ' (' + p.vNeo.avisos + ' avisos)' : '') : 'no cargado') + ' · Aditivas: ' +
      (p.docs.resumen ? p.vAdi.estado + (p.vAdi.avisos ? ' (' + p.vAdi.avisos + ' avisos)' : '') : 'no cargado') + ' · Corrida origen: ' +
      (p.docs.corridaOrigen ? p.vCo.estado + (p.vCo.avisos ? ' (' + p.vCo.avisos + ' avisos)' : '') : 'no cargada'), planTexto, '', '', texto_(p.fila.numeroOC), id, ''];
  hoja.getRange(fila, 1, 1, valores.length).setValues([valores]);
  hoja.getRange(fila, COL_GEN['Corrida']).setRichTextValue(enlace_('Abrir corrida', url));
  var peor = [NIVEL.ERROR, NIVEL.AVISO].filter(function (n) {
    return p.v.estado === n || (p.docs.neo && p.vNeo.estado === n) || (p.docs.resumen && p.vAdi.estado === n) ||
      (p.docs.corridaOrigen && p.vCo.estado === n);
  })[0] || NIVEL.OK;
  hoja.getRange(fila, COL_GEN['Validación']).setBackground(COLORES[peor]);
}

function enlace_(texto, url) {
  return SpreadsheetApp.newRichTextValue().setText(texto).setLinkUrl(url).build();
}

function fechaArchivo_(f) {
  return ('0' + f.getDate()).slice(-2) + '-' + ('0' + (f.getMonth() + 1)).slice(-2) + '-' + f.getFullYear();
}

/** Recuerda el nombre del desarrollo elegido para un código (CMPYUC → Ciudad Maderas Peninsula). */
function desarrolloGuardado_(codigo) {
  return codigo ? PropertiesService.getScriptProperties().getProperty('desarrollo_' + codigo) || '' : '';
}

function guardarDesarrollo_(codigo, nombre) {
  if (codigo && nombre) PropertiesService.getScriptProperties().setProperty('desarrollo_' + codigo, nombre);
}
