/**
 * Lee lo que se pega en el cuadro "Pega aquí" de la ventana. Solo reglas fijas, sin IA:
 * nada sale del libro y el texto pegado no se guarda.
 * Reconoce:
 *   1) El ticket del helpdesk (pantalla "Detalle del ticket #..." o la tarjeta de la lista).
 *   2) El renglón de BI › Catálogo de clientes (de ahí salen referencia y lote exacto).
 *   3) Solo el asunto.
 */

const MESES_ = { ENE: 1, FEB: 2, MAR: 3, ABR: 4, MAY: 5, JUN: 6, JUL: 7, AGO: 8, SEP: 9, SET: 9, OCT: 10, NOV: 11, DIC: 12 };

// El orden importa: gana la primera que coincida.
const REGLAS_TIPO_ = [
  [/DETENER.{0,20}COMISI/, 'DETENER COMISION'],
  [/ACUSE|NOTIFIC\w+ (EL )?PAGARE/, 'SOLICITUD DE ACUSE'],
  [/PAGARES?\b/, 'SOLICITUD DE PAGARE'],
  [/COMISI/, 'SOLICITUD DE COMISION'],
  [/CARTA.{0,12}TRASPASO/, 'CARTA TRASPASO'],
  [/ELECTRODOM|\bBONOS?\b|CUPON|PROMOCION/, 'ELECTRODOMESTICOS / BONOS / PROMOCIONES'],
  [/SIMULADOR|CORRIDA/, 'SIMULADOR / CORRIDA DE PAGO'],
  [/CERTIFICADO/, 'CERTIFICADO DE MANTENIMIENTO'],
  [/PRECIO.{0,12}M2|PLAN DE VENTA/, 'PRECIO M2 / PLAN DE VENTAS'],
  [/ESTATUS/, 'SOLICITUD DE ESTATUS'],
  [/VALIDA|CONFIRMA/, 'VALIDACION / CONFIRMACION DE INFORMACION'],
  [/CONTRATO/, 'SOLICITUD DE CONTRATO'],
  [/ADENDUM/, 'SOLICITUD DE ADENDUM'],
  [/RESCISION/, 'SOLICITUD DE RESCISION'],
  [/ESCRITURA/, 'SOLICITUD DE ESCRITURA'],
  [/DOCUMENTA|EXPEDIENTE/, 'SOLICITUD DE DOCUMENTACION'],
];

const REGLAS_MOTIVO_ = [
  [/REESTRUCTURA.{0,15}UPGRADE|UPGRADE.{0,15}REESTRUCTURA/, 'REESTRUCTURA UPGRADE'],
  [/REUBICACION.{0,15}UPGRADE|UPGRADE.{0,15}REUBICACION/, 'REUBICACION UPGRADE'],
  [/REESTRUCTURA/, 'REESTRUCTURA'],
  [/REUBICA/, 'REUBICACION'],
  [/RESCISION|RESCINDI/, 'RESCISION'],
  [/CANCELACION|CANCELO|CANCELADO/, 'CANCELACION'],
  [/ADENDUM/, 'ADENDUM'],
  [/CESION/, 'CESION DE DERECHOS'],
  [/DISOLUCION/, 'DISOLUCION DE COPROPIEDAD'],
  [/ADICION/, 'ADICION DE COPROPIEDAD'],
  [/LIQUID/, 'LIQUIDADO'],
];

function plano_(s) { return sinAcentos_(String(s || '').toUpperCase()).replace(/\s+/g, ' ').trim(); }

function primeraRegla_(reglas, texto) {
  const r = reglas.find(([re]) => re.test(texto));
  return r ? r[1] : '';
}

/** "12 nov 2026", "19/jul/2016" o "2026-11-12" → "2026-11-12" */
function fechaIso_(s) {
  const t = plano_(s);
  let m = t.match(/(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = t.match(/(\d{1,2})(?: DE | |\/|-)([A-Z]{3})[A-Z]*\.?(?: DE | |\/|-)(\d{4})/);
  if (!m || !MESES_[m[2]]) return '';
  return m[3] + '-' + String(MESES_[m[2]]).padStart(2, '0') + '-' + m[1].padStart(2, '0');
}

/** Quita la inicial del avatar ("N NOMBRE APELLIDO...") y deja el nombre limpio. */
function nombrePersona_(s) {
  return String(s || '').split('•')[0].replace(/\s+/g, ' ').trim().replace(/^[A-ZÑ]\s+(?=\S+\s+\S+)/, '');
}

/** Busca el nombre en la lista sin importar acentos; tolera 2 letras distintas. */
function buscarNombre_(nombre, lista) {
  const n = plano_(nombre);
  if (!n) return '';
  const cerca = lista.filter(x => plano_(x) === n);
  if (cerca.length) return cerca[0];
  const parecidos = lista.filter(x => Math.abs(x.length - n.length) <= 2 && distancia_(plano_(x), n) <= 2);
  return parecidos.length === 1 ? parecidos[0] : '';
}

/** Solo acepta la sede si viene después de "sede", "enviar a", "post venta"... */
function sedeEnTexto_(texto, sedesPV) {
  const t = plano_(texto).replace(/SAN LUIS POTOSI/g, 'SLP').replace(/CIUDAD DE MEXICO/g, 'CDMX').replace(/QUERETARO/g, 'QRO');
  const opciones = sedesPV.map(s => [plano_(s).replace(/^POST ?VENTA /, ''), s]).sort((a, b) => b[0].length - a[0].length);
  const re = /\b(SEDES?|OFICINAS?|POST ?VENTA|ENVI\w+)\b/g;
  let m;
  while ((m = re.exec(t))) {
    const sigue = ' ' + t.slice(m.index + m[0].length, m.index + m[0].length + 45).replace(/[^A-ZÑ0-9 ]/g, ' ') + ' ';
    const hallada = opciones.filter(([corta]) => sigue.includes(' ' + corta + ' '));
    if (hallada.length) return hallada[0][1];
  }
  return '';
}

function tipoProyectoEnTexto_(t) {
  if (/\bOOAM\b|TOMA DE AGUA/.test(t)) return 'OOAM';
  if (/\bSEGUROS?\b|POLIZA/.test(t)) return 'SEGUROS';
  if (/MEMORIAL|\bHYDE\b|\bHYDRA\b/.test(t)) return 'MEMORIAL';
  if (/CASAS? PREMIUM/.test(t)) return 'CASAS PREMIUM';
  return '';
}

/* ----------------------------- BI ----------------------------- */

/** Renglones de BI › Catálogo de clientes, se copien en una línea, con tabuladores o celda por celda. */
function leerBI_(texto) {
  const t = String(texto).replace(/\s+/g, ' ');
  const lote = '[A-ZÑ0-9]{3,8}-[A-ZÑ0-9]{2,6}-\\d{1,4}';
  const re = new RegExp('([A-ZÑ0-9]{3,8}-[A-ZÑ0-9_. ]+?-(?:HABITACIONAL|COMERCIAL)) (' + lote + ') ' +
    '(\\d{1,2}\\/[a-zA-Z0-9]{2,4}\\.?\\/\\d{4}) (' + lote + ') ([A-Za-zÁÉÍÓÚáéíóúñÑ. ]+?) (\\d{4,12}) (.+?) (?=' + lote + ')', 'g');
  const filas = [];
  let m;
  while ((m = re.exec(t))) {
    filas.push({ condominio: m[1].trim(), lote: m[2], estatus: m[5].trim(), referencia: m[6], titular: m[7].trim() });
  }
  return filas;
}

/* -------------------------- HELPDESK -------------------------- */

function leerHelpdesk_(texto) {
  let t = String(texto).replace(/\r/g, '').replace(/[ \t\u00a0]+/g, ' ');
  const det = t.search(/Detalle del ticket\s*#\s*\d+/i);
  if (det >= 0) t = t.slice(det);                       // ignora la lista que queda detrás
  else t = t.replace(/Filtrando por[\s\S]{0,200}?Limpiar/i, ' ');   // texto del filtro de la lista
  const folios = (t.match(/#\s?\d{5,7}\b/g) || []).map(x => x.replace(/\D/g, ''));
  if (!folios.length) return null;
  const r = { folio: folios[0] };
  if (det < 0 && folios.some(f => f !== r.folio) && (t.match(/FECHA DE SOLICITUD/gi) || []).length > 1) return { varios: true };

  // Asunto: lo primero después del folio que no sea etiqueta
  const trasFolio = t.slice(t.search(/#\s?\d{5,7}\b/)).replace(/^#\s?\d+/, '');
  const ruido = /^(NUEVO|ABIERTO|PENDIENTE|RESUELTO|CERRADO|REABIERTO|SIN ASIGNAR|.{0,3})$/;
  const linea = trasFolio.split('\n').map(x => x.trim().replace(/^NUEVO /, '')).find(x => !ruido.test(plano_(x))) || '';
  r.asunto = linea.split(/ (?:Abierto|Pendiente|Resuelto|Cerrado|Reabierto) (?:•|●|·)? ?Prioridad /i)[0].split(/ SOLICITANTE /)[0].trim();

  const u = t.replace(/\s+/g, ' ');
  let m = u.match(/Creado:? (\d{1,2} (?:de )?[a-záéíóú]+\.? (?:de )?\d{4})/i) || u.match(/FECHA DE SOLICITUD (\S+(?: \S+ \d{4})?)/i);
  r.fecha = m ? fechaIso_(m[1]) : '';
  m = u.match(/Prioridad (Baja|Normal|Urgente)\b/i);
  r.prioridad = m ? m[1].toUpperCase() : '';
  m = u.match(/Prioridad (?:Baja|Normal|Media|Alta|Urgente) (.{5,70}?) Agente:/i) || u.match(/\bSOLICITANTE (.{5,70}?)(?: •| FECHA DE SOLICITUD| .REA RESPONSABLE)/);
  r.solicitante = m ? nombrePersona_(m[1]) : '';
  m = u.match(/Agente: (.{5,70}?) Creado/i) || u.match(/AGENTE ASIGNADO (.{5,70}?)(?= ESTATUS| PRIORIDAD|$)/);
  r.agente = m ? nombrePersona_(m[1]) : '';

  // Primer mensaje (la solicitud). Las respuestas posteriores no se usan.
  r.mensaje = '';
  m = t.match(/Solicitud\s+\d{1,2}:\d{2}(?: ?[ap]\.? ?m\.?)?/i);
  if (m) {
    let msj = t.slice(m.index + m[0].length);
    const fin = msj.search(/\n[^\n]{0,70}\s\d{1,2}:\d{2}(?: ?[ap]\.? ?m\.?)? *(?:\n|$)|\n\d{1,2}:\d{2} *(?:\n|$)|\n[^\n]*\.(?:pdf|jpe?g|png|docx?|xlsx?|zip) *(?:\n|$)|Escribe una respuesta/i);
    if (fin >= 0) msj = msj.slice(0, fin);
    r.mensaje = msj.replace(/\s+/g, ' ').replace(r.asunto, '').trim();
  }
  return r;
}

/* ------------------------- TODO JUNTO -------------------------- */

/**
 * @param {string} texto lo pegado
 * @param {{catalogo, listas, usuarios}} datos
 * @param {{lote:string, folio:string}} actual lo que ya está en la ventana, para comparar
 * @return {{campos:Object, avisos:string[], fuentes:string[]}}
 */
function leerPegado_(texto, datos, actual) {
  let loteActual = (actual && actual.lote) || '';
  const idx = indicesCatalogo_(datos.catalogo);
  const campos = {}, avisos = [], fuentes = [];
  const pon = (k, v) => { if (v) campos[k] = v; };
  const base = l => String(l || '').replace(/[HOSC]-(\d+)$/, '-$1'); // mismo lote aunque sea OOAM o seguro
  const loteDe = a => (datos.catalogo.find(c => c[0] === a.condominio) || [])[2] + '-' + a.numero.padStart(3, '0');

  const filasBI = leerBI_(texto);
  let h = leerHelpdesk_(texto);
  if (h && h.varios) {
    return { campos: {}, fuentes: [], avisos: ['Se copiaron varios tickets a la vez. Abre uno solo (Detalle del ticket) y cópialo.'] };
  }
  const corto = String(texto).replace(/\s+/g, ' ').trim();
  if (!h && !filasBI.length && corto.length >= 8 && corto.length <= 300) h = { asunto: corto, mensaje: '', soloAsunto: true };

  if (h) {
    const a = analizarAsunto_(h.asunto, idx) || analizarAsunto_(h.mensaje, idx);
    const nAsunto = plano_(h.asunto), nTodo = nAsunto + ' ' + plano_(h.mensaje);
    if (!h.soloAsunto) fuentes.push('ticket'); else if (a) fuentes.push('asunto');
    if (!h.soloAsunto || a) {
      pon('folio', h.folio); pon('asunto', h.asunto); pon('fecha', h.fecha); pon('prioridad', h.prioridad);
      // el asunto manda; el mensaje solo se usa si el asunto no dice qué piden
      const sinTitular = a && a.titular ? nAsunto.replace(plano_(a.titular), ' ') : nAsunto;
      pon('tipo', primeraRegla_(REGLAS_TIPO_, sinTitular) || primeraRegla_(REGLAS_TIPO_, plano_(h.mensaje)));
      pon('tipoProyecto', tipoProyectoEnTexto_(nTodo));
      const mismoTicket = !actual || !actual.folio || !h.folio || actual.folio === h.folio;
      if (a && mismoTicket && loteActual && !h.soloAsunto && base(loteDe(a)) !== base(loteActual)) {
        avisos.push(`⚠ NO COINCIDE: la ventana tiene ${loteActual} y el ticket dice ${loteDe(a)}. Dejé el que estaba; revisa cuál es el correcto.`);
      } else if (a) {
        pon('condominio', a.condominio); pon('numero', String(parseInt(a.numero, 10))); pon('titular', a.titular);
        loteActual = loteDe(a);
        if (a.metodo === 'parecido') avisos.push('El condominio venía escrito distinto en el asunto: revísalo.');
        if (/\b\d{1,3} (Y|E|,) ?\d{1,3}\b/.test(nAsunto)) avisos.push('El asunto menciona más de un lote: solo se tomó el primero.');
      } else avisos.push('No reconocí el lote en el ticket: llénalo a mano o pega el renglón de BI.');
      if (campos.tipo === 'SOLICITUD DE PAGARE') {
        pon('motivo', primeraRegla_(REGLAS_MOTIVO_, nTodo));
        if (campos.tipoProyecto === 'OOAM') avisos.push('Es pagaré de OOAM: en Control existe la pestaña PAGARÉS OOAM; confirma en cuál se pega.');
        pon('sedePV', sedeEnTexto_(h.mensaje, datos.listas.sedesPV));
      }
      if (h.solicitante) {
        const enLista = buscarNombre_(h.solicitante, datos.listas.responsablesPV);
        pon('responsablePV', enLista || h.solicitante.toUpperCase());
        if (!enLista && campos.tipo === 'SOLICITUD DE PAGARE') avisos.push('El solicitante no está en la lista de responsables: revisa que esté bien escrito.');
      }
      if (h.agente) {
        const completo = buscarNombre_(h.agente, datos.usuarios.map(x => x.completo).filter(String));
        const u = datos.usuarios.find(x => completo && x.completo === completo);
        if (u) pon('agente', u.corto);
        pon('colaborador', buscarNombre_(h.agente, datos.listas.colaboradores));
      }
    }
  }

  if (filasBI.length) {
    const iguales = filasBI.filter(f => loteActual && base(f.lote) === base(loteActual));
    const f = iguales[0] || (filasBI.length === 1 ? filasBI[0] : null);
    if (!f) {
      avisos.push(`BI trae ${filasBI.length} lotes y no sé cuál es. Pega primero el ticket o copia solo el renglón correcto.`);
    } else if (loteActual && !iguales.length) {
      avisos.push(`⚠ NO COINCIDE: el ticket dice ${loteActual} y BI dice ${f.lote}. No llené los datos de BI; revisa cuál es el correcto.`);
    } else {
      fuentes.push('BI');
      const pref = f.lote.replace(/-\d+$/, '');
      const cat = datos.catalogo.find(c => c[0] === f.condominio);
      pon('condominio', f.condominio); pon('numero', String(parseInt(f.lote.split('-').pop(), 10)));
      pon('referencia', f.referencia); pon('titular', f.titular);
      if (!campos.motivo && /^LIQUIDADO/.test(plano_(f.estatus))) campos.motivoSugerido = 'LIQUIDADO';
      if (!cat) avisos.push(`El condominio ${f.condominio} no está en LISTAS: agrégalo ahí con la clave ${pref}.`);
      else if (base(cat[2] + '-1') !== base(pref + '-1')) avisos.push(`En BI la clave es ${pref} y en LISTAS dice ${cat[2]}: corrige LISTAS.`);
    }
  }
  return { campos, avisos, fuentes };
}
