/**
 * Lectura del ASUNTO del helpdesk para proponer condominio, número de lote y titular.
 * Ejemplos que entiende:
 *   "CMLJAL EUCALIPTO 071:<NOMBRE DEL CLIENTE>."
 *   "CS2GTO HUIZACHE 043 <NOMBRE DEL CLIENTE>: SOLICITUD DE PAGARÉ"
 *   "Solicitud contrato de CMBQRO-MORH-002 | <NOMBRE DEL CLIENTE>"
 *   "CDMSLP-CERH-107 <EMPRESA CLIENTE>: COMISION LOTE"
 * Siempre es una PROPUESTA: la persona confirma en la ventana.
 */

const PALABRAS_SOLICITUD_ = /(SOLICITUD|SOLICITA|PAGAR|CONTRATO|COMISION|DOCUMENT|ACUSE|CERTIFICADO|ESTATUS|CARTA|SIMULADOR|CORRIDA|VALIDACION|RESCISION|ESCRITURA|ADENDUM|ELECTRODOM|MANTENIMIENTO|FIRMAD)/;

/** Quita acentos letra por letra (misma longitud) para poder ubicar posiciones en el texto original. */
function sinAcentos_(s) {
  const m = { 'Á': 'A', 'É': 'E', 'Í': 'I', 'Ó': 'O', 'Ú': 'U', 'Ü': 'U', 'Ñ': 'N' };
  return s.replace(/[ÁÉÍÓÚÜÑ]/g, ch => m[ch]);
}

/** Índices del catálogo: [[condominio, proyecto, prefijo], ...] */
function indicesCatalogo_(catalogo) {
  const porPrefijo = {}, porNombre = {}, proyectos = {}, nombresPorProyecto = {};
  catalogo.forEach(([cond, proy, pref]) => {
    const c = sinAcentos_(String(cond).toUpperCase());
    porPrefijo[sinAcentos_(String(pref).toUpperCase())] = cond;
    const m = c.replace(/_/g, ' ').match(/^([A-Z0-9]+)-(.+)-(HABITACIONAL|COMERCIAL)$/);
    if (m) {
      const clave = m[1] + '|' + m[2].replace(/\s+/g, ' ');
      if (!porNombre[clave] || m[3] === 'HABITACIONAL') porNombre[clave] = cond;
      (nombresPorProyecto[m[1]] = nombresPorProyecto[m[1]] || []).push(m[2]);
    }
    proyectos[String(proy).toUpperCase()] = true;
  });
  return { porPrefijo, porNombre, proyectos, nombresPorProyecto };
}

function distancia_(a, b) {
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++)
    for (let j = 1; j <= b.length; j++)
      d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}

function limpiaTitular_(s) {
  return String(s || '').replace(/^[\s|:;,.\-–]+|[\s|:;,.\-–]+$/g, '').replace(/\s+/g, ' ').trim();
}

function eligeTitular_(antes, despues) {
  const a = limpiaTitular_(antes), d = limpiaTitular_(despues);
  const aN = sinAcentos_(a.toUpperCase()), dN = sinAcentos_(d.toUpperCase());
  if (a.split(' ').length >= 2 && !PALABRAS_SOLICITUD_.test(aN)) return a;
  if (d && d.split(' ').length >= 2 && !PALABRAS_SOLICITUD_.test(dN)) return d;
  return a.split(' ').length >= 2 ? a : '';
}

/**
 * @return {{condominio:string, numero:string, titular:string, metodo:string}|null}
 */
function analizarAsunto_(asunto, idx) {
  if (!asunto) return null;
  const original = String(asunto).replace(/\s+/g, ' ').trim();
  const U = original.toUpperCase();
  const N = sinAcentos_(U);

  // 1) Viene con clave de lote: CMBQRO-MORH-002
  const mc = N.match(/(?:^|[^A-Z0-9])([A-Z0-9]{2,8})-([A-Z0-9]{2,6})-(\d{1,3})(?!\d)/);
  if (mc && idx.porPrefijo[mc[1] + '-' + mc[2]]) {
    const resto = original.slice(mc.index + mc[0].length);
    const partes = resto.split(':');
    let titular = eligeTitular_(partes[0], partes.slice(1).join(':'));
    if (!titular) {                       // "Solicitud ... | NOMBRE" o nombre antes de la clave
      const p = original.split('|');
      if (p.length > 1) titular = limpiaTitular_(p[p.length - 1]);
    }
    return { condominio: idx.porPrefijo[mc[1] + '-' + mc[2]], numero: mc[3], titular, metodo: 'clave' };
  }

  // 2) Viene como "PROYECTO NOMBRE 071 ..."
  const tokens = [];
  N.replace(/[A-Z0-9]+/g, (t, pos) => { tokens.push({ t, pos }); return t; });
  for (let i = 0; i < tokens.length; i++) {
    const proy = tokens[i].t;
    if (!idx.proyectos[proy]) continue;
    const nombre = [];
    let j = i + 1;
    // "PREMIUM_1 012": un dígito seguido de otro número es parte del nombre, no el lote
    const esLote = k => /^\d{1,3}$/.test(tokens[k].t) &&
      !(tokens[k].t.length === 1 && tokens[k + 1] && /^\d{2,3}$/.test(tokens[k + 1].t));
    while (j < tokens.length && !esLote(j) && nombre.length < 5) nombre.push(tokens[j++].t);
    if (j >= tokens.length || !/^\d{1,3}$/.test(tokens[j].t) || !nombre.length) continue;
    const numero = tokens[j].t;
    // prueba nombres de 1..n palabras, y si no, el más parecido del mismo proyecto
    let cond = null;
    for (let k = nombre.length; k >= 1 && !cond; k--) cond = idx.porNombre[proy + '|' + nombre.slice(nombre.length - k).join(' ')];
    let metodo = 'nombre';
    if (!cond) {
      const buscado = nombre.join(' ');
      let mejor = null, dist = 99, empate = false;
      (idx.nombresPorProyecto[proy] || []).forEach(n => {
        const dd = distancia_(buscado, n);
        if (dd < dist) { dist = dd; mejor = n; empate = false; } else if (dd === dist && n !== mejor) empate = true;
      });
      // nombres cortos o claves tipo LAMH: casi cualquier cosa se "parece", así que se exige más
      const limite = /\d/.test(buscado) || (mc && mc[2].length <= 4) ? 0 : buscado.length >= 6 ? 2 : 1;
      if (mejor && !empate && dist <= limite) { cond = idx.porNombre[proy + '|' + mejor]; metodo = 'parecido'; }
    }
    if (!cond) continue;
    const resto = original.slice(tokens[j].pos + numero.length);
    const partes = resto.split(':');
    return { condominio: cond, numero, titular: eligeTitular_(partes[0], partes.slice(1).join(':')), metodo };
  }
  return null;
}
