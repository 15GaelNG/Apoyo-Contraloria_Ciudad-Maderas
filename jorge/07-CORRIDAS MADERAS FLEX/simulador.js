/*
 * Genera el simulador de corridas (mismo archivo de Excel que usa el área) con la hoja INVERSION llena.
 * Parte de la plantilla de plantilla-simulador.js y solo cambia celdas de captura:
 * las fórmulas, formatos y demás hojas quedan igual. Excel recalcula todo al abrir el archivo.
 * Necesita JSZip (se carga desde cdnjs).
 */
(function (root) {
  'use strict';
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const HOJA_INVERSION = 'xl/worksheets/sheet2.xml';
  const HOJA_INVENTARIO = 'xl/worksheets/sheet8.xml';
  const ULTIMA_FILA_CORRIDA = 376; // la tabla de mensualidades va de la fila 17 a la 376 (360 meses)

  const serial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000;
  const colNum = (ref) => [...ref.replace(/\d+/g, '')].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const filaDe = (ref) => +ref.replace(/[A-Z]+/g, '');

  function fila(doc, r) {
    const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    let antes = null;
    for (const row of sd.children) {
      const n = +row.getAttribute('r');
      if (n === r) return row;
      if (n > r) { antes = row; break; }
    }
    const row = doc.createElementNS(NS, 'row');
    row.setAttribute('r', r);
    sd.insertBefore(row, antes);
    return row;
  }
  function celda(doc, ref) {
    const row = fila(doc, filaDe(ref)), c0 = colNum(ref);
    let antes = null;
    for (const c of row.children) {
      const n = colNum(c.getAttribute('r'));
      if (n === c0) return c;
      if (n > c0) { antes = c; break; }
    }
    const c = doc.createElementNS(NS, 'c');
    c.setAttribute('r', ref);
    row.insertBefore(c, antes);
    return c;
  }
  /** v: número, texto, Date, {f:'fórmula'} o null (deja la celda vacía con su formato). */
  function poner(doc, ref, v) {
    const c = celda(doc, ref);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (v == null || v === '' || (typeof v === 'number' && !isFinite(v))) return;
    if (v instanceof Date) v = serial(v);
    if (typeof v === 'number') {
      const e = doc.createElementNS(NS, 'v'); e.textContent = String(v); c.appendChild(e);
    } else if (typeof v === 'object' && v.f) {
      const e = doc.createElementNS(NS, 'f'); e.textContent = v.f; c.appendChild(e);
    } else {
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(NS, 'is'), t = doc.createElementNS(NS, 't');
      t.textContent = String(v); is.appendChild(t); c.appendChild(is);
    }
  }
  // Quita los resultados guardados de las fórmulas (son del ejemplo de la plantilla) para que nunca se vean datos de otro caso
  function limpiarResultados(doc) {
    for (const c of [...doc.getElementsByTagNameNS(NS, 'c')]) {
      if (!c.getElementsByTagNameNS(NS, 'f').length) continue;
      for (const v of [...c.getElementsByTagNameNS(NS, 'v')]) c.removeChild(v);
      c.removeAttribute('t');
    }
  }

  function base64ABytes(b64) {
    const bin = atob(b64), out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  /**
   * d: {
   *   lote, proyecto, activo (true/false/null), precioMinGrupo, categoria,
   *   mantenimiento, predial, precioM2, superficie, precioTotal, msi, plazoContrato,
   *   capital, interes, bonificacion, condona (true/false/null),
   *   mensPagadas, ultimaPagada (Date), nacimiento (Date), edad,
   *   primera (Date), plazo, plazoMax,
   *   inventario: { condominio, idLote, precioLista, total, estatus, cliente }
   * }
   * Devuelve un Blob .xlsx.
   */
  async function generar(d) {
    if (!root.PLANTILLA_SIMULADOR) throw new Error('Falta plantilla-simulador.js en la carpeta del validador.');
    if (!root.JSZip) throw new Error('No se cargó JSZip (¿sin internet?).');
    const zip = await root.JSZip.loadAsync(base64ABytes(root.PLANTILLA_SIMULADOR));
    const parser = new DOMParser(), ser = new XMLSerializer();
    const leer = async (p) => parser.parseFromString(await zip.file(p).async('string'), 'application/xml');

    // ---- INVERSION ----
    const inv = await leer(HOJA_INVERSION);
    limpiarResultados(inv);
    const P = (ref, v) => poner(inv, ref, v);
    P('J4', d.proyecto); P('K4', d.lote);
    P('L4', d.activo === false ? 0.1 : 0.2);
    P('M5', d.precioMinGrupo);
    // Adeudos: junto a las etiquetas PREDIAL (M11) y MTTO (M12), y en el bloque del 10% (O4, O5: captura manual)
    P('N11', d.predial || 0); P('N12', d.mantenimiento || 0);
    const estiloPesos = celda(inv, 'O5').getAttribute('s');
    if (estiloPesos) ['N11', 'N12'].forEach((r) => celda(inv, r).setAttribute('s', estiloPesos));
    P('O4', d.mantenimiento || 0); P('O5', d.predial || 0);
    // Datos del contrato (leídos del PDF): superficie, precio m², precio del lote, MSI y plazo
    P('K5', d.superficie); P('K6', d.precioM2); P('K7', d.precioTotal != null ? d.precioTotal : { f: 'K5*K6' });
    P('K8', d.msi); P('K9', d.plazoContrato);
    // K10 = capital pagado tal cual de Neodata. El APORTADO CAPITAL (E7, plantilla: =K10) es el que se reduce:
    // si no se condona, se le resta lo que debe de predial y mantenimiento (E9 = E5-E7 sube en consecuencia)
    const adeudos = (d.mantenimiento || 0) + (d.predial || 0);
    P('K10', d.capital);
    P('E7', (d.capital != null && d.condona === false && adeudos > 0) ? { f: 'K10-N11-N12' } : { f: 'K10' });
    P('K11', d.interes); P('K12', d.bonificacion || null);
    P('K13', d.mensPagadas); P('K15', d.ultimaPagada);
    P('K17', d.nacimiento); P('M17', d.edad);
    P('H11', d.primera);
    // Grupo del lote: el de la tabla de categorías del mes (la fórmula de la plantilla usa CONDICIONES, que puede estar desactualizada)
    if (d.categoria) P('K16', d.categoria);
    // Si el plazo se tuvo que reducir por la mensualidad mínima, se escribe el plazo usado
    if (d.plazo && d.plazoMax && d.plazo < d.plazoMax) P('G5', d.plazo);
    // Ocultar los renglones de la tabla después del último mes (como se hace a mano)
    if (d.plazo) {
      for (const row of inv.getElementsByTagNameNS(NS, 'row')) {
        const r = +row.getAttribute('r');
        if (r >= 17 + d.plazo && r <= ULTIMA_FILA_CORRIDA) row.setAttribute('hidden', '1');
        else if (r >= 17 && r <= ULTIMA_FILA_CORRIDA) row.removeAttribute('hidden');
      }
    }
    zip.file(HOJA_INVERSION, ser.serializeToString(inv));

    // ---- INVENTARIO: un solo renglón, el del lote (de ahí sale la superficie de K5) ----
    const ivt = await leer(HOJA_INVENTARIO);
    limpiarResultados(ivt);
    const r3 = fila(ivt, 3);
    for (const c of [...r3.children]) if (!c.getElementsByTagNameNS(NS, 'f').length) r3.removeChild(c); // deja AT:AW (fórmulas)
    const i = d.inventario || {};
    const Q = (ref, v) => poner(ivt, ref, v);
    Q('A3', d.lote); Q('B3', d.proyecto); Q('C3', i.condominio); Q('D3', d.lote); Q('E3', i.idLote);
    Q('F3', d.superficie != null ? `${d.superficie} m2` : null); Q('G3', i.precioLista); Q('H3', i.total);
    Q('K3', d.msi); Q('R3', i.estatus); Q('Z3', i.cliente); Q('AN3', d.superficie);
    zip.file(HOJA_INVENTARIO, ser.serializeToString(ivt));

    return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  root.Simulador = { generar };
})(window);
