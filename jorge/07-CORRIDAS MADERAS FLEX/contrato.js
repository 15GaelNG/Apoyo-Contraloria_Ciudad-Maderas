/*
 * Lectura del contrato de compraventa a partir de su texto (capa de texto del PDF u OCR local).
 * Saca: superficie, precio por m², precio total, enganche, saldo, plazo, meses sin intereses,
 * lote, clúster y comprador. Cada cifra se comprueba:
 *   - superficie × precio m² = precio total (tolerancia $1)
 *   - enganche + saldo = precio total
 *   - la cantidad con número = la cantidad con letra
 * Formatos: cláusula SEGUNDA con "cubierto en N mensualidades ... las primeras M serán sin intereses",
 * o tabla de pagos del ANEXO I (contratos digitales recientes).
 * Nada sale de la computadora.
 */
(function (root) {
  'use strict';

  const sinAcentos = (t) => String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  // Texto en mayúsculas, sin acentos, con las confusiones típicas del OCR corregidas en las letras
  function normalizar(t) {
    return sinAcentos(t).toUpperCase()
      .replace(/[¡|]/g, 'I').replace(/�/g, 'I')
      .replace(/[“”«»"]/g, '"').replace(/[‘’`´]/g, "'")
      .replace(/[ \t\r\n]+/g, ' ');
  }
  const round2 = (x) => Math.round(x * 100) / 100;
  const fmt = (v) => v == null ? '—' : v.toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  // ---------- Cantidades con número ----------
  // Devuelve lecturas posibles de una cifra: tal cual y, si el "$" se leyó como 5, 9, 8 o S, sin ese primer carácter.
  function cifras(s) {
    if (!s) return [];
    const m = /^([$S]?)\s*([0-9OIL][0-9OIL,. ']*[0-9OIL])/.exec(s);
    if (!m) return [];
    const crudo = m[2].replace(/O/g, '0').replace(/[IL]/g, '1').replace(/[ ']/g, '');
    const aNum = (x) => {
      const d = /^(.*?)[.,](\d{2})$/.exec(x);
      const ent = (d ? d[1] : x).replace(/[.,]/g, '');
      if (!/^\d+$/.test(ent)) return null;
      return +(ent + '.' + (d ? d[2] : '00'));
    };
    const out = [];
    const v = aNum(crudo); if (v != null) out.push(v);
    if (!m[1] && /^[5986]\d/.test(crudo)) { const w = aNum(crudo.slice(1)); if (w != null) out.push(w); }
    return out;
  }

  // ---------- Cantidades con letra ----------
  const VOC = {
    CERO: 0, UN: 1, UNO: 1, UNA: 1, DOS: 2, TRES: 3, CUATRO: 4, CINCO: 5, SEIS: 6, SIETE: 7, OCHO: 8, NUEVE: 9,
    DIEZ: 10, ONCE: 11, DOCE: 12, TRECE: 13, CATORCE: 14, QUINCE: 15, DIECISEIS: 16, DIECISIETE: 17, DIECIOCHO: 18, DIECINUEVE: 19,
    VEINTE: 20, VEINTIUN: 21, VEINTIUNO: 21, VEINTIDOS: 22, VEINTITRES: 23, VEINTICUATRO: 24, VEINTICINCO: 25, VEINTISEIS: 26,
    VEINTISIETE: 27, VEINTIOCHO: 28, VEINTINUEVE: 29, TREINTA: 30, CUARENTA: 40, CINCUENTA: 50, SESENTA: 60, SETENTA: 70,
    OCHENTA: 80, NOVENTA: 90, CIEN: 100, CIENTO: 100, DOSCIENTOS: 200, TRESCIENTOS: 300, CUATROCIENTOS: 400, QUINIENTOS: 500,
    SEISCIENTOS: 600, SETECIENTOS: 700, OCHOCIENTOS: 800, NOVECIENTOS: 900, MIL: 'MIL', MILLON: 'MILLON', MILLONES: 'MILLON', Y: 'Y',
  };
  const PALABRAS = Object.keys(VOC);
  function distancia(a, b) {
    if (Math.abs(a.length - b.length) > 2) return 9;
    const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
    for (let j = 1; j <= b.length; j++) d[0][j] = j;
    for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
      d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    return d[a.length][b.length];
  }
  // Palabra leída por OCR → palabra del vocabulario (tolera 1 letra mal leída, 2 en palabras largas)
  function palabra(t) {
    if (VOC[t] !== undefined) return t;
    if (t.length < 3) return null;
    const tol = t.length >= 8 ? 2 : 1;
    let mejor = null, dm = 9, empate = false;
    for (const p of PALABRAS) {
      if (p.length < 3) continue;
      const d = distancia(t, p);
      if (d < dm) { dm = d; mejor = p; empate = false; } else if (d === dm) empate = true;
    }
    return dm <= tol && !empate ? mejor : null;
  }
  /** "SETECIENTOS MIL SEISCIENTOS OCHENTA Y DOS" → 700682. null si alguna palabra no se reconoce. */
  function enteroLetras(s) {
    const toks = s.replace(/[^A-Z ]/g, ' ').split(/\s+/).filter(Boolean);
    if (!toks.length) return null;
    let total = 0, actual = 0, alguno = false;
    for (const t of toks) {
      const p = palabra(t);
      if (!p) return null;
      const v = VOC[p];
      if (v === 'Y') continue;
      if (v === 'MIL') { total += (actual || 1) * 1000; actual = 0; }
      else if (v === 'MILLON') { total += (actual || 1) * 1e6; actual = 0; }
      else actual += v;
      alguno = true;
    }
    return alguno ? total + actual : null;
  }
  /** Texto entre paréntesis de una cantidad en pesos: "(SETECIENTOS ... PESOS 40/100 MONEDA NACIONAL)" */
  function pesosLetras(s) {
    const m = /^[^(]{0,40}\(([^)]{3,200}?)PESOS\s*([0-9OIL]{2})\s*\/\s*1[0O]{2}/.exec(s);
    if (!m) return null;
    const ent = enteroLetras(m[1]);
    if (ent == null) return null;
    return ent + +m[2].replace(/O/g, '0').replace(/[IL]/g, '1') / 100;
  }
  /** "(CIENTO CUARENTA Y SIETE PUNTO NOVENTA METROS CUADRADOS)" → 147.90 (los decimales como texto para comparar) */
  function metrosLetras(s) {
    const m = /^[^(]{0,25}\(([^)]{3,160}?)METROS/.exec(s);
    if (!m) return null;
    const [a, b] = m[1].split(/\bPUNTO\b/);
    const ent = enteroLetras(a);
    if (ent == null) return null;
    if (!b || !b.trim()) return { entero: ent, decimales: 0 };
    const dec = b.trim();
    const ceros = /^CERO\b/.test(dec) ? 1 : 0;
    const resto = dec.replace(/^CERO\s*/, '').trim();
    const n = resto ? enteroLetras(resto) : 0;
    if (n == null) return null;
    return { entero: ent, decimales: n, ceros };
  }
  const coincideMetros = (v, l) => {
    if (!l) return false;
    const ent = Math.floor(v + 1e-9), cent = Math.round((v - ent) * 100);
    if (ent !== l.entero) return false;
    // "PUNTO NOVENTA" = .90, "PUNTO CERO CINCO" = .05, "PUNTO TREINTA Y OCHO" = .38, "PUNTO CINCO" = .5 o .05
    return cent === l.decimales || (l.decimales < 10 && (cent === l.decimales * 10 || cent === l.decimales));
  };

  // ---------- Búsqueda de cada dato ----------
  function despues(U, re, largo) {
    const m = re.exec(U);
    return m ? { resto: U.slice(m.index + m[0].length, m.index + m[0].length + (largo || 400)), pos: m.index } : null;
  }
  function cantidad(U, re) {
    const d = despues(U, re);
    if (!d) return null;
    return { cifras: cifras(d.resto.trim()), letra: pesosLetras(d.resto), pos: d.pos };
  }

  function leerAnexo(U) {
    const re = /(\d{2}-\d{2}-\d{4}) (\d{1,3}) \$?\s?([\d,]+\.\d{2}) \$?\s?([\d,]+\.\d{2}) \$?\s?([\d,]+\.\d{2}) \$?\s?([\d,]+\.\d{2})/g;
    const filas = new Map();
    let m;
    while ((m = re.exec(U))) {
      const n = +m[2];
      if (!filas.has(n)) filas.set(n, { capital: +m[3].replace(/,/g, ''), interes: +m[4].replace(/,/g, ''), pago: +m[5].replace(/,/g, '') });
    }
    if (filas.size < 12) return null;
    const max = Math.max(...filas.keys());
    let msi = 0;
    for (let i = 1; i <= max && filas.has(i) && filas.get(i).interes === 0; i++) msi++;
    const faltan = [];
    for (let i = 1; i <= max; i++) if (!filas.has(i)) faltan.push(i);
    return { plazo: max, msi, filas: filas.size, faltan };
  }

  /**
   * texto: todo el texto del contrato (todas las páginas).
   * opts: { lote: 'CMCQRO-SAUH-037', cliente: 'NOMBRE EN FLEX' }
   */
  function interpretar(texto, opts) {
    opts = opts || {};
    const U = normalizar(texto);
    const r = { avisos: [], checks: [] };
    const chk = (nombre, ok, detalle) => r.checks.push({ nombre, ok, detalle });

    // Superficie
    // (puede aparecer varias veces, p. ej. la del polígono del desarrollo: se prueban todas)
    const supOps = [];
    for (const m of U.matchAll(/SUPERFICIE APROXIMADA DE\s*/g)) {
      const resto = U.slice(m.index + m[0].length, m.index + m[0].length + 200);
      const L = metrosLetras(resto);
      for (const v of cifras(resto.replace(/\s*(M2|RN2|M ?2|MTS|M\?).*/, ''))) supOps.push({ v, L });
    }

    // Precio total, precio m², enganche, saldo (cláusula SEGUNDA)
    const iSeg = U.search(/PRECIO DE ESTA OPERACI.N ES DE/);
    const S = iSeg >= 0 ? U.slice(iSeg, iSeg + 4000) : '';
    const tot = cantidad(S, /PRECIO DE ESTA OPERACI.N ES DE\s*/);
    const pm2 = cantidad(S, /EQUIVALENTE A\s*/);
    const eng = cantidad(S, /CANT.?DAD DE\s*/);
    const sal = cantidad(S, /SALDO POR .{0,3}CANT.?DAD DE\s*/);
    if (iSeg < 0) r.avisos.push('No encontré la cláusula del precio ("El PRECIO de esta operación es de...").');

    // Plazo y meses sin intereses
    const mPlazo = /CUBIERTO EN (\d{1,3}) MENSUALIDADES/.exec(S);
    const mMsi = /PRIMERAS (\d{1,3}) SER.N SIN INTERESES/.exec(S);
    const anexo = leerAnexo(U);

    // Elegir la combinación de lecturas que cuadra: superficie × precio m² = total
    const opc = (c) => c ? [...new Set([...(c.cifras || []), ...(c.letra != null ? [c.letra] : [])])] : [];
    let mejor = null;
    for (const so of supOps.length ? supOps : [{ v: null, L: null }]) for (const p of opc(pm2).length ? opc(pm2) : [null]) for (const t of opc(tot).length ? opc(tot) : [null]) {
      const s = so.v;
      const conf = (t != null && tot && tot.letra != null && Math.abs(tot.letra - t) < 0.005 ? 1 : 0)
        + (p != null && pm2 && pm2.letra != null && Math.abs(pm2.letra - p) < 0.005 ? 1 : 0)
        + (s != null && coincideMetros(s, so.L) ? 1 : 0);
      const cuadra = s != null && p != null && t != null && Math.abs(s * p - t) <= 1;
      const punt = (cuadra ? 10 : 0) + conf;
      if (!mejor || punt > mejor.punt) mejor = { s, p, t, punt, cuadra, supL: so.L };
    }
    const supL = mejor ? mejor.supL : null;
    r.superficie = mejor ? mejor.s : null;
    r.precioM2 = mejor ? mejor.p : null;
    r.precioTotal = mejor ? mejor.t : null;

    if (r.superficie != null && r.precioM2 != null && r.precioTotal != null) {
      const dif = round2(r.superficie * r.precioM2 - r.precioTotal);
      chk('Superficie × precio m² = precio total', mejor.cuadra, `${r.superficie} m² × $${fmt(r.precioM2)} = $${fmt(round2(r.superficie * r.precioM2))} vs $${fmt(r.precioTotal)} (dif. ${fmt(dif)})`);
    } else {
      chk('Superficie, precio m² y precio total', false, 'No se pudieron leer los tres datos.');
    }
    // Con número = con letra
    const letra = [];
    if (tot && tot.letra != null && r.precioTotal != null) letra.push(Math.abs(tot.letra - r.precioTotal) < 0.005);
    if (pm2 && pm2.letra != null && r.precioM2 != null) letra.push(Math.abs(pm2.letra - r.precioM2) < 0.005);
    if (supL && r.superficie != null) letra.push(coincideMetros(r.superficie, supL));
    if (letra.length) chk('Cantidades con número = con letra', letra.every(Boolean), `${letra.filter(Boolean).length} de ${letra.length} coinciden`);

    // Enganche + saldo = total
    if (eng && sal && r.precioTotal != null) {
      let par = null;
      for (const e of opc(eng)) for (const s of opc(sal)) if (Math.abs(e + s - r.precioTotal) <= 0.02) par = par || [e, s];
      r.enganche = par ? par[0] : (eng.cifras[0] ?? null); r.saldo = par ? par[1] : (sal.cifras[0] ?? null);
      chk('Enganche + saldo = precio total', !!par, `$${fmt(r.enganche)} + $${fmt(r.saldo)} = $${fmt(r.enganche != null && r.saldo != null ? round2(r.enganche + r.saldo) : null)}`);
    }

    // Plazo y MSI: cláusula o tabla del anexo
    r.plazo = mPlazo ? +mPlazo[1] : null;
    r.msi = mMsi ? +mMsi[1] : null;
    r.fuentePlazo = mPlazo ? 'cláusula SEGUNDA' : null;
    if (anexo) {
      if (r.plazo == null) { r.plazo = anexo.plazo; r.fuentePlazo = 'tabla del ANEXO I'; }
      else if (anexo.plazo !== r.plazo) r.avisos.push(`El plazo de la cláusula (${r.plazo}) no coincide con la tabla del anexo (${anexo.plazo}).`);
      if (r.msi == null) r.msi = anexo.msi;
      else if (anexo.msi !== r.msi) r.avisos.push(`Los MSI de la cláusula (${r.msi}) no coinciden con la tabla del anexo (${anexo.msi}).`);
      if (anexo.faltan.length && anexo.faltan.length < 30) r.avisos.push(`En la tabla del anexo no se leyeron los pagos ${anexo.faltan.slice(0, 8).join(', ')}${anexo.faltan.length > 8 ? '…' : ''}.`);
    }
    if (r.plazo == null) r.avisos.push('No encontré el plazo (número de mensualidades).');
    if (r.msi == null && r.plazo != null) r.avisos.push('No encontré los meses sin intereses.');
    r.anexo = anexo;

    // Lote, clúster y comprador
    const ml = /IDENTIFICADO COMO LOTE (?:NUMERO |NO\.? )?([0-9OIL]{1,4})\b/.exec(U);
    r.loteNumero = ml ? +ml[1].replace(/O/g, '0').replace(/[IL]/g, '1') : null;
    const mc = /CLUSTER\)?\W{0,4}([A-Z0-9][A-Z0-9 ]{1,30}?)\W/.exec(U);
    r.cluster = mc ? mc[1].trim() : null;
    const mcomp = /,\s*A ([A-Z][A-Z .]{4,80}?),? QUIEN COMPRA/.exec(U);
    r.comprador = mcomp ? mcomp[1].trim() : null;
    if (opts.lote) {
      const partes = String(opts.lote).toUpperCase().split('-');
      const num = +partes[partes.length - 1];
      const clu = (partes[1] || '').replace(/[HC]$/, '');
      if (r.loteNumero != null) {
        const okNum = r.loteNumero === num;
        const okClu = !r.cluster || !clu || r.cluster.replace(/\s/g, '').startsWith(clu.slice(0, 3)) || distancia(r.cluster.slice(0, clu.length), clu) <= 1;
        r.esDelLote = okNum && okClu;
        chk('Contrato del lote', r.esDelLote, `Contrato: lote ${r.loteNumero}${r.cluster ? `, clúster ${r.cluster}` : ''} · Flex: ${opts.lote}`);
      } else r.avisos.push('No encontré el número de lote en el contrato.');
    }
    if (opts.cliente && r.comprador) {
      const pal = (s) => sinAcentos(s).toUpperCase().replace(/[^A-Z ]/g, ' ').split(/\s+/).filter((w) => w.length >= 2);
      const enContrato = pal(r.comprador);
      const faltan = pal(opts.cliente).filter((w) => !enContrato.some((c) => c === w || (w.length >= 4 && distancia(c, w) <= 1)));
      r.compradorCoincide = !faltan.length;
      chk('Comprador = cliente de Flex', r.compradorCoincide, faltan.length ? `Contrato: ${r.comprador} · faltan: ${faltan.join(', ')}` : r.comprador);
    }

    r.completo = r.superficie != null && r.precioM2 != null && r.precioTotal != null && r.plazo != null && r.msi != null;
    r.verificado = r.completo && r.checks.every((c) => c.ok);
    return r;
  }

  const Contrato = { interpretar, cifras, enteroLetras, pesosLetras, metrosLetras, normalizar, leerAnexo };
  if (typeof module !== 'undefined' && module.exports) module.exports = Contrato;
  else root.Contrato = Contrato;
})(typeof window !== 'undefined' ? window : globalThis);
