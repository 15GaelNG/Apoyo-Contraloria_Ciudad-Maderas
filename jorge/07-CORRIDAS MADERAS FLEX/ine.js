/*
 * Lectura de la INE a partir del texto que devuelve el OCR (Tesseract, local).
 * Lo que se lee se comprueba con los dígitos de control:
 *   - CURP: dígito verificador (posición 18).
 *   - Zona de lectura mecánica del reverso (IDMEX…): dígitos de control de la fecha de nacimiento y la vigencia.
 * Nada sale de la computadora.
 */
(function (root) {
  'use strict';

  // ---------- CURP ----------
  const CURP_DIC = '0123456789ABCDEFGHIJKLMNÑOPQRSTUVWXYZ';
  const CURP_RE = /^[A-Z][AEIOUX][A-Z]{2}\d{6}[HMX][A-Z]{2}[B-DF-HJ-NP-TV-Z]{3}[A-Z0-9]\d$/;
  function curpDigito(c17) {
    let s = 0;
    for (let i = 0; i < 17; i++) s += CURP_DIC.indexOf(c17[i]) * (18 - i);
    return (10 - (s % 10)) % 10;
  }
  function curpValido(c) { return CURP_RE.test(c) && curpDigito(c) === +c[17]; }

  // Confusiones típicas del OCR: para cada posición se prueban las alternativas
  // y solo se aceptan las que pasan el dígito verificador.
  const A_LETRA = { '0': 'O', '1': 'I', '2': 'Z', '4': 'A', '5': 'S', '6': 'G', '8': 'B' };
  const A_DIGITO = { O: '0', Q: '0', D: '0', U: '0', I: '1', L: '1', T: '1', J: '1', Z: '2', A: '4', S: '58', G: '6', B: '8', E: '8' };
  function opciones(ch, i) {
    const esLetra = i <= 3 || (i >= 11 && i <= 15), esDigito = (i >= 4 && i <= 9) || i === 17;
    if (esLetra) return /[A-ZÑ]/.test(ch) ? [ch] : A_LETRA[ch] ? [A_LETRA[ch]] : [];
    if (esDigito) return /\d/.test(ch) ? [ch] : A_DIGITO[ch] ? A_DIGITO[ch].split('') : [];
    if (i === 10) return ch === 'H' || ch === 'M' ? [ch] : ch === 'N' ? ['M'] : ch === 'X' ? ['X'] : [];
    // posición 17 (diferenciador de siglo): letra o número, se prueban ambas lecturas
    const alt = new Set([ch]);
    if (A_LETRA[ch]) alt.add(A_LETRA[ch]);
    if (A_DIGITO[ch]) A_DIGITO[ch].split('').forEach((d) => alt.add(d));
    return [...alt];
  }
  function variantes(s) {
    let lista = [''];
    for (let i = 0; i < s.length; i++) {
      const op = opciones(s[i], i);
      if (!op.length) return [];
      lista = lista.flatMap((pre) => op.map((o) => pre + o));
      if (lista.length > 512) return [];
    }
    return lista;
  }
  function corregirCurp(s) { return variantes(s).find(curpValido) || s; }
  /** Devuelve todos los CURP válidos (con dígito verificador correcto) que aparecen en el texto. */
  function buscarCurps(texto) {
    const validos = new Set();
    for (const l of texto.toUpperCase().split(/\n/)) {
      const s = l.replace(/[^A-Z0-9Ñ]/g, '');
      for (let i = 0; i + 18 <= s.length; i++) variantes(s.slice(i, i + 18)).filter(curpValido).forEach((c) => validos.add(c));
    }
    return [...validos];
  }
  const buscarCurp = (t) => buscarCurps(t)[0] || null;
  const digito = (ch) => (/\d/.test(ch) ? ch : (A_DIGITO[ch] || ch)[0]);

  // ---------- Zona de lectura mecánica (reverso) ----------
  const icaoValor = (ch) => (ch === '<' ? 0 : /\d/.test(ch) ? +ch : ch.charCodeAt(0) - 55);
  function icaoDigito(s) {
    const w = [7, 3, 1];
    let t = 0;
    for (let i = 0; i < s.length; i++) t += icaoValor(s[i]) * w[i % 3];
    return t % 10;
  }
  const normMrz = (l) => l.toUpperCase().replace(/[«‹(\[{]/g, '<').replace(/\s+/g, '');
  function buscarMrz(texto) {
    const out = {};
    const lineas = texto.split(/\n/).map(normMrz).filter((l) => l.length >= 15);
    for (const l of lineas) {
      // Línea 2: AAMMDD d S AAMMDD d MEX
      const m = /([0-9OQDISBZG]{6})([0-9OQDISBZG])([MHF<])([0-9OQDISBZG]{6})([0-9OQDISBZG])MEX/.exec(l);
      if (m && !out.fechaNac) {
        const nac = m[1].split('').map(digito).join(''), dn = +digito(m[2]);
        const vig = m[4].split('').map(digito).join(''), dv = +digito(m[5]);
        if (icaoDigito(nac) === dn) {
          out.fechaNacMrz = nac;
          out.sexo = m[3] === '<' ? null : m[3];
          if (icaoDigito(vig) === dv) out.vigenciaMrz = vig;
        }
      }
      // Línea 3: APELLIDO<APELLIDO<<NOMBRES<<<<
      const n = /^([A-Z]{2,}(?:<[A-Z]{2,})*)<<([A-Z]{2,}(?:<[A-Z]+)*)/.exec(l.replace(/[^A-Z<]+$/, '').replace(/K{3,}$/, (k) => '<'.repeat(k.length)));
      if (n && !out.nombreMrz && !/IDMEX/.test(l)) {
        out.apellidosMrz = n[1].split('<');
        out.nombresMrz = n[2].split('<');
        out.nombreMrz = [...out.nombresMrz, ...out.apellidosMrz].join(' ');
      }
    }
    return out;
  }
  // AAMMDD → Date (siglo: si el año es mayor al actual se asume 1900)
  function fechaAAMMDD(s, futuro) {
    if (!s) return null;
    let a = +s.slice(0, 2);
    const hoy = new Date().getFullYear() % 100;
    a += futuro ? 2000 : (a > hoy ? 1900 : 2000);
    return new Date(a, +s.slice(2, 4) - 1, +s.slice(4, 6));
  }

  // ---------- Frente: nombre, fecha, vigencia ----------
  function buscarFrente(texto) {
    const out = {};
    const lineas = texto.toUpperCase().split(/\n/).map((l) => l.trim()).filter(Boolean);
    const iN = lineas.findIndex((l) => /^NOMBRE\b/.test(l));
    if (iN >= 0) {
      const partes = [];
      const resto = lineas[iN].replace(/^NOMBRE\b/, '').trim();
      if (resto && !/FECHA/.test(resto)) partes.push(resto);
      for (let i = iN + 1; i < lineas.length && partes.length < 4; i++) {
        if (/DOMICILIO|CLAVE|CURP/.test(lineas[i])) break;
        const limpio = lineas[i].replace(/\s*(FECHA DE NACIMIENTO|SEXO\s*[HM]?|\d{2}\/\d{2}\/\d{4}).*$/, '').replace(/[^A-ZÁÉÍÓÚÜÑ. ]/g, '').trim();
        if (limpio.length >= 2) partes.push(limpio);
      }
      if (partes.length >= 2) out.nombreFrente = partes;
    }
    const f = /(\d{2})\/(\d{2})\/(\d{4})/.exec(texto);
    if (f) out.fechaFrente = new Date(+f[3], +f[2] - 1, +f[1]);
    const v = /VIGENCIA\s*(?:(\d{4})\s*-\s*)?(\d{4})/.exec(texto.toUpperCase());
    if (v) out.vigenciaFrente = +v[2];
    return out;
  }

  const mismaFecha = (a, b) => a && b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  function fechaDeCurp(c) {
    if (!c) return null;
    const a = +c.slice(4, 6), siglo = /\d/.test(c[16]) ? 1900 : 2000;
    return new Date(siglo + a, +c.slice(6, 8) - 1, +c.slice(8, 10));
  }

  const sinAcentos = (t) => String(t || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Z0-9 \n]/g, ' ');
  function distancia(a, b) {
    if (Math.abs(a.length - b.length) > 1) return 2;
    const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
    for (let j = 1; j <= b.length; j++) d[0][j] = j;
    for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
      d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    return d[a.length][b.length];
  }
  /** Busca cada palabra del nombre de Flex en el texto de la INE (tolera una letra mal leída). */
  function compararNombre(texto, nombre) {
    const tokens = new Set(sinAcentos(texto).split(/\s+/).filter((t) => t.length >= 2));
    const palabras = sinAcentos(nombre).split(/\s+/).filter((t) => t.length >= 2);
    const faltan = palabras.filter((p) => !tokens.has(p) && !(p.length >= 4 && [...tokens].some((t) => distancia(p, t) <= 1)));
    return { total: palabras.length, encontradas: palabras.length - faltan.length, faltan };
  }
  const edadEn = (f) => { const h = new Date(); let e = h.getFullYear() - f.getFullYear(); if (h < new Date(h.getFullYear(), f.getMonth(), f.getDate())) e--; return e; };

  /**
   * Junta lo leído de todas las páginas y giros y arma el resultado.
   * opts.nombreFlex: nombre del cliente en Flex, para comparar.
   */
  function interpretar(textos, opts) {
    opts = opts || {};
    const todo = textos.join('\n');
    const mrz = buscarMrz(todo);
    const fr = buscarFrente(todo);
    const fMrz = fechaAAMMDD(mrz.fechaNacMrz, false);
    const r = { avisos: [] };

    // CURP: si hay varias lecturas válidas, gana la que coincide con la fecha del reverso o del frente
    const curps = buscarCurps(todo);
    const ref = fMrz || fr.fechaFrente;
    let curp = (ref && curps.find((c) => mismaFecha(fechaDeCurp(c), ref)))
      || curps.find((c) => { const e = edadEn(fechaDeCurp(c)); return e >= 18 && e <= 100; }) || null;
    r.curp = curp;
    const fCurp = fechaDeCurp(curp);
    if (curps.length > 1 && !ref) r.avisos.push(`Varias lecturas posibles del CURP (${curps.join(', ')}): confirmar.`);

    r.fechaNacimiento = fCurp || fMrz || fr.fechaFrente || null;
    r.fuenteFecha = fCurp ? 'CURP (dígito verificador correcto)' : fMrz ? 'reverso (dígito de control correcto)' : fr.fechaFrente ? 'frente (sin verificar)' : null;
    r.fechaVerificada = !!(fCurp || fMrz);
    if (fCurp && fMrz && !mismaFecha(fCurp, fMrz)) r.avisos.push('La fecha del CURP no coincide con la del reverso.');

    r.nombreMrz = mrz.nombreMrz || null;
    if (opts.nombreFlex) {
      r.nombre = compararNombre(todo, opts.nombreFlex);
      if (r.nombre.faltan.length) r.avisos.push(`No encontré en la INE: ${r.nombre.faltan.join(', ')}.`);
    }

    const vig = mrz.vigenciaMrz ? fechaAAMMDD(mrz.vigenciaMrz, true) : fr.vigenciaFrente ? new Date(fr.vigenciaFrente, 11, 31) : null;
    r.vigencia = vig;
    if (vig && vig < new Date()) r.avisos.push(`INE vencida (vigencia ${vig.getFullYear()}).`);
    if (!curp) r.avisos.push('No se pudo leer un CURP válido.');
    r.util = !!(curp || fMrz);
    return r;
  }

  const INE = { interpretar, compararNombre, buscarCurps, buscarCurp, buscarMrz, buscarFrente, curpValido, curpDigito, icaoDigito, corregirCurp };
  if (typeof module !== 'undefined' && module.exports) module.exports = INE;
  else root.INE = INE;
})(typeof window !== 'undefined' ? window : globalThis);
