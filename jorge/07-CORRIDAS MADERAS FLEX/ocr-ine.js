/*
 * Lee una INE (PDF o imagen) con OCR en el navegador: pdf.js para abrir el PDF y Tesseract para leer el texto.
 * Las librerías y el modelo de idioma se descargan de internet la primera vez; la imagen de la INE
 * NO se envía a ningún lado: todo se procesa en esta computadora.
 */
(function (root) {
  'use strict';
  const PDFJS = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
  const PDFJS_WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  const TESSERACT = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';

  const cargado = {};
  function cargarScript(url) {
    if (!cargado[url]) cargado[url] = new Promise((ok, mal) => {
      const s = document.createElement('script');
      s.src = url; s.onload = ok; s.onerror = () => mal(new Error('No se pudo cargar ' + url + ' (¿sin internet?)'));
      document.head.appendChild(s);
    });
    return cargado[url];
  }

  let worker = null;
  async function obtenerWorker() {
    if (!worker) {
      await cargarScript(TESSERACT);
      worker = root.Tesseract.createWorker('spa');
    }
    return worker;
  }

  // Gris + recorte a la parte con contenido + ampliación si es chica
  function preparar(src) {
    const w = src.width, h = src.height;
    const ctx = src.getContext('2d', { willReadFrequently: true });
    const img = ctx.getImageData(0, 0, w, h), d = img.data;
    let x0 = w, y0 = h, x1 = -1, y1 = -1;
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4;
      const g = Math.round(0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]);
      d[i] = d[i + 1] = d[i + 2] = g;
      if (g < 215) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
    }
    ctx.putImageData(img, 0, 0);
    if (x1 < 0) return src;
    const cw = x1 - x0 + 1, ch = y1 - y0 + 1;
    const esc = Math.max(1, 2000 / Math.max(cw, ch));
    const out = document.createElement('canvas');
    out.width = Math.round(cw * esc); out.height = Math.round(ch * esc);
    const o = out.getContext('2d');
    o.fillStyle = '#fff'; o.fillRect(0, 0, out.width, out.height);
    o.drawImage(src, x0, y0, cw, ch, 0, 0, out.width, out.height);
    return out;
  }

  // Gira en sentido contrario a las manecillas (90, 180, 270)
  function girar(src, grados) {
    if (!grados) return src;
    const c = document.createElement('canvas');
    const lado = grados % 180 !== 0;
    c.width = lado ? src.height : src.width; c.height = lado ? src.width : src.height;
    const x = c.getContext('2d');
    x.translate(c.width / 2, c.height / 2);
    x.rotate(-grados * Math.PI / 180);
    x.drawImage(src, -src.width / 2, -src.height / 2);
    return c;
  }

  async function paginas(file) {
    const lienzos = [];
    if (/pdf$/i.test(file.type) || /\.pdf$/i.test(file.name)) {
      await cargarScript(PDFJS);
      const pdfjs = root.pdfjsLib;
      pdfjs.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
      const pdf = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
      for (let p = 1; p <= Math.min(pdf.numPages, 4); p++) {
        const page = await pdf.getPage(p);
        const vp0 = page.getViewport({ scale: 1 });
        const vp = page.getViewport({ scale: Math.min(3, 3400 / Math.max(vp0.width, vp0.height)) });
        const c = document.createElement('canvas');
        c.width = Math.round(vp.width); c.height = Math.round(vp.height);
        const ctx = c.getContext('2d');
        ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        lienzos.push(c);
      }
    } else {
      const bmp = await createImageBitmap(file);
      const c = document.createElement('canvas');
      c.width = bmp.width; c.height = bmp.height;
      c.getContext('2d').drawImage(bmp, 0, 0);
      lienzos.push(c);
    }
    return lienzos;
  }

  /**
   * Lee la INE. opts: { nombreFlex, avance(texto) }
   * Devuelve el resultado de INE.interpretar más { lecturas, segundos }.
   */
  async function leerINE(file, opts) {
    opts = opts || {};
    const avance = opts.avance || (() => {});
    const t0 = Date.now();
    avance('Abriendo el archivo…');
    const pags = await paginas(file);
    avance('Preparando el lector (la primera vez descarga el modelo de español)…');
    const w = await obtenerWorker();
    const textos = [];
    let lecturas = 0;
    for (let i = 0; i < pags.length; i++) {
      const base = preparar(pags[i]);
      for (const g of [0, 90, 270, 180]) {
        lecturas++;
        avance(`Leyendo página ${i + 1} de ${pags.length}${g ? ` (girada ${g}°)` : ''}…`);
        const { data } = await w.recognize(girar(base, g));
        if (root.INE.interpretar([data.text]).util || g === 180) { textos.push(data.text); break; }
      }
    }
    const r = root.INE.interpretar(textos, { nombreFlex: opts.nombreFlex });
    r.lecturas = lecturas;
    r.segundos = Math.round((Date.now() - t0) / 1000);
    return r;
  }

  // ---------- Contrato ----------
  async function abrirPdf(file) {
    await cargarScript(PDFJS);
    const pdfjs = root.pdfjsLib;
    pdfjs.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
    return pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
  }
  async function textoDePagina(page) {
    const tc = await page.getTextContent();
    return tc.items.map((it) => it.str + (it.hasEOL ? '\n' : ' ')).join('');
  }
  async function lienzoDePagina(page) {
    const vp0 = page.getViewport({ scale: 1 });
    const vp = page.getViewport({ scale: Math.min(2.8, 2800 / Math.max(vp0.width, vp0.height)) });
    const c = document.createElement('canvas');
    c.width = Math.round(vp.width); c.height = Math.round(vp.height);
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return c;
  }
  // ¿La página tiene texto? (cuenta pixeles oscuros en una muestra)
  function tieneTinta(c) {
    const d = c.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, c.width, c.height).data;
    let n = 0, tot = 0;
    for (let i = 0; i < d.length; i += 4 * 7) { tot++; if (d[i] < 120) n++; }
    return n / tot > 0.004;
  }
  const listo = (r, opts) => r.verificado && (r.loteNumero != null || !opts.lote) && (r.comprador || !opts.cliente);
  const puntaje = (r) => (r.verificado ? 100 : 0) + r.checks.filter((c) => c.ok).length * 5 + ['superficie', 'precioM2', 'precioTotal', 'plazo', 'msi', 'loteNumero', 'comprador'].filter((k) => r[k] != null).length;

  /**
   * Lee el contrato (PDF). opts: { lote, cliente, avance(texto) }
   * Usa la capa de texto si el PDF la trae y cuadra; si no, OCR página por página hasta encontrar y comprobar los datos.
   */
  async function leerContrato(file, opts) {
    opts = opts || {};
    const avance = opts.avance || (() => {});
    const t0 = Date.now();
    avance('Abriendo el contrato…');
    const pdf = await abrirPdf(file);
    const C = root.Contrato;
    const fin = (r, fuente, paginas) => Object.assign(r, { fuente, paginas, segundos: Math.round((Date.now() - t0) / 1000) });

    // 1) Capa de texto (contratos digitales)
    const textos = [];
    for (let p = 1; p <= pdf.numPages; p++) textos.push(await textoDePagina(await pdf.getPage(p)));
    const largo = textos.join('').replace(/\s/g, '').length;
    let mejor = null;
    if (largo > 2000) {
      const r = C.interpretar(textos.join('\n'), opts);
      if (listo(r, opts)) return fin(r, 'texto del PDF', pdf.numPages);
      mejor = fin(r, 'texto del PDF', pdf.numPages);
    }

    // 2) OCR (contratos escaneados o con texto ilegible)
    avance('Preparando el lector (la primera vez descarga el modelo de español)…');
    const w = await obtenerWorker();
    const leidos = [];
    let leidas = 0;
    for (let p = 1; p <= pdf.numPages; p++) {
      avance(`Leyendo página ${p} de ${pdf.numPages} del contrato…`);
      const c = await lienzoDePagina(await pdf.getPage(p));
      if (!tieneTinta(c)) continue;
      leidas++;
      const { data } = await w.recognize(c);
      leidos.push(data.text);
      const r = C.interpretar(leidos.join('\n'), opts);
      if (listo(r, opts)) return fin(r, 'OCR', leidas);
      if (!mejor || puntaje(r) >= puntaje(mejor)) mejor = fin(r, 'OCR', leidas);
    }
    return mejor || fin(C.interpretar('', opts), 'OCR', leidas);
  }

  root.OcrINE = { leerINE, leerContrato };
})(window);
