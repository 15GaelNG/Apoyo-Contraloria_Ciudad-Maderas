/* Descargas CRM v6 · CRM Terrenos nuevo (crmterrenos.gphsis.com)
   Lee Contraloría › Historial (General y Canceladas), la Base del Reporte de Comisiones y las bases para Controles, con la sesión de quien lo usa.
   Solo consulta; no modifica nada en el CRM. */
(async function () {
  'use strict';
  if (document.getElementById('dc-panel')) return;
  if (!/(^|\.)crmterrenos\.gphsis\.com$/i.test(location.hostname)) {
    alert('Este favorito funciona en el CRM Terrenos nuevo:\nhttps://crmterrenos.gphsis.com\n\nÁbrelo, inicia sesión y vuelve a dar clic en el favorito.');
    return;
  }
  var VERSION = 'v6 (18-12-2026)';
  var RAIZ = 'https://crm-terrenos-maderas-api-634286126485.us-central1.run.app/api';
  var API = RAIZ + '/contraloria/historial';
  var POR_PAGINA = 1000, MAX_FILAS_HOJA = 1000000, A_LA_VEZ = 6;
  var MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
  var TIPOS = [
    { id: 1, nombre: 'Comercialización', grp: 'P', prod: 'TERRENOS' },
    { id: 2, nombre: 'Upgrade', grp: 'P', prod: 'UPGRADE' },
    { id: 3, nombre: 'Casas', grp: '3', prod: 'CASAS PREMIUM' },
    { id: 4, nombre: 'Protección (Seguro)', grp: '4', prod: 'SEGURO MADERAS' },
    { id: 5, nombre: 'Memorial', grp: '5', prod: 'MEMORIAL MADERAS' },
    { id: 6, nombre: 'OOAM', grp: '6', prod: 'OOAM' }
  ];
  var hoy = new Date();
  var ANIO = hoy.getFullYear(), MES = hoy.getMonth() + 1;
  var FECHA = ANIO + '-' + String(MES).padStart(2, '0') + '-' + String(hoy.getDate()).padStart(2, '0');
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  var fmt = function (n) { return Number(n).toLocaleString('es-MX'); };

  /* ---------- Sesión y consultas ---------- */
  function token() { try { return JSON.parse(localStorage.getItem('crm-session')).token; } catch (e) { return null; } }
  function errSesion() { var e = new Error('SESION'); e.sesion = true; return e; }
  async function pedir(params, cancelado, url) {
    var q = Object.keys(params).filter(function (k) { return params[k] !== undefined && params[k] !== null && params[k] !== ''; })
      .map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
    var ult;
    for (var i = 1; i <= 4; i++) {
      if (cancelado && cancelado()) throw new Error('CANCELADO');
      var tk = token();
      if (!tk) throw errSesion();
      try {
        var r = await fetch((url || API) + '?' + q, { headers: { Authorization: 'Bearer ' + tk, Accept: 'application/json' } });
        if (r.status === 401 || r.status === 403) throw errSesion();
        var j = await r.json();
        if (!r.ok) { var m = j && j.message; throw new Error('El CRM respondió ' + r.status + (m ? ': ' + (Array.isArray(m) ? m.join(', ') : m) : '')); }
        return { datos: Array.isArray(j.data) ? j.data : [], total: j.meta && j.meta.total >= 0 ? j.meta.total : null };
      } catch (e) {
        if (e.sesion) throw e;
        ult = e; await sleep(1500 * i);
      }
    }
    throw ult;
  }
  async function catalogoProyectos() {
    var tk = token(); if (!tk) throw errSesion();
    var vistos = {}, lista = [];
    for (var a = ANIO; a >= ANIO - 1; a--) {
      for (var t = 0; t < TIPOS.length; t++) {
        try {
          var r = await fetch(API + '/filtros/proyectos?anio=' + a + '&tipo=' + TIPOS[t].id, { headers: { Authorization: 'Bearer ' + tk } });
          if (r.status === 401) throw errSesion();
          var j = await r.json();
          (j.data || []).forEach(function (p) { if (!vistos[p.id]) { vistos[p.id] = 1; lista.push({ id: p.id, nombre: String(p.nombre || p.id) }); } });
        } catch (e) { if (e.sesion) throw e; }
      }
    }
    lista.sort(function (x, y) { return x.nombre.localeCompare(y.nombre); });
    return lista;
  }

  /* Descarga todas las páginas de varias consultas, con varias a la vez.
     consultas: [{params, etiqueta, ctx}] ; alRegistro(d, ctx) */
  async function descargarTodo(consultas, alRegistro, ui) {
    var cola = [], errores = [], hechas = 0, total = 0, registros = 0, activas = 0, inicio = Date.now(), cortar = null;
    consultas.forEach(function (c) { cola.push({ c: c, page: 1 }); total++; });
    await new Promise(function (fin) {
      function siguiente() {
        while (!ui.cancelado() && !cortar && activas < A_LA_VEZ && cola.length) {
          (function (t) {
            activas++;
            var lim = t.c.lim || POR_PAGINA, p = Object.assign({}, t.c.params, { page: t.page, limit: lim });
            if (t.page > 1) p.sinConteo = true;
            pedir(p, ui.cancelado, t.c.url).then(function (res) {
              for (var i = 0; i < res.datos.length; i++) { alRegistro(res.datos[i], t.c.ctx); registros++; }
              if (t.page === 1 && res.total !== null) {
                var paginas = Math.ceil(res.total / lim);
                for (var pg = 2; pg <= paginas; pg++) { cola.push({ c: t.c, page: pg }); total++; }
              } else if (t.page === 1 && res.total === null && res.datos.length === lim) {
                cola.push({ c: t.c, page: 2, seguir: true }); total++;
              } else if (t.seguir && res.datos.length === lim) {
                cola.push({ c: t.c, page: t.page + 1, seguir: true }); total++;
              }
            }, function (e) {
              if (e.sesion) cortar = e;
              else if (e.message !== 'CANCELADO') errores.push([t.c.etiqueta, t.page, String(e.message || e)]);
            }).then(function () {
              activas--; hechas++;
              var seg = (Date.now() - inicio) / 1000, falta = hechas > 5 ? Math.round(seg / hechas * (total - hechas) / 60) : null;
              ui.barra(100 * hechas / Math.max(total, 1));
              ui.msg('Descargando… ' + fmt(hechas) + ' de ' + fmt(total) + ' consultas · ' + fmt(registros) + ' registros' +
                (falta !== null ? '\nFaltan aprox. ' + (falta < 1 ? 'menos de 1 min' : falta + ' min') : '') + '\nNo cierres ni recargues esta pestaña.');
              if (!activas && (!cola.length || cortar || ui.cancelado())) fin(); else siguiente();
            });
          })(cola.shift());
        }
        if (!activas) fin();
      }
      siguiente();
    });
    if (cortar) throw cortar;
    return { errores: errores, registros: registros };
  }

  /* ---------- Columnas ---------- */
  var tipoTexto = { 1: 'COMERCIALIZACIÓN', 2: 'UPGRADE', 3: 'CASAS', 4: 'PROTECCIÓN', 5: 'MEMORIAL', 6: 'OOAM' };
  function detalles(o) {
    return [o.bonificacion >= 1 && ('Bonificación ' + o.bonificacion), o.estatusComision === 8 && 'RECISIÓN', o.penalizacion === 1 && '+90 días',
      o.procesoCliente, o.apartadoEnLinea === 1 && 'Apartado en línea'].filter(Boolean).join(' ');
  }
  function estatusTexto(o) { return [o.estatusActual, o.importacion === 1 && 'IMPORTACIÓN', o.descuentoAplicado === 1 && 'DESCUENTO'].filter(Boolean).join(' '); }
  var COLS_HIST = [
    ['ID PAGO', function (e) { return e.idPagoI; }], ['PROYECTO', function (e) { return e.proyecto; }], ['CONDOMINIO', function (e) { return e.condominio; }],
    ['LOTE', function (e) { return e.nombreOoam ? 'LOTES: ' + e.lote + ' OOAM: ' + e.nombreOoam : e.lote; }], ['REFERENCIA', function (e) { return e.referencia; }],
    ['ID LOTE', function (e) { return e.idLote; }], ['NOMBRE CLIENTE', function (e) { return e.cliente; }], ['ID CLIENTE', function (e) { return e.idCliente; }],
    ['ID ÚNICO', function (e) { return e.idLote + '-' + e.idCliente; }],
    ['PRECIO', function (e) { return e.precioLote; }], ['TOTAL COMISIÓN', function (e) { return e.totalComision; }], ['PAGO CLIENTE', function (e) { return e.pagadoCliente; }],
    ['DISPERSADO', function (e) { return e.dispersado; }], ['PAGADO', function (e) { return e.pagado; }], ['PENDIENTE', function (e) { return e.pendiente; }],
    ['USUARIO', function (e) { return (e.usuario || '') + (e.estatusUsuario === 0 ? ' BAJA' : ''); }], ['PUESTO', function (e) { return e.puesto; }],
    ['FECHA DE APARTADO', function (e) { return e.fechaApartado; }], ['DETALLES', detalles], ['DISPERSADO POR', function (e) { return e.dispersadoPor; }],
    ['FECHA DE DISPERSIÓN', function (e) { return e.fechaDispersion; }], ['ÚLTIMO MOVIMIENTO', function (e) { return e.ultimoMovimiento; }],
    ['ESTATUS', estatusTexto], ['FECHA DE ENVÍO', function (e) { return e.fechaEnvio; }], ['EMPRESA', function (e) { return e.empresa; }],
    ['TIPO DE VENTA', function (e) { return e.tipoVenta; }], ['PORCENTAJE', function (e) { return e.porcentajeComision; }], ['FORMA DE PAGO', function (e) { return e.formaPagoUsuario; }],
    ['ID COMISIÓN', function (e) { return e.idComision; }], ['ID USUARIO', function (e) { return e.idUsuario; }], ['ID PROYECTO', function (e) { return e.idProyecto; }]
  ];

  /* ---------- Excel (.xlsx) sin librerías: ZIP con compresión nativa del navegador ---------- */
  var CRC = (function () { var t = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(crc, u8) { for (var i = 0; i < u8.length; i++) crc = CRC[(crc ^ u8[i]) & 0xFF] ^ (crc >>> 8); return crc; }
  var enc = new TextEncoder();
  function entrada(nombre) {
    var cs = new CompressionStream('deflate-raw'), w = cs.writable.getWriter(), trozos = [], comp = 0, crc = 0xFFFFFFFF, tam = 0;
    var lector = (async function () { var r = cs.readable.getReader(); for (;;) { var x = await r.read(); if (x.done) break; trozos.push(x.value); comp += x.value.length; } })();
    return {
      escribir: async function (texto) { var u = enc.encode(texto); crc = crc32(crc, u); tam += u.length; await w.write(u); },
      cerrar: async function () { await w.close(); await lector; return { nombre: nombre, crc: (crc ^ 0xFFFFFFFF) >>> 0, tam: tam, comp: comp, trozos: trozos }; }
    };
  }
  function zip(archivos) {
    var partes = [], central = [], pos = 0;
    function h(n, b) { var a = new Uint8Array(b); for (var i = 0; i < b; i++) a[i] = (n >>> (8 * i)) & 0xFF; return a; }
    archivos.forEach(function (f) {
      var nom = enc.encode(f.nombre);
      var loc = [h(0x04034b50, 4), h(20, 2), h(0x0800, 2), h(8, 2), h(0, 2), h(0, 2), h(f.crc, 4), h(f.comp, 4), h(f.tam, 4), h(nom.length, 2), h(0, 2), nom];
      var largo = 30 + nom.length;
      central.push([h(0x02014b50, 4), h(20, 2), h(20, 2), h(0x0800, 2), h(8, 2), h(0, 2), h(0, 2), h(f.crc, 4), h(f.comp, 4), h(f.tam, 4), h(nom.length, 2), h(0, 2), h(0, 2), h(0, 2), h(0, 2), h(0, 4), h(pos, 4), nom]);
      partes = partes.concat(loc, f.trozos); pos += largo + f.comp;
    });
    var ini = pos, tamC = 0;
    central.forEach(function (c) { c.forEach(function (x) { tamC += x.length; }); partes = partes.concat(c); });
    partes.push(h(0x06054b50, 4), h(0, 2), h(0, 2), h(archivos.length, 2), h(archivos.length, 2), h(tamC, 4), h(ini, 4), h(0, 2));
    return new Blob(partes, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  var MALOS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
  function esc(s) { return String(s).replace(MALOS, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  var NUM = /^-?(0|[1-9]\d{0,14})(\.\d+)?$/;
  function celda(v, estilo) {
    if (v === null || v === undefined || v === '') return '<c/>';
    if (typeof v === 'number' && isFinite(v)) return '<c><v>' + v + '</v></c>';
    var s = String(v).trim();
    if (!estilo && NUM.test(s) && s.length < 16) return '<c><v>' + s + '</v></c>';
    return '<c t="inlineStr"' + (estilo ? ' s="1"' : '') + '><is><t xml:space="preserve">' + esc(s) + '</t></is></c>';
  }
  function letra(n) { var s = ''; n++; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  async function hacerExcel(hojas, nombreArchivo, ui) {
    var lista = [];
    hojas.forEach(function (h) {
      var n = Math.max(h.filas.length, 1);
      for (var d = 0, k = 1; d < n; d += MAX_FILAS_HOJA, k++) lista.push({ nombre: k === 1 ? h.nombre : h.nombre + ' ' + k, enc: h.encabezados, filas: h.filas, desde: d, hasta: Math.min(d + MAX_FILAS_HOJA, h.filas.length) });
    });
    var ns = 'http://schemas.openxmlformats.org/', arch = [];
    async function fijo(nombre, txt) { var e = entrada(nombre); await e.escribir(txt); arch.push(await e.cerrar()); }
    await fijo('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      lista.map(function (h, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>');
    await fijo('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + ns + 'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    await fijo('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + ns + 'officeDocument/2006/relationships"><sheets>' +
      lista.map(function (h, i) { return '<sheet name="' + esc(h.nombre).slice(0, 31) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets><definedNames>' +
      lista.map(function (h, i) { var n = h.hasta - h.desde; return n ? '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + esc(h.nombre).slice(0, 31) + '\'!$A$1:$' + letra(h.enc.length - 1) + '$' + (n + 1) + '</definedName>' : ''; }).join('') + '</definedNames></workbook>');
    await fijo('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + ns + 'package/2006/relationships">' +
      lista.map(function (h, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="' + ns + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') +
      '<Relationship Id="rId' + (lista.length + 1) + '" Type="' + ns + 'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    await fijo('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="' + ns + 'spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B3D6E"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
    for (var i = 0; i < lista.length; i++) {
      var h = lista[i], e = entrada('xl/worksheets/sheet' + (i + 1) + '.xml');
      await e.escribir('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="' + ns + 'spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData><row>' +
        h.enc.map(function (x) { return celda(x, true); }).join('') + '</row>');
      var buf = [];
      for (var r = h.desde; r < h.hasta; r++) {
        var f = h.filas[r], s = '<row>';
        for (var c = 0; c < f.length; c++) s += celda(f[c]);
        buf.push(s + '</row>');
        if (buf.length >= 3000) {
          await e.escribir(buf.join('')); buf = [];
          ui.msg('Armando el Excel… hoja "' + h.nombre + '" ' + Math.round(100 * (r - h.desde) / Math.max(h.hasta - h.desde, 1)) + '%\nNo cierres la pestaña.');
        }
      }
      if (buf.length) await e.escribir(buf.join(''));
      await e.escribir('</sheetData>' + (h.hasta > h.desde ? '<autoFilter ref="A1:' + letra(h.enc.length - 1) + (h.hasta - h.desde + 1) + '"/>' : '') + '</worksheet>');
      arch.push(await e.cerrar());
    }
    var blob = zip(arch), url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = nombreArchivo + '.xlsx'; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
  }

  /* ---------- Panel ---------- */
  var css = document.createElement('style');
  css.textContent = '#dc-fondo{position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:2147483646}#dc-panel{position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);width:620px;max-width:95vw;max-height:94vh;overflow:auto;background:#fff;border-radius:14px;box-shadow:0 10px 40px rgba(0,0,0,.4);z-index:2147483647;font-family:Segoe UI,Arial,sans-serif;color:#222;padding:20px 24px;text-align:left}' +
    '#dc-panel *{box-sizing:border-box;font-family:inherit}#dc-panel h2{margin:0 0 2px;font-size:20px;color:#0b3d6e}#dc-panel p{margin:0 0 10px;font-size:13px;color:#555}' +
    '.dc-mod{display:flex;gap:10px;align-items:flex-start;border:2px solid #dde3ea;border-radius:10px;padding:9px 12px;margin-bottom:7px;cursor:pointer;color:#222}.dc-mod.sel{border-color:#1a7f37;background:#f2fbf4}.dc-mod b{font-size:15px}.dc-mod small{display:block;color:#666;font-size:12px;margin-top:2px}' +
    '.dc-tit{font-size:14px;font-weight:700;margin:12px 0 5px;color:#0b3d6e}.dc-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:5px}.dc-grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:5px}' +
    '.dc-grid label,.dc-grid3 label{border:1px solid #ccd;border-radius:8px;padding:5px 8px;font-size:13px;cursor:pointer;display:flex;gap:6px;align-items:center;color:#222;background:#fff}' +
    '.dc-sel{font-size:14px;padding:4px 6px;border-radius:6px;border:1px solid #ccd;color:#222;background:#fff}.dc-lista{max-height:170px;overflow:auto;border:1px solid #ccd;border-radius:8px;padding:6px 8px;margin-top:5px;background:#fafbfc}.dc-lista label{display:flex;gap:6px;font-size:13px;padding:2px 0;cursor:pointer;color:#222}' +
    '.dc-btn{border:0;border-radius:8px;padding:10px 18px;font-size:15px;cursor:pointer;font-weight:600}#dc-ir{background:#1a7f37;color:#fff}#dc-ir:disabled{background:#9bb;cursor:default}#dc-cerrar{background:#eee;color:#333}' +
    '#dc-barra{height:14px;background:#eee;border-radius:7px;overflow:hidden;margin:14px 0 6px;display:none}#dc-barra div{height:100%;width:0;background:#1a7f37;transition:width .3s}#dc-estado{font-size:13px;min-height:20px;white-space:pre-line;color:#222}#dc-hechos{font-size:13px;color:#1a7f37;white-space:pre-line}.dc-ayuda{font-size:12px;color:#777;margin-top:4px}';
  document.head.appendChild(css);
  var fondo = document.createElement('div'); fondo.id = 'dc-fondo';
  var panel = document.createElement('div'); panel.id = 'dc-panel';
  panel.innerHTML = '<h2>⬇ Descargas CRM <span style="font-size:12px;color:#999;font-weight:400">' + VERSION + ' · CRM Terrenos nuevo</span></h2>' +
    '<p>1. Elige qué quieres descargar. &nbsp;2. Marca años, desarrollos y productos. &nbsp;3. Presiona <b>Descargar</b>.</p>' +
    '<div id="dc-mods"></div><div id="dc-op"></div><div id="dc-barra"><div></div></div><div id="dc-estado"></div><div id="dc-hechos"></div>' +
    '<div style="display:flex;gap:10px;justify-content:flex-end;margin-top:12px"><button class="dc-btn" id="dc-cerrar">Cerrar</button><button class="dc-btn" id="dc-ir">Descargar</button></div>';
  document.body.appendChild(fondo); document.body.appendChild(panel);
  var $ = function (s) { return panel.querySelector(s); };
  var cancelado = false, corriendo = false, modulo = null, proyectos = null;
  var ui = {
    msg: function (t) { $('#dc-estado').textContent = t; }, hecho: function (t) { $('#dc-hechos').textContent = t; },
    barra: function (p) { var b = $('#dc-barra'); b.style.display = 'block'; b.firstChild.style.width = Math.max(0, Math.min(100, p)) + '%'; },
    cancelado: function () { return cancelado; }
  };
  function bloquear(si) { $('#dc-ir').disabled = si; panel.querySelectorAll('#dc-op input,#dc-op select,.dc-mod').forEach(function (x) { x.style.pointerEvents = si ? 'none' : ''; if (x.tagName !== 'DIV') x.disabled = si; }); }
  $('#dc-cerrar').onclick = function () {
    if (corriendo && !confirm('La descarga sigue en proceso. ¿Seguro que quieres cancelarla?')) return;
    cancelado = true; fondo.remove(); panel.remove(); css.remove();
  };

  function htmlAnios(marcados) {
    var s = '<div class="dc-tit">Años</div><div class="dc-grid">';
    for (var a = 2020; a <= ANIO; a++) s += '<label><input type="checkbox" class="dc-anio" value="' + a + '"' + (marcados.indexOf(a) >= 0 ? ' checked' : '') + '> ' + a + '</label>';
    return s + '</div><label style="font-size:13px;cursor:pointer;display:inline-flex;gap:6px;margin-top:5px"><input type="checkbox" id="dc-todos-anios"> Marcar todos los años</label>';
  }
  function htmlMeses() {
    var o = MESES.map(function (m, i) { return '<option value="' + (i + 1) + '">' + m.charAt(0) + m.slice(1).toLowerCase() + '</option>'; }).join('');
    return '<div class="dc-tit">Meses <span style="font-weight:400;color:#777">(por fecha de dispersión)</span></div>de <select id="dc-m1" class="dc-sel">' + o + '</select> a <select id="dc-m2" class="dc-sel">' + o + '</select>' +
      '<div class="dc-ayuda">Enero a Diciembre = año completo. Para solo el mes pasado elige ese mes en ambos lados.</div>';
  }
  function htmlProductos() {
    return '<div class="dc-tit">Productos</div><div class="dc-grid3">' + TIPOS.map(function (t) { return '<label><input type="checkbox" class="dc-tipo" value="' + t.id + '" checked> ' + t.nombre + '</label>'; }).join('') + '</div>';
  }
  function htmlDesarrollos() {
    return '<div class="dc-tit">Desarrollos</div><label style="font-size:14px;cursor:pointer;display:inline-flex;gap:6px"><input type="checkbox" id="dc-todos-des" checked> <b>Todos los desarrollos</b> (más rápido)</label>' +
      '<div id="dc-des-caja" style="display:none"><input id="dc-buscar" class="dc-sel" style="width:100%;margin-top:6px" placeholder="Buscar desarrollo… (ej. CDMQRO, Bosques)">' +
      '<div style="font-size:12px;margin-top:4px"><a href="#" id="dc-marcar">Marcar los visibles</a> · <a href="#" id="dc-quitar">Quitar todos</a> · <span id="dc-cuenta">0</span> elegidos</div><div class="dc-lista" id="dc-lista">Cargando lista…</div></div>';
  }
  function prepararComunes() {
    var ta = $('#dc-todos-anios'); if (ta) ta.onchange = function () { panel.querySelectorAll('.dc-anio').forEach(function (x) { x.checked = ta.checked; }); };
    var m1 = $('#dc-m1'), m2 = $('#dc-m2'); if (m1) { m1.value = '1'; m2.value = '12'; }
    var td = $('#dc-todos-des');
    if (td) {
      td.onchange = async function () {
        $('#dc-des-caja').style.display = td.checked ? 'none' : 'block';
        if (!td.checked && !proyectos) {
          try { proyectos = await catalogoProyectos(); } catch (e) { $('#dc-lista').textContent = e.sesion ? 'Tu sesión del CRM se cerró. Vuelve a iniciar sesión.' : 'No se pudo cargar la lista.'; return; }
          $('#dc-lista').innerHTML = proyectos.map(function (p) { return '<label data-n="' + esc(p.nombre.toUpperCase()) + '"><input type="checkbox" class="dc-des" value="' + p.id + '" data-nombre="' + esc(p.nombre) + '"> ' + esc(p.nombre) + '</label>'; }).join('') || 'Sin desarrollos.';
          $('#dc-lista').onchange = cuenta;
        }
      };
      $('#dc-buscar').oninput = function () {
        var q = this.value.trim().toUpperCase();
        panel.querySelectorAll('#dc-lista label').forEach(function (l) { l.style.display = !q || l.getAttribute('data-n').indexOf(q) >= 0 ? '' : 'none'; });
      };
      $('#dc-marcar').onclick = function (ev) { ev.preventDefault(); panel.querySelectorAll('#dc-lista label').forEach(function (l) { if (l.style.display !== 'none') l.firstChild.checked = true; }); cuenta(); };
      $('#dc-quitar').onclick = function (ev) { ev.preventDefault(); panel.querySelectorAll('.dc-des').forEach(function (x) { x.checked = false; }); cuenta(); };
    }
  }
  function cuenta() { $('#dc-cuenta').textContent = panel.querySelectorAll('.dc-des:checked').length; }
  function leerAnios() { return [].slice.call(panel.querySelectorAll('.dc-anio:checked')).map(function (x) { return +x.value; }); }
  function leerTipos() { return TIPOS.filter(function (t) { return panel.querySelector('.dc-tipo[value="' + t.id + '"]').checked; }); }
  function leerDesarrollos() {
    if (!$('#dc-todos-des') || $('#dc-todos-des').checked) return null;
    return [].slice.call(panel.querySelectorAll('.dc-des:checked')).map(function (x) { return { id: +x.value, nombre: x.getAttribute('data-nombre') }; });
  }
  function mesesDe(anio, m1, m2) { var l = [], fin = Math.min(m2, anio === ANIO ? MES : 12); for (var m = m1; m <= fin; m++) l.push(m); return l; }

  /* Módulo 1: Historial (General / Canceladas) en un solo Excel */
  var modHistorial = {
    id: 'historial', nombre: 'Comisiones › Historial (General y Canceladas)',
    desc: 'Varios años, varios desarrollos y productos en UN solo Excel. Mismas columnas que el botón "Exportar" del CRM.',
    html: function () {
      return '<div class="dc-tit">¿Qué historial?</div><div class="dc-grid3"><label><input type="checkbox" class="dc-est" value="activas" checked> General (activos)</label><label><input type="checkbox" class="dc-est" value="canceladas"> Canceladas</label></div>' +
        htmlAnios([ANIO]) + htmlMeses() + htmlProductos() + htmlDesarrollos();
    },
    ejecutar: async function () {
      var estados = [].slice.call(panel.querySelectorAll('.dc-est:checked')).map(function (x) { return x.value; });
      var anios = leerAnios(), tipos = leerTipos(), des = leerDesarrollos(), m1 = +$('#dc-m1').value, m2 = +$('#dc-m2').value;
      if (!estados.length) return ui.msg('⚠️ Marca General, Canceladas o ambos.'), false;
      if (!anios.length) return ui.msg('⚠️ Marca al menos un año.'), false;
      if (!tipos.length) return ui.msg('⚠️ Marca al menos un producto.'), false;
      if (m1 > m2) return ui.msg('⚠️ El mes inicial no puede ser mayor que el final.'), false;
      if (des && !des.length) return ui.msg('⚠️ Elige al menos un desarrollo o marca "Todos los desarrollos".'), false;
      var completo = m1 === 1 && m2 === 12, consultas = [];
      estados.forEach(function (est) {
        anios.forEach(function (a) {
          var meses = completo ? [null] : mesesDe(a, m1, m2);
          tipos.forEach(function (t) {
            (des || [null]).forEach(function (p) {
              meses.forEach(function (m) {
                consultas.push({
                  params: { tipo: t.id, anio: a, mes: m, idProyecto: p ? p.id : null, estado: est, ultimoMovimiento: true },
                  etiqueta: (est === 'activas' ? 'GENERAL' : 'CANCELADAS') + ' · ' + a + (m ? ' · ' + MESES[m - 1] : '') + ' · ' + t.nombre + (p ? ' · ' + p.nombre : ''),
                  ctx: { est: est === 'activas' ? 'GENERAL' : 'CANCELADAS', anio: a, tipo: t }
                });
              });
            });
          });
        });
      });
      if (!consultas.length) return ui.msg('⚠️ Esos meses todavía no han pasado en el año elegido.'), false;
      var filas = [], vistos = {}, resumen = {};
      var r = await descargarTodo(consultas, function (d, c) {
        var k = c.est + '|' + c.tipo.id + '|' + d.idPagoI + '|' + d.idUsuario;
        if (vistos[k]) return; vistos[k] = 1;
        var f = [c.est, c.anio, tipoTexto[d.tipo] || c.tipo.nombre.toUpperCase()];
        for (var i = 0; i < COLS_HIST.length; i++) f.push(COLS_HIST[i][1](d));
        filas.push(f);
        var rk = c.est + '|' + c.anio + '|' + f[2]; resumen[rk] = (resumen[rk] || 0) + 1;
      }, ui);
      if (cancelado) return false;
      if (!filas.length) { ui.msg('⚠️ El CRM no regresó registros con esos filtros. No se generó archivo.' + (r.errores.length ? '\nHubo ' + r.errores.length + ' consultas con error: intenta más tarde.' : '')); return false; }
      var hojas = [{ nombre: 'Historial', encabezados: ['HISTORIAL', 'AÑO CONSULTA', 'PRODUCTO'].concat(COLS_HIST.map(function (c) { return c[0]; })), filas: filas },
        { nombre: 'Resumen', encabezados: ['HISTORIAL', 'AÑO', 'PRODUCTO', 'REGISTROS'], filas: Object.keys(resumen).sort().map(function (k) { var p = k.split('|'); return [p[0], +p[1], p[2], resumen[k]]; }) }];
      if (r.errores.length) hojas.push({ nombre: 'Errores', encabezados: ['CONSULTA', 'PÁGINA', 'DETALLE'], filas: r.errores });
      var etq = (estados.length === 2 ? 'GENERAL_Y_CANCELADAS' : estados[0] === 'activas' ? 'GENERAL' : 'CANCELADAS');
      var an = anios.length === 1 ? anios[0] : anios[0] + '-' + anios[anios.length - 1];
      var me = completo ? '' : '_' + MESES[m1 - 1].slice(0, 3) + (m1 === m2 ? '' : '-' + MESES[m2 - 1].slice(0, 3));
      await hacerExcel(hojas, 'HISTORIAL_COMISIONES_' + etq + '_' + an + me + (des ? '_' + des.length + 'DES' : '') + '_' + FECHA, ui);
      ui.hecho('✔ ' + fmt(filas.length) + ' registros en un solo Excel.' + (r.errores.length ? '\n⚠️ ' + r.errores.length + ' consultas fallaron: revisa la hoja "Errores" y repite más tarde.' : ''));
      return true;
    }
  };

  /* Módulo 2: Base para el Sistema Reporte de Comisiones (mismo formato que antes) */
  var ENC_BASE = ['LLAVE', 'FUENTE', 'IDENTIFICADOR', 'PRODUCTO CRM', 'ID', 'ESTATUS', 'SOLICITADO', 'PROYECTO', 'CONDOMINIO', 'LOTE', 'COMISIONISTA', 'PUESTO', 'DISPERSADO POR', 'FECHA CREACION', 'AÑO CONSULTA', 'MES CONSULTA'];
  function filaBase(d, fuente, anio) {
    var t = TIPOS.filter(function (x) { return x.id === d.tipo; })[0] || TIPOS[0];
    /* mismo formato que la base anterior: estatus sin etiquetas extra, clave del desarrollo, lote simple, nombres sin dobles espacios */
    var id = d.idPagoI, sp = function (x) { return x === null || x === undefined ? '' : String(x).replace(/\s+/g, ' ').trim(); };
    return [t.grp + '-' + id, fuente, t.id, t.prod, id, sp(d.estatusActual), d.dispersado, sp(String(d.proyecto || '').split(' - ')[0]), d.condominio, d.lote,
      sp(d.usuario), d.puesto, sp(d.dispersadoPor), d.fechaDispersion, anio, 'AÑO COMPLETO'];
  }
  var modBase = {
    id: 'base', nombre: 'Comisiones › Base para Reporte de Comisiones',
    desc: 'Para el Sistema Reporte de Comisiones (paso 3. Cotejar). Activos y Canceladas de todos los productos. Un Excel por año.',
    html: function () { return htmlAnios([ANIO - 2, ANIO - 1, ANIO]) + '<div class="dc-ayuda">Vienen marcados el año actual y los 2 anteriores (lo que usa el Sistema Reporte de Comisiones). Se baja el año completo de todos los productos y desarrollos (General y Canceladas), un Excel por año.</div>'; },
    ejecutar: async function () {
      var anios = leerAnios();
      if (!anios.length) return ui.msg('⚠️ Marca al menos un año.'), false;
      var hechos = [];
      for (var i = 0; i < anios.length && !cancelado; i++) {
        var a = anios[i], consultas = [];
        ['activas', 'canceladas'].forEach(function (est) {
          TIPOS.forEach(function (t) { consultas.push({ params: { tipo: t.id, anio: a, estado: est, ultimoMovimiento: true }, etiqueta: a + ' · ' + (est === 'activas' ? 'ACTIVOS' : 'CANCELADAS') + ' · ' + t.nombre, ctx: { est: est, tipo: t } }); });
        });
        ui.hecho(hechos.concat(['Año ' + a + ': descargando…']).join('\n'));
        var filas = [], vistos = {};
        var r = await descargarTodo(consultas, function (d, c) {
          if (!d.tipo) d.tipo = c.tipo.id;
          var f = filaBase(d, c.est === 'activas' ? 'ACTIVOS' : 'CANCELADAS', a), k = f[0];
          if (c.est === 'activas') { if (vistos[k] !== undefined) filas[vistos[k]] = f; else { vistos[k] = filas.length; filas.push(f); } }
          else if (vistos[k] === undefined) { vistos[k] = filas.length; filas.push(f); }
        }, ui);
        if (cancelado) return false;
        if (!filas.length) { hechos.push('⚠️ ' + a + ': el CRM no regresó registros (revisa que tu usuario sea de Contraloría).'); ui.hecho(hechos.join('\n')); continue; }
        var res = {}; filas.forEach(function (f) { var k = f[1] + '|' + f[3] + '|' + f[5]; res[k] = (res[k] || 0) + 1; });
        var hojas = [{ nombre: 'Base', encabezados: ENC_BASE, filas: filas },
          { nombre: 'Resumen', encabezados: ['FUENTE', 'PRODUCTO CRM', 'ESTATUS', 'REGISTROS'], filas: Object.keys(res).sort().map(function (k) { var p = k.split('|'); return [p[0], p[1], p[2], res[k]]; }) }];
        if (r.errores.length) hojas.push({ nombre: 'Errores', encabezados: ['CONSULTA', 'PÁGINA', 'DETALLE'], filas: r.errores });
        await hacerExcel(hojas, 'BASE_REPORTE_COMISIONES_' + a + '_' + FECHA, ui);
        hechos.push('✔ ' + a + ': ' + fmt(filas.length) + ' registros' + (r.errores.length ? ' (⚠️ ' + r.errores.length + ' consultas fallaron, ver hoja "Errores")' : ''));
        ui.hecho(hechos.join('\n'));
        await sleep(1200);
      }
      return !cancelado;
    }
  };

  /* Módulo 3: Bases para Controles (Controles por desarrollo y Master General).
     Mismos encabezados que las descargas del CRM anterior, para que los Controles las reconozcan igual. */
  var ESQUEMAS = [{ id: 'anterior', nombre: 'ESQUEMA HISTÓRICO' }, { id: 'motor', nombre: 'ESQUEMA VIGENTE' }];
  function fh(v) { return v ? String(v).replace('T', ' ').replace(/\.\d+Z?$|Z$/, '') : ''; }
  function fdmy(v) { var s = fh(v), m = /^(\d{4})-(\d{2})-(\d{2})(.*)$/.exec(s); return m ? m[3] + '/' + m[2] + '/' + m[1] + m[4] : s; }
  function pct(v) { return v === null || v === undefined || v === '' ? '' : Math.round(Number(v) * 1e6) / 1e8; }
  function contratacion(d) { return (d.contratacion === 15 ? 'CONTRATADO' : (d.contratacion === null || d.contratacion === undefined ? '' : String(d.contratacion))) + (d.tipoProceso || '') + (d.tipoContrato ? ' ( ' + d.tipoContrato + ' )' : ''); }
  function planTxt(d) { return d.plan && d.plan.descripcion ? d.plan.descripcion : 'SIN PLAN'; }
  function etiq(d) { return (d.etiquetas || []).join(', '); }
  var BASES_CTRL = {
    activas: { archivo: 'COMISIONES_ACTIVAS', titulo: 'Comisiones activas', url: '/comisiones/dispersion/secciones/activas',
      cols: [['PROYECTO', function (d) { return d.proyecto; }], ['CONDOMINIO', function (d) { return d.condominio; }], ['LOTE', function (d) { return d.lote; }], ['ID LOTE', function (d) { return d.idLote; }],
        ['CLIENTE', function (d) { return d.cliente; }], ['TIPO DE VENTA', function (d) { return (d.tipoVenta || '') + (d.proceso || ''); }], ['MODALIDAD', function (d) { return d.modalidad; }],
        ['CONTRATACIÓN', contratacion], ['PLAN DE VENTA', planTxt], ['PRECIO FINAL LOTE', function (d) { return d.precio; }], ['% COMISIÓN TOTAL', function (d) { return pct(d.pctComision); }],
        ['IMPORTE COMISIÓN PAGADA', function (d) { return d.comisionPagada; }], ['IMPORTE COMISIÓN PENDIENTE', function (d) { return d.comisionPendiente; }], ['DETALLES', etiq],
        ['FECHA ACTUALIZACIÓN', function (d) { return fh(d.fechaActualizacion); }], ['ID CLIENTE (CRM NUEVO)', function (d) { return d.idCliente; }], ['ID ÚNICO (CRM NUEVO)', function (d) { return d.idUnico; }],
        ['REFERENCIA', function (d) { return d.referencia; }], ['SEDE', function (d) { return d.sede; }], ['ASESOR', function (d) { return d.asesor; }], ['GERENTE', function (d) { return d.gerente; }],
        ['SUBDIRECTOR', function (d) { return d.subdirector; }], ['REGIONAL', function (d) { return d.regional; }], ['FECHA APARTADO', function (d) { return fh(d.fechaApartado); }]] },
    liquidadas: { archivo: 'COMISIONES_LIQUIDADAS', titulo: 'Comisiones liquidadas', url: '/comisiones/dispersion/secciones/liquidadas',
      cols: [['PROYECTO', function (d) { return d.proyecto; }], ['CONDOMINIO', function (d) { return d.condominio; }], ['LOTE', function (d) { return d.lote; }], ['ID LOTE', function (d) { return d.idLote; }],
        ['CLIENTE', function (d) { return d.cliente; }], ['ID CLIENTE', function (d) { return d.idCliente; }], ['ID ÚNICO', function (d) { return d.idUnico || (d.idLote + '-' + d.idCliente); }],
        ['TIPO DE VENTA', function (d) { return (d.tipoVenta || '') + (d.proceso || ''); }], ['MODALIDAD', function (d) { return d.modalidad; }], ['CONTRATACIÓN', contratacion], ['PLAN DE VENTA', planTxt],
        ['PRECIO FINAL LOTE', function (d) { return d.precio; }], ['PORCENTAJE', function (d) { return pct(d.pctComision); }], ['IMPORTE COMISIÓN PAGADA', function (d) { return d.comisionPagada; }],
        ['IMPORTE COMISIÓN PENDIENTE', function (d) { return d.comisionPendiente; }], ['DETALLES', etiq], ['FECHA ACTUALIZACIÓN', function (d) { return fh(d.fechaActualizacion); }],
        ['REFERENCIA', function (d) { return d.referencia; }], ['SEDE', function (d) { return d.sede; }], ['ASESOR', function (d) { return d.asesor; }], ['GERENTE', function (d) { return d.gerente; }],
        ['SUBDIRECTOR', function (d) { return d.subdirector; }], ['REGIONAL', function (d) { return d.regional; }], ['FECHA APARTADO', function (d) { return fh(d.fechaApartado); }]] },
    canceladas: { archivo: 'COMISIONES_CANCELADAS', titulo: 'Comisiones canceladas', url: '/comisiones/dispersion/secciones/canceladas',
      cols: [['ID', function (d) { return d.idLote; }], ['REFERENCIA', function (d) { return d.referencia; }], ['PROYECTO', function (d) { return d.proyecto; }], ['LOTE', function (d) { return d.lote; }],
        ['CLIENTE', function (d) { return d.cliente; }], ['FECHA APARTADO', function (d) { return fdmy(d.fechaApartado); }], ['ID CLIENTE', function (d) { return d.idCliente; }],
        ['ID ÚNICO', function (d) { return d.idUnico || (d.idLote + '-' + d.idCliente); }], ['PLAN VENTA', function (d) { return planTxt(d) + (d.tipoProceso || '') + (d.tipoContrato ? ' ( ' + d.tipoContrato + ' )' : ''); }],
        ['TOTAL', function (d) { return d.comisionTotal; }], ['PRECIO FINAL LOTE', function (d) { return d.precio; }], ['% COMISION TOTAL', function (d) { return pct(d.pctComision); }],
        ['IMPORTE COMISION PAGADA', function (d) { return d.comisionPagada; }],
        ['CONDOMINIO', function (d) { return d.condominio; }], ['MOTIVO', function (d) { return d.motivo; }], ['COMENTARIO', function (d) { return d.comentario; }]] },
    contratados: { archivo: 'LOTES_CONTRATADOS', titulo: 'Lotes contratados', url: '/reportes/lotes-contratados',
      cols: [['PROYECTO', function (d) { return d.desarrollo; }], ['CONDOMINIO', function (d) { return d.condominio; }], ['ID LOTE', function (d) { return d.idLote; }], ['LOTE', function (d) { return d.lote; }],
        ['ID ÚNICO', function (d) { return d.idUnico || (d.idLote + '-' + d.idCliente); }], ['TIPO CONTRATO', function (d) { return d.tipoContrato; }], ['ID CLIENTE', function (d) { return d.idCliente; }],
        ['CLIENTE', function (d) { return d.cliente; }], ['SEDE', function (d) { return d.sede; }], ['REFERENCIA', function (d) { return d.referencia; }], ['ASESOR(ES)', function (d) { return d.asesor; }],
        ['COORDINADOR', function (d) { return d.coordinador; }], ['GERENTE', function (d) { return d.gerente; }], ['SUBDIRECTOR', function (d) { return d.subdirector; }], ['DIRECTOR REGIONAL', function (d) { return d.directorRegional; }],
        ['FECHA DE CONTRATADO', function (d) { return fh(d.fechaProcesoFinalizado); }], ['FECHA DE APARTADO', function (d) { return fh(d.fechaApartado); }],
        ['TIPO DE VENTA', function (d) { return d.tipoVenta; }], ['TIPO DE RESIDENCIA', function (d) { return d.tipoResidencia; }], ['PORCENTAJE ENGANCHE', function (d) { return d.porcentajeEnganche; }],
        ['MONTO ENGANCHE', function (d) { return d.montoEnganche; }], ['VENTA C/ SOBREPRECIO WOOD CITY', function (d) { return d.ventaSobreprecio; }], ['FECHA PRIMER MENSUALIDAD', function (d) { return fh(d.inicioMensualidades); }],
        ['NÚMERO DE MSI', function (d) { return d.sinInteres; }], ['MSI ENGANCHE DIFERIDO', function (d) { return d.mesesDiferidos; }], ['TOTAL DEL PLAZO', function (d) { return d.plazo; }],
        ['EDAD DEL CLIENTE (CF)', function (d) { return d.edad; }], ['SUPERFICIE', function (d) { return d.superficie; }], ['COSTO TOTAL', function (d) { return d.costoTotal; }],
        ['VENTA COMPARTIDA', function (d) { return d.ventaCompartida ? 'SÍ' : 'NO'; }], ['PLAN DE VENTA', function (d) { return d.planVenta; }], ['% DE COMISIÓN TOTAL', function (d) { return d.porcentajeComision; }],
        ['ESTATUS DE COMISIÓN', function (d) { return d.estatusComision; }]] }
  };
  function iso(dt) { return dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0') + '-' + String(dt.getDate()).padStart(2, '0'); }
  var modControles = {
    id: 'controles', nombre: 'Comisiones › Bases para Controles',
    desc: 'Para "Controles por desarrollo" y el "Master General de Controles". Baja Activas, Liquidadas, Canceladas (esquema histórico y vigente) y Lotes contratados: un Excel por base, listo para el paso "Descargas del CRM".',
    html: function () {
      var ini = new Date(ANIO, MES - 8, 1);
      return '<div class="dc-tit">¿Qué bases?</div><div class="dc-grid">' +
        ['activas|Activas', 'liquidadas|Liquidadas', 'canceladas|Canceladas', 'contratados|Lotes contratados'].map(function (x) { var p = x.split('|'); return '<label><input type="checkbox" class="dc-bc" value="' + p[0] + '" checked> ' + p[1] + '</label>'; }).join('') + '</div>' +
        '<div class="dc-ayuda">Activas, Liquidadas y Canceladas traen todos los desarrollos (la herramienta filtra el tuyo).</div>' +
        '<div class="dc-tit">Lotes contratados <span style="font-weight:400;color:#777">(el CRM filtra por fecha de apartado)</span></div>del <input type="date" id="dc-f1" class="dc-sel" value="' + iso(ini) + '"> al <input type="date" id="dc-f2" class="dc-sel" value="' + FECHA + '">' +
        '<div class="dc-ayuda">Ya viene puesto desde 6 meses antes del mes pasado hasta hoy: un contrato se firma hasta meses después del apartado y así no se pierde ninguno.</div>';
    },
    ejecutar: async function () {
      var sel = [].slice.call(panel.querySelectorAll('.dc-bc:checked')).map(function (x) { return x.value; });
      var f1 = $('#dc-f1').value, f2 = $('#dc-f2').value;
      if (!sel.length) return ui.msg('⚠️ Marca al menos una base.'), false;
      if (sel.indexOf('contratados') >= 0 && (!f1 || !f2 || f1 > f2)) return ui.msg('⚠️ Revisa las fechas de Lotes contratados.'), false;
      var hechos = [];
      for (var i = 0; i < sel.length && !cancelado; i++) {
        var b = BASES_CTRL[sel[i]], consultas = [];
        if (sel[i] === 'contratados') consultas.push({ url: RAIZ + b.url, lim: 1000, params: { fechaInicio: f1, fechaFin: f2 }, etiqueta: b.titulo + ' ' + f1 + ' a ' + f2, ctx: { esq: '' } });
        else ESQUEMAS.forEach(function (e) { consultas.push({ url: RAIZ + b.url, lim: 100, params: { origen: e.id }, etiqueta: b.titulo + ' · ' + e.nombre, ctx: { esq: e.nombre } }); });
        ui.hecho(hechos.concat([b.titulo + ': descargando…']).join('\n'));
        var filas = [], porEsq = {};
        var r = await descargarTodo(consultas, function (d, c) {
          var f = []; for (var k = 0; k < b.cols.length; k++) f.push(b.cols[k][1](d));
          if (c.esq) f.push(c.esq);
          filas.push(f); porEsq[c.esq || 'TOTAL'] = (porEsq[c.esq || 'TOTAL'] || 0) + 1;
        }, ui);
        if (cancelado) return false;
        var enc = b.cols.map(function (c) { return c[0]; }); if (sel[i] !== 'contratados') enc.push('ESQUEMA');
        var hojas = [{ nombre: b.titulo, encabezados: enc, filas: filas }];
        if (r.errores.length) hojas.push({ nombre: 'Errores', encabezados: ['CONSULTA', 'PÁGINA', 'DETALLE'], filas: r.errores });
        await hacerExcel(hojas, b.archivo + (sel[i] === 'contratados' ? '_' + f1 + '_a_' + f2 : '') + '_' + FECHA, ui);
        hechos.push('✔ ' + b.titulo + ': ' + fmt(filas.length) + ' registros' + (Object.keys(porEsq).length > 1 ? ' (' + Object.keys(porEsq).map(function (k) { return k.toLowerCase() + ' ' + fmt(porEsq[k]); }).join(', ') + ')' : '') +
          (r.errores.length ? ' ⚠️ ' + r.errores.length + ' consultas fallaron (hoja "Errores"): repite esta base.' : ''));
        ui.hecho(hechos.join('\n'));
        await sleep(1200);
      }
      return !cancelado;
    }
  };

  var MODULOS = [modHistorial, modBase, modControles];
  $('#dc-mods').innerHTML = MODULOS.map(function (m) { return '<div class="dc-mod" data-id="' + m.id + '"><input type="radio" name="dc-m"><div><b>' + m.nombre + '</b><small>' + m.desc + '</small></div></div>'; }).join('');
  panel.querySelectorAll('.dc-mod').forEach(function (div) {
    div.onclick = function () {
      if (corriendo) return;
      panel.querySelectorAll('.dc-mod').forEach(function (x) { x.classList.remove('sel'); x.querySelector('input').checked = false; });
      div.classList.add('sel'); div.querySelector('input').checked = true;
      modulo = MODULOS.filter(function (m) { return m.id === div.getAttribute('data-id'); })[0];
      $('#dc-op').innerHTML = modulo.html(); prepararComunes(); ui.msg(''); ui.hecho('');
    };
  });
  var pre = (window.DC_MODULO_INICIAL || 'historial');
  var prediv = panel.querySelector('.dc-mod[data-id="' + pre + '"]'); if (prediv) prediv.click();

  $('#dc-ir').onclick = async function () {
    if (!modulo) return ui.msg('⚠️ Primero elige qué quieres descargar.');
    if (!token()) return ui.msg('❌ No encontré tu sesión del CRM. Inicia sesión y vuelve a dar clic en el favorito.');
    if (typeof CompressionStream === 'undefined') return ui.msg('❌ Este navegador es muy antiguo. Usa Google Chrome actualizado.');
    corriendo = true; bloquear(true); ui.hecho(''); ui.barra(0);
    var t0 = Date.now();
    try {
      var ok = await modulo.ejecutar();
      if (ok !== false && !cancelado) {
        ui.barra(100);
        var min = Math.round((Date.now() - t0) / 60000);
        ui.msg('✅ ¡Listo! Terminó en ' + (min ? min + ' min' : 'menos de 1 min') + '. El archivo está en tu carpeta de Descargas.' + (modulo.id !== 'historial' ? '\nSi Chrome pregunta si permites descargar varios archivos, elige "Permitir".' : ''));
      }
    } catch (e) {
      ui.msg(e.sesion ? '❌ Tu sesión del CRM se cerró. Vuelve a iniciar sesión y repite la descarga.' : '❌ Ocurrió un problema: ' + (e.message || e) + '\nRecarga la página (F5) e intenta de nuevo.');
    } finally { corriendo = false; bloquear(false); }
  };
})();
