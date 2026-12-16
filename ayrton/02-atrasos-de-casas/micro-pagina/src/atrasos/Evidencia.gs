/**
 * Evidencia de las justificaciones (08/12/2026). En «Seguimiento», la columna «Evidencia» trae una liga por renglón
 * cuando «¿Se multa?» es «No» o «Una parte»: abre esta página (doGet ?evidencia=1&s=AAAA-MM-DD&l=LOTE&e=ESTATUS).
 *
 * Los archivos se guardan en la carpeta de la semana: salidas/atrasos-casas/<SEMANA …>/EVIDENCIAS/<LOTE>/. La página
 * corre con la cuenta dueña (la única que escribe en Drive y en la hoja). Después de subir o al abrir, se anota cuántos
 * archivos hay en la columna oculta «Archivos de evidencia»; con 0, «Qué no cuadra» pide la evidencia y el renglón no
 * se cierra ni va a CH (la evidencia es obligatoria para perdonar).
 */
var Evidencia = (function () {
  var RUTA_SALIDAS = 'salidas/atrasos-casas';
  var MAX_MB = 15;
  var COL_N = 'Archivos de evidencia';

  // ── puro (tests/evidencia.test.js) ──────────────────────────────────────────────────────────────────────────────
  /** Nombre de archivo sin caracteres que Drive o Windows no aceptan, con un largo razonable. */
  function nombreSeguro(n) {
    var t = String(n || '').replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '_').replace(/\s+/g, ' ').trim();
    if (!t || /^\.+$/.test(t)) t = 'evidencia';
    if (t.length > 120) {
      var m = /(\.[A-Za-z0-9]{1,8})$/.exec(t);
      t = t.slice(0, 120 - (m ? m[1].length : 0)) + (m ? m[1] : '');
    }
    return t;
  }

  /** archivos = [{ nombre, tipo, datos (base64) }] → '' si están bien, o el error para la persona. */
  function validar(archivos) {
    if (!archivos || !archivos.length) return 'No elegiste ningún archivo.';
    if (archivos.length > 20) return 'Sube como máximo 20 archivos a la vez.';
    for (var i = 0; i < archivos.length; i++) {
      var a = archivos[i] || {};
      if (!a.datos) return 'El archivo «' + (a.nombre || i + 1) + '» llegó vacío.';
      var mb = String(a.datos).length * 3 / 4 / 1048576;
      if (mb > MAX_MB) return 'El archivo «' + a.nombre + '» pesa ' + mb.toFixed(1) + ' MB: el máximo es ' + MAX_MB + ' MB.';
    }
    return '';
  }

  /** Los parámetros de la liga → { semana 'AAAA-MM-DD', lote, estatus } o null si faltan. */
  function parametros(p) {
    p = p || {};
    var s = String(p.s || '').trim(), l = String(p.l || '').trim().toUpperCase(), e = String(p.e || '').trim().toUpperCase();
    if (!/^\d{4}-\d\d-\d\d$/.test(s) || !l) return null;
    return { semana: s, lote: l, estatus: e };
  }

  // ── Drive y la hoja ───────────────────────────────────────────────────────────────────────────────────────────
  function renglon(q) {
    var ctx = Evaluador.abrir(), h = ctx.h, col = ctx.col, tz = ctx.tz;
    ['Semana', 'Lote', 'Estatus CRM'].forEach(function (c) {
      if (!col[c]) throw new Error('A «Seguimiento» le falta la columna «' + c + '».');
    });
    var n = Math.max(h.getLastRow() - ctx.F1 + 1, 0);
    if (!n) return null;
    var v = h.getRange(ctx.F1, 1, n, ctx.enc.length).getValues();
    for (var i = 0; i < n; i++) {
      var f = v[i], s = Evaluador.texto(f[col['Semana'] - 1], tz);
      if (String(s).slice(0, 10) !== q.semana) continue;
      if (String(f[col['Lote'] - 1]).trim().toUpperCase() !== q.lote) continue;
      if (q.estatus && String(f[col['Estatus CRM'] - 1]).trim().toUpperCase() !== q.estatus) continue;
      var o = {};
      ctx.enc.forEach(function (t, j) { if (t) o[t] = f[j]; });
      return { ctx: ctx, fila: ctx.F1 + i, datos: o };
    }
    return enHistorico(q, ctx);
  }

  /** Si el renglón ya pasó a «Histórico» (08/12/2026): solo se puede ver, ya no subir ni quitar. */
  function enHistorico(q, ctx) {
    var hh = ctx.ss.getSheetByName(Evaluador.HISTORICO), E = Evaluador.ENC_HIST, tz = ctx.tz;
    if (!hh || hh.getLastRow() <= E) return null;
    var enc = hh.getRange(E, 1, 1, hh.getLastColumn()).getDisplayValues()[0];
    var cs = enc.indexOf('Semana'), cl = enc.indexOf('Lote'), ce = enc.indexOf('Estatus CRM');
    if (cs < 0 || cl < 0) return null;
    var v = hh.getRange(E + 1, 1, hh.getLastRow() - E, enc.length).getValues();
    for (var i = v.length - 1; i >= 0; i--) {
      var f = v[i];
      if (String(Evaluador.texto(f[cs], tz)).slice(0, 10) !== q.semana) continue;
      if (String(f[cl]).trim().toUpperCase() !== q.lote) continue;
      if (q.estatus && ce >= 0 && String(f[ce]).trim().toUpperCase() !== q.estatus) continue;
      var o = {};
      enc.forEach(function (t, j) { if (t) o[t] = f[j]; });
      return { ctx: ctx, fila: E + 1 + i, datos: o, historico: true };
    }
    return null;
  }

  function soloVer(r) {
    if (r.historico) throw new Error('Este renglón ya se cerró y pasó al "Histórico": su evidencia solo se puede ver.');
  }

  function carpeta(q, crear) {
    var sem = AtrasosLogica.semana(q.semana);
    var ruta = RUTA_SALIDAS + '/' + AtrasosLogica.nombreCarpeta(sem.lunes, sem.viernes) + '/EVIDENCIAS/' + nombreSeguro(q.lote);
    return crear ? Config.carpeta(ruta) : Config.carpetaBajo(Config.carpetaRaiz().getId(), ruta, false);
  }

  /** Miniatura PNG (data URL) de imágenes y PDF; '' si Drive todavía no la tiene. */
  function miniatura(f) {
    try {
      var t = f.getThumbnail();
      return t && t.getBytes().length < 400000 ? 'data:image/png;base64,' + Utilities.base64Encode(t.getBytes()) : '';
    } catch (e) { return ''; }
  }

  function lista(c) {
    var out = [];
    if (!c) return out;
    var it = c.getFiles();
    while (it.hasNext()) {
      var f = it.next();
      out.push({ id: f.getId(), nombre: f.getName(), mime: f.getMimeType(), url: f.getUrl(),
                 fecha: f.getDateCreated().toISOString(), kb: Math.round(f.getSize() / 1024), mini: out.length < 40 ? miniatura(f) : '' });
    }
    return out.sort(function (a, b) { return a.fecha < b.fecha ? -1 : 1; });
  }

  /** El archivo si es de la carpeta de ese lote (nadie abre otra cosa con un id ajeno). */
  function suyo(q, id) {
    var c = carpeta(q, false);
    if (!c) throw new Error('Ese lote todavía no tiene evidencia.');
    var f = DriveApp.getFileById(String(id || ''));
    var it = f.getParents();
    while (it.hasNext()) if (it.next().getId() === c.getId()) return { f: f, c: c };
    throw new Error('Ese archivo no es de la evidencia de ' + q.lote + '.');
  }

  /** Anota en «Archivos de evidencia» cuántos hay (si la hoja ya tiene la columna). */
  function anotar(r, n) {
    var c = r.ctx.col[COL_N];
    if (!r.historico && c && Number(r.datos[COL_N] || 0) !== n) r.ctx.h.getRange(r.fila, c).setValue(n);
  }

  function resumen(r, q, c) {
    var d = r.datos, archivos = lista(c);
    anotar(r, archivos.length);
    return {
      lote: q.lote, semana: q.semana, area: String(d['Área'] || ''), estatus: String(d['Estatus CRM'] || ''),
      multa: String(d['¿Se multa?'] || ''), justificacion: String(d['Justificación'] || ''),
      comentario: String(d['Comentario'] || ''), archivos: archivos, carpeta: c ? c.getUrl() : '',
      entorno: Config.esPruebas() ? 'PRUEBAS' : 'REAL', historico: !!r.historico
    };
  }

  function ver(p) {
    var q = parametros(p);
    if (!q) throw new Error('La liga está incompleta: ábrela otra vez desde la columna «Evidencia» de «Seguimiento».');
    var r = renglon(q);
    if (!r) throw new Error('No encontré el lote ' + q.lote + ' de la semana ' + q.semana + ' en «Seguimiento».');
    return resumen(r, q, carpeta(q, false));
  }

  /** Para el visor: el archivo completo (base64). */
  function archivo(p, id) {
    var q = parametros(p);
    if (!q) throw new Error('La liga está incompleta.');
    var f = suyo(q, id).f;
    if (f.getSize() > MAX_MB * 1048576) throw new Error('Es muy grande para verlo aquí: ábrelo en Drive.');
    return { nombre: f.getName(), mime: f.getMimeType(), datos: Utilities.base64Encode(f.getBlob().getBytes()), url: f.getUrl() };
  }

  /** Quita un archivo (a la papelera de Drive, se puede recuperar 30 días) y recuenta. */
  function quitar(p, id) {
    var q = parametros(p);
    if (!q) throw new Error('La liga está incompleta.');
    var r = renglon(q);
    if (!r) throw new Error('No encontré el lote ' + q.lote + ' de la semana ' + q.semana + ' en «Seguimiento».');
    soloVer(r);
    var x = suyo(q, id), nombre = x.f.getName();
    x.f.setTrashed(true);
    Bitacora.registrar('atrasos', 'Evidencia', 'página', 'ok', 0, q.lote + ' · semana ' + q.semana + ' · quitó «' + nombre + '»');
    return resumen(r, q, x.c);
  }

  function subir(p, archivos) {
    var q = parametros(p);
    if (!q) throw new Error('La liga está incompleta: ábrela otra vez desde la columna «Evidencia» de «Seguimiento».');
    var error = validar(archivos);
    if (error) throw new Error(error);
    var r = renglon(q);
    if (!r) throw new Error('No encontré el lote ' + q.lote + ' de la semana ' + q.semana + ' en «Seguimiento».');
    soloVer(r);
    var c = carpeta(q, true), quien = Acceso.correo();
    archivos.forEach(function (a) {
      var blob = Utilities.newBlob(Utilities.base64Decode(a.datos), a.tipo || 'application/octet-stream', nombreSeguro(a.nombre));
      c.createFile(blob).setDescription('Evidencia de ' + q.lote + ' (semana ' + q.semana + ') · subió ' + quien);
    });
    Bitacora.registrar('atrasos', 'Evidencia', 'página', 'ok', 0, q.lote + ' · semana ' + q.semana + ' · ' + archivos.length + ' archivo(s)');
    return resumen(r, q, c);
  }

  return { ver: ver, subir: subir, archivo: archivo, quitar: quitar, nombreSeguro: nombreSeguro, validar: validar, parametros: parametros, COL_N: COL_N };
})();

if (typeof module !== 'undefined') module.exports = Evidencia;
