/**
 * Vacía los lotes de la semana en el Evaluador (Sheet de dictamen de Contraloría, OM-02).
 *
 * Solo escribe las columnas que le tocan a la micro página (Semana, Área, Lote y «Qué pasó»). Nunca toca lo que
 * captura Contraloría (notificación, respuesta, motivo, evidencia, Enviar a CH) ni las columnas con fórmula.
 * Las columnas se buscan por su encabezado (renglón 6), así que reordenarlas en la hoja no rompe nada.
 * Clave de un renglón: Semana + Área + Lote + Estatus CRM. Si ya existe, solo refresca el contexto.
 *
 * El ID del Sheet vive en la ScriptProperty EVALUADOR_ID (se captura en Configuración). La cuenta que corre la
 * micro página necesita permiso de edición en ese Sheet.
 */
var Evaluador = (function () {
  var ENC = 6, F1 = 7;
  var CLAVE = ['Semana', 'Área', 'Lote', 'Estatus CRM'];
  // campo de AtrasosLogica.lotes → encabezado en la hoja
  var CAMPOS = [
    ['semana', 'Semana'], ['area', 'Área'], ['lote', 'Lote'], ['tipo', 'Tipo'], ['estatus', 'Estatus CRM'],
    ['dias', 'Días de atraso'], ['entrada', 'Entrada al estatus'], ['topografico', 'Topográfico'], ['contrato', 'Contrato'],
    ['rebotes', 'Rebotes'], ['ultimoMovimiento', 'Último movimiento'], ['ejecutivo', 'Ejecutivo del lote (CRM)'],
    ['linea', 'Línea de negocio'], ['idLote', 'ID lote'], ['idProceso', 'ID proceso'],
    ['movimientos', 'Movimientos del lote (detalle)'], ['comentario', 'Comentario completo del último movimiento'],
    ['detalle', 'Detalle del atraso'], ['paso', 'Núm. estatus'], ['recorrido', 'Recorrido por estatus']
  ];
  // columnas nuevas (08/12/2026): si la hoja todavía no las tiene, se omiten en vez de detener la corrida
  var OPCIONALES = ['Núm. estatus', 'Recorrido por estatus'];
  // al refrescar un renglón existente no se tocan la clave ni el tipo
  var REFRESCA = CAMPOS.filter(function (c) { return CLAVE.indexOf(c[1]) < 0 && c[0] !== 'tipo'; });

  function props() { return PropertiesService.getScriptProperties(); }

  // El Evaluador de PRUEBAS (copia del OM-02, 01/12/2026). El proyecto Real nunca escribe en él: así no se mezclan
  // los dos entornos. El REAL es el original OM-02 (1Cbyi92HjkVEB6rnvnrKXr-hU9PzY5CdYM6cnwVOV9sA).
  var PRUEBAS_ID = '1RcXHN-IVZdDN_N-lpIEEMmPGmLKeFp3HEhU7JtfE_B4';
  function revisarEntorno(id) {
    if (id === PRUEBAS_ID && !Config.esPruebas()) {
      throw new Error('Esta es la página REAL y está conectada al Evaluador de pruebas. Conecta el Evaluador real en Configuración.');
    }
  }

  function idDe(texto) {
    var m = /\/d\/([a-zA-Z0-9_-]{20,})/.exec(String(texto || ''));
    return m ? m[1] : /^[a-zA-Z0-9_-]{20,}$/.test(String(texto || '').trim()) ? String(texto).trim() : null;
  }

  /**
   * La pestaña donde se vuelcan los lotes. Desde el 07/12/2026 es «Seguimiento», la hoja simple de Silvia
   * (evaluador/hoja_simple.py); si no existe, la del Evaluador detallado (renglón 6 con «Estado», «Siguiente paso» y «Lote»).
   */
  function pestana(ss) {
    var simple = ss.getSheetByName('Seguimiento');
    if (simple && simple.getMaxRows() >= ENC) {
      var e = simple.getRange(ENC, 1, 1, Math.min(simple.getMaxColumns(), 60)).getDisplayValues()[0];
      if (e.indexOf('Lote') >= 0 && e.indexOf('Estado') >= 0) return simple;
    }
    var hojas = ss.getSheets();
    for (var i = 0; i < hojas.length; i++) {
      var h = hojas[i];
      if (h.getMaxRows() < ENC || h.getMaxColumns() < 5) continue;
      var enc = h.getRange(ENC, 1, 1, Math.min(h.getMaxColumns(), 60)).getDisplayValues()[0];
      if (enc.indexOf('Estado') >= 0 && enc.indexOf('Siguiente paso') >= 0 && enc.indexOf('Lote') >= 0) return h;
    }
    throw new Error('No encontré la pestaña del Evaluador (renglón 6 con «Estado», «Siguiente paso» y «Lote»).');
  }

  /** «Lotes excluidos» del Evaluador: [{ lote, estatus, motivo, autorizo, desde, hasta }] ([] si no hay). */
  function excluidos() {
    if (!props().getProperty('EVALUADOR_ID')) return [];
    revisarEntorno(props().getProperty('EVALUADOR_ID'));
    var ss = SpreadsheetApp.openById(props().getProperty('EVALUADOR_ID')), h = ss.getSheetByName('Lotes excluidos');
    if (!h || h.getLastRow() < 4) return [];
    var tz = ss.getSpreadsheetTimeZone();
    return h.getRange(4, 1, h.getLastRow() - 3, 6).getValues().filter(function (r) { return String(r[0]).trim(); })
      .map(function (r) {
        return { lote: String(r[0]).trim(), estatus: String(r[1]).trim(), motivo: String(r[2]).trim(),
                 autorizo: String(r[3]).trim(), desde: texto(r[4], tz) || '', hasta: texto(r[5], tz) || '' };
      });
  }

  function estado() {
    var p = props();
    var id = p.getProperty('EVALUADOR_ID');
    return id ? { configurado: true, url: 'https://docs.google.com/spreadsheets/d/' + id + '/edit',
                  nombre: p.getProperty('EVALUADOR_NOMBRE') || '', pestana: p.getProperty('EVALUADOR_PESTANA') || '' }
              : { configurado: false };
  }

  /** Guarda el Sheet del Evaluador después de comprobar que se puede abrir y que tiene la pestaña. */
  function guardar(urlOId) {
    var id = idDe(urlOId);
    if (!id) throw new Error('Pega la liga del Sheet del Evaluador (https://docs.google.com/spreadsheets/d/…).');
    revisarEntorno(id);
    var ss;
    try { ss = SpreadsheetApp.openById(id); } catch (e) {
      throw new Error('No pude abrir ese Sheet con la cuenta de la micro página. Compártelo con permiso de edición.');
    }
    var h = pestana(ss);
    props().setProperties({ EVALUADOR_ID: id, EVALUADOR_NOMBRE: ss.getName(), EVALUADOR_PESTANA: h.getName() });
    return estado();
  }

  /** 'AAAA-MM-DD' → la medianoche de ese día EN LA ZONA DEL SHEET (si no, el Sheet lo muestra un día antes). */
  function fecha(t, tz) {
    if (!t) return '';
    return Utilities.parseDate(String(t).slice(0, 10), tz, 'yyyy-MM-dd');
  }

  /** Date del Sheet → 'AAAA-MM-DD' en la zona del Sheet. */
  function texto(v, tz) {
    return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v;
  }

  /**
   * «Última actualización» de los indicadores (08/12/2026): la fecha y hora (Ciudad de México) en «Listas»!C1; el recuadro
   * de arriba de «Seguimiento» la lee. Se marca al volcar la semana y al actualizar «Hoy en el CRM».
   */
  function marcarActualizacion(ss) {
    try {
      var li = ss.getSheetByName('Listas');
      if (!li) return;
      if (li.getMaxColumns() < 3) li.insertColumnsAfter(li.getMaxColumns(), 3 - li.getMaxColumns());
      li.getRange(1, 3).setValue(Utilities.formatDate(new Date(), 'America/Mexico_City', 'dd/MM/yyyy HH:mm'));
    } catch (e) { console.warn('Última actualización: ' + e.message); }
  }

  /** Semana · lote · estatus (sin área: al eliminar con pegado no se sabe cuál tenía). */
  function claveEliminado(semana, lote, estatus, tz) {
    var s = semana instanceof Date ? texto(semana, tz) : String(semana).slice(0, 10);
    return [s, String(lote).trim().toUpperCase(), String(estatus).trim().toUpperCase()].join('|');
  }

  /** Lo que Silvia eliminó con «ELIMINAR» en «Área» (pestaña «Eliminados», del menú de la hoja). {clave: true} */
  function eliminados(ss, tz) {
    var h = ss.getSheetByName('Eliminados'), o = {};
    if (!h || h.getLastRow() < 2) return o;
    h.getRange(2, 2, h.getLastRow() - 1, 4).getValues().forEach(function (r) {   // Semana, Área, Lote, Estatus CRM
      if (r[0] && String(r[2]).trim()) o[claveEliminado(r[0], r[2], r[3], tz)] = true;
    });
    return o;
  }

  // ── Histórico (08/12/2026, lo pidió Silvia) ─────────────────────────────────────────────────────────────────────
  // Lo ya depurado (Estado «Cerrado · …»: en CH, justificado o sin días nuevos) sale de «Seguimiento» a la pestaña
  // «Histórico», para que en «Seguimiento» solo quede lo que sigue en juego. Lo hace la cuenta de la micro página
  // (la única que puede borrar renglones con columnas protegidas): cada mañana y al abrir la página (anotarPendientes).
  // El renglón se copia completo (valores, por encabezado) + «Pasó al histórico». «Días de semanas anteriores» también
  // busca en «Histórico» (hoja_simple.py), así que archivar no hace que se cobre doble.
  var HISTORICO = 'Histórico', ENC_HIST = 3, PASO = 'Pasó al histórico';

  /** Puro. ¿Ya está depurado el renglón? */
  function depurado(estado) { return /^Cerrado/.test(String(estado || '').trim()); }

  /** Los encabezados de «Histórico» (renglón 3) sin los vacíos del final. */
  function encHistorico(hh) {
    var e = hh.getRange(ENC_HIST, 1, 1, Math.max(hh.getLastColumn(), 1)).getDisplayValues()[0];
    while (e.length && !e[e.length - 1]) e.pop();
    return e;
  }

  /** La pestaña «Histórico» con todas las columnas de «Seguimiento» (la crea o le agrega las que falten al final). */
  function hojaHistorico(ss, enc) {
    var hh = ss.getSheetByName(HISTORICO);
    var quiero = [PASO].concat(enc.filter(function (t) { return t; }));
    if (!hh) {
      hh = ss.insertSheet(HISTORICO, ss.getSheets().length);
      hh.getRange(1, 1).setValue('HISTÓRICO').setFontWeight('bold').setFontSize(15);
      hh.getRange(2, 1).setValue('Lo que ya se cerró en "Seguimiento" (registrado en CH, justificado o sin días nuevos). ' +
                                 'Lo pasa el sistema solo, cada mañana. No se edita a mano.').setFontStyle('italic');
      hh.getRange(ENC_HIST, 1, 1, quiero.length).setValues([quiero]).setFontWeight('bold');
      hh.setFrozenRows(ENC_HIST);
    }
    var e = encHistorico(hh);
    var faltan = quiero.filter(function (t) { return e.indexOf(t) < 0; });
    if (faltan.length) {
      if (hh.getMaxColumns() < e.length + faltan.length) hh.insertColumnsAfter(hh.getMaxColumns(), e.length + faltan.length - hh.getMaxColumns());
      hh.getRange(ENC_HIST, e.length + 1, 1, faltan.length).setValues([faltan]).setFontWeight('bold');
      e = e.concat(faltan);
    }
    return { h: hh, enc: e };
  }

  /** Lo que ya pasó al «Histórico». {semana|lote|estatus: true} (como claveEliminado). */
  function archivados(ss, tz) {
    var hh = ss.getSheetByName(HISTORICO), o = {};
    if (!hh || hh.getLastRow() <= ENC_HIST) return o;
    var e = encHistorico(hh), cs = e.indexOf('Semana'), cl = e.indexOf('Lote'), ce = e.indexOf('Estatus CRM');
    if (cs < 0 || cl < 0 || ce < 0) return o;
    hh.getRange(ENC_HIST + 1, 1, hh.getLastRow() - ENC_HIST, e.length).getValues().forEach(function (r) {
      if (r[cs] && String(r[cl]).trim()) o[claveEliminado(r[cs], r[cl], r[ce], tz)] = true;
    });
    return o;
  }

  /** La liga de «Evidencia» para el renglón archivado (la misma que arma la fórmula de «Seguimiento»), o su texto. */
  function ligaEvidencia(o, tz) {
    var x = String(o['¿Se multa?'] || '');
    if (x !== 'No' && x !== 'Una parte') return '';
    var n = Number(o['Archivos de evidencia'] || 0), txt = n > 0 ? '✓ ' + n + (n === 1 ? ' archivo' : ' archivos') : 'Sin evidencia';
    var q = '?evidencia=1&s=' + texto(o['Semana'], tz) + '&l=' + encodeURIComponent(String(o['Lote']).trim()) +
            '&e=' + encodeURIComponent(String(o['Estatus CRM'] || '').trim());
    return '=HYPERLINK(\'Listas\'!$B$1&"' + q.replace(/"/g, '""') + '","' + txt + '")';
  }

  /** Pasa a «Histórico» los renglones depurados de «Seguimiento». Devuelve cuántos pasó. */
  function archivar() {
    if (!props().getProperty('EVALUADOR_ID')) return 0;
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return 0;
    try {
      var ctx = abrir(), h = ctx.h, col = ctx.col, enc = ctx.enc, tz = ctx.tz;
      if (!col['Estado'] || !col['Lote'] || !col['Semana']) return 0;
      var n = h.getLastRow() - F1 + 1;
      if (n < 1) return 0;
      var v = h.getRange(F1, 1, n, enc.length).getValues();
      var edo = h.getRange(F1, col['Estado'], n, 1).getDisplayValues();
      var cuales = [];
      for (var i = 0; i < n; i++) {
        if (String(v[i][col['Lote'] - 1]).trim() && depurado(edo[i][0])) cuales.push(i);
      }
      if (!cuales.length) return 0;
      var H = hojaHistorico(ctx.ss, enc), ahora = new Date();
      var salida = cuales.map(function (i) {
        var o = {};
        enc.forEach(function (t, j) { if (t) o[t] = v[i][j]; });
        return H.enc.map(function (t) {
          if (t === PASO) return ahora;
          if (t === 'Evidencia') return ligaEvidencia(o, tz);
          var x = t in o ? o[t] : '';
          return typeof x === 'string' && /^[=+\-@]/.test(x) ? "'" + x : x;      // texto, no fórmula
        });
      });
      var desde = Math.max(H.h.getLastRow(), ENC_HIST) + 1;
      if (desde + salida.length - 1 > H.h.getMaxRows()) H.h.insertRowsAfter(H.h.getMaxRows(), desde + salida.length - 1 - H.h.getMaxRows() + 50);
      H.h.getRange(desde, 1, salida.length, H.enc.length).setValues(salida);
      SpreadsheetApp.flush();
      // primero se copió; ahora se borran, de abajo hacia arriba y por bloques seguidos
      for (var k = cuales.length - 1; k >= 0;) {
        var fin = cuales[k], ini = fin;
        while (k - 1 >= 0 && cuales[k - 1] === ini - 1) { ini--; k--; }
        h.deleteRows(F1 + ini, fin - ini + 1);
        k--;
      }
      marcarActualizacion(ctx.ss);
      return cuales.length;
    } finally {
      lock.releaseLock();
    }
  }

  function claveTexto(semana, area, lote, estatus, tz) {
    var s = semana instanceof Date ? texto(semana, tz) : String(semana).slice(0, 10);
    return [s, String(area).trim(), String(lote).trim().toUpperCase(), String(estatus).trim().toUpperCase()].join('|');
  }

  /** Escribe en un renglón los campos dados, juntando columnas contiguas en una sola llamada. */
  function escribir(h, fila, col, campos, x, tz) {
    var celdas = campos.filter(function (c) { return col[c[1]]; }).map(function (c) {
      var v = x[c[0]];
      if (c[0] === 'semana' || c[0] === 'entrada') v = fecha(v, tz);
      return { col: col[c[1]], v: v == null ? '' : v };
    }).sort(function (a, b) { return a.col - b.col; });
    var i = 0;
    while (i < celdas.length) {
      var j = i;
      while (j + 1 < celdas.length && celdas[j + 1].col === celdas[j].col + 1) j++;
      h.getRange(fila, celdas[i].col, 1, j - i + 1).setValues([celdas.slice(i, j + 1).map(function (c) { return c.v; })]);
      i = j + 1;
    }
  }

  /**
   * Agrega (o refresca) los lotes de la semana. lotes = AtrasosLogica.calcularSemana(...).lotes; lunes = 'AAAA-MM-DD'.
   * Devuelve { nuevos, actualizados, url } o { omitido } si no está configurado.
   */
  /** El Sheet y la pestaña del Evaluador, con el mapa encabezado → número de columna. */
  function abrir() {
    var id = props().getProperty('EVALUADOR_ID');
    if (!id) throw new Error('El Evaluador no está conectado (Configuración → Evaluador).');
    revisarEntorno(id);
    var ss = SpreadsheetApp.openById(id), cache = CacheService.getScriptCache(), k = 'ev_pestana2_' + id;   // 2: desde la hoja simple «Seguimiento» (07/12/2026)
    var nombre = cache.get(k), h = nombre ? ss.getSheetByName(nombre) : null, enc = null;
    if (h) {
      enc = h.getRange(ENC, 1, 1, h.getMaxColumns()).getDisplayValues()[0];
      if (enc.indexOf('Estado') < 0 || enc.indexOf('Lote') < 0) h = null;      // le cambiaron el nombre a otra
    }
    if (!h) {
      h = pestana(ss);
      enc = h.getRange(ENC, 1, 1, h.getMaxColumns()).getDisplayValues()[0];
      cache.put(k, h.getName(), 21600);
    }
    var col = {};
    enc.forEach(function (t, i) { if (t) col[t] = i + 1; });
    return { ss: ss, h: h, enc: enc, col: col, F1: F1, tz: ss.getSpreadsheetTimeZone() };
  }

  /**
   * Pestaña oculta «Excel de la semana» del Evaluador: semana · área · liga del Excel · liga de la carpeta. La usa el
   * menú «Atrasos» de la hoja (crear borradores con el Excel adjunto y abrir la carpeta). Reescribe la semana si ya estaba.
   */
  function anotarExceles(lunes, carpetaUrl, exceles) {
    var id = props().getProperty('EVALUADOR_ID');
    if (!id) return;
    var ss = SpreadsheetApp.openById(id), tz = ss.getSpreadsheetTimeZone(), nombre = 'Excel de la semana';
    var h = ss.getSheetByName(nombre);
    if (!h) {
      h = ss.insertSheet(nombre, ss.getSheets().length);
      h.getRange(1, 1, 1, 4).setValues([['SEMANA', 'ÁREA', 'EXCEL', 'CARPETA']]).setFontWeight('bold');
      h.hideSheet();
    }
    var n = h.getLastRow();
    if (n > 1) {
      var v = h.getRange(2, 1, n - 1, 4).getValues().filter(function (r) { return texto(r[0], tz) !== lunes; });
      h.getRange(2, 1, n - 1, 4).clearContent();
      if (v.length) h.getRange(2, 1, v.length, 4).setValues(v);
    }
    var nuevas = exceles.map(function (x) { return [fecha(lunes, tz), x.area, x.url, carpetaUrl]; });
    if (nuevas.length) h.getRange(h.getLastRow() + 1, 1, nuevas.length, 4).setValues(nuevas);
  }

  /** {'AAAA-MM-DD': true} de las semanas ya anotadas en «Excel de la semana» ({} si no existe la pestaña; null sin Evaluador). */
  function semanasAnotadas() {
    var id = props().getProperty('EVALUADOR_ID');
    if (!id) return null;
    var ss = SpreadsheetApp.openById(id), h = ss.getSheetByName('Excel de la semana'), o = {};
    if (!h || h.getLastRow() < 2) return o;
    var tz = ss.getSpreadsheetTimeZone();
    h.getRange(2, 1, h.getLastRow() - 1, 1).getValues().forEach(function (r) { if (r[0]) o[texto(r[0], tz)] = true; });
    return o;
  }

  function volcar(lunes, lotes) {
    if (!props().getProperty('EVALUADOR_ID')) return { omitido: 'El Evaluador no está configurado (Configuración → Evaluador).' };
    var ctx = abrir(), ss = ctx.ss, h = ctx.h, col = ctx.col, tz = ctx.tz;
    CAMPOS.forEach(function (c) {
      if (!col[c[1]] && OPCIONALES.indexOf(c[1]) < 0) throw new Error('Al Evaluador le falta la columna «' + c[1] + '».');
    });
    var n = Math.max(h.getMaxRows() - F1 + 1, 1);
    var leer = function (nombre) { return h.getRange(F1, col[nombre], n, 1).getValues(); };
    var sem = leer('Semana'), are = leer('Área'), lot = leer('Lote'), est = leer('Estatus CRM');
    var existentes = {}, ultima = F1 - 1;
    for (var i = 0; i < n; i++) {
      if (String(lot[i][0]).trim() === '') continue;
      ultima = F1 + i;
      existentes[claveTexto(sem[i][0], are[i][0], lot[i][0], est[i][0], tz)] = F1 + i;
    }
    var nuevos = 0, actualizados = 0, omitidos = 0, borrados = eliminados(ss, tz), enHist = archivados(ss, tz), yaHist = 0;
    lotes.forEach(function (x) {
      x.semana = lunes;
      if (borrados[claveEliminado(lunes, x.lote, x.estatus, tz)]) { omitidos++; return; }   // Silvia lo eliminó
      if (enHist[claveEliminado(lunes, x.lote, x.estatus, tz)]) { yaHist++; return; }       // ya se cerró y pasó al Histórico
      var k = claveTexto(lunes, x.area, x.lote, x.estatus, tz);
      if (existentes[k]) {
        escribir(h, existentes[k], col, REFRESCA, x, tz);
        actualizados++;
      } else {
        ultima++;
        if (ultima > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 100);
        escribir(h, ultima, col, CAMPOS, x, tz);
        existentes[k] = ultima;
        nuevos++;
      }
    });
    try { notasRebotes(h, col); } catch (e) { console.warn('Notas de rebotes: ' + e.message); }
    try { notasCancelacion(h, col); } catch (e) { console.warn('Notas de cancelación: ' + e.message); }
    marcarActualizacion(ss);
    return { nuevos: nuevos, actualizados: actualizados, eliminados: omitidos, enHistorico: yaHist, url: ss.getUrl() + '#gid=' + h.getSheetId(), pestana: h.getName() };
  }

  /**
   * La nota de cada celda amarilla de «Días nuevos» (07/12/2026): cuántas veces rebotó el lote. Mismo umbral y texto
   * que hoja_simple.py (UMBRAL_REBOTES, nota_rebotes). Las demás celdas quedan sin nota.
   */
  var UMBRAL_REBOTES = 3;
  function notaRebotes(rebotes) {
    var m = /^(\d+) · CRM (\d+) d \/ tramos (\d+) d/.exec(String(rebotes || ''));
    if (!m || Number(m[1]) < UMBRAL_REBOTES) return '';
    return 'Rebotó: ' + m[1] + ' rechazos o correcciones en este estatus (salió y regresó). El CRM cuenta ' + m[2] +
      ' día(s) porque reinicia el conteo en cada regreso; sumando cada vuelta van ' + m[3] + '. Revisa los días antes de multar.';
  }
  /**
   * La nota de la celda roja de «Días de atraso» (08/12/2026): «cancelación a medias». Mismo texto que hoja_simple.py
   * (nota_cancelacion). ultimo = «Último movimiento» (trae la fecha si el motor tuvo el historial).
   */
  function notaCancelacion(ultimo, comentario) {
    if (!/^\s*cancelaci[oó]n de proceso/i.test(String(comentario || ''))) return '';
    var m = /el (\d{2}\/\d{2}\/\d{4})/.exec(String(ultimo || ''));
    return 'Cancelación a medias: el CRM registró "Cancelación de proceso"' + (m ? ' el ' + m[1] : '') + ', pero el lote ' +
      'sigue en proceso, en este estatus, y le siguen sumando días. Lo más probable es que nadie lo esté trabajando. No se ' +
      'avisa ni se multa hasta confirmarlo con el área: si sigue vivo, escribe en "Comentario" qué te dijeron; si está ' +
      'cancelado, agrégalo a la pestaña "Lotes excluidos".';
  }
  function notasCancelacion(h, col) {
    if (!col['Días de atraso'] || !col['Comentario completo del último movimiento']) return;
    var n = h.getLastRow() - F1 + 1;
    if (n < 1) return;
    var cc = h.getRange(F1, col['Comentario completo del último movimiento'], n, 1).getValues();
    var um = col['Último movimiento'] ? h.getRange(F1, col['Último movimiento'], n, 1).getValues() : cc.map(function () { return ['']; });
    h.getRange(F1, col['Días de atraso'], n, 1).setNotes(cc.map(function (r, i) { return [notaCancelacion(um[i][0], r[0])]; }));
  }
  function notasRebotes(h, col) {
    var cd = col['Días a cobrar'] || col['Días nuevos'];          // «Días a cobrar» desde el 08/12/2026
    if (!col['Rebotes'] || !cd) return;
    var n = h.getLastRow() - F1 + 1;
    if (n < 1) return;
    var reb = h.getRange(F1, col['Rebotes'], n, 1).getValues();
    h.getRange(F1, cd, n, 1).setNotes(reb.map(function (r) { return [notaRebotes(r[0])]; }));
  }

  /**
   * Llena «Hoy en el CRM» con la descarga más reciente (d = 'AAAA-MM-DD', filas = el reporte en proceso de ese día).
   * Solo en los renglones abiertos: los «Cerrado» se quedan con lo último que se vio. Devuelve cuántos actualizó.
   */
  function actualizarHoy(d, filas) {
    if (!props().getProperty('EVALUADOR_ID')) return 0;
    var ctx = abrir(), h = ctx.h, col = ctx.col;
    ['Lote', 'Estatus CRM', 'ID proceso', 'Estado', 'Hoy en el CRM'].forEach(function (c) {
      if (!col[c]) throw new Error('A la hoja le falta la columna «' + c + '».');
    });
    var ultima = h.getLastRow();
    if (ultima < F1) return 0;
    var n = ultima - F1 + 1, leer = function (c) { return h.getRange(F1, col[c], n, 1).getValues(); };
    var lot = leer('Lote'), est = leer('Estatus CRM'), idp = leer('ID proceso'), edo = h.getRange(F1, col['Estado'], n, 1).getDisplayValues();
    var destino = h.getRange(F1, col['Hoy en el CRM'], n, 1), hoyV = destino.getValues();
    var porProceso = {};
    AtrasosLogica.unicos(filas).forEach(function (f) { porProceso[String(f.idProceso)] = f; });
    var cambios = 0;
    for (var i = 0; i < n; i++) {
      if (String(lot[i][0]).trim() === '' || String(idp[i][0]).trim() === '' || /^Cerrado/.test(edo[i][0])) continue;
      var t = AtrasosLogica.hoyEnCrm(est[i][0], porProceso[String(idp[i][0]).trim()] || null, d);
      if (t !== hoyV[i][0]) { hoyV[i][0] = t; cambios++; }
    }
    if (cambios) destino.setValues(hoyV);
    marcarActualizacion(ctx.ss);
    return cambios;
  }

  /** El renglón 5, arriba de «Hoy en el CRM»: de cuándo es lo que se ve (o por qué no se pudo actualizar). */
  function avisoHoy(texto, error) {
    if (!props().getProperty('EVALUADOR_ID')) return;
    var ctx = abrir(), c = ctx.col['Hoy en el CRM'];
    if (!c) return;
    ctx.h.getRange(ENC - 1, c).setValue(texto).setFontSize(8).setFontStyle('italic').setWrap(true)
      .setFontColor(error ? '#8A1C24' : '#62676A').setVerticalAlignment('bottom');
  }

  return { estado: estado, guardar: guardar, volcar: volcar, notaRebotes: notaRebotes, notaCancelacion: notaCancelacion, actualizarHoy: actualizarHoy, avisoHoy: avisoHoy, anotarExceles: anotarExceles, semanasAnotadas: semanasAnotadas, abrir: abrir, fecha: fecha, texto: texto, excluidos: excluidos,
           archivar: archivar, depurado: depurado, HISTORICO: HISTORICO, ENC_HIST: ENC_HIST };
})();
