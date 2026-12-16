/**
 * Los .xlsx de Atrasos con el formato de Silvia (el mismo que hoja_detalle / hoja_tabla de generar_atrasos.py).
 * Se arma una Google Sheet temporal, se exporta a .xlsx con la exportación de Drive y se manda a la papelera.
 * Lo único que no viaja es el objeto "Tabla" de Excel: en su lugar va un filtro con el mismo formato.
 */
var AtrasosExcel = (function () {
  var AZUL = '#1F2A5C', AZUL_CLARO = '#DCE6F1', GRIS = '#A6A6A6';
  var FUENTE = 'Franklin Gothic Book';
  var ENCABEZADOS = ['ID LOTE', 'LOTE', 'PROCESO', 'ÚLTIMO', 'DEPARTAMENTO', 'ESTATUS', 'DÍAS DE ATRASO', 'PUESTO',
                     'USUARIO', 'MONTO', 'JUSTIFICACIÓN'];
  var ANCHOS = [9, 18, 28, 11, 15, 10, 9, 13, 32, 11, 38];           // en caracteres de Excel
  var px = function (c) { return Math.round(c * 7 + 10); };

  function fecha(t) {
    if (!t) return '';
    var p = t.split('-');
    return new Date(+p[0], +p[1] - 1, +p[2]);
  }

  function hojaDetalle(h, titulo, filas) {
    h.setName(titulo.slice(0, 31));
    var n = ENCABEZADOS.length;
    h.getRange(1, 1, 1, n).merge().setValue(titulo);
    h.getRange(1, 1, 2, n).setBackground(AZUL).setFontColor('#FFFFFF').setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    h.getRange(2, 1, 1, n).setValues([ENCABEZADOS]).setBorder(true, true, true, true, true, true, GRIS,
                                                                 SpreadsheetApp.BorderStyle.SOLID);
    h.getRange(1, 1, 2, n).setFontFamily(FUENTE).setFontSize(9);
    ANCHOS.forEach(function (a, i) { h.setColumnWidth(i + 1, px(a)); });
    if (filas.length) {
      var valores = filas.map(function (f) {
        return [f.idLote, f.lote, f.proceso, fecha(f.ultimo), f.departamento, f.estatus, f.atraso, f.puesto, f.usuario,
                f.monto, ''];
      });
      var cuerpo = h.getRange(3, 1, valores.length, n);
      cuerpo.setValues(valores).setFontFamily(FUENTE).setFontSize(9).setVerticalAlignment('middle')
        .setHorizontalAlignment('center')
        .setBorder(true, true, true, true, true, true, GRIS, SpreadsheetApp.BorderStyle.SOLID);
      [3, 9, 11].forEach(function (c) { h.getRange(3, c, valores.length, 1).setHorizontalAlignment('left'); });
      h.getRange(3, 4, valores.length, 1).setNumberFormat('dd/mm/yyyy');
      h.getRange(3, 10, valores.length, 1).setNumberFormat('"$"#,##0.00');
      h.getRange(2, 1, valores.length + 1, n).createFilter();
    }
    h.setFrozenRows(2);
  }

  function hojaTabla(h, titulo, lotes) {
    h.setName('Tabla');
    h.getRange('A1:C1').merge().setValue(titulo).setBackground(AZUL).setFontColor('#FFFFFF').setFontWeight('bold')
      .setHorizontalAlignment('center');
    h.getRange('A3:C3').setValues([['DEPARTAMENTO', 'LOTE', 'Recuento distinto de LOTE']]).setBackground(AZUL)
      .setFontColor('#FFFFFF').setFontWeight('bold');
    if (lotes.length) {
      var v = lotes.map(function (l, i) { return [i === 0 ? titulo : '', l, 1]; });
      h.getRange(4, 1, v.length, 3).setValues(v).setBackground(AZUL_CLARO);
      h.getRange(4, 1).setFontWeight('bold');
    }
    var tot = 4 + lotes.length;
    h.getRange(tot, 1, 1, 3).setValues([['Total general', '', lotes.length]]).setBackground(AZUL)
      .setFontColor('#FFFFFF').setFontWeight('bold');
    h.setColumnWidth(1, px(18)); h.setColumnWidth(2, px(20)); h.setColumnWidth(3, px(24));
  }

  function hojaRevisar(h, revisar, cfg) {
    var e2 = cfg.estatus2;
    var enc = ['ID LOTE', 'LOTE', 'PROCESO', 'ÚLTIMO', 'DÍAS HÁBILES', 'ATRASO SI ES ADMON (−' + e2.dias_admon + ')',
               'ATRASO SI ES PROYECTOS (−' + e2.dias_proyectos + ')', 'topografico (crudo)', 'VISTO EN', 'NOTA'];
    h.setName('REVISAR ESTATUS 2');
    h.getRange(1, 1, 1, enc.length).setValues([enc]).setBackground(AZUL).setFontColor('#FFFFFF').setFontWeight('bold');
    var v = revisar.slice().sort(function (a, b) { return b.diasHabiles - a.diasHabiles; }).map(function (a) {
      var proy = a.diasHabiles - e2.dias_proyectos;
      return [a.idLote, a.lote, a.proceso, fecha(a.ultimo), a.diasHabiles, a.diasHabiles - e2.dias_admon, proy,
              a.topografico == null ? '' : a.topografico, a.vistos.map(function (d) { return d.slice(8) + '/' + d.slice(5, 7); }).join(', '),
              proy <= 0 ? 'Atraso solo si lo tiene ADMON: revisar en el historial quién lo tiene.'
                        : 'Atraso para ADMON o PROYECTOS: revisar en el historial quién lo tiene.'];
    });
    if (v.length) {
      h.getRange(2, 1, v.length, enc.length).setValues(v).setFontFamily(FUENTE).setFontSize(9);
      h.getRange(2, 4, v.length, 1).setNumberFormat('dd/mm/yyyy');
    }
    [9, 18, 40, 11, 10, 14, 16, 12, 22, 60].forEach(function (a, i) { h.setColumnWidth(i + 1, px(a)); });
    h.setFrozenRows(1);
  }

  /** Lotes que rebotaron (o sin historial): mismo formato que hoja_rechazos de generar_atrasos.py. */
  function hojaRechazos(h, lista) {
    var enc = ['ID LOTE', 'LOTE', 'PROCESO', 'DEPARTAMENTO', 'ÚLTIMO', 'DÍAS CRM', 'DÍAS SUMANDO TRAMOS', 'VISTO EN',
               'MOVIMIENTOS (últimos días)', 'NOTA'];
    h.setName('REVISAR RECHAZOS');
    h.getRange(1, 1, 1, enc.length).setValues([enc]).setBackground(AZUL).setFontColor('#FFFFFF').setFontWeight('bold');
    var v = lista.slice().sort(function (a, b) {
      return (a.sinHistorial - b.sinHistorial) || (a.area < b.area ? -1 : a.area > b.area ? 1 : 0) ||
        b.diasHabiles - a.diasHabiles;
    }).map(function (a) {
      return [a.idLote, a.lote, a.proceso, a.area, fecha(a.ultimo), a.diasHabiles,
              a.diasTramos == null ? '' : a.diasTramos,
              a.vistos.map(function (d) { return d.slice(8) + '/' + d.slice(5, 7); }).join(', '), a.eventos.join('\n'),
              a.sinHistorial ? 'Sin historial descargado: no se pudo revisar si rebotó.'
                             : 'Rebotó: el CRM reinició el conteo. Revisar a mano cuántos días corresponden.'];
    });
    if (v.length) {
      var cuerpo = h.getRange(2, 1, v.length, enc.length);
      cuerpo.setValues(v).setFontFamily(FUENTE).setFontSize(9).setVerticalAlignment('top')
        .setBorder(true, true, true, true, true, true, GRIS, SpreadsheetApp.BorderStyle.SOLID);
      h.getRange(2, 9, v.length, 2).setWrap(true);
      h.getRange(2, 5, v.length, 1).setNumberFormat('dd/mm/yyyy');
    }
    [9, 18, 40, 16, 11, 9, 12, 18, 90, 50].forEach(function (a, i) { h.setColumnWidth(i + 1, px(a)); });
    h.setFrozenRows(1);
  }

  /** Arma la hoja temporal con `armar(ss)`, la exporta como .xlsx a `carpeta` (reemplaza si ya existía). */
  function exportar(nombre, carpeta, armar) {
    var ss = SpreadsheetApp.create('tmp ' + nombre);
    ss.setSpreadsheetTimeZone('America/Mexico_City');
    try {
      armar(ss);
      SpreadsheetApp.flush();
      var r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
      });
      if (r.getResponseCode() !== 200) throw new Error('No se pudo exportar ' + nombre + ' (' + r.getResponseCode() + ')');
      var viejos = carpeta.getFilesByName(nombre);
      while (viejos.hasNext()) viejos.next().setTrashed(true);
      var f = carpeta.createFile(r.getBlob().setName(nombre));
      return { nombre: nombre, id: f.getId(), url: f.getUrl() };
    } finally {
      DriveApp.getFileById(ss.getId()).setTrashed(true);
    }
  }

  function departamento(depto, datos, carpeta, nombre) {
    return exportar(nombre, carpeta, function (ss) {
      hojaDetalle(ss.getSheets()[0], datos.titulo, datos.filas);
      hojaTabla(ss.insertSheet(), datos.titulo, datos.lotes);
    });
  }

  function revisar(lista, cfg, carpeta, nombre) {
    return exportar(nombre, carpeta, function (ss) { hojaRevisar(ss.getSheets()[0], lista, cfg); });
  }

  function rechazos(lista, carpeta, nombre) {
    return exportar(nombre, carpeta, function (ss) { hojaRechazos(ss.getSheets()[0], lista); });
  }

  /**
   * El reporte «en proceso» del CRM tal cual (una columna por campo, en el orden en que llegan), como el Excel que
   * Silvia bajaba cada día. filas = [{campo: valor}].
   */
  function crudo(filas, carpeta, nombre) {
    var enc = [], visto = {};
    filas.forEach(function (f) { Object.keys(f).forEach(function (k) { if (!visto[k]) { visto[k] = true; enc.push(k); } }); });
    var celda = function (v) {
      if (v == null) return '';
      if (typeof v === 'object') return JSON.stringify(v);
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;      // texto, nunca fórmula
      return v;
    };
    var valores = filas.map(function (f) { return enc.map(function (k) { return celda(f[k]); }); });
    return exportar(nombre, carpeta, function (ss) {
      var h = ss.getSheets()[0];
      h.setName('EN PROCESO');
      if (h.getMaxColumns() < enc.length) h.insertColumnsAfter(h.getMaxColumns(), enc.length - h.getMaxColumns());
      if (h.getMaxRows() < valores.length + 1) h.insertRowsAfter(h.getMaxRows(), valores.length + 1 - h.getMaxRows());
      h.getRange(1, 1, 1, enc.length).setValues([enc]).setFontWeight('bold').setBackground('#06263A').setFontColor('#FFFFFF');
      if (valores.length) h.getRange(2, 1, valores.length, enc.length).setValues(valores);
      h.setFrozenRows(1);
    });
  }

  return { departamento: departamento, revisar: revisar, rechazos: rechazos, crudo: crudo };
})();
