/**
 * Atrasos de casas: lo que hacen los activadores y los botones de la página.
 *   descargarHoy  → 1 petición: el reporte "en proceso" del día, crudo, a Drive (datos/casas/en_proceso/AAAA-MM-DD.json)
 *   generarSemana → lee los días L–V guardados, pide el historial de los lotes con atraso (estatus 2, contrato de
 *                   obra, rechazos; el guardado se reusa) y escribe los 4 .xlsx + REVISAR en salidas/atrasos-casas/SEMANA …/
 *   estado        → lo que pinta la página
 */
var Atrasos = (function () {
  var L = AtrasosLogica;
  var MODULO = 'atrasos-casas';
  var RUTA_DIAS = 'datos/casas/en_proceso';
  var RUTA_HIST = 'datos/casas/historial';
  var RUTA_SALIDAS = 'salidas/atrasos-casas';
  var LIMITE_MS = 4.5 * 60 * 1000;               // Apps Script corta a los 6 min: se deja margen para escribir

  function hoy() { return Utilities.formatDate(new Date(), 'America/Mexico_City', 'yyyy-MM-dd'); }
  function ahora() { return new Date().toISOString(); }

  function indicePropio() { return Almacen.leer(RUTA_DIAS, 'indice.json') || {}; }

  /** Pruebas también lee (sin escribir) de «reproducir» y del Real, con la misma estructura de carpetas. En Real: []. */
  function otrasFuentes() {
    if (!Config.esPruebas()) return [];
    var p = Config.props();
    return ['REPRODUCIR_ID', 'DATOS_REAL_ID'].map(function (k) { return p.getProperty(k); }).filter(Boolean);
  }

  /** Días disponibles: los propios y, en Pruebas, los de las otras fuentes (lo propio gana). */
  function indice() {
    var idx = {};
    otrasFuentes().slice().reverse().forEach(function (raiz) {
      var o = Almacen.leerDe(raiz, RUTA_DIAS, 'indice.json') || {};
      Object.keys(o).forEach(function (d) { idx[d] = o[d]; idx[d].fuente = raiz; });
    });
    var propio = indicePropio();
    Object.keys(propio).forEach(function (d) { idx[d] = propio[d]; });
    return idx;
  }

  function leerDia(d, info) {
    if (info && info.fuente) return Almacen.leerDe(info.fuente, RUTA_DIAS, d + '.json');
    return Almacen.leer(RUTA_DIAS, d + '.json');
  }

  /** Pruebas: historial guardado en el Real (sin importar la fecha) o en el paquete de dl de «reproducir». */
  var paquete = null;
  function historialSinCrm(idProceso) {
    var fuentes = otrasFuentes();
    for (var i = fuentes.length - 1; i >= 0; i--) {              // el Real primero: es lo bajado por la página
      var g = Almacen.leerDe(fuentes[i], RUTA_HIST, idProceso + '.json');
      if (g) return g.filas;
    }
    var rep = Config.props().getProperty('REPRODUCIR_ID');
    if (rep && paquete === null) paquete = Almacen.leerDe(rep, 'datos/casas', 'historial-dl.json') || {};
    return paquete && paquete[idProceso] || null;
  }
  function semanas() { return Almacen.leer(RUTA_SALIDAS, 'semanas.json') || {}; }

  // ── descarga diaria ─────────────────────────────────────────────────────────────────────────────

  function descargarHoy(opciones) {
    var o = opciones || {}, dia = hoy();
    if (o.origen === 'activador' && L.diaSemana(L.dia(dia)) > 4) return { omitido: 'fin de semana' };
    var idx = indice();
    if (idx[dia] && !o.forzar) return { yaExistia: true, dia: dia, info: idx[dia] };
    return Bitacora.correr(MODULO, 'Descargar en proceso', o.origen || 'página', function () {
      Progreso.iniciar(MODULO, 'descargar', [
        { nombre: 'Entrar al CRM', icono: 'key-round', peso: 15, segundos: 12 },
        { nombre: 'Traer el reporte del día', icono: 'cloud', peso: 70, segundos: 25 },
        { nombre: 'Guardar en Drive', icono: 'hard-drive', peso: 15, segundos: 6 }
      ], o.origen);
      Progreso.etapa(0, 0, 'Abriendo sesión en el CRM Casas');
      CrmCasas.sesion();
      Progreso.etapa(1, 0, 'Reporte de clientes en proceso (1 consulta)');
      Progreso.en('En proceso · ' + dia);
      var filas = CrmCasas.enProceso();
      Progreso.consulta();
      if (!filas.length) throw new Error('El CRM devolvió el reporte en proceso vacío. No se guardó nada.');
      Progreso.etapa(2, 0, filas.length + ' filas para guardar');
      Almacen.guardar(RUTA_DIAS, dia + '.json', { dia: dia, descargado: ahora(), filas: filas });
      var procesos = {};
      filas.forEach(function (f) { procesos[f.idProceso] = true; });
      var i2 = indicePropio();
      i2[dia] = { descargado: ahora(), filas: filas.length, procesos: Object.keys(procesos).length };
      Almacen.guardar(RUTA_DIAS, 'indice.json', i2);
      var excel = '';
      try { excelDiario(dia, true); excel = ' · Excel del día listo'; } catch (e) { excel = ' · sin Excel del día: ' + e.message; }
      excel += ' · Hoy en el CRM: ' + hoyPendiente(true);
      return { dia: dia, info: i2[dia], resumen: dia + ': ' + filas.length + ' filas, ' + i2[dia].procesos + ' procesos' + excel };
    });
  }

  // ── Excel diario (el reporte «en proceso» tal cual, como lo bajaba Silvia) ───────────────────────

  var DIAS_SEMANA = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado', 'domingo'];

  function nombreDiario(d) { return 'EN PROCESO ' + d + ' (' + DIAS_SEMANA[L.diaSemana(L.dia(d))] + ').xlsx'; }

  function carpetaSemana(d) {
    var sem = L.semana(d);
    return Config.carpeta(RUTA_SALIDAS + '/' + L.nombreCarpeta(sem.lunes, sem.viernes));
  }

  /** El Excel diario de un día ya descargado, en la carpeta de su semana. Sin pedir nada al CRM. */
  function excelDiario(d, reemplazar) {
    var info = indice()[d];
    if (!info) throw new Error('No hay descarga guardada del ' + d + '.');
    var carpeta = carpetaSemana(d), nombre = nombreDiario(d);
    if (!reemplazar && carpeta.getFilesByName(nombre).hasNext()) return { nombre: nombre, yaExistia: true };
    var datos = leerDia(d, info);
    if (!datos || !datos.filas || !datos.filas.length) throw new Error('La descarga del ' + d + ' está vacía.');
    return AtrasosExcel.crudo(datos.filas, carpeta, nombre);
  }

  /** Los Excel diarios de los días descargados de una semana (lunes 'AAAA-MM-DD'). Se salta los que ya están. */
  function excelesDiarios(lunes) {
    var idx = indice(), hechos = [], ya = [], faltan = [];
    diasDeLaSemana(L.semana(lunes).lunes).forEach(function (d) {
      if (!idx[d]) { faltan.push(d); return; }
      var r = excelDiario(d, false);
      (r.yaExistia ? ya : hechos).push(d);
    });
    return { hechos: hechos, yaExistian: ya, sinDescarga: faltan,
             resumen: hechos.length + ' Excel diario(s) nuevos' + (ya.length ? ' · ' + ya.length + ' ya estaban' : '') +
                      (faltan.length ? ' · sin descarga: ' + faltan.join(', ') : '') };
  }

  // ── generación semanal ──────────────────────────────────────────────────────────────────────────

  function diasDeLaSemana(lunes) {
    var n = L.dia(lunes), salida = [];
    for (var i = 0; i < 5; i++) salida.push(L.texto(n + i));
    return salida;
  }

  /** Historial de los lotes que lo necesitan: usa el guardado si ya cubre el último día visto; si no, lo pide. */
  function historiales(necesitan, inicio) {
    var salida = {}, pedidos = 0, sinTiempo = [];
    necesitan.forEach(function (a) {
      Progreso.en(a.lote, a.paso === 2 ? 'Quién tenía el lote: Administración o Proyectos'
                                       : 'Rechazos y tipo de contrato · estatus ' + a.paso);
      if (Config.esPruebas()) {                  // Pruebas nunca pide al CRM: lo del Real o el paquete de dl
        var f = historialSinCrm(a.idProceso);
        if (f) salida[a.idProceso] = f;
        Progreso.listo(f ? a.lote : null, false);
        return;
      }
      var corte = L.texto(Math.max.apply(null, a.vistos));
      var guardado = Almacen.leer(RUTA_HIST, a.idProceso + '.json');
      if (guardado && String(guardado.descargado).slice(0, 10) >= corte) {
        salida[a.idProceso] = guardado.filas; Progreso.listo(a.lote, false); return;
      }
      if (Date.now() - inicio > LIMITE_MS) { sinTiempo.push(a.lote); Progreso.listo(null, false); return; }
      var filas = CrmCasas.historial(a.idProceso, a.idLote, a.idCliente);
      pedidos++;
      Almacen.guardar(RUTA_HIST, a.idProceso + '.json', { idProceso: a.idProceso, lote: a.lote, descargado: ahora(),
                                                          filas: filas });
      salida[a.idProceso] = filas;
      Progreso.listo(a.lote, true);
    });
    return { porProceso: salida, pedidos: pedidos, sinTiempo: sinTiempo };
  }

  function generarSemana(fecha, origen) {
    var sem = L.semana(fecha || hoy());
    return Bitacora.correr(MODULO, 'Generar semana ' + sem.lunes, origen || 'página', function () {
      var inicio = Date.now(), idx = indice();
      Progreso.iniciar(MODULO, 'generar', [
        { nombre: 'Leer la semana', icono: 'calendar', peso: 10 },
        { nombre: 'Historial de los lotes', icono: 'cloud', peso: 45 },
        { nombre: 'Calcular atrasos', icono: 'sparkles', peso: 10, segundos: 5 },
        { nombre: 'Armar los Excel', icono: 'file-spreadsheet', peso: 30 },
        { nombre: 'Llenar el Evaluador', icono: 'list-checks', peso: 5, segundos: 8 }
      ], origen);
      var dias = diasDeLaSemana(sem.lunes);
      var descargas = [];
      Progreso.etapa(0, dias.length, 'Las descargas diarias guardadas en Drive');
      dias.forEach(function (d) {
        Progreso.en(d);
        var j = idx[d] ? leerDia(d, idx[d]) : null;
        if (j) descargas.push({ dia: d, filas: j.filas });
        Progreso.listo(j ? d : null, false);
      });
      if (!descargas.length) {
        throw new Error('No hay descargas guardadas entre el ' + sem.lunes + ' y el ' + sem.viernes + '.');
      }
      var cfg = Config.atrasos();
      try { cfg.excluidos = Evaluador.excluidos(); } catch (e) { cfg.excluidos = []; }   // «Lotes excluidos»
      var necesitan = L.necesitanHistorial(L.detectar(descargas, cfg), cfg);
      Progreso.etapa(1, necesitan.length, necesitan.length ? 'Cada lote con atraso (lo ya guardado no se vuelve a pedir)'
                                                           : 'Ningún lote con atraso');
      var h = historiales(necesitan, inicio);
      Progreso.etapa(2, 0, 'Aplicando plazos, tarifas y la línea de cada departamento');
      var r = L.calcularSemana(descargas, h.porProceso, cfg);
      Progreso.etapa(3, L.DEPTOS.length + (r.revisar.length ? 1 : 0) + (r.rechazos.length ? 1 : 0),
                     'Un Excel por departamento, a Drive');

      var nombreCarpeta = L.nombreCarpeta(sem.lunes, sem.viernes);
      var carpeta = Config.carpeta(RUTA_SALIDAS + '/' + nombreCarpeta);
      var resumen = {
        lunes: sem.lunes, viernes: sem.viernes, carpeta: { nombre: nombreCarpeta, url: carpeta.getUrl() },
        generado: ahora(), dias: r.dias,
        faltan: dias.filter(function (d) { return d < hoy() && r.dias.indexOf(d) < 0; }),   // los que ya no se recuperan
        porVenir: dias.filter(function (d) { return d >= hoy() && r.dias.indexOf(d) < 0; }), // semana en curso
        deptos: {}, revisar: { lotes: r.revisar.map(function (x) { return x.lote; }), archivo: null },
        rechazos: { lotes: r.rechazos.filter(function (x) { return !x.sinHistorial; }).map(function (x) { return x.lote; }),
                    sinHistorial: r.rechazos.filter(function (x) { return x.sinHistorial; }).map(function (x) { return x.lote; }),
                    archivo: null },
        excluidos: (function () {
          var vistos = {};
          return (r.excluidos || []).filter(function (x) { return !vistos[x.lote] && (vistos[x.lote] = true); });
        })(),
        conteoDistinto: r.conteoDistinto, historial: { necesitan: necesitan.length, pedidos: h.pedidos,
                                                       sinTiempo: h.sinTiempo }
      };
      L.DEPTOS.forEach(function (d) {
        var datos = r.deptos[d];
        Progreso.en(datos.titulo, datos.lotes.length + ' lotes · ' + datos.filas.length + ' filas');
        resumen.deptos[d] = { titulo: datos.titulo, lotes: datos.lotes.length, filas: datos.filas.length,
                              total: datos.total, obra: datos.obra,
                              archivo: AtrasosExcel.departamento(d, datos, carpeta, L.nombreArchivo(d, sem.lunes, sem.viernes)) };
        Progreso.listo(datos.titulo, false);
      });
      var nombreRevisar = 'REVISAR - ESTATUS 2 (PROYECTOS-ADMON) - ' + L.rangoTexto(sem.lunes, sem.viernes) + '.xlsx';
      if (r.revisar.length) {
        Progreso.en('REVISAR', r.revisar.length + ' lotes sin resolver');
        resumen.revisar.archivo = AtrasosExcel.revisar(r.revisar, cfg, carpeta, nombreRevisar);
        Progreso.listo('REVISAR', false);
      } else {
        var viejo = carpeta.getFilesByName(nombreRevisar);
        while (viejo.hasNext()) viejo.next().setTrashed(true);
      }
      var nombreRech = 'REVISAR - RECHAZOS - ' + L.rangoTexto(sem.lunes, sem.viernes) + '.xlsx';
      if (r.rechazos.length) {
        Progreso.en('RECHAZOS', r.rechazos.length + ' lotes para revisar a mano');
        resumen.rechazos.archivo = AtrasosExcel.rechazos(r.rechazos, carpeta, nombreRech);
        Progreso.listo('RECHAZOS', false);
      } else {
        var viejoR = carpeta.getFilesByName(nombreRech);
        while (viejoR.hasNext()) viejoR.next().setTrashed(true);
      }
      Progreso.etapa(4, 0, r.lotes.length + ' lotes de la semana, listos para dictaminar');
      try {
        resumen.evaluador = Evaluador.volcar(sem.lunes, r.lotes);
        try { hoyPendiente(true); } catch (e) { /* se llena con la siguiente descarga */ }
      } catch (e) {
        resumen.evaluador = { error: e.message };          // los Excel ya quedaron: no se pierde la corrida
      }
      try {                                                  // para el menú «Atrasos» de la hoja (borradores y carpeta)
        Evaluador.anotarExceles(sem.lunes, resumen.carpeta.url, L.DEPTOS.map(function (d) {
          var x = resumen.deptos[d];
          return { area: x.titulo, url: x.archivo && x.archivo.url ? x.archivo.url : '' };
        }));
      } catch (e) { /* el menú puede esperar; la corrida no */ }
      Almacen.guardar(RUTA_SALIDAS + '/' + nombreCarpeta, 'resumen.json', resumen);
      var s = semanas();
      s[sem.lunes] = { carpeta: nombreCarpeta, generado: resumen.generado,
                       total: L.DEPTOS.reduce(function (t, d) { return t + resumen.deptos[d].total; }, 0),
                       lotes: L.DEPTOS.reduce(function (t, d) { return t + resumen.deptos[d].lotes; }, 0) };
      Almacen.guardar(RUTA_SALIDAS, 'semanas.json', s);
      resumen.resumen = sem.lunes + ': ' + L.DEPTOS.map(function (d) {
        return d.slice(0, 5) + ' ' + resumen.deptos[d].lotes;
      }).join(', ') + (resumen.faltan.length ? ' · faltan ' + resumen.faltan.join(', ') : '') +
        (h.pedidos ? ' · ' + h.pedidos + ' historiales' : '') +
        (resumen.evaluador.nuevos != null ? ' · Evaluador +' + resumen.evaluador.nuevos : '');
      return resumen;
    });
  }

  // ── lo que pinta la página ──────────────────────────────────────────────────────────────────────

  function estado(fecha) {
    var sem = L.semana(fecha || hoy()), idx = indice(), d0 = hoy();
    var nombres = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie'];
    var dias = diasDeLaSemana(sem.lunes).map(function (d, i) {
      var info = idx[d] || null;
      return { fecha: d, nombre: nombres[i], info: info,
               estado: info ? 'ok' : d > d0 ? 'futuro' : d === d0 ? 'hoy' : 'falta' };
    });
    var s = semanas(), resumen = null;
    if (s[sem.lunes]) resumen = Almacen.leer(RUTA_SALIDAS + '/' + s[sem.lunes].carpeta, 'resumen.json');
    var fechasIdx = Object.keys(idx).sort();
    var ultima = fechasIdx.length ? fechasIdx[fechasIdx.length - 1] : null;
    return {
      hoy: d0, semana: sem, dias: dias, resumen: resumen,
      ultimaDescarga: ultima ? { dia: ultima, info: idx[ultima] } : null,
      semanas: Object.keys(s).sort().reverse().slice(0, 12).map(function (k) {
        var x = s[k]; x.lunes = k; return x;
      }),
      carpetaSalidas: Config.carpeta(RUTA_SALIDAS).getUrl()
    };
  }

  /** Las ligas de los Excel de una semana por área ('JURÍDICO' → url): son el adjunto del correo de notificación. */
  function exceles(lunes) {
    var s = semanas()[lunes];
    if (!s) return {};
    var r = Almacen.leer(RUTA_SALIDAS + '/' + s.carpeta, 'resumen.json'), o = {};
    if (!r || !r.deptos) return o;
    L.DEPTOS.forEach(function (d) {
      var x = r.deptos[d];
      if (x && x.archivo && x.archivo.url) o[L.TITULOS[d]] = x.archivo.url;
    });
    return o;
  }

  /** El historial guardado de un proceso (nunca lo pide al CRM). En Pruebas también busca en el Real y en «reproducir». */
  function historialDe(idProceso) {
    if (!idProceso) return null;
    var g = Almacen.leer(RUTA_HIST, idProceso + '.json');
    if (g) return g.filas;
    return Config.esPruebas() ? historialSinCrm(idProceso) : null;
  }

  /**
   * Anota en la hoja («Excel de la semana») las semanas ya generadas que todavía no están ahí (las de antes del menú, o
   * si algo falló al generar). Barato: solo lee los resumen.json de las semanas que faltan. Lo llaman la página al abrir
   * y la tarea diaria.
   */
  function anotarPendientes() {
    var ya = Evaluador.semanasAnotadas(), s = semanas(), n = 0;
    if (ya === null) return 0;                                    // sin Evaluador conectado
    archivarCerrados();
    hoyPendiente();
    Object.keys(s).forEach(function (lunes) {
      if (ya[lunes]) return;
      var r = Almacen.leer(RUTA_SALIDAS + '/' + s[lunes].carpeta, 'resumen.json');
      if (!r || !r.carpeta || !r.deptos) return;
      Evaluador.anotarExceles(lunes, r.carpeta.url, L.DEPTOS.filter(function (d) { return r.deptos[d]; }).map(function (d) {
        var x = r.deptos[d];
        return { area: x.titulo, url: x.archivo && x.archivo.url ? x.archivo.url : '' };
      }));
      n++;
    });
    return n;
  }

  /** Lo cerrado de «Seguimiento» pasa a «Histórico» (08/12/2026). Nunca detiene lo demás. */
  function archivarCerrados() {
    try {
      var n = Evaluador.archivar();
      if (n) Bitacora.registrar(MODULO, 'Histórico', 'sistema', 'OK', 0, n + ' renglón(es) cerrados pasaron al Histórico');
      return n;
    } catch (e) {
      try { Bitacora.registrar(MODULO, 'Histórico', 'sistema', 'ERROR', 0, e.message); } catch (e2) { }
      return 'error: ' + e.message;
    }
  }

  /** «Hoy en el CRM» con la descarga más reciente, si todavía no se había pasado a la hoja (una vez por descarga). */
  function hoyPendiente(forzar) {
    var p = PropertiesService.getScriptProperties(), d = null;
    try {
      var idx = indice(), dias = Object.keys(idx).sort();
      d = dias[dias.length - 1];
      if (!d || (!forzar && p.getProperty('HOY_EN_CRM') === d)) return 0;
      var x = leerDia(d, idx[d]);
      if (!x || !x.filas) throw new Error('no se pudo leer la descarga del ' + d);
      var n = Evaluador.actualizarHoy(d, x.filas);
      p.setProperty('HOY_EN_CRM', d);
      var hora = Utilities.formatDate(new Date(), 'America/Mexico_City', 'dd/MM HH:mm');
      try { Evaluador.avisoHoy('✓ Con el CRM del ' + d.slice(8) + '/' + d.slice(5, 7) + ' (revisado ' + hora + ')', false); } catch (e2) { }
      Bitacora.registrar(MODULO, 'Hoy en el CRM', 'sistema', 'OK', 0, d + ' · ' + n + ' renglón(es) actualizados');
      return n;
    } catch (e) {
      try { Evaluador.avisoHoy('⚠ No se pudo actualizar: ' + e.message, true); } catch (e2) { }
      Bitacora.registrar(MODULO, 'Hoy en el CRM', 'sistema', 'ERROR', 0, (d || '') + ' · ' + e.message);
      return 'error: ' + e.message;
    }
  }

  return { MODULO: MODULO, historialDe: historialDe, descargarHoy: descargarHoy, generarSemana: generarSemana, estado: estado, exceles: exceles,
           excelesDiarios: excelesDiarios,
           anotarPendientes: anotarPendientes, archivarCerrados: archivarCerrados };
})();
