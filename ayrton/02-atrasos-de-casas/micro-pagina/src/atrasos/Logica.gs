/**
 * Atrasos de casas: la lógica, sin Apps Script (corre igual en Node para las pruebas).
 * Port de `01 Atrasos de casas/generador/generar_atrasos.py`. Si cambias una regla aquí, cámbiala también allá
 * (o deja de usar el de Python) y corre `npm test`.
 *
 * Fechas: siempre texto 'AAAA-MM-DD' o número de día (días desde 1970-01-01, UTC). Nunca Date con zona horaria:
 * así un lote que entró a las 23:30 no cambia de día según dónde corra el código.
 */
var AtrasosLogica = (function () {
  var MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE',
               'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
  var TITULOS = { CONTRALORIA: 'CONTRALORÍA', JURIDICO: 'JURÍDICO', ADMINISTRACION: 'ADMINISTRACIÓN',
                  PROYECTOS: 'PROYECTOS' };
  var DEPTOS = ['CONTRALORIA', 'JURIDICO', 'ADMINISTRACION', 'PROYECTOS'];

  // ── texto y fechas ──────────────────────────────────────────────────────────────────────────────

  function sinAcentos(t) {
    return String(t == null ? '' : t).normalize('NFD').replace(/[̀-ͯ]/g, '');
  }

  function norm(t) {
    return sinAcentos(t).toUpperCase().split(/\s+/).filter(Boolean).join(' ');
  }

  /** 'AAAA-MM-DD…' → número de día (UTC). null si no hay fecha. */
  function dia(v) {
    if (v == null || v === '' || v === 'None') return null;
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v));
    if (!m) return null;
    return Math.round(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000);
  }

  function texto(n) {
    var d = new Date(n * 86400000);
    return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
  }

  /** 0 = lunes … 6 = domingo (como weekday() de Python). */
  function diaSemana(n) {
    return (new Date(n * 86400000).getUTCDay() + 6) % 7;
  }

  /** 'AAAA-MM-DD HH:MM:SS' → milisegundos para ordenar (sin zona: solo se compara entre sí). */
  function instante(v) {
    var m = /^(\d{4})-(\d{2})-(\d{2})[ T]?(\d{2})?:?(\d{2})?:?(\d{2})?/.exec(String(v || ''));
    if (!m) return null;
    return Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  }

  /**
   * Igual que `diasHabiles` del CRM: días hábiles en (desde, hasta].
   * Excepción observada en el CRM (1,003 de 1,003 procesos, 27/11/2026): si entra en sábado, el lunes tampoco
   * cuenta; si entra en domingo, el lunes sí cuenta.
   */
  function diasHabiles(desde, hasta, festivos) {
    if (diaSemana(desde) === 5) desde += 2;
    var n = 0;
    for (var d = desde + 1; d <= hasta; d++) {
      if (diaSemana(d) < 5 && !(festivos && festivos[d])) n++;
    }
    return n;
  }

  function festivosDe(cfg) {
    var f = {};
    (cfg.festivos || []).forEach(function (t) { var n = dia(t); if (n != null) f[n] = true; });
    return f;
  }

  // ── semana ──────────────────────────────────────────────────────────────────────────────────────

  /** Lunes y viernes ('AAAA-MM-DD') de la semana de `fecha`. */
  function semana(fecha) {
    var n = dia(fecha);
    var lunes = n - diaSemana(n);
    return { lunes: texto(lunes), viernes: texto(lunes + 4) };
  }

  function rangoTexto(lunes, viernes) {
    var a = new Date(dia(lunes) * 86400000), b = new Date(dia(viernes) * 86400000);
    var dd = function (d) { return ('0' + d.getUTCDate()).slice(-2); };
    if (a.getUTCMonth() === b.getUTCMonth()) {
      return 'DEL ' + dd(a) + ' AL ' + dd(b) + ' DE ' + MESES[b.getUTCMonth()] + ' ' + b.getUTCFullYear();
    }
    return 'DEL ' + dd(a) + ' DE ' + MESES[a.getUTCMonth()] + ' AL ' + dd(b) + ' DE ' + MESES[b.getUTCMonth()] +
      ' ' + b.getUTCFullYear();
  }

  function nombreCarpeta(lunes, viernes) {
    var a = new Date(dia(lunes) * 86400000), b = new Date(dia(viernes) * 86400000);
    var dd = function (d) { return ('0' + d.getUTCDate()).slice(-2); };
    return 'SEMANA ' + dd(a) + ' AL ' + dd(b) + ' ' + MESES[b.getUTCMonth()].slice(0, 3) + ' ' +
      String(b.getUTCFullYear()).slice(-2);
  }

  function nombreArchivo(depto, lunes, viernes) {
    return 'ATRASOS CASAS PREMIUM - ' + TITULOS[depto] + ' - ' + rangoTexto(lunes, viernes) + '.xlsx';
  }

  // ── detección ───────────────────────────────────────────────────────────────────────────────────

  /** Una fila por proceso: las ventas compartidas repiten el idProceso en varias filas. */
  function unicos(filas) {
    var vistos = {}, salida = [];
    filas.forEach(function (f) {
      var k = String(f.idProceso);
      if (vistos[k]) return;
      vistos[k] = true;
      salida.push(f);
    });
    return salida;
  }

  /**
   * Atrasos por (idProceso, paso), acumulando la semana: un lote que sale varios días se queda con el máximo.
   * descargas: [{ dia: 'AAAA-MM-DD', filas: [...] }] (filas crudas del reporte "en proceso").
   */
  function detectar(descargas, cfg) {
    var atrasos = {};
    descargas.forEach(function (d) {
      var n = dia(d.dia);
      unicos(d.filas).forEach(function (f) {
        var paso = parseInt(f.noPaso, 10), dias = parseInt(f.diasHabiles, 10);
        if (isNaN(paso) || isNaN(dias)) return;               // p. ej. paso 11 / sin nombre de proceso
        var regla = cfg.tiempos[String(paso)];
        if (!regla || !regla.area) return;
        var atraso = dias - regla.dias;
        if (atraso <= 0) return;
        var clave = f.idProceso + '|' + paso;
        var a = atrasos[clave];
        if (!a || atraso > a.atraso) {
          atrasos[clave] = {
            idProceso: String(f.idProceso), idLote: String(f.idLote), idCliente: String(f.idCliente),
            lote: String(f.nombreLote), paso: paso, proceso: String(f.nombreProceso), ultimo: dia(f.fechaAvance),
            diasHabiles: dias, diaCrm: n, atraso: atraso, fila: f, vistos: a ? a.vistos : []
          };
        }
        atrasos[clave].vistos.push(n);
      });
    });
    return Object.keys(atrasos).map(function (k) { return atrasos[k]; });
  }

  /**
   * Quita los lotes excluidos (pestaña «Lotes excluidos» del Evaluador): ya no se persiguen, así que no salen en el
   * Excel a las áreas ni en el seguimiento, ni se les pide historial al CRM.
   * excluidos = [{ lote, estatus ('' = todos), motivo, desde, hasta }] con fechas 'AAAA-MM-DD' ('' = sin límite);
   * cuenta el último día en que se vio el atraso. Devuelve { atrasos, fuera: [{ lote, proceso, motivo }] }.
   */
  function excluir(atrasos, excluidos) {
    var lista = (excluidos || []).filter(function (e) { return e && String(e.lote || '').trim(); });
    if (!lista.length) return { atrasos: atrasos, fuera: [] };
    var fuera = [];
    var quedan = atrasos.filter(function (a) {
      var visto = a.vistos && a.vistos.length ? Math.max.apply(null, a.vistos) : null;
      var e = lista.filter(function (x) {
        if (norm(x.lote) !== norm(a.lote)) return false;
        if (String(x.estatus || '').trim() && norm(a.proceso).indexOf(norm(x.estatus)) < 0) return false;
        var d = dia(x.desde), h = dia(x.hasta);
        return visto == null || ((d == null || visto >= d) && (h == null || visto <= h));
      })[0];
      if (e) fuera.push({ lote: a.lote, proceso: a.proceso, motivo: String(e.motivo || '') });
      return !e;
    });
    return { atrasos: quedan, fuera: fuera };
  }

  /**
   * Los atrasos que necesitan historial: todos (estatus 2, contrato de obra y rechazos). Primero los del estatus 2,
   * que sin historial no se pueden repartir; luego el 5 (contrato de obra); luego el resto.
   */
  function necesitanHistorial(atrasos, cfg) {
    var prioridad = function (a) {
      return cfg.tiempos[String(a.paso)].area === 'PROYECTOS/ADMON' ? 0 : a.paso === 5 ? 1 : 2;
    };
    return excluir(atrasos, cfg.excluidos).atrasos.slice()
      .sort(function (x, y) { return prioridad(x) - prioridad(y) || y.atraso - x.atraso; });
  }

  /** Movimientos del historial crudo del CRM, ordenados, con el área sacada de "Nombre (Área)". */
  function movimientos(historial) {
    var vistos = {}, salida = [];
    (historial || []).forEach(function (h) {
      if (!h.fechaMovimiento || vistos[h.idHistorial]) return;
      vistos[h.idHistorial] = true;
      var areas = String(h.nombreUsuario || '').match(/\(([^)]*)\)/g) || [];
      var area = areas.length ? areas[areas.length - 1].slice(1, -1) : '';
      salida.push({ t: instante(h.fechaMovimiento), dia: dia(h.fechaMovimiento), anterior: norm(h.procesoAnterior),
                    nuevo: norm(h.procesoNuevo), tipo: String(h.tipoMovimiento), area: norm(area),
                    comentario: norm(h.comentario), cuando: String(h.fechaMovimiento) });
    });
    return salida.sort(function (x, y) { return x.t - y.t; });
  }

  /** Reparte el estatus 2 entre Administración y Proyectos con el historial. null = no se pudo. */
  function resolverEstatus2(a, historial, cfg, festivos) {
    var paso2 = norm(cfg.tiempos['2'].nombre);
    var corte = Math.max.apply(null, a.vistos);
    var movs = movimientos(historial).filter(function (m) { return m.dia <= corte; });
    var entradas = movs.filter(function (m) { return m.nuevo === paso2 && m.anterior !== paso2; });
    if (!entradas.length) return null;
    var t0 = entradas[entradas.length - 1];
    var despues = movs.filter(function (m) { return m.t > t0.t; });
    var admon = despues.filter(function (m) { return m.area.indexOf('ADMINISTRACION') >= 0; })[0] || null;
    var e2 = cfg.estatus2, salida = [];
    var finAdmon = admon ? admon.dia : corte;
    salida.push({ area: 'ADMINISTRACION', desde: t0.dia, plazo: e2.dias_admon,
                  dias: diasHabiles(t0.dia, finAdmon, festivos), pendiente: !admon });
    if (admon) {
      var proy = despues.filter(function (m) { return m.area.indexOf('PROYECTOS') >= 0 && m.t >= admon.t; })[0] || null;
      var fin = proy ? proy.dia : corte;
      // topografico: 1 = SÍ (10 días), 2 = NO, 0 = sin especificar (columna "ESTUDIO TOPOGRÁFICO" del CRM)
      var conTopo = String(a.fila.topografico).trim() === '1';
      salida.push({ area: 'PROYECTOS', desde: admon.dia, plazo: conTopo ? (e2.dias_proyectos_topografico || 10) : e2.dias_proyectos,
                    dias: diasHabiles(admon.dia, fin, festivos), pendiente: !proy });
    }
    return salida;
  }

  var CONTRATO_OBRA = /CONTRATO (FISICO )?DE (INICIO DE )?OBRA/;
  var TIPOS = { '0': 'avance', '1': 'rechazo', '2': 'corrección' };

  /** ¿El lote entró al estatus 5 con un comentario de contrato de inicio de obra? (p. ej. "CONTRATO DE OBRA, FÍSICO"). */
  function esContratoObra(a, historial) {
    var est = norm(a.proceso), corte = Math.max.apply(null, a.vistos);
    return movimientos(historial).some(function (m) {
      return m.dia <= corte && m.nuevo === est && m.anterior !== est && CONTRATO_OBRA.test(m.comentario);
    });
  }

  /** 'AAAA-MM-DD HH:MM…' → 'dd/mm HH:MM'. */
  function corto(v) {
    var m = /^\d{4}-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/.exec(v);
    return m ? m[2] + '/' + m[1] + ' ' + m[3] + ':' + m[4] : v;
  }

  /**
   * Si el lote tuvo rechazo o corrección (tipo 1/2) en su estatus en los últimos días, sus movimientos y tramos.
   * El CRM reinicia el conteo cada vez que el lote regresa; Silvia lo revisa a mano. diasTramos suma los días
   * hábiles de cada estancia en el estatus dentro de la ventana, como referencia. null = no rebotó.
   */
  function rechazos(a, historial, cfg, festivos) {
    var est = norm(a.proceso), corte = Math.max.apply(null, a.vistos);
    var desde = corte - ((cfg.rechazos && cfg.rechazos.ventana_dias) || 30);
    var toca = movimientos(historial).filter(function (m) {
      return m.dia >= desde && m.dia <= corte && m.nuevo && m.nuevo !== m.anterior &&
        (m.anterior === est || m.nuevo === est);
    });
    if (!toca.some(function (m) { return m.tipo === '1' || m.tipo === '2'; })) return null;
    var eventos = [], total = 0, entra = null;
    toca.forEach(function (m) {
      var tipo = TIPOS[m.tipo] || m.tipo;
      if (m.nuevo === est) {
        entra = m;
        eventos.push(corto(m.cuando) + ' entra (' + tipo + ') desde ' + m.anterior);
      } else {
        var dias = diasHabiles(entra ? entra.dia : desde, m.dia, festivos);
        total += dias;
        eventos.push(corto(m.cuando) + ' sale (' + tipo + ') a ' + m.nuevo + ' · ' + dias + ' d');
        entra = null;
      }
    });
    if (entra) total += diasHabiles(entra.dia, corte, festivos);
    var vueltas = toca.filter(function (m) { return m.tipo === '1' || m.tipo === '2'; }).length;
    return { eventos: eventos, diasTramos: total, vueltas: vueltas };
  }

  // ── contexto del lote para el Evaluador ─────────────────────────────────────────────────────────

  var MOVIMIENTO = { '0': 'Avance', '1': 'Rechazo', '2': 'Corrección' };   // el CRM les dice "Nuevo"/"Rechazo" a 1/2

  /**
   * El historial del CRM como línea de tiempo (del más viejo al más nuevo): un tramo por movimiento, con cuántos días
   * hábiles se quedó en el estatus al que llegó (hasta el siguiente movimiento o hasta `hastaDia`).
   * cambio = false en los movimientos de un estatus a sí mismo (p. ej. Administración valida 2 → 2).
   */
  function tramosCrm(historial, festivos, hastaDia) {
    var vistos = {}, crudos = [];
    (historial || []).forEach(function (h) {
      if (!h.fechaMovimiento || vistos[h.idHistorial]) return;
      vistos[h.idHistorial] = true;
      crudos.push(h);
    });
    crudos.sort(function (x, y) { return instante(x.fechaMovimiento) - instante(y.fechaMovimiento); });
    var salida = crudos.map(function (h) {
      var de = String(h.procesoAnterior || '').trim(), a = String(h.procesoNuevo || '').trim();
      return { cuando: String(h.fechaMovimiento).slice(0, 16), dia: dia(h.fechaMovimiento), de: de, a: a,
               cambio: !!a && norm(a) !== norm(de), tipo: MOVIMIENTO[String(h.tipoMovimiento)] || 'Avance',
               usuario: String(h.nombreUsuario || '').trim(), comentario: String(h.comentario || '').trim(), dias: null };
    });
    var cambios = salida.filter(function (m) { return m.cambio; });
    cambios.forEach(function (m, i) {
      var fin = i + 1 < cambios.length ? cambios[i + 1].dia : hastaDia;
      if (m.dia != null && fin != null) m.dias = diasHabiles(m.dia, fin, festivos);
      m.actual = i === cambios.length - 1;
    });
    return salida;
  }

  /**
   * Número de cada estatus por su nombre (sin acentos, mayúsculas), sacado de las descargas (noPaso + nombreProceso) y,
   * de respaldo, de la configuración. { 'VALIDACION DE CONTRATO': 8, … }
   */
  function numerosEstatus(descargas, cfg) {
    var n = {};
    Object.keys((cfg && cfg.tiempos) || {}).forEach(function (k) {
      if (cfg.tiempos[k].nombre) n[norm(cfg.tiempos[k].nombre)] = Number(k);
    });
    (descargas || []).forEach(function (d) {
      (d.filas || []).forEach(function (f) {
        var p = parseInt(f.noPaso, 10);
        if (!isNaN(p) && f.nombreProceso) n[norm(f.nombreProceso)] = p;
      });
    });
    return n;
  }

  /**
   * «Recorrido por estatus» (08/12/2026): cómo fue avanzando el lote, un renglón por cambio de estatus, del más viejo al
   * más nuevo, con los días hábiles que se quedó en el estatus al que llegó (hasta el siguiente cambio o hasta el corte):
   *   «dd/mm/aaaa hh:mm · Avance · 7 VALIDACION DE ENGANCHE → 8 VALIDACION DE CONTRATO · 3 d»
   * El último dice «· sigue · N d». Sin número cuando el nombre no se reconoce. El menú de la hoja lo dibuja.
   */
  function recorrido(historial, festivos, hastaDia, numeros) {
    var conNum = function (nombre) {
      var k = norm(nombre), x = numeros && numeros[k];
      return (x != null ? x + ' ' : '') + (k || '(inicio)');
    };
    return tramosCrm(historial, festivos, hastaDia).filter(function (m) { return m.cambio; }).map(function (m) {
      var c = m.cuando;
      var f = c.slice(8, 10) + '/' + c.slice(5, 7) + '/' + c.slice(0, 4) + (c.length > 10 ? ' ' + c.slice(11, 16) : '');
      return f + ' · ' + m.tipo + ' · ' + conNum(m.de) + ' → ' + conNum(m.a) +
        (m.dias == null ? '' : ' · ' + (m.actual ? 'sigue · ' : '') + m.dias + ' d');
    }).join('\n');
  }

  function limpio(v) {
    var t = String(v == null ? '' : v).trim();
    return ['SIN ESPECIFICAR', 'NONE', 'NULL'].indexOf(t.toUpperCase()) >= 0 ? '' : t.split(/\s+/).join(' ');
  }

  /** El ejecutivo del lote cuando la línea del departamento lo toma de la descarga ('@responsable…'). */
  function ejecutivoDe(depto, a, cfg) {
    var p = (cfg.linea[depto] || []).filter(function (x) { return x.usuario.charAt(0) === '@'; })[0];
    return p ? limpio(a.fila[p.usuario.slice(1)]) : '';
  }

  /**
   * Un renglón del Evaluador por lote y área (el estatus 2 repartido da dos). Solo lo que llena la micro página:
   * qué pasó y el contexto. La captura (notificación, respuesta, dictamen) es de Contraloría.
   */
  function lotesEvaluador(porArea, rechazosPorProceso, cfg, extras) {
    extras = extras || {};
    var salida = [];
    DEPTOS.forEach(function (d) {
      porArea[d].forEach(function (a) {
        var f = a.fila, r = rechazosPorProceso[a.idProceso];
        var topo = String(f.topografico).trim();
        var contrato = limpio(f.tipoContrato);
        contrato = contrato ? contrato.charAt(0) + contrato.slice(1).toLowerCase() : '';
        var comentario = limpio(f.comentario);
        var mov = MOVIMIENTO[String(f.tipoMovimiento)] || '';
        var cancelado = esCancelacion(comentario);
        salida.push({
          area: TITULOS[d], lote: a.lote, tipo: 'Atraso', estatus: sinAcentos(a.proceso).toUpperCase(), dias: a.atraso,
          paso: a.paso, recorrido: (extras.recorridos || {})[a.idProceso] || '',
          entrada: a.ultimo == null ? null : texto(a.ultimo),
          topografico: topo === '1' ? 'Sí' : topo === '2' ? 'No' : '—',
          contrato: a.obra ? 'Obra' + (contrato ? ' · ' + contrato.toLowerCase() : '') : (contrato || '—'),
          rebotes: !r ? '—' : r.sinHistorial ? 'Sin historial'
            : r.det.vueltas + ' · CRM ' + r.diasCrm + ' d / tramos ' + r.det.diasTramos + ' d',
          movimientos: r && r.det ? r.det.eventos.join('\n') : '',
          ultimoMovimiento: cancelado
            ? 'Cancelación de proceso' + (a.cancelacion ? ' el ' + a.cancelacion.slice(8, 10) + '/' + a.cancelacion.slice(5, 7) + '/' +
                a.cancelacion.slice(0, 4) : '') + ' · el CRM no cerró el proceso'
            : mov + (comentario ? ': ' + (comentario.length > 90 ? comentario.slice(0, 90) + '…' : comentario) : ''),
          detalle: detalleAtraso(a, r),
          comentario: comentario, ejecutivo: ejecutivoDe(d, a, cfg), linea: 'Casas Premium',
          idLote: /^\d+$/.test(a.idLote) ? Number(a.idLote) : a.idLote, idProceso: a.idProceso
        });
      });
    });
    return salida;
  }

  function ddmm(t) { return t ? t.slice(8, 10) + '/' + t.slice(5, 7) : ''; }

  /**
   * «Cancelación a medias» (08/12/2026, CMCROO-CIDH-081): el CRM registra un movimiento «Cancelación de proceso» pero el
   * lote sigue en «en proceso», en su estatus y sumando días. Como es el ÚLTIMO comentario, fue después de entrar al
   * estatus. esCancelacion: ¿el comentario lo es? · fechaCancelacion: 'AAAA-MM-DD' del último de esos en el historial.
   */
  var RE_CANCELACION = /^\s*cancelaci[oó]n de proceso/i;
  function esCancelacion(comentario) { return RE_CANCELACION.test(String(comentario || '')); }
  function fechaCancelacion(historial) {
    var f = '';
    (historial || []).forEach(function (h) {
      var c = String(h.fechaMovimiento || '').slice(0, 10);
      if (esCancelacion(h.comentario) && c > f) f = c;
    });
    return f;
  }

  /**
   * La razón del atraso en una frase, con lo que dijo el CRM: «En VALIDACION DE CONTRATO desde 18/11 · el 04/12 el CRM
   * contaba 8 días hábiles; el límite es 3 → 5 de atraso».
   */
  function detalleAtraso(a, r) {
    var limite = a.diasHabiles - a.atraso;
    return 'Lleva en ' + sinAcentos(a.proceso).toUpperCase() + (a.ultimo == null ? '' : ' desde el ' + ddmm(texto(a.ultimo))) +
      '. Al ' + ddmm(texto(a.diaCrm)) + ' sumaba ' + a.diasHabiles + ' días hábiles y lo máximo son ' + limite + ': ' +
      a.atraso + ' día(s) de atraso.' + (r && !r.sinHistorial ? ' Ojo: el lote regresó de estatus en el camino.' : '');
  }

  /**
   * «Hoy en el CRM» de un renglón: estatus = el de la hoja (sin acentos, mayúsculas); fila = la del proceso en la descarga
   * más reciente (null si ya no está en proceso); d = 'AAAA-MM-DD' de esa descarga.
   */
  function hoyEnCrm(estatus, fila, d) {
    var al = ' (al ' + ddmm(d) + ')';
    if (!fila) return 'Ya terminó: ya no aparece en proceso' + al;
    var ahora = sinAcentos(String(fila.nombreProceso || '')).toUpperCase().trim();
    var n = dia(fila.fechaAvance), desde = n == null ? '' : ddmm(texto(n));
    if (ahora === String(estatus).trim()) return 'Sigue igual: ya lleva ' + fila.diasHabiles + ' días hábiles' + al;
    var num = parseInt(fila.noPaso, 10);
    return 'Ya avanzó: ahora está en ' + (isNaN(num) ? '' : num + ' · ') + (ahora || '(sin nombre)') + (desde ? ' desde el ' + desde : '') + al;
  }

  // ── filas del Excel ─────────────────────────────────────────────────────────────────────────────

  function filasDepartamento(depto, lista, cfg) {
    var linea = cfg.linea[depto] || [], tarifas = cfg.tarifas, filas = [];
    var soloObra = (cfg.contrato_obra && cfg.contrato_obra.puestos) || ['DIRECTOR'];
    lista.slice().sort(function (x, y) {
      return x.paso - y.paso || y.atraso - x.atraso || (x.lote < y.lote ? -1 : x.lote > y.lote ? 1 : 0);
    }).forEach(function (a) {
      linea.forEach(function (p) {
        if (a.obra && soloObra.indexOf(p.puesto) < 0) return;
        var usuario = p.usuario;
        if (usuario.charAt(0) === '@') {
          usuario = String(a.fila[usuario.slice(1)] == null ? '' : a.fila[usuario.slice(1)]).trim();
          usuario = ['SIN ESPECIFICAR', 'NONE', 'NULL'].indexOf(usuario.toUpperCase()) >= 0 ? ''
            : usuario.split(/\s+/).join(' ');
        }
        if (!(p.puesto in tarifas)) throw new Error('No hay tarifa para el puesto ' + p.puesto + ' (' + depto + ')');
        filas.push({
          idLote: /^\d+$/.test(a.idLote) ? Number(a.idLote) : a.idLote, lote: a.lote,
          proceso: sinAcentos(a.proceso).toUpperCase(), ultimo: a.ultimo == null ? null : texto(a.ultimo),
          departamento: depto, estatus: 'ATRASO', atraso: a.atraso, puesto: p.puesto, usuario: usuario,
          monto: tarifas[p.puesto] * a.atraso
        });
      });
    });
    return filas;
  }

  // ── todo junto ──────────────────────────────────────────────────────────────────────────────────

  /**
   * La semana completa, sin tocar Drive ni el CRM.
   *   descargas: [{ dia, filas }]  ·  historiales: { idProceso: [movimientos crudos] }  ·  cfg: la configuración
   * Devuelve { deptos: {DEPTO: {lotes, obra, filas, total}}, revisar: [...], rechazos: [...], conteoDistinto: [...],
   *            lotes: [...] (renglones para el Evaluador), dias: [...] }.
   * rechazos trae también los lotes sin historial (sinHistorial: true).
   */
  function calcularSemana(descargas, historiales, cfg) {
    var festivos = festivosDe(cfg);
    var ex = excluir(detectar(descargas, cfg), cfg.excluidos);
    var atrasos = ex.atrasos;
    // Control: nuestro conteo contra el del CRM, los dos del MISMO día (el de la descarga de donde salió el número del
    // CRM). Antes se contaba hasta el último día visto y daba falsas alarmas cuando el lote se movía a media semana
    // (07/12/2026: 2,790 procesos de 3 días, 0 diferencias reales).
    var conteoDistinto = atrasos.filter(function (a) {
      return a.ultimo != null && diasHabiles(a.ultimo, a.diaCrm, festivos) !== a.diasHabiles;
    }).map(function (a) {
      return { lote: a.lote, crm: a.diasHabiles, nuestro: diasHabiles(a.ultimo, a.diaCrm, festivos),
               ultimo: texto(a.ultimo), dia: texto(a.diaCrm) };
    });

    var copiar = function (a) { var c = {}; Object.keys(a).forEach(function (k) { c[k] = a[k]; }); return c; };
    var porArea = {}, revisar = [], listaRechazos = [];
    var plazoObra = (cfg.contrato_obra && cfg.contrato_obra.dias) || 3;
    DEPTOS.forEach(function (d) { porArea[d] = []; });
    atrasos.forEach(function (a) {
      var area = cfg.tiempos[String(a.paso)].area;
      var h = historiales && historiales[a.idProceso];
      if (h && esCancelacion(a.fila && a.fila.comentario)) a.cancelacion = fechaCancelacion(h);
      if (h) {
        var r = rechazos(a, h, cfg, festivos);
        if (r) listaRechazos.push({ a: a, area: area, det: r });
      } else {
        listaRechazos.push({ a: a, area: area, det: null });
      }
      if (area !== 'PROYECTOS/ADMON') {
        if (a.paso === 5 && h && esContratoObra(a, h)) {
          if (a.diasHabiles <= plazoObra) return;
          a = copiar(a); a.obra = true; a.atraso = a.diasHabiles - plazoObra;
        }
        (porArea[area] = porArea[area] || []).push(a);
        return;
      }
      if (Number(cfg.estatus2.simultaneo) === 1) {
        // Simultáneo (manual MC010, decidido el 01/12/2026): las dos áreas tienen el expediente a la vez y los días no
        // se suman. Solo Proyectos se atrasa, desde la entrada al estatus 2. No necesita el historial.
        var conTopo = String(a.fila.topografico).trim() === '1';
        var plazoP = conTopo ? (cfg.estatus2.dias_proyectos_topografico || 10) : cfg.estatus2.dias_proyectos;
        if (a.diasHabiles <= plazoP) return;
        var p2 = copiar(a); p2.atraso = a.diasHabiles - plazoP;
        porArea.PROYECTOS.push(p2);
        return;
      }
      var partes = h ? resolverEstatus2(a, h, cfg, festivos) : null;
      if (!partes) { revisar.push(a); return; }
      partes.forEach(function (p) {
        if (p.dias <= p.plazo) return;
        if (p.area === 'ADMINISTRACION' && Number(cfg.estatus2.reportar_admon) === 0) return;   // no se reporta
        var copia = copiar(a);
        copia.ultimo = p.desde; copia.diasHabiles = p.dias; copia.atraso = p.dias - p.plazo;
        porArea[p.area].push(copia);
      });
    });

    var numeros = numerosEstatus(descargas, cfg), recorridos = {};
    atrasos.forEach(function (a) {
      var h = historiales && historiales[a.idProceso];
      if (h && !recorridos[a.idProceso]) recorridos[a.idProceso] = recorrido(h, festivos, Math.max.apply(null, a.vistos), numeros);
    });

    var rechazosPorProceso = {};
    listaRechazos.forEach(function (x) {
      rechazosPorProceso[x.a.idProceso] = { det: x.det, sinHistorial: !x.det, diasCrm: x.a.diasHabiles };
    });

    var deptos = {};
    DEPTOS.forEach(function (d) {
      var filas = filasDepartamento(d, porArea[d], cfg);
      var lotes = {}, obra = {};
      porArea[d].forEach(function (a) { lotes[a.lote] = true; if (a.obra) obra[a.lote] = true; });
      deptos[d] = { titulo: TITULOS[d], lotes: Object.keys(lotes).sort(), obra: Object.keys(obra).sort(), filas: filas,
                    total: filas.reduce(function (s, f) { return s + f.monto; }, 0) };
    });
    return {
      deptos: deptos, conteoDistinto: conteoDistinto,
      revisar: revisar.map(function (a) {
        return { idLote: a.idLote, lote: a.lote, proceso: a.proceso, ultimo: a.ultimo == null ? null : texto(a.ultimo),
                 diasHabiles: a.diasHabiles, topografico: a.fila.topografico,
                 vistos: a.vistos.map(texto) };
      }),
      rechazos: listaRechazos.map(function (x) {
        var a = x.a;
        return { idLote: a.idLote, lote: a.lote, proceso: a.proceso, area: x.area,
                 ultimo: a.ultimo == null ? null : texto(a.ultimo), diasHabiles: a.diasHabiles,
                 diasTramos: x.det ? x.det.diasTramos : null, eventos: x.det ? x.det.eventos : [],
                 sinHistorial: !x.det, vistos: a.vistos.map(texto) };
      }),
      lotes: lotesEvaluador(porArea, rechazosPorProceso, cfg, { recorridos: recorridos }),
      excluidos: ex.fuera,
      dias: descargas.map(function (d) { return d.dia; }).sort()
    };
  }

  return {
    MESES: MESES, TITULOS: TITULOS, DEPTOS: DEPTOS,
    hoyEnCrm: hoyEnCrm, unicos: unicos, sinAcentos: sinAcentos, norm: norm, dia: dia, texto: texto, diaSemana: diaSemana, diasHabiles: diasHabiles,
    semana: semana, rangoTexto: rangoTexto, nombreCarpeta: nombreCarpeta, nombreArchivo: nombreArchivo,
    detectar: detectar, excluir: excluir, necesitanHistorial: necesitanHistorial, resolverEstatus2: resolverEstatus2,
    esContratoObra: esContratoObra, rechazos: rechazos, tramosCrm: tramosCrm, recorrido: recorrido, numerosEstatus: numerosEstatus,
    esCancelacion: esCancelacion, fechaCancelacion: fechaCancelacion,
    filasDepartamento: filasDepartamento, calcularSemana: calcularSemana, festivosDe: festivosDe
  };
})();

if (typeof module !== 'undefined') module.exports = AtrasosLogica;
