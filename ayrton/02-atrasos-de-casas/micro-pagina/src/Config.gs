/**
 * Dónde vive todo y la configuración editable.
 *
 * ScriptProperties (las llena `instalar()` una sola vez; nunca van a git):
 *   HOJA_DATOS_ID   la Google Sheet "Reportes especiales · Contraloría – datos"
 *   CARPETA_RAIZ_ID la carpeta de Drive con datos/ y salidas/
 *   CRM_USUARIO, CRM_PASSWORD  la cuenta del CRM Casas (ver CrmCasas.gs). Solo se escriben desde la página (ADMIN).
 *
 * La configuración de cada módulo vive en pestañas de la hoja de datos, para editarla sin tocar código.
 */
var Config = (function () {
  var VERSION = '0.1.0';
  var NOMBRE = 'Reportes especiales · Contraloría';

  var PESTANAS = {
    USUARIOS: ['CORREO', 'NOMBRE', 'ROL'],
    BITACORA: ['FECHA', 'MODULO', 'ACCION', 'QUIEN', 'ORIGEN', 'RESULTADO', 'PETICIONES', 'DETALLE'],
    ATRASOS_TIEMPOS: ['ESTATUS', 'NOMBRE', 'AREA', 'DIAS'],
    ATRASOS_ESTATUS2: ['CLAVE', 'VALOR'],
    ATRASOS_REGLAS: ['CLAVE', 'VALOR'],
    ATRASOS_TARIFAS: ['PUESTO', 'MONTO'],
    ATRASOS_LINEA: ['DEPARTAMENTO', 'PUESTO', 'USUARIO'],
    FESTIVOS: ['FECHA', 'MOTIVO']
  };

  function props() { return PropertiesService.getScriptProperties(); }

  /**
   * Entorno de ESTE proyecto (ScriptProperty ENTORNO). Hay dos proyectos con el mismo código:
   *   REAL    (o vacío) el que descarga del CRM y usa Silvia
   *   PRUEBAS nunca consulta el CRM, no tiene activadores, rechaza el DESCUENTOS CH real; lee los días del Real y de la
   *           carpeta «reproducir» (DATOS_REAL_ID, REPRODUCIR_ID; las pone instalarPruebas()).
   */
  function entorno() { return props().getProperty('ENTORNO') === 'PRUEBAS' ? 'PRUEBAS' : 'REAL'; }
  function esPruebas() { return entorno() === 'PRUEBAS'; }

  function requerida(clave) {
    var v = props().getProperty(clave);
    if (!v) throw new Error('Falta ' + clave + ': corre instalar() una vez desde el editor de Apps Script.');
    return v;
  }

  function hoja() { return SpreadsheetApp.openById(requerida('HOJA_DATOS_ID')); }
  function carpetaRaiz() { return DriveApp.getFolderById(requerida('CARPETA_RAIZ_ID')); }

  /** Subcarpeta por ruta ('datos/casas/en_proceso'), creándola si no existe. */
  function carpeta(ruta) {
    var raiz = requerida('CARPETA_RAIZ_ID');
    return carpetaBajo(raiz, ruta, true);
  }

  /**
   * Buscar carpetas por nombre en Drive tarda ~0.5 s por nivel: el ID de cada ruta se recuerda en esta ejecución y en
   * CacheService (6 h). Si el ID recordado ya no abre (se borró), se vuelve a buscar. crear=false → null si no existe.
   */
  var memoCarpetas = {};
  function carpetaBajo(raizId, ruta, crear) {
    var k = 'carpeta_' + raizId + '_' + ruta, cache = CacheService.getScriptCache();
    var id = memoCarpetas[k] || cache.get(k);
    if (id) {
      try { var f = DriveApp.getFolderById(id); memoCarpetas[k] = id; return f; } catch (e) { cache.remove(k); }
    }
    var c = DriveApp.getFolderById(raizId);
    var partes = ruta.split('/').filter(Boolean);
    for (var i = 0; i < partes.length; i++) {
      var it = c.getFoldersByName(partes[i]);
      if (it.hasNext()) c = it.next();
      else if (crear) c = c.createFolder(partes[i]);
      else return null;
    }
    memoCarpetas[k] = c.getId();
    cache.put(k, c.getId(), 21600);
    return c;
  }

  /**
   * Las reglas de Atrasos para lo que solo se muestra (timeline): 10 min en CacheService para no abrir la hoja de datos
   * en cada clic. La generación siempre usa atrasos(), que lee la hoja.
   */
  function atrasosRapido() {
    var cache = CacheService.getScriptCache(), g = cache.get('cfg_atrasos');
    if (g) return JSON.parse(g);
    var cfg = atrasos();
    try { cache.put('cfg_atrasos', JSON.stringify(cfg), 600); } catch (e) { /* muy grande: sin caché */ }
    return cfg;
  }

  function pestana(nombre) {
    var ss = hoja(), h = ss.getSheetByName(nombre);
    if (!h) {
      h = ss.insertSheet(nombre);
      var enc = PESTANAS[nombre];
      h.getRange(1, 1, 1, enc.length).setValues([enc]).setFontWeight('bold')
        .setBackground('#06263A').setFontColor('#FFFFFF');
      h.setFrozenRows(1);
    }
    return h;
  }

  /** Filas de una pestaña como objetos {ENCABEZADO: valor}, sin las vacías. */
  function filas(nombre) {
    var v = pestana(nombre).getDataRange().getValues();
    var enc = v.shift().map(function (x) { return String(x).trim().toUpperCase(); });
    return v.filter(function (f) { return f.some(function (x) { return x !== ''; }); }).map(function (f) {
      var o = {};
      enc.forEach(function (e, i) { o[e] = f[i]; });
      return o;
    });
  }

  function fechaTexto(v) {
    if (v instanceof Date) return Utilities.formatDate(v, 'America/Mexico_City', 'yyyy-MM-dd');
    return String(v || '').trim().slice(0, 10);
  }

  /** La configuración de Atrasos de casas, con la misma forma que ATRASOS_CONFIG_INICIAL. */
  /** Renglones de ATRASOS_REGLAS: 'contrato_obra.dias' → 3, 'contrato_obra.puestos' → 'DIRECTOR' (separados por coma). */
  function reglasIniciales() {
    var c = ATRASOS_CONFIG_INICIAL;
    return [['contrato_obra.dias', c.contrato_obra.dias], ['contrato_obra.puestos', c.contrato_obra.puestos.join(', ')],
            ['rechazos.ventana_dias', c.rechazos.ventana_dias]];
  }

  /**
   * Cambios de reglas sobre una hoja ya sembrada (sembrar() no pisa lo editado). Corre una vez por revisión.
   *   2 (30/11/2026): estatus 10 deja de multarse; nueva pestaña ATRASOS_REGLAS (contrato de obra, rechazos).
   */
  function migrar() {
    var rev = Number(props().getProperty('CONFIG_REV') || 1);
    if (rev < 2) migrar2();
    if (rev < 3) migrar3();
    if (rev < 4) migrar4();
  }

  /**
   *   4 (01/12/2026): el estatus 2 es SIMULTÁNEO, como dice el manual MC010 (ATRASOS_ESTATUS2 simultaneo = 1): solo
   *     Proyectos se atrasa, desde la entrada al 2. Con esa regla el histórico da 0 atrasos en el 2, igual que Silvia.
   */
  function migrar4() {
    var e2 = pestana('ATRASOS_ESTATUS2');
    var claves = e2.getDataRange().getValues().map(function (r) { return String(r[0]).trim(); });
    if (claves.indexOf('simultaneo') < 0) e2.appendRow(['simultaneo', 1]);
    props().setProperty('CONFIG_REV', '4');
  }

  /**
   *   3 (01/12/2026): para que salga lo que Silvia manda (medido en el histórico, ver HALLAZGOS §8):
   *     · estatus 9 (Firma de RL) deja de reportarse (ella mandó 2 de 28);
   *     · la parte de Administración del estatus 2 deja de reportarse (0 de 16): ATRASOS_ESTATUS2 reportar_admon = 0.
   */
  function migrar3() {
    var h = pestana('ATRASOS_TIEMPOS'), v = h.getDataRange().getValues();
    var enc = v[0].map(function (x) { return String(x).trim().toUpperCase(); });
    var cEst = enc.indexOf('ESTATUS'), cArea = enc.indexOf('AREA');
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][cEst]) === '9' && String(v[i][cArea]).trim().toUpperCase() === 'CONTRALORIA') {
        h.getRange(i + 1, cArea + 1).setValue('');
      }
    }
    var e2 = pestana('ATRASOS_ESTATUS2');
    var claves = e2.getDataRange().getValues().map(function (r) { return String(r[0]).trim(); });
    if (claves.indexOf('reportar_admon') < 0) e2.appendRow(['reportar_admon', 0]);
    props().setProperty('CONFIG_REV', '3');
  }

  function migrar2() {
    var h = pestana('ATRASOS_TIEMPOS'), v = h.getDataRange().getValues();
    var enc = v[0].map(function (x) { return String(x).trim().toUpperCase(); });
    var cEst = enc.indexOf('ESTATUS'), cArea = enc.indexOf('AREA');
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][cEst]) === '10' && String(v[i][cArea]).trim().toUpperCase() === 'CONTRALORIA') {
        h.getRange(i + 1, cArea + 1).setValue('');
      }
    }
    var r = pestana('ATRASOS_REGLAS');
    if (r.getLastRow() <= 1) {
      var rr = reglasIniciales();
      r.getRange(2, 1, rr.length, 2).setValues(rr);
      r.autoResizeColumns(1, 2);
    }
    props().setProperty('CONFIG_REV', '2');
  }


  function atrasos() {
    migrar();
    var cfg = { tiempos: {}, estatus2: {}, tarifas: {}, linea: {}, festivos: [],
                contrato_obra: { dias: 3, puestos: ['DIRECTOR'] }, rechazos: { ventana_dias: 30 } };
    filas('ATRASOS_REGLAS').forEach(function (f) {
      var k = String(f.CLAVE).trim().split('.'), v = f.VALOR;
      if (k.length !== 2 || !cfg[k[0]]) return;
      cfg[k[0]][k[1]] = k[1] === 'puestos'
        ? String(v).split(',').map(function (x) { return x.trim().toUpperCase(); }).filter(Boolean)
        : Number(v);
    });
    filas('ATRASOS_TIEMPOS').forEach(function (f) {
      cfg.tiempos[String(f.ESTATUS)] = { nombre: String(f.NOMBRE), area: String(f.AREA || '').trim().toUpperCase(),
                                         dias: Number(f.DIAS) };
    });
    filas('ATRASOS_ESTATUS2').forEach(function (f) { cfg.estatus2[String(f.CLAVE).trim()] = Number(f.VALOR); });
    filas('ATRASOS_TARIFAS').forEach(function (f) { cfg.tarifas[String(f.PUESTO).trim().toUpperCase()] = Number(f.MONTO); });
    filas('ATRASOS_LINEA').forEach(function (f) {
      var d = String(f.DEPARTAMENTO).trim().toUpperCase();
      (cfg.linea[d] = cfg.linea[d] || []).push({ puesto: String(f.PUESTO).trim().toUpperCase(),
                                                 usuario: String(f.USUARIO).trim() });
    });
    filas('FESTIVOS').forEach(function (f) { var t = fechaTexto(f.FECHA); if (t) cfg.festivos.push(t); });
    if (!cfg.tiempos['2'] || !Object.keys(cfg.tarifas).length) {
      throw new Error('La configuración de Atrasos está vacía: corre instalar() o revisa las pestañas ATRASOS_*.');
    }
    return cfg;
  }

  /** Llena las pestañas ATRASOS_* desde ATRASOS_CONFIG_INICIAL, solo si están vacías (no pisa lo editado). */
  function sembrar() {
    var c = ATRASOS_CONFIG_INICIAL;
    var poner = function (nombre, renglones) {
      var h = pestana(nombre);
      if (h.getLastRow() > 1 || !renglones.length) return;
      h.getRange(2, 1, renglones.length, renglones[0].length).setValues(renglones);
      h.autoResizeColumns(1, renglones[0].length);
    };
    poner('ATRASOS_TIEMPOS', Object.keys(c.tiempos).map(function (k) {
      return [Number(k), c.tiempos[k].nombre, c.tiempos[k].area, c.tiempos[k].dias];
    }));
    poner('ATRASOS_ESTATUS2', Object.keys(c.estatus2).map(function (k) { return [k, c.estatus2[k]]; }));
    poner('ATRASOS_REGLAS', reglasIniciales());
    poner('ATRASOS_TARIFAS', Object.keys(c.tarifas).map(function (k) { return [k, c.tarifas[k]]; }));
    var linea = [];
    Object.keys(c.linea).forEach(function (d) {
      c.linea[d].forEach(function (p) { linea.push([d, p.puesto, p.usuario]); });
    });
    poner('ATRASOS_LINEA', linea);
    pestana('FESTIVOS');
    pestana('BITACORA');
  }

  return {
    VERSION: VERSION, NOMBRE: NOMBRE, PESTANAS: PESTANAS,
    props: props, entorno: entorno, esPruebas: esPruebas, hoja: hoja, carpetaRaiz: carpetaRaiz, carpeta: carpeta, carpetaBajo: carpetaBajo, atrasosRapido: atrasosRapido, pestana: pestana, filas: filas,
    atrasos: atrasos, sembrar: sembrar
  };
})();
