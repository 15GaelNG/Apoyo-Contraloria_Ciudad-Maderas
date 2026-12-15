/**
 * Cliente del CRM Casas (casasmaderascrm.gphsis.com) con UrlFetchApp.
 * Port de `dl casas` (Downloader: downloader/casas/*.py y crm/api.py). Las mismas reglas, porque el servidor es
 * compartido con toda la oficina:
 *   · una petición cada 6 s como mínimo (como `dl`, intervalo de casas) y nunca dos a la vez (LockService);
 *   · si la contraseña no entra: UN solo intento y se detiene hasta que alguien la actualice (no bloquear la cuenta);
 *   · reintenta solo lo temporal (sin red, 408/425/429/5xx); ante 404 u otra cosa rara, se para.
 *
 * Login (part16.har, solo nombres de campo): POST IniciarSesion/crearSesion con JSON {usuario, contrasena} →
 * {success, message, data} y la cookie `session_casascrm`. La sesión vencida se nota porque redirige a la raíz
 * o responde el formulario con contraseña.
 */
var CrmCasas = (function () {
  var BASE = 'https://casasmaderascrm.gphsis.com/';
  var INTERVALO_MS = 6000;
  var CACHE_COOKIE = 'crm_casas_cookie';
  var PROP_ULTIMA = 'CRM_ULTIMA_PETICION';
  var PROP_RECHAZO = 'CRM_RECHAZADA';            // fecha en que el CRM rechazó la contraseña guardada
  var REINTENTABLES = [0, 408, 425, 429, 500, 502, 503, 504];
  var PANTALLA_EN_PROCESO = 'reportes/Reportes/reporte_proceso';
  var UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36';

  var peticiones = 0;                             // de esta ejecución, para la bitácora

  function props() { return PropertiesService.getScriptProperties(); }

  // ── credencial ──────────────────────────────────────────────────────────────────────────────────

  function credencial() {
    var p = props();
    return { usuario: p.getProperty('CRM_USUARIO') || '', password: p.getProperty('CRM_PASSWORD') || '' };
  }

  /** Lo que la página puede saber de la credencial (nunca la contraseña). */
  function estadoCredencial() {
    var p = props(), u = p.getProperty('CRM_USUARIO') || '';
    return {
      configurada: !!(u && p.getProperty('CRM_PASSWORD')),
      usuario: u ? u.slice(0, 2) + '•••' + u.slice(-1) : '',
      guardada: p.getProperty('CRM_GUARDADA') || '',
      rechazada: p.getProperty(PROP_RECHAZO) || '',
      sesion: !!CacheService.getScriptCache().get(CACHE_COOKIE)
    };
  }

  function guardarCredencial(usuario, password) {
    if (!usuario || !password) throw new Error('Escribe el usuario y la contraseña del CRM.');
    props().setProperties({ CRM_USUARIO: String(usuario).trim(), CRM_PASSWORD: String(password),
                            CRM_GUARDADA: new Date().toISOString() });
    props().deleteProperty(PROP_RECHAZO);
    CacheService.getScriptCache().remove(CACHE_COOKIE);
  }

  // ── ritmo ───────────────────────────────────────────────────────────────────────────────────────

  function esperarTurno() {
    var ultima = Number(props().getProperty(PROP_ULTIMA) || 0);
    var falta = ultima + INTERVALO_MS - Date.now();
    if (falta > 0) Utilities.sleep(falta + Math.floor(Math.random() * 400));
    props().setProperty(PROP_ULTIMA, String(Date.now()));
    peticiones++;
  }

  // ── cookies ─────────────────────────────────────────────────────────────────────────────────────

  function cookiesDe(resp, jar) {
    var h = resp.getAllHeaders()['Set-Cookie'];
    (Array.isArray(h) ? h : h ? [h] : []).forEach(function (linea) {
      var par = String(linea).split(';')[0], i = par.indexOf('=');
      if (i > 0) jar[par.slice(0, i).trim()] = par.slice(i + 1).trim();
    });
    return jar;
  }

  function cabeceraCookie(jar) {
    return Object.keys(jar).map(function (k) { return k + '=' + jar[k]; }).join('; ');
  }

  // ── login ───────────────────────────────────────────────────────────────────────────────────────

  /** Un solo intento. Si el CRM dice que no, queda marcado y no se vuelve a intentar solo. */
  /** El proyecto de Pruebas nunca toca el CRM (servidor compartido de la oficina). */
  function noEnPruebas() {
    if (Config.esPruebas()) throw new Error('En Pruebas no se consulta el CRM: los días salen del Real o de «reproducir».');
  }

  function entrar() {
    noEnPruebas();
    var rechazo = props().getProperty(PROP_RECHAZO);
    if (rechazo) {
      throw new Error('El CRM rechazó la contraseña guardada (' + rechazo.slice(0, 10) + '). No se reintenta para no ' +
                      'bloquear la cuenta: actualízala en Configuración.');
    }
    var c = credencial();
    if (!c.usuario || !c.password) throw new Error('Falta la cuenta del CRM: guárdala en Configuración.');

    var jar = {};
    esperarTurno();
    cookiesDe(UrlFetchApp.fetch(BASE, { followRedirects: false, muteHttpExceptions: true,
                                        headers: { 'User-Agent': UA } }), jar);
    esperarTurno();
    var r = UrlFetchApp.fetch(BASE + 'IniciarSesion/crearSesion', {
      method: 'post', contentType: 'application/json', followRedirects: false, muteHttpExceptions: true,
      payload: JSON.stringify({ usuario: c.usuario, contrasena: c.password }),
      headers: { 'Accept': 'application/json, text/plain, */*', 'Origin': BASE.replace(/\/$/, ''), 'Referer': BASE,
                 'User-Agent': UA, 'Cookie': cabeceraCookie(jar) }
    });
    cookiesDe(r, jar);
    var cuerpo = null;
    try { cuerpo = JSON.parse(r.getContentText()); } catch (e) { cuerpo = null; }
    if (!cuerpo || cuerpo.success !== true) {
      if (cuerpo && cuerpo.success === false) {
        props().setProperty(PROP_RECHAZO, new Date().toISOString());
        throw new Error('El CRM no aceptó el usuario y la contraseña (' + String(cuerpo.message || r.getResponseCode())
                        .slice(0, 120) + '). No se reintentó: revísalos en Configuración.');
      }
      throw new Error('El login del CRM respondió algo inesperado (' + r.getResponseCode() + '). Se detuvo.');
    }
    if (!jar.session_casascrm) {
      throw new Error('El CRM aceptó la contraseña pero no mandó la cookie session_casascrm. Se detuvo: hay que ' +
                      'revisar el login (¿cambió el CRM?).');
    }
    var cookie = cabeceraCookie(jar);
    CacheService.getScriptCache().put(CACHE_COOKIE, cookie, 21600);
    return cookie;
  }

  function cookie() {
    return CacheService.getScriptCache().get(CACHE_COOKIE) || entrar();
  }

  // ── consultas ───────────────────────────────────────────────────────────────────────────────────

  function esLogin(resp) {
    var code = resp.getResponseCode();
    if (code >= 300 && code < 400) {
      var loc = String(resp.getAllHeaders()['Location'] || '');
      return loc === '/' || loc === BASE || /^https?:\/\/[^/]+\/?$/.test(loc);
    }
    var t = resp.getContentText().slice(0, 5000).toLowerCase();
    return t.indexOf('type="password"') >= 0 || t.indexOf("type='password'") >= 0;
  }

  /** GET como la app (axios) y la lista `data`. Renueva la sesión una vez si venció. */
  function datos(ruta, pantalla) {
    noEnPruebas();
    var renovada = false;
    for (var intento = 0; intento <= 3; intento++) {
      var ck = cookie();                            // si hay que entrar y no se puede, el error sube tal cual
      esperarTurno();
      var code = 0, resp = null;
      try {
        resp = UrlFetchApp.fetch(BASE + ruta, {
          followRedirects: false, muteHttpExceptions: true,
          headers: { 'Accept': 'application/json, text/plain, */*', 'Referer': BASE + (pantalla || PANTALLA_EN_PROCESO),
                     'User-Agent': UA, 'Cookie': ck }
        });
        code = resp.getResponseCode();
      } catch (e) {
        code = 0;                                   // sin red o tiempo agotado: temporal
      }
      if (resp && (code === 401 || code === 403 || esLogin(resp))) {
        if (renovada) throw new Error('El CRM pidió iniciar sesión otra vez justo después de entrar. Se detuvo.');
        CacheService.getScriptCache().remove(CACHE_COOKIE);
        renovada = true;
        intento--;                                  // renovar no cuenta como reintento
        continue;
      }
      if (code >= 200 && code < 300) return desenvolver(resp.getContentText(), ruta);
      if (REINTENTABLES.indexOf(code) < 0) {
        throw new Error('El CRM respondió ' + code + ' en ' + ruta + '. Se detuvo (no se insiste a ciegas).');
      }
      if (intento < 3) Utilities.sleep(code === 429 ? 15000 * (intento + 1) : 2000 * Math.pow(2, intento));
    }
    throw new Error('El CRM no respondió bien tras 3 reintentos en ' + ruta + ' (último: ' + code + ').');
  }

  function desenvolver(texto, ruta) {
    var j;
    try { j = JSON.parse(texto); } catch (e) {
      throw new Error(ruta + ' no respondió JSON: ' + texto.slice(0, 120).replace(/\s+/g, ' '));
    }
    if (!j || j.success !== true) throw new Error(ruta + ' no respondió success=true: ' + String(j && j.message).slice(0, 150));
    if (j.data == null) return [];
    if (!Array.isArray(j.data)) throw new Error(ruta + ': `data` no es una lista');
    return j.data;
  }

  /** Reporte "en proceso" completo: 1 petición (~1,000 filas, 68 columnas). */
  function enProceso() {
    var filas = datos('reportes/Reportes/obtenerReporteProcesoOFinal?finalizado=0', PANTALLA_EN_PROCESO);
    if (filas.length && !('idProceso' in filas[0] && 'idLote' in filas[0])) {
      throw new Error('El reporte en proceso cambió de forma: faltan idProceso/idLote.');
    }
    return filas;
  }

  /** Historial de un proceso: 1 petición. El `2` (tipoEsquema) va fijo, como en la app. */
  function historial(idProceso, idLote, idCliente) {
    return datos('reportes/Reportes/obtenerHistorialCasas/' + idProceso + '/2/' + idLote + '/' + idCliente,
                 PANTALLA_EN_PROCESO);
  }

  return {
    estadoCredencial: estadoCredencial, guardarCredencial: guardarCredencial, entrar: entrar,
    sesion: cookie,                               // la sesión guardada o, si venció, un login (1 intento)
    enProceso: enProceso, historial: historial,
    peticiones: function () { return peticiones; }
  };
})();
