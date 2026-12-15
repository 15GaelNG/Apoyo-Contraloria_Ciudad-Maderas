/**
 * Inicio de sesión con Google, al estilo del Inventario de Control Interno, pero sin contraseñas: la web app ya es solo
 * del dominio (Google confirma quién es) y USUARIOS dice si tiene acceso y con qué rol.
 *
 *   estadoLogin()  qué cuenta de Google abrió la página y si puede entrar (no truena: lo pinta la pantalla de login)
 *   entrar()       «Continuar como …»: crea la sesión (token en CacheService, 3 h sin uso) y lo anota en BITACORA
 *   validar(token) la sesión, si sigue viva Y es de la misma cuenta de Google; la renueva
 *   salir(token)   cierra la sesión
 *   solicitar()    quien no tiene acceso lo pide; queda en la pestaña SOLICITUDES para que un ADMIN lo resuelva
 *
 * Las api… de siempre siguen protegidas por Acceso.requerir() (la cuenta de Google + USUARIOS). La sesión es la capa de
 * «entrar y salir»: sin ella la página no carga nada (apiInicio la pide).
 */
var Sesion = (function () {
  var INACTIVIDAD_S = 3 * 3600;          // 3 h sin uso → vence (CacheService guarda hasta 6 h)
  var PREFIJO = 'ses_';
  var SOLICITUDES = 'SOLICITUDES';
  var ENC_SOL = ['FECHA', 'CORREO', 'MOTIVO', 'ESTADO', 'RESOLVIO', 'FECHA_RESOLUCION', 'ROL'];

  function cache() { return CacheService.getScriptCache(); }

  function iniciales(nombre, correo) {
    var partes = String(nombre || '').trim().split(/\s+/).filter(Boolean);
    if (partes.length >= 2) return (partes[0].charAt(0) + partes[1].charAt(0)).toUpperCase();
    return String(correo || '?').slice(0, 2).toUpperCase();
  }

  /** «nombre.apellido@…» → «Nombre Apellido» (solo para mostrar a quien no está en USUARIOS). */
  function nombreDeCorreo(correo) {
    return String(correo || '').split('@')[0].split(/[._-]+/).filter(Boolean)
      .map(function (p) { return p.charAt(0).toUpperCase() + p.slice(1); }).join(' ');
  }

  function hojaSolicitudes() {
    var ss = Config.hoja(), h = ss.getSheetByName(SOLICITUDES);
    if (!h) {
      h = ss.insertSheet(SOLICITUDES);
      h.getRange(1, 1, 1, ENC_SOL.length).setValues([ENC_SOL]).setFontWeight('bold')
        .setBackground('#06263A').setFontColor('#FFFFFF');
      h.setFrozenRows(1);
    }
    return h;
  }

  function solicitudPendiente(correo) {
    var h = Config.hoja().getSheetByName(SOLICITUDES);
    if (!h || h.getLastRow() < 2) return null;
    var v = h.getRange(2, 1, h.getLastRow() - 1, ENC_SOL.length).getValues();
    for (var i = v.length - 1; i >= 0; i--) {
      if (String(v[i][1]).trim().toLowerCase() === correo && String(v[i][3]) === 'PENDIENTE') {
        return { fecha: v[i][0] instanceof Date ? v[i][0].toISOString() : String(v[i][0]), motivo: String(v[i][2]) };
      }
    }
    return null;
  }

  function estadoLogin() {
    var correo = Acceso.correo(), u = correo ? Acceso.usuario() : null;
    var r = {
      sistema: Config.NOMBRE, entorno: Config.entorno(), version: Config.VERSION,
      url: ScriptApp.getService().getUrl(),
      cambiarCuenta: 'https://accounts.google.com/AccountChooser?continue=' + encodeURIComponent(ScriptApp.getService().getUrl()),
      correo: correo, detectado: !!correo, registrado: !!u,
      nombre: u ? u.nombre : nombreDeCorreo(correo), rol: u ? u.rol : null
    };
    r.iniciales = iniciales(r.nombre, correo);
    if (correo && !u) {
      try { r.solicitud = solicitudPendiente(correo); } catch (e) { r.solicitud = null; }
    }
    return r;
  }

  function entrar() {
    var u = Acceso.requerir();
    var token = Utilities.getUuid(), ahora = Date.now();
    cache().put(PREFIJO + token, JSON.stringify({ correo: u.correo, creada: ahora }), INACTIVIDAD_S);
    Bitacora.registrar('Sistema', 'Inicio de sesión', 'página', 'OK', 0, 'Google · ' + u.rol);
    return { token: token, inactividadMin: INACTIVIDAD_S / 60 };
  }

  /** La sesión, o null si venció, no existe o es de otra cuenta de Google (un token copiado no sirve en otra cuenta). */
  function validar(token) {
    if (!token) return null;
    var k = PREFIJO + token, g = cache().get(k);
    if (!g) return null;
    var s = JSON.parse(g);
    if (s.correo !== Acceso.correo()) return null;
    cache().put(k, g, INACTIVIDAD_S);                     // cada uso la renueva
    return s;
  }

  function salir(token) {
    if (token) cache().remove(PREFIJO + token);
    return { ok: true };
  }

  function solicitar(motivo) {
    var correo = Acceso.correo();
    if (!correo) throw new Error('No se detectó tu cuenta de Google. Abre la página con tu cuenta de la empresa.');
    if (Acceso.usuario()) return { yaTiene: true };
    motivo = String(motivo || '').trim().slice(0, 300);
    if (motivo.length < 5) throw new Error('Escribe para qué necesitas el acceso (por ejemplo: «dictaminar atrasos»).');
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (solicitudPendiente(correo)) return { yaPedida: true };
      hojaSolicitudes().appendRow([new Date(), correo, motivo, 'PENDIENTE', '', '', '']);
    } finally { lock.releaseLock(); }
    return { ok: true };
  }

  /** Las pendientes, para Configuración (ADMIN). */
  function solicitudes() {
    var h = Config.hoja().getSheetByName(SOLICITUDES);
    if (!h || h.getLastRow() < 2) return [];
    return h.getRange(2, 1, h.getLastRow() - 1, ENC_SOL.length).getValues()
      .map(function (v, i) {
        return { fila: i + 2, fecha: v[0] instanceof Date ? v[0].toISOString() : String(v[0]), correo: String(v[1]),
                 motivo: String(v[2]), estado: String(v[3]) };
      })
      .filter(function (s) { return s.estado === 'PENDIENTE'; });
  }

  /** Aprobar (rol = ADMIN | ANALISTA | LECTURA) o rechazar (rol vacío) una solicitud. */
  function resolver(fila, rol, admin) {
    var h = hojaSolicitudes(), v = h.getRange(fila, 1, 1, ENC_SOL.length).getValues()[0];
    if (String(v[3]) !== 'PENDIENTE') throw new Error('Esa solicitud ya se resolvió. Recarga la lista.');
    var correo = String(v[1]).trim().toLowerCase();
    rol = String(rol || '').toUpperCase();
    if (rol && ['ADMIN', 'ANALISTA', 'LECTURA'].indexOf(rol) < 0) throw new Error('Rol desconocido: ' + rol);
    if (rol) {
      var ya = Config.filas('USUARIOS').some(function (f) { return String(f.CORREO).trim().toLowerCase() === correo; });
      if (!ya) Config.pestana('USUARIOS').appendRow([correo, nombreDeCorreo(correo), rol]);
      CacheService.getScriptCache().remove('usuario_' + correo);   // Acceso recordaba el «sin acceso» 10 min
    }
    h.getRange(fila, 4, 1, 4).setValues([[rol ? 'APROBADA' : 'RECHAZADA', admin.correo, new Date(), rol]]);
    Bitacora.registrar('Sistema', rol ? 'Acceso aprobado' : 'Acceso rechazado', 'página', 'OK', 0, correo + (rol ? ' · ' + rol : ''));
    return { ok: true, correo: correo, rol: rol || null };
  }

  return { estadoLogin: estadoLogin, entrar: entrar, validar: validar, salir: salir, solicitar: solicitar,
           solicitudes: solicitudes, resolver: resolver, INACTIVIDAD_MIN: INACTIVIDAD_S / 60 };
})();
