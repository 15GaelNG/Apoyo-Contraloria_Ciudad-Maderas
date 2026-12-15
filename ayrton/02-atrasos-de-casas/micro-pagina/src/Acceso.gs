/**
 * Quién puede entrar: login de Google (la web app es solo del dominio) + la pestaña USUARIOS de la hoja de datos.
 *   ADMIN    → todo: botones manuales, cuenta del CRM, activadores, conexiones
 *   ANALISTA → usa la página como LECTURA (el seguimiento vive en la hoja «Seguimiento»); no ve la configuración
 *   LECTURA  → ver estado, resultados, dictamen y bitácora
 * Quien desplegó (el dueño del script) siempre es ADMIN.
 */
var Acceso = (function () {
  function correo() {
    try { return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (e) { return ''; }
  }

  function dueno() {
    try { return String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase(); } catch (e) { return ''; }
  }

  function usuario() {
    var c = correo();
    if (!c) return null;
    if (c === dueno()) return { correo: c, nombre: 'Administrador', rol: 'ADMIN' };
    var cache = CacheService.getScriptCache(), k = 'usuario_' + c, g = cache.get(k);
    if (g) return g === '-' ? null : JSON.parse(g);
    var u = Config.filas('USUARIOS').filter(function (f) { return String(f.CORREO).trim().toLowerCase() === c; })[0];
    var r = u ? { correo: c, nombre: String(u.NOMBRE || c), rol: String(u.ROL || 'LECTURA').trim().toUpperCase() } : null;
    cache.put(k, r ? JSON.stringify(r) : '-', 600);
    return r;
  }

  /** Para cada api…: la persona o un error claro. rol = 'ADMIN' (configurar) o 'ANALISTA' (dictaminar; ADMIN también). */
  function requerir(rol) {
    var u = usuario();
    if (!u) throw new Error('Tu cuenta (' + (correo() || 'sin correo') + ') no tiene acceso. Pídelo a Contraloría.');
    if (rol === 'ADMIN' && u.rol !== 'ADMIN') throw new Error('Esta acción es solo para administradores.');
    if (rol === 'ANALISTA' && u.rol !== 'ADMIN' && u.rol !== 'ANALISTA') {
      throw new Error('Esta acción es solo para quien dictamina (rol ANALISTA).');
    }
    return u;
  }

  return { correo: correo, usuario: usuario, requerir: requerir, dueno: dueno };
})();
