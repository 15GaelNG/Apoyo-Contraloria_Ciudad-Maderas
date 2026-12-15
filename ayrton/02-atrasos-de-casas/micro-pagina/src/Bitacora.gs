/**
 * Una fila por corrida en la pestaña BITACORA: qué se hizo, quién (o el activador), cuántas peticiones y cómo terminó.
 * Es lo que la página muestra en "Bitácora" y lo primero que hay que revisar si algo no salió.
 */
var Bitacora = (function () {
  function registrar(modulo, accion, origen, resultado, peticiones, detalle) {
    try {
      Config.pestana('BITACORA').appendRow([new Date(), modulo, accion, Acceso.correo() || 'activador', origen,
                                            resultado, peticiones || 0, String(detalle || '').slice(0, 1000)]);
    } catch (e) {
      console.error('No se pudo escribir la bitácora: ' + e.message);
    }
  }

  /** Corre `fn` con candado (nada en paralelo contra el CRM) y deja su fila en la bitácora, salga bien o mal. */
  function correr(modulo, accion, origen, fn) {
    var candado = LockService.getScriptLock();
    if (!candado.tryLock(20000)) {
      throw new Error('Ya hay otra corrida en curso (descarga o generación). Espera a que termine.');
    }
    var inicio = Date.now();
    try {
      var r = fn();
      registrar(modulo, accion, origen, 'OK', CrmCasas.peticiones(),
                (r && r.resumen ? r.resumen : '') + ' · ' + Math.round((Date.now() - inicio) / 1000) + ' s');
      Progreso.terminar(true, r && r.resumen, r);
      return r;
    } catch (e) {
      registrar(modulo, accion, origen, 'ERROR', CrmCasas.peticiones(), e.message);
      Progreso.terminar(false, e.message);
      throw e;
    } finally {
      candado.releaseLock();
    }
  }

  function ultimas(n) {
    var h = Config.pestana('BITACORA'), total = h.getLastRow() - 1;
    if (total < 1) return [];
    var k = Math.min(n || 20, total);
    return h.getRange(h.getLastRow() - k + 1, 1, k, 8).getValues().reverse().map(function (f) {
      return { fecha: f[0] instanceof Date ? f[0].toISOString() : String(f[0]), modulo: f[1], accion: f[2],
               quien: f[3], origen: f[4], resultado: f[5], peticiones: f[6], detalle: f[7] };
    });
  }

  return { registrar: registrar, correr: correr, ultimas: ultimas };
})();
