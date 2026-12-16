/**
 * El avance de la corrida en curso, para la barra de progreso de la página (la misma vista del reporte de Bere).
 * Apps Script no puede mandar eventos a la página: el servidor deja aquí (CacheService) en qué etapa va, cuántos
 * lleva de cuántos y qué está haciendo; la página lo pide cada ~1.5 s con apiProgreso().
 * Una sola corrida a la vez (el candado de Bitacora.correr), así que basta una llave.
 */
var Progreso = (function () {
  var LLAVE = 'progreso_corrida';
  var estado = null;

  function guardar() {
    estado.pulso = Date.now();
    CacheService.getScriptCache().put(LLAVE, JSON.stringify(estado), 21600);
  }

  /** etapas: [{ nombre, icono, peso, segundos? }] — segundos = cuánto suele tardar si es una sola petición. */
  function iniciar(modulo, accion, etapas, origen) {
    estado = { id: String(Date.now()), modulo: modulo, accion: accion, origen: origen || 'página', inicio: Date.now(),
               etapas: etapas.map(function (e) { return { nombre: e.nombre, icono: e.icono, peso: e.peso,
                                                           segundos: e.segundos || 0, estado: '' }; }),
               etapa: -1, hechos: 0, total: 0, actual: '', detalle: '', inicioEtapa: Date.now(), consultas: 0,
               recientes: [], fin: null };
    guardar();
  }

  function etapa(i, total, detalle) {
    if (!estado) return;
    for (var k = 0; k < i; k++) estado.etapas[k].estado = 'ok';
    estado.etapas[i].estado = 'va';
    estado.etapa = i; estado.hechos = 0; estado.total = total || 0; estado.actual = ''; estado.detalle = detalle || '';
    estado.inicioEtapa = Date.now();
    guardar();
  }

  /** Empieza a trabajar en `actual` (un lote, un día, un departamento). */
  function en(actual, detalle) {
    if (!estado) return;
    estado.actual = actual || ''; if (detalle != null) estado.detalle = detalle;
    guardar();
  }

  /** Terminó uno: suma y lo deja en "Ya quedaron". consulta = si fue una petición al CRM. */
  function listo(nombre, consulta) {
    if (!estado) return;
    estado.hechos++;
    if (consulta) estado.consultas++;
    if (nombre) {
      estado.recientes.unshift({ k: estado.hechos + '-' + nombre, nombre: nombre });
      estado.recientes = estado.recientes.slice(0, 14);
    }
    guardar();
  }

  function consulta() { if (estado) { estado.consultas++; guardar(); } }

  function terminar(ok, mensaje, resultado) {
    if (!estado) return;
    if (ok) estado.etapas.forEach(function (e) { e.estado = 'ok'; });
    else if (estado.etapa >= 0) estado.etapas[estado.etapa].estado = 'error';
    estado.fin = { ok: ok, mensaje: mensaje || '', resultado: resultado || null, cuando: Date.now() };
    guardar();
    estado = null;
  }

  function leer() {
    var t = CacheService.getScriptCache().get(LLAVE);
    return t ? JSON.parse(t) : null;
  }

  return { iniciar: iniciar, etapa: etapa, en: en, listo: listo, consulta: consulta, terminar: terminar, leer: leer };
})();
