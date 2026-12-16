/**
 * Activadores (corren como el dueño del script):
 *   tareaDescargaDiaria → todos los días ~8:00; solo descarga de lunes a viernes
 *   tareaGenerarSemana  → lunes ~8:30; genera la semana anterior (decisión del 01/12/2026: lista al empezar el día)
 * Apps Script los dispara dentro de una ventana de ~15 min alrededor de la hora pedida.
 */
var Tareas = (function () {
  var FUNCIONES = ['tareaDescargaDiaria', 'tareaGenerarSemana', 'alEditarEvaluador'];

  function instaladas() {
    return ScriptApp.getProjectTriggers().filter(function (t) { return FUNCIONES.indexOf(t.getHandlerFunction()) >= 0; })
      .map(function (t) { return t.getHandlerFunction(); });
  }

  function instalar() {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (FUNCIONES.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
    });
    if (Config.esPruebas()) return instaladas();     // Pruebas: no descarga ni genera sola
    ScriptApp.newTrigger('tareaDescargaDiaria').timeBased().everyDays(1).atHour(8).nearMinute(0)
      .inTimezone('America/Mexico_City').create();
    ScriptApp.newTrigger('tareaGenerarSemana').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).nearMinute(30)
      .inTimezone('America/Mexico_City').create();
    return instaladas();
  }

  return { instalar: instalar, instaladas: instaladas };
})();

function tareaDescargaDiaria() {
  try {
    Atrasos.descargarHoy({ origen: 'activador' });
  } finally {
    try { Atrasos.anotarPendientes(); } catch (e) { }       // ligas de la semana para el menú de la hoja
  }
}

/** Vacía a propósito: el activador viejo de la bitácora del Sheet se borra al «Reinstalar»; mientras, no falla. */
function alEditarEvaluador() {}

function tareaGenerarSemana() {
  var hace7 = new Date(Date.now() - 7 * 86400000);
  Atrasos.generarSemana(Utilities.formatDate(hace7, 'America/Mexico_City', 'yyyy-MM-dd'), 'activador');
}
