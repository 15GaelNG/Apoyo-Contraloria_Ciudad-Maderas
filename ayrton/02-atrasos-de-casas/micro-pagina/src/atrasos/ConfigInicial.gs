/**
 * Configuración inicial de Atrasos de casas: copia de `01 Atrasos de casas/generador/config.toml` (30/11/2026).
 * Solo sirve para sembrar las pestañas ATRASOS_* de la hoja de datos (Config.sembrar). Después, lo que manda es la
 * hoja: ahí se editan plazos, tarifas, personas y festivos sin tocar código.
 */
var ATRASOS_CONFIG_INICIAL = {
  // Tiempos por estatus (días hábiles). area = a qué Excel va el atraso; '' = no se reporta (Comercialización).
  tiempos: {
    '1': { nombre: 'Selección de modelos', area: '', dias: 3 },
    '2': { nombre: 'Total de adeudo y propuesta órdenes de compra', area: 'PROYECTOS/ADMON', dias: 2 },
    '3': { nombre: 'Integración de expediente y orden de compra final', area: '', dias: 15 },
    '4': { nombre: 'Revisión de expediente y corrida financiera', area: 'CONTRALORIA', dias: 3 },
    '5': { nombre: 'Generación de contratos', area: 'JURIDICO', dias: 2 },
    '6': { nombre: 'En proceso de firma de cliente', area: '', dias: 10 },
    '7': { nombre: 'Validación de enganche', area: 'ADMINISTRACION', dias: 2 },
    '8': { nombre: 'Validación de contrato', area: 'CONTRALORIA', dias: 1 },
    // 9 no se reporta (01/12/2026): en el histórico Silvia mandó 2 de 28 atrasos de Firma de RL (7 %).
    '9': { nombre: 'Firma de RL', area: '', dias: 1 },
    // 10 no se multa (30/11/2026): solo existe en contratos físicos y Silvia nunca lo cobra.
    '10': { nombre: 'Acuse de recibido', area: '', dias: 1 }
  },
  // Estatus 2 = Administración valida (2 días desde que entra) → Proyectos avanza o rechaza (5; 10 con topográfico = 1).
  // reportar_admon = 0 (01/12/2026): la parte de Administración no se reporta; Silvia mandó 0 de 16 en el histórico.
  // simultaneo = 1 (01/12/2026, manual MC010): solo Proyectos se atrasa, desde la entrada al 2; 0 = en serie.
  estatus2: { dias_admon: 2, dias_proyectos: 5, dias_proyectos_topografico: 10, reportar_admon: 0, simultaneo: 1 },
  // Contrato de inicio de obra (manual MC010): estatus 5 con 3 días y solo la Dirección de Titulación (DA de Jurídico).
  contrato_obra: { dias: 3, puestos: ['DIRECTOR'] },
  // Rechazos/correcciones en el estatus dentro de estos días naturales antes del corte → REVISAR - RECHAZOS.
  rechazos: { ventana_dias: 30 },
  // Multa por día, Casas Premium (AUT DG, desde el 1/ago/2026). ADMINISTRADOR = el "ejecutivo" de Administración.
  tarifas: { DIRECTOR: 100, SUBDIRECTOR: 100, GERENTE: 100, COORDINADOR: 200, EJECUTIVO: 600, ADMINISTRADOR: 600 },
  // Línea de personas por departamento (DIRECTORIO). '@campo' = se toma de la descarga, lote por lote.
  linea: {
    CONTRALORIA: [
      { puesto: 'DIRECTOR', usuario: '<NOMBRE DEL DIRECTOR>' },
      { puesto: 'SUBDIRECTOR', usuario: '<NOMBRE DEL SUBDIRECTOR>' },
      { puesto: 'GERENTE', usuario: '<NOMBRE DEL GERENTE>' },
      { puesto: 'COORDINADOR', usuario: '<NOMBRE DEL COORDINADOR>' },
      { puesto: 'EJECUTIVO', usuario: '@responsableContraloria' }
    ],
    JURIDICO: [
      { puesto: 'DIRECTOR', usuario: '<NOMBRE DEL DIRECTOR>' },
      { puesto: 'EJECUTIVO', usuario: '@responsableJuridico' }
    ],
    ADMINISTRACION: [
      { puesto: 'DIRECTOR', usuario: '<NOMBRE DEL DIRECTOR>' },
      { puesto: 'SUBDIRECTOR', usuario: '<NOMBRE DEL SUBDIRECTOR>' },
      { puesto: 'GERENTE', usuario: '<NOMBRE DEL GERENTE>' },
      { puesto: 'COORDINADOR', usuario: '<NOMBRE DEL COORDINADOR>' },
      { puesto: 'ADMINISTRADOR', usuario: '<NOMBRE DEL ADMINISTRADOR>' }
    ],
    PROYECTOS: [
      { puesto: 'DIRECTOR', usuario: '<NOMBRE DEL DIRECTOR>' },
      { puesto: 'SUBDIRECTOR', usuario: '<NOMBRE DEL SUBDIRECTOR>' },
      { puesto: 'GERENTE', usuario: '<NOMBRE DEL GERENTE>' },
      { puesto: 'COORDINADOR', usuario: '<NOMBRE DEL COORDINADOR>' },
      { puesto: 'EJECUTIVO', usuario: '<NOMBRE DEL EJECUTIVO>' }
    ]
  },
  // Asuetos: vacío a propósito. El CRM los cuenta como hábiles y el Excel debe cuadrar con su conteo (27/11/2026).
  festivos: []
};

if (typeof module !== 'undefined') module.exports = ATRASOS_CONFIG_INICIAL;
