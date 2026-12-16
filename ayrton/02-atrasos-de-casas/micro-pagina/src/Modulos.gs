/**
 * Los reportes especiales que viven en la micro página. Un reporte nuevo = una entrada aquí, su carpeta src/<id>/ con
 * Logica/Modulo, su api en Web.gs y su vista en html/app.html. Los "proximamente" solo se muestran en el menú.
 */
var MODULOS = [
  { id: 'atrasos-casas', nombre: 'Atrasos de casas', icono: 'timer', estado: 'activo',
    descripcion: 'Detecta los atrasos de Casas Premium por departamento y arma los Excel semanales con los montos.',
    responsable: 'Silvia Ramírez' },
  { id: 'eficiencia', nombre: 'Eficiencia', icono: 'list-checks', estado: 'proximamente',
    descripcion: 'Reporte trimestral de eficiencia de casas y OOAM.' },
  { id: 'dun', nombre: 'DUN', icono: 'file-spreadsheet', estado: 'proximamente',
    descripcion: 'Reporte DUN.' }
];
