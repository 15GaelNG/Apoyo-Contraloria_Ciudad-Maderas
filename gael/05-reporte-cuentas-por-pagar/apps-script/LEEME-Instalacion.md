# Prototipo: menú "Cuentas por pagar" (Apps Script)

**Para:** la copia de prueba `Copia de SEGUIMIENTO DE FACTURAS TERRENOS`
**Versión:** 0.3 · 01-dic-2026 · Jesús Gael Núñez Gutiérrez (Control Interno)

## Qué hace
1. **Importar exportación de CxP**
   - Agrega al Drive las solicitudes de Contraloría que faltan.
   - Completa la fecha de dispersión, el estatus, el número de factura y la fecha de carga de las que ya están.
   - No borra ni cambia nada que ya esté escrito.
   - Pinta de amarillo los valores que no están en el catálogo, para revisarlos.
2. **Cuadre del mes**
   - Cruza el mes del Drive contra CxP, solicitud por solicitud.
   - Da los totales en pesos y en dólares por separado.
   - Lista lo que falta en el Drive, lo que está solo en el Drive y los montos distintos.
3. **Pendientes de comprobación**
   - Lista lo que no tiene estatus, ordenado por días desde la dispersión.
   - Pinta de rojo lo que pasa de 20 días y de amarillo lo que lleva de 11 a 20.
4. **Validar facturas (XML)**
   - El especialista descarga del correo los XML de las facturas a su carpeta de Descargas y los selecciona (no se entra a su correo).
   - La herramienta lee el folio, el UUID, los RFC y el total de cada XML.
   - Consulta en el SAT si está **Vigente** (es el mismo servicio que abre el código QR).
   - Busca la solicitud en el Drive: primero si ya tiene esa factura; si no, por empresa (las 3 primeras letras del RFC receptor) y monto exacto.
   - Con un clic registra **CARGADA**, **NO. FACTURA** (por ejemplo IC - 2966) y **FECHA DE CARGA**, solo en celdas vacías. Si la solicitud tenía el UUID, lo cambia por el folio.
   - Cada validación queda como evidencia en la hoja **VALIDACION_FACTURAS**.
5. **Datos para el reporte mensual**
   - Descarga el archivo DATOS_REPORTE_CPP_AAAA-MM.csv del mes elegido.
   - El Excel *REPORTE TOTAL DE PAGOS CPP - AUTOMATICO.xlsx* lo lee con **Datos → Actualizar todo** (ver `Reporte mensual\LEEME - Reporte mensual.md`).
6. **Catálogo de equivalencias**
   - Es una hoja editable que traduce los valores de CxP a los del Drive (PENSIÓN → PENSION, MTTO → MANTENIMIENTO, etc.).

## Instalación (5 minutos, una sola vez)
1. Abre la copia del Sheet y entra a **Extensiones → Apps Script**.
2. Borra el contenido de `Código.gs` y pega el de **Codigo.gs**.
3. Con **+ → Secuencia de comandos**, crea `Nucleo` y pega el de **Nucleo.gs**.
4. Con **+ → HTML**, crea `Importador` y pega **Importador.html**. Después crea `Cuadre` y pega **Cuadre.html**.
5. Con **+ → Secuencia de comandos**, crea `Facturas` y pega **Facturas.gs**. Con **+ → HTML**, crea `VentanaFacturas` y pega **VentanaFacturas.html** (Apps Script no permite dos archivos con el mismo nombre, por eso la ventana se llama distinto). Igual con `Reporte` (Reporte.gs) y `VentanaReporte` (VentanaReporte.html).
6. Guarda (Ctrl + S) y regresa al Sheet. Recarga la página.
7. Aparece el menú **Cuentas por pagar**. La primera vez, Google pide autorizar el script con tu cuenta de trabajo: da clic en *Continuar* y luego en *Permitir*. El validador de facturas pide un permiso más (*conectarse a un servicio externo*), que es para consultar al SAT.

## Uso mensual
1. En el CxP nuevo (https://cuentas-por-pagar-app-634286126485.us-central1.run.app) ve a **Historial → Solicitudes → Proveedor**.
   - En *Tipo de fecha* elige **Fecha factura**, pon del día 1 al último del mes y da clic en **Buscar**.
   - Da clic en **Exportar Excel** y se descarga un archivo .xlsx. (El .csv del sistema anterior también funciona.)
2. En el Sheet entra a **Cuentas por pagar → 1. Importar exportación de CxP**.
   - Selecciona el archivo, revisa el resumen y da clic en **Aplicar al Drive**.
3. Entra a **Cuentas por pagar → 2. Cuadre del mes**, elige el mes y revisa la hoja CUADRE.
4. Cuando quieras, entra a **3. Pendientes de comprobación** para dar seguimiento a Internomex.
5. Cuando lleguen facturas por correo: descarga los XML, entra a **4. Validar facturas (XML)**, selecciónalos y revisa la tabla. Las verdes están vigentes en el SAT y coinciden con una solicitud. Después de cargarlas en CxP, da clic en **Registrar en el Drive**.

## Reglas de estatus que aplica (tomadas del histórico 2026; Víctor confirmó la de efectivo, pensiones e IAS)
| Caso | ESTATUS | NO. FACTURA | FECHA DE CARGA |
|---|---|---|---|
| Proveedor Rosutel (movimiento entre cuentas) | N/A | NO TENDRA FACTURA | N/A |
| Dólares / Wood City (forma de pago MAN) | CARGADA | INVOICE | fecha de captura en CxP |
| Efectivo, pensiones e IAS | N/A | NO TENDRA FACTURA | N/A |
| CxP ya tiene folio (Internomex) | CARGADA | IC - folio | día de la importación |
| CxP ya tiene folio (Sindicato y otros) | CARGADA | folio | día de la importación |
| CxP solo tiene UUID (Maderas Rewards) | CARGADA | UUID | día de la importación |
| Sin factura todavía | (vacío) | (vacío) | (vacío) |

## Prueba con noviembre 2026 (exportación de CxP del 01-dic-2026)
- Se borró noviembre de una copia del Drive y se volvió a generar desde CxP.
- De 124 solicitudes, coincidieron:
  - 124 de 124 en mes, solicitud, proyecto, proveedor, empresa, capturista, cantidad, moneda, forma de pago y fecha de dispersión;
  - 123 en la fecha de solicitud;
  - 122 en el tipo y en el servicio;
  - 121 en el concepto;
  - 120 en la fecha de pago.
- Las diferencias son correcciones que el especialista hizo a mano en el Drive: dos solicitudes extemporáneas, dos pensiones y una fecha. Los conceptos que no están en el catálogo quedan en amarillo.
- Al importar sobre el Drive real:
  - se agrega la solicitud 851858 que faltaba;
  - se completan 34 solicitudes que en CxP ya tienen factura o que no llevan factura;
  - los pendientes bajan de 83 a 49.
- Si se importa el mismo archivo dos veces, la segunda vez no cambia nada.


## Prueba del CxP nuevo (Excel del 01-dic-2026, 5,065 filas)
- Trae los mismos datos que el CSV del sistema anterior, con otros nombres de columna, "NA" en las fechas vacías y fechas con hora. La herramienta ya reconoce ambos formatos.
- Resultado sobre la copia: 126 solicitudes de Contraloría leídas, 1 nueva y 34 a completar, igual que con el CSV.

## Prueba del validador de facturas (IC-2965 e IC-2966 del 29-oct-2026)
- IC-2965 (Internomex → IPQ, 112,000.00) corresponde a la solicitud 842902; IC-2966 (Internomex → VME, 2,766,680.05) a la 849354. Las dos ya estaban registradas y la herramienta lo indica.
- Simulando que la 849354 no tuviera factura, la herramienta la encuentra por empresa y monto y la registra con CARGADA, IC - 2966 y la fecha del día. Si se registra dos veces, la segunda no cambia nada.
- Una factura que el SAT marca como Cancelada se pinta en rojo y no se puede registrar.
- Una factura que cubre varias solicitudes (por ejemplo Sindicato) no se registra sola: la herramienta avisa para hacerlo a mano.
