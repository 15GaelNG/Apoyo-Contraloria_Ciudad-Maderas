# Reporte mensual automático — REPORTE TOTAL DE PAGOS CPP

**Archivo:** `REPORTE TOTAL DE PAGOS CPP - AUTOMATICO.xlsx` (sin macros)
**Versión:** 1.0 · 01-dic-2026 · Jesús Gael Núñez Gutiérrez (Control Interno)
**Usuario:** Víctor Emmanuel Jasso González (Contraloría · Comisiones)

## Qué cambia
| Antes | Ahora |
|---|---|
| Se copiaban a mano las filas del mes del Drive a la hoja CONCENTRADO | El Drive genera el archivo del mes con un clic (menú Cuentas por pagar → 5) y el Excel lo lee solo |
| Cada mes se ajustaba el rango de las 16 tablas dinámicas (CONCENTRADO!A5:T231) | Las tablas dinámicas leen una tabla que crece sola: ya no se ajustan rangos |
| Cada tarjeta filtraba conceptos a mano (por ejemplo, los nombres de ex-asesores en Transferencias). Un concepto nuevo podía colarse en todas las tarjetas | Cada solicitud tiene un **rubro** según un catálogo editable; lo que no está en el catálogo sale como **"Otros / por clasificar"** con aviso en rojo |
| "Total solicitado" sumaba pesos y dólares (51,969,847.13 en septiembre) | Total en pesos y total en dólares por separado (51,888,226.46 MXN y 81,620.67 USD) |
| El archivo era .xlsm, con una macro que no era del reporte y el aviso de seguridad | Archivo .xlsx, sin macros |
| No había un control de que las tarjetas sumaran el total | Hoja CONFIGURACION con control: totales, archivo usado y "✔ Cuadra" |

El tablero se ve igual que antes: mismas tarjetas, íconos, colores y la segmentación RUBROS / PROYECTOS.

## Uso cada mes (unos 2 minutos)
1. En el Drive **SEGUIMIENTO DE FACTURAS TERRENOS**: menú **Cuentas por pagar → 5. Datos para el reporte mensual…**.
   - Elige el mes y da clic en **Descargar datos**.
   - Se guarda en Descargas el archivo `DATOS_REPORTE_CPP_AAAA-MM.csv`.
   - La ventana muestra las solicitudes y los totales en pesos y en dólares.
2. Abre `REPORTE TOTAL DE PAGOS CPP - AUTOMATICO.xlsx` y da clic en **Datos → Actualizar todo**.
3. En la hoja **CONFIGURACION**, revisa el **Control**:
   - los totales deben ser iguales a los de la ventana del Drive;
   - el resultado debe decir "✔ Cuadra".
4. Si aparece **"Otros / por clasificar"** en el tablero:
   - agrega el concepto nuevo al **Catálogo de rubros** (hoja CONFIGURACION), con su rubro de la lista;
   - vuelve a dar **Actualizar todo**.
5. **Archivo → Guardar como**, con el nombre del mes, en la carpeta de reportes mensuales.

> La primera vez, si el Excel está guardado en la carpeta de red, escribe tu carpeta de Descargas en CONFIGURACION!C10 (por ejemplo `C:\Users\tu_usuario\Downloads`). Si el Excel está en tu computadora, la encuentra solo.

## Rubros (tarjetas)
| Rubro | Qué entra |
|---|---|
| SINDICATO | Proveedor Sindicato (incluye SINDICATO APOYO) |
| REMANENTE | REMANENTE y REMANENTE APOYO |
| FACTURA | FACTURA y FACTURA APOYO |
| RECURSOS ARQ RIGEL | ARQ RIGEL SILVA |
| EFECTIVO | BONO DE RECOMPENSA y PAGO EN EFECTIVO |
| TRANSFERENCIAS | PENSION y pagos a ex-asesores (por nombre, en el catálogo) |
| FACTURA EXTRANJERO | Todo lo que está en dólares (PAGO EN DOLARES) |
| OTROS | IAS e IAS APOYO (solo hubo en enero y febrero) |

## Pruebas (01-dic-2026)
- **Septiembre 2026:** las 16 cifras del tablero salieron **idénticas** al reporte que entregó Víctor.
  - Sindicato 9,464,361.62 (54 pagos), Remanente 31,732,211.45 (72), Factura 3,257,088.73 (12), Arq Rigel 7,384,166.85 (3).
  - Efectivo 14,750.00 (1), Transferencias 35,647.81 (10), Factura extranjero 81,620.67 USD (74).
  - Total: 226 pagos.
- **Noviembre 2026** (datos del Drive al 30-nov):
  - se actualizó con un solo "Actualizar todo";
  - 125 pagos, 32,506,130.73 MXN y 56,882.62 USD;
  - el control dice "Cuadra".
- **Concepto nuevo:** se probó uno inventado. Salió el aviso "Otros / por clasificar: 2,001.89 MXN · 1 pagos" y los totales siguieron cuadrando.
- **Carpeta Descargas:** la encuentra sola cuando el Excel está en el perfil del usuario. Si no, pide escribirla en C10.

## Cómo está armado (para soporte)
- **CONCENTRADO:** tabla `tblConcentrado` conectada a la consulta de Power Query `DatosReporte`.
  - La consulta lee el CSV más reciente de la carpeta de CONFIGURACION!C12.
  - Agrega las columnas RUBRO REPORTE y ARCHIVO DE DATOS.
- **TD DASHBOARD** (oculta): tres tablas dinámicas:
  - TD_RUBROS: monto y pagos por rubro;
  - TD_MONEDA: totales por moneda;
  - TD_SERVICIO: servicio por moneda.
  - Las tres están conectadas a la segmentación RUBROS / PROYECTOS.
- **REPORTE:** las cifras salen de IMPORTARDATOSDINAMICOS sobre TD_RUBROS y TD_MONEDA. Si un rubro no tiene pagos en el mes, muestra 0.
- **CONFIGURACION:** carpeta, control, catálogo `tblRubros` y lista de rubros válidos.
- La consulta tiene activado "Ignorar niveles de privacidad" para poder leer la carpeta escrita en la celda. Todos los datos son locales.
