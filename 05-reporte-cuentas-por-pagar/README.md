# 05 · Reporte de Cuentas por pagar

Menú **Cuentas por pagar** dentro del Google Sheet *SEGUIMIENTO DE FACTURAS TERRENOS* que llena el seguimiento desde la exportación de Cuentas por pagar (CxP), hace el cuadre del mes, lista pendientes, **valida facturas XML contra el SAT** y prepara los datos del **reporte mensual automático** en Excel.

| | |
|---|---|
| **Tecnología** | Google Apps Script (V8) + ventanas HTML · consulta al servicio de verificación de CFDI del SAT · Excel con Power Query (`DatosReporte.m`) · PowerShell (construcción del Excel) |
| **Archivos** | `apps-script/` (código del menú) · `reporte-mensual/` (Power Query, scripts y LEEME) · `docs/` (guía para el especialista) |
| **Usuario** | Especialista de Cuentas por pagar (Contraloría · Comisiones) |
| **Manual** | `Manual de Usuario - Reporte de Cuentas por pagar.docx / .pdf` |
| **Estado** | 🟡 Instalado y probado en la copia; en práctica con el especialista |

## Problemática

Cada solicitud de pago se capturaba **dos veces**: en CxP y a mano en el Drive *SEGUIMIENTO DE FACTURAS TERRENOS*. Después el reporte se cuadraba a mano contra CxP, cada factura de Internomex se revisaba en el SAT leyendo el código QR, y el reporte mensual (16 tablas dinámicas) se armaba copiando filas y ajustando rangos. El total mezclaba pesos y dólares.

## Antes y después

| Antes | Después |
|---|---|
| Captura doble en CxP y en el Drive | **1. Importar exportación de CxP:** agrega lo que falta y completa campos vacíos sin sobrescribir |
| Cuadre a mano | **2. Cuadre del mes:** solicitud por solicitud, pesos y dólares por separado |
| Pendientes buscados a ojo | **3. Pendientes de comprobación:** semáforo por días desde la dispersión |
| Revisar cada factura con el QR | **4. Validar facturas (XML):** lee los XML, consulta el SAT (*Vigente*), busca la solicitud y registra folio y fecha; deja evidencia en VALIDACION_FACTURAS |
| Copiar filas al CONCENTRADO y ajustar 16 tablas dinámicas | **5. Datos para el reporte mensual:** genera `DATOS_REPORTE_CPP_AAAA-MM.csv` y el Excel se actualiza con *Datos → Actualizar todo* |
| Archivo `.xlsm` con macro ajena y sin control | Reporte `.xlsx` sin macros, con hoja CONFIGURACION y control "✔ Cuadra" |

## Estructura

| Archivo | Contenido |
|---|---|
| `apps-script/Codigo.gs` | Menú, ventanas y funciones de entrada |
| `apps-script/Nucleo.gs` | Lectura de CSV/Excel de CxP (anterior y nuevo), catálogo de equivalencias, cuadre y pendientes |
| `apps-script/Facturas.gs` | Lectura de CFDI XML, consulta al SAT y registro en el Drive (`probarConexionSat` para diagnóstico) |
| `apps-script/Reporte.gs` | Exportación de datos del mes para el reporte |
| `apps-script/*.html` | Ventanas: Importador, Cuadre, VentanaFacturas, VentanaReporte |
| `apps-script/LEEME-Instalacion.md` | Guía de instalación y pruebas |
| `reporte-mensual/DatosReporte.m` | Consulta de Power Query que lee el CSV del mes |
| `reporte-mensual/scripts/*.ps1` | Scripts (Excel COM) con los que se construyó el Excel automático a partir del reporte de septiembre |
| `reporte-mensual/LEEME-Reporte-mensual.md` | Uso mensual del reporte |
| `docs/Guia-especialista-...txt` | Guía paso a paso enviada al especialista |

## Instalación

Seguir [`apps-script/LEEME-Instalacion.md`](apps-script/LEEME-Instalacion.md): pegar cada `.gs` y `.html` con el mismo nombre en *Extensiones → Apps Script* del Sheet, guardar, recargar y autorizar (la opción 4 pide además el permiso de servicio externo para consultar al SAT).

## Dependencias y permisos

- Google Sheets con permiso de edición sobre el seguimiento.
- Permiso `script.external_request` (consulta al SAT).
- Excel de escritorio para el reporte mensual (Power Query).
- Sin contraseñas: CxP se usa a través de su exportación, y los XML los selecciona el especialista (la herramienta no entra a su correo).

## Sistemas

Cuentas por pagar (desde dic-2026 hay un sistema nuevo; el importador lee la exportación del anterior en CSV y la del nuevo en Excel) · Google Sheets · SAT (verificación de CFDI) · CRM Terrenos (conciliación Wood City, pendiente).

## Pendiente

- Conciliador Wood City y catálogo usuario CRM ↔ proveedor CxP.
- Prueba completa con el especialista con el siguiente corte y entrega formal a la Coordinación.
