# Trabajo de Jesús Gael Núñez Gutiérrez

**Puesto:** Especialista de Análisis de Datos · Control Interno (apoyo a Contraloría)

Código y documentación de las automatizaciones que desarrolló Gael. Cada carpeta tiene su `README.md` con la problemática, el antes y después, cómo funciona, la instalación, las dependencias y los sistemas que usa. Guía: [COMO-SUBIR-TU-TRABAJO.md](../COMO-SUBIR-TU-TRABAJO.md).

## Proyectos

| # | Proyecto | Tecnología | Usuario | Estado |
|---|---|---|---|---|
| 01 | [Asignación de dispersiones de comisiones](01-asignacion-dispersiones/) | Google Apps Script (Sheets + Drive) + panel HTML | Especialistas de Dispersiones | ✅ Entregado y probado |
| 02 | [Registro de incidencias resueltas](02-registro-incidencias/) | Google Apps Script (disparador cada minuto, Drive API v3) | Especialistas de Comisiones | ✅ Entregado y probado |
| 03 | [Descargas CRM v6 (historial, base del reporte y bases para controles)](03-descargas-crm/) | JavaScript (favorito / *bookmarklet* de Chrome) | Coordinación y especialistas | ✅ Entregado y probado |
| 04 | [Sistema Reporte de Comisiones](04-reporte-comisiones/) | Excel VBA (.xlsm) + Python (constructor) + `.bat` + módulo de Descargas CRM | Especialista del reporte | ✅ Entregado y probado |
| 05 | [Reporte de Cuentas por pagar](05-reporte-cuentas-por-pagar/) | Google Apps Script + consulta al SAT + Power Query + PowerShell | Especialista de Cuentas por pagar | ✅ Entregado y probado |
| 06 | [Controles de contrataciones y comisiones](06-controles-contrataciones-comisiones/) | PowerShell (asistente Windows Forms) + Python (pandas, openpyxl) + Excel COM | Especialistas de Dispersiones · Dirección | ✅ Entregado y probado |
| 07 | [Captura de tickets de Help Desk](07-help-desk-tickets/) | Google Apps Script + API de Help Desk | Solicitud de Ventas y Postventa | ✅ Entregado y probado |
| 08 | [Reporte de Maderas Rewards](08-reporte-maderas-rewards/) | Excel VBA (.xlsm) + Python (constructor) + `.bat` | Especialista de Rewards | ✅ Entregado y probado |

## CRM nuevo (18-12-2026)

El CRM Terrenos (`crmterrenos.gphsis.com`) y el CRM Casas se migraron en diciembre de 2026. Los proyectos 01, 03, 04, 06 y 08 ya trabajan con las descargas del CRM nuevo: el 01 lee directamente sus exportaciones de Dispersión, y los demás usan el favorito **Descargas CRM v6** (proyecto 03), que entrega las bases con las mismas columnas de antes.
