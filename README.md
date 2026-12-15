# Automatizaciones · Contraloría (Comisiones) — Ciudad Maderas

Repositorio con el código fuente de las automatizaciones que Control Interno desarrolló e implementó para el área de **Comisiones del departamento de Contraloría** de Ciudad Maderas.

**Equipo:** Control Interno · Análisis de Datos
**Área usuaria:** Contraloría · Comisiones (Coordinación: Zaira Flores Alegría)

El repositorio está dividido en tres secciones, una por integrante del equipo:

| Sección | Responsable | Contenido |
|---|---|---|
| [`gael/`](gael/) | Jesús Gael Núñez Gutiérrez · Especialista de Análisis de Datos | Proyectos 01 a 08 (índice abajo) |
| [`jorge/`](jorge/) | Jorge Luis Alejandro García · Auxiliar de Análisis de Datos | Automatizaciones y documentación de Jorge |
| [`ayrton/`](ayrton/) | Ayrton Sepúlveda Chowel · Auxiliar de Análisis de Datos | Automatizaciones y documentación de Ayrton |

Jorge y Ayrton suben directamente su propio trabajo a su carpeta siguiendo [COMO-SUBIR-TU-TRABAJO.md](COMO-SUBIR-TU-TRABAJO.md).

**Periodo:** noviembre – diciembre 2026

---

## Problemática general

Los especialistas de Contraloría del área de Comisiones hacían a mano sus reportes, registros y controles: copiaban información entre sistemas (CRM, Cuentas por pagar, Help Desk) y archivos de Excel o Google Sheets, cuadraban cifras a ojo y repetían cada mes los mismos pasos. Eso provocaba:

- **Retrabajo:** la misma información se captura dos o más veces.
- **Pérdida de tiempo:** horas al mes en descargas, copiado y formato.
- **Pérdida o inconsistencia de datos:** filas que se borran, rangos que no se actualizan, errores de captura.
- **Dependencia de una persona:** el proceso solo lo sabe hacer quien lo lleva.

Cada carpeta de este repositorio corresponde a una automatización que ataca uno de esos procesos. Todas están pensadas para **usuarios no técnicos**: se usan desde un menú, un panel, un favorito del navegador o un archivo `.bat` de un clic.

## Índice de proyectos de Gael (`gael/`)

| # | Proyecto | Tecnología | Usuario | Estado |
|---|---|---|---|---|
| 01 | [Asignación de dispersiones de comisiones](gael/01-asignacion-dispersiones/) | Google Apps Script (Sheets + Drive) + panel HTML | Especialistas de Dispersiones | ✅ Entregado y probado |
| 02 | [Registro de incidencias resueltas](gael/02-registro-incidencias/) | Google Apps Script (disparador cada minuto, Drive API v3) | Especialistas de Comisiones | ✅ Entregado y probado |
| 03 | [Descargas CRM (historial y canceladas de comisiones)](gael/03-descargas-crm/) | JavaScript (favorito / *bookmarklet* de Chrome) | Coordinación y especialistas | ✅ Entregado y probado |
| 04 | [Sistema Reporte de Comisiones](gael/04-reporte-comisiones/) | Excel VBA (.xlsm) + Python (constructor) + `.bat` + módulo de Descargas CRM | Especialista del reporte | ✅ Entregado y probado |
| 05 | [Reporte de Cuentas por pagar](gael/05-reporte-cuentas-por-pagar/) | Google Apps Script + consulta al SAT + Power Query + PowerShell | Especialista de Cuentas por pagar | ✅ Entregado y probado |
| 06 | [Controles de contrataciones y comisiones](gael/06-controles-contrataciones-comisiones/) | PowerShell (asistente Windows Forms) + Python (pandas, openpyxl) + Excel COM | Especialistas de Dispersiones · Dirección | ✅ Entregado y probado |
| 07 | [Captura de tickets de Help Desk](gael/07-help-desk-tickets/) | Google Apps Script + API de Help Desk | Solicitud de Ventas y Postventa | ✅ Entregado y probado |
| 08 | [Reporte de Maderas Rewards](gael/08-reporte-maderas-rewards/) | Excel VBA (.xlsm) + Python (constructor) + `.bat` | Especialista de Rewards | ✅ Entregado y probado |

## Sistemas con los que interactúan

| Sistema | URL / ruta | Lo usan |
|---|---|---|
| CRM Terrenos (Internomex) | `https://maderascrm.gphsis.com` (nuevo: `https://crmterrenos.gphsis.com`) | 01 (ya lee el CRM nuevo), 03, 04, 06 |
| CRM Casas | `https://casasmaderascrm.gphsis.com` | 06 (insumos) |
| Neodata | `https://bi-maderas.gphsis.com/reps` | Consulta |
| Cuentas por pagar | `https://cuentas.gphsis.com` (nuevo sistema desde dic-2026, ver proyecto 05) | 05 |
| Help Desk | `https://helpdesk-maderas.gphsis.com` (API: `helpdesk-backend.gphsis.com`) | 07 |
| SAT · Verificación de CFDI | Servicio público de consulta de CFDI | 05 |
| Carpetas de red de Contraloría | `\\192.168.16.5\contraloria` (unidad `Z:\`) | 04, 06 |
| Google Drive / Sheets | Archivos compartidos del área | 01, 02, 05, 07 |

## Estructura del repositorio

```
.
├── gael/
│   ├── 01-asignacion-dispersiones/      Apps Script + panel lateral
│   ├── 02-registro-incidencias/         Apps Script con disparador
│   ├── 03-descargas-crm/                Favorito de Chrome (instalador HTML + código fuente)
│   ├── 04-reporte-comisiones/           Módulos VBA, constructor Python y .bat
│   ├── 05-reporte-cuentas-por-pagar/    Apps Script, Power Query y scripts del reporte mensual
│   ├── 06-controles-contrataciones-comisiones/
│   │   ├── controles-por-desarrollo/    Asistente (PowerShell) + motor Python
│   │   └── master-general/              Programa para Dirección
│   ├── 07-help-desk-tickets/            Apps Script (API común + Ventas + Postventa) y documentación
│   └── 08-reporte-maderas-rewards/      Módulos VBA, constructor y prueba en Python, .bat
├── jorge/                               Trabajo de Jorge
├── ayrton/                              Trabajo de Ayrton
├── COMO-SUBIR-TU-TRABAJO.md         Guía para que cada integrante suba su información
├── SEGURIDAD.md                     Tokens y datos: qué NO se sube y dónde se configuran
├── CREDENCIALES.md                  Contraseñas de las herramientas (confidencial)
└── README.md
```

Cada proyecto tiene su propio `README.md` con: problemática, antes y después, cómo funciona, instalación, dependencias, configuración y sistemas que usa.

## Seguridad y datos

Este repositorio **no contiene** tokens, bases de datos, reportes ni datos de clientes. Las contraseñas de las herramientas (p. ej. la del proyecto VBA del Reporte de Comisiones) están documentadas en [CREDENCIALES.md](CREDENCIALES.md). Las credenciales se guardan siempre fuera del código (Propiedades del script de Google, sesión del navegador del usuario o permisos de carpeta). Lee [SEGURIDAD.md](SEGURIDAD.md) para saber dónde se configura cada una.

## Documentación para usuarios

Los **manuales de usuario** (Word/PDF con capturas) se entregan a la Coordinación y se guardan en la carpeta de entregables de cada proyecto:
`D:\...\17. Contraloria\Automatizaciones - Entregables\<proyecto>\`. No se suben aquí porque incluyen capturas con datos reales.

## Convenciones

- Código y comentarios en español, pensado para que otra persona lo pueda mantener.
- Las herramientas **solo leen** los sistemas origen (CRM, Help Desk, carpetas de red) y escriben únicamente en sus propios archivos de salida.
- Versiones anteriores, pruebas y análisis de datos se conservan en la PC del autor; aquí se sube solo la versión vigente de cada entregable.
