# Automatizaciones · Contraloría (Comisiones) — Ciudad Maderas

Repositorio con el código fuente de las automatizaciones que Control Interno desarrolló e implementó para el área de **Comisiones del departamento de Contraloría** de Ciudad Maderas.

**Equipo:** Control Interno · Análisis de Datos
**Área usuaria:** Contraloría · Comisiones (Coordinación: Zaira Flores Alegría)

El repositorio está dividido en tres secciones, una por integrante del equipo:

| Sección | Responsable | Contenido |
|---|---|---|
| [`gael/`](gael/) | Jesús Gael Núñez Gutiérrez · Especialista de Análisis de Datos | Automatizaciones y documentación de Gael (proyectos 01 a 08) |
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

## Sistemas con los que interactúan

| Sistema | URL / ruta | Lo usan |
|---|---|---|
| CRM Terrenos (Internomex) | `https://crmterrenos.gphsis.com` (desde dic-2026; antes `maderascrm.gphsis.com`) | 01, 03 (v6), 04, 06, 08 |
| CRM Casas | `https://crm-casas-app-634286126485.us-central1.run.app` (antes `casasmaderascrm.gphsis.com`) | 06 (insumos) |
| Neodata | `https://bi-maderas.gphsis.com/reps` | Consulta |
| Cuentas por pagar | `https://cuentas-por-pagar-app-634286126485.us-central1.run.app` (antes `cuentas.gphsis.com`) | 05 |
| Help Desk | `https://helpdesk-maderas.gphsis.com` (API: `helpdesk-backend.gphsis.com`) | 07 |
| SAT · Verificación de CFDI | Servicio público de consulta de CFDI | 05 |
| Carpetas de red de Contraloría | `\\192.168.16.5\contraloria` (unidad `Z:\`) | 04, 06 |
| Google Drive / Sheets | Archivos compartidos del área | 01, 02, 05, 07 |

## Estructura del repositorio

```
.
├── gael/                                Trabajo de Gael (índice en gael/README.md)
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
