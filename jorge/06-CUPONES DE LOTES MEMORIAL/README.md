# 06 · Cupones de lotes memorial

Macro de Excel para la **revisión diaria** del panel de Memorial y el **concentrado semanal** de cupones (corte de jueves a miércoles).

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) |
| **Archivos** | `modMemorial.bas` (proceso), `modUtil.bas` (utilerías de texto, fechas y encabezados) |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se revisaban antes los cupones y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Cruza el panel de Memorial con los reportes de terrenos y casas y clasifica cada cupón: APLICA, NO APLICA, PAUSADO, REVISAR COMPROBANTE o REVISAR |
| *Por completar* | Arma el concentrado semanal y las hojas para Drive (terrenos y casas) |

## Cómo funciona

1. **Revisión diaria** (`BotonRevisionDiaria`): lee el panel, terrenos, casas y Drive, evalúa cada registro y llena **REVISION DIARIA**. **Guardar diaria** la conserva.
2. **Concentrado** (`BotonConcentrado`): corte de jueves a miércoles; llena **CONCENTRADO**, **NO APLICAN**, **PARA DRIVE TERRENOS**, **PARA DRIVE CASAS** y **RESUMEN**. **Guardar concentrado** lo conserva.
3. Configuración en nombres definidos del libro: `cfg_FechaReporte`, `cfg_InicioCorte`, `cfg_FinCorte`, etc.

Los encabezados se reconocen por nombre y sinónimos, sin importar acentos ni mayúsculas (`modUtil`).

## Instalación

1. Abrir el `.xlsm` → `Alt + F11` → importar `modMemorial.bas` y `modUtil.bas`.
2. Revisar los nombres definidos `cfg_…` y asignar los botones.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

Panel de Memorial · CRM (terrenos y casas) · Google Drive (carpetas de terrenos y casas).
