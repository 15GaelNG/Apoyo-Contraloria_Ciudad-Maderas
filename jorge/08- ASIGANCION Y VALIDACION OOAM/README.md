# 08 · Asignación y validación de expedientes OOAM

Herramienta en Google Sheets que **asigna** los expedientes nuevos y **valida** los contratos contra el plan de ventas. Reemplaza a `MACRO.xlsm`.

| | |
|---|---|
| **Tecnología** | Google Apps Script + ventanas HTML (pdf.js, Tesseract y SheetJS en el navegador) |
| **Archivos** | `Codigo.gs` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se asignaban y validaban antes los expedientes con `MACRO.xlsm` y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Sube el export del sistema y agrega los nuevos a **EXPEDIENTES**, con reparto entre el personal |
| *Por completar* | Lee el PDF del contrato y revisa montos, fechas y datos contra el plan de ventas; registra **VALIDADO** o **RECHAZO** con motivo |
| *Por completar* | Busca inconsistencias en EXPEDIENTES y RECHAZOS, y ventas duplicadas |

## Cómo funciona

Menú **OOAM**:
- **Subir export y asignar**: sube el export del sistema (filtros `F.DIGITAL` e `INTEGRACION DE EXPEDIENTE`) y reparte los nuevos.
- **Validar expediente**: sube el PDF del contrato de la fila seleccionada y lo compara con el plan de ventas.
- **Revisar registro**: inconsistencias en EXPEDIENTES y RECHAZOS.
- **Actualizar consulta de tomas** (pendientes o todo el registro).
- **Copiar chips y formato de la fila seleccionada hacia abajo**.
- **Cargar planes de ventas (PDF)**: lee el PDF mensual y lo guarda en **PLANES**.

Los PDF y el export se leen dentro de la ventana (navegador); no se guardan en la hoja. Hojas: `EXPEDIENTES`, `RECHAZOS`, `CONCENTRADO`, `PLANES`.

## Instalación

1. En la hoja de Google: **Extensiones → Apps Script**, borrar el contenido de `Codigo.gs` y pegar este archivo.
2. Guardar y recargar la hoja: aparece el menú **OOAM**.
3. Una sola vez: **OOAM → Agregar columnas de consulta de toma**.

## Dependencias y permisos

- Cuenta de Google con acceso a la hoja.
- Sin contraseñas ni tokens.

## Sistemas

Sistema de contratación (export de expedientes) · planes de ventas (PDF mensual) · Google Sheets.
