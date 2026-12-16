# 09 · Corridas Casas Upgrade

Herramienta en Google Sheets que **valida el Kardex de Casas Upgrade** y **genera las corridas y órdenes de compra (OC)** sobre copias del simulador.

| | |
|---|---|
| **Tecnología** | Google Apps Script + paneles HTML |
| **Archivos** | `Codigo.gs` (menú y validación), `Reglas.gs`, `Generador.gs`, `Corrida.gs`, `CorridaOrigen.gs`, `Neodata.gs`, `Aditivas.gs`, `Peninsula.gs`, `Panel.html`, `Carga.html` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | En uso · corridas de Península agregadas en dic-2026 |

## Problemática

*Por completar:* cómo se validaba el Kardex y se armaban las corridas antes, y qué problemas causaba (H-030, mejora 6).

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Valida cada registro del Kardex contra el inventario (solo lectura) y escribe el reporte en **Validación** y **Resumen** |
| *Por completar* | Lee los estados de cuenta de Neodata y la corrida del lote origen, y los compara con el Kardex |
| *Por completar* | Copia el simulador, captura los datos y sugiere el plan de MSI; genera la OC de la corrida |

## Cómo funciona

Menú **Upgrade**:
1. **Validar Kardex**: aplica las reglas de `Reglas.gs` (parámetros en la hoja **Config**). Se puede programar diario a las 7:00.
2. **Generar corrida del registro seleccionado**: el panel muestra la validación (niveles 1 y 2), recibe los estados de cuenta de Neodata (nivel 3, se guardan en la carpeta del caso) y pide lo que no está en el Kardex. Copia el simulador y captura datos y plan de MSI.
3. **Generar OC de la corrida seleccionada** (pestaña Generadas).

Módulos sin servicios de Google (se pueden probar fuera de Apps Script): `Reglas.gs`, `Corrida.gs`, `CorridaOrigen.gs`, `Neodata.gs`, `Aditivas.gs`, `Peninsula.gs`. Las plantillas (simulador y machote) nunca se modifican: siempre se trabaja sobre copias.

## Instalación

1. En la hoja de Google: **Extensiones → Apps Script**, crear cada `.gs` y los HTML `Panel` y `Carga` con el mismo nombre.
2. Activar el servicio avanzado **Drive API** (convierte el .xlsx del lote origen y el PDF de aditivas).
3. Revisar los IDs de `Codigo.gs` (`KARDEX_ORIGINAL_ID`) y de `Generador.gs` (plantillas). Son IDs de Drive, no credenciales (ver [SEGURIDAD.md](../../SEGURIDAD.md)).

## Dependencias y permisos

- Cuenta de Google con acceso al Kardex, al inventario y a las plantillas.
- Servicio avanzado Drive API.
- Sin contraseñas ni tokens.

## Sistemas

Kardex Casas Upgrade · inventario de lotes · Neodata (estados de cuenta) · Proyectos (presupuesto de aditivas en PDF) · Google Drive / Sheets.
