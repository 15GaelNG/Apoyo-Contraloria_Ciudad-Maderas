# 13 · Reporte de acuses pendientes (reestructura)

Macro de Excel que genera **"ACUSES PENDIENTES REESTRUCTURA AL &lt;fecha&gt;.xlsx"** a partir del Reporte de ventas del CRM.

| | |
|---|---|
| **Tecnología** | VBA (Excel) |
| **Archivos** | `ModuloAcuses.bas` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se armaba antes el reporte de acuses pendientes.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Se filtran solos los lotes cuyo estatus de contratación está en la hoja `ESTATUS INCLUIDOS` |
| *Por completar* | Calcula días en proceso, rango y si va en tiempo o urgente |
| *Por completar* | Completa estatus y tipo de asesor desde la lista de usuarios del CRM |

## Cómo funciona

Macro **`GenerarReporteAcuses`**:
- Entrada: Reporte de ventas del CRM (**Reportes › Reporte de ventas › Reestructura**) y la Lista de usuarios del CRM.
- Solo entran los lotes cuyo **ESTATUS CONTRATACION** sea exactamente uno de los textos de `ESTATUS INCLUIDOS` (sin importar mayúsculas ni espacios extra).
- **Días en proceso** = fecha de corte − fecha del último estatus. Rangos: −10 / +10 / +30 / +60 días. Menos de 10 = En tiempo; 10 o más = Urgente.
- **Estatus asesor / Tipo de asesor** salen de la Lista de usuarios (columnas ESTATUS y TIPO); si un asesor no está, se usa la hoja `CATALOGO ASESORES`.
- Incluye una hoja `CONCENTRADO`.

## Instalación

1. Abrir el libro de la macro → **Alt+F11** → **Archivo → Importar archivo** → `ModuloAcuses.bas`.
2. Guardar como `.xlsm` con las hojas `ESTATUS INCLUIDOS` y `CATALOGO ASESORES`.

## Dependencias y permisos

- Excel con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

CRM (Reporte de ventas › Reestructura y Lista de usuarios) · Excel.
