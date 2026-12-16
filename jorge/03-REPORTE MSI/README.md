# 03 · Reporte de MSI en sistema

Macro de Excel que revisa los **meses sin intereses (MSI)** registrados en el inventario de lotes del CRM y prepara la solicitud de corrección para TI.

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) |
| **Archivos** | `ReporteMSI.bas` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se revisaban antes los MSI y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Revisa todos los inventarios (uno por sede) de una vez |
| *Por completar* | Calcula los MSI esperados por superficie y fecha de apartado, y marca los lotes a corregir |
| *Por completar* | Genera el Excel para adjuntar a TI y el texto del ticket |

## Cómo funciona

1. **Generar reporte** (`GenerarReporteMSI`): se eligen uno o varios `Inventario de lotes*.xlsx`.
2. Reglas (constantes al inicio del módulo):
   - Menos de 200 m² → 36 MSI; 200 m² o más → 48 MSI; comerciales → 48 MSI.
   - Los apartados antes del 02-dic-2024 conservan sus MSI.
   - No se revisan los estatus contratados, de Dirección, Jurídico, etc., ni los tipos de venta que no son terrenos (reestructura, reubicación, particulares…).
   - Proyectos con condición especial (`CMVQRO`): solo generan alerta.
3. En la carpeta `salida` junto a la macro guarda:
   - `Reporte MSI <fecha>.xlsx`: hojas RESUMEN, SUBIR TICKET (con columna ALERTA), TODOS y una por archivo.
   - `Solicitud de MSI <fecha>.xlsx` para adjuntar a TI.
   - `Ticket MSI <fecha>.txt` con el texto de la solicitud.

## Instalación

1. Abrir el `.xlsm` → `Alt + F11` → **Archivo → Importar archivo** → `ReporteMSI.bas`.
2. Asignar `GenerarReporteMSI` a un botón.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

CRM Terrenos (`https://maderascrm.gphsis.com`, inventario de lotes) · Mesa de ayuda de TI (ticket).
