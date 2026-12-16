# 02 · Reporte de atrasos del proceso de contratación

Macro de Excel que genera el **reporte de atrasos** del proceso de contratación de terrenos y casas, con plazos y exclusiones editables.

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) |
| **Archivos** | `ModReporteAtrasos.bas` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se armaba antes el reporte y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Une en un solo reporte los archivos de terrenos (varios) y el de casas |
| *Por completar* | Calcula días transcurridos por etapa y marca **ATRASO** o **EN TIEMPO** según la hoja **PLAZOS** |
| *Por completar* | Aplica las reglas de la hoja **EXCLUSIONES** y deja lo excluido en su propia hoja |

## Cómo funciona

1. **Generar reporte** (`GenerarReporte`):
   - Paso 1: se eligen los archivos de **TERRENOS** (`Ctrl + E` para todos).
   - Paso 2: se elige el archivo de **CASAS** (opcional; sin él, el reporte sale solo con terrenos).
2. `EjecutarReporte` lee proyecto, condominio, lote, sede, tipo, gerente, etapa, fecha de avance y días; aplica plazos y exclusiones, y genera el libro del reporte.
3. Al terminar ofrece abrirlo.

Reglas editables en las hojas **PLAZOS** y **EXCLUSIONES** del archivo de la macro.

## Instalación

1. Abrir el `.xlsm` → `Alt + F11` → **Archivo → Importar archivo** → `ModReporteAtrasos.bas`.
2. Crear (o revisar) las hojas **PLAZOS** y **EXCLUSIONES**.
3. Asignar `GenerarReporte` a un botón.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

CRM (exportes del proceso de contratación de terrenos y casas).
