# 05 · Lotes con más de 160 días en ingresos de contratos de terrenos

Macro de Excel que revisa los lotes que tardaron **más de 160 días** entre el apartado (o la reubicación) y el estatus 9.

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) |
| **Archivos** | `Macro Reporte 160 dias.bas` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se hacía antes la revisión y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| Se quitaba la hora de las fechas con FECHANUMERO | La macro quita la hora a apartado, estatus 9 y reubicación |
| Se elegía a mano la fecha de inicio | Fecha de inicio = reubicación si existe; si no, apartado (sin pisar la fecha original) |
| Filtros manuales | Filtra el mes revisado y el tipo de proceso "Normal", clasifica por rango y marca Postventa y anomalías |
| Correo redactado a mano | Si hay casos, agrega la hoja **Correo** con el borrador para Dirección Comercial |

## Cómo funciona

1. **Generar reporte** (`GenerarReporte160Dias`): se elige el export de Estatus 9 del CRM y el mes a revisar (`AAAA-MM`, por defecto el mes anterior).
2. Calcula **DÍAS TRANSCURRIDOS** = estatus 9 − fecha de inicio (umbral: 160 días).
3. Guarda un libro de evidencia en la carpeta **Revisiones**.

## Instalación

1. Abrir el `.xlsm` → `Alt + F11` → importar `Macro Reporte 160 dias.bas`.
2. Asignar `GenerarReporte160Dias` al botón de la hoja Inicio.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

CRM (export de Estatus 9).
