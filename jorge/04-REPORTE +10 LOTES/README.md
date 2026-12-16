# 04 · Reporte de clientes con más de 10 lotes

Macro de Excel que identifica a los **clientes con más de 10 lotes** a partir de los inventarios del CRM (manual CTR-MP04-SP01-MC015).

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) |
| **Archivos** | `modSencillo.bas` (proceso), `modSetup.bas` (arma la hoja de inicio) |
| **Usuario** | *Por completar* |
| **Manual** | CTR-MP04-SP01-MC015 |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cuánto tardaba el proceso manual y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| Se unían los inventarios y se quitaban los repetidos a mano | Une los inventarios y quita los lotes repetidos por **ID LOTE** |
| Se limpiaban los nombres a mano | Limpia acentos, puntos y espacios del nombre del cliente |
| Los copropietarios quedaban en una sola celda | Cada copropietario queda en su propio renglón |
| Tablas dinámicas manuales | Tabla dinámica general y otra sin estatus 15 |

## Cómo funciona

1. **Generar reporte** (`GenerarReporte`): se eligen los inventarios del CRM (varios con `Ctrl + clic`, todos con `Ctrl + E`).
2. Opcional: **Elegir / Quitar / Completar Neodata** para agregar la información de Neodata.
3. Resultado en un archivo nuevo con la hoja **Clientes +10** (GENERAL, EN PROCESO, NEODATA y ESTATUS).

`modSetup.ConstruirLibro` crea la hoja **Inicio** con los botones y los pasos.

## Instalación

1. Abrir el `.xlsm` → `Alt + F11` → importar `modSencillo.bas` y `modSetup.bas`.
2. Ejecutar `ConstruirLibro` una vez para crear la hoja de inicio.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Sin contraseñas ni tokens.

## Sistemas

CRM (inventario de lotes) · Neodata.
