# 01 · Reporte de electrodomésticos y certificado de mantenimiento

Macro de Excel que prepara el concentrado de la **revisión semanal de beneficios** (electrodoméstico y certificado de mantenimiento gratis) a partir del reporte de clientes finalizados del CRM.

| | |
|---|---|
| **Tecnología** | VBA (Excel `.xlsm`) + scripts de apoyo en PowerShell y Python |
| **Archivos** | `Codigo/modPreparar.bas` (macro, UTF-8), `Codigo/1 modPreparar para importar en Excel.bas` (la misma macro, lista para importar), `Codigo/LEEME.txt` |
| **Usuario** | *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | ✅ En uso · arreglo del respaldo (error `SaveCopyAs`) del 11-dic-2026 |

## Problemática

*Por completar:* cómo se armaba antes la revisión semanal y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Cruza el reporte de clientes finalizados, mueve lotes de **EN PROCESO**, agrega los nuevos y marca **PENDIENTE** |
| *Por completar* | Sugiere certificado y electrodoméstico leyendo la hoja **AUT**; lo que no entiende queda como **REVISAR** (nunca adivina un beneficio) |
| *Por completar* | Carga AH y AI solas en los casos claros sin pisar capturas manuales |

## Cómo funciona

1. **Preparar revisión** (`PrepararRevision`): pide el reporte de clientes finalizados descargado del CRM, guarda un respaldo y arma la lista de revisión en la hoja **PREPARAR**.
2. Las sugerencias se recalculan al capturar datos (`CambioEnHoja`, `RecalcularSugerencias`). Los datos tomados del CRM (apartado, enganche) llevan una nota para confirmarlos con el recibo.
3. **Generar archivos para correo** (`GenerarArchivosCorreo`).
4. La macro **nunca guarda el archivo**: eso queda en manos de la responsable.

Hojas que usa: `FINALIZADOS`, `EN PROCESO`, `PREPARAR`, `AUT`, `AUTO_CONTROL`.

### Respaldo
Antes de cambiar algo guarda una copia en `Respaldos\` junto al archivo. Si la ruta pasa de 218 caracteres (límite de Excel) o el archivo está en OneDrive o Drive, prueba un nombre corto y después `Documentos\Respaldos macro electrodomesticos`. Si nada funciona, pregunta si continuar sin respaldo.

### Scripts de apoyo (carpeta `Codigo/`)
| Archivo | Para qué |
|---|---|
| `aplicar_arreglo.ps1` | Reemplaza la macro en un `.xlsm` solo si tiene una versión conocida (`modPreparar_antes_respaldo.bas` o `modPreparar_antes_crm.bas`) y antes respalda el archivo |
| `prueba_respaldo.ps1` | Prueba del respaldo en una carpeta normal y en una de ruta larga |
| `patch_respaldo.py` | Script que generó el cambio sobre la versión anterior (referencia) |
| `2 Solo las funciones del respaldo.txt` | Solo las funciones que cambiaron, para leerlas rápido |

## Instalación

1. Abrir el `.xlsm` → `Alt + F11`.
2. Clic derecho en `modPreparar` → **Quitar modPreparar** (No exportar).
3. **Archivo → Importar archivo** → `Codigo/1 modPreparar para importar en Excel.bas` → Guardar.

## Dependencias y permisos

- Excel de escritorio con macros habilitadas.
- Permiso de escritura en la carpeta del archivo (o en Documentos) para los respaldos.
- Sin contraseñas ni tokens.

## Sistemas

CRM (reporte de clientes finalizados).
