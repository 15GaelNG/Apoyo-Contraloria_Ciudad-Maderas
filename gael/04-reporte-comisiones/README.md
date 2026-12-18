# 04 · Sistema Reporte de Comisiones (validación mensual)

Libro de Excel con macros que arma el **Reporte mensual de Validación de Comisiones**: busca las validaciones del mes en las carpetas de Contraloría, las consolida, las coteja contra la base del CRM y genera el reporte final.

| | |
|---|---|
| **Tecnología** | Excel VBA (`.xlsm`) · Python + pywin32 (constructor) · `.bat` de un clic · favorito Descargas CRM v6 (CRM Terrenos nuevo, desde 18-dic-2026; ver proyecto 03) |
| **Archivos** | `vba/*.bas` (6 módulos) · `scripts/construir.py` · `Abrir Reporte de Comisiones.bat` · `descargas-crm/` |
| **Usuario** | Especialista del Reporte de Comisiones (respaldo: Coordinación) |
| **Manual** | `MU Sistema Reporte de Comisiones.docx` |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

Cada mes el especialista abría una por una las validaciones de comisiones guardadas en las carpetas de red, copiaba sus filas a un concentrado, buscaba el estatus de cada pago en el CRM (que bajaba a mano) y armaba el reporte con formato. Era un trabajo de horas, con riesgo de omitir archivos o copiar mal, y difícil de delegar.

## Antes y después

| Antes | Después |
|---|---|
| Buscar a mano las validaciones del mes en `\\192.168.16.5\contraloria` | **1. Buscar validaciones del mes:** las localiza por fecha y lista SI/NO con observaciones |
| Copiar y pegar cada archivo al concentrado | **2. Consolidar:** arma el CONCENTRADO |
| Bajar el historial del CRM mes por mes y cruzar con BUSCARV | Favorito **Descargas CRM › Base para Reporte de Comisiones** (año actual y los 2 anteriores) + **3. Cotejar con CRM:** llena el estatus y arma PENDIENTES |
| Formato del reporte a mano | **4. Generar reporte:** guarda `1. VALIDACION COMISIONES <MES>.xlsx` en la carpeta local |
| Empezar cada mes desde cero | Botón **Nuevo mes** |

## Cómo funciona

| Módulo | Función |
|---|---|
| `modBuscar.bas` | `BuscarValidaciones`: recorre las carpetas configuradas y detecta las validaciones del mes/año elegidos |
| `modConsolidar.bas` | `Consolidar`: une las validaciones en la hoja CONCENTRADO (incluye casos Salesforce, lote OOAM) |
| `modCotejar.bas` | `Cotejar`: cruza el concentrado con la base del CRM y genera PENDIENTES |
| `modReporte.bas` | `GenerarReporte`: crea el Excel final con formato |
| `modPanel.bas` | `NuevoMes`, `Ayuda` |
| `modUtil.bas` | Utilidades: rutas, estado de pasos, avisos, creación de carpetas, modo prueba |

El proyecto VBA está protegido con contraseña (ver [CREDENCIALES.md](../CREDENCIALES.md)).

Hojas del libro: **INICIO** (panel con botones), **CONFIG** (rutas), **ARCHIVOS**, **CONCENTRADO**, **PENDIENTES**.

El sistema **solo lee** las carpetas de Contraloría; nunca las modifica. El reporte se guarda solo en la carpeta local del especialista.

## Instalación

**Opción A — usar el entregable:** copiar la carpeta *Entrega - Sistema Reporte de Comisiones* (con el `.xlsm` y el `.bat`) a la PC del usuario y abrir con `Abrir Reporte de Comisiones.bat`. Habilitar macros la primera vez.

**Opción B — reconstruir desde el código:**
1. Copiar `vba/` a una carpeta `codigo/` junto a `scripts/construir.py`.
2. En Windows con Excel y Python: `pip install pywin32`.
3. Habilitar en Excel *Confiar en el acceso al modelo de objetos de proyectos de VBA*.
4. Ejecutar `python construir.py <carpeta_destino> 1`. Se crea `Sistema Reporte de Comisiones.xlsm` con hojas, formato, botones y módulos importados.
5. Proteger el proyecto VBA con la contraseña de [CREDENCIALES.md](../CREDENCIALES.md).

Los `.bas` están en ANSI (Windows-1252), como los exporta Excel; el repositorio los convierte a UTF-8 para verlos en GitHub (ver `.gitattributes`).

**Favorito de descargas (vigente):** abrir `descargas-crm/Instalar_Descargas_CRM_Reporte_de_Comisiones.html` (el mismo que va en la carpeta de entrega como *Instalar favorito Descargas CRM*) y arrastrar el botón a la barra de favoritos. Trae el módulo *Base para Reporte de Comisiones*: activos de todos los productos (Terrenos, Upgrade, Casas, Seguros, OOAM y Memorial) + historial de canceladas por pago, un Excel por año. Su código fuente es `descargas-crm/fuente/descargas_crm_reporte_comisiones.js`.

Desde el 18-12-2026 la base se baja con el favorito v6 (`gael/03-descargas-crm`), módulo *Base para Reporte de Comisiones*, del CRM Terrenos nuevo. `Instalar_Descargas_CRM_v5_Reporte.html` es la versión anterior (v5 completa, con Historial activos y Canceladas); se conserva como referencia.

## Historial de cambios

| Fecha | Cambio |
|---|---|
| 30-nov / 01-dic-2026 | Entrega; ajustes por agosto (Salesforce, lote OOAM, GPH) |
| 09-dic-2026 | El panel, la ayuda y el aviso de Cotejar piden la base del **año actual y los 2 anteriores** (`modCotejar.bas`, `modPanel.bas`, `construir.py`); el constructor deja el mes de ejemplo en NOVIEMBRE |

## Configuración

Hoja **CONFIG**: carpetas de validaciones en la red, carpeta de bases del CRM y carpeta local de salida.

## Dependencias y permisos

- Excel de escritorio (Windows) con macros habilitadas.
- Acceso de lectura a `\\192.168.16.5\contraloria` (unidad `Z:\`).
- Usuario del CRM Terrenos con menú **Comisiones** que muestre todos los tipos (Upgrade, Casas, Memorial, OOAM…).
- Para reconstruir: Python 3 + `pywin32`.

## Sistemas

Carpetas de red de Contraloría · CRM Terrenos.
