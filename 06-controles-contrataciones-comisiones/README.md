# 06 · Controles de contrataciones y comisiones

Herramienta de escritorio que arma el **master de controles por desarrollo** y el **reporte mensual de contratados y comisiones** que hoy los especialistas de Dispersiones construyen a mano cruzando su control en Excel, las validaciones de las carpetas de red y las descargas del CRM.

Contiene dos entregables:

| Carpeta | Para quién | Estado |
|---|---|---|
| [`controles-por-desarrollo/`](controles-por-desarrollo/) | Especialistas de Dispersiones (reporte mensual por desarrollo) | 🟡 v2 (descargas nativas del CRM) en prueba |
| [`master-general/`](master-general/) | Dirección de Contraloría: un control general para todos los desarrollos (4 etapas, contratados por firma del cliente) | 🔵 En desarrollo |

| | |
|---|---|
| **Tecnología** | PowerShell + Windows Forms (asistente paso a paso) · Python 3 (pandas, openpyxl) · Excel COM (tablas dinámicas y formato) · `.bat` de un clic |
| **Manuales** | `Manual de Usuario - Master de Comisiones` (borrador), guías de sesión y del proceso mensual (carpeta de entregables) |

## Problemática

Cada especialista lleva un control propio por desarrollo (`.xlsb` muy pesado) con organización distinta. Cada mes, para el reporte de contratados y comisiones, cruza a mano el control contra las validaciones de Terrenos, Upgrade y Casas Premium de las carpetas de red y contra varias descargas del CRM. Es un proceso largo, difícil de auditar y que no se puede comparar entre desarrollos.

## Antes y después

| Antes | Después |
|---|---|
| Copiar insumos del servidor a mano | **Paso 1:** el asistente copia controles y validaciones del año desde `\\192.168.16.5\contraloria` |
| Bajar y pegar reportes del CRM | **Paso 3:** se cargan las 4 descargas nativas del CRM (Lotes contratados, Comisiones Activas, Liquidadas y Canceladas); se reconocen por sus columnas, no por el nombre |
| Cruce manual control vs. CRM vs. validaciones | **Master por desarrollo:** une todo por lote/ID único y clasifica (cuadra, diferencia, cuadra sin la parte de empresa…) |
| Reporte mensual armado a mano | **Reporte mensual** con BASE CONTRATADOS (29 columnas del sistema), tablas dinámicas y formato |
| Sin forma de verificar | **Comparación contra el reporte entregado** del mes |
| Cada quien con su orden | Mismo formato para cualquier desarrollo; se dan de alta en `DESARROLLOS.csv` desde el panel |

## Cómo funciona (`controles-por-desarrollo/`)

```
INICIAR ASISTENTE.bat ──► codigo/asistente.ps1   (ventana paso a paso, colores Ciudad Maderas)
                              │
                              ├─ copiar_insumos.ps1        copia del servidor (solo lectura)
                              ├─ crm_exportes.py           importa las 4 descargas del CRM
                              ├─ motor.ps1 ─► master_desarrollo.py / escribir_master_desarrollo.py
                              │              reporte_desarrollo.py / formato_reporte_mensual.ps1
                              │              crear_tablas_dinamicas.ps1
                              └─ comparacion_entregado.ps1 ─► leer_reporte_entregado.py
```

| Módulo | Función |
|---|---|
| `rutas.py` | Rutas relativas a la carpeta de la herramienta y catálogo de desarrollos |
| `control_columnas.py` | Reconoce las columnas de cada control (nomenclaturas distintas, p. ej. "LOTE NUEVO INVENTARIO 2025") |
| `lector_validaciones.py` | Lee las validaciones de Terrenos, Upgrade y Casas Premium |
| `preparar_insumos.py` | Normaliza insumos y guarda caché (`.pkl`) en `trabajo/` |
| `master_desarrollo.py`, `escribir_master_desarrollo.py` | Arma y escribe el master por desarrollo |
| `master_general.py`, `crear_tablas_master_general.ps1` | Consolidado de varios masters |
| `reporte_desarrollo.py` / `.ps1`, `formato_reporte_mensual.ps1`, `crear_tablas_dinamicas.ps1` | Reporte mensual con formato y tablas dinámicas |
| `revisar_control.py` | Diagnóstico de un control |
| `_avanzado (sin asistente)/*.bat` | Los mismos pasos sin la ventana, para soporte |

Las carpetas `insumos/`, `trabajo/` y `reportes/` solo llevan su `LEEME.txt` en el repositorio; los datos reales se quedan en la PC.

## Instalación

1. Copiar la carpeta `controles-por-desarrollo/` a la PC del especialista.
2. Instalar **Python 3** y las librerías: `pip install -r requirements.txt` (pandas, numpy, openpyxl, pyxlsb).
3. Tener **Excel de escritorio** (se usa por COM para tablas dinámicas y formato).
4. Abrir con doble clic `INICIAR ASISTENTE.bat`. La carpeta de resultados se elige en el paso *Generar* y se recuerda en `%APPDATA%\AsistenteControlesComisiones`.

> El asistente monta una unidad temporal (`subst`) para evitar el límite de rutas largas de Windows y la quita al cerrar.

## Dependencias y permisos

- Windows 10/11, PowerShell 5.1, Python 3.10+, Excel.
- Lectura en `\\192.168.16.5\contraloria`.
- Usuario del CRM Terrenos para las 4 descargas con el botón verde de Excel.
- Sin contraseñas en código.

## `master-general/` (en desarrollo)

Programa aparte para la Dirección: un control general para todos los desarrollos, con contratados por **firma del cliente** y cancelados marcados en el mismo control. Reutiliza `control_columnas.py`, `lector_validaciones.py` y `rutas.py`, y agrega `crm_descargas.py` (importa también *Reportes › Estatus 9* para la fecha de envío del contrato) y `leer_validaciones.py`.

## Sistemas

CRM Terrenos (`maderascrm.gphsis.com`; migración en curso a `crmterrenos.gphsis.com`) · CRM Casas · Carpetas de red de Contraloría.
