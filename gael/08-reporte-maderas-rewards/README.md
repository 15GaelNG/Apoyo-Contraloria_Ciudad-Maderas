# 08 · Sistema Reporte de Maderas Rewards

Libro de Excel con macros que arma la **Validación de Comisiones de Maderas Rewards** (reporte mensual de referidos): carga los pagos del CRM, completa referido y CLABE con el Excel del portal, cruza la solicitud de Cuentas por pagar y las facturas XML de Internomex, y genera el reporte final con control de cuadre.

| | |
|---|---|
| **Tecnología** | Excel VBA (`.xlsm`) · Python + pywin32 (constructor y prueba) · `.bat` de un clic |
| **Archivos** | `vba/*.bas` (7 módulos) · `scripts/construir.py` · `scripts/prueba.py` · `Abrir Reporte Maderas Rewards.bat` |
| **Usuario** | Especialista del reporte de Maderas Rewards (Contraloría · Comisiones) |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

El reporte se armaba a mano dos veces al mes (un corte por quincena): filtrar en el historial del CRM los pagos de *REFERIDO MADERAS REWARDS*, buscar en el portal el referido y la CLABE de cada uno, pegar la solicitud de Cuentas por pagar, revisar una por una las facturas XML de Internomex y cuadrar totales. Tomaba alrededor de **2 horas por corte** y dependía de la memoria del especialista.

## Antes y después

| Antes | Después |
|---|---|
| Filtrar el historial del CRM y copiar los pagos | **1. Cargar pagos del CRM:** agrega al CONCENTRADO los pagos *NUEVA, SIN SOLICITAR* de REFERIDO MADERAS REWARDS |
| Buscar referido y CLABE en el portal uno por uno | **2. Cargar Excel del portal:** llena REFERIDO y CTA CLABE (CLABE como texto); lo que falta queda en amarillo |
| Pegar la solicitud de CxP y cuadrar a ojo | **3. Cargar Cuentas por pagar:** lee la solicitud por encabezado y la relaciona con el corte |
| Revisar cada XML a mano | **4. Leer facturas XML:** pone UUID y PAGADO en el CONCENTRADO |
| Formato y totales a mano | **5. Generar reporte:** guarda `Validacion de Comisiones MADERAS REWARDS <MES>-<AÑO>.xlsx` con TOTALES y "CUADRA" |
| Empezar cada mes desde cero | Botón **Nuevo mes** y tabla de cortes |

## Cómo funciona

| Módulo | Función |
|---|---|
| `modCRM.bas` | `CargarCRM`, fórmulas y formato del CONCENTRADO |
| `modPortal.bas` | `CargarPortal`: cruza el Excel exportado del portal Maderas Rewards |
| `modCxp.bas` | `CargarCxp`: lee la solicitud de Cuentas por pagar y el corte de cada justificación |
| `modFacturas.bas` | `LeerFacturas`, `AsignarFacturas`: lee los CFDI XML de Internomex |
| `modReporte.bas` | `GenerarReporte`: arma el Excel final (TOTALES, CONCENTRADO, MADERAS REWARDS, Cxp) |
| `modPanel.bas` | `NuevoMes`, `Ayuda` |
| `modUtil.bas` | Configuración, fechas compatibles con Excel en español, bitácora, selección de archivos y carpetas |

La herramienta **no entra a los sistemas ni al correo** del especialista: solo lee los archivos que él descarga.

## Instalación

1. Copiar los `.bas` a `<carpeta>\codigo\` (en ANSI / Windows-1252; Git los convierte al hacer checkout, ver `.gitattributes`).
2. En Windows con Excel y Python: `pip install pywin32`.
3. Activar temporalmente en Excel *Confiar en el acceso al modelo de objetos de proyectos de VBA*.
4. `python scripts/construir.py <carpeta>` → crea `Sistema Reporte Maderas Rewards.xlsm`.
5. Opcional: `python scripts/prueba.py` corre la prueba con archivos de ejemplo.
6. Abrir con `Abrir Reporte Maderas Rewards.bat`.

## Dependencias y permisos

- Excel de escritorio (Windows) con macros.
- Descargas del especialista: Historial del CRM, Exportar Excel del portal Maderas Rewards, solicitud de Cuentas por pagar y XML de facturas.
- Carpeta de reportes: `\\192.168.16.5\contraloria\SOLICITUDES\26. VALIDACION DE COMISIONES\ESPECIALISTAS DE COMISIONES\00.-MADERAS REWARDS`.

## Sistemas

CRM Terrenos · Portal Maderas Rewards · Cuentas por pagar · Carpetas de red de Contraloría.
