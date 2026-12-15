# 01 · Asignador de dispersiones de comisiones

Herramienta en Google Sheets que arma, con un clic, la **asignación diaria de dispersiones de comisiones** (qué lotes le tocan a cada especialista) a partir de las bases que se descargan del CRM.

| | |
|---|---|
| **Tecnología** | Google Apps Script (V8) + panel lateral HTML |
| **Archivos** | `apps-script/Codigo.gs`, `apps-script/Panel.html`, `apps-script/appsscript.json` |
| **Usuarios** | Especialistas de Dispersiones de Comisiones (Contraloría) |
| **Manual** | `MU - Asignador de Dispersiones Ver 1.0.docx` (carpeta de entregables) |
| **Versión** | 1.2 (15-dic-2026): bases del CRM Terrenos nuevo + huella de montos (hoja HUELLAS) |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

Cada día el especialista descargaba del CRM Terrenos las bases de comisiones (panel normal 8 % y panel nuevo 7 %, terrenos y casas), las revisaba fila por fila y las repartía a mano entre el equipo en el archivo mensual **ASIGNACION DE DISPERSIONES**. Para no asignar dos veces un lote, revisaba las hojas de días anteriores y el archivo de **SEGUIMIENTO DE INCIDENCIAS COMISIONES**. Era lento, dependía de la memoria de quien lo hacía y se repetían o se escapaban lotes.

## Antes y después

| Antes | Después |
|---|---|
| Revisión manual fila por fila de cada base del CRM | El script reconoce cada base por sus columnas (no por el nombre del archivo) y aplica las reglas |
| Se buscaba a ojo si el lote ya se había asignado otro día | Revisa automáticamente las últimas N hojas del mes (`DIAS_HACIA_ATRAS`) |
| Un lote ya asignado quedaba excluido aunque después tuviera un pago nuevo o se contratara | **Huella de montos** (hoja oculta HUELLAS): si el lote tuvo movimiento desde su asignación se vuelve a asignar con la nota *Movimiento nuevo*; si no, se excluye |
| Las incidencias abiertas se consultaban en otro archivo | Cruza el archivo de incidencias y marca/excluye los lotes con incidencia |
| Reglas de exclusión en la cabeza del especialista | Reglas editables en la hoja **CONFIG** (tipos de venta, planes y detalles excluidos, Closer, Maderas Rewards) |
| Reparto manual entre el equipo | Reparto equitativo entre el personal activo de la hoja **PERSONAL** |
| Se copiaba el resultado al .xlsx del mes | Escribe la hoja del día en el archivo .xlsx **conservando el mismo enlace**, con respaldo en el historial de versiones |

## Cómo funciona

1. El especialista sube las bases del día a la carpeta de bases (el script crea una subcarpeta por día, p. ej. `20-NOV`).
2. Abre el menú **Asignación → Abrir panel de asignación**.
3. El panel muestra el estado del día y genera la asignación:
   - Clasifica cada base por sus columnas: `terrenosNormal` (esquema histórico 8 %), `terrenosNuevo` (esquema vigente 7 %), `casasNormal`, `casasNuevo`.
   - **CRM Terrenos nuevo** (`crmterrenos.gphsis.com` › Contraloría › Comisiones › Dispersión): reconoce las dos descargas con el mismo formato — `dispersion-anterior` (esquema histórico, 8 %) y `dispersion-motor` (esquema vigente, 7 %). Si el nombre del archivo no lo dice, decide por los planes ("· motor") o por el % de comisión. Separa el lote de origen en reubicaciones (`LOTE (ORIGEN)`), traduce PRIMERA/REDISPERSION y muestra la contratación en proceso como "Paso N". Las bases del CRM anterior siguen funcionando.
   - Aplica reglas: tipos de venta permitidos, planes excluidos (reestructura, reubicación, marketing…), detalles excluidos (Maderas Flex), Closer en primera dispersión, marcas de Maderas Rewards.
   - Excluye lo que tiene incidencia y aplica la regla **ya asignado con huella** (`reglaYaAsignado_`):
     - huella igual a la del día en que se asignó → *Ya asignado el X*;
     - huella distinta → se reasigna con la nota *Movimiento nuevo desde la asignación del X*;
     - cambió pero ya no hay disponible (aplicado ≤ comisión empresa) → *Ya asignado el X (con movimiento, sin disponible)*;
     - sin huella guardada de ese día → *Ya asignado el X (sin montos guardados para comparar)*.
   - Huella del CRM anterior: APLICADO DETECTADO, IMPORTE COMISIÓN EMPRESA, IMPORTE COMISIÓN PAGADA, A DISPERSAR HOY y bandera de contratación. Huella del CRM nuevo (prefijo `CRM2`): APLICADO NEODATA y bandera de contratación (no usa PAGADO/PENDIENTE porque cambian con la dispersión misma). Huellas de formatos distintos no se comparan.
   - La hoja oculta **HUELLAS** (HOJA, TIPO, ID LOTE, HUELLA, FECHA REGISTRO) guarda la huella de cada lote asignado; conserva 45 días. EXCLUIDOS incluye la columna **DISPONIBLE** (aplicado − comisión empresa).
   - Reparte entre el personal y llena las hojas **ASIGNACION DEL DIA**, **EXCLUIDOS** (con el motivo), **RESUMEN** y **BITACORA**.
4. **Pasar a hoja del día:** escribe la asignación en el archivo mensual de asignaciones (modos *revisar*, *agregar* o *reemplazar*). Si alguien modificó el archivo mientras tanto, cancela sin guardar.

Opciones de mantenimiento del menú: organizar carpetas (año / mes), limpiar bases de días anteriores y **transferir la propiedad** de todo a la Coordinación de Contraloría.

La lógica de reglas (primera parte de `Codigo.gs`) no toca Drive: recibe tablas y regresa resultados, así se puede probar fuera de Apps Script.

## Instalación

1. Crear (o abrir) la hoja de Google Sheets de la herramienta → **Extensiones → Apps Script**.
2. Copiar `Codigo.gs` y crear un archivo HTML llamado exactamente `Panel` con el contenido de `Panel.html`.
3. **Servicios → Drive API (v3)**: activarlo (se usa para convertir y reemplazar el .xlsx conservando el enlace).
4. Guardar, recargar la hoja y ejecutar **Asignación → Configurar herramienta (administrador)**. Se crean las hojas CONFIG, PERSONAL, etc.
5. En **CONFIG** revisar los IDs/enlaces de la carpeta de bases, la carpeta de Asignaciones y el archivo de incidencias.
6. En **PERSONAL** capturar a los especialistas activos.

## Configuración (hoja CONFIG)

| Parámetro | Para qué |
|---|---|
| `ID_CARPETA_DESCARGAS` | Carpeta donde se suben las bases del CRM |
| `IDS_ARCHIVOS_ASIGNACIONES` | Carpeta "Asignaciones" (año/mes) o enlaces de los archivos del mes |
| `ID_ARCHIVO_INCIDENCIAS` | Archivo SEGUIMIENTO DE INCIDENCIAS COMISIONES |
| `DIAS_HACIA_ATRAS` | Hojas previas que se revisan para no repetir |
| `DIAS_CONSERVAR_BASES` | Días que se conservan las carpetas de bases |
| `TIPOS_VENTA_PERMITIDOS`, `PLANES_EXCLUIDOS`, `DETALLES_EXCLUIDOS` | Reglas de negocio |
| `CLOSER_SE_ASIGNA`, `PATRONES_MADERAS_REWARDS` | Casos especiales |

## Historial de cambios

| Versión | Fecha | Cambio |
|---|---|---|
| 1.0 | nov-2026 | Entrega inicial |
| 1.1 | 09-dic-2026 | Regla *Movimiento nuevo*: huella de montos por lote, hoja HUELLAS, filtro *sin disponible*, columna DISPONIBLE en EXCLUIDOS |
| 1.2 | 15-dic-2026 | Lectura de las descargas del **CRM Terrenos nuevo** (`dispersion-anterior` / `dispersion-motor`) y huella `CRM2` basada en APLICADO NEODATA |

## Dependencias y permisos

- Cuenta de Google con acceso a las carpetas de Asignaciones e Incidencias.
- Servicio avanzado **Drive API v3**.
- Sin contraseñas ni tokens (ver [SEGURIDAD.md](../SEGURIDAD.md)).

## Sistemas

CRM Terrenos — nuevo `https://crmterrenos.gphsis.com` y anterior `https://maderascrm.gphsis.com` (origen de las bases) · Google Drive / Sheets (archivos de asignaciones e incidencias).
