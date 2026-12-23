# 02 · Movimiento automático de incidencias resueltas

Script que mueve solas las incidencias marcadas como **RESUELTA** de las pestañas de abiertas a las de resueltas en el archivo **SEGUIMIENTO DE INCIDENCIAS COMISIONES**, sin cambiar el formato `.xlsx` ni el enlace del archivo.

| | |
|---|---|
| **Tecnología** | Google Apps Script (V8) con disparador de tiempo y Drive API v3 |
| **Archivos** | `apps-script/MoverIncidenciasResueltas.gs`, `apps-script/appsscript.json` |
| **Usuarios** | Especialistas de Comisiones que registran incidencias |
| **Manual** | `Manual de Usuario - Movimiento automático de incidencias resueltas.docx` |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

El archivo de incidencias es un `.xlsx` en Drive que usan varias personas y que debe conservar su enlace. Cuando una incidencia se resolvía, el especialista copiaba la fila a mano a la pestaña de resueltas y la borraba de abiertas. Había filas duplicadas, filas perdidas, columnas desfasadas y retrabajo.

## Antes y después

| Antes | Después |
|---|---|
| Copiar y pegar a mano cada fila resuelta | Solo se elige **SÍ** en la columna RESUELTA; la fila se pinta de verde al instante |
| Riesgo de pegar en columnas equivocadas | Copia columna por columna **por nombre de encabezado** |
| Se podía borrar una fila sin haberla copiado | Verifica que se copió bien antes de borrarla de abiertas |
| Sin respaldo | Respaldo automático como máximo cada hora (`MINUTOS_ENTRE_RESPALDOS`), se conservan `DIAS_RESPALDO` días |
| Fecha de resolución a mano | Llena `FECHA DE RESOLUCION` con la fecha del día si está vacía |

## Cómo funciona

- Pares de pestañas configurados en `CONFIG.PARES`:
  - `INCIDENCIAS DE COMISIONES` → `INCIDENCIAS RESUELTAS` (terrenos)
  - `INCIDENCIAS CASAS` → `RESUELTA CASAS` (casas)
- Un disparador revisa el archivo **cada minuto**. Si cambió y lleva al menos `SEGUNDOS_SIN_EDICION` (15 s) sin que nadie lo toque (si alguien edita, espera hasta `ESPERA_MAXIMA_SEG` dentro de la misma corrida), mueve las filas marcadas.
- Convierte una copia temporal a Google Sheets, hace los cambios, exporta a `.xlsx` y reemplaza el contenido del original (mismo enlace).
- **Protección de encabezados (v1.1, 23-dic-2026):** en Terrenos, si alguien escribe encima de un encabezado, lo restaura con la lista `encabezados` de `CONFIG.PARES` y lo anota en la Bitácora. Si las columnas no coinciden (Terrenos o Casas), no mueve nada y registra el error.
- La fecha de resolución se escribe como número de serie para que no dependa de la zona horaria (antes quedaba un día atrás).
- `repararPendiente_` es un gancho opcional: solo corre si existe un archivo de reparación en el proyecto de Apps Script. No se incluye aquí porque lleva datos de incidencias.
- Antes de guardar vuelve a revisar que nadie editó el archivo mientras corría; si alguien lo editó, no guarda y reintenta después.

## Instalación

1. Crear un proyecto de Apps Script (independiente o ligado a una hoja).
2. Pegar `MoverIncidenciasResueltas.gs`.
3. En **Configuración del proyecto → Mostrar el archivo de manifiesto `appsscript.json`** y reemplazarlo por el de esta carpeta (zona horaria, Drive API v3 y permisos).
4. Ajustar `CONFIG.FILE_ID` con el ID del archivo de incidencias (para pruebas, usar el ID de una **copia**).
5. Ejecutar una vez la función de preparación (columna RESUELTA con lista y formato condicional) y después `instalarDisparador()`.
6. Autorizar los permisos que pide Google.

## Dependencias y permisos

- Servicio avanzado **Drive API v3**.
- Permisos: Drive, Sheets, solicitudes externas (exportar .xlsx) y disparadores.
- El disparador corre con la cuenta de quien lo instala: esa cuenta debe tener permiso de edición sobre el archivo.
- Sin contraseñas ni tokens.

## Sistemas

Google Drive / Sheets (archivo SEGUIMIENTO DE INCIDENCIAS COMISIONES). Lo consume también el proyecto [01](../01-asignacion-dispersiones/).
