# Seguridad, credenciales y datos

Aunque el repositorio es **privado**, aquí no se guardan tokens ni datos reales. La única contraseña documentada (la del proyecto VBA del proyecto 04) está en [CREDENCIALES.md](CREDENCIALES.md), a petición del autor. Un repositorio puede compartirse, clonarse o hacerse público por error, y el historial de Git conserva todo lo que alguna vez se subió. Por eso las credenciales viven fuera del código y este documento explica dónde se configuran.

## Dónde vive cada credencial

| Proyecto | Credencial | Dónde se configura | Cómo se renueva |
|---|---|---|---|
| 01 Asignación de dispersiones | Ninguna. Usa la cuenta de Google de quien ejecuta | Permisos de Google al autorizar el script | — |
| 02 Registro de incidencias | Ninguna. Cuenta de Google del dueño del disparador | Permisos de Google (Drive API v3 avanzada) | — |
| 03 Descargas CRM | Sesión del CRM del usuario (cookie del navegador) | Se inicia sesión en el CRM como siempre; el favorito usa esa sesión | Volver a iniciar sesión en el CRM |
| 04 Reporte de Comisiones | Contraseña del proyecto VBA (ver [CREDENCIALES.md](CREDENCIALES.md)); carpetas con permisos de Windows | Excel → `Alt + F11` → Propiedades de VBAProject → Protección | Cambiarla en la misma pestaña |
| 05 Cuentas por pagar | Ninguna en código. La consulta al SAT es pública; los XML los selecciona el especialista | Permisos de Google (servicio externo) | — |
| 06 Controles | Ninguna. Usa permisos de Windows sobre las carpetas de red | Acceso a carpetas de red | — |
| 07 Help Desk | **Token de Help Desk** (`HD_TOKEN`) | Menú **🎫 Help Desk → ⚙️ Administrador → 1. Guardar token**. Se guarda en *Propiedades del script* (`PropertiesService`), nunca en una celda | F12 en Help Desk → Consola → `localStorage.getItem("token")` → volver a "Guardar token" |

### Recomendaciones

- **Help Desk:** el token es el de la sesión de un usuario y ve todo lo que ese usuario ve. Lo ideal es pedir a TI un usuario o token de servicio solo para Contraloría. Solo el administrador debe tener permiso de edición del proyecto de Apps Script, porque desde ahí se pueden leer las Propiedades del script.
- **Nunca** pegues un token en el código, en una celda o en un commit. Si pasa por error: revoca el token (cierra sesión en Help Desk), genera uno nuevo y avisa para limpiar el historial.

## Datos que NO se suben

El archivo `.gitignore` excluye:

- Libros de Excel y bases (`*.xlsx`, `*.xlsm`, `*.xlsb`, `*.csv`), descargas del CRM (`*.json` de insumos, `*.pkl`).
- Facturas (`*.xml`, `*.pdf`), grabaciones y capturas (`*.mp4`, `*.jpg`, `*.png`, `frames.*`).
- Manuales en Word/PDF (tienen capturas con datos reales).
- Carpetas de trabajo de las herramientas (`insumos/`, `trabajo/`, `reportes/`, `salida/`), salvo sus `LEEME.txt`.
- Archivos de entorno (`.env`).

En la documentación técnica, los nombres de clientes, solicitantes y agentes de ejemplo se reemplazaron por `<marcadores>`.

## Identificadores que sí aparecen en el código

- **IDs de archivos y carpetas de Google Drive** (por ejemplo, en `CONFIG_INICIAL_` del proyecto 01 o `FILE_ID` del proyecto 02). No son credenciales: Google solo deja abrirlos a quien ya tiene permiso. Se dejaron porque son la configuración real de lo implementado; si se instala en otro archivo, se cambian ahí o en la hoja de configuración.
- **Ruta de red** `\\192.168.16.5\contraloria`: es la ubicación del servidor de archivos de Contraloría; el acceso lo controla Windows.
- **Correo de la Coordinación** para transferir la propiedad de archivos (proyecto 01).
