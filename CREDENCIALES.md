# Credenciales y contraseñas de las herramientas

> ⚠️ **Documento confidencial.** Se incluye a petición del autor porque el repositorio es **privado**. Si algún día el repositorio se comparte con más personas o se hace público, primero cambia estas contraseñas y borra este archivo (y su historial).

## Contraseñas

| Proyecto | Qué protege | Contraseña | Dónde se usa |
|---|---|---|---|
| 04 · Sistema Reporte de Comisiones | Proyecto VBA del libro `Sistema Reporte de Comisiones.xlsm` (ver y editar las macros) | `contraloria` | Excel → `Alt + F11` → doble clic en *VBAProject* → escribir la contraseña. Para cambiarla: clic derecho en *VBAProject* → *Propiedades de VBAProject* → pestaña *Protección* |

Notas:
- La contraseña solo protege el **código** de las macros; el libro y sus hojas se abren sin contraseña.
- `construir.py` genera el libro **sin** contraseña: después de reconstruirlo, protege el proyecto VBA a mano con la misma contraseña (pestaña *Protección* → *Bloquear proyecto para visualización*), guarda y cierra.

## Tokens (no se guardan aquí)

| Proyecto | Token | Dónde se configura |
|---|---|---|
| 07 · Help Desk | Token de sesión de Help Desk (`HD_TOKEN`) | Menú **🎫 Help Desk → ⚙️ Administrador → 1. Guardar token**. Vence con la sesión, así que no tiene caso guardarlo en el repositorio. Ver [SEGURIDAD.md](SEGURIDAD.md) |

## Accesos que usan las herramientas (sin contraseña en código)

| Acceso | Lo usan | Cómo se obtiene |
|---|---|---|
| Cuenta de Google del área (Drive/Sheets) | 01, 02, 05, 07 | Autorizar el script la primera vez |
| Sesión del CRM Terrenos | 03, 04 | Iniciar sesión en el CRM en Chrome |
| Carpetas `\\192.168.16.5\contraloria` | 04, 06 | Permiso de Windows otorgado por TI |
