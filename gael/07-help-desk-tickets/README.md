# 07 · Captura automática de tickets de Help Desk

Botón **🎫 Help Desk → 🔄 Actualizar tickets ahora** (y actualización automática cada minuto) que trae los tickets de Help Desk a las hojas de seguimiento de Contraloría, en lugar de capturarlos a mano.

| | |
|---|---|
| **Tecnología** | Google Apps Script (V8) + API interna de Help Desk (solo lectura) |
| **Archivos** | `apps-script/HelpDesk_API.gs` (común) · `apps-script/Ventas.gs` · `apps-script/Postventa.gs` · `docs/` (incluye `LEEME.txt` y guías de prueba v2/v3) |
| **Usuarios** | Especialistas de Solicitud de Ventas y de Postventa (Contraloría) |
| **Versión** | Ventas v2 (09-dic-2026) · Postventa v3 (09-dic-2026) · actualizado 11-dic-2026 |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

Los especialistas copiaban a mano cada ticket de Help Desk a sus hojas: **TICKETS 2026** (Solicitud de Ventas, Google Sheet) y **TICKETS- POSTVENTA 2026** (Postventa, pestaña TICKETS PV). El estatus se actualizaba pegando una lista en una hoja auxiliar y buscando con BUSCARV. Se perdía tiempo, se escapaban tickets y el estatus quedaba desactualizado.

## Antes y después

| Antes | Después |
|---|---|
| Copiar cada ticket nuevo a mano | El botón agrega los tickets nuevos del área desde la fecha configurada |
| Estatus con BUSCARV contra una hoja pegada | Estatus, asignación, fechas y última respuesta salen directo de Help Desk |
| Riesgo de pisar lo capturado | Solo actualiza las **columnas que vienen de Help Desk**; las columnas manuales no se tocan |
| Sin registro | Hoja **BITÁCORA HD** con cada actualización y avisos (p. ej. token vencido) |
| Asignar el agente a mano | Nombre corto según la hoja **AGENTES HD**; si el especialista lo cambia a mano, se respeta |

## Cómo funciona

- `HelpDesk_API.gs` (igual en los dos proyectos): conexión de **solo lectura** a `https://helpdesk-backend.gphsis.com` con una **lista blanca** de rutas (`/tickets/list`, `/homeT/getNewTicketCatalogs`, `/tickets/getConversationTickets`, `/tickets/catalog`). Nunca crea, edita, asigna, cierra ni marca tickets como vistos.
- `Ventas.gs`: área SOLICITUD DE VENTAS (id 195) → hoja TICKETS.
- `Postventa.gs`: área POSTVENTA (id 190) → hoja *Copia de TICKETS- POSTVENTA 2026*, pestaña **TICKETS PV**. Solo llena las columnas A–I:
  - **Línea verde** (se actualiza mientras el ticket no esté CERRADO): ESTATUS DE TICKET, PRIORIDAD, AGENTE, FECHA DE SEGUIMIENTO (primera respuesta de un agente) y FECHA ÚLTIMA RESPUESTA PV.
  - **Línea amarilla** (solo al agregar el ticket): FECHA, FOLIO (= # de ticket), TIPO DE SOLICITUD y ASUNTO.
  - Los tickets con folio ≤ *FOLIO BASE (TICKETS VIEJOS)* de la hoja CONFIG HD nunca se modifican.
- Versión 2 (Ventas): botón, lectura rápida, actualización automática cada minuto y respeta las listas desplegables.
- El código se publica en los proyectos de Apps Script con `clasp`; los ID de los proyectos están en [`docs/LEEME.txt`](docs/LEEME.txt). El proyecto de Postventa anterior (archivo *Seguimiento Tramites Casas-PV*) se descartó.
- Detalle de la API, campos y limitaciones en [`docs/03-Exploracion-API-Help-Desk.md`](docs/03-Exploracion-API-Help-Desk.md); mapeo de columnas en [`docs/02-Analisis-columnas-vs-Help-Desk.md`](docs/02-Analisis-columnas-vs-Help-Desk.md).

## Instalación

Ver [`docs/04-Instalacion-y-prueba-Apps-Script.md`](docs/04-Instalacion-y-prueba-Apps-Script.md). Resumen:
1. En cada Sheet: *Extensiones → Apps Script*, crear `HelpDesk_API.gs` y `Ventas.gs` **o** `Postventa.gs`.
2. Configurar la zona horaria del proyecto: (GMT-06:00) Ciudad de México.
3. Menú **🎫 Help Desk → Administrador**: 1. Guardar token → 2. Probar conexión → 3. Preparar hojas.
4. **🔄 Actualizar tickets ahora**. Pruebas paso a paso: [`docs/Guia-de-prueba-v2-Ventas-y-Postventa.txt`](docs/Guia-de-prueba-v2-Ventas-y-Postventa.txt) y [`docs/Guia-de-prueba-v3-Tickets-Postventa.txt`](docs/Guia-de-prueba-v3-Tickets-Postventa.txt).

## Token (credencial)

- Se obtiene en Help Desk con la sesión iniciada con el marcador **Token HD** de la barra de favoritos (lo copia solo); alternativa: `F12 → Consola → localStorage.getItem("token")`.
- Se guarda con **Guardar token** en *Propiedades del script* (`HD_TOKEN`), **nunca en una celda ni en el código**. No se sube al repositorio porque vence con la sesión.
- Si vence, la bitácora avisa "El token de Help Desk venció": repetir *Guardar token*.
- Recomendado: pedir a TI un usuario/token de servicio solo para Contraloría.

## Dependencias y permisos

- Google Sheets con edición; permiso `script.external_request` y disparadores.
- Usuario de Help Desk con acceso a las áreas de Contraloría.

## Sistemas

Help Desk (`helpdesk-maderas.gphsis.com`) · Google Sheets.
