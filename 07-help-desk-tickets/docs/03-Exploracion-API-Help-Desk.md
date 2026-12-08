> Nota del repositorio: los nombres de clientes, solicitantes y agentes se reemplazaron por `<marcadores>` para no publicar datos personales.

# Exploración de la API de Help Desk (solo lectura)

**Área:** Contraloría (Solicitud de Ventas y Postventa)
**Preparó:** Gael Núñez (Control Interno), con apoyo de Claude · **Fecha:** 7 de diciembre de 2026
**Objetivo:** saber qué datos se pueden traer de Help Desk a Google Sheets con Apps Script y un token, para dejar de capturar tickets a mano.

> **Cómo se obtuvo:** primero revisé el código público de la aplicación (`https://helpdesk-maderas.gphsis.com`). Después navegué la app con la sesión de Gael y leí las respuestas que la propia app recibe. **No se creó, editó, asignó, respondió ni cerró ningún ticket.** Abrí el detalle de 4 tickets que ya estaban atendidos o cerrados: 112227, 112289, 112079 y 111430. Al abrirlos, la app los marca como "vistos". El token no aparece en este documento.

---

## 1. Resumen ejecutivo

| Pregunta | Respuesta |
|---|---|
| ¿Hay API? | **Sí.** Es el mismo backend que usa la app: `https://helpdesk-backend.gphsis.com`. No tiene documentación pública: `/docs`, `/swagger`, `/openapi.json` y `/api-docs` responden 404. |
| ¿Cómo se autentica? | Con el encabezado `authorization: <token>`, **sin** la palabra "Bearer". El token es el que la app guarda en el navegador (`localStorage.token`) al iniciar sesión. |
| ¿Responde desde internet (Apps Script)? | **Muy probablemente sí.** El dominio apunta a una IP pública de Google Cloud (`34.98.103.228`, servidor "Google Frontend") y responde a peticiones sin VPN. Falta la prueba final desde Apps Script (`UrlFetchApp`). |
| ¿Trae los tickets con filtro por departamento y área? | **Sí.** Endpoint `POST /tickets/list` con `idDepartamento: [29]` e `idArea: [195]` (Ventas) o `[190]` (Postventa). |
| ¿Trae estatus, prioridad, agente, solicitante, fechas? | **Sí**, todo en la lista (ver sección 5). |
| ¿Trae los campos del formulario (lote, titular, desarrollo…)? | **Sí, pero ticket por ticket.** Vienen en `POST /homeT/getNewTicketCatalogs` (sección 6). **No** vienen en la lista ni en la exportación a Excel. |
| ¿Trae quién respondió al último? | **Sí**, en `POST /tickets/getConversationTickets`, comparando quién escribió cada mensaje con quien creó el ticket (sección 7). |

**Conclusión:** la automatización con botón "Actualizar" en Google Sheets es **viable**.

---

## 2. Datos de conexión

| Concepto | Valor |
|---|---|
| Backend (API) | `https://helpdesk-backend.gphsis.com` |
| Aplicación web | `https://helpdesk-maderas.gphsis.com/app/tickets` |
| Encabezado de autenticación | `authorization: <token>` |
| Tipo de contenido | `Content-Type: application/json` |
| Sesión inválida o vencida | La API responde **HTTP 200** con `{"status":-2,"message":"No tiene sesión iniciada!"}`. Por eso **hay que revisar `status == -2`**: el código HTTP no indica el error. |
| Vigencia del token | No determinada. La app usa `POST /login/autoLogin` al abrir. Hay que medir cuánto dura el token antes de definir cada cuándo renovarlo. |
| IDs de Contraloría | Departamento **CONTRALORÍA = 29** · Área **SOLICITUD DE VENTAS = 195** · Área **POSTVENTA = 190** |

> **Nota sobre los métodos:** casi todas las consultas de este sistema son **POST**, aunque solo leen. Solo el catálogo (`/tickets/catalog`), las carpetas y las respuestas predeterminadas son GET. Apps Script debe usar **únicamente** los endpoints de lectura de la sección 3 y **nunca** los de acción (sección 3.3).

---

## 3. Endpoints

### 3.1 Los que necesita la automatización (lectura)

| Método | Ruta | Para qué | Cuerpo (body) |
|---|---|---|---|
| GET | `/tickets/catalog` | Catálogo de estatus y prioridades | — |
| POST | `/tickets/list` | **Lista de tickets** con filtros y paginación | `{ filters: {...}, pagination: {...} }` (sección 4) |
| POST | `/homeT/getNewTicketCatalogs` | **Detalle del ticket + campos del formulario con sus valores** | `{ "isTramite": null, "idForm": 297, "idTicket": 112079, "desarrollo": null, "condominio": null }` |
| POST | `/tickets/getConversationTickets` | **Hilo de mensajes** (quién respondió y cuándo, adjuntos) | `{ "idTicket": 112079 }` |
| POST | `/tickets/downloadExcelTickets` | Exportación masiva por rango de fechas (máx. 124 días). Devuelve una línea JSON por ticket (NDJSON) y el encabezado `X-Total-Count` | `{ "isTramite": 0, "filters": { ...mismos filtros..., "dateCreation": "2026-12-01", "dateCreationEnd": "2026-12-07" } }` |

### 3.2 Otros de lectura que existen (no indispensables)

`/tickets/getTicket` (fila de un ticket), `/tickets/getTicketTimeline` (historial de cambios), `/tickets/getFilters` (catálogo de agentes, áreas, grupos y formularios para filtros), `/tickets/getAreasFilter`, `/tickets/getBranchesFilter`, `/filter/getMultiFilters`, `/headquarters/getUserBranches`, `/tickets/getIdsTicketsList`.

### 3.3 Prohibidos para la automatización (modifican datos o marcan como visto)

`/tickets/viewTicket`, `/tickets/markMessageAsSeen`, `/tickets/createConversationTicket`, `/tickets/editConversationTicket`, `/tickets/actionMasiveAssign`, `/tickets/actionMasiveClose`, `/tickets/actionMasiveDelete`, `/tickets/actionMasiveMessage`, `/tickets/reassingArea`, `/solicitudes/list/changeStatusRequest`, `/solicitudes/list/reassignUser*`, `/solicitudes/list/addComment`, `PUT /tickets/exportSettings`, entre otros.

> Abrir un ticket en la app manda llamar `markMessageAsSeen`. **La consulta por API de `getNewTicketCatalogs` y `getConversationTickets` no lo llama**, así que la automatización no les quita el aviso de "Nuevo" a los especialistas.

---

## 4. Filtros y paginación de `/tickets/list`

Cuerpo que manda la app al filtrar por CONTRALORÍA → SOLICITUD DE VENTAS (capturado real):

```json
{
  "filters": {
    "idDepartamento": [29], "idArea": [195],
    "idStatus": [], "idPriority": [], "idAgent": [], "idBranch": [], "idForm": [],
    "dateCreation": null, "dateCreationEnd": null,
    "idHeadquarter": [], "toIdDepartment": [], "idUser": [], "idCrea": [], "idTicket": [],
    "headC": [], "firstAnswer": null, "nextAnswer": null,
    "idProyecto": null, "idCondominio": null, "idLote": null, "myTickets": null,
    "departamento": [], "area": [], "idDepartmentCustomer": []
  },
  "pagination": { "rowsPerPage": 25 }
}
```

| Filtro | Uso | Probado |
|---|---|---|
| `idDepartamento` + `idArea` | Departamento y área que **responde** | Sí: Ventas = **867** tickets, Postventa = **1,966**, ambas = 2,833 |
| `idStatus` | Lista de estatus (ej. `[4]` = Cerrado) | Sí: Postventa cerrados = 1,873 |
| `idTicket` | Lista de números de ticket específicos | Visto en el código (lo usa la app para refrescar tickets puntuales) |
| `dateCreation` / `dateCreationEnd` | Rango de fecha de creación `"AAAA-MM-DD"` | Sí, en la exportación |
| `idPriority`, `idAgent`, `idBranch`, `idForm` | Prioridad, agente, grupo, formulario | Visto en el código |
| `customTitleDesc` | Texto en asunto o descripción | Visto en el código |

**Paginación por llave (no por número de página):**
- `rowsPerPage`: tamaño de página (la app usa 25; el máximo no se probó).
- Página siguiente: `nextPageLastIdTicket` = `idTicket` del **último** ticket de la página actual.
- Página anterior: `prevPageFirstIdTicket` = `idTicket` del primero.
- La respuesta trae `cantTotalTickets` (total con esos filtros), `tickets` (filas), `showAreaTickets` y `myAreasOrGroups` (áreas a las que tiene acceso el usuario del token).

**Recomendación para Apps Script:** para la carga inicial y para resincronizar en bloque, usar **`/tickets/downloadExcelTickets`** por rangos de hasta 124 días (una llamada devuelve todo el rango). Para el botón "Actualizar", usar **`/tickets/list`** ordenado del más nuevo al más viejo hasta llegar a tickets ya registrados, y refrescar el estatus de los abiertos con el filtro `idTicket`.

---

## 5. Campos de la lista (`/tickets/list` y exportación)

Los mismos campos vienen en la lista y en la exportación a Excel. Valores reales tomados de los tickets 112289 (Ventas) y 112079 (Postventa).

| Campo API | Significado | Ejemplo | Columna que alimenta |
|---|---|---|---|
| `idTicket` | Número de ticket | `112289` | # TICKET (llave) |
| `dateCreationDB` | Fecha de creación (hora local, texto) | `2026-12-07 10:31:58` | FECHA DEL TICKET |
| `dateCreationLong` | Fecha de creación formateada | `07/12/2026 10:31` | — |
| `title` | Asunto | `Reubicación <LOTE>_ <NOMBRE DEL CLIENTE>` | ASUNTO |
| `notes` | Descripción (texto plano, sin saltos de línea) | `Buen dia: Me apoyan…` | COMENTARIO (apoyo) |
| `idStatus` / `nameStatus` | Estatus | `2` / `Pendiente` | RESUELTO, ESTATUS PLATAFORMA |
| `idPriority` / `namePriority` | Prioridad | `1` / `Baja` | TIPO DE SOLICITUD (por confirmar) |
| `idAgent` / `nameAgent` | Agente asignado | `1763` / `<NOMBRE AGENTE 2>` | ASIGNACIÓN |
| `idBranch` / `nameBranch` | Grupo del agente | `287` / `CASAS PREMIUM` | TIPO DE PRODUCTO (parcial) |
| `idCrea` | ID del usuario que **creó** el ticket (solicitante) | `1825` | — |
| `nameUser` / `email` | Nombre y correo del **solicitante** | `<NOMBRE DEL SOLICITANTE>` / `<correo del solicitante>` | CORREO ASISTENTE VENTAS |
| `nameDepartmentUser` / `nameAreaUser` | Departamento y área del solicitante (a veces vacío) | `COBRANZA GPH` | — |
| `toIdDepartment` / `nameToDepartment` | Departamento que responde | `29` / `CONTRALORÍA` | — |
| `idAreaAgent` / `nameToArea` | Área que responde | `195` / `SOLICITUD DE VENTAS` | — |
| `idForm` / `nameForm` | Formulario con el que se levantó | `321` / `Solicitud alta de lote - Casas Premium` | (nueva) FORMULARIO |
| `dateClose` / `dateCloseLong` | Fecha de cierre | `04/12/2026 15:59` | — |
| `lastAgentComment` / `lastAgentCommentDate` | Último comentario "de agente" y su fecha | `07/12/2026 16:00` | FECHA DE ÚLTIMA RESPUESTA (ver limitación 3) |
| `lastUserComment` / `lastUserCommentDate` | Último comentario del solicitante | `03/12/2026 17:53` | — |
| `lastRes` | Texto relativo | `Respuesta hace 6 horas.` | — |
| `firstAnswer`, `nextAnswer`, `diffFirstResponse`, `diffLastResponse`, `diffTime` | Minutos de SLA y diferencias (cálculo interno) | `738`, `409`, `-289` | TIEMPO DE ÚLTIMA RESPUESTA (validar antes de usar) |
| `panelMinutes`, `panelTime` | Tiempo en panel | `449`, `0` | — |
| `isNew`, `cantUnseenMessages` | Nuevo / mensajes sin leer **para el usuario del token** | `0`, `null` | No usar (depende de quién consulta) |
| `idProyecto`, `idCondominio`, `idLote`, `isTramite` | Solo para "tickets trámite"; en estas áreas vienen **vacíos** | `null` | — |

---

## 6. Campos del formulario (`/homeT/getNewTicketCatalogs`)

La respuesta trae:
- `infoTicket`: resumen del ticket (estatus, agente, solicitante, área).
- `fields.datas.arrayForm.fields`: **definición** de los campos del formulario (`idField`, `tagAgent` = nombre visible, `type` = text / select / date / dependent).
- `fields.datas.dataAnswer`: **valores capturados** por el solicitante (`idField` → `value`).
- `fields.datas.dataComponent4`: opciones de las listas desplegables.
- `fields.datas.dependentForm`: opciones de los campos dependientes. **Ojo:** en estos campos el valor guardado es el `idDependentField`, no el texto (ej. `683` = "Digital").
- Además trae catálogos generales grandes (1,641 correos de usuarios, áreas, grupos…). La respuesta pesa **~180 KB por ticket**, así que solo hay que pedirla **una vez por ticket nuevo**.

### 6.1 Formularios observados – SOLICITUD DE VENTAS (área 195)

| idForm | Formulario | Campos del formulario |
|---|---|---|
| 318 | Comisión no aparece en sistema | (no abierto; según Formularios HD: Lote) |
| 321 | Solicitud alta de lote – Casas Premium | **Lote** (1656) ✔ verificado |
| 323 | Cambio de propietario – Casas Premium | (no abierto) |
| 324 | Aclaración pago de comisión | (no abierto) |
| 325 | Solicitud avance en proceso contratación | **Lote** (1660) ✔ verificado |
| 326 | Solicitud aplicación de pago | (no abierto) |

En Ventas el formulario **solo trae "Lote"**. Todo lo demás (cliente, lote origen y destino, director, gerente, asesor, prototipo, tipo de venta) viene **escrito libre en la descripción** (`notes`). Ver el ejemplo 112289.

### 6.2 Formularios observados – POSTVENTA (área 190)

**297 · Solicitud de Documentación** (verificado con ticket 112079)

| idField | Campo | Tipo | Valor ejemplo | Opciones |
|---|---|---|---|---|
| 1461 | Nombre de Titular | texto | <NOMBRE DEL TITULAR> | — |
| 1463 | Desarrollo | texto | CUIDAD MADERAS CUMBRES NORTE | — |
| 1469 | Condominio | texto | ORTIGA | — |
| 1462 | Lote | texto | 039 | — |
| 1577 | Fecha de Contratación | texto | Desconocido | — |
| 1467 | Producto | lista | TERRENO | MEMORIAL, CASA, TERRENO, SEGUROS, OOAM |
| 1466 | Tipo de trámite | lista | NORMAL | DONACION, PARTICULAR, BONO, INTERCAMBIO, NORMAL |
| 1464 | Motivos de Solicitud | texto | para efectos de actualizar el plan de pagos… | — |
| 1468 | Documentación solicitada | lista | Contrato | Contrato, Carta traspaso $0, Acuse de Recibido, Adendum, Depósito de Seriedad, Escrituras, Rescisión, Identificación, Otro documento |
| 1470 | ¿Se solicita Digital/Físico? | dependiente | 683 (= Digital) | 682 Físico, 683 Digital |

**298 · Solicitud de Documentación** (mismo nombre, otro formulario; verificado con ticket 111430)

| idField | Campo | Tipo | Valor ejemplo | Opciones |
|---|---|---|---|---|
| 1479 | Nombre del titular | texto | <NOMBRE DEL TITULAR> | — |
| 1480 | Desarrollo | texto | CIUDAD MADERAS CORREGIDORA | — |
| 1481 | Condominio | texto | SAUCE | — |
| 1484 | Lote | texto | 87 | — |
| 1575 | Fecha de Contratación | fecha | (vacío) | — |
| 1482 | Motivo de Solicitud | lista | Otro | Reestructura Upgrade, Lote Liquidado, Cancelación / Rescisión, Adendum de refinanciamiento, Otro |
| 1483 | Especificar otro motivo | texto | NO SE UBICA PAGO | — |
| 1485 | Sede de envío | lista | Qro/ Galindas | Qro/ Galindas, CDMX, SLP, AGS, León/ Torre Blanca, MTY, Mérida, Otro |

**295 · Solicitud de Comisiones:** aparece en la lista; no se abrió.

> **Importante para el diseño:** los campos se identifican por `idField`, que **cambia de un formulario a otro** (Lote es 1462 en el 297, 1484 en el 298, 1656 en el 321). Apps Script debe mapear por **nombre del campo** (`tagAgent`: "Lote", "Desarrollo", "Condominio", "Nombre de Titular/del titular"), sin distinguir mayúsculas ni acentos, y no por número.

---

## 7. Conversación (`/tickets/getConversationTickets`)

Cada mensaje trae `idConversation`, `idUser` (quién escribió), `nameAnswer`, `email`, `dateCreation`, `notes` (HTML), `isPrivate` (nota interna), `attachNames` y `attachPaths` (adjuntos), e `idCreaTk` (quién creó el ticket).

- **Mensaje del solicitante:** `idUser == idCreaTk`.
- **Mensaje de agente o de otra persona:** `idUser != idCreaTk`. Para saber si es interno de Contraloría o un "agente externo", hay que comparar el correo con la lista de agentes (sección 8).
- **Fecha de última respuesta:** el `dateCreation` más reciente.

---

## 8. Catálogos

**Estatus** (`GET /tickets/catalog`)

| idStatus | Nombre interno | Lo que ve el solicitante |
|---|---|---|
| 1 | Abierto | EN PROCESO |
| 2 | Pendiente | ESPERANDO TU RESPUESTA |
| 3 | Resuelto | ESTE TICKET SE RESOLVIÓ |
| 4 | Cerrado | ESTE TICKET SE CERRÓ |
| 7 | Abierto sin asignación | EN PROCESO SIN ASIGNACIÓN |
| 8 | Reabierto | REABIERTO |
| 9 | Improcedente | IMPROCEDENTE |

La app también muestra la etiqueta "Nuevo", que **no es un estatus**: es `isNew = 1`, propio del usuario que consulta.

**Prioridad:** 1 Baja · 2 Media · 3 Alta · 4 Urgente. En las páginas revisadas todos los tickets venían con prioridad **Baja**, así que la prioridad **no** sirve para "NORMAL/URGENTE".

**Agentes y grupos observados** (en las páginas revisadas; `/tickets/getFilters` devuelve la lista completa)

| Área | idAgent | Agente | Grupos (idBranch) |
|---|---|---|---|
| Solicitud de Ventas | 2004 | <NOMBRE AGENTE 1> | 283 TERRENOS · 287 CASAS PREMIUM · 285 MEMORIAL |
| Solicitud de Ventas | 1763 | <NOMBRE AGENTE 2> | |
| Solicitud de Ventas | 2026 | <NOMBRE AGENTE 3> | |
| Solicitud de Ventas | 1803 | <NOMBRE AGENTE 4> | |
| Solicitud de Ventas / Postventa | 1853 | <NOMBRE AGENTE 5> (respondió en ambas áreas) | |
| Postventa | 1017 | <NOMBRE AGENTE 6> | 264 Especialistas Trámites PostVenta · 268 Aux Archivo Postventa |
| Postventa | 1019 | Trámites Postventa (cola sin persona) | 269 Especialista trámites PV OOAM |

---

## 9. Limitaciones y cuidados encontrados

1. **Campos del formulario solo por ticket.** Ni la lista ni la exportación los traen. Solución: pedir `getNewTicketCatalogs` **solo para tickets nuevos** y guardar el resultado. Con 25 a 50 tickets nuevos al día son pocas llamadas, aunque pesadas (~180 KB cada una).
2. **En Ventas casi todo está en la descripción.** El formulario solo trae "Lote". Cliente, asesor y gerente habría que extraerlos del texto, y eso no es confiable porque cada quien escribe distinto. Esto refuerza la propuesta A-007 de Néstor (formularios con campos base).
3. **`lastAgentComment` no siempre es del agente.** En el ticket 112289 contiene el mensaje de la solicitante ("Correo enviado, gracias!"). Para la última respuesta y quién la hizo, conviene usar la **conversación** (sección 7).
4. **`idUser` en la lista es el agente, no el solicitante.** El solicitante es `idCrea`, `nameUser` y `email`.
5. **`nameArea` no es confiable para el área del solicitante.** Aparece "BIOESTRATEGÍAS y BIOTECNOLOGÍA" en tickets de asistentes de ventas. Usar `nameToArea` para el área que responde.
6. **Zona horaria.** `dateClose` y `dateCreation` de la conversación vienen con "Z" (UTC), pero en realidad son **hora local**: `2026-12-04T15:59Z` coincide con `04/12/2026 15:59`. Apps Script no debe convertirlas.
7. **Errores con HTTP 200.** La sesión vencida se detecta por `status: -2` en el cuerpo de la respuesta.
8. **El token es el de la sesión de un usuario.** Apps Script verá lo que vea ese usuario: Gael tiene acceso a las 26 áreas de "Mis áreas". Conviene pedir a TI un usuario o token de servicio con acceso solo a Contraloría, y saber cuánto dura el token.
9. **Los nombres de área traen tabuladores** (ej. `"POST VENTA\t"`). Hay que limpiarlos con `trim()`.
10. **La prueba desde Google no está hecha.** El dominio es público, pero falta confirmar que el backend no bloquee las IPs de Google con `UrlFetchApp`. Es el primer paso del desarrollo.

---

## 10. Respuesta a los pendientes del documento 02

| # | Pendiente | Resultado |
|---|---|---|
| 1 | Columnas de la exportación | La exportación trae los mismos campos que la lista (sección 5), **sin** campos de formulario. |
| 2 | Token y documentación de la API | No hay documentación. Endpoints y autenticación documentados aquí. El marcador "Token HD" no se revisó. |
| 3 | Detalle con campos de formulario | ✔ Ventas (321, 325) y Postventa (297, 298). Ejemplos en `03a` y `03b`. |
| 4 | ¿Los trámites PV nacen de un ticket? | Sí hay tickets de trámites en POSTVENTA ("Solicitud de Documentación", contratos, rescisiones). Falta cruzarlos con el archivo de seguimiento, que no guarda # de ticket. |
| 5 | Equivalencia de nombres de agentes | Lista de agentes en la sección 8. Falta la tabla nombre corto (JASSO, DANIEL, HUGO…) ↔ usuario. |

---

## 11. Esqueleto de llamada en Apps Script (referencia)

```javascript
// El token se guarda en Propiedades del script, nunca en una celda.
function hdPost_(ruta, cuerpo) {
  const token = PropertiesService.getScriptProperties().getProperty('HD_TOKEN');
  const resp = UrlFetchApp.fetch('https://helpdesk-backend.gphsis.com' + ruta, {
    method: 'post',
    contentType: 'application/json',
    headers: { authorization: token },
    payload: JSON.stringify(cuerpo),
    muteHttpExceptions: true
  });
  const datos = JSON.parse(resp.getContentText());
  if (datos.status === -2) throw new Error('Token de Help Desk vencido: hay que renovarlo.');
  return datos;
}

// Ejemplo: primera página de Solicitud de Ventas
// hdPost_('/tickets/list', { filters: { idDepartamento: [29], idArea: [195] }, pagination: { rowsPerPage: 25 } });
```

> No se probó si el backend acepta el objeto `filters` incompleto. Si falla, hay que mandar todas las llaves como en la sección 4.

**Archivos relacionados (no se suben al repositorio por traer datos reales de clientes):** `03a. ejemplo ticket ventas.json` (ticket 112289) y `03b. ejemplo ticket postventa.json` (ticket 112079). Contienen respuestas reales de la API sin el token y sin los catálogos generales.
