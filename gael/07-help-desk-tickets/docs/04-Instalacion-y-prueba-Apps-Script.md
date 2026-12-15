# Instalación y prueba – Apps Script Help Desk

**Para:** Gael (administrador) · **Fecha:** 7 de diciembre de 2026
**Probar primero en las COPIAS. No instalar en los archivos originales hasta validar.**

## Archivos

| Archivo | Va en | Para qué |
|---|---|---|
| `HelpDesk_API.gs` | **Los dos** proyectos | Conexión de solo lectura con Help Desk (igual en ambos) |
| `Ventas.gs` | Proyecto de **Copia de TICKETS 2026** | Llena/actualiza la hoja TICKETS |
| `Postventa.gs` | Proyecto de **Copia de Seguimiento Tramites Casas-PV** | Crea la hoja TICKETS HD y liga Seguimiento |

## Instalación (en cada proyecto)

1. Abre la copia de la hoja → **Extensiones → Apps Script**.
2. Borra el contenido de `Código.gs`.
3. Crea dos archivos de secuencia de comandos (botón **+ → Secuencia de comandos**): `HelpDesk_API` y `Ventas` (o `Postventa`). Pega el contenido de cada uno.
4. En **Configuración del proyecto** (engrane) → zona horaria **(GMT-06:00) Ciudad de México**.
5. Guarda (Ctrl+S) y recarga la hoja. Aparece el menú **🎫 Help Desk**.
6. Menú **Help Desk → Administrador**:
   1. **Guardar token**: F12 en Help Desk → Consola → `localStorage.getItem("token")` → copia sin comillas. Google pedirá autorizar el script la primera vez.
   2. **Probar conexión**: debe decir "Conexión correcta ✔" con el número de tickets. **Si falla aquí, avísame con el mensaje exacto**: es la prueba de que Help Desk acepta llamadas desde Google.
   3. **Preparar hojas**: crea CONFIG HD (y AGENTES HD en Ventas).
7. Revisa **CONFIG HD → IMPORTAR TICKETS CREADOS DESDE** (Ventas: 01/12/2026; PV: 01/11/2026). Los tickets anteriores no se agregan para no duplicar lo ya capturado.
8. **Actualizar tickets ahora**. Revisa la hoja y la **BITÁCORA HD**.
9. Opcional: **Activar actualización automática (cada hora)**.
10. Opcional: botón en la hoja → Insertar → Dibujo → forma "Actualizar" → tres puntos → Asignar secuencia → `actualizarTickets`.

## Qué revisar en la prueba

**Ventas (hoja TICKETS)**
- [ ] Los tickets nuevos aparecen al final con # TICKET, FECHA, ASUNTO, LOTE, CORREO, estatus y asignación.
- [ ] Proyecto, clúster, asistente, sede y gerente se calculan solos (fórmulas copiadas).
- [ ] ESTATUS PLATAFORMA y RESUELTO coinciden con Help Desk. "Hoja 6" ya no hace falta.
- [ ] DEPARTAMENTO, INCIDENCIA, COMENTARIO y demás columnas de criterio **no cambiaron**.
- [ ] En **AGENTES HD**, el nombre corto de cada agente coincide con la lista de ASIGNACIÓN (BRENDA, SILVIA, VALE…).
- [ ] Al final se agregaron 5 columnas informativas: FORMULARIO HD, AGENTE HD, ÚLTIMO EN RESPONDER HD, DESCRIPCIÓN HD, SINCRONIZADO HD.

**Postventa**
- [ ] Hoja **TICKETS HD** con titular, desarrollo, condominio, lote, producto, tipo de trámite, documento, etc.
- [ ] En **Seguimiento** aparecen 3 columnas nuevas al final. Escribe un número de ticket en "# TICKET HD", actualiza y revisa que salga el estatus.

## Por confirmar con los especialistas

1. **FECHA DE ÚLTIMA RESPUESTA (D)** = último mensaje del ticket (de quien sea). **ÚLTIMA RESPUESTA DE AGENTE EXTERNO (G)** = último mensaje de alguien que **no** es el solicitante. ¿Así lo usan?
2. Columna **RESUELTO**: la herramienta la iguala al estatus de Help Desk (Improcedente → CERRADO). Si prefieren llenarla a mano: CONFIG HD → ACTUALIZAR COLUMNA RESUELTO = NO.
3. **TIPO DE SOLICITUD** (NORMAL/URGENTE) sigue a mano: en Help Desk todos vienen con prioridad "Baja".

## Seguridad

- Solo usa 4 consultas de lectura (lista blanca en el código). No crea, edita, asigna, cierra ni marca tickets como vistos.
- El token se guarda en Propiedades del script, no en la hoja. Quien tenga acceso de **edición al script** podría verlo: solo el administrador debe editar el script.
- El token es del usuario de Gael (26 áreas). Recomendado: pedir a TI un usuario/token de servicio solo para Contraloría.
- Si el token vence, la bitácora y el aviso dirán "El token de Help Desk venció": volver a Guardar token.
