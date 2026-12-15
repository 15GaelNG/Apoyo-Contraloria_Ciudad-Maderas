# Análisis: registro manual de tickets de Help Desk → automatización con Apps Script

**Área:** Contraloría – Comisiones (Solicitud de Ventas) y Postventa
**Preparó:** Gael Núñez (Control Interno) · **Fecha:** 7 de diciembre de 2026
**Estado:** borrador preliminar. Falta confirmar los campos que entrega Help Desk (exportación o API).

## 1. Fuentes revisadas

| Archivo | Ubicación | Qué contiene |
|---|---|---|
| Copia de TICKETS 2026 (Solicitud de Ventas) | Google Sheets (copia en Drive de Gael) | Hoja TICKETS: 3,167 registros (2,630 de 2026), 27 columnas, del ticket #16732 (nov 2025) al #112391 (7 dic 2026) |
| Copia de Seguimiento Tramites Casas-PV.xlsx | Google Drive | Hoja Seguimiento: 1,484 trámites, 32 columnas (reubicaciones, rescisiones, copropiedades) |
| Formularios HD.xlsx (Néstor) | Unidad compartida | Lista de los 18 formularios de Contraloría en Help Desk y sus datos obligatorios |
| 01. Propuesta de mejora – Revisión de tickets y formularios de Helpdesk | D:\Jesus Gael Nunez Gutierrez 17-03-2026\Documentos\Trabajo Ciudad Maderas\17. Contraloria\Automatizaciones - Entregables\Help Desk | Propuesta de Néstor (A-003, A-005, A-006, A-007) |
| Help Desk | https://helpdesk-maderas.gphsis.com/app/tickets | Departamento CONTRALORÍA, áreas CONTRALORÍA, POSTVENTA y SOLICITUD DE VENTAS. Botones Exportar y Actualizar |

## 2. Cómo trabajan hoy (TICKETS 2026)

- Cada ticket nuevo se teclea a mano, columna por columna.
- El estatus se actualiza a mano: la columna **ESTATUS PLATAFORMA** hace BUSCARV contra "Hoja 6", donde se pega una lista de tickets y su estatus. Es decir, ya hay un paso de copiar/pegar desde Help Desk.
- Proyecto y clúster se buscan en la hoja oculta LISTADOS (221,965 filas de inventario); asistente, sede y gerente en DIRECTORIO VENTAS por el correo del asistente.
- Errores visibles: ~200 filas con **#N/D** en Asistente/Sede/Gerente (correo mal escrito o no está en el directorio), lote capturado como "NA"/"N/A" en 410 filas, estatus escrito de cinco formas (CERRADO, RESUELTO, PENDIENTE, ABIERTO…), 31 números de ticket repetidos.

## 3. Mapa de columnas – TICKETS 2026 (Solicitud de Ventas)

Leyenda: **HD** = sale solo de Help Desk · **Fórmula** = se calcula en la hoja · **Manual** = criterio del especialista, se sigue capturando.

| Col | Columna | Hoy | Después | Dato de Help Desk |
|---|---|---|---|---|
| I | # TICKET | Manual | **HD** (llave) | Número de ticket |
| F | FECHA DEL TICKET | Manual | **HD** | Fecha de creación |
| N | ASUNTO | Manual | **HD** | Asunto |
| A | RESUELTO (estatus) | Manual (lista) | **HD** | Estatus actual (Nuevo, Abierto, Cerrado…) |
| J | ESTATUS PLATAFORMA | BUSCARV a Hoja 6 pegada | **HD** (se elimina Hoja 6) | Estatus actual |
| B | TIPO DE SOLICITUD (NORMAL/URGENTE) | Manual (lista) | **HD** | Prioridad (confirmar equivalencia) |
| C | ASIGNACIÓN | Manual (lista de nombres) | **HD** | Agente asignado (tabla de equivalencia nombre corto) |
| D | FECHA DE ÚLTIMA RESPUESTA | Manual | **HD** | Fecha de última respuesta |
| G | ÚLTIMA RESPUESTA DE AGENTE EXTERNO | Manual | **HD** (por confirmar) | Requiere ver quién respondió en el hilo |
| U | CORREO ASISTENTE VENTAS | Manual | **HD** | Correo del solicitante |
| K | LOTE | Manual | **HD** (por confirmar) | Campo "Lote" del formulario. Si no viene, se extrae del asunto/descripción |
| S | TIPO DE PRODUCTO | Manual (lista) | **HD** parcial | Campo "Producto" en algunos formularios |
| — | (nueva) FORMULARIO / CATEGORÍA | No existe | **HD** | Formulario con el que se levantó el ticket |
| E, H | TIEMPO DE ÚLTIMA RESPUESTA, DIFERENCIA | Fórmula | Fórmula | — |
| L, M | PROYECTO, CLÚSTER | Fórmula con LISTADOS | Fórmula | — |
| V, W, X | ASISTENTE, SEDE, GERENTE | Fórmula con DIRECTORIO | Fórmula (menos #N/D al venir el correo exacto) | — |
| AA | PENALIZACIÓN | Vacía | Fórmula con CATALOGO según INCIDENCIA | — |
| O | DEPARTAMENTO | Manual | Manual (sugerido por área HD) | Dictamen: Improcedente, Sistemas, etc. |
| P | INCIDENCIA | Manual | Manual | Criterio de Contraloría |
| Q | COMENTARIO | Manual | Manual | (se puede traer la descripción en una columna aparte como apoyo) |
| R, T | ÚLTIMA RESPUESTA DE TI, TICKET REPORTADO A SISTEMAS | Manual | Manual | Otro ticket / otra área |
| Y, Z | ADMINISTRADORA, COORD ADMON | Manual | Manual | Casi vacías (30 filas) |

**Resultado:** de 27 columnas, **11 a 12 se llenan solas desde Help Desk**, 9 ya son fórmula y solo **6 a 7 quedan a mano** (las de criterio: departamento, incidencia, comentario y referencias a TI).

## 4. Mapa de columnas – Seguimiento Trámites Casas-PV

Este archivo es distinto: es el seguimiento de trámites de Postventa (reubicación 677, rescisión 475, adición de copropiedad 156…), con precios por m² y fechas de correos. **No guarda el número de ticket**, por eso hoy no se puede cruzar con Help Desk.

| Columna | Después | Fuente |
|---|---|---|
| (nueva) # TICKET | **Agregar** | Llave para cruzar con Help Desk |
| FECHA | **HD** | Fecha del ticket |
| TRÁMITE POST VENTA | **HD** (por confirmar) | Formulario / tipo de trámite |
| DES., CONDOMINIO, LOTE NUEVO, CLIENTE NUEVO | **HD** (por confirmar) | Campos del formulario: titular, desarrollo, condominio, lote |
| ESTATUS DE PROCESO (SOLICITUD) | **HD** parcial | Estatus del ticket como apoyo; "Pausado – Sin respuesta" sigue siendo criterio |
| Estatus del proceso, Estatus N° | Fórmula (ya existe) | Reporte clientes en Proceso (CRM Casas) |
| Precios m², superficies, costos, lote/cliente anterior | Manual / fórmula | No están en Help Desk |
| Fechas de correos, comentarios de Ventas/PV | Manual | Seguimiento por correo |

## 5. Propuesta técnica (Apps Script)

1. Hoja **CONFIG** (solo la ve el administrador): URL de Help Desk, token y áreas a consultar. El token se guarda en las propiedades del script, no en celdas visibles.
2. Menú **"Help Desk → Actualizar tickets"** y botón en la hoja. Cada clic:
   - Trae los tickets del área (Solicitud de Ventas o Postventa).
   - Si el ticket ya existe en la hoja: actualiza **solo** las columnas HD (estatus, última respuesta, agente). **Nunca toca** las columnas manuales.
   - Si es nuevo: agrega la fila con las columnas HD llenas y las manuales vacías para que el especialista complete.
3. Actualización automática opcional cada hora (activador de tiempo) para que el estatus esté al día sin que nadie dé clic.
4. Hoja **BITÁCORA**: fecha, quién actualizó, tickets nuevos, tickets que cambiaron de estatus. Sirve como evidencia.
5. Aviso de **lote duplicado** (ya registrado en otro ticket), punto 3 de la propuesta de Néstor.

**Requisito técnico:** el Apps Script corre en servidores de Google, así que Help Desk debe aceptar llamadas con token desde internet. Si solo se puede exportar a Excel, la alternativa es un botón "Importar exportación" que lea el archivo exportado y haga el mismo cruce.

## 6. Evaluación del archivo y la propuesta de Néstor

**Formularios HD.xlsx: sí sirve, como catálogo.** No es una herramienta, pero es la lista exacta de qué campos trae cada uno de los 18 formularios. La usaré para saber qué campo leer en cada ticket (por ejemplo, en Ventas solo viene "Lote", en Postventa vienen titular, desarrollo, condominio y lote).

**Propuesta – Parte 1 (registro automático, A-003): viable, la adoptamos con un cambio.** Néstor plantea traer los datos "desde la descarga de Helpdesk" (exportar y pegar). Eso sigue siendo manual. La cambiamos por la conexión con token y botón Actualizar. Sus 4 automatizaciones se conservan: 1 y 3 en la primera entrega, 2 y 4 en una segunda.

**A-006 (que TI agregue los campos del formulario a la descarga): depende.** Si la API devuelve los campos del formulario, ya no hace falta. Si no, sigue siendo requisito para el lote.

**A-005 (un solo canal, eliminar el correo): válida pero fuera de automatización.** Es un cambio de proceso que deben aceptar Comercialización, Cajas y Proyectos. Se deja como recomendación a Zaira, no bloquea la herramienta.

**Parte 2 (reducir formularios de 18 a 12, A-007): viable y conveniente.** Con campos base iguales (titular, desarrollo, condominio, lote) y listas desplegables, la extracción es más confiable. Depende del administrador de Help Desk / TI, así que va como fase 2. La automatización no debe esperar a que se haga.

## 7. Pendientes para confirmar

1. Exportación de Help Desk (botón Exportar) del departamento Contraloría, áreas Solicitud de Ventas y Postventa, para ver qué columnas trae.
2. Página del token (Token HD) y documentación de la API, si existe: qué endpoints hay y si incluyen los campos del formulario.
3. Captura del detalle de un ticket de cada área (con sus campos de formulario).
4. Confirmar si los trámites del archivo PV nacen de un ticket de Help Desk y en qué área (POSTVENTA o SOLICITUD DE VENTAS "Alta de lote por reubicación").
5. Equivalencia de nombres de agentes (JASSO, DANIEL, HUGO…) con los usuarios de Help Desk.
