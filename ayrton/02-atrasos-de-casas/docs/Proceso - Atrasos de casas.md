# Proceso: Reporte de atrasos de Casas (Casas Premium)

Fuente: videollamada del 26/11/2026 con Silvia Patricia Ramírez (Contraloría), grabación y transcripción. Capturas en `capturas/`.

**Responsable:** Silvia Patricia Ramírez (única persona que lo hace). Jefa directa: Irene Vallejo (subdirectora).
**Periodicidad:** descarga diaria (L–V); reporte semanal que se envía el lunes, sobre la semana anterior de lunes a viernes.
**Objetivo:** detectar los trámites de Casas que exceden el tiempo permitido por estatus y departamento, pedir justificación y, si no la hay, aplicar la multa por nómina (Capital Humano).

## Herramientas

| Herramienta | Uso |
|---|---|
| Casas CRM (`casasmaderascrm.gphsis.com`) → Reportes → **Reporte de clientes en proceso** | Descarga diaria (Excel) |
| Casas CRM → **Reporte de clientes finalizados** | Para ver lotes que ya salieron de "en proceso" |
| Casas CRM → **Consulta de historial** del lote | Fechas de cada movimiento/estatus, rechazos y correcciones |
| Carpeta de red `12. REPORTES GERENTES Y AUDITORAS\00. ATRASOS CASAS - OOAM\REPORTE DIARIO CRM CASAS\SEMANA dd AL dd MMM AA\` | Archivos diarios, más subcarpetas ADMINISTRACION / CONTRALORIA / JURIDICO |
| Google Sheet **ATRASOS - CASAS - SIL** | Cálculo de atrasos. Pestañas: C. DIRCTO, ATRASOS, SEGUIMIENTO CONTRALORIA, SEGUIMIENTO PROYECTOS/ADMON, SEGUIMIENTO JURIDICO, AUT DG, TIEMPOS, DIRECTORIO |
| Excel por departamento y semana (p. ej. "31 al 04 de septiembre - Contraloría") | Concentrado con montos, más una tabla dinámica |
| Gmail (etiquetas "REPORTE DE ATRASOS CONTRALORIA CASAS", "...TITULACION", "EVIDENCIAS DE ATRASOS - JUSTIFICACIONES") | Envío del reporte y recepción de justificaciones |
| Google Sheet **DESCUENTOS CH**, pestaña DESC. ATRASOS CASAS | Registro de multas para que Capital Humano las descuente |
| Manual: `MANUAL DE ATRASOS CASAS.pdf` (en la carpeta raíz) | Política oficial (pendiente de revisar) |

## Reglas de negocio

### Tiempos por estatus (pestaña TIEMPOS, días hábiles)

| Estatus | Actividad | Área | Días |
|---|---|---|---|
| 1 | Selección de modelos | Comercialización | 3 |
| 2 | Total de adeudo y propuesta de órdenes de compra | Proyectos / Admon | Admon 2 · Proyectos 5 (**10 si requiere estudio topográfico**) |
| 3 | Integración de expediente y orden de compra final | Comercialización | 15 |
| 4 | Revisión de expediente y corrida financiera | Contraloría | 3 |
| 5 | Generación de contratos | Jurídico | 2 (**3 si es contrato de obra**) |
| 6 | En proceso de firma de cliente | Comercialización | 10 |
| 7 | Validación de enganche | Admon | 2 |
| 8 | Validación de contrato | Contraloría | 1 |
| 9 | Firma de RL | Contraloría | 1 |
| 10 | Acuse de recibido | Contraloría | 1 |

- **Días de atraso = días hábiles en el estatus − días permitidos.** Un valor negativo significa que va en tiempo.
- Se cuentan solo días hábiles; los días en que no se asiste a la oficina tampoco cuentan.
- Si un lote aparece varios días de la semana, no se repite: se actualiza con los días acumulados.
- El estatus 2 lo comparten dos departamentos. El reporte no distingue cuál de los dos lo tiene, así que se revisa a mano en el historial.
- Notas de revisión en SEGUIMIENTO CONTRALORIA: estatus 10 → si es físico, revisar si está pendiente la entrega del acuse; estatus 8 → revisar si está pendiente la firma del cliente en Legalario o si no lo han entregado en ventanilla; estatus 4 → revisar si el expediente está detenido por algo.

### Multas (pestaña AUT DG; vigentes desde el 1/ago/2026)

| Puesto | Casas Premium (por día) | OOAM, Terrenos, Upgrade, Memorial y Tickets (por día) |
|---|---|---|
| Responsable / Ejecutivo | $600 | $200 |
| Coordinación | $200 | $100 |
| Gerencia | $100 | $40 |
| Subdirección | $100 | $40 |
| Dirección (administrativa / de área) | $100 | $40 |
| **Total por día** | **$1,100** | **$420** |

- **Monto = tarifa del puesto × días de atraso**, para cada persona de la línea jerárquica del departamento.
- **Incidencia** (error en contrato, corrida u orden de compra que el cliente llega a firmar): se cobra como **1 día** de atraso.
- La línea a multar depende de la estructura real de cada área. Ejemplo: Contratación y Titulación (Jurídico) indicó que solo aplica al Ejecutivo y a la DA, porque se dio de baja al coordinador.
- Política de origen (correo de Irene Vallejo, oct 2024, monto anterior de $500/día): las condiciones especiales se notifican a DG, y si DG autoriza, se muestra la evidencia a Contraloría para no multar.

## Flujo paso a paso

### A. Diario (L–V, por la mañana)
1. Entrar a Casas CRM → Reportes → **Reporte de clientes en proceso** → botón **EXCEL**.
2. Guardar el archivo en `REPORTE DIARIO CRM CASAS\SEMANA dd AL dd\` con el nombre `Reporte de clientes en proceso al DDMMAAAA_...xlsx`. *(capturas 01–03)*
   > Hay que descargarlo cada día porque el reporte solo muestra el estatus **actual**. Si un lote avanza o se finaliza, se pierde la foto del día y luego habría que reconstruirlo a mano desde el historial.

### B. Detección de atrasos (por día descargado, normalmente el lunes para toda la semana)
3. Pegar el Excel del día en la pestaña **C. DIRCTO** del Sheet (unas 835 filas). Las columnas calculadas AZ–BD devuelven **Departamento, Status CRM, Estatus actual (ATRASO / EN TIEMPO), Días de atraso y Tiempo en proceso (hábiles)**. *(capturas 04–05)*
4. Filtrar DEPARTAMENTO = Contraloría (luego Jurídico y Proyectos/Admon) y ESTATUS ACTUAL = ATRASO. *(06–07)* Comercialización también aparece, pero no se reporta en este flujo.
5. Por cada lote con atraso:
   - Copiar el ID de lote a la pestaña **SEGUIMIENTO [DEPTO]**. Se llenan solos el estatus CRM, el estatus actual, los días de atraso y el tiempo en proceso. *(09–10)*
   - Abrir el **historial** del lote en el CRM y verificar a mano el conteo de días hábiles desde el movimiento a ese estatus hasta la fecha de la descarga. *(11)*
   - Si ya no aparece en "en proceso", buscarlo en **Reporte de clientes finalizados**. *(12)*
   - Capturar el estatus CRM inicial, un comentario (p. ej. "Digital, Validación de contrato"), el tipo de contrato (digital o físico), el día de revisión y la fecha del último movimiento.
   - **Jurídico / Proyectos-Admon:** revisar cada movimiento por separado (rechazos, correcciones, reingresos), porque un mismo estatus lo comparten dos áreas.

### C. Concentrado y montos
6. Pasar los atrasos al **Excel del departamento** de la semana (columnas: ID lote, lote, proceso, último movimiento, departamento, estatus, días de atraso, puesto, usuario, monto, justificación). Hay **una fila por persona** de la línea (Director, Subdirector, Gerente, Coordinador, Ejecutivo) y el monto = días × tarifa. *(13)*
7. Hacer una **tabla dinámica** Departamento → Lote con *recuento distinto de LOTE*, para no duplicar. *(14)*

### D. Notificación (lunes)
8. Enviar un correo por departamento. Asunto: **`ATRASOS CASAS PREMIUM | [DEPTO] | DEL dd AL dd DE MES AAAA`**. Lleva el texto estándar, la tabla dinámica en el cuerpo y el Excel de detalle adjunto. Se pide confirmar el nombre del responsable de cada puesto. *(15–16)*
   > Texto clave: "…en las próximas **48 horas**. De lo contrario, una vez transcurrido este plazo, se procederá de manera automática con la solicitud de la multa."

### E. Validación de justificaciones (48 h)
9. El departamento responde lote por lote con evidencia: documentación faltante, error de otra área, cancelación, ticket con TI, autorización de DG, etc. *(17–19)*
10. Silvia revisa cada justificación, a mano y caso por caso. Comprueba que tenga fecha, que caiga dentro del rango del atraso, que coincida con el CRM y que sea clara. **No hay tabla de criterios formal.**
11. Resultado por lote:
    - **Justificado** → se marca en la columna JUSTIFICACIÓN (morado = "se adjunta evidencia del seguimiento") y no se multa.
    - **Autorización DG** → no se multa (ej.: 14 trámites de Jurídico detenidos por la baja del coordinador). *(20)*
    - **Sin respuesta o justificación insuficiente** → se manda recordatorio (en la práctica unos 2 avisos, aunque la política no los exige) y después se multa.
    - **Casos dudosos** → se investiga más o se consulta con la subdirectora.
12. **Incidencias** (correos "ERROR CONTRATO CASAS | lote"): se evalúan aparte y, si aplican, se cobran como 1 día. *(22)*

### F. Registro de la multa
13. Registrar en **DESCUENTOS CH → DESC. ATRASOS CASAS** una fila por persona multada: proyecto (CASAS PREMIUM), analista que reporta, # descuento (lo asigna después la capturista), núm. de empleado, nombre, depto, monto, capturista, fecha y mes de captura, estatus Contraloría y estatus CH. *(23–24)*
14. Mandar una captura por chat a **Vireydi** (asistente de la directora de Contraloría) para que dé de alta los descuentos. Ella avisa cuando quedan registrados.
15. **Capital Humano** cita a las personas para firmar y aplica el descuento. Ahí termina la participación de Contraloría.

## Puntos de dolor y huecos para automatizar

1. **Sin historial de estatus en el reporte** → la descarga diaria manual existe solo por eso. Si el CRM guardara la fecha de entrada y salida de cada estatus por departamento, el cálculo sería directo.
2. **Verificación manual uno por uno** en el historial, sobre todo en el estatus 2 (Proyectos/Admon) y con los rechazos y reingresos de Jurídico.
3. **Excepciones que no están en los datos:** estudio topográfico, contrato de obra frente a normal, digital frente a físico, días que no se asiste a la oficina. Hay que confirmar si existen como campo en el CRM.
4. **No hay tabla de criterios** para aceptar justificaciones ni para decidir incidencias. Es el bloqueo principal para automatizar la decisión de multar (lo señaló Gustavo).
5. **Línea jerárquica a multar:** se arma a mano con el directorio y con lo que indica cada área. Depende de que el DIRECTORIO esté actualizado.
6. **Reprocesos de captura:** Sheet → Excel → tabla dinámica → correo → DESCUENTOS CH → chat con la asistente. Son 4 lugares con los mismos datos.
7. **Datos que se ven inconsistentes:** fechas 1900-01-01 y 2029–2031 en FECHA INICIO / FECHA DE ENTREGA del reporte.

## Fórmulas reales del Sheet (leídas por API el 27/11/2026)

Sheet `1B7Xg82SaHT6c3yE-Fg8vn75DTLX4NXdwga-WjUjfvZc`. La descarga del CRM (cols A–AY) **ya trae**:
`PROCESO ACTUAL` (V), `NÚMERO DEL PASO ACTUAL` (W), `FECHA DE AVANCE` (X), `TIEMPO EN PROCESO (HÁBILES)` (Y, texto tipo "6 días"),
`TIEMPO EN PROCESO (NATURALES)` (Z), `¿ESTUDIO TOPOGRÁFICO?` (AM), `TIPO DE CONTRATO` (AQ), `TRÁMITE PV` (AR),
y toda la línea de ventas (asesor → director regional). **El CRM ya calcula los días hábiles.**

Columnas calculadas de C. DIRCTO:
- `AZ DEPARTAMENTO = VLOOKUP(V, TIEMPOS!B:F, 2)` (área según el proceso actual)
- `BA ESTATUS CRM = W`
- `BD TIEMPO HÁBILES = LEFT(Y, FIND(" ", Y)-1)` (número extraído del texto)
- `BC DÍAS DE ATRASO = BD − VLOOKUP(V, TIEMPOS!B:F, 5)`
- `BB ESTATUS ACTUAL = IF(BC>0, "ATRASO", "EN TIEMPO")`

Pestañas SEGUIMIENTO (Contraloría, Proyectos/Admon, Jurídico): `F = IF(C="PROYECTOS", VLOOKUP(lote, C:BC, 51)−3, VLOOKUP(lote, C:BC, 53))`.

> ⚠️ **Posible error en la rama "PROYECTOS":** la columna 51 desde C es **BA (ESTATUS CRM = 2)**, no los días. Da 2−3 = −1, así que **siempre marca EN TIEMPO**. Lo más probable es que la intención fuera `BC − 3` (de 2 días a 5 para Proyectos). Esto explicaría por qué Silvia revisa Proyectos a mano. Hay que confirmarlo con ella.
> Además, **ninguna fórmula usa** `¿ESTUDIO TOPOGRÁFICO?` (10 días) ni `TIPO DE CONTRATO` (contrato de obra = 3 días), aunque las dos columnas vienen en la descarga.

Pestaña **ATRASOS** (bitácora maestra de multas; no se mostró en el video): ID LOTE, LOTE, CONDOMINIO, PROYECTO, PROCESO, ÚLTIMO MOVIMIENTO, DEPARTAMENTO, ESTATUS ACTUAL, DÍAS DE ATRASO, FECHA DE REPORTE, FECHA DE CORREO, ID DESCUENTO, COMENTARIOS, PUESTO, USUARIO, MONTO, FECHA APLICADO EN CH, ESTATUS CH, STATUS FINAL, SEGUIMIENTO POR, CORREO.

DESCUENTOS CH: `1KG4QQ6DVKdhtdXglAr_RDdNVktLXxhI9kW09Bp5O6hw`, pestaña " DESC. ATRASOS CASAS" (el nombre empieza con un espacio).

## Pendientes / preguntas para Silvia

- [ ] Recibir el `MANUAL DE ATRASOS CASAS.pdf`, el documento D1 y un ejemplo de cada archivo (descarga diaria, Sheet, Excel por departamento, DESCUENTOS CH).
- [ ] ¿Las columnas AZ–BD de C. DIRCTO son fórmulas del Sheet o vienen en la descarga? ¿Qué columna de fecha usan para el tiempo en proceso?
- [ ] ¿Qué significa "C. DIRCTO"? ¿Aplica también a Crédito Directo? (la tabla TIEMPOS tiene el encabezado "CRÉDITO DIRECTO").
- [ ] ¿Cómo se sabe si hay estudio topográfico o contrato de obra? ¿Hay un campo en el CRM?
- [ ] ¿Qué contiene la pestaña ATRASOS (no se mostró)?
- [ ] ¿Por qué Comercialización no se reporta en este flujo si tiene estatus con tiempo (1, 3, 6)?
- [ ] ¿Cómo se determina la línea de personas a multar por departamento? ¿Viene del DIRECTORIO?
- [ ] Criterios mínimos de justificación válida, para construir la tabla de criterios.
