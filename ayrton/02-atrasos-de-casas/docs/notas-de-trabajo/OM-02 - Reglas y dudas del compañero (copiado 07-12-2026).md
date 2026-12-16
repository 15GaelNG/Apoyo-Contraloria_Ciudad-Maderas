# OM-02: «Reglas para Ayrton» y «Dudas a validar»

Copia textual de dos pestañas del Sheet OM-02 (Evaluador). Las armó el compañero de auditorías el 30/11/2026, como
borrador por validar con Silvia Ramírez y la Subdirección.

Las pestañas se borraron del Sheet el 07/12/2026 para que Silvia no se confundiera de pestaña. Su contenido queda aquí,
y el respaldo completo (valores y fórmulas) en `evaluador/respaldos/`.

> Nota: varias reglas ya cambiaron después. Por ejemplo:
> - el recordatorio de 24 h se quitó (01/12/2026);
> - desde el 04/12/2026, el sistema decide y la analista solo cambia lo que no le cuadra;
> - desde el 03/12/2026, los responsables se pueden corregir lote por lote.
>
> Ver `micro-pagina/CLAUDE.md`.

## Reglas para la automatización (en el orden en que se evalúan)

| # | Regla | Dato que usa | Resultado | Nota |
|---|---|---|---|---|
| 0 | Una fila por lote. Los responsables por puesto salen de «Línea por área». Cada fila lleva el tipo de descuento (atraso del reporte o incidencia recibida por correo) y «¿Cuenta con justificación?» (Sí/No). Con No, la multa va completa y no se pide respuesta, motivo ni evidencia; vacío = aún sin respuesta. | Tipo, justificación | Totales separados por tipo | |
| 1 | Recordatorio = 1 día hábil después de la notificación; fecha límite = 2 días hábiles después, sin contar «Inhábiles». | Fecha de notificación, días inhábiles | Recordatorio y fecha límite | |
| 2 | Con código J-05 y evidencia de DG, se condona aunque la respuesta sea tardía. | Código, evidencia | Condonada por DG · 0 días | |
| 3 | Sin respuesta y antes del límite, se espera; vencido, la multa queda firme. | Fecha de respuesta, fecha límite, hoy | Esperar / Aplica multa (sin respuesta) / (sin justificación) | |
| 4 | Respuesta después del límite: la multa queda firme. | Fecha de respuesta, fecha límite | Aplica multa (fuera de plazo) | |
| 5 | Con justificación pero sin fecha de respuesta o sin código: se marca para revisión. | Fecha de respuesta, código | Revisar | |
| 6 | Sin la evidencia mínima del motivo, no procede. | Evidencia (Sí/No) | Aplica multa (sin evidencia) | |
| 7 | Días base = días de atraso − días ya cobrados en semanas anteriores. Por resultado del catálogo: **Procede** → 0 días; **Procede parcial** → días base − días cubiertos; **Escalar** → pendiente de la Subdirección; **No procede** → todos los días base. | Resultado del catálogo, días cubiertos | Dictamen y días a multar | |
| 8 | Multa = días a multar × tarifa de la línea de negocio y el puesto. | Hoja Tarifas | Monto | |
| 9 | Recordatorio automático en la fecha de recordatorio, en el mismo hilo, a quien no ha respondido. | Correo original, estado | Correo de recordatorio | Pendiente: ¿automático o lo manda Silvia? |
| 10 | Antes de enviar, validar que el correo de cada responsable exista en el directorio; si no, avisar a la analista. | Directorio | Alerta de destinatario inválido | Ligada a la regla 9 |
| 11 | Registro en DESCUENTOS CH igual que hoy (reunión del 26/11, min 41:32). Detalle abajo. | Evaluador, Línea por área, DESCUENTOS CH | Fila en DESCUENTOS CH y Estatus CH actualizado | |

### Regla 11 en detalle

**Cuándo:** cuando la analista marca «Enviar a CH» en una fila con dictamen «Aplica multa» o «Aplica parcial», se agrega
a «DESC. ATRASOS CASAS» una fila por persona multada y por lote. Solo para los puestos que existen en la línea
(ejecutivo, coordinación, gerencia, subdirección y dirección).

**Qué va en cada columna:**

| Columna | Valor |
|---|---|
| PROYECTO | La línea de negocio en mayúsculas (CASAS PREMIUM) |
| ANALISTA QUE REPORTA | La analista |
| NOMBRE | El responsable |
| DEPTO | El depto de CH |
| MONTO | Días × tarifa (una incidencia cuenta 1 día) |
| CAPTURISTA | La asistente de la Dirección de Contraloría vigente |
| DESCUENTO LEYENDA | «PENALIZACION DE CASAS PREMIUM»; para Comercialización, «INTERNOMEX PENALIZACION DE CASAS PREMIUM» |
| OBSERVACIONES | «ATRASO EN PROCESO DE CASAS PREMIUM (lote)» o «INCIDENCIA EN PROCESO DE CASAS PREMIUM (lote)» |
| LINK CORREO | El asunto de la notificación: «ATRASOS CASAS PREMIUM \| ÁREA \| DEL dd AL dd DE MES AAAA» |

**Lo que no se toca:**
- Quedan en blanco # DESCUENTO, NUM EMPLEADO, FECHA DE CAPTURA, Mes, ESTATUS CONTRALORÍA, ESTATUS CH y MOTIVO DE
  CANCELACIÓN.
- No se agregan columnas ni se cambia el formato de la tabla.

**Cómo se controla:**
- Antes de agregar se revisa que no exista ya la combinación nombre + lote + asunto.
- La fila del Evaluador se marca como enviada (Estatus CH con fecha).
- El aviso a la capturista sigue por chat.
- Cada día se lee de regreso el # DESCUENTO y el ESTATUS CH.
- Si después se condona, no se borra: la capturista marca ESTATUS CONTRALORÍA = CANCELADO, con su motivo.

## Dudas a validar antes de oficializar (con Silvia Ramírez y la Subdirección)

| # | Duda | Propuesta del borrador | Respuesta | Estado |
|---|---|---|---|---|
| 1 | ¿Las 48 h son 2 días hábiles o horas reloj desde el envío? | 2 días hábiles, desde el día siguiente al envío | Sí | Resuelta |
| 2 | ¿Un solo recordatorio a las 24 h sustituye los dos avisos de hoy? | Sí, uno solo | Sí | Resuelta |
| 3 | ¿Se mantiene «sin respuesta en plazo = la multa se acepta»? | Sí | Sí | Resuelta |
| 4 | J-01 y J-02: ¿se condonan solo los días cubiertos o todo el atraso? | Solo los días cubiertos (procede parcial) | | Pendiente |
| 5 | J-03: si otra área retuvo el insumo, ¿se condona o la multa pasa a esa área? | Lo decide la Subdirección caso por caso | | Pendiente |
| 6 | ¿Una aclaración tardía se revisa si la multa aún no se descuenta en nómina? | No; solo con autorización de DG | | Pendiente |
| 7 | ¿Quién puede responder: solo el responsable o también su jefe o asistente? | Cualquiera de la línea notificada | | Pendiente |
| 8 | Si el correo de notificación rebota, ¿el plazo corre desde el reenvío? | Sí | | Pendiente |
| 9 | ¿Faltan motivos frecuentes en el catálogo (Proyectos, Administración, Titulación)? | Revisar con 3 o 4 aclaraciones reales más | Se pidió información a Silvia | Pendiente |
| 10 | Tarifas por día por línea de negocio y puesto | Se cierran en OM-01 | Verificado en DESCUENTOS CH (30/11/2026): Casas Premium $600 / $200 / $100 desde la semana del 24 al 28 ago 2026; antes $300 / $100 / $50. Gerencia, subdirección y dirección pagan igual | Resuelta |
| 11 | ¿El mismo catálogo sirve para clasificar las respuestas de OOAM (sin multa)? | Sí, solo para registro (OM-08) | | Pendiente (OOAM se descartó el 03/12/2026) |
