# Preguntas para Silvia (01/12/2026)

Contexto general: comparamos el sistema contra todos los Excel que Silvia mandó a las áreas, del 24/08 al 27/11
(están en el servidor). Con las reglas de hoy, **101 casos coinciden exactos** y casi todo lo demás tiene una
explicación. Estas preguntas son lo que falta. Van en orden de importancia; si hay poco tiempo, hacer las primeras 5.

---

## A. Las que cambian lo que el sistema reporta o sugiere

### 1. Contraloría: ¿qué justificaciones da?
**Resuelto (01/12, el usuario):** a Contraloría **sí** se le cobran los atrasos, pero casi siempre se justifican. De 100
atrasos reportados de agosto a noviembre, solo uno se cobró. La sugerencia del sistema («se multa» si no responde) se
queda; lo que decide es la justificación capturada.

**Pregunta:** ¿Cuáles son las justificaciones que más da Contraloría? ¿Hay alguna que siempre aceptes y alguna que nunca?
Sirve para que el catálogo de justificaciones las tenga y la sugerencia salga bien.

### 2. Estatus 9 (Firma de RL): ¿se reporta?
**Contexto:**
- El manual dice: estatus 9, Contraloría, 1 día hábil.
- Desde agosto hubo **41 lotes** con atraso en Firma de RL; ella **mandó 3** (ARAH-065, EVEH-032 y SAUH-101).
- **Ninguno** está cobrado en DESCUENTOS CH.
- No depende del tipo de contrato: de octubre a noviembre fueron 17 digitales (mandó 0) y 11 físicos (mandó 2).
- El detalle está en `salidas/Estatus 9 - casos para Silvia.xlsx`.

**Preguntas:**
- ¿Por qué el 9 casi no se manda? ¿La demora es del representante legal y no del ejecutivo de Contraloría?
- ¿Qué tenían esos 3 para que sí los mandara?

**Qué cambia:**
- Hoy el sistema **no reporta el estatus 9**.
- **Si dice «solo cuando la culpa es de Contraloría»:** se vuelve a reportar, pero sugiriendo «se justifica».

### 3. Estatus 2: ¿simultáneo o en serie?
**Contexto:**
- El manual dice que es **simultáneo**: Proyectos y Administración tienen el expediente al mismo tiempo y los días no se suman.
- En la junta del 26/11 (minuto ~19) ella describió un caso en serie: «Admon validó del 21 al 22… Proyectos del 22 al 26».
- Con la regla simultánea salen **0 atrasos** en el estatus 2 de agosto a noviembre, igual que lo que ella mandó.
- Con la regla en serie salían **60 atrasos de Administración** (de 1 o 2 días) que ella nunca mandó.

**Preguntas:**
- ¿Los 5 días de Proyectos (10 con estudio topográfico) cuentan desde que el lote **entra** al estatus 2, o desde que Administración valida?
- ¿A Administración se le reporta algo en el estatus 2?

**Qué cambia:** hoy el sistema usa **simultáneo**. Si es en serie, se cambia un ajuste.

### 4. Días inhábiles
**Contexto:**
- En la junta dijo que los días que no se viene a la oficina no se cuentan (el ejemplo del lote que avanzó el viernes 13/11).
- Pero sus números sí cuentan los asuetos: coinciden con los del CRM, que no los descuenta.
  - De 18 lotes que mandó y que pasaron por el lunes 16/11, en los 18 puso los días del CRM, contando el 16. Por ejemplo, SARH-005 con 142, CERH-069 con 14 y ABEH-161 con 8.
  - Lo mismo con el 16/09 y el 12/10.
- Lo dicho y lo hecho no coinciden. Hay que decidir cuál es la regla.

**Preguntas:**
- ¿Confirmas que **no** descuentas asuetos?
- ¿En diciembre y enero tampoco (12/12, 24–25/12, 31/12–1/01, vacaciones)?
- ¿Hay días en que la oficina no abre y que sí deban descontarse?

**Qué cambia:** la lista de días inhábiles del sistema (hoy vacía, igual que su forma de contar).

### 5. Segundo aviso antes de multar
**Contexto:**
- El correo da 48 horas y, sin respuesta, se multa.
- En la junta se dijo que «en la práctica se dan dos avisos».

**Preguntas:**
- ¿Mandas un segundo correo a quien no contesta? ¿Cuántos días después?
- Después del segundo aviso sin respuesta, ¿se multa directo?

**Qué cambia:** si hay segundo aviso, se agrega el paso «Reenviar aviso» en «En respuesta», antes de confirmar los vencidos.

---

## B. Casos puntuales (para entender sus criterios)

### 6. La semana del 14 de septiembre y la carta
**Contexto:**
- Normalmente manda la mayoría de los atrasos de 1 día (48 de 70).
- La semana del 14/09 **no mandó ninguno** de los 9 atrasos de 1 día de Contraloría, y sí mandó todos los de 2 días o más.
- Dos de esos 9, **AHUH-153 y EUCH-050**, son los de la carta de llamado de atención del 23/09.
- Es la única carta en la carpeta `CARTAS LLAMADO DE ATENCION`.

**Preguntas:**
- ¿Esa semana se manejó con la carta en lugar del reporte? ¿Por qué?
- ¿Se ha vuelto a hacer? ¿Cuándo se usa una carta?

### 7. Entradas de noche y rechazos (TURH-084)
**Contexto:**
- El lote entró a Revisión de expediente (estatus 4, 3 días) el **jueves 12/11 a las 21:34** y salió **por rechazo** el miércoles 18/11.
- El CRM le da 1 día de atraso y ella no lo mandó.

**Preguntas:**
- Si un lote entra en la noche, ¿cuentas desde el día siguiente?
- Si el área **rechaza** el expediente (lo regresa), ¿ese tiempo cuenta como atraso?

**Qué cambia:** si alguna de las dos es regla, el sistema la puede aplicar con el historial.

### 8. Entraron viernes en la tarde y salieron el martes (EBAH-163 y FL1H-149)
**Contexto:**
- Los dos entraron a Validación de contrato el viernes 09/10 entre las 15:00 y las 16:00 y salieron el martes 13/10.
- El CRM les da 1 día de atraso y ella no mandó ninguno.

**Pregunta:** ¿Qué tenían? ¿Se justificaron antes del reporte, o hay un criterio para los que entran el viernes tarde?

### 9. Un lote en dos estatus la misma semana (ADNH-035)
**Contexto:**
- La semana del 12/10, el lote se atrasó en Jurídico (Generación de contratos, 1 día) y luego en Contraloría (Validación de contrato, 4 días).
- Ella mandó solo el de Jurídico.

**Pregunta:** ¿Se reporta a las dos áreas o solo a una? ¿A cuál?

### 10. SARH-005
**Contexto:**
- Se reportó a Contraloría las 4 semanas de noviembre: de 132 a 147 días acumulados, unos $150 mil por semana.
- Nunca se cobró.

**Pregunta:** ¿Se sigue persiguiendo o ya se da por perdido? Si ya no, lo sacamos de los reportes (con motivo y quién autorizó).

### 11. CIDH-081
**Contexto:**
- La semana del 16/11 lo mandó con 7 días.
- La del 23/11, con 12 días y en el mismo estatus, ya no lo mandó.

**Pregunta:** ¿Se justificó o se decidió sacarlo?

---

## C. Para confirmar que fueron errores de captura (respuesta rápida)

12. **CERH-069, semana del 23/11:** llevaba 4, 9 y 14 días las semanas anteriores; el lunes 23 tenía 15 y ella puso **5**. ¿Error de dedo?
13. **CIDH-038, semana del 28/09, Jurídico, 1 día:** esa semana el lote estaba en los estatus 1 a 3 y nunca pasó por Jurídico. ¿Era otro lote?
14. **CIPH-102, semana del 09/11, Jurídico, 5 días:** esa semana el lote no pasó por Jurídico, porque ya estaba en Validación de enganche y de contrato. Su atraso en Jurídico fue en octubre y ya se había mandado (6, 9 y 1). ¿De dónde sale el 5?
15. **Archivos del servidor:**
    - El Excel de Contraloría del 31/08 en la carpeta CONTRALORIA es copia del 24/08; el bueno está en la carpeta SEMANA.
    - El del 21/09 es copia del 14/09: se guardó el lunes 21. ¿Se mandó un reporte de Contraloría esa semana? ¿Dónde está?
    - El del 07/09 se guardó el 14/09 y trae números de otras fechas.
16. **Agosto:** en las semanas del 24/08 y del 31/08 contaba un día más que el CRM (por ejemplo, MEZH-124 con 37 cuando el CRM daba 36). Desde septiembre ya no. ¿Cambió la forma de contar?
17. **«Paso 11»:** tres lotes pasaron del estatus 9 a un paso 11 que no viene en el manual. ¿Qué es?

---

## D. Marcha en paralelo (semanas del 30/11 y del 07/12)

18. **Correos:** ella **sigue mandando sus correos como siempre**. El borrador del sistema no se envía, para que a las áreas no les lleguen dos correos.
19. **Respuestas:** ¿Nos reenvía las respuestas de las áreas, o prefiere capturarlas ella en la página («Capturar la respuesta del correo»)?
20. **Tiempo:** ¿Tiene unos 15 minutos por semana para dictaminar en la página y comparar con lo que decidió ella?
21. **CH:** mientras dure el piloto, «Mandar a CH» va contra una copia de prueba, no contra su DESCUENTOS CH.
