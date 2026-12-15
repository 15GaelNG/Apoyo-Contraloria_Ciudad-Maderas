# CLAVE: Atrasos de casas (resumen del proceso)

Documento completo: `Proceso - Atrasos de casas.md`. Capturas: `capturas\` (24, con nombres descriptivos).
Fuente: videollamada con Silvia Patricia Ramírez, 26/11/2026.

## El proceso en 15 pasos

**A. Diario, de lunes a viernes**
1. En Casas CRM entra a Reportes → **Reporte de clientes en proceso** → EXCEL.
2. Guarda el archivo en `00. ATRASOS CASAS - OOAM\REPORTE DIARIO CRM CASAS\SEMANA dd AL dd\`.
   - Lo descarga a diario porque el reporte solo muestra el estatus *actual*: si el lote avanza, se pierde el dato.

**B. Detección (normalmente el lunes, para la semana anterior)**
3. Pega cada día en la pestaña **C. DIRCTO** del Sheet *ATRASOS - CASAS - SIL*, unas 835 filas. Unas columnas calculadas devuelven el departamento, ATRASO o EN TIEMPO, los días de atraso y el tiempo en proceso en días hábiles.
4. Filtra por departamento (Contraloría, Jurídico, Proyectos/Admon) y por ATRASO.
5. Copia cada lote atrasado a **SEGUIMIENTO [DEPTO]** y verifica a mano el conteo en el **historial** del CRM. Si el lote ya no está en proceso, lo busca en *Reporte de clientes finalizados*.
   - En Jurídico y en Proyectos/Admon revisa cada rechazo y cada corrección por separado.

**C. Montos**
6. Pasa los atrasos a un Excel por departamento con **una fila por persona** de la línea jerárquica. El monto es días × tarifa.
7. Hace una tabla dinámica con el recuento distinto de lotes, para no duplicar.

**D–E. Notificación y justificación**
8. Envía un correo por departamento con el asunto `ATRASOS CASAS PREMIUM | [DEPTO] | DEL dd AL dd`, con la tabla en el cuerpo y el Excel adjunto. El correo da **48 h** para responder; si no hay respuesta, se aplica la multa automáticamente.
9. a 12. Valida a mano cada evidencia que mandan los departamentos:
   - Si está justificado, o hay autorización de DG, no multa.
   - Si no hay respuesta, manda unos 2 recordatorios y luego multa.
   - Las **incidencias** (errores en contratos) se cobran como 1 día.

**F. Registro**
13. Captura cada multa en **DESCUENTOS CH → DESC. ATRASOS CASAS**.
14. Manda una captura por chat a Vireydi, la asistente de la directora, para que dé de alta los descuentos.
15. Capital Humano cita a las personas a firmar y aplica el descuento.

## Reglas clave

**Tiempos permitidos por estatus (días hábiles):**

| Estatus | Días |
|---|---|
| 1 | 3 |
| 2 | Admon 2; Proyectos 5, o 10 si hay estudio topográfico |
| 3 | 15 |
| 4 | 3 |
| 5 | 2, o 3 si es contrato de obra |
| 6 | 10 |
| 7 | 2 |
| 8, 9 y 10 | 1 |

**Multas por día en Casas Premium**, vigentes desde el 1 de agosto:

| Puesto | Monto por día |
|---|---|
| Ejecutivo | $600 |
| Coordinación | $200 |
| Gerencia | $100 |
| Subdirección | $100 |
| Dirección | $100 |

Para OOAM, Terrenos, Upgrade, Memorial y Tickets la tabla es más baja: $200, $100, $40, $40 y $40.

## Hallazgos que no se dijeron en la llamada

- **El Sheet ya calcula el atraso.** Lo manual es la verificación en el historial y todo lo que viene después. Hay que confirmar si esas columnas son fórmulas del Sheet o vienen del sistema.
- **Los mismos datos se capturan en 4 lugares:** Sheet, Excel, correo y DESCUENTOS CH. Es el punto más fácil de automatizar.
- **Las excepciones no están en los datos que vi:** estudio topográfico, contrato de obra, digital o físico. Habría que ver si el CRM las tiene como campo.
- **Hay fechas raras en el reporte** (1900-01-01 y fechas de 2029 a 2031).
- **No mostró** la pestaña ATRASOS ni las de SEGUIMIENTO de Jurídico y de Proyectos/Admon.

La lista de preguntas para Silvia está al final de `Proceso - Atrasos de casas.md`.

## Actualización 27/11/2026 (lectura del Sheet por API)

Estas notas actualizan los hallazgos de arriba:

- **Las columnas calculadas son fórmulas del Sheet**, no vienen del sistema. El CRM ya entrega los días hábiles (columna Y, "TIEMPO EN PROCESO (HÁBILES)"); el Sheet solo resta el plazo que marca la tabla TIEMPOS.
- **Excepciones:**
  - El campo **¿ESTUDIO TOPOGRÁFICO?** sí viene en la descarga, pero vale "SIN ESPECIFICAR" en todos los lotes en estatus 2.
  - **TIPO DE CONTRATO** solo distingue FÍSICO o DIGITAL. "Contrato de obra" no viene en la descarga.
- **Posible error de fórmula en Proyectos.** En las pestañas SEGUIMIENTO, la fórmula toma el índice 51 (ESTATUS CRM) en lugar del 53 (DÍAS DE ATRASO). Para Proyectos siempre da −1, es decir EN TIEMPO. Hoy no tiene efecto: no hay filas reales de Proyectos y ningún lote en estatus 2 pasa de 5 días.
- **El estatus 2 usa un solo plazo de 2 días** para Admon y Proyectos. Por eso hay que revisar el historial para saber qué área tiene el lote.
- **Pestaña ATRASOS:** es la bitácora maestra de multas (lote, puesto, usuario, monto, ID de descuento, estatus en Capital Humano y estatus final).
- **Los filtros del Sheet no afectan la lectura por API**, que lee todas las filas. No hay que quitarlos.
