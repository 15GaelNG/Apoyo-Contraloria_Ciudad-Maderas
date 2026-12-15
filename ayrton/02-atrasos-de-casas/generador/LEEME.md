# Generador de atrasos de casas

Arma los Excel semanales por departamento (formato de Silvia). Los correos siguen siendo manuales.

## Pasos

1. **Cada día (L–V):** `dl casas in-process` (1 petición).
2. **Al cerrar la semana:**
   - Baja el historial de **todos** los lotes con atraso (1 petición por lote). Se usa para el estatus 2, el contrato de
     obra y los rechazos: `dl casas history --lots-file <lotes>.txt --dry-run` y luego, con el sí, `--yes`.
   - Los lotes sin historial salen en REVISAR - RECHAZOS como "sin historial".
3. Corre el generador:
   ```
   "<...>\DISPERSION DE COMISIONES UPGRADE\motor\.venv\Scripts\python.exe" -I generar_atrasos.py --semana 2026-11-23
   ```
   Las salidas quedan en `..\salidas\SEMANA dd AL dd MMM AA\`.

## Reglas implementadas

- **Atraso** = días hábiles en el estatus − días permitidos (`[tiempos]` del config). Solo se reportan Contraloría (4, 8, 9), Jurídico (5), Administración (7) y el estatus 2.
- **Estatus 10 (Acuse de recibido): no se multa** (30/11/2026). Solo existe en contratos físicos y Silvia nunca lo cobra. Con esto, Contraloría del 27/11 baja de $291,500 a $200,200.
- **Contrato de inicio de obra** (`[contrato_obra]`): si el lote entró al estatus 5 con un comentario "CONTRATO (FÍSICO) DE (INICIO DE) OBRA", tiene 3 días y solo se multa al DIRECTOR (la DA, Dirección de Titulación). Necesita el historial.
- **Rechazos** (`[rechazos]`): si el lote tuvo un rechazo o corrección (`tipoMovimiento` 1/2) en su estatus en los últimos 30 días, sigue en el Excel con el conteo del CRM y además sale en `REVISAR - RECHAZOS` con sus movimientos y los días sumando tramos, para revisarlo a mano.
- **Días hábiles** iguales a `diasHabiles` del CRM: días hábiles en (entrada, corte]. Si entra en sábado, el lunes no cuenta. Se validó contra 1,003 de 1,003 procesos.
- **Asuetos:** se cuentan como hábiles, igual que el CRM (`festivos = []`). Si un departamento reclama un asueto, se quita al validar la justificación, como hoy.
- **Semana:** si un lote sale varios días, se queda con el máximo de días de atraso.
- **Estatus 2** (con el historial):
  - Administración cuenta desde que el lote entra al estatus 2 hasta su validación (movimiento 2→2). Tiene 2 días.
  - Proyectos cuenta desde la validación de Admon hasta que avanza o rechaza. Tiene 5 días.
  - Sin historial, el lote va al archivo REVISAR.
- **Lotes excluidos** (`[[excluidos]]`, opcional; en la micro página es la pestaña «Lotes excluidos» del Evaluador):
  lotes que ya no se persiguen. No salen en ningún Excel. Cada uno: `lote`, `estatus` ("" = todos), `motivo`,
  `desde`/`hasta` ("AAAA-MM-DD"; "" = sin límite).
- **Monto** = días de atraso × tarifa del puesto (`[tarifas]`), una fila por persona de `[linea.<DEPTO>]`.
  El EJECUTIVO se llena con `responsableContraloria` / `responsableJuridico` de la descarga.

## Validación contra lo que hace Silvia (30/11/2026)

Se valida reconstruyendo con el historial del CRM; la foto de cada día es a las 9:00.

- **Foto del 27/11:** 21 de 21 lotes iguales a la descarga real.
- **Semana del 16 al 20 nov (Excel real de Silvia, Contraloría):** 12 de 13. El que no cuadra, ORQH-007, rebotó 5 veces y ella lo contó a mano.
- **Bitácora ATRASOS (131 casos, jun–ago, la mayoría de Liliana):** la regla del CRM explica el 80 % sin rebote y el 73 % con rebote. Ninguna regla alternativa lo hace mejor. Lo que falta son errores de captura (p. ej. JACH-074 anotó los días en proceso), filas sin fecha o fotos de otro día.

**Decisión:** se queda la regla del CRM. Los lotes con rechazo o corrección (`tipoMovimiento` 1/2) se mandan a revisar a mano (implementado: `REVISAR - RECHAZOS`).

## Pendiente de confirmar con Silvia

- ~~¿Días acumulados o solo los de la semana?~~ **Confirmado: acumulados** (pestaña ATRASOS, 27/11/2026). Un lote que sigue atorado sale cada semana con el total acumulado: CMCROO-MEZH-124 sale con 2, 7, 12, 17, 22, 27 y 32 días, y su monto es el total por la tarifa. Por eso CPPYUC-SARH-005 lleva 147 días.
  - Si una semana la multa sí se aplicó, a la siguiente **solo se cobran los días sobrantes** (lo confirmó el usuario el 30/11/2026). **Aún no está implementado:** hoy el generador cobra el acumulado completo.
  - Plan: leer la pestaña ATRASOS (solo lectura). Por lote, estatus y misma entrada (ÚLTIMO MOVIMIENTO = fechaAvance), tomar los días ya cobrados (STATUS FINAL = MULTA) y cobrar acumulados − ya cobrados.
  - Falta saber: si la semana anterior salió JUSTIFICADO, ¿se cobra desde el día 1 o solo los días posteriores a lo justificado?
- ~~Coordinador de Contraloría y "ejecutivo" de Administración~~ **Contraloría resuelto:** la coordinación está identificada (bitácora ATRASOS y DESCUENTOS CH, oct 2026). **Administración resuelto:** la línea es la del DIRECTORIO (Yolanda, Ana Karen, Lizbeth, Carlos Olaf y Maricela). El 5.º puesto es ADMINISTRADOR y se cobra a $600. La bitácora ATRASOS dice lo mismo; la multa de jun 2026 en DESCUENTOS CH era de una línea anterior.
- Asuetos: ¿quiere que el Excel ya salga sin ellos o seguir quitándolos por justificación? Hoy se cuentan como hábiles, igual que el CRM.
- ~~Estudio topográfico~~ **Implementado (30/11/2026):** la columna `topografico` es "ESTUDIO TOPOGRÁFICO" en el CRM: 1 = SÍ, 2 = NO, 0 = sin especificar. Con 1, Proyectos tiene 10 días en el estatus 2 (`dias_proyectos_topografico`). Hoy ningún lote en proceso lo tiene (23 finalizados y 12 cancelados sí).
- ~~Contrato de inicio de obra~~ **Implementado (30/11/2026)** con el comentario del historial. Al 30/11, 4 procesos del historial lo tienen; ninguno tiene atraso esa semana.
