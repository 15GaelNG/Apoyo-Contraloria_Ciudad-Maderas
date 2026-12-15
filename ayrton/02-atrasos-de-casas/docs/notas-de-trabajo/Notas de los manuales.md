# Notas de los manuales oficiales (30/11/2026)

- `CTR-MP04-SP01-MC010 REPORTE ATRASOS CASAS.pdf`: Manual de procedimiento, Atrasos Casas. Gerencia de Trámites Especiales, Rev. 00, 22 p.
- `CTR-MP04-SP01-MC014 REPORTE ATRASOS OOAM.pdf`: Manual de procedimiento, Atrasos OOAM. Rev. 00, 13 p.

Los dos los escribió y los ilustra **Liliana Jazmín Martínez Canseco** (analista.contraloria5), que hacía el proceso antes que Silvia. Sus ejemplos son de abril a julio de 2026.

## Atrasos Casas: lo que confirma

- **Responsable y entrega:** el analista de bases de datos, cada semana; se entrega el lunes a todas las áreas.
- **Tabla de plazos:** es la misma que TIEMPOS. 1: 3 · 2: Admon 2 / Proyectos 5 · 3: 15 · 4: 3 · 5: 2 · 6: 10 · 7: 2 · 8, 9 y 10: 1.
- **Cálculo:** "tiempo en proceso" del CRM − plazo = días de atraso. Si es mayor que 0, es ATRASO. Es justo lo que hace el generador.
- **Topográfico:** con estudio topográfico, **Proyectos** tiene 10 días. Confirmado: es solo para Proyectos.
- **Incidencias:** avisa la gerencia de Contraloría Contratos por correo y se cobran aparte. Coincide con lo que dijo Silvia.
- **Lo que no cambia:** correo semanal por área con tabla y 48 h para responder; DESCUENTOS CH; Comercialización se descuenta desde el CRM, en Préstamos, tipo 128.

## Atrasos Casas: lo nuevo o lo que contradice

1. **Estatus 2: el manual dice que es SIMULTÁNEO.** Textual: "ambas tienen el expediente en su panel al mismo tiempo; el tiempo no se suma".
   - Según eso, Proyectos contaría desde que el lote **entra** al estatus 2, no desde que Admon valida.
   - El generador hoy lo trata **en serie**, como lo hizo Silvia en la llamada (min. ~19: "Admon validó del 21 al 22… proyectos del 22 al 26").
   - **Preguntar a Silvia cuál aplica hoy.**
2. **Contrato de inicio de obra (estatus 5):**
   - Tiene 3 días y **un solo responsable, la Dirección de Titulación**.
   - **Se reconoce por el comentario del movimiento en el historial**. El ejemplo del manual dice: "CONTRATO FÍSICO DE INICIO DE OBRA…" en el movimiento al estatus 4.
   - **Implementado (30/11/2026)** en el generador y la micro página (comentario del movimiento de entrada al 5).
3. **"Si el contrato es digital, una vez que se da el estatus 9, el proceso se finaliza."**
   - El estatus 10 (Acuse de recibido) solo existe en contratos **físicos**.
   - En la práctica Silvia no multa el 10 (ver la comparación del 16 al 20 nov y la bitácora ATRASOS).
4. **Tarifas del manual: $50 / $50 / $50 / $100 / $300.** Son las de **antes** del 1/ago/2026. Las vigentes son las de AUT DG: 100 / 100 / 100 / 200 / 600.
5. **Directorios del manual (viejos):**
   - Contraloría tenía 3 coordinadores: Brandon Mendoza, Carlos Andrés Morales y Gabriela Hernández.
   - Jurídico tenía coordinador: Fernando Zamora.
   - El ejecutivo aparece como "REVISAR USUARIO" en Contraloría y Jurídico: se confirma lote por lote.
6. **Comercialización (+15, +45, finalizados con penalización):** es otro subproceso, con prórrogas por Subdirección, DC/DR o DG.
   - Se calcula desde la **fecha de apartado**.
   - Tiene su machote en `\\192.168.16.5\contraloria\SOLICITUDES\1.7 CONTRALORIA TERRENOS - CASAS\10. ATRASOS CASAS\` (sí tenemos acceso; hay carpetas por mes).
   - **Fuera del alcance actual.** La carpeta `PENALIZACIONES OTROS DEPARTAMENTOS` está vacía.

## Atrasos OOAM (resumen; módulo descartado por orden de la jefatura, 03/12/2026)

- **Otro sistema:** `https://administracion.ooam.com.mx/`, con login de usuario o Google, en Reportes ventas → Reporte expedientes. Se descarga **un archivo por proyecto, cada día**.
- **Solo se revisan dos pasos:**
  - Paso 4, Validación de expediente: **Contraloría, 24 h**.
  - Paso 5, Validación de enganche: **Administración (OOAM), 48 h**.
- **Detección:** el lote tiene que aparecer en el mismo paso dos días seguidos; luego se revisa el *Timeline* del lote (paso anterior → movimiento del área).
- **Entrega:**
  - Administración y Contraloría: cada semana, los **miércoles**, aunque no haya atrasos.
  - Ventas: cada mes, a mitad de mes, solo informativo. Lotes en Integración de expediente; Ventas tiene 100 días desde el apartado.
- **Hoy los atrasos de OOAM no se multan** ("aunque actualmente los atrasos no son penalizables…").
- **Para automatizarlo** haría falta una fuente nueva en `dl` para el portal de OOAM.
