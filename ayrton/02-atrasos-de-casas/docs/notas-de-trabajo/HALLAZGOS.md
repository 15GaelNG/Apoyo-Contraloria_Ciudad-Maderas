# Atrasos de casas: hallazgos (al 30/11/2026)

Reúne lo que se descubrió al levantar y automatizar el reporte de atrasos de Silvia Patricia Ramírez. Los detalles
técnicos están en `generador/LEEME.md`, `docs/Notas de los manuales.md` y `../micro-pagina/CLAUDE.md`.

---

## 1. El proceso de Silvia, de punta a punta

| # | Qué hace | Dónde | Estado de la automatización |
|---|---|---|---|
| 1 | Baja el reporte EN PROCESO del CRM Casas y lo pega | Sheet «ATRASOS - CASAS - SIL», pestaña **C. DIRCTO** | ✅ Micro página, L–V 9:00 |
| 2 | Hace sus cortes: días contra plazo, por área | Pestañas TIEMPOS y **SEGUIMIENTO** (Contraloría, Proyectos/Admon, Jurídico) | ✅ Cálculo automático |
| 3 | Arma los 4 Excel por departamento | Archivos por área | ✅ Lunes 9:30 (+ REVISAR estatus 2 y REVISAR RECHAZOS) |
| 4 | Manda un correo por área; da 48 h | Gmail | ✋ Manual (decisión) |
| 5 | Recibe aclaraciones y decide qué se multa | **Antes:** pestaña ATRASOS. **Desde agosto:** solo en el correo | ✅ «Dictamen de atrasos» en la micro página (Evaluador) |
| 6 | Registra las multas | DESCUENTOS CH → « DESC. ATRASOS CASAS» | ✅ «Mandar a CH» (por ahora contra la copia de pruebas) |
| 7 | Avisa a la capturista (Vireydi) | Chat | ✋ Manual |

- La pestaña **ATRASOS** era su "evaluador": un renglón por lote y puesto, con COMENTARIOS libres y STATUS FINAL.
  Son 835 filas, de febrero a fines de agosto de 2026.
  - **El 78 % no se multaba** (NO APLICÓ 631, MULTA 120, REVISIÓN 58), casi siempre por "JUSTIFICADO" y sin decir por
    qué. Ese hueco es el que cubre el catálogo J-01 a J-11.
  - Desde agosto no se llena: lo que se justificó y por qué ya no queda registrado en ningún lado.
- Las pestañas **SEGUIMIENTO** siguen en uso: tienen «día de revisión» 30/11/2026. Son su revisión diaria, con notas
  de trabajo, no un evaluador.

## 2. Cómo cuenta los días el CRM (validado)

- **`diasHabiles`** = días hábiles en (entrada, corte].
  - Si el lote entra en **sábado, el lunes no cuenta**; si entra en domingo, sí.
  - Los **asuetos cuentan como hábiles**: se quitan cuando el área los justifica.
  - Validado en **1,003 de 1,003** procesos.
- **Al reconstruir con el historial:**
  - la entrada al estatus es el último movimiento con `procesoNuevo` no vacío y ≠ `procesoAnterior`;
  - los movimientos de un estatus a sí mismo (2→2, 8→8) y los vacíos **no reinician** el conteo;
  - la foto del día se toma a las **9:00**;
  - en las semanas de la pestaña ATRASOS el corte incluye el lunes del correo.
- **`tipoMovimiento`:** 0 avance, 1 rechazo, 2 corrección (regreso después de un rechazo).
  - Es el mismo código en el historial y en el reporte en proceso.
  - El CRM los rotula raro: al 1 le dice "Nuevo" y al 2 "Rechazo".
- **Días acumulados:** confirmado. Un lote atorado sale cada semana con el total; por ejemplo, CPPYUC-SARH-005 lleva
  147 días.
- **Solo se cobran los sobrantes:** si una semana ya se aplicó multa, a la siguiente solo se cobran los días nuevos.
  - Lo resuelve el Evaluador con «Días ya dictaminados» y «Cobrado antes del Evaluador».
  - Antes de dictaminar lotes viejos hay que capturar lo ya cobrado.

## 3. Validación contra lo que hace Silvia

- **Foto del 27/11:** 21 de 21 lotes iguales a la descarga real.
- **Semana del 16 al 20 nov** (Excel real de Contraloría): **12 de 13**. El que no cuadra, ORQH-007, rebotó 5 veces y
  ella lo contó a mano.
- **Pestaña ATRASOS** (131 casos, jun–ago, la mayoría de Liliana): la regla del CRM explica el **80 % sin rebote** y el
  **73 % con rebote**. Ninguna regla alternativa lo hace mejor. Lo que falta son errores de captura o fotos de otro día.
- **Decisión:**
  - se queda la regla del CRM;
  - los lotes que rebotaron se mandan a revisión manual: archivo REVISAR - RECHAZOS y columna «Rebotes» del Evaluador,
    con los días sumando tramos.

## 4. Reglas del proceso (manual CTR-MP04-SP01-MC010 y datos)

| Regla | Detalle | Cómo se aplica |
|---|---|---|
| Plazos | 1: 3 · 2: Admon 2 / Proyectos 5 · 3: 15 · 4: 3 · 5: 2 · 6: 10 · 7: 2 · 8, 9 y 10: 1 | Configuración |
| Estatus 2 | **Simultáneo** (manual MC010; decidido el 01/12/2026): las dos áreas tienen el expediente a la vez y los días no se suman. Solo Proyectos se atrasa, desde la entrada al 2 (5 días; 10 con topográfico). Medido ago–nov: 0 atrasos, igual que Silvia; en serie salían 60 de Administración (1–2 días) que ella nunca mandó | `estatus2.simultaneo = 1`; ya no necesita el historial. `0` vuelve a «en serie» |
| Estudio topográfico | Columna `topografico`: **1 = Sí, 2 = No, 0 = sin especificar**. Con Sí, Proyectos tiene **10 días** | Implementado |
| Contrato de inicio de obra | Estatus 5 con **3 días** y **solo la Dirección de Titulación** (la DA de Jurídico) | Por el comentario del movimiento de entrada al 5 ("CONTRATO DE OBRA, FÍSICO") |
| Estatus 10 (Acuse) | Solo existe en contratos físicos; **Silvia nunca lo multa** | Fuera del reporte. Contraloría del 27/11 bajó de $291,500 a $200,200 |
| Estatus 9 (Firma de RL) | Casi nunca se multa (3 veces en ATRASOS) | Se reporta; pendiente confirmar |
| Tarifas | Vigentes desde el 24/08/2026: Director, Subdirector y Gerente $100; Coordinador $200; Ejecutivo $600. Antes: 50/50/50/100/300 (las del manual) | Tarifas del Evaluador, verificadas contra DESCUENTOS CH |
| Línea por área | Contraloría: Mariela, Irene, Margarita, Gabriela + ejecutivo del lote. Jurídico: solo la DA (Cinthya) + ejecutivo. Admon: Yolanda, Ana Karen, Lizbeth, Carlos Olaf, Maricela (ADMINISTRADOR = tarifa de ejecutivo). Proyectos: Jorge, Moisés, Sandra, Marco, Miguel | «Línea por área» |
| Ejecutivo del lote | `responsableContraloria` / `responsableJuridico` del CRM | Automático |
| Incidencias | Cuentan como 1 día y se multa a toda la línea del área | Alta manual en la página |

## 5. Lo que se encontró en DESCUENTOS CH

- « DESC. ATRASOS CASAS» es una **tabla de Sheets** (Tabla_3), con filtro y **sin fórmulas**.
- Silvia agrega la fila con PROYECTO, ANALISTA, NOMBRE, DEPTO, MONTO, CAPTURISTA, LEYENDA, OBSERVACIONES y LINK CORREO.
  Vireydi llena después # DESCUENTO, NUM EMPLEADO y las fechas.
- **Silvia registra como «INCIDENCIA EN PROCESO DE CASAS PREMIUM (lote)» también los atrasos del reporte.** A veces
  lleva un tabulador dentro del paréntesis.
  - Por eso el duplicado se detecta por **persona + lote + asunto del correo**, sin mirar si dice ATRASO o INCIDENCIA.
  - Así se encontró que AVEH-073 ya estaba registrado.
- **LINK CORREO** = asunto del correo: «ATRASOS CASAS PREMIUM | JURIDICO | DEL 09 AL 13 DE NOVIEMBRE 2026».
- **DEPTO** de Jurídico = «CONTRATACION Y TITULACION».

## 6. Reglas de incidencias encontradas en la pestaña ATRASOS (por confirmar)

- "NO APLICA MULTA, SE NOTIFICA 1ER INCIDENCIA" (34 veces): la **primera incidencia solo se notifica**.
- "SE CONSIDERARÁ LA MULTA PARA EL EJECUTIVO A PARTIR DE LA 3ER INCIDENCIA" (6 veces): hay un **conteo de incidencias por
  persona**.
- El catálogo del Evaluador no las incluye. Si siguen vigentes, hay que llevar ese conteo.

## 7. Lo que se construyó

- **Generador en Python** (`generador/generar_atrasos.py`): los 4 Excel, más REVISAR estatus 2 y REVISAR RECHAZOS. Es
  la referencia y el respaldo.
- **Micro página en Apps Script** («Reportes especiales · Contraloría», dueña auxiliar6datos):
  - descarga diaria; generación semanal; barra de progreso como la del reporte de Bere; estilo de la Bitácora Upgrade;
  - **Dictamen de atrasos:** bandeja por estado, ficha del lote, captura, evidencia en Drive, incidencias y "Mandar a CH";
  - roles ADMIN, ANALISTA y LECTURA;
  - lectura diaria de # DESCUENTO;
  - píldoras con la paleta Nord.
- **Evaluador** (Sheet OM-02, junto con el compañero de auditorías). Es la **base de datos del dictamen**:
  - **una fila por lote**, con los 5 puestos en el mismo renglón;
  - Estado y Siguiente paso; catálogo J-01 a J-11 con evidencia mínima; plazo de 48 h sin inhábiles;
  - días ya dictaminados; «Línea por área»; «Inhábiles»; Ficha del lote; «Bitácora de dictamen».
  - Ya tiene el caso real del 9 al 13 nov y los **18 lotes de la semana del 23 al 27 nov**.

### Decisiones del 01/12/2026 (modelo del seguimiento)

- **Silvia tiene la última palabra:** el catálogo solo sugiere; ella decide (se multa / una parte / se justifica /
  Subdirección), con razón obligatoria en toda decisión. Lo que decide la Subdirección lo captura ella.
- **4 etapas** (lo que hacen las disputas de contracargos y la gestión de casos: estatus = etapa, resolución aparte):
  Por notificar → En respuesta → Por registrar en CH → Cerrado. Sub-etapa, Resolución y Alerta en columnas aparte.
- **Días nuevos:** el CRM vuelve a contar cada semana todos los días desde la entrada al estatus (por eso salieron
  $221,100 el 30/11, con SARH-005 en 149 días). Solo se decide y cobra lo nuevo del mismo tramo; sin días nuevos, el
  caso nace cerrado. El Excel a las áreas sigue igual.
- **Lotes excluidos:** los lotes que ya no se persiguen van a «Lotes excluidos» (con motivo y quién autorizó) y salen
  de todo. *Corrección (01/12, con el histórico del servidor):* SARH-005 **sí** se siguió reportando a Contraloría las 4
  semanas de noviembre (132 → 147 días, ~$150 k por semana) y nunca se cobró. Antes se creía que Silvia la había dejado
  de reportar, porque no aparece en la pestaña ATRASOS después de mayo; esa pestaña dejó de llenarse en agosto.
- **Sin recordatorios de 24 h** por ahora: serían molestos y la mayoría de los atrasos son por fallas de sistema o
  cambios de último momento. Se queda el límite de 48 h hábiles.
- **En el historial de Silvia no hay multas parciales:** 631 NO APLICÓ, 120 MULTA, ninguna por menos días. Por eso
  «Se multa» / «Se justifica» son las opciones principales y «una parte» es secundaria.

## 8. El histórico del servidor (01/12/2026)

Carpeta `\\192.168.16.5\14. dir. contraloria\12. REPORTES GERENTES Y AUDITORAS\00. ATRASOS CASAS - OOAM\REPORTE DIARIO CRM CASAS`
(**solo lectura: nunca se edita ni se borra nada ahí**). Copia local en `historico-servidor\` (fuera de git).

- **`SEMANA …`**: los snapshots diarios del CRM que baja Silvia (24/08 → 01/12). **`CONTRALORIA` / `JURIDICO` /
  `ADMINISTRACION`**: los Excel semanales que mandó a cada área. No traen su decisión (MULTA / NO APLICÓ).
- **Archivos repetidos:** «31 al 04 sep» = copia de «24 al 28 ago», y «21 al 25 sep» = copia de «14 al 18 sep» (mismo
  contenido byte por byte). El bueno del 31 ago está en la carpeta `SEMANA 31 AL 04 SEP 26`. «23 al 27 de octubre -
  Admon» en realidad es del 23 al 27 de **noviembre**.
- **El CRM cambió su exportación el 25/11:** los encabezados vienen recorridos («TIEMPO EN PROCESO (HÁBILES)» trae la
  fecha de avance). `dl` no se afecta (usa la API); si se leen estos Excel, las columnas van por posición respecto a
  «NÚMERO DEL PASO ACTUAL».
- **Generador contra Silvia** (snapshots del servidor → `detectar`/`calcular`): desde octubre, 80 % de sus lotes salen
  igual (lote y días) y solo 3 de 101 no los sacamos. Las diferencias son rebotes que ella cuenta a mano, +1 día en
  agosto y lotes que ella decide no mandar (atrasos de 1–2 días en estatus 8 y 9, Administración en estatus 2).
- **Conciliación completa (01/12/2026, `salidas/Conciliación con Silvia.xlsx`)**, con estatus 9 apagado y estatus 2 simultáneo:
  - **101 coincidencias exactas.** Diferencias: 27 que el sistema saca de más, 12 que le faltan y 33 con otros días.
    De las 72, solo 6 no tienen explicación; están en amarillo, para Silvia.
  - **Silvia no descuenta asuetos:** contó el 16/09, el 12/10 y el 16/11 como hábiles. FESTIVOS se queda vacío.
  - **Corta la semana el viernes:** de los atrasos que solo aparecen el viernes, mandó 20 de 23.
  - **Archivos copiados en el servidor:**
    - CONTRALORIA del 31/08: copia del 24/08 (los dos guardados el 03/09 10:40). El real está en `SEMANA 31 AL 04 SEP 26/`.
    - CONTRALORIA del 21/09: copia del 14/09 (guardada el 21/09 17:42); no hay reporte real de esa semana.
    - CONTRALORIA del 07/09: guardado el 14/09; mezcla números de otras fechas.
  - **Semana del 14/09:** no mandó ningún atraso de 1 día de Contraloría (9 lotes). Coincide con la carta a la gerente (AHUH-153, EUCH-050).
  - **En agosto contaba un día más que el CRM**; después ya no.
- **Reportado contra cobrado (24/08 → 27/11):** Contraloría 100 lote×semana, $1.67 M reportados, **1 cobrado ($1,100,
  MNNH-012)**; Jurídico 44, $82 k, 8 cobrados ($16 k); Administración 2, $0. En la pestaña ATRASOS (feb–ago) los atrasos
  de Contraloría son 455 NO APLICÓ y **0 MULTA**; lo que sí se le cobra son incidencias. De los 1,536 días reportados a
  Contraloría solo 473 eran nuevos.
- **Carta de 1.ª notificación:** plantilla `NOTIFICACION COLABORADOR INCIDENCIA CASAS-Depto.pdf` y una carta llena
  (`CARTAS LLAMADO DE ATENCION\`, 23/09) por AHUH-153 y EUCH-050, «por no realizar la validación de contrato en
  tiempo»: justo dos lotes de 1 día (estatus 8) que no salieron en el Excel de Silvia. La primera vez se manda carta; la
  multa es para la reincidencia. Falta en el sistema como decisión.
- **«Histórico previo»** (pestaña del Evaluador, la carga `evaluador/cargar_historico.py`): 141 lote×semana de lo que
  Silvia reportó. «Días de semanas anteriores» también busca ahí (mismo lote + estatus + entrada al estatus, sacada del
  snapshot de esa semana porque su «ÚLTIMO MOVIMIENTO» a veces es posterior). Resultado: SARH-005 del 23/11 pasa de 147
  a **5 días nuevos**.

## 9. Aprendizajes técnicos (para no repetirlos)

- **El Sheet del Evaluador está en zona America/Los_Angeles.** Una fecha escrita con `new Date(y, m, d)` desde Apps
  Script (zona México) queda **un día antes**. Hay que usar la zona del Sheet.
- **En fórmulas LAMBDA no se puede llamar a un parámetro `n` o `t`:** tapan N() y T() y la fórmula da #N/A.
- **Apps Script carga los `.gs` en orden alfabético:** las dependencias entre módulos se resuelven al usarse, no al
  cargar.
- **Archivos `.html` de Apps Script:** nunca `//` ni `/*` dentro de `<script>` o `<style>`.
- **clasp 3** falla con "Content directory is a symlink" si se corre desde `D:\usuarios` en minúsculas: hay que usar
  `D:\Usuarios`.
- **CRM Casas:** login con un solo intento, 6 s entre peticiones y nunca en paralelo. Es un servidor compartido.

## 10. Pendientes

**Preguntas para Silvia**
- [ ] ¿La foto de la semana es del viernes o del lunes del correo?
- [x] Estatus 2: simultáneo, como dice el manual (01/12/2026). Falta que Silvia lo confirme: en la junta (~min 19) describió un caso en serie.
- [ ] ¿Cuándo se multa el estatus 9 (Firma de RL)?
- [ ] ¿Siguen las reglas de 1.ª incidencia sin multa y multa al ejecutivo a partir de la 3.ª?
- [ ] Si una semana salió JUSTIFICADO, ¿la siguiente se cobra desde el día 1 o solo lo posterior?
- [ ] ¿«ATRASO EN PROCESO…» o «INCIDENCIA EN PROCESO…» en OBSERVACIONES de CH?

**Dudas del Evaluador** (pestaña «Dudas a validar»): J-01/J-02 parcial o total, J-03, quién puede responder,
tarifas de otras líneas (OM-01).

**Puesta en marcha**
- [ ] Conectar el Evaluador y DESCUENTOS CH (por ahora **PRUEBAS**) en Configuración. Cambiar a DESCUENTOS CH real
  cuando se valide; para eso auxiliar6datos necesita permiso de edición.
- [ ] Dar de alta a Silvia en USUARIOS con rol **ANALISTA**.
- [ ] Llenar **Depto CH** y **Núm. empleado** en «Línea por área».
- [ ] Preguntar a Silvia si SARH-005 se sigue persiguiendo (la reporta cada semana y nunca se cobra) y, si no,
  agregarla a «Lotes excluidos».
- [ ] Dos entornos (01/12): crear la copia «Evaluador de atrasos · REAL», limpiarla (`entornos/limpiar_evaluador.py`)
  y conectarla en la página real; en Pruebas correr `instalarPruebas()`, conectar su Evaluador y su CH, y
  reproducir semanas (`entornos/reproducir.py`).
- [x] Histórico desde agosto cargado en «Histórico previo» (01/12, con los Excel del servidor; 0 consultas al CRM).
- [ ] Preguntar a Silvia: atrasos de 1 día en estatus 8/9 y Administración en estatus 2, ¿se reportan? ¿Cómo funciona la
  carta de 1.ª notificación (por persona, por tipo de falta, cada cuánto se reinicia)? ¿Por qué no se cobran los atrasos
  de Contraloría? ¿Puede reenviar los correos de respuesta desde agosto?
- [ ] Correr `evaluador/construir_evaluador.py --limpiar` cuando se dé por bueno, para borrar las pestañas viejas del
  Evaluador.
- [x] Comparar semanas cerradas contra los Excel por área de Silvia (01/12, ver §8).
- [ ] Reconstruir con el historial los días que falten de una semana: ofrecido, no implementado.
- [ ] Hacer commit del repositorio de la micro página: aún no tiene ninguno.
