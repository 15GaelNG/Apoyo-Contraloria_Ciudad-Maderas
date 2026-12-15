# Arranque del seguimiento de atrasos (plan al 01/12/2026)

La transición de lo que hace Silvia al sistema tiene un objetivo: que el primer lunes le salga **lo mismo que ella
manda**, sin pendientes viejos y con menos trabajo que hoy.

---

## 1. Corte limpio: el sistema arranca con la semana del 30/11 al 04/12

- **Todo lo anterior se queda en el mundo de Silvia.** Lo que mandó del 24/08 al 27/11 vive solo en «Histórico
  previo» (141 lote×semana). Sirve para que los **días nuevos** salgan bien: SARH-005 sale con 5, no con 147.
- **No se cargan semanas viejas como pendientes.** Sus respuestas están en el correo y su resultado en DESCUENTOS CH,
  que se registra con 2 o 3 semanas de retraso. Si alguna semana vieja tiene que entrar (en Pruebas, o por error), se
  cierra contra CH con `entornos/cerrar_historico.py`: «Silvia (histórico)», sin contar como decisión del sistema.
- **La primera semana real** la genera sola la tarea del lunes 07/12 a las 8:30, con las descargas diarias del Real.

## 2. Que salga lo que Silvia manda (medido, no supuesto)

Generador contra sus Excel, semanas del 28/09 al 23/11, por estatus:

| Área · estatus | Sacamos | Silvia lo mandó |
|---|---|---|
| Contraloría · 4, 8 | 76 | 69 (91 %) |
| Jurídico · 5 | 41 | 36 (88 %) |
| Administración · 7 | 2 | 2 |
| **Contraloría · 9 (Firma de RL)** | 28 | **2 (7 %)** |
| **Administración · estatus 2** | 16 | **0** |

**Reglas nuevas (01/12/2026, en la configuración, reversibles):**
- el estatus 9 no se reporta (desde agosto: 41 lotes con atraso, ella mandó 3 y ninguno está en DESCUENTOS CH; ver
  `salidas/Estatus 9 - casos para Silvia.xlsx`);
- el estatus 2 es **simultáneo**, como dice el manual (`simultaneo = 1`): solo Proyectos se atrasa, desde la entrada al
  2. Así salen 0 atrasos en el 2 de agosto a noviembre, igual que Silvia. Sustituye al parche `reportar_admon = 0`,
  que solo aplica si se vuelve a «en serie».

**Efecto:** desde octubre, los lotes «de más» bajan de 51 a 13 y los que Silvia manda y el sistema no saca se quedan
en 3. Las 13 diferencias que quedan son rebotes que ella cuenta a mano o días de diferencia. El sistema los marca y
el timeline del lote los explica.

## 3. Menos trabajo para Silvia, paso por paso

| Antes | Con el sistema |
|---|---|
| Arma el Excel, la tabla dinámica y el correo a mano | «Crear borrador»: el correo con la tabla por lote, puestos y montos ya en el cuerpo (el Excel adjunto es opcional) |
| Lee cada respuesta y decide de memoria | «Capturar la respuesta del correo»: una captura por correo, aunque cubra varios lotes. Luego «Dictaminar», con la sugerencia ya calculada |
| Persigue los que no respondieron | «Revisar y confirmar»: los vencidos sin respuesta en un clic |
| Copia fila por fila a DESCUENTOS CH | «Mandar a CH»: un botón; los lotes pasan a Cerrados |
| No queda registro de por qué no se multó | La razón es obligatoria y queda en la bitácora |

## 4. Orden del arranque

| # | Qué | Quién | Estado |
|---|---|---|---|
| 1 | Copia del original OM-02 → PRUEBAS (`1RcXHN…`); el original (`1Cbyi92…`) queda como REAL. Código invertido y publicado (Real @28, Pruebas @6) | Usuario + Claude | Hecho (01/12) |
| 2 | `limpiar_evaluador.py --hoja 1Cbyi92… --si` (sin renglones de prueba, con histórico; conserva las pestañas del compañero) | Claude | Hecho (01/12): 0 renglones, histórico con 141 |
| 3 | Configuración: Real → `1Cbyi92…`; Pruebas → `1RcXHN…` | Usuario | Pendiente |
| 4 | Ensayo en Pruebas: semanas del 16 y 23/11, borrador, captura en grupo, dictamen, CH (contra PRUEBAS) | Usuario | En curso |
| 5 | Preguntar a Silvia: estatus 9 y Admon en estatus 2 (confirmar las reglas), lotes en dos estatus la misma semana (ADNH-035), SARH-005 | Usuario | Pendiente |
| 6 | **Marcha en paralelo** con las semanas del 30/11 y del 07/12: ella con su proceso, el sistema con CH → PRUEBAS | Usuario + Silvia | Desde el lunes 07/12 |
| 7 | Comparar: lotes, montos, sugerencia contra decisión, tiempo invertido | Claude | Al cerrar cada semana |
| 8 | Arranque formal: CH real, Silvia ANALISTA, Depto CH / Núm. empleado, Vo. Bo. de la Subdirección | Usuario | Después del paso 7 |

## 5. Lo que necesitamos de Silvia en la marcha en paralelo

- Que te copie las respuestas de las áreas, o que capture ella misma en la página.
- Unos 15 minutos para dictaminar en la página la semana del 30/11.
- Confirmar las dos reglas de la sección 2.
