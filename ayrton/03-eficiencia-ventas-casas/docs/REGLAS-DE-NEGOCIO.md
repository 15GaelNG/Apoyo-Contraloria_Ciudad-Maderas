# Reglas de negocio: Reporte de eficiencia de casas

Todas las reglas que conocemos, con su fuente:
- **[V]**: el video de capacitación del 26/11 (1:17–1:39).
- **[M]**: el `MANUAL REPORTE DE EFICIENCIA CASAS.pdf` del servidor (29 páginas).
- **[D]**: deducida de sus reportes de enero a abril (no está escrita en ningún lado).

Al final de cada regla dice si el motor (`motor/`) ya la aplica: ✅ sí, 🟡 en parte, ⬜ no.

## 1. Qué mide y cuándo se entrega

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 1 | Mide si cada comisionista (asesor, coordinador, gerente, subdirector, director regional) **generó o no ventas** en el mes. No hay meta: la columna dice «NO SE HAN ESTABLECIDO METAS» | V, M | ✅ |
| 2 | Es **mensual y a mes vencido**: el de junio se hace en agosto, porque los trámites de casas tardan | M | — |
| 3 | Se entrega en los **primeros tres días del mes** | M | — |
| 4 | Lo hace el analista de bases de datos. Se trabaja sobre el reporte del mes anterior como machote | M | — |

## 2. Qué ventas entran

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 5 | Las ventas salen del **Reporte trimestral** del CRM Casas, filtrado del día 1 al último del mes, con todos los estatus | V, M | ✅ con en proceso + finalizados + cancelados (cuadra igual) |
| 6 | Cuenta la **fecha de apartado**, no la de alta ni la de firma | V, M | ✅ |
| 7 | Los pre-procesos de 2025 que TI migró el **21/03/2026** no cuentan (su primer movimiento es de 2025) | D | ✅ 99 de 101 confirmados |
| 8 | **Ventas compartidas:** un renglón por asesor. En # ASESOR va el número de asesores; «SIN ASIGNAR» se cambia por 1 | M | ✅ con las líneas `esLineaCompartida` |
| 9 | Una venta que Comercialización pide considerar en un mes **no se cuenta en otro** | M | ⬜ requiere la retroalimentación |

## 3. Estatus y montos

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 10 | Estatus del expediente: **APARTADO** (en proceso), **CONTRATADO** (FINALIZADO se cambia por CONTRATADO) o **CANCELADO** | M | ✅ |
| 11 | En el video dice que es contratado al llegar al estatus 10 (digital) u 8 (físico). El manual y los datos usan FINALIZADO | V | ⚠️ manda el manual |
| 12 | Lo que está en proceso **no es venta todavía**: va en «monto en proceso», no en «monto contratado» | V, M | ✅ |
| 13 | **Monto** = total construcción + aditivas de la orden de compra. No se cuenta el adeudo del terreno («es lo que se comisiona») | V | ❓ El motor usa F5 (sin terreno), pero en sus reportes de enero a abril el MONTO COMISIONABLE es el precio total **con terreno** (F11). El «86/87» se midió contra su columna PRECIO TOTAL/PRECIO CASA, no contra el monto. Ver HALLAZGOS §11 y pregunta 20 |
| 14 | Si es **CASA + LOTE**, el monto es el precio final (casa + lote) | D (fórmula del machote) | ✅ |
| 15 | MONTO COMISIONABLE = MONTO VENTA ÷ # ASESOR | M | ✅ |
| 16 | Apartado → monto en proceso; Contratado → monto contratado; Cancelado y Sin ventas → 0 y 0 | M | ✅ |
| 17 | **Con modelo** = 1 si tiene superficie de construcción y está apartado o contratado; **sin modelo** = 1 si no tiene superficie y está apartado | M | ✅ |
| 18 | TIPO DE VENTA: `casa` = 2 en el CRM → CASA + LOTE | D | ✅ 97 % |

## 4. Plantilla de comisionistas

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 19 | La **lista de usuarios** se baja el **día 1 del mes siguiente** y otra vez al armar el reporte | M | ✅ estado reconstruido al día 1 |
| 20 | **Filtro:** tipo CASAS y CASAS-TERRENOS (incluye zona fronteriza y Estados Unidos), rol asesor y sus variantes (FACTOR HUMANO, SIMBÓLICO…), estatus Activo y **Nuevo usuario** | M | 🟡 sobran ~140 y faltan ~65 al mes |
| 21 | **Sin ventas:** los de la plantilla que no aparecen en las ventas. Van con «Sin ventas» y montos en 0 | M | ✅ |
| 22 | Si un asesor **ya está inactivo** pero vendió en el mes, la venta cuenta y se le suma a su coordinador, gerente y subdirector, que siguen activos | V | ✅ |
| 23 | Datos del asesor (tipo, estatus, sede, alta, puesto) con BUSCARV en la lista de usuarios | M | ✅ |

## 5. Línea de ventas

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 24 | La línea (coordinador, gerente, subdirector, director) es la **de la fecha de apartado**. Si el asesor tuvo 2 jefes en el mes, cada venta va con el jefe de ese momento | V, M | ✅ la trae la venta |
| 25 | **Coordinador «SIN ESPECIFICAR»:** si el vendedor tenía puesto de coordinador en la fecha de apartado, se pone él mismo como coordinador | M | ✅ |
| 26 | Lo anterior también aplica si era gerente, o asesor con gente a su cargo | D | ✅ 81–93 % |
| 27 | En Casas, los coordinadores pueden vender **como asesores**. En la pestaña ASESORES, la columna «control» dice si cada venta fue como asesor o como coordinador | M | ⬜ |
| 28 | El **director regional** debe ser uno de una lista fija; si sale otro, se corrige la línea | M | ⬜ usar el directorio |
| 29 | Errores de registro (un asesor como jefe de otro asesor) se piden aclarar a Comercialización y van en OBSERVACIONES | M | ⬜ se pueden detectar solos |

## 6. ¿Aplica evaluación?

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 30 | **Nuevo ingreso:** alta en CRM en el mes | M | ✅ |
| 31 | Lo anterior también incluye las altas **posteriores** al mes (el reporte se arma semanas después) | D | ✅ |
| 32 | **Cambio de puesto en el mes:** se consulta en el reporte **«Asignación de cartera»**, columna K (filtro «26-06-») | M | 🟡 con el historial; ~9 de 12 |
| 33 | **Cambio de estatus en el mes** (activo / inactivo): el mismo reporte, columna I | M | 🟡 con el historial |
| 34 | **Asesor simbólico:** por su rol en la lista de usuarios | M | ✅ |
| 35 | **Cambio de producto en el mes** (por ejemplo, de OOAM a Casas): solo se ve en el historial; casi siempre lo avisa Comercialización | M | ⬜ se puede con `tipo` del historial |
| 36 | Si quien vendió **era coordinador y la venta se canceló** → NO APLICA | M | ⬜ |
| 37 | La columna APLICA/NO APLICA de BASE es solo para el asesor | M | ✅ |

## 7. ¿Generó ventas? y pestañas

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 38 | **¿GENERÓ VENTAS?** = SÍ si tiene trámites en proceso o contratados (el apartado cuenta); NO si no; NO APLICA según la sección 6 | M, D | ⬜ (pestaña ASESORES) |
| 39 | **Glosario:** SI VENTA · NO VENTA · NO APLICA · DESACTIVADO (bajas en CRM) · SI VENTA / CANCELACIÓN (vendió y se canceló) | D (pestaña GLOSARIO) | ⬜ |
| 40 | Columna V de ASESORES: 1 si no generó ventas **pero es coordinador**; 0 en los demás | M | ⬜ |
| 41 | Pestañas **ASESORES, COORDINADORES, GERENTES y SUBDIRECTORES** con tablas dinámicas sobre BASE: montos en proceso y contratado, total, con y sin modelo, trámites | V, M | ⬜ |
| 42 | **COORDINADORES:** ventas compartidas con otro coordinador, ventas generadas «como asesor» y número de asesores a cargo (recuento distinto) | M | ⬜ |
| 43 | **TABLAS:** generaron / no generaron, en números y **porcentajes** (DG y DA siempre piden porcentajes); por sede (de mayor a menor), por director regional, por coordinador, por gerencia y por subdirección. Los totales de cada tabla deben coincidir entre sí | V, M | ⬜ |
| 44 | Pestaña RESUMEN + GRÁFICOS (volumen). Antes de enviar se ocultan «Tablas de gráficas + Info» y ASESORES | M | ⬜ |

## 8. Validación de plantilla (otro entregable)

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 45 | Con la lista de usuarios activos de Casas, se arma la línea jerárquica de cada asesor y se valida que el **tipo** sea congruente en toda la línea | M | ⬜ |
| 46 | Se valida el **mínimo y máximo de comisionistas a cargo** por puesto (pestaña CONTEO; la tabla está en el manual como imagen) | M | ⬜ |
| 47 | Si no se cumple o hay inconsistencias → aclaración con Comercialización | M | — |

## 9. Envío y retroalimentación

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 48 | Se mandan el reporte de eficiencia **y** la validación de plantilla a Comercialización, con copia a Contraloría (los contactos están en el manual, pág. 29) | M | — |
| 49 | Respuesta en **una semana como máximo**. Si no contestan o dicen que están de acuerdo, las cifras quedan aceptadas | M | — |
| 50 | Comercialización contesta asesor por asesor (comentarios con glosario) y Silvia los pega en las columnas de comentarios. Puede haber varias rondas (COMENTARIOS … 2) | V, M | ⬜ |
| 51 | Después del mensual se actualiza la **comparativa trimestral** en `13. ANALISTAS BBDD` | M | ⬜ |

---

## Lo que esto cambia

- **Silvia no omitió tanto.** Casi todo está en el manual. En el video lo recorrió rápido («no me lo sé muy bien»), pero
  dijo las reglas 1, 6, 12, 13, 22, 24 y 43.
- **Solo hay 6 reglas que no están escritas** (7, 14, 18, 26, 31 y el detalle de 39). Salieron de comparar con sus
  reportes.
- **«Asignación de cartera» no es una fuente nueva** (reglas 32 y 33): es el Excel de **Usuarios › Historial usuarios**
  del CRM Terrenos (manual págs. 5 y 11; capturas `capturas/manual_p6.png` y `capturas/manual_p12.png`). Trae las
  columnas MOVIMIENTOS ESTATUS (I), JEFE DIRECTO (J) y PUESTO (K) con su fecha. No tenemos ese panel; lo reemplaza
  `dl crm user-history`, con los mismos datos. Los ~15 casos que no cuadran no se deben a que falte una fuente.
- **La plantilla (regla 20) dice «Activo y Nuevo usuario».** En el historial no hay un estatus «Nuevo usuario», solo
  Activo, Inactivo, Inactivo comisionando y Con contraseña provisional. Falta confirmar a qué equivale en la lista.
- **El manual describe un segundo entregable: la validación de plantilla** (reglas 45–47). No lo teníamos en el alcance.

## 10. Agregadas por los videos del 27/08 y 18/09 (detalle en `HALLAZGOS.md` §10)

| # | Regla | Fuente | Motor |
|---|---|---|---|
| 52 | No entran los lotes de condominios exclusivos | V | ⏳ por revisar si el reporte los trae |
| 53 | Pestañas = suma de MONTO EN PROCESO + CONTRATADO (comisionable) de la BASE; # asesores = recuento distinto | V + M (100 % en abril) | ✅ |
| 54 | SEDE = sede + grupo (GRUPO A/B) | V + M | ✅ |
| 55 | DR por tabla subdirector → DR (7 DR) | V + M | ✅ `tabla_dr.py` |
| 56 | Con modelo y en proceso sin corrida: precio de lista = (sup × $/m² + metodología) × 1.6305 | V | ❓ pregunta 19 |
| 57 | En la retroalimentación: canceladas → BASE en 0; ventas de otro mes se pasan al mes real y se borran del otro; tipo NORMAL → no aplica salvo autorización | V | ➖ manual (retro) |
| 58 | Solo se toman los comentarios de los archivos de Comercialización, nunca sus archivos | V | ➖ manual (retro) |

V = video · M = medida contra sus reportes.
