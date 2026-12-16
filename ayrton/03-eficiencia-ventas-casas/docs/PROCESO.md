# Proceso: Reporte de eficiencia de casas

**Fuente:** la junta del 26/11/2026 con Silvia, de **1:17:21 a 1:34:20** del video (la transcripción está en Descargas).
Los cuadros del video están en `capturas/ef_*.png`. Los Excel de enero a abril están en `historico-servidor/` (copia del
servidor; el original no se toca).

## Para qué sirve

- Saber si la línea de ventas (asesor, coordinador, gerente, subdirector y director regional) **generó ventas en el
  mes** y si seguía **activa**.
- Se usa para el premio de **centenarios**, para ver quién vende más y para comparar el rendimiento por sede.
- Lo reciben DG y DA, sobre todo en **porcentajes**.

## Cada cuánto

- Es **mensual**, pero se entrega por **trimestre**, con unos 3 meses de rezago.
- Al 26/11 Silvia estaba haciendo julio, agosto y septiembre. En el servidor solo hay enero a abril.
- Le toma **3 o 4 días por mes**, más la retroalimentación con Ventas.

## Cómo lo hace hoy

1. **CRM Casas → Reportes → Reporte trimestral** (`casasmaderascrm.gphsis.com/reportes/Reportes/reporteTrimestral`).
   - Activa el filtro **por fecha de apartado**, pone el rango del mes y Estatus = **TODOS**, y lo exporta a Excel.
   - Columnas: ID proceso, ID lote, lote, condominio, proyecto, ID cliente, cliente, precio del lote, superficie de la
     casa, etc.
2. Pega lo descargado en la pestaña **BASE** del Excel del mes.
3. **Monto comisionable** (lo que el reporte no trae): lo captura a mano lote por lote.
   - Sale de **Documentación → Orden de compra (completo)**, apartado III, **«Total Construcción + Aditivas»**.
   - No cuenta el adeudo del terreno, porque ese ya se pagó.
   - Silvia lo señaló como **lo primero que hay que automatizar**.
   - Una venta compartida se divide entre el número de asesores (columna «# ASESOR»).
4. **Para cada persona, una por una:**
   - Si la venta es del mes. La fecha de apartado manda: una venta de mayo no cuenta en abril.
   - **Quién era su jefe en la fecha de apartado.** Si un asesor tuvo dos gerentes en el periodo, cada venta cuenta
     para el gerente que tenía en esa fecha.
   - Si seguía activo. Un usuario hoy inactivo que vendió en el mes sí cuenta, y la venta también se le cuenta a su
     coordinador, subdirector y director.
   - El estatus del proceso: **contratado** es el estatus 10 en digital y el 8 en físico; lo demás es «en proceso».
   - Lo consulta en **CRM Terrenos → Usuarios → Consulta** y **Usuarios → Historial usuarios**, que tiene cada cambio de
     puesto y de jefe directo con su fecha. El directorio que manda Ventas a veces tarda una semana en actualizarse.
5. **Pestañas por puesto:** ASESORES, COORDINADORES, GERENTES y SUBDIRECTORES, con ¿Generó ventas? y la meta.
6. **Tablas dinámicas (pestaña Tablas):**
   - asesores con y sin ventas;
   - por glosario;
   - por sede, del mayor al menor;
   - por director regional;
   - coordinadores, gerencias y subdirecciones con y sin ventas;
   - monto en proceso contra monto contratado.

   Los totales tienen que cuadrar entre tablas («tiene que coincidir 59 con 59»).
7. **Retroalimentación con Ventas:**
   - Se manda por correo.
   - Ventas regresa sus archivos con comentarios: «agrega este, que acaba de ingresar», «éste no va porque se
     canceló».
   - Contraloría los pasa con copiar y pegar a COMENTARIOS 1 y 2.
   - Los lotes que Ventas pide sumar van en «LOTES AGREGADOS EN CADA MES».

## Reglas que se ven en los archivos

- **NO APLICA** por: nuevo ingreso, cambio de puesto o de estatus en el mes, asesor simbólico, comisionista tipo
  NORMAL, ser coordinador (en la pestaña de asesores) o no tener asesor especificado.
- **Glosario de Comercialización:** SI VENTA, NO VENTA, NO APLICA, DESACTIVADO, SI VENTA / CANCELACIÓN.
- Una **venta cancelada** no cuenta.
- Una venta ya contada en un mes no se vuelve a contar.
- **Meta:** todos dicen «NO SE HAN ESTABLECIDO METAS». Silvia dijo que en casas sí maneja una y que lo iba a revisar.

## Fuentes para automatizarlo

| Dato | Fuente | Estado |
|---|---|---|
| Ventas del mes por fecha de apartado, todos los estatus (02/12, comparado contra las descargas reales del Reporte trimestral) | `13. ANALISTAS BBDD\07. JULIO\06. CASAS PREMIUM\ESTATUS PROCESOS CASAS - ENE_JUL_2026.xlsx`, pestaña **CONCENTRADO**: las descargas del Reporte trimestral de enero a julio juntas (1,879 procesos con ID PROCESO). Copia en `historico-servidor/` | **Se reproduce con `in-process` + `finished` + `cancelled` filtrados por `fechaApartado`.** Coinciden exacto, proceso por proceso, enero, febrero, abril, junio y julio. En mayo sobran 2. En marzo sobran 107: 101 tienen `fechaApartado` = **21/03/2026** (un sábado) y siguen en el paso 1, y 6 son del 30/03 en el paso 14. Ninguno aparece en el trimestral en ningún mes. Parece una carga masiva con fecha 21/03 posterior a la descarga de Silvia; hay que confirmarlo. Conclusión: el Reporte trimestral no hace falta. |
| (anterior) Ventas del mes | CRM Casas → Reporte trimestral (**no tenemos acceso**) | **Alternativa probada el 02/12 con marzo:** `in-process` + `finished` + `cancelled` filtrados por `fechaApartado` (formato `aaaa/mm/dd`; `fechaApartadoReal` no sirve) dan **258 de las 265** ventas de Silvia. Sobran **132**: en su mayoría están en el paso 1 o «Selección de modelos», son físicos, tienen el estado «SIN ESPECIFICAR» y 80 están cancelados. Ninguno comparte lote con su BASE. Sin el Reporte trimestral no se sabe con qué regla los deja fuera; hay que preguntarle a Silvia o conseguir una exportación de marzo. |
| Plantilla: alta, puesto, tipo, sede, estatus y líderes | `dl crm users` (Usuarios → Consulta) | **Listo** (02/12). Cruzó el 100 % de los IDs de marzo y la fecha de alta coincide en 949 de 950. |
| Cambios de puesto y de jefe con fecha | CRM Terrenos → Usuarios → **Historial usuarios** | **Falta en el Downloader.** Se necesita un HAR. Con esto se puede saber el jefe en la fecha de apartado, también en meses pasados. |
| Total Construcción + Aditivas | **Corrida del sistema** (`dl casas documents` + `dl casas files --document "CORRIDA CASAS"`): celda **F5** = precio casa (construcción + aditivas), **G5** = aditivas, F11 = total | **Validado el 02/12** con 20 lotes de marzo: 16 tienen corrida del sistema y en los 16 F5 = «PRECIO CASA» de Silvia al centavo; G5 = «ADITIVAS» en 15. En ARIH-064 Silvia puso 945,719.42 contra 181,515.75 de la corrida, aunque el precio casa sí cuadra: posible error de captura. Los otros 4 (ESMH-138, SPEH-022, HIGH-045, LAVH-018) no regresaron documentos, quizá por estar cancelados. Respaldo: la OC en PDF, solo si no hay corrida. Los archivos SYSTEM no abren con openpyxl; se leen del XML. |

## Preguntas abiertas

1. **¿Qué es «generó ventas»: apartado o contratado?** Silvia dijo «no se les considera como ventas hasta que sea
   contratado», pero el reporte separa «monto en proceso» de «monto contratado» y marca SÍ GENERÓ VENTAS también en
   procesos que no están contratados.
2. **Meta de casas:** ¿existe y dónde está?
3. Una venta apartada en el mes y **cancelada después**: ¿se quita del mes en que se apartó?
4. ¿Hay **manual**? Silvia iba a preguntar.
5. ¿Qué meses faltan por entregar (mayo a septiembre)? ¿Se arranca con octubre?
