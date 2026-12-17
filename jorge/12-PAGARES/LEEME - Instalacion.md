# Captura Tickets PV — Instalación (unos 10 minutos)

Libro nuevo de Google (nativo) donde se captura cada ticket **una sola vez**. Arma los renglones
listos para pegar en **TICKETS-POSTVENTA 2026** y en **CONTROL Y SEGUIMIENTO DE PAGARÉS**.
Los archivos .xlsx originales **no se tocan**.

## 1. Crear el libro
1. En Drive: **Nuevo › Hojas de cálculo de Google › Hoja de cálculo en blanco**.
2. Nómbrala: `Captura Tickets PV`.

## 2. Pegar el código
1. En el libro: **Extensiones › Apps Script**.
2. Verás un archivo `Código.gs`. Borra lo que trae y pega el contenido de **`Codigo.gs`**.
3. Botón **+** (junto a "Archivos") › **Secuencia de comandos** › nómbralo `Parser` › pega **`Parser.gs`**.
4. **+** › **Secuencia de comandos** › `Pegado` › pega **`Pegado.gs`**.
5. **+** › **Secuencia de comandos** › `Datos` › pega **`Datos.gs`**.
6. **+** › **HTML** › nómbralo exactamente `Captura` › pega **`Captura.html`**.
7. Guarda (ícono de disquete).

## 3. Configurar (solo la primera vez)
1. Regresa al libro y **recarga la página** (F5). Aparece el menú **📋 Captura**.
2. **📋 Captura › ⚙ Configurar libro** › autoriza los permisos (cuenta de la empresa › Permitir).
3. Se crean 4 pestañas:
   - **PARA TICKETS PV** y **PARA CONTROL**: aquí caen los renglones.
   - **LISTAS**: 863 condominios con su clave de lote, y las listas de tipos, motivos, sedes y personas. Se pueden editar.
   - **USUARIOS**: **llena el correo** de cada persona junto a su nombre corto y su nombre completo.
4. **Comparte el libro** con el equipo de Contraloría (Editor).

## 4. Uso diario
1. **📋 Captura › ➕ Nuevo ticket**.
2. En el helpdesk abre el ticket (**Detalle del ticket**) › **Ctrl+A, Ctrl+C** › pégalo en el **cuadro azul**.
   Llena folio, asunto, fecha, prioridad, tipo, agente, condominio, lote y titular. Si es pagaré, también motivo, sede, responsable y colaborador.
   - Si es pagaré: busca al cliente en BI, copia su **renglón completo** y pégalo en el **mismo cuadro azul**. De ahí sale la **referencia** y se compara el lote.
   - **Confirma lo amarillo.** Lo que tú escribas nunca se sobrescribe, salvo que pegues un ticket con otro folio: ahí la ventana empieza de cero.
   - Si el lote de BI y el del ticket no coinciden, sale un aviso y no se llena nada de BI.
3. Llena lo demás (la mayoría son listas) › **Guardar y capturar otro**.
   - Si el tipo es **SOLICITUD DE PAGARE**, aparece la sección del pagaré y el renglón también va a **PARA CONTROL**.
   - Si el folio ya existe o falta algo, la ventana lo dice y **no guarda**.
4. **Pegar en los archivos reales** (una vez al día, o cuando se acuerde):
   - **📋 Captura › 👁 Ver solo pendientes de pegar**.
   - ⚠️ **Pega siempre con Ctrl+Shift+V** (solo valores), nunca con Ctrl+V. Así se conservan los chips, colores,
     bordes y formatos de fecha que las filas vacías del archivo real ya tienen. Con Ctrl+V se reemplazan por los de este libro.
   - Antes de pegar, quita los filtros del archivo real para que no caiga nada en filas ocultas.
   - En **PARA TICKETS PV**: copia **A:I** › **Ctrl+Shift+V** en Tickets PV, columna A de la primera fila vacía.
     Luego copia **L:T** › **Ctrl+Shift+V** en la columna **L** de esa misma fila.
     ⚠️ **No copies J ni K** (en gris): en el archivo real tienen fórmulas. La J (DÍAS) aquí se calcula igual (`=H-I`), solo para consulta.
   - En **PARA CONTROL**: copia **A:L** › **Ctrl+Shift+V** en Pagarés Post Venta, columna A de la primera fila vacía.
   - Selecciona las filas que pegaste › **📋 Captura › ✔ Marcar filas seleccionadas como pegadas**.

## Notas
- El lote leído del asunto coincidió con lo capturado a mano en el 94 % de 1,521 asuntos reales. Siempre hay que confirmarlo.
- El texto pegado (que trae teléfono y correo del cliente) no se guarda: el cuadro se vacía al leerlo.
- Lotes **OOAM** y **SEGUROS**: la clave cambia sola (…H → …O o …S) según el tipo de proyecto.
- ¿Un condominio no aparece? Agrégalo al final de la pestaña **LISTAS**: condominio, proyecto y prefijo, por ejemplo `CMLJAL-NUEVO-HABITACIONAL | CMLJAL | CMLJAL-NUEH`.
