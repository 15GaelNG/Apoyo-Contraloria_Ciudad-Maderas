# 12 · Pagarés: captura de tickets PV

Libro de Google Sheets donde cada ticket de Post Venta se captura **una sola vez** y se arman los renglones listos para pegar en **TICKETS-POSTVENTA 2026** y en **CONTROL Y SEGUIMIENTO DE PAGARÉS**.

| | |
|---|---|
| **Tecnología** | Google Apps Script + ventana HTML |
| **Archivos** | `Codigo.gs`, `Parser.gs`, `Pegado.gs`, `Datos.gs`, `Captura.html` |
| **Usuario** | Contraloría · *Por completar* |
| **Manual** | [`LEEME - Instalacion.md`](<LEEME - Instalacion.md>) · `Manual de uso_ Captura Tickets PV.docx` (no se sube) |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* el mismo ticket se capturaba a mano en dos archivos distintos (Tickets PV y Control de Pagarés).

## Antes y después

| Antes | Después |
|---|---|
| Captura doble del mismo ticket | Se captura una vez y salen los dos renglones |
| *Por completar* | Se pega el detalle del ticket del helpdesk y se proponen folio, asunto, condominio, lote y titular |
| *Por completar* | Se pega el renglón de BI y sale la referencia; si el lote no coincide, avisa y no llena nada |
| *Por completar* | No guarda si el folio ya existe o falta algo |

## Cómo funciona

- **`Codigo.gs`**: menú **📋 Captura** (Nuevo ticket, Marcar pegadas, Ver pendientes/todo, Configurar libro) y guardado de cada ticket.
- **`Parser.gs`**: lee del asunto el condominio, el lote y el nombre (coincidió en el 94 % de 1,521 asuntos reales). Siempre es una propuesta que se confirma.
- **`Pegado.gs`**: interpreta el texto pegado del helpdesk y de BI. El texto pegado no se guarda.
- **`Datos.gs`**: datos iniciales para **Configurar libro**: tipos, estatus, motivos, sedes y 863 condominios con su clave de lote. Las listas de personas (`responsablesPV`, `colaboradores`, `USUARIOS_INICIALES`) van con marcadores `<NOMBRE>`: se llenan en las pestañas **LISTAS** y **USUARIOS** después de configurar.
- **`Captura.html`**: la ventana de captura.

Pestañas que crea: `PARA TICKETS PV`, `PARA CONTROL`, `LISTAS`, `USUARIOS`. Los renglones se pegan en los archivos reales con **Ctrl+Shift+V** (ver el LEEME).

## Instalación

Ver [`LEEME - Instalacion.md`](<LEEME - Instalacion.md>) (unos 10 minutos). Después de **Configurar libro**, llenar las personas en **LISTAS** y los correos en **USUARIOS**.

## Dependencias y permisos

- Cuenta de Google de la empresa con acceso al libro.
- Sin contraseñas ni tokens.

## Sistemas

Helpdesk de tickets PV · BI (renglón del cliente) · TICKETS-POSTVENTA 2026 · CONTROL Y SEGUIMIENTO DE PAGARÉS · Google Sheets.
