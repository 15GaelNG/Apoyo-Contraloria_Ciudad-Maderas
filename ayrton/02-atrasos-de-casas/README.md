# 02 · Atrasos de casas (multas por atraso en trámites)

Página web interna en Google Apps Script que descarga cada día los procesos de **Casas Premium** del CRM, detecta qué lotes se pasaron del tiempo permitido en cada área (Contraloría, Jurídico, Administración, Proyectos) y deja los atrasos de la semana listos en una hoja de seguimiento, con responsables y montos de multa.

| | |
|---|---|
| **Tecnología** | Google Apps Script (web app + menú en Google Sheets) · Python (generador y scripts que arman la hoja) · Node.js (pruebas) |
| **Usuaria** | Analista de Contraloría que lleva los atrasos de casas (Silvia) |
| **Manual** | [`docs/Guía rápida - Evaluador.md`](docs/Guía%20rápida%20-%20Evaluador.md) (media página) |
| **Estado** | ✅ Entregado · en marcha en paralelo con el proceso manual (dic-2026) |

## Problemática

Cada día la analista descargaba el "Reporte de clientes en proceso" del CRM Casas, porque el reporte solo muestra el estatus **de hoy** (si el lote avanza, el dato se pierde). Cada lunes pegaba los 5 días en un Sheet, filtraba los atrasos, revisaba en el historial del CRM lote por lote, armaba un Excel por área con una fila por persona (ejecutivo, coordinador, gerente…), mandaba los correos, perseguía las respuestas y al final copiaba cada multa a mano a DESCUENTOS CH.

Los mismos datos se capturaban en **4 lugares** (Sheet, Excel, correo y DESCUENTOS CH), era fácil cobrar dos veces el mismo atraso y no quedaba registro de por qué una multa se perdonó.

## Antes y después

| Antes | Después |
|---|---|
| Descargar el CRM a mano cada día | Se descarga solo, de lunes a viernes a las 8:00 |
| Filtrar y contar días a mano | Cada lunes a las 8:30 se calculan los atrasos de la semana con la misma regla del CRM (validada contra 1,003 procesos) |
| Armar un Excel por área y la tabla del correo | Los Excel quedan en Drive y el menú **Atrasos ▸ Crear borradores** deja un correo por área en Gmail |
| Recordar qué ya se cobró | La hoja solo cobra **días nuevos**; lo de semanas anteriores no se cobra doble |
| Copiar fila por fila a DESCUENTOS CH | Se palomean los lotes y **Mandar a CH** los agrega solos |
| No quedaba la razón de un perdón | La justificación es obligatoria (catálogo) y queda en el histórico |

## Cómo funciona

```
Activadores (Apps Script)
  L–V 8:00  ──► CrmCasas.gs   descarga "clientes en proceso" (1 petición) y la guarda en Drive
  Lunes 8:30 ─► atrasos/Logica.gs   calcula los atrasos de la semana anterior
              ► atrasos/Excel.gs    un Excel por área en Drive
              ► atrasos/Evaluador.gs  pasa los lotes a la pestaña "Seguimiento" del Sheet

Sheet de seguimiento (la analista trabaja aquí)
  menú "Atrasos" (menu-hoja/) ──► borradores de correo · carpeta de la semana · agregar incidencia · historial del lote
  fórmulas ──► días nuevos, responsables, montos, fecha de vencimiento, estado del lote
```

| Carpeta | Qué hay |
|---|---|
| `micro-pagina/src/` | La página web (login con Google del dominio): descargas, generar semana, bitácora y configuración |
| `micro-pagina/src/atrasos/` | Las reglas de atraso (`Logica.gs`), los Excel, y el paso de lotes a la hoja |
| `micro-pagina/menu-hoja/` | El menú **Atrasos** que aparece dentro del Google Sheet |
| `micro-pagina/borradores/` | El armado del correo por área (se copia al menú de la hoja al publicar) |
| `micro-pagina/tests/` | Pruebas en Node: la lógica da lo mismo que el generador en Python |
| `generador/` | Versión original en Python (`generar_atrasos.py` + `config.toml` con tiempos y tarifas). Es la referencia de las reglas: [`generador/LEEME.md`](generador/LEEME.md) |
| `evaluador/` | Scripts de Python que construyen y actualizan la hoja de seguimiento (columnas, fórmulas, validaciones, colores) |
| `entornos/` | Reproduce semanas pasadas en el entorno de **Pruebas** |
| `docs/` | El proceso completo, la guía rápida y las notas de trabajo (hallazgos, preguntas, cambios) |

**Reglas principales** (detalle en [`generador/LEEME.md`](generador/LEEME.md)):
- Atraso = días hábiles en el estatus − días permitidos (p. ej. Contraloría 3 días en el estatus 4, Jurídico 2 en el 5).
- Multa = días de atraso × tarifa del puesto (Ejecutivo $600, Coordinación $200, Gerencia/Subdirección/Dirección $100).
- Se le cobra a quien estaba en el puesto **esa semana** (la hoja maneja relevos).
- Si el área no contesta en 48 h hábiles, la multa se aplica sola.

Hay **dos entornos** con el mismo código: **Real** y **Pruebas**. Pruebas nunca entra al CRM y escribe en una copia de la hoja. Ver [`micro-pagina/DESARROLLO.md`](micro-pagina/DESARROLLO.md).

## Instalación

1. Instalar Node.js y `clasp` (`npm i -g @google/clasp`), y entrar con `clasp login` con la cuenta dueña del proyecto.
2. En `micro-pagina/`: `npm test` (pruebas) y `npm run deploy` para subir y publicar la web app. `npm run deploy:hoja` publica el menú del Sheet. Para Pruebas: `deploy:pruebas` y `deploy:hoja:pruebas`.
   - Los `.clasp*.json` traen el ID de cada proyecto de Apps Script; si se instala en otra cuenta, se cambian ahí.
3. La primera vez, en la página, un ADMIN captura el usuario y la contraseña del CRM Casas (se guardan en *Propiedades del script*) y corre `instalar()` para crear los activadores.
4. Para construir o reparar la hoja de seguimiento: `python evaluador/hoja_simple.py --hoja <id del Sheet>`.

> En `generador/config.toml` y `src/atrasos/ConfigInicial.gs` los nombres de las personas se cambiaron por `<NOMBRE DEL PUESTO>`. En la operación real los nombres se capturan en la pestaña **"Línea por área"** del Sheet.

## Dependencias y permisos

- Cuenta de Google del dominio de la empresa (Drive, Sheets, Gmail para los borradores).
- Usuario del CRM Casas para la descarga diaria. **Nunca** en el código: va en Propiedades del script.
- Para los scripts de Python: Python 3.12+ y `gspread` / `google-auth`.
- El CRM es un servidor compartido: la descarga va a 6 s entre peticiones, nunca en paralelo, y si la contraseña falla se detiene hasta que un ADMIN la corrija.

## Sistemas

CRM Casas (reporte de clientes en proceso e historial de movimientos) · Google Drive · Google Sheets (hoja de seguimiento OM-02 y DESCUENTOS CH) · Gmail.
