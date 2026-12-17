# 11 · Liberación de lotes

Página web (Google Apps Script) para hacer el **corte de liberación de lotes**: muestra los pendientes del Kardex ya validados contra el inventario, lee el convenio, registra el corte en LIBERACIONES PV, genera el Formato del día y deja listo el correo.

| | |
|---|---|
| **Tecnología** | Google Apps Script (aplicación web) + Drive REST |
| **Archivos** | `LiberacionesWeb.gs` |
| **Usuario** | Trámites PV · *Por completar* |
| **Manual** | *Por completar* |
| **Estado** | En pruebas (`MODO_PRUEBA: true`) · *Por completar* |

## Problemática

*Por completar:* cómo se hacía antes el corte de liberaciones (Kardex, Formato y correo a mano).

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | Los pendientes (correo de PV con fecha y sin fecha de liberación) salen solos del Kardex, validados contra el inventario |
| *Por completar* | El convenio (PDF o foto) se lee con OCR y se compara con el lote |
| *Por completar* | "Registrar corte" agrega las filas a LIBERACIONES PV en la pestaña correcta y guarda la versión anterior |
| *Por completar* | Crea "Formato de liberación de Lotes DD-MES-AAAA.xlsx" en la carpeta del día y arma el correo con destinatarios y adjuntos |

## Cómo funciona

1. **Cargar corte**: lee la pestaña `CANCELACIONES` del Kardex y el inventario; muestra cada pendiente con sus trámites de Legalario.
2. Se decide **SI/NO** por lote, se captura la fecha de rescisión y se sube el convenio (se lee con OCR si hace falta).
3. **Registrar corte**:
   - agrega las filas a LIBERACIONES PV (`.xlsx`) — los no liberados en rojo;
   - crea el Formato del corte tomando como plantilla el anterior, en una carpeta año/mes/día con el mismo estilo de nombres;
   - arma el enlace de "Redactar" de Gmail con destinatarios, asunto y cuerpo (San Miguel va aparte);
   - muestra qué anotar en el Kardex (columnas BZ, CE, CF, CG) con un botón que abre la celda.

Con `MODO_PRUEBA: true` lee y escribe en **copias** del Kardex y de LIBERACIONES PV; los originales solo se leen.

## Instalación

1. [script.google.com](https://script.google.com) → **Nuevo proyecto** → pegar `LiberacionesWeb.gs`.
2. Llenar en `CONFIG` el correo remitente, los destinatarios (`PARA`, `CC`, y los de San Miguel) y `SALUDO_A` (a quién va dirigido el correo). Cambiar `MODO_PRUEBA` a `false` para trabajar con los archivos reales.
3. **Implementar → Nueva implementación → Aplicación web**:
   - Ejecutar como: **Usuario que accede a la aplicación web**.
   - Quién tiene acceso: **Cualquier usuario del dominio**.

## Dependencias y permisos

- Corre con la cuenta de quien la abre: necesita permisos en el Kardex, LIBERACIONES PV, el inventario, la hoja de Legalario (lectura) y las carpetas de Post Venta.
- Los IDs de Drive están en `CONFIG`. Sin contraseñas ni tokens: usa el token OAuth de la sesión.

## Sistemas

Kardex 2026 · LIBERACIONES PV · Inventario de lotes · Legalario Post Venta · Google Drive · Gmail.
