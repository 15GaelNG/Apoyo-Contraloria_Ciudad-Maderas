# 03 · Descargas CRM v6 (CRM Terrenos nuevo)

Un **favorito de Chrome** (*bookmarklet*) que descarga en Excel bases completas del CRM Terrenos nuevo (`crmterrenos.gphsis.com`), con las mismas columnas que usaban las herramientas antes de la migración.

| | |
|---|---|
| **Tecnología** | JavaScript que corre en la página del CRM con la sesión del usuario; consulta la API del CRM y genera `.xlsx` en el navegador (sin librerías) |
| **Archivos** | `Instalar Descargas CRM (v6 - CRM nuevo).html` (instalador) · `fuente/descargas_crm_v6.js` (código legible) · `fuente/construir_instalador.js` (arma el instalador) |
| **Usuarios** | Coordinación de Contraloría y especialistas de Comisiones |
| **Manual** | `MU Descargas CRM (v6 - CRM nuevo).docx` |
| **Estado** | ✅ Entregado (18-dic-2026), sustituye a la v5 del CRM anterior |

## Problemática

En diciembre de 2026 el CRM Terrenos se migró a un sistema nuevo. El favorito v5 dejó de funcionar. La pantalla nueva Contraloría › Historial exporta solo **un año y un desarrollo a la vez**, y Comisiones › Dispersión carga las ventas de 100 en 100 y por esquema. El Sistema Reporte de Comisiones, Controles por desarrollo, el Master General y Maderas Rewards dependían de estas bases.

## Antes y después

| Antes (CRM nuevo sin la herramienta) | Después (v6) |
|---|---|
| Un año y un desarrollo por exportación | Varios años, meses, productos y desarrollos en **un solo Excel** |
| Base de Víctor: imposible armar el formato anterior | Módulo **Base para Reporte de Comisiones**: un Excel por año con el formato de siempre (LLAVE, FUENTE, ESTATUS…) |
| Activas, Liquidadas y Canceladas de 100 en 100 y por esquema | Módulo **Bases para Controles**: 4 archivos con los encabezados anteriores, esquema histórico y vigente juntos |
| Si fallaba una consulta se perdía todo | Reintenta 4 veces; lo que falle queda en la hoja **Errores** |

## Cómo funciona

- Toma la sesión del CRM (`localStorage['crm-session']`) y consulta la API `crm-terrenos-maderas-api-…run.app/api`:
  - `contraloria/historial` (tipo, año, mes, idProyecto, estado activas/canceladas; 1,000 por página).
  - `comisiones/dispersion/secciones/{activas|liquidadas|canceladas}?origen=anterior|motor` (100 por página).
  - `reportes/lotes-contratados?fechaInicio&fechaFin` (filtra por fecha de apartado).
- 6 consultas a la vez; pide el total en la página 1 y encola el resto.
- **Solo lee**; no modifica nada en el CRM.

## Validación (18-12-2026)

- Base 2025: 805,639 registros; el 99.4% de las llaves de la base del CRM anterior (01-12-2026) está en la nueva y no hay llaves nuevas sin explicación.
- Bases para Controles: Activas 7,399 · Liquidadas 45,856 · Canceladas 55,011 (antes 7,817 · 45,878 · 54,435 al 07-12-2026). El reporte CMCQRO de noviembre da las mismas comisiones del mes ($1,216,262.76) con las bases nuevas y con las viejas.

## Para modificar

Editar `fuente/descargas_crm_v6.js`, revisar con `node --check` y correr `node fuente/construir_instalador.js` para regenerar el instalador.
