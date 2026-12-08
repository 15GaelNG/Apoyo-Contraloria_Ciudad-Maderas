# 08 · Reporte de Maderas Rewards

| | |
|---|---|
| **Estado** | 🔵 Diagnóstico y propuesta (dic-2026). Todavía no hay código. |
| **Usuario** | Especialista del reporte de Maderas Rewards (Contraloría · Comisiones) |
| **Herramienta propuesta** | Excel `.xlsm` + `.bat` de un clic |

## Problemática

El reporte mensual de referidos de Maderas Rewards se arma a mano: validación del corte, solicitud y dispersión de pagos, seguimiento y reporte final en Excel, cruzando el portal de Maderas Rewards, el CRM y Cuentas por pagar.

## Enfoque acordado (07-dic-2026)

- **No** se automatiza dentro de los sistemas (portal, CRM): solo se descargan sus bases.
- La herramienta automatiza el trabajo en Excel (limpieza, cruces, formato del reporte).
- No lee ni toca el correo del especialista.

## Próximos pasos

Definir con el especialista los pasos manuales en Excel que se automatizan primero, construir el `.xlsm` y agregar aquí su código (módulos `.bas`, constructor y `.bat`) siguiendo la estructura del proyecto [04](../04-reporte-comisiones/).

El diagnóstico completo está en la carpeta de entregables: `Reporte Maderas Rewards\Diagnostico y propuesta - Reporte Maderas Rewards.md`.
