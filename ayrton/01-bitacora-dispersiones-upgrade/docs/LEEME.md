# Bitácora Upgrade automática — guía de uso

Para Ayrton, Gus y quien revise dispersiones Upgrade.

## Qué hace
Cada corrida toma los lotes asignados (columna ASIGNADO A de la bitácora de Bere), junta lo
que dicen el CRM, Neodata (vía la ventana) y el GPH, aplica las reglas de dispersión en orden
y deja en el Google Sheet, por lote, una **etiqueta sugerida** con su **motivo** en números.
Tú confirmas o corriges; el motor nunca dispersa nada.

## El Sheet
Todas las pestañas del motor empiezan con **AUTO** y están al principio del libro.
Las demás son la copia de la bitácora de Bere: el motor no las toca.

| Pestaña | Para qué |
|---|---|
| AUTO LÉEME | Hora de la última corrida, conteos y avisos |
| AUTO DD MES AAAA | Tus lotes del día (una pestaña por día) |
| AUTO CONSULTA LOTE | Escribe/elige un lote en B1 y ves toda su evidencia junta |
| AUTO VENTANA · DEPOSITOS · PAGOS GPH · HISTORIAL · REPARTO | Evidencia por lote |
| AUTO LOG | Una fila por corrida |

### Pestaña del día
- Es una copia de **AUTO PLANTILLA** (la pestaña de Bere copiada a mano una vez): mismo
  formato, leyenda, colores y fórmulas. Filas 1–7 = indicaciones vigentes de Bere (se leen
  en vivo), fila 8 = encabezados, datos desde la fila 9.
  Si Bere cambia su formato, vuelve a copiar su pestaña y renómbrala `AUTO PLANTILLA`.
- Columnas **A–AT**: iguales a la bitácora de Bere (se pueden copiar y pegar a la suya).
- **ETIQUETA SUGERIDA · MOTIVO · REVISAR A MANO**: las llena el motor.
- **CONFIRMADO POR · ETIQUETA FINAL · NOTAS**: las llenas tú (con lista desplegable).
  Si el motor vuelve a correr el mismo día, **conserva** lo que escribiste.

Colores: **verde** = se puede dispersar · **amarillo** = algo lo bloquea · **gris** = sin
saldo · **naranja** en REVISAR A MANO = el motor no está seguro, valídalo.

## Orden de las reglas
1. Indicaciones de arriba de la bitácora (solo avisa) y Maderas Flex → NO DISPERSAR
2. 1ª comisión sin liquidar → PENDIENTE
3. Gerente distinto al del directorio en la fecha de jurídico → MODIFICACION CONTRALORIA
4. Esquema de reubicación mal (regla del 5% de superficie) → MODIFICACION CONTRALORIA
5. Leyenda de 2ª/3ª mensualidad no cumplida (solo pagos del plan nuevo) → 2DA / 3ERA MENSUALIDAD
6. Sin dinero nuevo (disponible $0, o todo sale del folio del traspaso) → SIN SALDO UPGRADE
7. Si nada bloquea → REVISADO SIN DISPERSAR por lo que muestra la ventana

## Cómo correrlo (en la PC con el Downloader)
```
cd "...\DISPERSION DE COMISIONES UPGRADE\motor"
uv run python -X utf8 -m bitacora generar    # arma todo en salida\ (incluye vista_previa.xlsx)
uv run python -X utf8 -m bitacora publicar   # lo sube al Sheet
uv run python -X utf8 -m bitacora validar    # compara el esqueleto contra la pestaña de Bere
```
Antes hay que tener las descargas del día (`dl crm dispersion`, `restructure-sales`,
`restructure-process-history`, `restructure-history`, `restructure-payments`,
`dispersion-detail`, `gph statements`).
