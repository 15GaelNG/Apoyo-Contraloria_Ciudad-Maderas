# 10 · Trámites PV: asignación de folios y captura en Kardex

Libro de Excel con macros que **asigna** cada día los folios de trámites de Post Venta (cancelaciones y devoluciones) entre las especialistas de Contraloría, los pasa al **control personal** de cada una y **llena el Kardex** con las fechas, rechazos y responsables de cada etapa.

| | |
|---|---|
| **Tecnología** | VBA (Excel) |
| **Archivos** | `Asignacion.bas`, `CierreMes.bas`, `ControlPersonal.bas`, `Etapas.bas`, `FuncionesHoras.bas`, `Inventario.bas`, `LlenarKardex.bas` |
| **Usuario** | Especialistas de Contraloría (trámites PV) · *Por completar* |
| **Manual** | `Manual de uso – Control de Contraloría (asignación y captura en Kardex).docx` (no se sube; se conserva en la PC del autor) |
| **Estado** | *Por completar* |

## Problemática

*Por completar:* cómo se asignaban antes los folios en "Asignación Folios PV" y cómo se capturaba el Kardex a mano.

## Antes y después

| Antes | Después |
|---|---|
| *Por completar* | El folio va solo con quien ya lo trabajó (o con quien trabaja hoy, repartido parejo); el motivo queda como nota |
| *Por completar* | Con un botón, los folios del día pasan al control personal de cada especialista con cliente y superficie del inventario |
| *Por completar* | El historial de etapas de Cuentas por Pagar se convierte en las columnas de fechas, rechazos y responsables del Kardex |
| *Por completar* | El cierre de mes guarda una copia del libro y conserva la memoria de quién trabajó cada folio |

## Cómo funciona

- **`Asignacion.bas`**: escribe en hojas con las mismas columnas que "Asignación Folios PV" (`ASIGNACION DIARIA` A:AQ y `CONCENTRADO MENSUAL` A:AS). Regla de asignación:
  1. El folio ya está en `CONCENTRADO MENSUAL` o en la Memoria Kardex.
  2. En el historial de observaciones del folio aparece una especialista.
  3. Otro folio del mismo lote ya está en `CONCENTRADO MENSUAL`.
  4. Si es nuevo, se asigna a quien trabaja hoy (si son varias, se reparten parejo por prioridad).
- **`ControlPersonal.bas`** (`PasarAMiControl`): pasa los folios asignados hoy al archivo de control personal de la especialista (46 columnas A:AT). Lo que ya existe no se toca; si el folio ya estaba, solo cambia su fecha de asignación y la fila original va a `HISTORICO`.
- **`Inventario.bas`** (`ActualizarInventario`): carga el inventario de lotes (Google Sheet descargado como `.xlsx` o `.csv`) para sacar cliente con copropietarios y superficie por lote.
- **`Etapas.bas`**: lee el "Historial de Etapas" de un folio y arma el bloque de fechas, rechazos y responsables por área (CANCELACIONES Z:BO, DEVOLUCIONES T:BI).
- **`LlenarKardex.bas`**: hoja `PARA KARDEX` en el libro de cada especialista. Llena solo las columnas que le tocan. Colores: verde = lo llenó la macro, amarillo = revísalo, naranja = te toca. Las columnas C, N, O, P, Q, R, S y AF se llenan a mano.
- **`CierreMes.bas`** (`CerrarMes`): guarda una copia del mes en "Meses anteriores", pasa `CONCENTRADO MENSUAL` a la Memoria Kardex y vacía las hojas del mes.
- **`FuncionesHoras.bas`**: funciones de las columnas TIEMPO EN EL PANEL y SOLO HORAS EN EL PANEL (misma función del archivo original).

## Instalación

1. Abrir el libro de control (`.xlsm`) → **Alt+F11** → **Archivo → Importar archivo** y elegir cada `.bas`.
2. Guardar como libro habilitado para macros.
3. Los botones de los libros de cada especialista llaman a las macros de este libro, que conserva su nombre al cerrar mes.

## Dependencias y permisos

- Excel con macros habilitadas.
- Acceso a la carpeta compartida con el libro de control y los controles personales.
- Sin contraseñas ni tokens.

## Sistemas

Cuentas por Pagar (historial de etapas del folio) · Kardex 2026 (CANCELACIONES y DEVOLUCIONES) · Inventario de lotes (Google Sheets) · Excel.
