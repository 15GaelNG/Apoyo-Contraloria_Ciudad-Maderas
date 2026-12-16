# Validador de contratos de inversión (Maderas Flex)

Abre `Validador contratos de inversion.html` con doble clic (Chrome o Edge). `motor.js` debe estar en la misma carpeta.
Todo se procesa en la computadora; solo se necesita internet para cargar la librería de Excel (SheetJS).

## Instalación (una vez)
Abre `Instalar extractor.html` y arrastra el botón **Extraer caso Flex** a la barra de favoritos de Chrome.
El botón solo consulta la API de Flex con tu sesión abierta (GET): no guarda, no avanza ni aprueba nada.
Si cambia `extractor-flex.js`, hay que volver a generar la página de instalación y reinstalar el botón.

## Uso
1. En Maderas Flex da clic en **Extraer caso Flex**, escribe el folio, lote o número de caso. Descarga `Flex_<lote>_<folio>.json` y, si aceptas, la INE y el contrato del titular.
2. En el validador carga el .json: llena lote, nombre, tipo, adeudos, aportaciones, documentos y titular. Trae también los totales de Neodata que consulta Flex. Los datos del contrato **no** se toman del CRM (pueden estar desactualizados).
3. Opcional: carga el estado de cuenta de Neodata (Estado de cuenta web › Excel, opción 2) para el detalle de mensualidades (mensualidades pagadas, MSI y plazo).
4. Carga la tabla de categorías del mes (se recuerda en ese navegador).
5. En **3 · Documentos** carga la INE (PDF o imagen) y el contrato firmado (PDF). Se leen en la computadora y llenan CURP, fecha de nacimiento, nombre, superficie, precio por m², precio total, MSI y plazo (ver abajo).
   Solo queda confirmar si el contrato está completo.
6. Revisa el dictamen: ✓ listo, ! revisar, ✕ rechazar (indica a qué área se regresa).
7. Copia los valores a Flex › Generar corrida (clic en cada valor) y compara contra lo que calcula Flex.
8. **Descargar simulador lleno**: baja `SIMULADOR CORRIDAS FLEX <lote>.xlsx`, el mismo simulador del área con la hoja INVERSION ya capturada (ver abajo).
9. Descarga el Excel del caso (dictamen) para la carpeta compartida y copia el comentario al Excel de control.

## Reglas (`motor.js`, objeto `PARAM`)
| Regla | Fuente |
|---|---|
| Adeudos vacíos → rechazo a Cobranza | Sesión |
| Aportaciones Flex ≠ Neodata → rechazo a Administración Financiera | Sesión |
| Sin INE / sin contrato / contrato de otro lote o incompleto → Comercialización | Sesión |
| Precio total: tolerancia de $1 | Sesión |
| Regla del 20%: se condona si precio más bajo del grupo ≤ precio m² contrato × 1.2 | Simulador, hoja INVERSION (M4:M6) |
| Plazo por edad: < 50 → 360; −12 por año; ≥ 80 sin plazo | Simulador, hoja INVERSION (K23:N53) |
| Mensualidad mínima: habitacional > $1,000, comercial > $5,000 | Simulador, hoja CONDICIONES |
| Primera mensualidad: mismo día del mes siguiente | Sesión y CONDICIONES |
| Capital reconocido = capital pagado − adeudos (si no se condona) | Simulador (E7) y sesión |

## Por confirmar con la jefa del área
- Regla del 10% (cliente inactivo): el validador usa precio × 1.10 y muestra además la verificación del simulador (10% del aportado contra los adeudos).
- Área a la que se regresa si el capital no alcanza para cubrir los adeudos.
- Cómo se usan las bonificaciones (total de cuentas de orden) cuando no son cero.
- CONDICIONES dice "se considera el total aportado", pero el simulador y Flex solo reconocen el capital.
- Día de pago cuando la corrida se hace un 29, 30 o 31.

## Lectura de la INE (OCR, sin enviar datos)
- Usa Tesseract (OCR de código abierto) y pdf.js dentro del navegador. La imagen de la INE no sale de la computadora; solo se descargan el programa y el modelo de español la primera vez.
- Nada se toma "a ojo": el CURP solo se acepta si pasa su dígito verificador; la fecha del reverso (línea `IDMEX…`) solo si pasa su dígito de control.
- Si el CURP no se lee, la fecha de nacimiento sale del reverso.
- El nombre se compara palabra por palabra contra el de Flex (tolera una letra mal leída). Si faltan palabras, se avisa.
- Recorta la credencial y prueba giros de 0°, 90°, 270° y 180° (fotos de lado). Tarda de 5 a 25 segundos.
- Avisa si la INE está vencida (se debe confirmar con la jefa si se acepta).
- Si no logra leer nada verificable, lo dice y se captura a mano.

## Simulador lleno (hoja INVERSION)
- Es el mismo archivo del simulador (mismas hojas, formatos y fórmulas); Excel recalcula al abrirlo. Pesa ~350 KB porque INVENTARIO solo trae el renglón del lote (el original pesa 66 MB).
- Celdas que se llenan:
  - J4, K4: desarrollo y lote.
  - L4: 20% si en el inventario del CRM el lote sigue a nombre del mismo cliente; 10% si tiene otro cliente, está vacío o no hay dato. Se toma del dato del lote que trae Flex: primero por número de cliente y, si no coincide, por nombre (una persona puede tener dos números de cliente). No se consulta la pantalla de inventario del CRM.
  - M5: precio más bajo de la categoría del lote en la tabla de costos promedio (de cualquier desarrollo).
  - K5, K6, K7, K8, K9: superficie, precio m², precio del lote, MSI y plazo, leídos del contrato (PDF).
  - N11 (PREDIAL) y O5: `adeudoPredialCapturado` de Flex. N12 (MTTO) y O4: `adeudoMantenimiento` de Flex.
  - K10: capital pagado de Neodata, sin cambios.
  - E7 (APORTADO CAPITAL): `=K10`; si no se condona queda como `=K10−N11−N12` (y E9, el saldo, se recalcula).
  - K11: interés pagado (Neodata).
  - K12: bonificación = "Total cuentas de orden" del estado de cuenta de Neodata (en ceros se deja vacía).
  - K13: MENS PAGADAS (todas las mensualidades pagadas, sumando los planes de crédito).
  - K15: MENS NEODATA = fecha de la última mensualidad pagada (de ahí sale el día de pago, L15).
  - K16: grupo del lote según la tabla del mes. K17, M17: fecha de nacimiento y años. H11: primera mensualidad.
- K12, K13 y K15 salen del estado de cuenta de Neodata. Si no se carga, se toman de lo que Flex consulta a Neodata: bonificación de Flex; mensualidades pagadas y última pagada solo cuando el lote va en el plan de crédito 1 (en planes posteriores hay que cargar el estado de cuenta).
- Si el plazo se redujo por la mensualidad mínima, se escribe en G5. Los renglones después del último mes quedan ocultos.
- Si Excel pregunta por actualizar vínculos, elegir **No actualizar** (el vínculo es de la hoja FUSION).
- Si cambia el simulador del área, la plantilla se vuelve a generar con `actualizar-plantilla.py` (lo hace quien mantiene el validador, no las usuarias):
  `python actualizar-plantilla.py "SIMULADOR ... .xlsx" plantilla-simulador.js plantilla.xlsx`

## Lectura del contrato
- Dónde está el contrato: en los documentos del lote (CRM) o, a veces solo ahí, en Flex en **Ver detalles → MADERAS FLEX → Documentos del expediente** (tipo CONTRATO_FISICO_EXPEDIENTE). El extractor ofrece descargar los dos, y el validador muestra el de Flex en "Contrato en Documentos del expediente de Flex". Al leer el PDF se confirma que sea del lote.
- Si cambias `extractor-flex.js`, vuelve a generar el instalador con `node actualizar-extractor.js .` (desde la carpeta del validador) y reinstala el botón de favoritos.
- Si el PDF es digital se lee su texto (1-2 s). Si es escaneado o su texto viene mal, se lee con OCR página por página hasta encontrar la cláusula SEGUNDA (30 s a 2 min; las páginas pueden venir desordenadas).
- Se extrae: superficie, precio por m², precio total, enganche, saldo, plazo y meses sin intereses (de la cláusula o de la tabla del ANEXO I en los contratos digitales recientes), número de lote, clúster y comprador.
- Las cifras se comprueban: superficie × precio m² = precio total (±$1), enganche + saldo = precio total, y cada cantidad con número = con letra. Si algo no cuadra se marca "Revisar contra el PDF".
- Se avisa si el lote o el comprador del contrato no coinciden con Flex, y se muestran (sin usarlos) los datos distintos que tenga el CRM.
- Probado con 6 contratos (3 escaneados, 3 digitales, formatos viejo y nuevo): los 6 con cifras comprobadas.
