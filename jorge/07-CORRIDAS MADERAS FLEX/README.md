# 07 · Corridas Maderas Flex (validador de contratos de inversión)

Página HTML que valida los casos de **contrato de inversión de Maderas Flex** y genera el simulador de corridas ya capturado. La guía de uso detallada está en [LEEME.md](LEEME.md).

| | |
|---|---|
| **Tecnología** | HTML + JavaScript (corre en el navegador, sin servidor) · favorito de Chrome · scripts de mantenimiento en Node y Python |
| **Archivos** | `Validador contratos de inversion.html`, `motor.js` (reglas), `simulador.js` + `plantilla-simulador.js` (simulador lleno), `contrato.js`, `ine.js`, `ocr-ine.js`, `extractor-flex.js`, `Instalar extractor.html` |
| **Usuario** | *Por completar* |
| **Manual** | [LEEME.md](LEEME.md) |
| **Estado** | En uso · reglas por confirmar con la jefa del área (ver LEEME) |

## Problemática

*Por completar:* cómo se validaba antes cada caso y qué problemas causaba.

## Antes y después

| Antes | Después |
|---|---|
| Se copiaban a mano los datos del caso desde Flex | El favorito **Extraer caso Flex** descarga el caso en `.json` (solo consultas GET con la sesión abierta) |
| Se leían a ojo la INE y el contrato | OCR en el navegador: CURP con dígito verificador, fecha del reverso, superficie, precio, MSI y plazo |
| Reglas en la cabeza del analista | Dictamen ✓ / ! / ✕ con el área a la que se regresa (`motor.js`, objeto `PARAM`) |
| Se capturaba el simulador a mano | Descarga el simulador del área con la hoja INVERSION ya capturada |

## Cómo funciona

Ver [LEEME.md](LEEME.md): uso paso a paso, reglas y su fuente, lectura de la INE y celdas que se llenan en el simulador.

Mantenimiento:
- `actualizar-extractor.js` (Node): regenera `Instalar extractor.html` cuando cambia `extractor-flex.js`.
- `actualizar-plantilla.py`: genera `plantilla-simulador.js` a partir del simulador del área (deja INVENTARIO con encabezados y fórmulas, sin datos de clientes).

## Instalación

1. Copiar la carpeta completa a la computadora.
2. Abrir `Instalar extractor.html` y arrastrar el botón a la barra de favoritos de Chrome.
3. Abrir `Validador contratos de inversion.html` con doble clic (Chrome o Edge).

## Dependencias y permisos

- Chrome o Edge. Internet solo para cargar SheetJS, JSZip, pdf.js y Tesseract (CDN).
- El extractor usa la sesión abierta de Flex (token del navegador del usuario). **No hay tokens en el código.**
- La INE y el contrato se procesan en la computadora; no se envían a ningún servidor.

## Sistemas

Maderas Flex (`maderasflex.gphsis.com` y su API) · Neodata (estado de cuenta) · simulador de corridas Flex del área.
