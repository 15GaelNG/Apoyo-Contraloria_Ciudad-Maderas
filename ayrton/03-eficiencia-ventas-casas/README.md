# 03 · Eficiencia de ventas (Casas Premium)

Programa de escritorio que arma el **reporte mensual de eficiencia de ventas de Casas**: quién de la línea de ventas (asesor, coordinador, gerente, subdirector) generó ventas en el mes, cuánto en proceso y cuánto contratado. Lo deja en un Google Sheet para revisión y en un Excel con el formato de Contraloría.

| | |
|---|---|
| **Tecnología** | Python 3.12 (motor y servidor local) · página web local (HTML + Alpine.js) · Google Sheets (gspread) · Excel (openpyxl) · instalador PowerShell · `Downloader` para las descargas |
| **Usuaria** | Analista de Contraloría que hace el reporte de eficiencia (Silvia) |
| **Manual** | [`docs/PROCESO.md`](docs/PROCESO.md) (cómo se hacía) y [`docs/REGLAS-DE-NEGOCIO.md`](docs/REGLAS-DE-NEGOCIO.md) |
| **Estado** | ✅ Entregado e instalado |

## Problemática

El reporte se usa para premios y para comparar el rendimiento por sede; lo reciben Dirección General y Dirección de Administración. Hacerlo tomaba **3 a 4 días por mes**:

- descargar el reporte trimestral del CRM Casas y pegarlo en el Excel;
- capturar a mano, lote por lote, el **monto** de cada venta desde la orden de compra o la corrida (un PDF por lote);
- revisar, persona por persona, **quién era su jefe en la fecha de apartado** y si seguía activo, en el historial de usuarios del CRM;
- armar las pestañas por puesto y las tablas dinámicas, cuidando que los totales cuadren entre sí.

Por el trabajo manual, el reporte iba con unos 3 meses de retraso.

## Antes y después

| Antes | Después |
|---|---|
| Descargar y pegar reportes del CRM | El programa descarga del CRM Terrenos y Casas con un botón |
| Capturar montos leyendo cada PDF | Lee los montos de la **corrida** o la **orden de compra** del CRM. Lo que no encuentra queda en amarillo como pendiente |
| Buscar jefe y estatus de cada persona | Usa el historial de usuarios: cada venta cuenta para el jefe que había **en la fecha de apartado** |
| Excepciones (simbólicos, usuarios de prueba…) en un Excel aparte | Pestaña **Excepciones** en el Sheet, cada una con su razón |
| Tablas dinámicas a mano | Pestañas ASESORES, COORDINADORES, GERENTES, SUBDIRECTORES y Tablas, ya cuadradas |
| Si cambia algo, rehacer el mes | **Regenerar**: el mes se arma desde su "foto" y da exactamente lo mismo |

## Cómo funciona

```
Eficiencia.cmd ──► tools/arranque.py ──► app local (http://127.0.0.1:8766)
                                           │
  botón "Generar mes" ──► correr.py ───────┤
                           1. descarga con el Downloader (usuarios, historial, procesos de casas, documentos)
                           2. foto.py      congela todo lo del mes en salida/meses/AAAA-MM/foto.json.gz
                           3. casas/       arma el reporte desde la foto
                           4. hojas.py     publica en el Sheet "Eficiencia Casas"
                           5. casas/excel.py  deja el Excel en la carpeta de reportes
```

| Archivo | Qué hace |
|---|---|
| `src/eficiencia/casas/fuentes.py` | Lee las descargas del CRM (y descarta datos personales como CURP, RFC, CLABE) |
| `src/eficiencia/foto.py` | Congela el mes: el reporte siempre se puede reconstruir y explicar |
| `src/eficiencia/casas/usuarios.py` | Línea de mando de cada asesor en cada fecha (historial de usuarios) |
| `src/eficiencia/casas/corridas.py`, `ordenes.py` | Montos desde la corrida o la orden de compra |
| `src/eficiencia/casas/base.py`, `pestanas.py` | La BASE de ventas y las pestañas por puesto ("¿Generó ventas?", NO APLICA…) |
| `src/eficiencia/casas/excel.py` | El Excel con el formato del reporte de Contraloría |
| `src/eficiencia/excepciones.py` | Las excepciones de la analista, con razón, que el motor aplica |
| `src/eficiencia/hojas.py` | El Google Sheet: qué pestaña escribe la app y cuál es solo de la analista |
| `src/eficiencia/casas/validar.py` | Compara un mes del motor contra un Excel hecho a mano (para validar) |
| `src/eficiencia/app/` | Servidor local y la página |
| `tools/` | Instalador, empaquetado y arranque |
| `tests/` | Pruebas del motor y de la app |

## Instalación

**Para la usuaria:**
1. En la PC del desarrollador, `python tools/empaquetar.py` arma la carpeta **Instalar Eficiencia**.
2. Se comparte por Drive solo con la usuaria; ella da doble clic a `instalar.cmd`.
3. Abre **Eficiencia** desde el Escritorio, conecta Google y captura su usuario del CRM.

**Para desarrollo:** ver [`docs/DESARROLLO.md`](docs/DESARROLLO.md). En resumen: Python 3.12+, `python tools/instalar_deps.py .`, copiar `config.local.example.toml` a `config.local.toml`, y abrir con `Eficiencia.cmd`. Pruebas: `python -m pytest -q tests`.

## Dependencias y permisos

- Windows 10/11, Python 3.12+, Git (trae `pdftotext`, que se usa para leer los PDF de corridas).
- **Downloader** (`dl`): herramienta aparte del mismo autor que hace las descargas del CRM. Se instala con el paquete.
- Cuenta de Google de la empresa (solo permiso de hojas de cálculo) y usuario del CRM.
- Sin contraseñas en el código: van en `config.local.toml`, `credenciales/` y el `.env` del Downloader, que no se suben.
- Las carpetas `datos/` y `salida/` traen nombres de asesores y clientes: se quedan en la PC.

## Sistemas

CRM Terrenos (usuarios e historial de usuarios) · CRM Casas (procesos en curso, finalizados y cancelados; documentos de corrida y orden de compra) · Google Sheets ("Eficiencia Casas").
