# 01 · Bitácora de dispersiones Upgrade

Programa de escritorio que, con un botón, revisa lote por lote las ventas **Upgrade (reestructuras y reubicaciones)** y arma la **hoja del día** de la bitácora de dispersiones, con una etiqueta sugerida y el motivo de cada una.

| | |
|---|---|
| **Tecnología** | Python 3.12 (motor y servidor local) · página web local (HTML + Alpine.js) · Google Sheets (gspread) · instalador PowerShell (WPF) · `Downloader` para las descargas |
| **Usuaria** | Especialista de dispersiones Upgrade (Bere) |
| **Manual** | [`docs/LEEME_BERE.md`](docs/LEEME_BERE.md) (guía de uso, sin capturas) |
| **Estado** | ✅ Entregado y en uso diario |

## Problemática

Cada día, la especialista revisaba a mano cientos de lotes Upgrade para decidir si se podía dispersar (pagar) la comisión. Por cada lote abría varias pantallas: el panel de dispersión del CRM, la "ventanita" con los pagos de Neodata, el estado de cuenta, el historial de contratación y su propio control en Google Sheets. Luego escribía la etiqueta (DISPERSAR, SIN SALDO UPGRADE, PENDIENTE, etc.) en su bitácora.

Eso tomaba horas al día, dependía de que ella recordara todas las reglas (más de 10, con excepciones) y no quedaba escrito **por qué** se decidía cada lote.

## Antes y después

| Antes | Después |
|---|---|
| Abrir 5–6 pantallas por lote | El programa descarga todo solo (CRM, Neodata, GPH) |
| Aplicar las reglas de memoria | Las reglas están en el código, en orden, y cada una tiene su prueba |
| Copiar la pestaña de ayer y llenarla a mano | Botón **Generar mi hoja del día**: la pestaña nueva aparece en su libro con el mismo formato |
| Sin registro del porqué | Cada lote trae su **motivo en números** (montos, fechas, folios) |
| Riesgo de dispersar algo que no tocaba | El motor **solo sugiere**; la especialista confirma. Sus cambios se respetan los días siguientes |

## Cómo funciona

```
Bitacora.cmd ──► tools/arranque.py ──► app local (http://127.0.0.1:8765, se abre como programa)
                                          │
   botón "Generar" ──► correr.py ─────────┤
                         1. revisa conexiones (Google, CRM, Neodata)
                         2. calcula cuántas descargas hacen falta y pide el "sí"
                         3. descarga con el Downloader (solo lo que cambió)
                         4. fuentes/  ──► expediente.py ──► motor.py + reglas/ ──► salidas/ ──► hojas.py
                            lee las       junta todo         aplica las reglas     arma la       escribe en
                            descargas     por lote           en orden              hoja del día  Google Sheets
```

| Carpeta / archivo | Qué hace |
|---|---|
| `src/bitacora/fuentes/` | Lee cada descarga (panel, ventanita, estados de cuenta, historiales, control Upgrade) |
| `src/bitacora/expediente.py` | Junta todo lo de un lote en un solo "expediente" |
| `src/bitacora/reglas/` | Una regla por archivo (1ª comisión, gerente correcto, regla del 5 %, mensualidades, saldo…). El orden está en `reglas/__init__.py` |
| `src/bitacora/motor.py` | La primera regla que bloquea decide la etiqueta; todas suman motivos |
| `src/bitacora/salidas/` | Arma la hoja del día, la evidencia por lote y la consulta de un lote |
| `src/bitacora/hojas.py` | Escribe en Google Sheets con candados: nunca toca las pestañas protegidas |
| `src/bitacora/incremental.py` | Decide qué lotes volver a descargar (de ~3,500 peticiones al día bajó a ~480) |
| `src/bitacora/app/` | El servidor local y la página que ve la usuaria |
| `tools/instalar.ps1` | Instalador con ventana, sin permisos de administrador |
| `tools/empaquetar.py` | Arma la carpeta "Instalar Bitacora" que se le comparte a la usuaria |
| `tests/` | Pruebas con casos reales (por número de lote) |

**Las reglas de negocio** (qué etiqueta va en cada caso y por qué) están explicadas en [`docs/REGLAS-DE-NEGOCIO.md`](docs/REGLAS-DE-NEGOCIO.md). Los problemas de sistemas encontrados en el camino están en [`docs/PROBLEMAS-DE-SISTEMAS.md`](docs/PROBLEMAS-DE-SISTEMAS.md).

## Instalación

**Para la usuaria** (lo hace el desarrollador con ella, ~10 min):
1. Correr `python tools/empaquetar.py` en la PC del desarrollador. Arma la carpeta **Instalar Bitacora** (lleva las llaves de solo lectura y la credencial de Google de la app).
2. Compartirla por Drive solo con la usuaria. Ella le da doble clic a `instalar.cmd` → **Instalar**.
3. Abrir **Bitácora** desde el Escritorio y seguir los pasos de "Hay algo por arreglar" (conectar Google, usuario del CRM y Neodata).

Todo queda en `%LOCALAPPDATA%\Programs\Bitacora`. Las actualizaciones llegan con el botón **Actualizar programa** (hace `git pull`). Detalle completo: [`docs/DESPLIEGUE.md`](docs/DESPLIEGUE.md).

**Para desarrollo:**
1. Python 3.12+ y `python tools/instalar_deps.py .` (instala lo del `uv.lock` en `.venv`).
2. Copiar `config.local.example.toml` a `config.local.toml` y llenar rutas y credenciales.
3. Abrir con `Bitacora.cmd` (o `Bitacora.cmd consola` para ver errores). Pruebas: `python -m pytest`.

Guía para programadores: [`docs/DESARROLLO.md`](docs/DESARROLLO.md).

> Los íconos de la app (`icono-192.png`, `icono-512.png`) no se suben porque el repo no admite imágenes; la app funciona sin ellos (usa `icono.svg`).

## Dependencias y permisos

- Windows 10/11, Python 3.12+, Git, Edge o Chrome.
- **Downloader** (`dl`): herramienta aparte del mismo autor que hace las descargas del CRM, Neodata y GPH. Se instala junto con la Bitácora.
- Cuenta de Google de la empresa con permiso de edición sobre la bitácora de dispersiones.
- Usuario propio del CRM y de Neodata.
- **Sin contraseñas en el código:** viven en `config.local.toml` y en `credenciales/` de cada PC, que no se suben.

## Sistemas

CRM Terrenos (panel de dispersión, reestructuras, historiales) · Neodata / BI Maderas (pagos y estados de cuenta) · Sistema Cobranza GPH · Google Sheets (bitácora de dispersiones y Control UPGRADE, este último solo lectura).
