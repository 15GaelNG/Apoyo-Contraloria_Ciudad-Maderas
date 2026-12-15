# Eficiencia de ventas (Casas)

Reporte mensual de eficiencia de ventas de Casas. La app descarga del CRM con el Downloader (`dl`), arma el reporte
con el motor en Python, lo publica en un Google Sheet y deja el Excel con el formato de Contraloría.

## Usarla (sin programar)

Se instala con el paquete «Instalar Eficiencia» (doble clic en `instalar.cmd`). Lo arma `tools/empaquetar.py`.
Después: ícono «Eficiencia» en el Escritorio.

## Desarrollo

1. Python 3.12 o más nuevo. `python tools/instalar_deps.py .` instala las dependencias en `.venv` (versiones del `uv.lock`).
2. Copia `config.local.example.toml` a `config.local.toml` y llena tus rutas (Downloader, descargas, pdftotext),
   el id del Google Sheet y tu cliente OAuth de Google.
3. El Downloader (`dl`) va aparte, con tus credenciales del CRM en su `.env`.
4. Abrir la app: `Eficiencia.cmd`. Línea de comandos: `python -X utf8 tools/arranque.py eficiencia --help`.
5. Pruebas: `python -m pytest -q tests` (con `.venv\Lib\site-packages` y `src` en `PYTHONPATH`).

Windows bloquea el `python.exe` del `.venv` (Smart App Control): por eso todo corre con el Python instalado y
`tools/arranque.py` le agrega los paquetes del `.venv`.

## Lo que no va en el repo

- `config.local.toml`, tokens y credenciales de Google: cada PC los suyos.
- `datos/` y `salida/`: traen nombres de asesores y clientes.

## Reglas al descargar del CRM

Siempre `--dry-run` primero; más de 30 peticiones se confirman; una descarga a la vez; no bajar el intervalo
(el servidor es de toda la oficina).
