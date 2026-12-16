# Bitácora Upgrade — guía para desarrollo

## Flujo
```
config.toml ─┐
             ▼
fuentes/ (adaptadores) ──► expediente.py (builder) ──► motor.py + reglas/ ──► salidas/ ──► hojas.py
 lee descargas y la          un Expediente por lote      cadena de reglas      tablas        Google Sheets
 bitácora de Bere            (datos ya interpretados)    puras, sin IO         y formatos    (gateway seguro)
```

| Carpeta / archivo | Responsabilidad | Hace IO |
|---|---|---|
| `config.toml`, `config.py` | Personas, rutas, tasas, umbrales, id del Sheet, pestañas protegidas | lee 1 archivo |
| `modelo.py` | Datos del dominio: `Expediente`, `Hallazgo`, `Resultado`, `Etiqueta` | no |
| `fuentes/` | Un adaptador por fuente (`SISTEMA`, `CARPETA`, `TERMINADA`, `leer()`) | sí |
| `expediente.py` | Junta las fuentes e interpreta (fecha de jurídico, leyenda, depósitos…) | no |
| `reglas/` | Una regla por archivo; `REGLAS` define el orden de negocio | no |
| `motor.py` | La primera regla que bloquea decide; todas aportan motivos | no |
| `salidas/` | Presentadores: pestaña del día, evidencia, LÉEME, consulta, formatos | no |
| `hojas.py` | Escribe en Sheets; solo en pestañas `AUTO …` y nunca en `no_tocar` | sí |
| `cli.py` | `generar`, `publicar`, `validar` | sí |

## Recetas

**Agregar una regla**
1. `reglas/mi_regla.py` con `def mi_regla(e, ctx) -> Hallazgo | list[Hallazgo] | None`.
   Devuelve `Hallazgo(etiqueta=...)` si bloquea; solo `motivo`/`revisar` si informa.
2. Agrégala a `REGLAS` en `reglas/__init__.py` en el lugar que le toca.
3. Prueba en `tests/test_reglas.py` con el caso real que la motivó.

**Agregar una fuente**
1. `fuentes/mi_fuente.py` con `SISTEMA`, `CARPETA`, `TERMINADA` y `leer(carpeta) -> dict`.
2. Regístrala en `DESCARGAS` (`fuentes/__init__.py`).
3. Interpreta lo que necesites en `expediente.py` (agrega el campo a `Expediente`).

**Agregar una persona**: `asignados` en `config.toml`. Nada más.

## Reglas de la casa
- El motor **nunca descarga por su cuenta** ni modifica el Downloader: lee `descargas/`.
- Las reglas no hacen IO: así se prueban sin servidor ni Google (`uv run python -m pytest`).
- Las pruebas usan los números de casos reales (CLMH-102, ALHH-094, CINC-048…).
- Datos personales (nombres, pagos) solo en `salida/` y en el Sheet; `salida/` no se versiona.
- Ejecutar siempre con `uv run python -X utf8 -m bitacora …` (Windows bloquea los `.exe` de la venv).

## App de Bere (desde 23-nov-2026)

- **Cómo corre:** `Bitacora.cmd` → Python oficial (firmado) → `tools/arranque.py` → `bitacora app`.
  Se abre http://127.0.0.1:8765 (solo localhost). Nunca usa el `python.exe` del `.venv`, porque Smart
  App Control lo bloquea.
- **Piezas:**
  - `correr.py`: la corrida completa: revisar, lotes, costo (`--dry-run`), descargar, generar y publicar.
    Emite eventos y deja un log en `salida/corridas/<fecha>/log.jsonl`.
  - `app/servidor.py`: el servidor (librería estándar, SSE).
  - `app/utiles.py`: estado, Neodata, Google, actualizar y paquete de error.
  - `app/estatico/index.html`: la página.
- **Desde la terminal:** `bitacora correr --todos [--solo-costo] [--si]`.
- **Config:** `config.toml` es compartida (va en el repo). `config.local.toml` es de cada PC (no va al
  repo; plantilla en `config.local.example.toml`).
- **Candados:**
  - Solo se escribe en pestañas "AUTO ".
  - Nunca se publica en la bitácora real de Bere salvo `[sheet] permitir_bitacora_real = true`.
  - `dl` se corre con `--yes` solo después del "Sí" de la persona.
  - `tope_peticiones` es el máximo de peticiones por corrida.
- **Instalar:** `tools/instalar.cmd`.
  - Clona los dos repos con deploy keys de solo lectura.
  - Instala solo las dependencias con `tools/instalar_deps.py`.
  - El código se toma de la carpeta, así que un `git pull` se usa sin reinstalar.

### Ciclo de arreglos
1. Bere manda el `bitacora_error_*.zip` (log, versiones y resumen; sin credenciales).
2. Reproducir: copiar `lotes.txt` y correr `bitacora generar --todos` con las descargas del día.
3. Arreglar, agregar una prueba con el caso y correr `pytest`.
4. Commit y push a `main`.
5. Bere presiona **⟳ Actualizar programa** (`git pull --ff-only`). Si cambió `pyproject.toml`, que
   vuelva a correr `instalar.cmd`.

## Descarga incremental (desde 23-nov-2026)

Medido con dos días de datos: en 3 días solo cambiaron **4 de 83 ventanitas**, y siempre solo la parte de
Neodata. El panel no trae el dinero de Neodata. "Verificar montos" (`restructure-payments`) sí lo trae:
detectó el único caso de dinero nuevo real (MGUH-033) sin falsas alarmas.

- **Completo cada día:** panel y reporte (1 petición cada uno) y "Verificar montos" (1 por lote del reporte).
  Este último es el detector de dinero nuevo.
- **Solo lo que cambió** (`incremental.py`, `SENALES`):

  | Fuente | Se vuelve a bajar si… | Plazo de la red de seguridad |
  |---|---|---|
  | Ventanita | dinero nuevo o cambio en el panel | 7 días |
  | Estados de cuenta | dinero nuevo | 14 días |
  | Historiales | cambió el estatus en el panel | 14 días |

  También entran siempre los lotes que nunca se han bajado. Si un lote se pidió hace poco y no salió, no se
  reintenta a diario: espera `dias_sin_senal`.
- **Red de seguridad escalonada:** desde la mitad del plazo, cada día se refresca una tajada de los más viejos
  (n/plazo). Así no vence todo el mismo día y ninguno pasa del plazo. Existe porque el CRM a veces reacomoda la
  cuenta nueva/anterior sin que cambie el dinero (DURH-113, TABH-081 y ZAZH-021 cambiaron así).
- **Lectura:** `fuentes.base.leer_varias` junta hasta 21 días y toma de cada lote su descarga más reciente. La
  regla `vigencia` pide revisar si la ventanita usada es más vieja que su plazo.
- **Costo:** se aprueba un estimado (lo que ya se sabe + 5% de margen). Si al bajar "Verificar montos" resulta
  que cambiaron más lotes de los estimados, se vuelve a preguntar.
- **Traza:** `salida/corridas/<fecha>/lotes_<fuente>.txt` y `motivos_<fuente>.json` (por qué se bajó cada lote).
- **Apagar:** `[descarga] incremental = false`.
- **Números:** un día nuevo sin incremental eran ~3,500 peticiones (~6 h). Con incremental son ~700–1,100
  (~1.2–1.8 h).

**Para bajarlo más (cambios del lado del Downloader, en una sesión abierta allá):**
1. Un modo de la ventanita que pida **solo `getStatusNeodata`**, que es lo único que cambia: 1 petición en
   lugar de 4.
2. Una fuente **masiva** de pagos aplicados de Neodata (todos los lotes en una petición). Reemplazaría a las
   ~350 de "Verificar montos".

### Ventanita con `--neodata-only` (24-nov)
- El Downloader (commits ca8f45f y 1204ed2) pide solo `getStatusNeodata` si ya tiene una respuesta anterior
  del lote; las demás partes las copia. Pide la ventanita completa si cambió la Marca, la rama o el disparador
  del botón, o `abonadoAnterior`/`Comisiones_Pagadas` en el panel.
  Con eso, la ventanita de todos los lotes cuesta ~1 petición por lote (~418 en lugar de ~1,669). Por eso el
  motor ya no la elige incremental: la baja **toda** cada día (`[descarga] ventana_solo_neodata = true`).
- Su `--dry-run` da el costo fino solo en el texto `plan.costo`: `correr._peticiones` lo lee de ahí.
- JSON nuevo: `_origen` (de qué día es cada parte) y `_completa_por` (por qué bajó la completa).
- **Semana de prueba:** cada corrida deja `salida/corridas/<fecha>/comparacion_senales.json`. Compara el dinero
  nuevo según Neodata (folio o fecha de aplicación nuevos en `getStatusNeodata`) contra "Verificar montos". Con
  los datos del 20 y el 23 coincidieron: 1 caso (MGUH-033), 82 sin cambio y ninguna falsa alarma. Si en una
  semana siguen coincidiendo, "Verificar montos" se deja solo para los lotes sin ventanita (~350 peticiones
  menos por día).
- No hay fuente masiva de pagos con los permisos actuales. Para tenerla habría que pedir en Neodata acceso a
  "Depósitos aplicados" o abrir "Master cobranza" en el CRM y grabar un HAR.

### Sin "Verificar montos" (24-nov)
`restructure-payments` (~350 peticiones diarias) ninguna regla lo usaba: solo era el detector de dinero nuevo
para la descarga incremental. Desde que la ventanita se baja de todos cada día (`--neodata-only`) y el estado
de cuenta solo de los ~23 lotes con leyenda de mensualidad (que ahora se bajan completos), ya no hace falta:
`[descarga] verificar_montos = false`. Si se prende otra vez, vuelve como detector, junto con la comparación de
señales. Además, los lotes que ya no están en el panel de Dispersión (YA DISPERSADO) no se descargan por lote.
Corrida diaria: ~480 peticiones (~42 min a 5 s).
