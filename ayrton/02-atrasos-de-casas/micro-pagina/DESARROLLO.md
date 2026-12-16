# Reportes especiales · Contraloría (micro página en Apps Script)

Hub web (login de Google, solo el dominio) para los reportes especiales de Contraloría. El primer módulo es
**Atrasos de casas**: descarga diaria del CRM Casas, Excel semanales por departamento y los lotes de la semana en la hoja
de seguimiento de Silvia. **Todo lo demás lo lleva Silvia en esa hoja** (diseño definitivo «dead-simple», 07/12/2026).

## Cómo se trabaja

- Node vía fnm (en PowerShell: `fnm env | Out-String | Invoke-Expression`); clasp 3 (`rootDir: ./src`).
- `npm test`: la lógica contra `generar_atrasos.py` y la revisión de los `.html`. `npm run push` prueba y sube.
- `npm run fixture` arma `tests/fixtures/` desde las descargas de `dl` (datos de clientes: **no van a git**).
- `npm run estilo` vuelve a copiar el estilo de la Bitácora Upgrade (`DISPERSION DE COMISIONES UPGRADE/motor/src/bitacora/app/estatico`).
  Los sistemas de Contraloría se ven iguales: navy #06263A + oro #B4A169, Poppins, Alpine.js, íconos Lucide.

- **clasp desde `D:\Usuarios\…` con U mayúscula.** Si la ruta está en minúsculas (`D:\usuarios`), clasp 3 falla con
  "Content directory is a symlink". `npm run push` sube el código; `npm run deploy` además actualiza la versión
  publicada de la web app (mismo enlace).
- Proyecto: dueña `auxiliar6datos.ci@ciudadmaderas.com`, scriptId en `.clasp.json`. Web app:
  `https://script.google.com/a/macros/ciudadmaderas.com/s/AKfycbwx7wHKI_WSlROtGb5lLJS6A4eLZvYmK4Y7fSLnQpkqYu-XrWtqhVL7De_4qauihmYF9w/exec`

## Reglas

- **Archivos `.html`:** dentro de `<script>`/`<style>` nunca dos diagonales seguidas ni diagonal-asterisco (Apps Script
  los borra aunque estén en un string), y solo `Index.html` lleva scriptlets (`include`). `tests/html.test.js` lo revisa.
- **CRM Casas = servidor compartido de toda la oficina.** `CrmCasas.gs` va a 6 s entre peticiones, nunca en paralelo
  (LockService) y entra con **un solo intento**: si la contraseña no pasa, se marca `CRM_RECHAZADA` y todo se detiene
  hasta que un ADMIN la actualice. No relajes nada de eso.
- **La lógica de atrasos es un port 1:1** de `../01 Atrasos de casas/generador/generar_atrasos.py`. `atrasos/Logica.gs`
  no toca Apps Script (corre en Node); si cambia una regla, cambia la prueba y el LEEME del generador.
- Credenciales solo en ScriptProperties (`CRM_USUARIO`, `CRM_PASSWORD`), capturadas desde la página por un ADMIN.
  Nunca en git, en la hoja ni en la bitácora.

## La hoja de seguimiento de Silvia (definitivo, 07/12/2026)

**Por qué así:** el usuario pidió algo «dead-simple» que Silvia se pueda quedar, como la Bitácora de Bere. Entre el
30/11 y el 07/12 se probaron y **se borraron**:
- el dictamen en la página (bandeja, modo revisión, catálogo, «el motor decide», mandar a CH);
- el menú grande en el Sheet.

Está en git, por si alguna vez hace falta. **No reintroducir complejidad sin que lo pidan.**

**El sistema:**
- descarga diaria a las 8:00;
- lunes a las 8:30, el Excel por área y `Evaluador.volcar` de los lotes a la pestaña **«Seguimiento»** del Sheet OM-02;
- `Evaluador.anotarExceles` escribe la pestaña oculta **«Excel de la semana»**;
- `Atrasos.anotarPendientes` (al abrir la página y diario) anota las semanas que falten.

**La hoja** (`../01 Atrasos de casas/evaluador/hoja_simple.py --hoja <id>`; usa los ayudantes de
`construir_evaluador.py`):
- **Silvia llena:** Avisé el · ¿Contestaron? · ¿Se multa? (Sí/No/Una parte) · Justificación · Días que perdono · Ejecutivo correcto ·
  Comentario · Registrado en CH.
- **La hoja calcula:**
  - días nuevos (no cobra doble; incluye «Histórico previo»);
  - responsables y montos por puesto (Tarifas, Línea por área; contrato de obra, solo Director);
  - Vence (48 h hábiles con «Inhábiles»);
  - Decisión: sin respuesta y vencido = «Sí»;
  - Estado.
- **Para que Silvia confíe (07/12):** «¿Por qué?» (fórmula: «Detalle del atraso», que escribe `volcar` con lo que
  contó el CRM, + lo ya reportado antes); «Hoy en el CRM» (`Evaluador.actualizarHoy`, con la descarga más reciente:
  al descargar, tras `volcar` y desde `anotarPendientes` una vez por descarga, ScriptProperty `HOY_EN_CRM`); notas en
  los encabezados (`NOTAS` de `hoja_simple.py`). Migración de hojas existentes: `evaluador/agregar_explicacion.py`.
- **Justificación y candados (07/12):** con ¿Se multa? = No / Una parte, ¿Contestaron? = Sí y «Justificación» (lista de la
  pestaña «Justificaciones», catálogo OM-02 J-01…J-08 + «Otra» con Comentario) son obligatorias. La columna oculta
  «Qué no cuadra» da el primer problema; con algo ahí, Decisión queda vacía (sin multa) y Estado = «Revisa: …».
  Colores: gris oscuro = aún no se llena, amarillo = falta, rojo = sobra. Migración: `evaluador/agregar_justificacion.py`.
- **«Para CH»:** fórmula con las 16 columnas de « DESC. ATRASOS CASAS». El DEPTO sale de «Línea por área» →
  «Deptos CH», sin acentos, con aviso si falta. Silvia copia, pega y marca «Registrado en CH».
- **Pestañas:** Seguimiento, Para CH, Tarifas, Línea por área, Inhábiles, Deptos CH; ocultas: Histórico previo, Lotes
  excluidos, Excel de la semana. Lo viejo se borró el 07/12; el respaldo está en `evaluador/respaldos/`, fuera de git.
- **«Histórico» (08/12, lo pidió Silvia):** `Evaluador.archivar` (desde `Atrasos.anotarPendientes`: cada mañana y al abrir
  la página) pasa los renglones «Cerrado · …» de «Seguimiento» a «Histórico» (renglón completo por encabezado +
  «Pasó al histórico»; «Evidencia» como HYPERLINK) y luego los borra. «Días de semanas anteriores» también busca ahí
  (MATCH por encabezado) para no cobrar doble; `volcar` no vuelve a agregar lo archivado; «Ver historial del lote» lo
  incluye; la página de evidencia lo abre en solo lectura. Migración: `evaluador/historico.py`.
- **Relevos (09/12):** «Línea por área» G «Desde (relevo)». Director…Coordinador y el respaldo de «Responsable
  (ejecutivo)» toman, por puesto, el «Desde» más reciente ≤ «Semana» del renglón (vacío = siempre): el atraso se le cobra
  a quien estaba esa semana, aunque siga abierto. Los borradores usan esas columnas. Migración: `evaluador/relevos.py`.
- **Borradores por área (09/12):** solo los puestos que el área tiene en «Línea por área» (`puestosPorArea_`); antes
  Jurídico llevaba Subdirector/Gerente/Coordinador «(por confirmar)» y sumaban monto.

**El menú de la hoja** (`menu-hoja/`, proyecto pegado al Sheet; Real `11ehNmpb…`, Pruebas `1TbDtS4M…`):
- ✉ Crear borradores: lotes «Por avisar», un borrador por área en el Gmail de quien da clic, con el Excel si se pide;
- 📁 Abrir la carpeta de la semana;
- ➕ Agregar incidencia (07/12): lote, error, ejecutivo (obligatorio → «Ejecutivo correcto») y fecha del correo → renglón
  Tipo «Incidencia», «Días de atraso» 1, «Estatus CRM» = «INCIDENCIA: error»; el área se elige en la celda (lista de
  «Línea por área», toda la columna B la tiene); vacía = «Revisa: elige el área». Fechas en la zona de la hoja (Los Ángeles).
  `menuIncidenciaPorNumero` = versión anterior (área por número), fuera del menú.
- 🔎 Ver historial del lote (07/12): el del renglón activo (o lo pregunta); semanas de «Seguimiento» + «Histórico previo»
  y «Movimientos del lote (detalle)», en una ventana de solo lectura.
- Rebotes (07/12): «Días nuevos» amarillo con `UMBRAL_REBOTES` (3) vueltas o más y aviso en «¿Por qué?»
  (`evaluador/agregar_rebotes.py`).
- Solo avisos nativos: **nunca `google.script.run`**, que se cuelga con varias cuentas de Google abiertas.
- Prueba: `tests/menu-hoja.test.js`.

**La página:**
- Inicio y Atrasos de casas (descargas, generar, Excel), Bitácora y Configuración;
- «Hoja de seguimiento ↗» abre el Sheet;
- `borradores/` ya no se publica como web app: su `Codigo.gs` es la fuente del armado del correo para el menú.

Guía de media página para Silvia: `../01 Atrasos de casas/Guía rápida - Evaluador.md`.

## Dos entornos: Real y Pruebas (desde 01/12/2026)

Mismo código, dos proyectos de Apps Script. Lo que los distingue vive en sus ScriptProperties, nunca en el código.

| | Real | Pruebas |
|---|---|---|
| Proyecto | `.clasp.json` (`1m8BSo4…`), `npm run deploy` | `.clasp.pruebas.json` (`1tEYAB0K…`), `npm run deploy:pruebas` |
| `ENTORNO` | vacío / REAL | `PRUEBAS` (lo pone `instalarPruebas()`, una vez, desde el editor) |
| CRM | descarga diaria + activadores | **nunca** (`CrmCasas.noEnPruebas`), sin activadores |
| Días / historial | los suyos | propios → carpeta «reproducir» (`REPRODUCIR_ID`) → los del Real (`DATOS_REAL_ID`), solo lectura |
| Hoja de seguimiento (Sheet OM-02) | `1Cbyi92…` | `1RcXHN…` (`PRUEBAS_ID` en `Evaluador.gs`) |
| Menú de la hoja | `menu-hoja/.clasp.json` (`11ehNmpb…`), `npm run deploy:hoja` | `menu-hoja/.clasp.pruebas.json` (`1TbDtS4M…`), `npm run deploy:hoja:pruebas` |

- Al cambiar código: `npm run deploy` **y** `npm run deploy:pruebas` (y `deploy:hoja*` si cambió el menú o `borradores/`).
- Pruebas: franja fija «PRUEBAS» y «Reiniciar pruebas» (borra sus semanas generadas).
- Semanas pasadas: `entornos/reproducir.py` convierte los snapshots del servidor al formato de la API y los sube a
  «reproducir» (token `drive.file`); luego «Generar semana» en Pruebas. `--validar` compara contra `dl`.
- **Nunca** correr `instalarPruebas()` en el proyecto Real.

## Piezas

| Archivo | Qué hace |
|---|---|
| `Web.gs` | `doGet`, `instalar()`, `probarCrm()`, las `api…` de la página (sin seguimiento) |
| `Acceso.gs` | correo de Google + pestaña USUARIOS (ADMIN / LECTURA); el dueño siempre es ADMIN |
| `Config.gs` | IDs en ScriptProperties, pestañas de la hoja de datos, `sembrar()` desde `ConfigInicial.gs` |
| `CrmCasas.gs` | login, cookie `session_casascrm`, ritmo, reintentos; `enProceso()` e `historial()` |
| `Almacen.gs` / `Bitacora.gs` | JSON en Drive / una fila por corrida, con candado |
| `Tareas.gs` | activadores: L–V 8:00 descarga; lunes 8:30 genera la semana anterior |
| `Modulos.gs` | los reportes del menú (un reporte nuevo = una entrada aquí) |
| `atrasos/` | `Logica` (puro), `ConfigInicial`, `Excel` (Sheet temporal → .xlsx), `Modulo` (descargar/generar/estado, `anotarPendientes`), `Evaluador` (vuelca los lotes a «Seguimiento» y anota los Excel) |
| `menu-hoja/src/Menu.gs` | menú «Atrasos» del Sheet: ✉ borradores, 📁 carpeta y ➕ incidencia (+ `Borradores.gs` copiado de `borradores/src/Codigo.gs`) |

## Drive

```
Reportes especiales · Contraloría/
  Reportes especiales · Contraloría – datos   (USUARIOS, BITACORA, ATRASOS_*, FESTIVOS)
  datos/casas/en_proceso/AAAA-MM-DD.json + indice.json
  datos/casas/historial/<idProceso>.json
  salidas/atrasos-casas/SEMANA dd AL dd MMM AA/*.xlsx + resumen.json ; semanas.json
```
