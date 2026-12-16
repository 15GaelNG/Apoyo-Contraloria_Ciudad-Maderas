# Despliegue de la Bitácora en otra PC (Bere o una PC de prueba)

Cómo llega la Bitácora (motor + Downloader) a otra computadora, cómo se instala y cómo se actualiza. Se armó y
probó el 25-nov-2026.

---

## 1. La estrategia

| Decisión | Qué se eligió | Por qué |
|---|---|---|
| Dónde corre | **En la PC de quien dispersa**: Bere, con sus propios usuarios | Las descargas quedan a su nombre y no dependen de la PC de Ayrton |
| Cómo llega el código | **GitHub privado** + llaves de despliegue de solo lectura | Se actualiza con el botón «Actualizar programa» de la app (`git pull`) |
| Cómo se usa | **Solo con botón**: nada corre sin que la persona lo vea | Decisión de Ayrton |
| Instalación | **Ventana WPF** (`instalar.cmd` → `instalar.ps1`), sin permisos de administrador | WPF viene en todo Windows: no hay que instalar nada antes |

**Descartadas:**
- **Hosting gratuito** (Render, Fly, GitHub Actions): los datos de clientes saldrían a terceros, y Neodata entra con
  Google y a veces pide un código por correo.
- **Apps Script:** no corre Python y tiene un límite de 6 minutos por ejecución.
- **Un .exe con PyInstaller o Electron:** sin firma, lo bloquea Smart App Control.
- **Seguir en la PC de Ayrton:** solo sirve de puente.

---

## 2. Repositorios y llaves

| Repo (privado) | Rama | Qué es |
|---|---|---|
| `AyrtonSch/dispersiones-upgrade` | `main` | El motor (esta carpeta) |
| `AyrtonSch/downloader` | `master` | El Downloader. Todo cambio nuevo va a `master`, porque de ahí actualiza la PC de Bere |

**Push desde la PC de Ayrton:** por HTTPS, con la sesión de `gh`.

**Llaves de despliegue** (ed25519, **solo lectura**, una por repo):
- Están registradas en GitHub → Settings → Deploy keys.
- Viven en `C:\Users\Ciudad Maderas\.ssh\bitacora_motor` y `…\bitacora_downloader`. Las `.pub` ya están en GitHub.
- Se probaron: cada una clona solo su repo y GitHub le rechaza el push.
- Si una se filtra, se borra en GitHub y se genera otra. Con ellas nadie puede modificar nada.

**Lo que nunca sube al repo** (`.gitignore`):
- salidas (`/salida*/`, anclado a la raíz porque sin la «/» también ignoraba `src/bitacora/salidas/`, que es código);
- `config.local.toml`, credenciales, tokens, `.env*`, llaves;
- `*.xlsx`, `*.csv`, `*.npy`, `*.mp4` y las transcripciones.

**`.gitattributes`:** fuerza CRLF en los `.cmd`, `.bat` y `.ps1`, porque con LF `cmd` puede fallar.

---

## 3. El paquete que se le comparte a la persona

```
python tools/empaquetar.py                                   paquete normal (libro real de Bere)
python tools/empaquetar.py --prueba <ID copia> --nombre "…"  MODO PRUEBA (lee y publica en esa copia)
```

**Dónde queda:** se arma **fuera del repo**, en `…\DISPERSION DE COMISIONES UPGRADE\paquete_bitacora\Instalar Bitacora\`.

**Qué lleva**, con lista blanca (cualquier otra cosa se borra):
- `instalar.cmd` e `instalar.ps1`;
- `bitacora_motor` y `bitacora_downloader`;
- `cliente_oauth.json`, copiado del de Ayrton (`bitacora-upgrade.json`, cliente OAuth «Bitácora Upgrade») con ese nombre;
- `LEEME.txt`;
- `paquete.json`, solo en modo prueba.

**Se rechaza** el ID del libro real de Bere en modo prueba.

**Cómo compartirlo:** por Drive, **solo con el correo de quien instala** (Acceso general: *Restringido*). Cuando
termine la instalación, se borra de Drive. Nunca por correo.

---

## 4. El instalador (`tools/instalar.ps1`, ventana WPF)

**Identidad visual:** la misma de la app web (tokens de `app.css`):
- barra lateral navy con la marca dorada (un punto que se dispersa en tres) y los 6 pasos;
- tarjetas con sombra y botones dorados;
- el paso en curso con un arco dorado animado;
- transiciones suaves entre pantallas.

**Pantallas:**
1. **Antes de empezar:**
   - revisión en vivo de Python, Git, las llaves y la credencial de Google;
   - en modo prueba, una nota dorada.
2. **Instalando:** paso actual, barra de progreso, línea de estado y «Ver detalles».
3. **Listo:** botón «Abrir Bitácora».
4. **Error:** en qué paso falló, «Reintentar» y «Copiar detalles para Ayrton» (sin contraseñas).

**Los 6 pasos:**

| # | Paso | Qué hace |
|---|---|---|
| 1 | Revisar tu computadora | Busca Python ≥3.12 y Git. Si faltan, los instala con `winget --scope user` (sin admin) |
| 2 | Llaves y credenciales | Toma las llaves y `cliente_oauth.json` de la carpeta del instalador o de Descargas (aunque se llamen «… (1)») y los **mueve** a `.ssh` / `credenciales` |
| 3 | Bajar el programa | `git clone` / `pull --ff-only` de los dos repos, cada uno con su llave (`core.sshCommand`) |
| 4 | Instalar componentes | `instalar_deps.py` en cada repo, con **las versiones del uv.lock**, y el navegador de Playwright |
| 5 | Configurar | Crea `python_base.txt`, `config.local.toml` (solo si no existe), el `.env` del Downloader y la carpeta de descargas (el usuario del CRM se escribe en la Bitácora › Conexiones) |
| 6 | Acceso directo | «Bitácora» en el Escritorio, con su ícono (`bitacora.ico`) y la consola minimizada |

**Dónde instala:** en `%LOCALAPPDATA%\Programs\Bitacora`, sin pedir permisos de administrador.

**Repara si se vuelve a correr:** no pisa `config.local.toml` ni el `.env`. Comprobado.

**Logs:** quedan en `<carpeta>\instalacion\instalar_<fecha>.log`. La contraseña nunca va al log.

**Opciones para ensayos:**

| Opción | Para qué |
|---|---|
| `-Raiz <carpeta>` | Instalar en otra carpeta |
| `-Auto` | Instalar sin clics |
| `-Captura <carpeta>` | Guardar cada pantalla como PNG |
| `-Python <exe>` | Usar ese Python (para una PC sin `py` launcher) |

`instalar.cmd` solo abre la ventana (`powershell -STA -ExecutionPolicy Bypass -WindowStyle Hidden`).

---

## 5. Cambios en la app para que funcione en otra PC

- **Sin libro de pruebas:** `sheet.id` ya no es obligatorio si `permitir_bitacora_real = true`. La corrida se salta el
  libro de prueba cuando no existe.
- **Ventana tipo programa:** abre en Edge o Chrome con `--app`, sin pestañas ni barra.
- **Entrar sin consola:** botón «Entrar con Google» para CRM, Neodata y GPH (`/api/sistema/login`), con «Pegar
  sesión» como plan B.
- **Primer uso guiado:** si falta algo, el inicio lo enlista paso a paso, con su botón en cada renglón.
- **Modo prueba** (`[pc] modo_prueba = true`):
  - la app muestra la insignia «MODO PRUEBA»;
  - `publicar_bere` **se niega** si el libro configurado es el real (`bere_sheet_id_real`, el de `config.toml`).
- **Si algo falla con la consola minimizada,** aparece un aviso emergente.

---

## 6. Lo que encontraron los ensayos (ya corregido)

| Problema | Efecto | Arreglo |
|---|---|---|
| `instalar_deps.py` no respetaba el `uv.lock` | Bajó **polars 2.2.0**, que se cuelga al importar: la Bitácora no abría | Instala con el lock como restricciones de pip (fija 1.44.1), en una carpeta limpia que reemplaza la anterior |
| `libro_bere()` atrapaba `Exception`, pero sin Google sale `SystemExit` | En una PC recién instalada la app no cargaba, justo cuando hay que conectar Google | Revisa la sesión antes y atrapa también `SystemExit`. Tiene prueba |
| No existía la carpeta de descargas | La app la pedía como pendiente imposible de resolver | El instalador la crea |
| `.gitignore` con `salida*/` | El repo subía **sin** `src/bitacora/salidas/` | `/salida*/` |
| Variables de PowerShell que no distinguen mayúsculas (`$LAT`/`$lat`, `$S`/`$s`, `-Mono`/`$MONO`) | Una pisaba a la otra | Renombradas. Se revisan antes de cada cambio |
| Avance de git y Playwright | Cientos de líneas en el log | Solo se muestran en la línea de estado |

**Ensayos hechos en la PC de Ayrton:**
- `D:\BitacoraPrueba` (versión WinForms) y `D:\BitacoraPruebaWPF`: instalación nueva y reparación, las dos con código 0.
- La app instalada abre en modo prueba, sin pendientes, y guía para conectar Google y el CRM.

---

## 7. Google OAuth (`cliente_oauth.json`)

- **Qué es:** la credencial **de la app** (tipo Escritorio, proyecto `i-mariner-501715-q1`), no de una persona.
- **Qué hace la persona:** en la app presiona «Conectar Google», entra con **su** cuenta y acepta el permiso de hojas
  de cálculo. Puede salir el aviso «Google no verificó esta app»: se pasa con *Configuración avanzada → Ir a…*.
- **Pendiente de Ayrton:** revisar en Cloud Console el estado de la pantalla de consentimiento. Si está en *Testing*:
  - agregar el correo de la persona como usuario de prueba;
  - pasarla a *En producción*, porque en *Testing* la sesión caduca cada 7 días.

---

## 8. Siguientes pasos

1. **Copia del libro de Bere:** Ayrton hace **Archivo → Hacer una copia** y la comparte con el compañero como editor.
2. **Paquete de prueba:** `empaquetar.py --prueba <ID de la copia> --nombre "…"`, y subirlo a Drive restringido.
3. **Prueba en la PC del compañero:**
   - descargar la carpeta y doble clic en `instalar.cmd`;
   - abrir la Bitácora y conectar Google y Neodata;
   - Generar sobre la copia.
4. **Cuando funcione, para Bere:** paquete **normal** (sin `--prueba`), misma ruta.
5. **Un solo escritor en el libro real:** cuando Bere ya lo use, en la PC de Ayrton se pone
   `permitir_bitacora_real = false`.
6. **Limpieza opcional en la PC de Ayrton:** `D:\BitacoraPrueba`, `D:\BitacoraPruebaWPF` y
   `D:\usuarios\Ciudad Maderas\Documentos\_capturas_instalador`.
