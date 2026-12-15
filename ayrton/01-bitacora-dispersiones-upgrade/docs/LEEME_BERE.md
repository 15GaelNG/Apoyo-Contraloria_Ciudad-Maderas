# Bitácora Upgrade: cómo usarla

Con un botón, la Bitácora descarga lo del CRM y Neodata, revisa lote por lote y crea **la pestaña del día en tu
libro** («DISPERSIONES REESTRUCTURA 2026»). Cada lote trae la etiqueta sugerida, las observaciones del motor y las
alertas de sistemas.

---

## Todos los días

1. Doble clic en **Bitácora**, en el Escritorio. Se abre como un programa, en su propia ventana.
2. Presiona **Generar mi hoja del día**. Puedes seguir trabajando mientras tanto.
3. Al terminar aparece **¡Listo!** con el botón **Abrir mi hoja**. La pestaña nueva se llama como siempre, por
   ejemplo «26 NOVIEMBRE 2026», y queda junto a la de ayer.

**Si ya generaste la de hoy**, el botón dice **Actualizar la hoja de hoy**. Solo trae lo nuevo del CRM:
- **No** crea otra pestaña.
- **No** toca OBSERVACIONES BERE ni tus columnas de seguimiento.
- **No** cambia las etiquetas que tú cambiaste.

---

## Tus etiquetas mandan

- Si cambias la etiqueta (COMENTARIO) de un lote, por ejemplo a CASAS, **la Bitácora la respeta** hoy y los días
  siguientes.
- Esos lotes se marcan con **fondo turquesa**: «este lote lo administras tú».
- Para que el motor vuelva a opinar, **deja la celda en blanco**. El turquesa se quita al instante.

---

## Si te pide algo

| Ves esto | Qué hacer |
|---|---|
| **«Hay algo por arreglar antes de empezar»** | Sigue los pasos que aparecen, uno por uno. Cada botón abre una ventana para entrar con tu cuenta. |
| **Google: Sin conectar** | **Conectar Google** y entra con tu cuenta de la empresa. |
| **Neodata o CRM en rojo** | **Entrar con Google**. Si no funciona, **Pegar sesión** (vienen los pasos ahí mismo). |
| **«Te llegó un código a tu correo»** | Abre tu correo, copia el código de Neodata y pégalo. |
| **No se pudo terminar** | Lee el mensaje. Si no sabes qué hacer, presiona **Mandar error a Ayrton**. |
| **«Fuera de horario»** | El CRM solo deja descargar el historial en horario de oficina (8:05 a 18:05). |

---

## Menú

- **Actualizar programa.** Baja las correcciones que haya subido Ayrton. Úsalo cuando él te avise. Si te pide
  reiniciar, usa **Cerrar Bitácora** y vuelve a abrirla.
- **Mandar error a Ayrton.** Deja un archivo `bitacora_error_….zip` en tu Escritorio. Mándaselo por correo o chat.
  **No lleva contraseñas.**
- **Cerrar Bitácora.** Cierra el programa. Si solo cierras la ventana, se apaga sola a los 5 minutos (nunca a media corrida).

---

## Primera vez (lo hace Ayrton contigo)

1. Descargar la carpeta **«Instalar Bitacora»** que te comparte Ayrton por Drive. Si baja como `.zip`, clic
   derecho → **Extraer todo**. Después, Ayrton la borra de Drive.
2. Doble clic en **`instalar.cmd`**. Se abre la ventana de instalación:
   - revisa tu computadora; si faltan Python o Git, los instala sola, sin permisos de administrador;
   - presiona **Instalar**. Tarda unos 10 minutos y puedes seguir trabajando.

   Las llaves y la credencial de Google se mueven solas a un lugar seguro. Todo queda en
   `C:\Users\<tú>\AppData\Local\Programs\Bitacora`, con el ícono **Bitácora** en tu Escritorio.
3. Presiona **Abrir Bitácora** y sigue los pasos de **«Hay algo por arreglar»**: Google, tu usuario del CRM y Neodata.

Si algo falla, la ventana dice en qué paso. Presiona **Copiar detalles para Ayrton** y mándaselos: no llevan
contraseñas. Volver a correr `instalar.cmd` repara sin borrar nada.
