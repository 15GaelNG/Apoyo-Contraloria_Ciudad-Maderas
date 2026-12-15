# Cómo subir tu trabajo al repositorio (Jorge y Ayrton)

Cada integrante sube lo suyo en su sección: `jorge/` o `ayrton/`. No modifiques las carpetas de otra persona.

## 1. Acceso
El repositorio es **privado**. Gael te invita como colaborador (GitHub → *Settings → Collaborators → Add people*). Acepta la invitación que llega a tu correo de GitHub.

## 2. Estructura de tu sección
Una carpeta por proyecto, numerada:
```
jorge/
├── README.md                 Índice de tus proyectos (actualiza la tabla)
├── 01-nombre-del-proyecto/
│   ├── README.md             Ver plantilla abajo
│   ├── apps-script/ | vba/ | scripts/ | ...   (código)
│   └── docs/                 Guías técnicas en .md (opcional)
└── 02-...
```

## 3. Plantilla del README de cada proyecto
1. **Título y tabla:** tecnología, archivos, usuario, manual, estado.
2. **Problemática:** cómo se hacía antes y qué problema causaba.
3. **Antes y después:** tabla comparativa.
4. **Cómo funciona:** pasos y qué hace cada archivo o módulo.
5. **Instalación:** pasos para dejarlo funcionando desde cero.
6. **Dependencias y permisos.**
7. **Sistemas** con los que interactúa (CRM, Help Desk, carpetas de red, etc.).

Toma como ejemplo cualquier proyecto de `gael/`.

## 4. Qué SÍ y qué NO se sube
| Sí | No |
|---|---|
| Código: `.gs`, `.html`, `.js`, `.bas`, `.py`, `.ps1`, `.bat`, `.m`, `appsscript.json` | Excel con datos (`.xlsx`, `.xlsm`, `.xlsb`), `.csv`, bases, descargas del CRM |
| README y guías técnicas en `.md` | Manuales Word/PDF con capturas, imágenes, videos |
| Contraseñas de macros u otras herramientas, **solo** en `CREDENCIALES.md` | Tokens de sesión, datos de clientes |

Las macros de Excel se exportan como módulos `.bas` (Editor VBA → clic derecho en el módulo → *Exportar archivo*).

## 5. Formas de subirlo
**Desde la web (más fácil):** entra a tu carpeta en GitHub → *Add file → Upload files* → arrastra tus archivos → escribe un mensaje como "Jorge: agrega proyecto X" → *Commit changes*.

**Con Git:**
```
git clone https://github.com/15GaelNG/Apoyo-Contralor-a-_-Ciudad-Maderas
git checkout -b jorge/proyecto-x
# copia tus archivos a jorge/...
git add jorge/
git commit -m "Jorge: agrega proyecto X"
git push -u origin jorge/proyecto-x
```
y abre un *Pull request* para que Gael lo revise.
