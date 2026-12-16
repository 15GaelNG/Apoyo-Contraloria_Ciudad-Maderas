# Trabajo de Ayrton Sepúlveda Chowel

**Puesto:** Auxiliar de Análisis de Datos · Control Interno (apoyo a Contraloría)

Código y documentación de las automatizaciones que desarrolló Ayrton. Cada carpeta tiene su `README.md` con la problemática, el antes y después, cómo funciona, la instalación, las dependencias y los sistemas que usa.

## Proyectos

| # | Proyecto | Tecnología | Usuario | Estado |
|---|---|---|---|---|
| 01 | [Bitácora de dispersiones Upgrade](01-bitacora-dispersiones-upgrade/) | Python (app local) + Google Sheets + instalador PowerShell | Especialista de dispersiones Upgrade | ✅ Entregado y en uso diario |
| 02 | [Atrasos de casas](02-atrasos-de-casas/) | Google Apps Script (web app + menú en Sheets) + Python | Analista de atrasos de Casas Premium | ✅ Entregado · en marcha en paralelo |
| 03 | [Eficiencia de ventas (Casas)](03-eficiencia-ventas-casas/) | Python (app local) + Google Sheets + Excel | Analista del reporte de eficiencia | ✅ Entregado e instalado |

## Cómo se parecen

Los proyectos 01 y 03 son **programas de escritorio** con el mismo molde:

- se instalan con doble clic en `instalar.cmd`, **sin permisos de administrador**, en `%LOCALAPPDATA%\Programs\…`;
- se abren desde un ícono del Escritorio como una ventana propia (es una página local en `127.0.0.1`, nadie más en la red la ve);
- descargan los datos con el **Downloader** (`dl`), una herramienta aparte del mismo autor que entra al CRM, Neodata y GPH con el usuario de cada persona y respeta un ritmo lento para no saturar los servidores;
- se actualizan con el botón **Actualizar programa**;
- nunca guardan contraseñas en el código: cada PC tiene su `config.local.toml` y su carpeta `credenciales/`, que no se suben.

El proyecto 02 vive completo en Google (Apps Script + Sheets), así que no se instala nada en la PC de la usuaria.

## Qué no se sube

Excel, CSV, descargas del CRM, salidas, capturas, videos y transcripciones de las juntas: traen datos de clientes o de personas. Se conservan en la PC del autor.
