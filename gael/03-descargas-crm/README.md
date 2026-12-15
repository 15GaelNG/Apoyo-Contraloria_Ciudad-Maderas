# 03 · Descargas CRM (historial y canceladas de comisiones)

Un **favorito de Chrome** (*bookmarklet*) que descarga en Excel bases completas del CRM Terrenos que antes se bajaban a mano, mes por mes y proyecto por proyecto.

| | |
|---|---|
| **Tecnología** | JavaScript que corre en la página del CRM con la sesión del usuario; genera `.xlsx` en el navegador |
| **Archivos** | `instalador/Instalar_Descargas_CRM.html` (v4, entregado) · `fuente/descargas_crm_v4.js` (código legible del favorito) · `fuente/descargas_crm_v5.js` y `fuente/modulo_reporte.js` (v5, base del proyecto 04) |
| **Usuarios** | Coordinación de Contraloría y especialistas de Comisiones |
| **Manual** | `MU Descargas CRM.docx` |
| **Estado** | ✅ Entregado y probado (dic-2026) |

## Problemática

El CRM Terrenos solo muestra el historial de comisiones filtrado por mes y proyecto. Para tener la base completa había que elegir cada combinación, exportar y unir los archivos a mano; la base de canceladas era una consulta pesada que se corría desde la consola del navegador. Era lento, propenso a errores y nadie más del equipo sabía hacerlo.

## Antes y después

| Antes | Después |
|---|---|
| Un filtro y una descarga por cada mes y proyecto | Un clic: se elige año(s) y meses y se descarga un Excel por año |
| Unir archivos a mano | El favorito junta todo, quita duplicados y agrega hojas **Resumen** y **Errores** |
| Canceladas con código en la consola | Opción "Comisiones › Canceladas" en el mismo menú, con reloj de espera y límite de 10 min |
| Si fallaba una consulta se perdía todo | Reintenta 3 veces; lo que falle se lista en la hoja **Errores** |

## Cómo funciona

1. El usuario inicia sesión en el CRM como siempre.
2. Da clic en el favorito **⬇ Descargas CRM** y elige el módulo:
   - **Comisiones › Historial (activos):** consulta `/Comisiones/getDatosHistorialGeneral/<mes>/<año>/<proyecto>/9` en paralelo (velocidad adaptable) y arma un Excel por año.
   - **Comisiones › Canceladas:** una consulta grande; descarga `COMISIONES_CANCELADAS_<FECHA>.xlsx`.
3. Si la sesión expira, avisa para volver a iniciar sesión.

**Solo lee** información con los permisos de quien lo usa; no modifica nada en el CRM.

## Instalación

1. Abrir `instalador/Instalar_Descargas_CRM.html` en Chrome.
2. Mostrar la barra de favoritos (`Ctrl + Shift + B`) y **arrastrar** el botón verde a la barra.
   - Alternativa: botón **Copiar código** → clic derecho en la barra → *Agregar página…* → pegar en URL.

Para modificar el código: editar `fuente/*.js`, minificar y volver a codificarlo como `javascript:` en el `href` del instalador.

## Dependencias y permisos

- Google Chrome (o Edge).
- Usuario del CRM con permiso de Contraloría para ver el historial de todos (con otros perfiles el CRM regresa solo las comisiones propias).
- Sin contraseñas guardadas: usa la sesión activa del navegador.

## Sistemas

CRM Terrenos (`maderascrm.gphsis.com`).
