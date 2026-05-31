# CV web de Noemí — cómo usarlo en EducaMadrid

Tres archivos:

| Archivo | Para qué |
|---|---|
| `cv_noemi_preview.html` | **Abrir en el navegador** para ver el diseño antes de nada (doble clic). |
| `cv_noemi.css` | Estilos → caja **"Css"** de la página en EducaMadrid. |
| `cv_noemi.html` | Contenido → portlet **"Contenido web"** (vista de código fuente). |

> Los datos se han extraído del PDF mediante OCR y ya están rellenos (nombre, contacto,
> experiencia, formación, idiomas y formación complementaria). **Repasa el texto** por si el
> OCR coló alguna errata y corrige lo que haga falta en `cv_noemi.html` o en EducaMadrid.

## Pasos en EducaMadrid (Liferay)

1. **Revisar diseño:** doble clic en `cv_noemi_preview.html`. Prueba también la impresión
   (Ctrl+P) y el modo móvil (F12 → icono de móvil).
2. **CSS:** Administración → Páginas → abre la página destino
   (`p_l_id=42965320`) → caja **"Css"** → pega TODO el contenido de `cv_noemi.css` → Guardar.
3. **HTML:** en esa página, **Añadir aplicación → Contenido web** (o edita la existente) →
   en el editor, abre la **vista de código fuente** (botón `<>` o "Código fuente") →
   pega TODO el contenido de `cv_noemi.html` → Publicar.
4. **Revisar datos:** confirma email/teléfono y cualquier detalle del CV.
5. **Verificar:** pulsa **Ver páginas** y revisa la página publicada (mejor en ventana de
   incógnito) para confirmar que el estilo se aplica.

## Notas

- El editor de "Contenido web" suele **borrar las etiquetas `<style>`**; por eso el CSS va
  en la caja "Css" de la página y el HTML va sin estilos embebidos.
- Todo el CSS está encapsulado bajo `.cv-noemi`, así que **no afecta** al resto del sitio.
- El `preview.html` sí lleva estilos embebidos porque es solo para verlo en tu ordenador.
