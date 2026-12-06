<p align="center">
  <img src="./assets/Nexus.jpeg" alt="NEXUS — Notes · Calendar · Kanban" width="420" />
</p>

# NEXUS — Notes · Calendar · Kanban

Aplicación web progresiva (PWA) sin servidor intermedio que unifica **tablero Kanban**, **calendario** y **enlaces directos a OneNote / Outlook**, sincronizada mediante un archivo JSON local o en **OneDrive**.

**Demo / App en vivo (GitHub Pages):** https://alonseit.github.io/Nexus/

## Características principales

- **Tablero Kanban personalizable:** columnas editables con límites WIP, prioridades, etiquetas por categoría, agrupación, filtros y edición en lote.
- **Vista de calendario integrada:** semanas ISO, vista mensual/semanal y código de colores automático por categoría.
- **Integración con OneNote y Outlook:** pegado inteligente de vínculos de escritorio (`onenote:...`) y web, compatible con flujos de Power Automate.
- **Sincronización sin servidor (OneDrive / File System Access API):** autoguardado en tu propio archivo JSON en OneDrive, recarga silenciosa y resolución de conflictos.
- **Instalable como PWA:** funciona en ventana propia en Chrome, Edge, Android e iOS con soporte offline gracias a `manifest.json` y `sw.js`.

## Uso rápido

1. Abre **https://alonseit.github.io/Nexus/** en Chrome, Edge o Brave.
2. *(Opcional)* Pulsa **Instalar App** en la barra superior para añadir **NEXUS** como aplicación de escritorio o móvil.
3. Pulsa **Abrir JSON (OneDrive)** o **Crear JSON (OneDrive)** para vincular tu archivo `onenote-kanban.json`.

## Estructura del proyecto

- `index.html` — Aplicación completa autocontenida (HTML, CSS y JavaScript).
- `manifest.json` — Metadatos e iconos de la Progressive Web App.
- `sw.js` — Service Worker para caché offline y carga rápida.
- `nexus-icon.png` / `nexus-icon-192.png` — Iconos de la aplicación (512×512 y 192×192).
- `assets/Nexus.jpeg` — Imagen de portada de la marca NEXUS.
