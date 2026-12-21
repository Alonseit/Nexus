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
- **Sincronización bidireccional (Outbox en JSON + Power Automate):** cualquier cambio hecho en NEXUS (título, fecha/hora, todo el día, etiquetas/categorías, columna, prioridad, completada, archivada, creación o borrado en OneNote) se encola automáticamente en `syncOutbox` con protección anti-bucle (`syncMeta.lastWriter`), sin necesidad de licencia Premium ni apps de Azure/Entra ID. Consulta [`POWER_AUTOMATE_SYNC.md`](./POWER_AUTOMATE_SYNC.md).
- **Sincronización manual sin servidor (OneDrive / File System Access API):** carga la última versión al abrir la app, trabaja en local sin observación ni escrituras continuas, y fuerza la sobrescritura del JSON desde la sesión activa con el botón **Sincronizar** (`Ctrl+S`), absorbiendo silenciosamente los `syncAcks` y avisando antes de cerrar si quedan cambios sin subir.
- **Sincronización Android / Móvil en 1 toque (Nube GitHub Privado ↔ Espejo OneDrive):** evita las restricciones Intune/MAM y la falta de sobrescritura de OneDrive en Android leyendo y guardando directamente por HTTPS contra un repositorio privado de GitHub, espejado automáticamente con tu `onenote-kanban.json` de OneDrive de empresa mediante `scripts/nexus-onenote-bridge.ps1` (con token cifrado localmente mediante Windows DPAPI).
- **Plan BD 2027 integrado:** gestiona metas, objetivos, tareas y subtareas; al pasar una tarea al Kanban, sus subtareas se crean como subtareas reales en NEXUS (sin página propia en OneNote) y se incorporan a la nota padre de OneNote con la etiqueta nativa **To Do** (`payload.todos`).
- **Sincronización OneNote → NEXUS de casillas *To Do*:** el puente Windows (`scripts/nexus-onenote-bridge.ps1`) lee de vuelta las casillas marcadas/desmarcadas y las nuevas líneas *To Do* escritas en el bloque `Subtareas (NEXUS):` cada `-OneNoteTodoPollSeconds` (por defecto `20` s), emitiendo ACKs `inbound_todos` para actualizar o crear las subtareas en NEXUS y BD 2027.
- **Instalable como PWA:** funciona en ventana propia en Chrome, Edge, Android e iOS con soporte offline gracias a `manifest.json` y `sw.js`.

## Uso rápido

1. Abre **https://alonseit.github.io/Nexus/** en Chrome, Edge o Brave.
2. *(Opcional)* Pulsa **Instalar App** en la barra superior para añadir **NEXUS** como aplicación de escritorio o móvil.
3. **En PC:** pulsa **Abrir JSON (OneDrive)** o **Crear JSON (OneDrive)** para vincular tu archivo `onenote-kanban.json`.
4. **En Android / Móvil:** pulsa **Conectar nube → Conectar nube GitHub (1 toque)…**, introduce tu repositorio privado (ej. `Alonseit/nexus-data`) y un *Fine-Grained Token* (`Contents: Read and write`), y ejecuta una vez en tu PC el comando PowerShell mostrado para enlazar `OneDrive ↔ GitHub`.
5. Abre **Sincronización → Bidireccional (Outlook / OneNote)** para consultar la cola de cambios, configurar tus secciones de OneNote y descargar el puente Windows.

## Estructura del proyecto

- `index.html` — Aplicación completa autocontenida (HTML, CSS y JavaScript).
- `POWER_AUTOMATE_SYNC.md` — Guía completa paso a paso y esquema JSON para sincronización bidireccional con Power Automate.
- `manifest.json` — Metadatos e iconos de la Progressive Web App.
- `sw.js` — Service Worker para caché offline y carga rápida.
- `nexus-icon.png` / `nexus-icon-192.png` — Iconos de la aplicación (512×512 y 192×192).
- `assets/Nexus.jpeg` — Imagen de portada de la marca NEXUS.
