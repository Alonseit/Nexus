# NEXUS — Sincronización Bidireccional Dual (Outlook + OneNote)

Esta guía documenta la arquitectura recomendada de **cola de salida (`syncOutbox`)** incorporada en **NEXUS** sin licencia Premium ni registro de apps en Entra ID:

> **Importante (v3.13+ del puente Windows):** [`scripts/nexus-onenote-bridge.ps1`](scripts/nexus-onenote-bridge.ps1) ya procesa de forma nativa **ambos** destinos por COM local (**OneNote Desktop** y **Outlook Desktop**: `outlook:create/update/delete` + importación entrante en ventana `-7..+90` días). **No ejecutes Power Automate Cloud para Outlook a la vez** que el motor Outlook del puente (si prefieres usar Power Automate para Outlook, arranca el puente con `-DisableOutlook`).

- **OneNote Desktop:** sincronizado mediante el puente local Windows [`scripts/nexus-onenote-bridge.ps1`](scripts/nexus-onenote-bridge.ps1) (API COM nativa).
- **Outlook (Calendario):** sincronizado localmente por el puente Windows (`-OutlookPastDays 7 -OutlookFutureDays 90`) o, alternativamente, en la nube mediante **Power Automate** (`Office 365 Outlook V4` con el puente en modo `-DisableOutlook`).

### Matriz real de alta y reglas de borrado bidireccional

| Origen | Tarea (`T`) | Nota (`N`) | Evento (`E`) | Notas importantes |
| :--- | :---: | :---: | :---: | :--- |
| **NEXUS** | ✓ | ✓ (`onenote:create`) | ✓ (`outlook:create` con `dueDate` + tag `outlook`) | Quitar `dueDate` a una tarjeta vinculada a Outlook marca aviso/error (el evento **sigue** en Outlook). |
| **Outlook** | ✓ *(ventana `-7..+90` d)* | ✕ | ✓ | Las reuniones con asistentes (`isMeeting`) no se cancelan ni cambian título/fecha desde NEXUS (solo `categories`). Al borrar en Outlook un evento vinculado a OneNote o BD 2027, NEXUS **desvincula Outlook** (`detached: true`) y conserva la tarjeta/nota. |
| **OneNote** | ✕ *(solo `To Do` BD 2027)* | ✓ | ✕ | Solo se leen de vuelta casillas `To Do` del bloque `Subtareas (NEXUS):` en páginas ya vinculadas a tareas padre de BD 2027 (`bd27SubId`). |

---

## 1. Cómo funciona (arquitectura dual sin bucles ni conflictos)

```text
[NEXUS en el navegador — Sincronización manual]
  1. Editas, creas, mueves, reprogramas, completas, archivas o borras tarjetas
     (los cambios se guardan en local sin escribir continuamente en OneDrive).
  2. NEXUS encola cada operación deduplicada en `syncOutbox` y actualiza `syncMeta`
     con contadores separados por destino:
       - syncMeta.lastWriter = "nexus"
       - syncMeta.pendingOutlookCount = <N>   (solo Outlook)
       - syncMeta.pendingOneNoteCount = <M>   (solo OneNote)
       - syncMeta.pendingCount = <N + M>
  3. Al pulsar «Sincronizar» (o Ctrl+S), NEXUS absorbe silenciosamente los `syncAcks`
     y el árbol de OneNote del JSON remoto y sobrescribe `onenote-kanban.json`
     desde la sesión actual. OneDrive sube el archivo.
            │
            ├──────────────────────────────┐
            ▼                              ▼
[Power Automate — solo Outlook]   [Puente Windows COM — solo OneNote]
  4a. Disparador OneDrive.          4b. Vigila el JSON local cada 3 s.
  5a. Condición:                    5b. Procesa únicamente:
      lastWriter == "nexus"             target == "onenote"
      AND pendingOutlookCount > 0       (create con posición/indentado,
  6a. Procesa solo target=="outlook"    update in-place, delete a papelera).
      (create / update).            6b. Conserva intactas las ops de Outlook,
  7a. Conserva Resto_Outbox         7b. Re-exporta el árbol `syncConfig.onenote.tree`,
      (ops de OneNote intactas),        escribe ACKs en `syncAcks` y guarda
      escribe ACKs y fija               `pendingOneNoteCount = 0`.
      lastWriter = "power_automate"
      y pendingOutlookCount = 0.
            │                              │
            └──────────────┬───────────────┘
                           ▼
[NEXUS en el navegador]
  8. Al abrir NEXUS (o pulsar «Recargar desde OneDrive») se carga la última
     sincronización completa, aplicando `syncAcks` e IDs/enlaces. Al volver a
     pulsar «Sincronizar» en la misma sesión, los `syncAcks` se absorben en
     silencio antes de sobrescribir para evitar duplicados en Outlook/OneNote.
     Si cierras la app con cambios sin sincronizar, el navegador te avisa antes.
```

### Alcance configurado por defecto en NEXUS

| Destino | Motor | Acciones enviadas desde NEXUS | Notas importantes |
| :--- | :--- | :--- | :--- |
| **Outlook (Calendario)** | **Power Automate Cloud** | `outlook:update` (título, fecha, hora inicio/fin, todo el día, categorías/etiquetas)<br>`outlook:create` (crear nuevo evento al activar Outlook o añadir la etiqueta `outlook` en una tarjeta con día concreto)<br>`outlook:delete` (al eliminar definitivamente una tarjeta vinculada; configurable y nunca al archivar) | La etiqueta del sistema `outlook` se excluye de `categories`. Al *archivar* una tarjeta, el evento de Outlook nunca se borra. |
| **OneNote Desktop** | **Puente Windows COM** (`nexus-onenote-bridge.ps1`) | `onenote:create` (sección en árbol, nota padre e indentado 1..3)<br>`onenote:update` (renombrar título + bloque visual NEXUS in-place)<br>`onenote:delete` (mover a la Papelera del bloc al eliminar tarjeta; no al archivar) | Ya **no hace falta** configurar ramas de OneNote en Power Automate. Sincroniza al instante en OneNote Desktop. |

---

## 2. Flujo Saliente en Power Automate (solo Outlook)

### Paso 1: Disparador y lectura del archivo
1. **Trigger:** `OneDrive for Business` → **When a file is modified** (selecciona tu archivo `onenote-kanban.json`).
2. **Action:** `OneDrive for Business` → **Get file content** (File: `Id` del trigger).
3. **Action:** `Data Operation` → **Parse JSON**:
   - **Content:** `body('Get_file_content')`
   - **Schema:** puedes descargarlo directamente desde NEXUS en *OneDrive → Bidireccional → Flujos Power Automate → Descargar Parse JSON (.json)* o usar el esquema siguiente:

```json
{
  "type": "object",
  "properties": {
    "version": { "type": "string" },
    "syncMeta": {
      "type": "object",
      "properties": {
        "protocolVersion": { "type": "string" },
        "lastWriter": { "type": "string" },
        "lastWriteAt": { "type": "string" },
        "revision": { "type": "integer" },
        "pendingCount": { "type": "integer" },
        "pendingOutlookCount": { "type": "integer" },
        "pendingOneNoteCount": { "type": "integer" }
      }
    },
    "syncOutbox": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "opId": { "type": "string" },
          "target": { "type": "string" },
          "action": { "type": "string" },
          "status": { "type": "string" },
          "cardId": { "type": "string" },
          "cardTitle": { "type": "string" },
          "externalId": { "type": "string" },
          "changedFields": { "type": "array", "items": { "type": "string" } },
          "payload": { "type": "object" }
        }
      }
    },
    "syncAcks": { "type": "array" },
    "syncHistory": { "type": "array" },
    "syncDeleted": { "type": "array" },
    "syncDeletedIds": { "type": "array", "items": { "type": "string" } },
    "syncConfig": { "type": "object" },
    "columns": { "type": "array" },
    "columnGroups": { "type": "array" },
    "cards": { "type": "array" },
    "tags": { "type": "array" },
    "archivedCards": { "type": "array" }
  }
}
```

### Paso 2: Condición anti-bucle (solo si hay pendientes de Outlook)
Añade un control **Condition**:
- Expresión izquierda:
  ```text
  and(equals(body('Parse_JSON')?['syncMeta']?['lastWriter'], 'nexus'), greater(coalesce(body('Parse_JSON')?['syncMeta']?['pendingOutlookCount'], 0), 0))
  ```
- Operador: `is equal to`
- Valor derecho: `true`
- En la rama **If no**: añade **Terminate** (`Succeeded`). Así, si solo editas notas de OneNote, Power Automate sale al instante sin tocar el archivo.

### Paso 3: Inicializar `varAcks` y separar Outlook de OneNote
En la rama **If yes**:
1. **Initialize variable:** `varAcks`, tipo `Array`, valor `[]`.
2. **Filter array** (`Filtrar_Outlook` — operaciones que procesará Power Automate):
   - **From:** `body('Parse_JSON')?['syncOutbox']`
   - **Condition (modo avanzado):**
     ```text
     @and(equals(item()?['target'], 'outlook'), equals(item()?['status'], 'pending'))
     ```
3. **Filter array** (`Resto_Outbox` — conserva intactas las operaciones de OneNote para el puente local):
   - **From:** `body('Parse_JSON')?['syncOutbox']`
   - **Condition (modo avanzado):**
     ```text
     @not(equals(item()?['target'], 'outlook'))
     ```

### Paso 4: Recorrer `Filtrar_Outlook` (`Apply to each`) + `Switch`
Añade un **Apply to each** sobre `body('Filtrar_Outlook')` (con *Concurrency Control* = `1`) y dentro un **Switch** evaluando:

```text
concat(items('Apply_to_each')?['target'], ':', items('Apply_to_each')?['action'])
```

Solo necesitas **3 casos** en el **Switch**:

#### Caso 1: `outlook:update`
- Acción: **Office 365 Outlook → Update event (V4)**
  - **Calendar id:** tu calendario (`Calendar`)
  - **Id:** `items('Apply_to_each')?['externalId']`
  - **Subject:** `items('Apply_to_each')?['payload']?['subject']`
  - **Start time:** `items('Apply_to_each')?['payload']?['startDateTime']`
  - **End time:** `items('Apply_to_each')?['payload']?['endDateTime']`
  - **Time zone:** `items('Apply_to_each')?['payload']?['timeZone']`
  - **Is all day event?:** `items('Apply_to_each')?['payload']?['isAllDay']`
  - **Categories:** `items('Apply_to_each')?['payload']?['categories']`
- Acción siguiente: **Append to array variable (`varAcks`)**:
```json
{
  "opId": "@{items('Apply_to_each')?['opId']}",
  "cardId": "@{items('Apply_to_each')?['cardId']}",
  "target": "outlook",
  "action": "update",
  "status": "synced",
  "externalId": "@{items('Apply_to_each')?['externalId']}",
  "processedAt": "@{utcNow()}"
}
```

#### Caso 2: `outlook:create`
- Acción: **Office 365 Outlook → Create event (V4)** con los mismos campos que `outlook:update` (sin `Id`).
- Acción siguiente: **Append to array variable (`varAcks`)** devolviendo el nuevo `id` creado:
```json
{
  "opId": "@{items('Apply_to_each')?['opId']}",
  "cardId": "@{items('Apply_to_each')?['cardId']}",
  "target": "outlook",
  "action": "create",
  "status": "synced",
  "externalId": "@{outputs('Create_event_(V4)')?['body/id']}",
  "processedAt": "@{utcNow()}"
}
```

#### Caso 3: `outlook:delete`
- Acción: **Office 365 Outlook → Delete event (V2)**
  - **Calendar id:** tu calendario (`Calendar`)
  - **Id:** `items('Apply_to_each')?['externalId']`
- Acción siguiente: **Append to array variable (`varAcks`)**:
```json
{
  "opId": "@{items('Apply_to_each')?['opId']}",
  "cardId": "@{items('Apply_to_each')?['cardId']}",
  "target": "outlook",
  "action": "delete",
  "status": "synced",
  "externalId": "@{items('Apply_to_each')?['externalId']}",
  "processedAt": "@{utcNow()}"
}
```

> **Manejo de errores recomendado:** envuelve cada rama en un `Scope` (*Try*) y añade un bloque paralelo con *Run after → has failed* que añada a `varAcks` un objeto con `"status": "error"` y `"error": "@{result('Scope_Try')}"`. NEXUS mostrará la insignia roja y el botón **Reintentar**.

### Paso 5: Guardar la confirmación (`ACK`) preservando OneNote
Fuera del `Apply to each`:
1. Usa **Compose** (`Nuevo_JSON`) para actualizar `syncAcks`, `syncOutbox` (conservando `Resto_Outbox`) y `syncMeta`:
```text
setProperty(
  setProperty(
    setProperty(
      body('Parse_JSON'),
      'syncAcks',
      union(coalesce(body('Parse_JSON')?['syncAcks'], json('[]')), variables('varAcks'))
    ),
    'syncMeta',
    json(concat(
      '{"protocolVersion":"1.0","lastWriter":"power_automate","lastWriteAt":"',
      utcNow(),
      '","revision":',
      coalesce(body('Parse_JSON')?['syncMeta']?['revision'], 1),
      ',"pendingCount":',
      length(body('Resto_Outbox')),
      ',"pendingOutlookCount":0,"pendingOneNoteCount":',
      length(body('Resto_Outbox')),
      '}'
    ))
  ),
  'syncOutbox',
  body('Resto_Outbox')
)
```
2. **Action:** `OneDrive for Business` → **Update file** sobre `onenote-kanban.json` con contenido `outputs('Nuevo_JSON')`.

Al guardar con `lastWriter: "power_automate"` y `pendingOutlookCount: 0`, Power Automate no vuelve a dispararse (**cero bucles**) y cualquier operación de OneNote pendiente sigue intacta para que el puente local la procese.

---

## 3. Ajuste recomendado en tus flujos entrantes existentes (Outlook / OneNote → NEXUS)

Para que tus flujos **entrantes** actuales convivan en armonía con los motores salientes:

1. **Establece `syncMeta.lastWriter = "power_automate"`** al escribir cambios entrantes en `onenote-kanban.json` (y conserva intactos `syncOutbox`, `syncConfig`, `syncAcks`, `syncHistory`, `syncDeleted` y `syncDeletedIds` del JSON actual).
2. **Evita resucitar tarjetas borradas en NEXUS:** antes de crear una tarjeta nueva desde OneNote u Outlook, comprueba que su ID no esté en `syncDeletedIds`:
   ```text
   not(contains(coalesce(body('Parse_JSON')?['syncDeletedIds'], json('[]')), items('Apply_to_each')?['id']))
   ```
   *(Además, NEXUS filtra automáticamente en cliente cualquier tarjeta reimportada que figure en `syncDeleted`.)*
3. **Guarda los IDs reales en cada tarjeta importada:**
   - Para Outlook: guarda `outlookEventId` (o usa `id: "out_<eventId>"`).
   - Para OneNote: guarda `onenote.pageId` (o usa `id: "on_<pageId>"`), además de `onenote.desktopUri` y `onenote.webUrl`.

---

## 4. Puente local Windows para OneNote Desktop (`scripts/nexus-onenote-bridge.ps1`)

El puente sustituye por completo las ramas de OneNote en Power Automate y desbloquea capacidades que la API cloud no soporta: **árbol completo de secciones (`Bloc › Grupo de secciones › Sección`)**, **lista de notas existentes**, **inserción debajo de otra nota con indentado exacto (niveles 1..3)** y **sincronización instantánea en OneNote Desktop**.

### Cómo ejecutarlo en Windows
1. Abre **OneNote Desktop** (Microsoft 365 / Office para Windows).
2. Descarga el script desde **NEXUS → Centro de Sincronización Bidireccional → Configuración → Descargar puente (.ps1)**.
3. Ejecuta en PowerShell en la carpeta donde lo guardaste:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1
   ```
   - **Autoarranque silencioso al iniciar Windows (recomendado):**
     ```powershell
     powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1 -InstallStartup
     ```
     *(Crea un acceso directo oculto en la carpeta de Inicio de Windows. Para quitarlo: añade `-UninstallStartup`.)*
   - **Una sola pasada puntual (sin dejarlo abierto):** añade `-Once`.
   - **Ruta explícita del JSON** (si no quieres autodetección en OneDrive): añade `-JsonPath "C:\ruta\a\onenote-kanban.json"`.

### Qué hace automáticamente
- **Exporta el árbol jerárquico** (`syncConfig.onenote.tree`) con todos los **blocs → grupos de secciones (anidados) → secciones → páginas existentes (`id`, `title`, `level` 1..3)** y sincroniza `syncConfig.onenote.sections` con `groupPath`.
- **Responde al botón «Actualizar árbol»** de NEXUS (`syncConfig.onenote.treeRefreshRequestedAt`) en menos de 3 segundos.
- **Ejecuta `onenote:create` con posición e indentado exactos** (`insertAfterPageId`, `indentMode: "same" | "child"`, `targetPageLevel: 1..3`), saltando subpáginas existentes cuando se inserta al mismo nivel para no adoptarlas, y devolviendo `externalId`, `desktopUri` y `webUrl` en `syncAcks`.
- **Ejecuta `onenote:update` y `onenote:delete`** (mueve la página a la papelera del bloc en OneNote Desktop).
- **Subtareas de BD 2027 como *To Do* en OneNote (`payload.todos`):** cada operación de OneNote (`create` y `update`) incluye opcionalmente `payload.todos` (`[{ id, title, done }]`), generado a partir de las subtareas vinculadas del proyecto BD 2027 (`bd27SubId`). En `onenote:create`, el HTML incluye `<div data-id="nexus-todos">` con párrafos `<p data-tag="to-do">` / `<p data-tag="to-do:completed">`. En el puente Windows COM, `Update-PageTitleAndMeta` mantiene un bloque `Subtareas (NEXUS):` usando el `TagDef` nativo **To Do** (`symbol="3"`) y casillas `completed="true|false"` sincronizadas desde NEXUS.
- **Sincronización de vuelta *To Do* OneNote → NEXUS (`inbound_todos`):** cada `-OneNoteTodoPollSeconds` (por defecto `20` s; `0` para desactivar), el puente Windows lee el bloque `Subtareas (NEXUS):` de cada página padre vinculada a BD 2027 (solo si esa tarjeta no tiene una operación `onenote` pendiente en `syncOutbox`), tanto si ya tiene subtareas como si todavía no tiene ninguna. Si cambia el estado de una casilla o se añaden nuevas líneas *To Do* en ese bloque, emite un ACK exclusivo del puente de escritorio:
  ```json
  {
    "opId": "in_on_todo_<hash>",
    "cardId": "<parentCardId>",
    "cardTitle": "<título padre>",
    "target": "onenote",
    "action": "inbound_todos",
    "status": "synced",
    "signature": "<hash>",
    "todos": [
      { "cardId": "<childCardId>", "title": "<título>", "done": true },
      { "cardId": "", "title": "<nueva subtarea>", "done": false, "isNew": true }
    ],
    "processedAt": "2026-12-21T10:00:00Z"
  }
  ```
  NEXUS aplica `inbound_todos` antes del manejo genérico de ACKs (sin tocar `syncOutbox`): mueve cada subtarea existente a/desde la columna Hecho, actualiza `sub.done` en BD 2027 (omitiendo tarjetas cuyo `updatedAt` local sea posterior a `processedAt`), y para los elementos `isNew: true` crea la subtarea en `bd2027.tasks[].subs` y su tarjeta hija correspondiente en NEXUS (evitando duplicados por título).
- **Cero conflictos con Power Automate:** solo procesa `target == "onenote"`, deja intactas las operaciones `outlook` en `syncOutbox` y mantiene `syncMeta.lastWriter` sin alterar si todavía queda alguna operación de Outlook pendiente (`pendingOutlookCount > 0`).

---

## 5. Sincronización Android / Móvil en 1 toque (Repositorio Privado GitHub ↔ Espejo OneDrive)

En Android, las políticas corporativas Intune / MAM / Perfil de Trabajo y el menú *Compartir* de OneDrive impiden sobrescribir directamente `onenote-kanban.json` desde el navegador. Para trabajar desde Android en 1 toque:

1. **Crea un repositorio Privado en GitHub** (por ejemplo `Alonseit/nexus-data`).
2. **Crea un Fine-Grained Personal Access Token** en *GitHub → Settings → Developer settings → Personal access tokens → Fine-grained tokens*:
   - **Repository access:** *Only select repositories* → selecciona únicamente `nexus-data`.
   - **Repository permissions:** *Contents* → **Read and write**.
3. **En tu PC Windows (una sola vez):** ejecuta el puente pasando `-GitHubRepo` y `-GitHubToken` junto con `-InstallStartup`:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1 -GitHubRepo "Alonseit/nexus-data" -GitHubToken "github_pat_..." -InstallStartup
   ```
   - El script verifica el acceso, cifra el token localmente con **Windows DPAPI** en `%LOCALAPPDATA%\Nexus\github-sync.config.json` (sin exponerlo nunca en el JSON ni en los argumentos del acceso directo de Inicio), reinicia el puente en segundo plano y sube tu `onenote-kanban.json` actual de OneDrive al repositorio privado.
   - El puente comprueba cambios cada 10 s mediante cabeceras condicionales `If-None-Match` (`ETag`, coste 0 de cuota en respuestas `304 Not Modified`).
   - Para borrar la configuración guardada en el PC en cualquier momento: añade `-ClearGitHubConfig`.
4. **En Android:** abre NEXUS, pulsa **Conectar nube → Conectar nube GitHub (1 toque)…**, introduce `Alonseit/nexus-data` y el mismo token, y pulsa **Guardar y sincronizar**.
   - Al abrir NEXUS en Android se descarga automáticamente la última versión (conservando cualquier edición offline pendiente si cerraste sin sincronizar).
   - Al pulsar **Sincronizar**, NEXUS absorbe primero `syncAcks`, árbol de OneNote y eventos entrantes de Outlook, guarda en GitHub, y el puente Windows vuelca los cambios a tu OneDrive de empresa y ejecuta al instante las acciones de Outlook y OneNote.
