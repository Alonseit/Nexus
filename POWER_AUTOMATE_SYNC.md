# NEXUS — Sincronización Bidireccional con Outlook y OneNote (Power Automate)

Esta guía documenta el protocolo de **cola de salida (`syncOutbox`)** incorporado en **NEXUS** para sincronizar cambios en ambos sentidos con **Outlook** y **OneNote** a través de `onenote-kanban.json` en OneDrive y **Power Automate** (compatible con cuentas corporativas Microsoft 365 sin registro de apps en Entra ID ni licencia Premium).

---

## 1. Cómo funciona (arquitectura anti-bucle)

```text
[NEXUS en el navegador]
  1. Editas, creas, mueves, reprogramas, completas, archivas o borras una tarjeta.
  2. NEXUS encola la operación deduplicada en `syncOutbox` dentro de `onenote-kanban.json`
     y actualiza:
       - syncMeta.lastWriter = "nexus"
       - syncMeta.pendingCount = <N>
  3. OneDrive sincroniza el archivo JSON a la nube.
            │
            ▼
[Power Automate — Flujo Saliente]
  4. Disparador: OneDrive for Business → "When a file is modified" (onenote-kanban.json).
  5. Condición anti-bucle: solo continúa si:
       syncMeta.lastWriter == "nexus"  AND  syncMeta.pendingCount > 0
  6. Filtra `syncOutbox` donde `status == "pending"` y ejecuta cada operación en Outlook / OneNote.
  7. Escribe el resultado en `syncAcks` (incluyendo los nuevos IDs/enlaces creados),
     cambia `syncMeta.lastWriter = "power_automate"` y `syncMeta.pendingCount = 0`,
     y actualiza `onenote-kanban.json` en OneDrive.
            │
            ▼
[NEXUS en el navegador]
  8. NEXUS detecta el cambio remoto (al volver a la pestaña o cada 25 s), recarga el JSON,
     procesa `syncAcks`, vincula los nuevos `outlookEventId` / `onenote.pageId` / `desktopUri` / `webUrl`,
     pasa las operaciones a `syncHistory` y actualiza las insignias a "Sincronizado".
```

### Alcance configurado por defecto en NEXUS

| Destino | Acciones enviadas desde NEXUS | Notas importantes |
| :--- | :--- | :--- |
| **Outlook (Calendario)** | `outlook:update` (título, fecha, hora inicio/fin, todo el día, categorías/etiquetas)<br>`outlook:create` (crear nuevo evento al activar Outlook o añadir la etiqueta `outlook` en una tarjeta con día concreto) | **Nunca borra** eventos de Outlook al eliminar o archivar tarjetas en NEXUS. La etiqueta del sistema `outlook` se excluye de `categories`. |
| **OneNote** | `onenote:create` (crear nueva página en la sección elegida)<br>`onenote:update` (renombrar título + bloque visual de estado: columna, prioridad, fecha/semana, etiquetas, completada/archivada)<br>`onenote:delete` (al eliminar definitivamente una tarjeta vinculada; no al archivar) | Incluye tanto `createPageHtml` / `statusHtml` (conector estándar OneNote Business) como `graphPatchCommands` (para Graph HTTP si está disponible). |

---

## 2. Flujo Saliente en Power Automate (NEXUS → Outlook y OneNote)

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
        "pendingCount": { "type": "integer" }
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

### Paso 2: Condición anti-bucle
Añade un control **Condition**:
- Expresión izquierda: `and(equals(body('Parse_JSON')?['syncMeta']?['lastWriter'], 'nexus'), greater(body('Parse_JSON')?['syncMeta']?['pendingCount'], 0))`
- Operador: `is equal to`
- Valor derecho: `true`
- En la rama **If no**: añade **Terminate** (`Succeeded`) para terminar inmediatamente sin tocar el archivo.

### Paso 3: Inicializar acumulador de ACKs y filtrar pendientes
En la rama **If yes**:
1. **Initialize variable:** `varAcks`, tipo `Array`, valor `[]`.
2. **Filter array** (`Filtrar_pendientes`):
   - **From:** `body('Parse_JSON')?['syncOutbox']`
   - **Condition:** `item()?['status']` `is equal to` `pending`

### Paso 4: Recorrer cada operación (`Apply to each`) + `Switch`
Añade un **Apply to each** sobre `body('Filtrar_pendientes')` (con *Concurrency Control* = `1` para evitar escrituras simultáneas) y dentro un **Switch** evaluando:

```text
concat(items('Apply_to_each')?['target'], ':', items('Apply_to_each')?['action'])
```

Configura los 5 casos del **Switch**:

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
- Acción siguiente: **Append to array variable (`varAcks`)** devolviendo el nuevo `id` creado para que NEXUS enlace la tarjeta automáticamente:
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

#### Caso 3: `onenote:create`
- Acción: **OneNote (Business) → Create page in a section**
  - **Notebook Key:** tu bloc de notas (o el correspondiente a `items('Apply_to_each')?['payload']?['notebookName']`)
  - **Notebook Section:** `items('Apply_to_each')?['payload']?['sectionId']`
  - **Page Content:** `items('Apply_to_each')?['payload']?['createPageHtml']`
- Acción siguiente: **Append to array variable (`varAcks`)** devolviendo el nuevo Page ID y los enlaces directo y web:
```json
{
  "opId": "@{items('Apply_to_each')?['opId']}",
  "cardId": "@{items('Apply_to_each')?['cardId']}",
  "target": "onenote",
  "action": "create",
  "status": "synced",
  "externalId": "@{outputs('Create_page_in_a_section')?['body/id']}",
  "desktopUri": "@{outputs('Create_page_in_a_section')?['body/links/oneNoteClientUrl/href']}",
  "webUrl": "@{outputs('Create_page_in_a_section')?['body/links/oneNoteWebUrl/href']}",
  "sectionId": "@{items('Apply_to_each')?['payload']?['sectionId']}",
  "processedAt": "@{utcNow()}"
}
```

#### Caso 4: `onenote:update`
- **Opción A — Conector estándar OneNote (Business) (sin Premium):**
  - Acción: **OneNote (Business) → Update page content**
    - **Page Id:** `items('Apply_to_each')?['externalId']`
    - **Page Content:** `items('Apply_to_each')?['payload']?['statusHtml']`
  - Añade el bloque visual de estado actualizado (columna, prioridad, fecha, etiquetas, completada/archivada) en la página.
- **Opción B — Con Microsoft Graph HTTP (si tu organización permite HTTP con Entra ID):**
  - `PATCH https://graph.microsoft.com/v1.0/me/onenote/pages/@{items('Apply_to_each')?['externalId']}/content`
  - Header: `Content-Type: application/json`
  - Body: `items('Apply_to_each')?['payload']?['graphPatchCommands']`
  - Esta opción renombra el título nativo de la página (`target: "title"`) **y** reemplaza in-place `<div data-id="nexus-meta">` sin duplicar bloques.
- En ambos casos, añade el ACK a `varAcks` con `status: "synced"`.

#### Caso 5: `onenote:delete`
- **Opción A — Con Microsoft Graph HTTP (borrado real de la página):**
  - `DELETE https://graph.microsoft.com/v1.0/me/onenote/pages/@{items('Apply_to_each')?['externalId']}`
- **Opción B — Alternativa conector estándar OneNote (Business):**
  - El conector estándar de OneNote en Power Automate no incluye una acción nativa *Delete page*. Como alternativa sin Premium, usa **Update page content** con `items('Apply_to_each')?['payload']?['statusHtml']`, que estampa un banner rojo **`[BORRADA EN NEXUS]`** en la página para identificarla y purgarla manualmente.
- Añade el ACK a `varAcks` con `status: "synced"`.

> **Manejo de errores recomendado:** envuelve cada rama en un `Scope` (*Try*) y añade un bloque paralelo configurado con *Run after → has failed* que añada a `varAcks` un objeto con `"status": "error"` y `"error": "@{result('Scope_Try')}"`. NEXUS mostrará la insignia roja en la tarjeta y un botón **Reintentar** en el Centro Bidireccional.

### Paso 5: Guardar la confirmación (`ACK`) sin disparar bucles
Fuera del `Apply to each`:
1. Usa **Compose** (`Nuevo_JSON`) para reconstruir el objeto raíz cambiando únicamente `syncAcks`, `syncOutbox` y `syncMeta`:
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
      ',"pendingCount":0}'
    ))
  ),
  'syncOutbox',
  json('[]')
)
```
2. **Action:** `OneDrive for Business` → **Update file** sobre `onenote-kanban.json` con contenido `outputs('Nuevo_JSON')`.

Al guardar con `lastWriter: "power_automate"` y `pendingCount: 0`, el disparador de OneDrive se detendrá instantáneamente en el Paso 2 (**cero bucles**).

---

## 3. Ajuste recomendado en tus flujos entrantes existentes (Outlook / OneNote → NEXUS)

Para que tus flujos **entrantes** actuales convivan en armonía con el flujo saliente:

1. **Establece `syncMeta.lastWriter = "power_automate"`** al escribir cambios entrantes en `onenote-kanban.json` (y conserva intactos `syncOutbox`, `syncConfig`, `syncAcks`, `syncHistory`, `syncDeleted` y `syncDeletedIds` del JSON actual).
2. **Evita resucitar tarjetas borradas en NEXUS:** antes de crear una tarjeta nueva desde OneNote u Outlook, comprueba que su ID no esté en `syncDeletedIds`:
   ```text
   not(contains(coalesce(body('Parse_JSON')?['syncDeletedIds'], json('[]')), items('Apply_to_each')?['id']))
   ```
   *(Además, NEXUS filtra automáticamente en cliente cualquier tarjeta reimportada que figure en `syncDeleted`.)*
3. **Guarda los IDs reales en cada tarjeta importada:**
   - Para Outlook: guarda `outlookEventId` (o usa `id: "out_<eventId>"`).
   - Para OneNote: guarda `onenote.pageId` (o usa `id: "on_<pageId>"`), además de `onenote.desktopUri` y `onenote.webUrl`.
4. **(Opcional) Autocompletar secciones de OneNote:** un flujo programado semanal puede ejecutar `OneNote (Business) → Get sections in notebook` y volcar el array `[{ "id": "...", "name": "...", "notebookName": "..." }]` en `syncConfig.onenote.sections` para que aparezcan automáticamente en el selector de NEXUS al crear nuevas páginas.

---

## 4. Puente local Windows para OneNote Desktop (`scripts/nexus-onenote-bridge.ps1`)

Microsoft Graph y el conector cloud de Power Automate permiten crear páginas en una sección de OneNote, pero **siempre al final y a nivel 1** (la API cloud no permite elegir debajo de qué página insertarla ni crearla como subpágina indentada).

Para desbloquear el **árbol completo de secciones (`Bloc › Grupo de secciones › Sección`)**, la **lista de notas existentes** y la **inserción exacta debajo de otra nota (mismo nivel o `+1` indentado / subpágina)** —además de sincronizar al instante en OneNote Desktop sin necesidad de abrir OneNote Web— NEXUS incluye el puente ligero sin dependencias [`scripts/nexus-onenote-bridge.ps1`](scripts/nexus-onenote-bridge.ps1).

### Cómo ejecutarlo en Windows
1. Abre **OneNote Desktop** (Microsoft 365 / Office para Windows).
2. Descarga el script desde **NEXUS → Centro de Sincronización Bidireccional → Configuración → Descargar puente (.ps1)** (o usa `scripts/nexus-onenote-bridge.ps1` del repositorio).
3. Ejecuta en PowerShell:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\nexus-onenote-bridge.ps1
   ```
   - Autodetecta `onenote-kanban.json` dentro de tus carpetas de OneDrive; si quieres especificar la ruta exacta:
     ```powershell
     powershell -ExecutionPolicy Bypass -File .\scripts\nexus-onenote-bridge.ps1 -JsonPath "C:\Users\TU_USUARIO\OneDrive\onenote-kanban.json"
     ```
   - Para una sola pasada (exportar árbol + procesar cola y salir), añade `-Once`.

### Qué hace automáticamente
- **Exporta el árbol jerárquico** (`syncConfig.onenote.tree`) con todos los **blocs → grupos de secciones (anidados) → secciones → páginas existentes (`id`, `title`, `level` 1..3)** y sincroniza la lista plana `syncConfig.onenote.sections` con `groupPath`.
- **Responde al botón «Actualizar árbol»** de NEXUS (`syncConfig.onenote.treeRefreshRequestedAt`) en menos de 3 segundos.
- **Ejecuta `onenote:create` con posición e indentado exactos** usando los campos del payload:
  - `sectionId`, `sectionName`, `notebookName`, `sectionGroupPath`
  - `insertAfterPageId`, `insertAfterPageTitle`
  - `indentMode` (`"same"` o `"child"`) y `targetPageLevel` (`1`, `2` o `3`)
  - Cuando `indentMode == "same"`, salta automáticamente las subpáginas existentes de la nota de referencia para no adoptarlas por error.
  - Devuelve `externalId` (`pageId`), `desktopUri` (`onenote:...`) y `webUrl` en `syncAcks` y re-exporta el árbol inmediatamente.
- **También ejecuta `onenote:update` y `onenote:delete`** (mueve la página a la papelera del bloc en OneNote Desktop).
- **Convivencia con Power Automate Cloud:** el puente procesa **solo** las operaciones con `target == "onenote"` y deja intactas las operaciones de `target == "outlook"` en `syncOutbox` para que tu flujo de Power Automate las siga atendiendo. Si ya usas el puente para OneNote, puedes desactivar los casos `onenote:*` en el `Switch` de Power Automate para evitar duplicados.

