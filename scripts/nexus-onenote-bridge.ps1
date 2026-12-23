<#
.SYNOPSIS
  Puente local Windows v3.13 para NEXUS <-> OneNote Desktop + Outlook Desktop + Espejo Nube GitHub Privado.

.DESCRIPTION
  1. OneNote Desktop (COM):
     - Exporta el arbol real de OneNote Desktop (Blocs -> Grupos -> Secciones -> Paginas) en `syncConfig.onenote.tree`.
     - Procesa `onenote:create`, `onenote:update` (incluyendo movimientos jerarquicos y edicion quirurgica
       del bloque de estado sin tocar notas de usuario) y `onenote:delete` en `syncOutbox`, escribiendo ACKs en `syncAcks`.
     - Lee de vuelta las casillas **To Do** del bloque `Subtareas (NEXUS):` (subtareas BD 2027), incluyendo
       nuevas lineas escritas en OneNote (`isNew: true`), y emite ACKs `inbound_todos` en `syncAcks` (`-OneNoteTodoPollSeconds`).
  2. Outlook Desktop (COM):
     - Procesa `outlook:create`, `outlook:update` y `outlook:delete` directamente sobre tu calendario local de Outlook.
     - Importa y actualiza eventos entrantes desde tu calendario de Outlook hacia NEXUS (`Eventos > Agenda`),
       respetando `syncDeletedIds` y vinculando automaticamente eventos previos sin duplicarlos.
     - Registra toda la actividad de OneNote, Outlook y GitHub en el mismo archivo `.log`.
  3. Espejo Bidireccional OneDrive <-> GitHub Privado (para Android / Movil en 1 clic):
     - Sincroniza automaticamente tu `onenote-kanban.json` de OneDrive de empresa con un repositorio privado de GitHub
       usando cabeceras `If-None-Match` (ETag, coste 0 de cuota cuando no hay cambios) y cifrando el token localmente
       con Windows DPAPI en `%LOCALAPPDATA%\Nexus\github-sync.config.json` (nunca dentro del JSON ni en argumentos de Inicio).

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1 -GitHubRepo "Alonseit/nexus-data" -GitHubToken "github_pat_..." -InstallStartup

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\nexus-onenote-bridge.ps1 -Stop
#>

[CmdletBinding()]
param(
  [string]$JsonPath = "",
  [int]$PollSeconds = 3,
  [int]$TreeRefreshSeconds = 300,
  [int]$OutlookImportSeconds = 60,
  [int]$OneNoteTodoPollSeconds = 20,
  [int]$OutlookPastDays = 7,
  [int]$OutlookFutureDays = 90,
  [switch]$DisableOutlook,
  [string]$OutlookAccount = "",
  [string]$GitHubRepo = "",
  [string]$GitHubToken = "",
  [string]$GitHubFilePath = "onenote-kanban.json",
  [string]$GitHubBranch = "",
  [int]$GitHubSyncSeconds = 10,
  [switch]$ClearGitHubConfig,
  [string]$LogPath = "",
  [int]$MaxLogKB = 512,
  [switch]$Once,
  [switch]$InstallStartup,
  [switch]$UninstallStartup,
  [switch]$Stop
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  if ($null -ne [System.Net.WebRequest]::DefaultWebProxy) {
    [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
  }
} catch {}

# Codificacion UTF-8 sin BOM para evitar problemas con JSON / OneDrive / Power Automate / GitHub
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$ResolvedLogPath = if ($LogPath) { $LogPath } else { Join-Path $ScriptDir "nexus-onenote-bridge.log" }
$script:TodoPageIdCache = @{}
$script:TodoResolveWarned = [System.Collections.Generic.HashSet[string]]::new()

function Write-Log {
  param([string]$Message, [string]$Level = "INFO")
  $now = Get-Date
  $tsShort = $now.ToString("HH:mm:ss")
  $tsFull = $now.ToString("yyyy-MM-dd HH:mm:ss")
  $color = switch ($Level) {
    "OK"    { "Green" }
    "WARN"  { "Yellow" }
    "ERROR" { "Red" }
    default { "Cyan" }
  }
  try {
    Write-Host "[$tsShort] [$Level] $Message" -ForegroundColor $color
  } catch {}

  if ($ResolvedLogPath) {
    try {
      if (Test-Path -LiteralPath $ResolvedLogPath) {
        $fi = Get-Item -LiteralPath $ResolvedLogPath -ErrorAction SilentlyContinue
        if ($fi -and $MaxLogKB -gt 0 -and $fi.Length -gt ($MaxLogKB * 1024)) {
          $backupPath = "$ResolvedLogPath.old"
          if (Test-Path -LiteralPath $backupPath) { Remove-Item -LiteralPath $backupPath -Force -ErrorAction SilentlyContinue }
          Move-Item -LiteralPath $ResolvedLogPath -Destination $backupPath -Force -ErrorAction SilentlyContinue
        }
      }
      $line = "[$tsFull] [$Level] $Message`r`n"
      [System.IO.File]::AppendAllText($ResolvedLogPath, $line, $Utf8NoBom)
    } catch {}
  }
}

function Release-ComObject {
  param($Obj)
  if ($null -ne $Obj) {
    try {
      if ([System.Runtime.InteropServices.Marshal]::IsComObject($Obj)) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Obj)
      }
    } catch {}
  }
}

function Test-TransientRpcError {
  param($ExceptionOrRecord)
  $msg = ""
  if ($null -ne $ExceptionOrRecord) {
    try {
      if ($null -ne $ExceptionOrRecord.PSObject.Properties["Exception"] -and $null -ne $ExceptionOrRecord.Exception) {
        $msg = [string]$ExceptionOrRecord.Exception.Message
      } elseif ($null -ne $ExceptionOrRecord.PSObject.Properties["Message"]) {
        $msg = [string]$ExceptionOrRecord.Message
      } else {
        $msg = [string]$ExceptionOrRecord
      }
    } catch {
      $msg = [string]$ExceptionOrRecord
    }
  }
  return ($msg -match '0x800706BA|0x80010108|0x80010001|RPC server is unavailable|Outlook COM desconectado|Call was rejected by callee|disconnected from its clients')
}

function Get-FileSha256 {
  param([string]$Path)
  if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return "" }
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $hashBytes = $sha.ComputeHash($bytes)
    return ([System.BitConverter]::ToString($hashBytes)).Replace("-", "")
  } catch {
    return ""
  } finally {
    $sha.Dispose()
  }
}

function Find-NexusJsonFile {
  param([string]$ExplicitPath)
  if ($ExplicitPath -and (Test-Path -LiteralPath $ExplicitPath)) {
    return (Resolve-Path -LiteralPath $ExplicitPath).Path
  }

  $candidates = [System.Collections.Generic.List[string]]::new()
  foreach ($root in @($env:OneDriveCommercial, $env:OneDrive, $env:OneDriveConsumer, (Join-Path $env:USERPROFILE "OneDrive"))) {
    if ($root -and (Test-Path -LiteralPath $root)) {
      $candidates.Add($root)
    }
  }

  foreach ($root in ($candidates.ToArray() | Select-Object -Unique)) {
    $found = Get-ChildItem -LiteralPath $root -Filter "onenote-kanban.json" -Recurse -Depth 4 -ErrorAction SilentlyContinue |
      Sort-Object LastWriteTime -Descending |
      Select-Object -First 1
    if ($found) { return $found.FullName }
  }

  throw "No se encontro 'onenote-kanban.json'. Ejecuta el script con -JsonPath `"C:\ruta\a\onenote-kanban.json`""
}

function Read-NexusJson {
  param([string]$Path)
  $raw = ""
  for ($attempt = 0; $attempt -lt 4; $attempt++) {
    try {
      $raw = [System.IO.File]::ReadAllText($Path, $Utf8NoBom)
      break
    } catch {
      if ($attempt -eq 3) { throw }
      Start-Sleep -Milliseconds 150
    }
  }
  if (-not $raw) { return $null }
  $clean = $raw.TrimStart([char]0xFEFF).Trim()
  if (-not $clean) { return $null }
  try {
    return ($clean | ConvertFrom-Json)
  } catch {
    # Recuperacion defensiva ante bytes sobrantes al final
    $startIdx = $clean.IndexOf('{')
    if ($startIdx -lt 0) { throw }
    $depth = 0; $inStr = $false; $esc = $false; $endIdx = -1
    for ($i = $startIdx; $i -lt $clean.Length; $i++) {
      $ch = $clean[$i]
      if ($inStr) {
        if ($esc) { $esc = $false }
        elseif ($ch -eq '\') { $esc = $true }
        elseif ($ch -eq '"') { $inStr = $false }
      } else {
        if ($ch -eq '"') { $inStr = $true }
        elseif ($ch -eq '{') { $depth++ }
        elseif ($ch -eq '}') {
          $depth--
          if ($depth -eq 0) { $endIdx = $i; break }
        }
      }
    }
    if ($endIdx -gt $startIdx) {
      return ($clean.Substring($startIdx, $endIdx - $startIdx + 1) | ConvertFrom-Json)
    }
    throw
  }
}

function Write-NexusJson {
  param([string]$Path, [object]$Data)
  $jsonText = $Data | ConvertTo-Json -Depth 32 -Compress
  $tmpPath = "$Path.nexus.tmp"
  for ($attempt = 0; $attempt -lt 5; $attempt++) {
    try {
      [System.IO.File]::WriteAllText($tmpPath, $jsonText, $Utf8NoBom)
      if (Test-Path -LiteralPath $Path) {
        [System.IO.File]::Copy($tmpPath, $Path, $true)
        if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
      } else {
        [System.IO.File]::Move($tmpPath, $Path)
      }
      try { [System.IO.File]::SetLastWriteTimeUtc($Path, [DateTime]::UtcNow) } catch {}
      return
    } catch {
      if ($attempt -eq 4) {
        if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
        throw
      }
      Start-Sleep -Milliseconds (200 * ($attempt + 1))
    }
  }
}

function Get-Prop {
  param([object]$Obj, [string]$Name, $DefaultValue = $null)
  if ($null -eq $Obj) { return $DefaultValue }
  if ($Obj -is [System.Collections.IDictionary]) {
    if ($Obj.Contains($Name)) { return $Obj[$Name] }
    return $DefaultValue
  }
  $p = $Obj.PSObject.Properties[$Name]
  if ($null -ne $p) { return $p.Value }
  return $DefaultValue
}

function Set-Prop {
  param([object]$Obj, [string]$Name, $Value)
  if ($null -eq $Obj) { return }
  if ($Obj -is [System.Collections.IDictionary]) {
    $Obj[$Name] = $Value
    return
  }
  $p = $Obj.PSObject.Properties[$Name]
  if ($null -eq $p) {
    $Obj | Add-Member -MemberType NoteProperty -Name $Name -Value $Value
  } else {
    $p.Value = $Value
  }
}

function Ensure-Prop {
  param([object]$Obj, [string]$Name, $DefaultValue)
  if ($null -eq $Obj) { return $DefaultValue }
  if ($Obj -is [System.Collections.IDictionary]) {
    if (-not $Obj.Contains($Name) -or $null -eq $Obj[$Name]) {
      $Obj[$Name] = $DefaultValue
    }
    return $Obj[$Name]
  }
  $p = $Obj.PSObject.Properties[$Name]
  if ($null -eq $p) {
    $Obj | Add-Member -MemberType NoteProperty -Name $Name -Value $DefaultValue
    return $DefaultValue
  }
  if ($null -eq $p.Value) {
    $p.Value = $DefaultValue
  }
  return $p.Value
}

function Get-OneNoteCom {
  try {
    return (New-Object -ComObject OneNote.Application)
  } catch {
    throw "No se pudo conectar con OneNote Desktop (COM OneNote.Application). Asegurate de tener OneNote de escritorio (Office/Microsoft 365) instalado y abierto en Windows."
  }
}

function Get-OneNoteEnum {
  param([string]$EnumName, [string]$MemberName, [int]$FallbackInt)
  $typeName = "Microsoft.Office.Interop.OneNote.$EnumName"
  $t = $typeName -as [type]
  if ($t) {
    try { return [Enum]::Parse($t, $MemberName) } catch {}
  }
  return $FallbackInt
}

function Is-RecycleNode {
  param([System.Xml.XmlElement]$Node)
  if (-not $Node) { return $true }
  $rb1 = $Node.GetAttribute("isRecycleBin")
  $rb2 = $Node.GetAttribute("isInRecycleBin")
  return ($rb1 -eq "true" -or $rb2 -eq "true")
}

function Parse-SectionNode {
  param(
    [System.Xml.XmlElement]$SecNode,
    [string]$NotebookName,
    [string]$GroupPath,
    [System.Collections.Generic.List[object]]$FlatSections,
    [System.Collections.Generic.List[object]]$FlatPages
  )
  $secId = $SecNode.GetAttribute("ID")
  $secName = $SecNode.GetAttribute("name")
  $pages = [System.Collections.Generic.List[object]]::new()

  foreach ($child in $SecNode.ChildNodes) {
    if ($child.LocalName -ne "Page") { continue }
    if (Is-RecycleNode $child) { continue }
    $lvlRaw = $child.GetAttribute("pageLevel")
    $lvl = 1
    if ($lvlRaw -and [int]::TryParse($lvlRaw, [ref]$lvl)) {
      if ($lvl -lt 1) { $lvl = 1 }
      if ($lvl -gt 3) { $lvl = 3 }
    }
    $pgId = $child.GetAttribute("ID")
    $pgTitle = $child.GetAttribute("name")
    $pages.Add([ordered]@{
      id       = $pgId
      title    = $pgTitle
      level    = $lvl
      dateTime = $child.GetAttribute("dateTime")
    })
    if ($null -ne $FlatPages) {
      $FlatPages.Add([ordered]@{
        id           = $pgId
        title        = $pgTitle
        sectionId    = $secId
        sectionName  = $secName
        notebookName = $NotebookName
        groupPath    = $GroupPath
      })
    }
  }

  $FlatSections.Add([ordered]@{
    id           = $secId
    name         = $secName
    notebookName = $NotebookName
    groupPath    = $GroupPath
  })

  return [ordered]@{
    id           = $secId
    name         = $secName
    notebookName = $NotebookName
    groupPath    = $GroupPath
    pages        = $pages.ToArray()
  }
}

function Parse-SectionGroupNode {
  param(
    [System.Xml.XmlElement]$SgNode,
    [string]$NotebookName,
    [string]$ParentPath,
    [System.Collections.Generic.List[object]]$FlatSections,
    [System.Collections.Generic.List[object]]$FlatPages
  )
  $sgName = $SgNode.GetAttribute("name")
  $currentPath = if ($ParentPath) { "$ParentPath / $sgName" } else { $sgName }
  $childGroups = [System.Collections.Generic.List[object]]::new()
  $childSections = [System.Collections.Generic.List[object]]::new()

  foreach ($child in $SgNode.ChildNodes) {
    if ($child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
    if (Is-RecycleNode $child) { continue }
    if ($child.LocalName -eq "SectionGroup") {
      $childGroups.Add((Parse-SectionGroupNode -SgNode $child -NotebookName $NotebookName -ParentPath $currentPath -FlatSections $FlatSections -FlatPages $FlatPages))
    } elseif ($child.LocalName -eq "Section") {
      $childSections.Add((Parse-SectionNode -SecNode $child -NotebookName $NotebookName -GroupPath $currentPath -FlatSections $FlatSections -FlatPages $FlatPages))
    }
  }

  return [ordered]@{
    id            = $SgNode.GetAttribute("ID")
    name          = $sgName
    path          = $currentPath
    sectionGroups = $childGroups.ToArray()
    sections      = $childSections.ToArray()
  }
}

function Export-OneNoteTree {
  param($OneNote)
  $hsPages = Get-OneNoteEnum -EnumName "HierarchyScope" -MemberName "hsPages" -FallbackInt 4
  $xmlStr = ""
  $OneNote.GetHierarchy("", $hsPages, [ref]$xmlStr)
  [xml]$doc = $xmlStr

  $notebooks = [System.Collections.Generic.List[object]]::new()
  $flatSections = [System.Collections.Generic.List[object]]::new()
  $flatPages = [System.Collections.Generic.List[object]]::new()

  foreach ($nb in $doc.DocumentElement.ChildNodes) {
    if ($nb.NodeType -ne [System.Xml.XmlNodeType]::Element -or $nb.LocalName -ne "Notebook") { continue }
    if (Is-RecycleNode $nb) { continue }
    $nbName = $nb.GetAttribute("name")
    $nbGroups = [System.Collections.Generic.List[object]]::new()
    $nbSections = [System.Collections.Generic.List[object]]::new()

    foreach ($child in $nb.ChildNodes) {
      if ($child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
      if (Is-RecycleNode $child) { continue }
      if ($child.LocalName -eq "SectionGroup") {
        $nbGroups.Add((Parse-SectionGroupNode -SgNode $child -NotebookName $nbName -ParentPath "" -FlatSections $flatSections -FlatPages $flatPages))
      } elseif ($child.LocalName -eq "Section") {
        $nbSections.Add((Parse-SectionNode -SecNode $child -NotebookName $nbName -GroupPath "" -FlatSections $flatSections -FlatPages $flatPages))
      }
    }

    $notebooks.Add([ordered]@{
      id            = $nb.GetAttribute("ID")
      name          = $nbName
      sectionGroups = $nbGroups.ToArray()
      sections      = $nbSections.ToArray()
    })
  }

  $treeObj = [ordered]@{
    updatedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    source    = "onenote_desktop_com"
    notebooks = $notebooks.ToArray()
  }
  return @{
    tree     = $treeObj
    sections = $flatSections.ToArray()
    pages    = $flatPages.ToArray()
  }
}

function Resolve-TargetSectionId {
  param($OneNote, [object]$Payload, [array]$FlatSections)
  $secId = [string](Get-Prop $Payload "sectionId" "")
  if ($secId -and ($FlatSections | Where-Object { $_.id -eq $secId })) {
    return $secId
  }
  $secName = [string](Get-Prop $Payload "sectionName" "")
  $nbName = [string](Get-Prop $Payload "notebookName" "")
  $gpPath = [string](Get-Prop $Payload "sectionGroupPath" "")

  if ($secName) {
    $match = $FlatSections | Where-Object {
      $_.name -eq $secName -and
      (-not $nbName -or $_.notebookName -eq $nbName) -and
      (-not $gpPath -or $_.groupPath -eq $gpPath)
    } | Select-Object -First 1
    if ($match) { return $match.id }

    $matchAny = $FlatSections | Where-Object { $_.name -eq $secName } | Select-Object -First 1
    if ($matchAny) { return $matchAny.id }
  }

  if ($secId) { return $secId }
  throw "No se encontro la seccion destino en OneNote Desktop (sectionId='$secId', sectionName='$secName')."
}

function Escape-XmlCData {
  param([string]$Text)
  if ($null -eq $Text) { return "" }
  return $Text.Replace("]]>", "]]]]><![CDATA[>")
}

function Build-NexusStatusLines {
  param([object]$Op)
  $dot = [string][char]0x00B7
  $iAcute = [string][char]0x00ED
  $p = Get-Prop $Op "payload" $null
  $title = [string](Get-Prop $p "title" "")
  if (-not $title) { $title = [string](Get-Prop $Op "cardTitle" "Sin t${iAcute}tulo") }
  $col = [string](Get-Prop $p "columnTitle" "")
  if (-not $col) { $col = "Tablero" }
  $prio = [string](Get-Prop $p "priorityLabel" "")
  if (-not $prio) { $prio = "Media" }
  $due = [string](Get-Prop $p "dueLabel" "")
  if (-not $due) { $due = "Sin fecha" }
  $rawTags = Get-Prop $p "tags" $null
  $tagList = [System.Collections.Generic.List[string]]::new()
  if ($null -ne $rawTags) {
    foreach ($tg in @($rawTags)) {
      if ($null -ne $tg -and [string]$tg) { $tagList.Add([string]$tg) }
    }
  }
  $tags = if ($tagList.Count -gt 0) { ($tagList.ToArray() -join ", ") } else { "Sin etiquetas" }
  $isArch = [bool](Get-Prop $p "isArchived" $false)
  $isDone = [bool](Get-Prop $p "isDone" $false)
  $statusTxt = if ($isArch) { "Archivada" } elseif ($isDone) { "Completada" } else { $col }
  $stamp = (Get-Date).ToString("dd/MM/yyyy HH:mm")
  $cardIdStr = [string](Get-Prop $Op "cardId" "")
  return @(
    "<b>NEXUS $dot Tarea:</b> $([System.Security.SecurityElement]::Escape($title))",
    "<b>Estado:</b> $([System.Security.SecurityElement]::Escape($statusTxt)) | <b>Columna:</b> $([System.Security.SecurityElement]::Escape($col)) | <b>Prioridad:</b> $([System.Security.SecurityElement]::Escape($prio))",
    "<b>Fecha l${iAcute}mite:</b> $([System.Security.SecurityElement]::Escape($due)) | <b>Etiquetas:</b> $([System.Security.SecurityElement]::Escape($tags))",
    "<span style='color:#64748b;font-size:9pt'>Actualizado desde NEXUS ($stamp) $dot ID: $([System.Security.SecurityElement]::Escape($cardIdStr))</span>"
  )
}

function Test-IsNexusStatusOeNode {
  param(
    [System.Xml.XmlElement]$OeNode,
    [string]$CardIdStr = ""
  )
  if ($null -eq $OeNode) { return $false }
  $txt = ([string]$OeNode.InnerText).Trim()
  if (-not $txt) { return $false }
  if ($txt -match 'NEXUS\s*[\u00B7\.]\s*Tarea:') { return $true }
  if ($txt -match '^Estado:\s*.+\|\s*Columna:\s*.+\|\s*Prioridad:') { return $true }
  if ($txt -match '^Fecha\s+l.{1,2}mite:\s*.+\|\s*Etiquetas:') { return $true }
  if ($txt -match 'Actualizado desde NEXUS\s*\(') { return $true }
  if ($CardIdStr -and $txt -match "(^|\s)ID:\s*$([regex]::Escape($CardIdStr))(\s|$)") { return $true }
  return $false
}

function Update-PageTitleAndMeta {
  param($OneNote, [string]$PageId, [object]$Op, [bool]$UpdateTitle = $true)
  $piBasic = Get-OneNoteEnum -EnumName "PageInfo" -MemberName "piBasic" -FallbackInt 0
  $pageXml = ""
  $OneNote.GetPageContent($PageId, [ref]$pageXml, $piBasic)
  [xml]$pageDoc = $pageXml
  $nsUri = $pageDoc.DocumentElement.NamespaceURI
  $nsm = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
  $nsm.AddNamespace("one", $nsUri)

  $payload = Get-Prop $Op "payload" $null
  $action = [string](Get-Prop $Op "action" "")
  $cardIdStr = [string](Get-Prop $Op "cardId" "")

  # 1. Actualizar titulo nativo (limpiando runs <one:T> / <one:OE> sobrantes para evitar concatenaciones)
  $titleText = [string](Get-Prop $payload "title" "")
  if (-not $titleText) { $titleText = [string](Get-Prop $Op "cardTitle" "") }
  if ($UpdateTitle -and $titleText) {
    $titleNode = $pageDoc.SelectSingleNode("//one:Title", $nsm)
    if (-not $titleNode) {
      $titleNode = $pageDoc.CreateElement("one", "Title", $nsUri)
      $oe = $pageDoc.CreateElement("one", "OE", $nsUri)
      $t = $pageDoc.CreateElement("one", "T", $nsUri)
      [void]$t.AppendChild($pageDoc.CreateCDataSection((Escape-XmlCData $titleText)))
      [void]$oe.AppendChild($t)
      [void]$titleNode.AppendChild($oe)
      [void]$pageDoc.DocumentElement.AppendChild($titleNode)
    } else {
      $titleOes = @($titleNode.SelectNodes("one:OE", $nsm))
      $firstT = $titleNode.SelectSingleNode(".//one:T", $nsm)
      if ($firstT) {
        $firstT.RemoveAll()
        [void]$firstT.AppendChild($pageDoc.CreateCDataSection((Escape-XmlCData $titleText)))
        $firstOe = $firstT.ParentNode
        if ($null -ne $firstOe) {
          $siblingTs = @($firstOe.SelectNodes("one:T", $nsm))
          for ($ti = 1; $ti -lt $siblingTs.Count; $ti++) {
            [void]$firstOe.RemoveChild($siblingTs[$ti])
          }
        }
        for ($oi = 1; $oi -lt $titleOes.Count; $oi++) {
          if ($titleOes[$oi] -ne $firstOe) {
            [void]$titleNode.RemoveChild($titleOes[$oi])
          }
        }
      } else {
        $oe = $pageDoc.CreateElement("one", "OE", $nsUri)
        $t = $pageDoc.CreateElement("one", "T", $nsUri)
        [void]$t.AppendChild($pageDoc.CreateCDataSection((Escape-XmlCData $titleText)))
        [void]$oe.AppendChild($t)
        [void]$titleNode.AppendChild($oe)
      }
    }
  }

  # 2. Actualizar o insertar bloque de estado NEXUS de forma quirurgica (preservando notas de usuario en el mismo Outline)
  $syncStatusRaw = Get-Prop $payload "syncStatusBlock" $true
  $syncStatus = [bool]$syncStatusRaw
  if ($syncStatus -or $action -eq "create") {
    $lines = Build-NexusStatusLines -Op $Op
    $cardMarker = "ID: $cardIdStr"
    $targetOutline = $null
    $outlines = $pageDoc.SelectNodes("//one:Outline", $nsm)
    foreach ($ol in $outlines) {
      if ($ol.InnerText -like "*NEXUS * Tarea:*" -or ($cardIdStr -and $ol.InnerText -like "*$cardMarker*")) {
        $targetOutline = $ol
        break
      }
    }

    if ($targetOutline) {
      $oeChildren = $targetOutline.SelectSingleNode("one:OEChildren", $nsm)
      if ($oeChildren) {
        $existingOes = @($oeChildren.SelectNodes("one:OE", $nsm))
        $toRemove = [System.Collections.Generic.List[System.Xml.XmlElement]]::new()
        $hdrIdx = -1
        $ftrIdx = -1
        for ($i = 0; $i -lt $existingOes.Count; $i++) {
          $oeEl = $existingOes[$i]
          $txt = ([string]$oeEl.InnerText).Trim()
          if ($hdrIdx -lt 0 -and $txt -match 'NEXUS\s*[\u00B7\.]\s*Tarea:') { $hdrIdx = $i }
          if ($txt -match 'Actualizado desde NEXUS\s*\(' -or ($cardIdStr -and $txt -match "(^|\s)ID:\s*$([regex]::Escape($cardIdStr))(\s|$)")) {
            $ftrIdx = $i
          }
        }
        $hasBoundedBlock = ($hdrIdx -ge 0 -and $ftrIdx -ge $hdrIdx -and ($ftrIdx - $hdrIdx) -le 6)
        $firstRemovedIdx = -1
        for ($i = 0; $i -lt $existingOes.Count; $i++) {
          $oeEl = $existingOes[$i]
          $isMeta = Test-IsNexusStatusOeNode -OeNode $oeEl -CardIdStr $cardIdStr
          if (-not $isMeta -and $hasBoundedBlock -and $i -ge $hdrIdx -and $i -le $ftrIdx) {
            # Solo incluir nodos intermedios acotados dentro del bloque NEXUS antiguo
            $txt = ([string]$oeEl.InnerText).Trim()
            if ($txt -match '^(Estado|Fecha|Prioridad|Columna|Etiquetas):' -or -not $txt) {
              $isMeta = $true
            }
          }
          if ($isMeta) {
            if ($firstRemovedIdx -lt 0) { $firstRemovedIdx = $i }
            $toRemove.Add($oeEl)
          }
        }

        $insertAnchor = $null
        if ($firstRemovedIdx -ge 0) {
          for ($j = $firstRemovedIdx + 1; $j -lt $existingOes.Count; $j++) {
            if (-not $toRemove.Contains($existingOes[$j])) {
              $insertAnchor = $existingOes[$j]
              break
            }
          }
        } elseif ($existingOes.Count -gt 0) {
          $insertAnchor = $existingOes[0]
        }

        foreach ($rem in $toRemove) {
          [void]$oeChildren.RemoveChild($rem)
        }

        foreach ($ln in $lines) {
          $oe = $pageDoc.CreateElement("one", "OE", $nsUri)
          $t = $pageDoc.CreateElement("one", "T", $nsUri)
          [void]$t.AppendChild($pageDoc.CreateCDataSection((Escape-XmlCData $ln)))
          [void]$oe.AppendChild($t)
          if ($null -ne $insertAnchor) {
            [void]$oeChildren.InsertBefore($oe, $insertAnchor)
          } else {
            [void]$oeChildren.AppendChild($oe)
          }
        }
      }
    } else {
      $newOutline = $pageDoc.CreateElement("one", "Outline", $nsUri)

      # Posicionar por defecto el bloque NEXUS a la derecha del titulo de la pagina
      $invCulture = [System.Globalization.CultureInfo]::InvariantCulture
      $posX = 468.0
      $posY = 36.0
      $boxWidth = 360.0
      $boxHeight = 72.0
      $titleEl = $pageDoc.SelectSingleNode("//one:Title", $nsm)
      if ($null -ne $titleEl) {
        $titlePosEl = $titleEl.SelectSingleNode("one:Position", $nsm)
        $titleSizeEl = $titleEl.SelectSingleNode("one:Size", $nsm)
        $tX = 0.0
        $tY = 0.0
        $tW = 0.0
        $hasTX = $false
        if ($null -ne $titlePosEl) {
          if ([double]::TryParse($titlePosEl.GetAttribute("y"), [System.Globalization.NumberStyles]::Float, $invCulture, [ref]$tY) -and $tY -ge 18.0) {
            $posY = [Math]::Round($tY, 1)
          }
          $hasTX = [double]::TryParse($titlePosEl.GetAttribute("x"), [System.Globalization.NumberStyles]::Float, $invCulture, [ref]$tX)
        }
        if ($hasTX -and $null -ne $titleSizeEl) {
          if ([double]::TryParse($titleSizeEl.GetAttribute("width"), [System.Globalization.NumberStyles]::Float, $invCulture, [ref]$tW) -and $tW -gt 0.0) {
            $suggestedX = [Math]::Round($tX + $tW + 36.0, 1)
            if ($suggestedX -gt $posX) {
              $posX = $suggestedX
            }
          }
        }
      }

      $posEl = $pageDoc.CreateElement("one", "Position", $nsUri)
      $posEl.SetAttribute("x", $posX.ToString("0.0", $invCulture))
      $posEl.SetAttribute("y", $posY.ToString("0.0", $invCulture))
      $posEl.SetAttribute("z", "0")
      [void]$newOutline.AppendChild($posEl)

      $sizeEl = $pageDoc.CreateElement("one", "Size", $nsUri)
      $sizeEl.SetAttribute("width", $boxWidth.ToString("0.0", $invCulture))
      $sizeEl.SetAttribute("height", $boxHeight.ToString("0.0", $invCulture))
      $sizeEl.SetAttribute("isSetByUser", "true")
      [void]$newOutline.AppendChild($sizeEl)

      $oeChildren = $pageDoc.CreateElement("one", "OEChildren", $nsUri)
      foreach ($ln in $lines) {
        $oe = $pageDoc.CreateElement("one", "OE", $nsUri)
        $t = $pageDoc.CreateElement("one", "T", $nsUri)
        [void]$t.AppendChild($pageDoc.CreateCDataSection((Escape-XmlCData $ln)))
        [void]$oe.AppendChild($t)
        [void]$oeChildren.AppendChild($oe)
      }
      [void]$newOutline.AppendChild($oeChildren)
      [void]$pageDoc.DocumentElement.AppendChild($newOutline)
    }
  }

  # 3. Actualizar, insertar o eliminar bloque de subtareas (To Do nativo de OneNote) si payload.todos viene presente
  $hasTodosProp = $false
  $rawTodos = $null
  if ($null -ne $payload) {
    if ($payload -is [System.Collections.IDictionary]) {
      if ($payload.Contains("todos")) {
        $hasTodosProp = $true
        $rawTodos = $payload["todos"]
      }
    } else {
      $todosProp = $payload.PSObject.Properties["todos"]
      if ($null -ne $todosProp) {
        $hasTodosProp = $true
        $rawTodos = $todosProp.Value
      }
    }
  }
  if ($hasTodosProp -and $null -ne $rawTodos) {
    $todoItems = @($rawTodos | Where-Object { $null -ne $_ })

    # Buscar bloque existente por su one:T directo (evita confundir InnerText de nodos hijos)
    $existingTodoBlock = $null
    $candidateOes = @($pageDoc.SelectNodes("//one:OE[one:T]", $nsm))
    foreach ($candOe in $candidateOes) {
      $directT = $candOe.SelectSingleNode("one:T", $nsm)
      if ($null -ne $directT -and ([string]$directT.InnerText) -match 'Subtareas\s*\(NEXUS\)') {
        $existingTodoBlock = $candOe
        break
      }
    }

    if ($todoItems.Count -eq 0) {
      if ($null -ne $existingTodoBlock -and $null -ne $existingTodoBlock.ParentNode) {
        [void]$existingTodoBlock.ParentNode.RemoveChild($existingTodoBlock)
      }
    } else {
      # Asegurar TagDef "To Do" (symbol="3") al inicio de one:Page (orden de esquema obligatorio)
      $todoTagDef = $pageDoc.SelectSingleNode("//one:TagDef[@symbol='3']", $nsm)
      $todoTagIndex = "0"
      if ($null -ne $todoTagDef) {
        $todoTagIndex = [string]$todoTagDef.GetAttribute("index")
      } else {
        $existingTagDefs = @($pageDoc.SelectNodes("one:Page/one:TagDef", $nsm))
        if ($existingTagDefs.Count -eq 0) {
          $existingTagDefs = @($pageDoc.SelectNodes("//one:TagDef", $nsm))
        }
        $maxIdx = -1
        foreach ($td in $existingTagDefs) {
          $parsedIdx = -1
          if ([int]::TryParse([string]$td.GetAttribute("index"), [ref]$parsedIdx) -and $parsedIdx -gt $maxIdx) {
            $maxIdx = $parsedIdx
          }
        }
        $todoTagIndex = [string]($maxIdx + 1)
        $newTagDef = $pageDoc.CreateElement("one", "TagDef", $nsUri)
        $newTagDef.SetAttribute("index", $todoTagIndex)
        $newTagDef.SetAttribute("type", "0")
        $newTagDef.SetAttribute("symbol", "3")
        $newTagDef.SetAttribute("fontColor", "automatic")
        $newTagDef.SetAttribute("highlightColor", "none")
        $newTagDef.SetAttribute("name", "To Do")
        if ($existingTagDefs.Count -gt 0) {
          $lastTagDef = $existingTagDefs[$existingTagDefs.Count - 1]
          [void]$pageDoc.DocumentElement.InsertAfter($newTagDef, $lastTagDef)
        } else {
          $firstEl = $null
          foreach ($child in $pageDoc.DocumentElement.ChildNodes) {
            if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element) {
              $firstEl = $child
              break
            }
          }
          if ($null -ne $firstEl) {
            [void]$pageDoc.DocumentElement.InsertBefore($newTagDef, $firstEl)
          } else {
            [void]$pageDoc.DocumentElement.AppendChild($newTagDef)
          }
        }
      }

      # Construir nuevo bloque one:OE ("Subtareas (NEXUS):") con hijos one:OE que llevan one:Tag + one:T
      $blockOe = $pageDoc.CreateElement("one", "OE", $nsUri)
      $blockT = $pageDoc.CreateElement("one", "T", $nsUri)
      [void]$blockT.AppendChild($pageDoc.CreateCDataSection("<b>Subtareas (NEXUS):</b>"))
      [void]$blockOe.AppendChild($blockT)
      $blockChildren = $pageDoc.CreateElement("one", "OEChildren", $nsUri)

      foreach ($todo in $todoItems) {
        $todoTitle = [string](Get-Prop $todo "title" "Sin titulo")
        if (-not $todoTitle) { $todoTitle = "Sin titulo" }
        $todoDone = [bool](Get-Prop $todo "done" $false)
        $itemOe = $pageDoc.CreateElement("one", "OE", $nsUri)
        $tagEl = $pageDoc.CreateElement("one", "Tag", $nsUri)
        $tagEl.SetAttribute("index", $todoTagIndex)
        $tagEl.SetAttribute("completed", $(if ($todoDone) { "true" } else { "false" }))
        [void]$itemOe.AppendChild($tagEl)
        $itemT = $pageDoc.CreateElement("one", "T", $nsUri)
        $escapedTitle = Escape-XmlCData ([System.Security.SecurityElement]::Escape($todoTitle))
        [void]$itemT.AppendChild($pageDoc.CreateCDataSection($escapedTitle))
        [void]$itemOe.AppendChild($itemT)
        [void]$blockChildren.AppendChild($itemOe)
      }
      [void]$blockOe.AppendChild($blockChildren)

      if ($null -ne $existingTodoBlock -and $null -ne $existingTodoBlock.ParentNode) {
        [void]$existingTodoBlock.ParentNode.InsertBefore($blockOe, $existingTodoBlock)
        [void]$existingTodoBlock.ParentNode.RemoveChild($existingTodoBlock)
      } else {
        $todoOeChildren = $null
        $allOutlines = @($pageDoc.SelectNodes("//one:Outline", $nsm))
        foreach ($ol in $allOutlines) {
          if ($ol.InnerText -like "*NEXUS * Tarea:*") {
            $todoOeChildren = $ol.SelectSingleNode("one:OEChildren", $nsm)
            if ($null -ne $todoOeChildren) { break }
          }
        }
        if ($null -eq $todoOeChildren) {
          $todoOeChildren = $pageDoc.SelectSingleNode("//one:Outline/one:OEChildren", $nsm)
        }
        if ($null -ne $todoOeChildren) {
          [void]$todoOeChildren.AppendChild($blockOe)
        } else {
          $todoOutline = $pageDoc.CreateElement("one", "Outline", $nsUri)
          $todoOeChildren = $pageDoc.CreateElement("one", "OEChildren", $nsUri)
          [void]$todoOeChildren.AppendChild($blockOe)
          [void]$todoOutline.AppendChild($todoOeChildren)
          [void]$pageDoc.DocumentElement.AppendChild($todoOutline)
        }
      }
    }
  }

  $OneNote.UpdatePageContent($pageDoc.OuterXml)
}

function Get-BridgeDoneColumnId {
  param($Data)
  $cols = @(Get-Prop $Data "columns" @() | Where-Object { $null -ne $_ })
  if ($cols.Count -eq 0) { return "col_done" }
  foreach ($c in $cols) {
    if ([string](Get-Prop $c "id" "") -eq "col_done") { return "col_done" }
  }
  foreach ($c in $cols) {
    $t = ([string](Get-Prop $c "title" "")).Trim()
    if ($t -match '^(hecho|done|completad[oa]s?)$') {
      return [string](Get-Prop $c "id" "col_done")
    }
  }
  $bestId = [string](Get-Prop $cols[0] "id" "col_done")
  $bestOrder = [double]::MinValue
  foreach ($c in $cols) {
    $ord = 0.0
    $rawOrd = Get-Prop $c "order" 0
    if ($null -ne $rawOrd) { [void][double]::TryParse([string]$rawOrd, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$ord) }
    if ($ord -ge $bestOrder) {
      $bestOrder = $ord
      $bestId = [string](Get-Prop $c "id" $bestId)
    }
  }
  return $bestId
}

function Read-OneNoteTodoBlock {
  param(
    [xml]$PageDoc,
    [System.Xml.XmlNamespaceManager]$Nsm
  )
  if ($null -eq $PageDoc -or $null -eq $Nsm) {
    return [pscustomobject]@{ found = $false; items = @() }
  }

  $headerOe = $null
  $candidateOes = @($PageDoc.SelectNodes("//one:OE[one:T]", $Nsm))
  foreach ($candOe in $candidateOes) {
    $directT = $candOe.SelectSingleNode("one:T", $Nsm)
    if ($null -ne $directT -and ([string]$directT.InnerText) -match 'Subtareas\s*\(NEXUS\)') {
      $headerOe = $candOe
      break
    }
  }
  if ($null -eq $headerOe) {
    return [pscustomobject]@{ found = $false; items = @() }
  }

  $todoIndexes = [System.Collections.Generic.HashSet[string]]::new()
  foreach ($td in @($PageDoc.SelectNodes("//one:TagDef[@symbol='3']", $Nsm))) {
    $idxVal = [string]$td.GetAttribute("index")
    if ($idxVal) { [void]$todoIndexes.Add($idxVal) }
  }

  $findMatchingTag = {
    param($OeNode)
    foreach ($tg in @($OeNode.SelectNodes("one:Tag", $Nsm))) {
      if ($null -eq $tg) { continue }
      if ($todoIndexes.Count -gt 0) {
        if ($todoIndexes.Contains([string]$tg.GetAttribute("index"))) { return $tg }
      } elseif ($tg.HasAttribute("completed")) {
        return $tg
      }
    }
    return $null
  }

  $itemPairs = [System.Collections.Generic.List[object]]::new()
  $childOes = @($headerOe.SelectNodes("one:OEChildren/one:OE", $Nsm))
  foreach ($coe in $childOes) {
    $tg = & $findMatchingTag $coe
    if ($null -ne $tg) {
      $itemPairs.Add([pscustomobject]@{ oe = $coe; tag = $tg })
    }
  }

  # Respaldo para paginas creadas desde HTML donde los <p data-tag> quedan como hermanos del encabezado
  if ($itemPairs.Count -eq 0) {
    $sib = $headerOe.NextSibling
    while ($null -ne $sib) {
      if ($sib.NodeType -eq [System.Xml.XmlNodeType]::Element) {
        if ($sib.LocalName -ne "OE") { break }
        $tg = & $findMatchingTag $sib
        if ($null -eq $tg) { break }
        $itemPairs.Add([pscustomobject]@{ oe = $sib; tag = $tg })
      }
      $sib = $sib.NextSibling
    }
  }

  $items = [System.Collections.Generic.List[object]]::new()
  foreach ($pair in $itemPairs) {
    $done = ([string]$pair.tag.GetAttribute("completed")) -eq "true"
    $rawParts = [System.Collections.Generic.List[string]]::new()
    foreach ($tn in @($pair.oe.SelectNodes("one:T", $Nsm))) {
      if ($null -ne $tn) { $rawParts.Add([string]$tn.InnerText) }
    }
    $joined = $rawParts -join ""
    $plain = $joined -replace '<[^>]+>', ''
    $plain = [System.Net.WebUtility]::HtmlDecode($plain).Trim()
    if (-not $plain) { continue }
    $items.Add([pscustomobject]@{ title = $plain; done = [bool]$done })
  }

  return [pscustomobject]@{ found = $true; items = $items.ToArray() }
}

function Sync-OneNoteTodosInbound {
  param(
    $OneNote,
    $Data,
    [System.Collections.Generic.HashSet[string]]$SkipCardIds = $null,
    $FlatPages = $null
  )
  $outAcks = [System.Collections.Generic.List[object]]::new()
  if ($null -eq $OneNote -or $null -eq $Data) { return $outAcks }

  $cards = @(Get-Prop $Data "cards" @() | Where-Object { $null -ne $_ })
  if ($cards.Count -eq 0) { return $outAcks }

  $cardById = @{}
  $childrenByParent = @{}
  foreach ($c in $cards) {
    $cid = [string](Get-Prop $c "id" "")
    if ($cid) { $cardById[$cid] = $c }
    $subId = [string](Get-Prop $c "bd27SubId" "")
    $pidVal = [string](Get-Prop $c "parentId" "")
    if ($subId -and $pidVal) {
      if (-not $childrenByParent.ContainsKey($pidVal)) {
        $childrenByParent[$pidVal] = [System.Collections.Generic.List[object]]::new()
      }
      $childrenByParent[$pidVal].Add($c)
    }
  }
  $doneCol = Get-BridgeDoneColumnId -Data $Data

  # Mapa sub.id -> indice para ordenar igual que buildOneNoteTodosForCard en index.html
  # y registrar tambien tareas padre vinculadas a BD 2027 aunque aun no tengan subtareas
  $subOrderMap = @{}
  $bd27 = Get-Prop $Data "bd2027" $null
  $bdTasks = @(Get-Prop $bd27 "tasks" @() | Where-Object { $null -ne $_ })
  foreach ($bt in $bdTasks) {
    $linkedCid = [string](Get-Prop $bt "nexusCardId" "")
    if ($linkedCid -and $cardById.ContainsKey($linkedCid) -and -not $childrenByParent.ContainsKey($linkedCid)) {
      $childrenByParent[$linkedCid] = [System.Collections.Generic.List[object]]::new()
    }
    $subs = @(Get-Prop $bt "subs" @() | Where-Object { $null -ne $_ })
    for ($si = 0; $si -lt $subs.Count; $si++) {
      $sid = [string](Get-Prop $subs[$si] "id" "")
      if ($sid -and -not $subOrderMap.ContainsKey($sid)) {
        $subOrderMap[$sid] = $si
      }
    }
  }
  if ($childrenByParent.Count -eq 0) { return $outAcks }

  $piBasic = Get-OneNoteEnum -EnumName "PageInfo" -MemberName "piBasic" -FallbackInt 0
  $existingAcks = @(Get-Prop $Data "syncAcks" @())
  $localFlatPages = $FlatPages
  $treeExportedLocal = $false

  foreach ($parentId in @($childrenByParent.Keys)) {
    if ($null -ne $SkipCardIds -and $SkipCardIds.Contains($parentId)) { continue }
    if (-not $cardById.ContainsKey($parentId)) { continue }
    $parent = $cardById[$parentId]
    $parentTitle = [string](Get-Prop $parent "title" $parentId)

    $syncObj = Get-Prop $parent "sync" $null
    $syncOn = Get-Prop $syncObj "onenote" $null
    $onEnabled = [bool](Get-Prop $syncOn "enabled" $false)
    if (-not $onEnabled) { continue }

    $onObj = Get-Prop $parent "onenote" $null
    $extId = [string](Get-Prop $syncOn "pageId" "")
    if (-not $extId) { $extId = [string](Get-Prop $onObj "pageId" "") }
    $desktopUri = [string](Get-Prop $onObj "desktopUri" "")
    if (-not $extId -and -not $desktopUri) { continue }

    $resolvedPageId = ""
    $pageXml = ""

    $candidates = [System.Collections.Generic.List[string]]::new()
    if ($script:TodoPageIdCache.ContainsKey($parentId)) {
      $cachedId = [string]$script:TodoPageIdCache[$parentId]
      if ($cachedId) { $candidates.Add($cachedId) }
    }
    if ($extId -and -not $candidates.Contains($extId)) {
      $candidates.Add($extId)
    }

    foreach ($cand in $candidates) {
      try {
        $tmpXml = ""
        $OneNote.GetPageContent($cand, [ref]$tmpXml, $piBasic)
        if ($tmpXml) {
          $resolvedPageId = $cand
          $pageXml = $tmpXml
          break
        }
      } catch {
        if (Test-TransientRpcError $_) { throw }
      }
    }

    if (-not $pageXml) {
      if ($null -eq $localFlatPages -and -not $treeExportedLocal) {
        $treeExportedLocal = $true
        try {
          $expLocal = Export-OneNoteTree -OneNote $OneNote
          $localFlatPages = @($expLocal.pages)
        } catch {
          if (Test-TransientRpcError $_) { throw }
          $localFlatPages = @()
        }
      }
      if ($null -ne $localFlatPages) {
        $pseudo = [pscustomobject]@{
          cardId     = $parentId
          cardTitle  = $parentTitle
          externalId = $extId
          payload    = [pscustomobject]@{
            desktopUri      = $desktopUri
            desktopPageGuid = ""
            title           = $parentTitle
            sectionName     = ""
          }
        }
        try {
          $fallbackId = Resolve-ExistingPageComId -OneNote $OneNote -Op $pseudo -FlatPages @($localFlatPages)
          if ($fallbackId) {
            $tmpXml = ""
            $OneNote.GetPageContent($fallbackId, [ref]$tmpXml, $piBasic)
            if ($tmpXml) {
              $resolvedPageId = $fallbackId
              $pageXml = $tmpXml
            }
          }
        } catch {
          if (Test-TransientRpcError $_) { throw }
        }
      }
    }

    if (-not $pageXml) {
      if (-not $script:TodoResolveWarned.Contains($parentId)) {
        [void]$script:TodoResolveWarned.Add($parentId)
        Write-Log "No se pudo resolver pagina OneNote para leer subtareas de '$parentTitle' ($parentId)." "WARN"
      }
      continue
    }

    $script:TodoPageIdCache[$parentId] = $resolvedPageId

    $pageDoc = $null
    $nsm = $null
    try {
      $pageDoc = [xml]$pageXml
      $nsUri = $pageDoc.DocumentElement.NamespaceURI
      $nsm = New-Object System.Xml.XmlNamespaceManager($pageDoc.NameTable)
      $nsm.AddNamespace("one", $nsUri)
    } catch {
      continue
    }

    $block = Read-OneNoteTodoBlock -PageDoc $pageDoc -Nsm $nsm
    if (-not $block.found -or @($block.items).Count -eq 0) { continue }
    $onItems = @($block.items)

    $sortedChildren = @($childrenByParent[$parentId] | Sort-Object `
      @{ Expression = {
           $to = Get-Prop $_ "treeOrder" $null
           $num = 999999.0
           if ($null -ne $to) {
             $parsed = 0.0
             if ([double]::TryParse([string]$to, [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) { $num = $parsed }
           }
           $num
         }
       }, `
      @{ Expression = {
           $sid = [string](Get-Prop $_ "bd27SubId" "")
           if ($sid -and $subOrderMap.ContainsKey($sid)) { [int]$subOrderMap[$sid] } else { 999999 }
         }
       })

    # Emparejamiento: 1) titulo exacto (sin distinguir mayusculas), 2) posicion si los restantes coinciden en numero
    $usedChildIdx = [System.Collections.Generic.HashSet[int]]::new()
    $usedItemIdx = [System.Collections.Generic.HashSet[int]]::new()
    $matchedPairs = [System.Collections.Generic.List[object]]::new()

    for ($ii = 0; $ii -lt $onItems.Count; $ii++) {
      $itemTitleNorm = ([string]$onItems[$ii].title).Trim().ToLowerInvariant()
      if (-not $itemTitleNorm) { continue }
      for ($ci = 0; $ci -lt $sortedChildren.Count; $ci++) {
        if ($usedChildIdx.Contains($ci)) { continue }
        $childTitleNorm = ([string](Get-Prop $sortedChildren[$ci] "title" "")).Trim().ToLowerInvariant()
        if ($childTitleNorm -eq $itemTitleNorm) {
          [void]$usedChildIdx.Add($ci)
          [void]$usedItemIdx.Add($ii)
          $matchedPairs.Add([pscustomobject]@{ item = $onItems[$ii]; child = $sortedChildren[$ci] })
          break
        }
      }
    }

    $remItems = [System.Collections.Generic.List[object]]::new()
    for ($ii = 0; $ii -lt $onItems.Count; $ii++) {
      if (-not $usedItemIdx.Contains($ii)) { $remItems.Add($onItems[$ii]) }
    }
    $remChildren = [System.Collections.Generic.List[object]]::new()
    for ($ci = 0; $ci -lt $sortedChildren.Count; $ci++) {
      if (-not $usedChildIdx.Contains($ci)) { $remChildren.Add($sortedChildren[$ci]) }
    }
    $newItemsList = [System.Collections.Generic.List[object]]::new()
    if ($remItems.Count -gt 0 -and $remItems.Count -eq $remChildren.Count) {
      for ($ri = 0; $ri -lt $remItems.Count; $ri++) {
        $matchedPairs.Add([pscustomobject]@{ item = $remItems[$ri]; child = $remChildren[$ri] })
      }
    } elseif ($remItems.Count -gt 0 -and $remChildren.Count -eq 0) {
      foreach ($newIt in $remItems) {
        $newItemsList.Add($newIt)
      }
    }

    $changesList = [System.Collections.Generic.List[object]]::new()
    foreach ($mp in $matchedPairs) {
      $childCol = [string](Get-Prop $mp.child "columnId" "")
      $jsonDone = ($childCol -eq $doneCol)
      $onDone = [bool]$mp.item.done
      if ($onDone -ne $jsonDone) {
        $changesList.Add([ordered]@{
          cardId = [string](Get-Prop $mp.child "id" "")
          title  = [string](Get-Prop $mp.child "title" "")
          done   = $onDone
        })
      }
    }
    foreach ($ni in $newItemsList) {
      $niTitle = ([string]$ni.title).Trim()
      if (-not $niTitle) { continue }
      $changesList.Add([ordered]@{
        cardId = ""
        title  = $niTitle
        done   = [bool]$ni.done
        isNew  = $true
      })
    }

    if ($changesList.Count -gt 0) {
      $sigParts = @($changesList | ForEach-Object {
        if ($_.Contains("isNew") -and [bool]$_.isNew) {
          "new:$(([string]$_.title).Trim().ToLowerInvariant())=$($_.done)"
        } else {
          "$($_.cardId)=$($_.done)"
        }
      } | Sort-Object)
      $sig = Get-ShortStableHash ("$parentId|" + ($sigParts -join ";"))

      $isDup = $false
      foreach ($ea in $existingAcks) {
        if ($null -eq $ea -or $ea -is [string]) { continue }
        if ([string](Get-Prop $ea "action" "") -eq "inbound_todos" -and
            [string](Get-Prop $ea "cardId" "") -eq $parentId -and
            [string](Get-Prop $ea "signature" "") -eq $sig) {
          $isDup = $true
          break
        }
      }
      if ($isDup) { continue }

      $nowUtc = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
      $ackObj = [ordered]@{
        opId        = "in_on_todo_" + (Get-ShortStableHash "$parentId|$sig|$nowUtc")
        cardId      = $parentId
        cardTitle   = $parentTitle
        target      = "onenote"
        action      = "inbound_todos"
        status      = "synced"
        signature   = $sig
        todos       = $changesList.ToArray()
        processedAt = $nowUtc
      }
      $outAcks.Add($ackObj)
      $newCount = $newItemsList.Count
      $updCount = $changesList.Count - $newCount
      Write-Log "OneNote -> NEXUS (subtareas): '$parentTitle' $updCount cambio(s), +$newCount nueva(s)" "OK"
    }
  }

  return $outAcks
}

function Invoke-OneNoteCreate {
  param($OneNote, [object]$Op, [array]$FlatSections)
  $payload = Get-Prop $Op "payload" $null
  $sectionId = Resolve-TargetSectionId -OneNote $OneNote -Payload $payload -FlatSections $FlatSections

  # 1. Crear pagina nueva en la seccion destino
  $npsDefault = Get-OneNoteEnum -EnumName "NewPageStyle" -MemberName "npsDefault" -FallbackInt 0
  $newPageId = ""
  $OneNote.CreateNewPage($sectionId, [ref]$newPageId, $npsDefault)

  # 2. Posicionar bajo la nota elegida y aplicar nivel de indentado exacto via UpdateHierarchy
  $insertAfterId = [string](Get-Prop $payload "insertAfterPageId" "")
  $insertAfterTitle = [string](Get-Prop $payload "insertAfterPageTitle" "")
  $indentMode = if ([string](Get-Prop $payload "indentMode" "same") -eq "child") { "child" } else { "same" }
  $requestedLevel = 1
  $reqLvlRaw = Get-Prop $payload "targetPageLevel" $null
  if ($null -ne $reqLvlRaw -and [int]::TryParse([string]$reqLvlRaw, [ref]$requestedLevel)) {
    if ($requestedLevel -lt 1) { $requestedLevel = 1 }
    if ($requestedLevel -gt 3) { $requestedLevel = 3 }
  }

  if ($insertAfterId -or $insertAfterTitle -or $requestedLevel -gt 1) {
    $hsPages = Get-OneNoteEnum -EnumName "HierarchyScope" -MemberName "hsPages" -FallbackInt 4
    $secXml = ""
    $OneNote.GetHierarchy($sectionId, $hsPages, [ref]$secXml)
    [xml]$secDoc = $secXml
    $nsUri = $secDoc.DocumentElement.NamespaceURI
    $nsm = New-Object System.Xml.XmlNamespaceManager($secDoc.NameTable)
    $nsm.AddNamespace("one", $nsUri)

    $sectionNode = $secDoc.SelectSingleNode("//one:Section[@ID='$sectionId']", $nsm)
    if (-not $sectionNode) { $sectionNode = $secDoc.DocumentElement }

    $pageNodes = @($sectionNode.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element -and $_.LocalName -eq "Page" })
    $newPageNode = $pageNodes | Where-Object { $_.GetAttribute("ID") -eq $newPageId } | Select-Object -First 1

    if ($newPageNode) {
      $refNode = $null
      if ($insertAfterId) {
        $refNode = $pageNodes | Where-Object { $_.GetAttribute("ID") -eq $insertAfterId } | Select-Object -First 1
      }
      if (-not $refNode -and $insertAfterTitle) {
        $refNode = $pageNodes | Where-Object { $_.GetAttribute("name") -eq $insertAfterTitle } | Select-Object -First 1
      }

      if ($refNode) {
        $refLevel = 1
        [void][int]::TryParse($refNode.GetAttribute("pageLevel"), [ref]$refLevel)
        if ($refLevel -lt 1) { $refLevel = 1 }

        $finalLevel = if ($indentMode -eq "child") { [Math]::Min(3, $refLevel + 1) } else { $refLevel }
        $anchorNode = $refNode

        # Si es mismo nivel (hermana), saltar subpaginas existentes de la nota de referencia para no adoptarlas
        if ($indentMode -eq "same") {
          $cursor = $refNode.NextSibling
          while ($cursor) {
            if ($cursor.NodeType -eq [System.Xml.XmlNodeType]::Element -and $cursor.LocalName -eq "Page" -and $cursor.GetAttribute("ID") -ne $newPageId) {
              $curLvl = 1
              [void][int]::TryParse($cursor.GetAttribute("pageLevel"), [ref]$curLvl)
              if ($curLvl -gt $refLevel) {
                $anchorNode = $cursor
                $cursor = $cursor.NextSibling
                continue
              }
            }
            break
          }
        }

        [void]$sectionNode.InsertAfter($newPageNode, $anchorNode)
        $newPageNode.SetAttribute("pageLevel", [string]$finalLevel)
        $OneNote.UpdateHierarchy($secDoc.OuterXml)
      } elseif ($requestedLevel -gt 1) {
        $newPageNode.SetAttribute("pageLevel", [string]$requestedLevel)
        $OneNote.UpdateHierarchy($secDoc.OuterXml)
      }
    }
  }

  # 3. Escribir titulo y bloque de metadatos NEXUS
  Update-PageTitleAndMeta -OneNote $OneNote -PageId $newPageId -Op $Op -UpdateTitle $true

  # 4. Obtener enlaces Desktop y Web reales
  $desktopUri = ""
  try { $OneNote.GetHyperLinkToObject($newPageId, "", [ref]$desktopUri) } catch {}
  $webUrl = ""
  try { $OneNote.GetWebHyperlinktoObject($newPageId, "", [ref]$webUrl) } catch {}

  return [ordered]@{
    opId        = [string](Get-Prop $Op "opId" "")
    cardId      = [string](Get-Prop $Op "cardId" "")
    target      = "onenote"
    action      = "create"
    status      = "synced"
    externalId  = $newPageId
    desktopUri  = $desktopUri
    webUrl      = $webUrl
    sectionId   = $sectionId
    processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
  }
}

function Parse-OneNoteDesktopUriHints {
  param([string]$DesktopUri)
  $res = @{
    pageGuid    = ""
    sectionGuid = ""
    sectionName = ""
    pageTitle   = ""
  }
  if (-not $DesktopUri) { return $res }

  if ($DesktopUri -match 'page-id=(?:\{|%7[bB])?([0-9a-fA-F-]+)(?:\}|%7[dD])?') {
    $res.pageGuid = $Matches[1].ToLowerInvariant()
  }
  if ($DesktopUri -match 'section-id=(?:\{|%7[bB])?([0-9a-fA-F-]+)(?:\}|%7[dD])?') {
    $res.sectionGuid = $Matches[1].ToLowerInvariant()
  }
  if ($DesktopUri -match '([^/\\?#]+)\.one(?:#([^&]+))?') {
    try { $res.sectionName = [System.Uri]::UnescapeDataString($Matches[1]).Trim() } catch { $res.sectionName = $Matches[1].Trim() }
    if ($Matches.Count -ge 3 -and $Matches[2]) {
      try { $res.pageTitle = [System.Uri]::UnescapeDataString($Matches[2]).Trim() } catch { $res.pageTitle = $Matches[2].Trim() }
    }
  }
  return $res
}

function Test-PageMatchesDesktopGuid {
  param($OneNote, [string]$CandidateComId, [string]$ExpectedPageGuid)
  if (-not $CandidateComId -or -not $ExpectedPageGuid) { return $false }
  $normExpected = $ExpectedPageGuid.Trim('{}').ToLowerInvariant()
  if (-not $normExpected) { return $false }
  try {
    $link = ""
    $OneNote.GetHyperLinkToObject($CandidateComId, "", [ref]$link)
    if ($link -and $link -match 'page-id=(?:\{|%7[bB])?([0-9a-fA-F-]+)(?:\}|%7[dD])?') {
      return ($Matches[1].ToLowerInvariant() -eq $normExpected)
    }
  } catch {}
  return $false
}

function Resolve-ExistingPageComId {
  param($OneNote, [object]$Op, [array]$FlatPages = @())
  $extId = [string](Get-Prop $Op "externalId" "")
  $payload = Get-Prop $Op "payload" $null
  $cardIdStr = [string](Get-Prop $Op "cardId" "")
  $desktopUri = [string](Get-Prop $payload "desktopUri" "")
  $hints = Parse-OneNoteDesktopUriHints -DesktopUri $desktopUri

  $rawGuid = [string](Get-Prop $payload "desktopPageGuid" "")
  $pageGuid = if ($rawGuid) { $rawGuid.Trim('{}').ToLowerInvariant() } else { $hints.pageGuid }

  # 1. Coincidencia exacta en la jerarquia actual de este equipo
  # (Evita 0x80042014 cuando externalId proviene de otro PC, otra sesion o un enlace onenote:)
  if ($extId) {
    foreach ($pg in @($FlatPages)) {
      if ($pg.id -eq $extId) {
        return $pg.id
      }
    }
  }

  # 2. Coincidencia por sufijo COM estable ({E...}) o GUID contenido en el ID
  if ($extId -and $extId -match '\{[^}]+\}\{[^}]+\}(\{[^}]+\})') {
    $tailToken = $Matches[1].ToLowerInvariant()
    $tailMatches = @($FlatPages | Where-Object { $_.id -and $_.id.ToLowerInvariant().EndsWith($tailToken) })
    if ($tailMatches.Count -eq 1) {
      Write-Log "Pagina re-vinculada por sufijo COM estable -> '$($tailMatches[0].title)'" "INFO"
      return $tailMatches[0].id
    }
  }
  if ($pageGuid) {
    $guidMatches = @($FlatPages | Where-Object { $_.id -and $_.id.ToLowerInvariant().Contains($pageGuid) })
    if ($guidMatches.Count -eq 1) {
      Write-Log "Pagina re-vinculada por GUID en jerarquia -> '$($guidMatches[0].title)'" "INFO"
      return $guidMatches[0].id
    }
  }

  # 3. Busqueda nativa por marcador de tarjeta NEXUS ("ID: <cardId>") via FindPages
  if ($cardIdStr) {
    try {
      $foundXml = ""
      $OneNote.FindPages("", $cardIdStr, [ref]$foundXml)
      if ($foundXml) {
        [xml]$fDoc = $foundXml
        $fNsm = New-Object System.Xml.XmlNamespaceManager($fDoc.NameTable)
        $fNsm.AddNamespace("one", $fDoc.DocumentElement.NamespaceURI)
        $fPages = @($fDoc.SelectNodes("//one:Page", $fNsm) | Where-Object { -not (Is-RecycleNode $_) })
        if ($fPages.Count -eq 1) {
          $resolvedByMarker = $fPages[0].GetAttribute("ID")
          if ($resolvedByMarker) {
            Write-Log "Pagina re-vinculada por marcador NEXUS ($cardIdStr) -> '$($fPages[0].GetAttribute('name'))'" "INFO"
            return $resolvedByMarker
          }
        } elseif ($fPages.Count -gt 1 -and $pageGuid) {
          foreach ($fp in $fPages) {
            $candId = $fp.GetAttribute("ID")
            if (Test-PageMatchesDesktopGuid -OneNote $OneNote -CandidateComId $candId -ExpectedPageGuid $pageGuid) {
              Write-Log "Pagina re-vinculada por marcador + page-id -> '$($fp.GetAttribute('name'))'" "INFO"
              return $candId
            }
          }
        }
      }
    } catch {}
  }

  # 4. Coincidencia por titulo (+ seccion de payload o .one de desktopUri), validada con page-id cuando exista
  $candidateTitles = [System.Collections.Generic.List[string]]::new()
  $pTitle = [string](Get-Prop $payload "title" "")
  $opTitle = [string](Get-Prop $Op "cardTitle" "")
  foreach ($t in @($hints.pageTitle, $pTitle, $opTitle)) {
    if ($t -and $t.Trim() -and -not $candidateTitles.Contains($t.Trim().ToLowerInvariant())) {
      $candidateTitles.Add($t.Trim().ToLowerInvariant())
    }
  }

  $targetSectionName = [string](Get-Prop $payload "sectionName" "")
  if (-not $targetSectionName -and $hints.sectionName) { $targetSectionName = $hints.sectionName }

  if ($candidateTitles.Count -gt 0) {
    $titleMatches = @($FlatPages | Where-Object {
      $_.title -and $candidateTitles.Contains($_.title.Trim().ToLowerInvariant())
    })

    # 4a. Validar candidatos por titulo contra page-id real via GetHyperLinkToObject (exacto entre PCs)
    if ($pageGuid -and $titleMatches.Count -gt 0 -and $titleMatches.Count -le 25) {
      foreach ($cand in $titleMatches) {
        if (Test-PageMatchesDesktopGuid -OneNote $OneNote -CandidateComId $cand.id -ExpectedPageGuid $pageGuid) {
          Write-Log "Pagina re-vinculada por page-id exacto -> '$($cand.title)' (seccion '$($cand.sectionName)')" "INFO"
          return $cand.id
        }
      }
    }

    # 4b. Filtrar por seccion coincidente
    if ($targetSectionName -and $titleMatches.Count -gt 0) {
      $secNorm = $targetSectionName.Trim().ToLowerInvariant()
      $secMatches = @($titleMatches | Where-Object { $_.sectionName -and $_.sectionName.Trim().ToLowerInvariant() -eq $secNorm })
      if ($secMatches.Count -eq 1) {
        Write-Log "Pagina re-vinculada por titulo + seccion '$($secMatches[0].sectionName)' -> '$($secMatches[0].title)'" "INFO"
        return $secMatches[0].id
      }
    }

    # 4c. Coincidencia unica por titulo exacto en todos los blocs abiertos
    if ($titleMatches.Count -eq 1) {
      Write-Log "Pagina re-vinculada por titulo unico -> '$($titleMatches[0].title)' (seccion '$($titleMatches[0].sectionName)')" "INFO"
      return $titleMatches[0].id
    }
  }

  # 5. Si la pagina fue renombrada pero conocemos su seccion y page-id, buscarla en esa seccion
  if ($pageGuid -and $targetSectionName) {
    $secNorm = $targetSectionName.Trim().ToLowerInvariant()
    $secPages = @($FlatPages | Where-Object { $_.sectionName -and $_.sectionName.Trim().ToLowerInvariant() -eq $secNorm })
    if ($secPages.Count -gt 0 -and $secPages.Count -le 250) {
      foreach ($cand in $secPages) {
        if (Test-PageMatchesDesktopGuid -OneNote $OneNote -CandidateComId $cand.id -ExpectedPageGuid $pageGuid) {
          Write-Log "Pagina re-vinculada dentro de seccion '$($cand.sectionName)' por page-id -> '$($cand.title)'" "INFO"
          return $cand.id
        }
      }
    }
  }

  return ""
}

function Move-OneNotePageSubtree {
  param(
    $OneNote,
    [string]$PageId,
    [object]$HierarchyMove,
    [array]$FlatPages = @(),
    [string]$CardTitle = ""
  )
  if ($null -eq $HierarchyMove -or -not $PageId) { return "" }

  $sectionId = [string](Get-Prop $HierarchyMove "sectionId" "")
  if (-not $sectionId) {
    $pgMeta = $FlatPages | Where-Object { $_.id -eq $PageId } | Select-Object -First 1
    if ($pgMeta) { $sectionId = [string](Get-Prop $pgMeta "sectionId" "") }
  }
  $hsPages = Get-OneNoteEnum -EnumName "HierarchyScope" -MemberName "hsPages" -FallbackInt 4
  if (-not $sectionId) {
    $allXml = ""
    $OneNote.GetHierarchy("", $hsPages, [ref]$allXml)
    if ($allXml) {
      [xml]$allDoc = $allXml
      $allNsm = New-Object System.Xml.XmlNamespaceManager($allDoc.NameTable)
      $allNsm.AddNamespace("one", $allDoc.DocumentElement.NamespaceURI)
      $pMatch = $allDoc.SelectSingleNode("//one:Page[@ID='$PageId']", $allNsm)
      if ($pMatch -and $pMatch.ParentNode -and $pMatch.ParentNode.LocalName -eq "Section") {
        $sectionId = $pMatch.ParentNode.GetAttribute("ID")
      }
    }
  }
  if (-not $sectionId) { return "" }

  $secXml = ""
  $OneNote.GetHierarchy($sectionId, $hsPages, [ref]$secXml)
  if (-not $secXml) { return $sectionId }
  [xml]$secDoc = $secXml
  $nsUri = $secDoc.DocumentElement.NamespaceURI
  $nsm = New-Object System.Xml.XmlNamespaceManager($secDoc.NameTable)
  $nsm.AddNamespace("one", $nsUri)

  $sectionNode = $secDoc.SelectSingleNode("//one:Section[@ID='$sectionId']", $nsm)
  if (-not $sectionNode) { $sectionNode = $secDoc.DocumentElement }
  $pageNodes = @($sectionNode.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element -and $_.LocalName -eq "Page" })
  $pageNode = $pageNodes | Where-Object { $_.GetAttribute("ID") -eq $PageId } | Select-Object -First 1
  if (-not $pageNode) { return $sectionId }

  $oldLevel = 1
  [void][int]::TryParse($pageNode.GetAttribute("pageLevel"), [ref]$oldLevel)
  if ($oldLevel -lt 1) { $oldLevel = 1 }
  if ($oldLevel -gt 3) { $oldLevel = 3 }

  # Recoger la pagina y todo su subarbol contiguo (pageLevel > $oldLevel)
  $subtreeNodes = [System.Collections.Generic.List[System.Xml.XmlElement]]::new()
  $subtreeIds = [System.Collections.Generic.HashSet[string]]::new()
  $subtreeNodes.Add($pageNode)
  [void]$subtreeIds.Add($PageId)

  $cursor = $pageNode.NextSibling
  while ($cursor) {
    if ($cursor.NodeType -eq [System.Xml.XmlNodeType]::Element -and $cursor.LocalName -eq "Page") {
      $cLvl = 1
      [void][int]::TryParse($cursor.GetAttribute("pageLevel"), [ref]$cLvl)
      if ($cLvl -gt $oldLevel) {
        $subtreeNodes.Add($cursor)
        [void]$subtreeIds.Add($cursor.GetAttribute("ID"))
        $cursor = $cursor.NextSibling
        continue
      }
      break
    }
    $cursor = $cursor.NextSibling
  }

  $targetLevel = $oldLevel
  $rawTgtLvl = Get-Prop $HierarchyMove "targetPageLevel" $null
  if ($null -ne $rawTgtLvl -and [int]::TryParse([string]$rawTgtLvl, [ref]$targetLevel)) {
    if ($targetLevel -lt 1) { $targetLevel = 1 }
    if ($targetLevel -gt 3) { $targetLevel = 3 }
  }
  $delta = $targetLevel - $oldLevel

  # Validar estrictamente tope 1..3 para todo el subarbol
  foreach ($sn in $subtreeNodes) {
    $snLvl = 1
    [void][int]::TryParse($sn.GetAttribute("pageLevel"), [ref]$snLvl)
    if ($snLvl -lt 1) { $snLvl = 1 }
    $newLvl = $snLvl + $delta
    if ($newLvl -lt 1 -or $newLvl -gt 3) {
      throw "No se puede mover '$CardTitle': la pagina o sus subpaginas superarian el limite maximo de 3 niveles de OneNote."
    }
  }

  $parentPageId = [string](Get-Prop $HierarchyMove "parentPageId" "")
  $insertAfterId = [string](Get-Prop $HierarchyMove "insertAfterPageId" "")
  $position = [string](Get-Prop $HierarchyMove "position" "last-child")

  $remainingPages = @($pageNodes | Where-Object { -not $subtreeIds.Contains($_.GetAttribute("ID")) })

  $getLastDescendant = {
    param([System.Xml.XmlElement]$BaseNode)
    $bLvl = 1
    [void][int]::TryParse($BaseNode.GetAttribute("pageLevel"), [ref]$bLvl)
    if ($bLvl -lt 1) { $bLvl = 1 }
    $lastValid = $BaseNode
    $cur = $BaseNode.NextSibling
    while ($cur) {
      if ($cur.NodeType -eq [System.Xml.XmlNodeType]::Element -and $cur.LocalName -eq "Page") {
        $cid = $cur.GetAttribute("ID")
        if ($subtreeIds.Contains($cid)) {
          $cur = $cur.NextSibling
          continue
        }
        $curLvl = 1
        [void][int]::TryParse($cur.GetAttribute("pageLevel"), [ref]$curLvl)
        if ($curLvl -gt $bLvl) {
          $lastValid = $cur
          $cur = $cur.NextSibling
          continue
        }
        break
      }
      $cur = $cur.NextSibling
    }
    return $lastValid
  }

  $insertMode = "end"
  $anchorNode = $null

  if ($position -eq "after" -and $insertAfterId) {
    $refNode = $remainingPages | Where-Object { $_.GetAttribute("ID") -eq $insertAfterId } | Select-Object -First 1
    if ($refNode) {
      $anchorNode = & $getLastDescendant $refNode
      $insertMode = "after"
    }
  } elseif ($position -eq "before" -and $insertAfterId) {
    $refNode = $remainingPages | Where-Object { $_.GetAttribute("ID") -eq $insertAfterId } | Select-Object -First 1
    if ($refNode) {
      $anchorNode = $refNode
      $insertMode = "before"
    }
  } elseif ($parentPageId) {
    $parentNode = $remainingPages | Where-Object { $_.GetAttribute("ID") -eq $parentPageId } | Select-Object -First 1
    if ($parentNode) {
      if ($position -eq "first-child") {
        $anchorNode = $parentNode
      } else {
        $anchorNode = & $getLastDescendant $parentNode
      }
      $insertMode = "after"
    }
  } elseif ($position -eq "start" -and $remainingPages.Count -gt 0) {
    $anchorNode = $remainingPages[0]
    $insertMode = "before"
  }

  if ($insertMode -eq "end" -and $remainingPages.Count -gt 0) {
    $anchorNode = $remainingPages[$remainingPages.Count - 1]
    $insertMode = "after"
  }

  foreach ($sn in $subtreeNodes) {
    $snLvl = 1
    [void][int]::TryParse($sn.GetAttribute("pageLevel"), [ref]$snLvl)
    if ($snLvl -lt 1) { $snLvl = 1 }
    $sn.SetAttribute("pageLevel", [string]($snLvl + $delta))
  }

  if ($null -ne $anchorNode) {
    if ($insertMode -eq "before") {
      foreach ($sn in $subtreeNodes) {
        [void]$sectionNode.InsertBefore($sn, $anchorNode)
      }
    } else {
      $prev = $anchorNode
      foreach ($sn in $subtreeNodes) {
        [void]$sectionNode.InsertAfter($sn, $prev)
        $prev = $sn
      }
    }
  }

  $OneNote.UpdateHierarchy($secDoc.OuterXml)
  return $sectionId
}

function Invoke-OneNoteUpdate {
  param($OneNote, [object]$Op, [array]$FlatPages = @())
  $comPageId = Resolve-ExistingPageComId -OneNote $OneNote -Op $Op -FlatPages $FlatPages
  if (-not $comPageId) {
    throw "No se encontro la pagina '$(Get-Prop $Op 'cardTitle' '')' en los blocs abiertos de OneNote Desktop en este equipo (comprueba que el bloc este abierto en OneNote)."
  }
  $payload = Get-Prop $Op "payload" $null
  $updTitle = [bool](Get-Prop $payload "syncTitle" $true)
  Update-PageTitleAndMeta -OneNote $OneNote -PageId $comPageId -Op $Op -UpdateTitle $updTitle

  $movedSectionId = ""
  $hierarchyMove = Get-Prop $payload "hierarchyMove" $null
  if ($null -ne $hierarchyMove) {
    $movedSectionId = Move-OneNotePageSubtree -OneNote $OneNote -PageId $comPageId -HierarchyMove $hierarchyMove -FlatPages $FlatPages -CardTitle ([string](Get-Prop $Op "cardTitle" ""))
  } else {
    $pgMeta = $FlatPages | Where-Object { $_.id -eq $comPageId } | Select-Object -First 1
    if ($pgMeta) { $movedSectionId = [string](Get-Prop $pgMeta "sectionId" "") }
  }

  $desktopUri = ""
  try { $OneNote.GetHyperLinkToObject($comPageId, "", [ref]$desktopUri) } catch {}
  $webUrl = ""
  try { $OneNote.GetWebHyperlinktoObject($comPageId, "", [ref]$webUrl) } catch {}

  $ack = [ordered]@{
    opId        = [string](Get-Prop $Op "opId" "")
    cardId      = [string](Get-Prop $Op "cardId" "")
    target      = "onenote"
    action      = "update"
    status      = "synced"
    externalId  = $comPageId
    desktopUri  = $desktopUri
    webUrl      = $webUrl
    processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
  }
  if ($movedSectionId) {
    $ack["sectionId"] = $movedSectionId
  }
  return $ack
}

function Invoke-OneNoteDelete {
  param($OneNote, [object]$Op, [array]$FlatPages = @())
  $comPageId = Resolve-ExistingPageComId -OneNote $OneNote -Op $Op -FlatPages $FlatPages
  if (-not $comPageId) {
    Write-Log "Pagina OneNote '$(Get-Prop $Op 'cardTitle' '')' ya no existia en los blocs abiertos (marcada como borrada)." "WARN"
    return [ordered]@{
      opId        = [string](Get-Prop $Op "opId" "")
      cardId      = [string](Get-Prop $Op "cardId" "")
      target      = "onenote"
      action      = "delete"
      status      = "synced"
      externalId  = [string](Get-Prop $Op "externalId" "")
      processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
  }
  # Mover a la Papelera del bloc (deletePermanently = $false)
  $OneNote.DeleteHierarchy($comPageId, [DateTime]::MinValue, $false)
  return [ordered]@{
    opId        = [string](Get-Prop $Op "opId" "")
    cardId      = [string](Get-Prop $Op "cardId" "")
    target      = "onenote"
    action      = "delete"
    status      = "synced"
    externalId  = $comPageId
    processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
  }
}

function Get-OneNoteTreeSignature {
  param([object]$TreeObj)
  if ($null -eq $TreeObj) { return "" }
  $nbs = Get-Prop $TreeObj "notebooks" $null
  if ($null -eq $nbs) { return "" }
  $sb = [System.Text.StringBuilder]::new()
  $walk = $null
  $walk = {
    param([object]$Node, [string]$Tag)
    $id = [string](Get-Prop $Node "id" "")
    $nm = [string](Get-Prop $Node "name" "")
    [void]$sb.Append("$Tag|$id|$nm`n")
    $secs = Get-Prop $Node "sections" $null
    if ($null -ne $secs) {
      foreach ($s in @($secs)) {
        $sid = [string](Get-Prop $s "id" "")
        $snm = [string](Get-Prop $s "name" "")
        [void]$sb.Append("S|$sid|$snm`n")
        $pgs = Get-Prop $s "pages" $null
        if ($null -ne $pgs) {
          foreach ($p in @($pgs)) {
            $pgId = [string](Get-Prop $p "id" "")
            $pgTitle = [string](Get-Prop $p "title" "")
            $pgLvl = [string](Get-Prop $p "level" "1")
            [void]$sb.Append("P|$pgId|$pgTitle|$pgLvl`n")
          }
        }
      }
    }
    $grps = Get-Prop $Node "sectionGroups" $null
    if ($null -ne $grps) {
      foreach ($g in @($grps)) {
        & $walk $g "G"
      }
    }
  }
  foreach ($nb in @($nbs)) {
    & $walk $nb "N"
  }
  $bytes = $Utf8NoBom.GetBytes($sb.ToString())
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $hashBytes = $sha.ComputeHash($bytes)
    return ([System.BitConverter]::ToString($hashBytes)).Replace("-", "")
  } finally {
    $sha.Dispose()
  }
}

# ==================== OUTLOOK DESKTOP COM ====================

function Get-ShortStableHash {
  param([string]$Text)
  $bytes = $Utf8NoBom.GetBytes([string]$Text)
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $hashBytes = $sha.ComputeHash($bytes)
    return (([System.BitConverter]::ToString($hashBytes)).Replace("-", "").ToLowerInvariant().Substring(0, 16))
  } finally {
    $sha.Dispose()
  }
}

function Release-OutlookCtx {
  param($OutlookCtx)
  if ($null -eq $OutlookCtx) { return }
  try { Release-ComObject (Get-Prop $OutlookCtx "calendar" $null) } catch {}
  try { Release-ComObject (Get-Prop $OutlookCtx "ns" $null) } catch {}
  try { Release-ComObject (Get-Prop $OutlookCtx "app" $null) } catch {}
}

function Get-OutlookStoreNames {
  param($Namespace)
  $names = @()
  try { foreach ($s in $Namespace.Stores) { $names += [string]$s.DisplayName } } catch {}
  return ($names -join ", ")
}

function Find-OutlookStore {
  param($Namespace, [string]$Account)
  $needle = $Account.Trim().ToLowerInvariant()
  if (-not $needle) { return $null }
  # 1) Por cuenta (SMTP) -> almacen de entrega
  try {
    foreach ($acc in $Namespace.Accounts) {
      $smtp = ""
      try { $smtp = ([string]$acc.SmtpAddress).ToLowerInvariant() } catch {}
      $dn = ""
      try { $dn = ([string]$acc.DisplayName).ToLowerInvariant() } catch {}
      if ($smtp -eq $needle -or $dn -eq $needle) {
        try { $ds = $acc.DeliveryStore; if ($null -ne $ds) { return $ds } } catch {}
      }
    }
  } catch {}
  # 2) Por nombre del almacen (DisplayName contiene el texto)
  try {
    foreach ($s in $Namespace.Stores) {
      $sd = ([string]$s.DisplayName).ToLowerInvariant()
      if ($sd -eq $needle -or $sd.Contains($needle)) { return $s }
    }
  } catch {}
  return $null
}

function Get-OutlookCom {
  $ol = $null; $ns = $null; $cal = $null; $probeItems = $null; $store = $null
  try {
    $ol = New-Object -ComObject Outlook.Application
    $ns = $ol.GetNamespace("MAPI")
    if ($null -eq $ns) {
      Release-ComObject $ol
      return $null
    }
    # olFolderCalendar = 9. Si se indica -OutlookAccount (email o nombre del almacen), se usa el calendario de ESA cuenta.
    $store = $null
    if ($OutlookAccount) {
      $store = Find-OutlookStore -Namespace $ns -Account $OutlookAccount
      if ($null -eq $store) {
        Write-Log "No se encontro ninguna cuenta/almacen de Outlook que coincida con '$OutlookAccount'. Cuentas disponibles: $(Get-OutlookStoreNames -Namespace $ns)" "ERROR"
        Release-ComObject $ns; Release-ComObject $ol
        return $null
      }
      $cal = $store.GetDefaultFolder(9)
    } else {
      $cal = $ns.GetDefaultFolder(9)
    }
    if ($null -eq $cal) {
      Release-ComObject $ns; Release-ComObject $ol
      return $null
    }
    $probeItems = $cal.Items
    if ($null -eq $probeItems) {
      Release-ComObject $cal; Release-ComObject $ns; Release-ComObject $ol
      return $null
    }
    $ver = ""
    try { $ver = [string]$ol.Version } catch {}
    return @{
      app      = $ol
      ns       = $ns
      calendar = $cal
      store    = $store
      version  = $ver
    }
  } catch {
    Release-ComObject $cal; Release-ComObject $ns; Release-ComObject $ol
    return $null
  } finally {
    Release-ComObject $probeItems
  }
}

function Test-OutlookComAlive {
  param($OutlookCtx)
  if ($null -eq $OutlookCtx -or $null -eq $OutlookCtx.calendar) { return $false }
  $probeItems = $null
  try {
    $probeItems = $OutlookCtx.calendar.Items
    if ($null -eq $probeItems) { return $false }
    $null = $OutlookCtx.calendar.DefaultItemType
    return $true
  } catch {
    return $false
  } finally {
    Release-ComObject $probeItems
  }
}

function Parse-IsoLocalDateTime {
  param([string]$IsoStr)
  if (-not $IsoStr) { return $null }
  $trimmed = $IsoStr.Trim()
  $formats = @(
    "yyyy-MM-ddTHH:mm:ss",
    "yyyy-MM-ddTHH:mm",
    "yyyy-MM-dd HH:mm:ss",
    "yyyy-MM-dd HH:mm",
    "yyyy-MM-dd"
  )
  foreach ($fmt in $formats) {
    $dt = [DateTime]::MinValue
    if ([DateTime]::TryParseExact($trimmed, $fmt, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
      return $dt
    }
  }
  try {
    return [DateTime]::Parse($trimmed, [System.Globalization.CultureInfo]::InvariantCulture)
  } catch {
    return $null
  }
}

function Get-OutlookCategoriesArray {
  param([string]$RawCategories)
  $list = [System.Collections.Generic.List[string]]::new()
  if (-not $RawCategories) { return @() }
  $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
  foreach ($part in ($RawCategories -split '[,;]')) {
    $t = $part.Trim()
    if (-not $t) { continue }
    if ($t.Equals("outlook", [System.StringComparison]::OrdinalIgnoreCase)) { continue }
    if ($seen.Add($t)) { $list.Add($t) }
  }
  return $list.ToArray()
}

function Format-OutlookCategoriesString {
  param($CategoriesRaw)
  $list = [System.Collections.Generic.List[string]]::new()
  if ($null -ne $CategoriesRaw) {
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in @($CategoriesRaw)) {
      if ($null -eq $c) { continue }
      $t = ([string]$c).Trim()
      if (-not $t) { continue }
      if ($t.Equals("outlook", [System.StringComparison]::OrdinalIgnoreCase)) { continue }
      if ($seen.Add($t)) { $list.Add($t) }
    }
  }
  if ($list.Count -eq 0) { return "" }
  $sep = ","
  try {
    $cultureSep = [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ListSeparator
    if ($cultureSep) { $sep = $cultureSep }
  } catch {}
  return ($list.ToArray() -join "$sep ")
}

function Get-OutlookAppointmentKey {
  param($Appt)
  $entryId = ""
  try { $entryId = [string]$Appt.EntryID } catch {}
  if (-not $entryId) { return "" }
  $isRec = $false
  try { $isRec = [bool]$Appt.IsRecurring } catch {}
  if ($isRec) {
    $occDate = ""
    try { $occDate = ([DateTime]$Appt.Start).ToString("yyyy-MM-dd") } catch {}
    if ($occDate) { return "$entryId|occ|$occDate" }
  }
  return $entryId
}

function Get-OutlookAppointmentDateRange {
  param(
    [DateTime]$StartDt,
    [DateTime]$EndDt,
    [bool]$IsAllDay = $false
  )
  $startDate = $StartDt.ToString("yyyy-MM-dd")
  if ($IsAllDay) {
    $lastDay = if ($EndDt.Date -gt $StartDt.Date) { $EndDt.Date.AddDays(-1) } else { $StartDt.Date }
    $dueDate = $lastDay.ToString("yyyy-MM-dd")
    $isMultiDay = ($lastDay -gt $StartDt.Date)
    return @{
      startDate  = if ($isMultiDay) { $startDate } else { "" }
      dueDate    = $dueDate
      dueTime    = ""
      dueEndTime = ""
      allDay     = $true
      isMultiDay = $isMultiDay
    }
  }

  $dueTime = $StartDt.ToString("HH:mm")
  if ($EndDt -gt $StartDt) {
    # Si un evento termina exactamente a las 00:00 de otro dia, en Outlook el dia final es exclusivo
    # (ej. 20/01 00:00 -> 23/01 00:00 ocupa los dias 20, 21 y 22, NO el 23).
    if ($EndDt.Date -gt $StartDt.Date -and $EndDt.TimeOfDay.TotalSeconds -eq 0) {
      $lastDay = $EndDt.Date.AddDays(-1)
      $dueDate = $lastDay.ToString("yyyy-MM-dd")
      $isMultiDay = ($lastDay -gt $StartDt.Date)
      if ($StartDt.TimeOfDay.TotalSeconds -eq 0) {
        return @{
          startDate  = if ($isMultiDay) { $startDate } else { "" }
          dueDate    = $dueDate
          dueTime    = ""
          dueEndTime = ""
          allDay     = $true
          isMultiDay = $isMultiDay
        }
      }
      return @{
        startDate  = if ($isMultiDay) { $startDate } else { "" }
        dueDate    = $dueDate
        dueTime    = $dueTime
        dueEndTime = "23:59"
        allDay     = $false
        isMultiDay = $isMultiDay
      }
    }
    $dueDate = $EndDt.Date.ToString("yyyy-MM-dd")
    $dueEndTime = $EndDt.ToString("HH:mm")
    $isMultiDay = ($dueDate -gt $startDate)
    return @{
      startDate  = if ($isMultiDay) { $startDate } else { "" }
      dueDate    = $dueDate
      dueTime    = $dueTime
      dueEndTime = $dueEndTime
      allDay     = $false
      isMultiDay = $isMultiDay
    }
  }

  return @{
    startDate  = ""
    dueDate    = $startDate
    dueTime    = $dueTime
    dueEndTime = ""
    allDay     = $false
    isMultiDay = $false
  }
}

function Format-OutlookDayOfWeekMask {
  param([int]$Mask)
  # olSunday=1, olMonday=2, olTuesday=4, olWednesday=8, olThursday=16, olFriday=32, olSaturday=64
  $ordered = @(
    @{ bit = 2; label = "L" },
    @{ bit = 4; label = "M" },
    @{ bit = 8; label = "X" },
    @{ bit = 16; label = "J" },
    @{ bit = 32; label = "V" },
    @{ bit = 64; label = "S" },
    @{ bit = 1; label = "D" }
  )
  if ($Mask -eq 62) { return "L-V" }
  if ($Mask -eq 127) { return "todos los dias" }
  $parts = @()
  foreach ($d in $ordered) {
    if (($Mask -band $d.bit) -ne 0) { $parts += $d.label }
  }
  return ($parts -join ", ")
}

function Get-OutlookRecurrenceMeta {
  param(
    $Appt,
    [string]$EventKey,
    [DateTime]$StartDt
  )
  if ($null -eq $Appt) { return $null }
  $isRec = $false
  try { $isRec = [bool]$Appt.IsRecurring } catch {}
  $hasOccKey = ($EventKey -and $EventKey.Contains("|occ|"))
  if (-not $isRec -and -not $hasOccKey) { return $null }

  $masterId = $EventKey
  $origDate = $StartDt.ToString("yyyy-MM-dd")
  if ($EventKey -match '^(.+)\|occ\|(\d{4}-\d{2}-\d{2})$') {
    $masterId = $Matches[1]
    $origDate = $Matches[2]
  } else {
    try {
      $eid = [string]$Appt.EntryID
      if ($eid) { $masterId = $eid }
    } catch {}
  }

  $recState = 0
  try { $recState = [int]$Appt.RecurrenceState } catch {}
  $isException = ($recState -eq 3)

  $summary = "Recurrente"
  $pattern = $null
  try {
    $pattern = $Appt.GetRecurrencePattern()
    if ($null -ne $pattern) {
      $rType = -1
      $interval = 1
      $dowMask = 0
      $dom = 0
      $inst = 0
      try { $rType = [int]$pattern.RecurrenceType } catch {}
      try { $interval = [Math]::Max(1, [int]$pattern.Interval) } catch {}
      try { $dowMask = [int]$pattern.DayOfWeekMask } catch {}
      try { $dom = [int]$pattern.DayOfMonth } catch {}
      try { $inst = [int]$pattern.Instance } catch {}

      switch ($rType) {
        0 {
          if ($dowMask -eq 62) {
            $summary = "Cada dia laborable (L-V)"
          } elseif ($interval -eq 1) {
            $summary = "Diaria"
          } else {
            $summary = "Cada $interval dias"
          }
        }
        1 {
          $daysTxt = Format-OutlookDayOfWeekMask -Mask $dowMask
          if ($interval -eq 1) {
            $summary = if ($daysTxt) { "Semanal ($daysTxt)" } else { "Semanal" }
          } else {
            $summary = if ($daysTxt) { "Cada $interval semanas ($daysTxt)" } else { "Cada $interval semanas" }
          }
        }
        2 {
          if ($interval -eq 1) {
            $summary = if ($dom -gt 0) { "Mensual (dia $dom)" } else { "Mensual" }
          } else {
            $summary = if ($dom -gt 0) { "Cada $interval meses (dia $dom)" } else { "Cada $interval meses" }
          }
        }
        3 {
          $ord = switch ($inst) { 1 { "1.er" } 2 { "2.o" } 3 { "3.er" } 4 { "4.o" } 5 { "ultimo" } default { "" } }
          $daysTxt = Format-OutlookDayOfWeekMask -Mask $dowMask
          $base = if ($interval -eq 1) { "Mensual" } else { "Cada $interval meses" }
          $summary = if ($ord -and $daysTxt) { "$base ($ord $daysTxt)" } else { $base }
        }
        5 { $summary = if ($interval -eq 1) { "Anual" } else { "Cada $interval anos" } }
        6 { $summary = if ($interval -eq 1) { "Anual" } else { "Cada $interval anos" } }
        default { $summary = "Recurrente" }
      }
    }
  } catch {} finally {
    Release-ComObject $pattern
  }

  return [ordered]@{
    source         = "outlook"
    seriesMasterId = $masterId
    isException    = $isException
    originalDate   = $origDate
    summary        = $summary
  }
}

function Get-OutlookUserProp {
  param($Appt, [string]$PropName)
  $ups = $null; $up = $null
  try {
    $ups = $Appt.UserProperties
    if ($null -ne $ups) {
      $up = $ups.Find($PropName)
      if ($null -ne $up -and $null -ne $up.Value) {
        return [string]$up.Value
      }
    }
  } catch {} finally {
    Release-ComObject $up
    Release-ComObject $ups
  }
  return ""
}

function Set-OutlookUserProp {
  param($Appt, [string]$PropName, [string]$Value)
  if (-not $PropName) { return }
  $ups = $null; $up = $null
  try {
    $ups = $Appt.UserProperties
    if ($null -ne $ups) {
      $up = $ups.Find($PropName)
      if ($null -eq $up) {
        # olText = 1
        $up = $ups.Add($PropName, 1)
      }
      $up.Value = [string]$Value
    }
  } catch {} finally {
    Release-ComObject $up
    Release-ComObject $ups
  }
}

function Get-OutlookWindowAppointments {
  param(
    $CalendarFolder,
    [DateTime]$WindowStart,
    [DateTime]$WindowEnd,
    [int]$MaxItems = 2000,
    [ref]$QueryOk = $null,
    [ref]$Truncated = $null,
    [ref]$RecurrenceIncomplete = $null
  )
  $results = [System.Collections.Generic.List[object]]::new()
  if ($null -ne $QueryOk) { $QueryOk.Value = $false }
  if ($null -ne $Truncated) { $Truncated.Value = $false }
  if ($null -ne $RecurrenceIncomplete) { $RecurrenceIncomplete.Value = $false }
  if ($null -eq $CalendarFolder) { return @() }
  $items = $null
  $restricted = $null
  try {
    $items = $CalendarFolder.Items
    if ($null -eq $items) {
      Write-Log "Calendario de Outlook COM devolvio Items nulo (se reconectara en el proximo ciclo)." "WARN"
      return @()
    }
    # Outlook COM requiere Sort("[Start]") ANTES de IncludeRecurrences = $true
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
    $startFilter = $WindowStart.ToString("g")
    $endFilter = $WindowEnd.ToString("g")
    $filter = "[Start] <= '$endFilter' AND [End] >= '$startFilter'"
    $restricted = $items.Restrict($filter)
    if ($null -eq $restricted) {
      Write-Log "Calendario de Outlook COM devolvio Restrict nulo (se reconectara en el proximo ciclo)." "WARN"
      return @()
    }
    $count = 0
    $scanned = 0
    $scanLimit = [Math]::Max($MaxItems * 5, 10000)
    # IMPORTANTE: con IncludeRecurrences hay que recorrer con GetFirst/GetNext.
    # Un 'foreach' de PowerShell puede enumerar por indice (Count/Item), que ignora IncludeRecurrences
    # y devuelve solo las series maestras -> las ocurrencias "desaparecen" y se borraban de NEXUS.
    $it = $restricted.GetFirst()
    while ($null -ne $it) {
      $scanned++
      if ($count -ge $MaxItems -or $scanned -gt $scanLimit) {
        if ($null -ne $Truncated) { $Truncated.Value = $true }
        Release-ComObject $it
        break
      }
      $keep = $false
      try {
        $cls = 0
        try { $cls = [int]$it.Class } catch {}
        # olAppointment = 26
        if ($cls -eq 26) {
          $mStatus = 0
          try { $mStatus = [int]$it.MeetingStatus } catch {}
          # olMeetingCanceled = 5, olMeetingReceivedAndCanceled = 7
          if ($mStatus -ne 5 -and $mStatus -ne 7) {
            # olApptMaster = 1: si aparece la serie maestra, la expansion de recurrencias no funciono
            $recState = 0
            try { $recState = [int]$it.RecurrenceState } catch {}
            if ($recState -eq 1) {
              if ($null -ne $RecurrenceIncomplete) { $RecurrenceIncomplete.Value = $true }
            } else {
              $st = [DateTime]::MinValue
              $stOk = $false
              try { $st = [DateTime]$it.Start; $stOk = $true } catch {}
              $en = $st
              if ($stOk) {
                try { $en = [DateTime]$it.End } catch { $en = $st }
                if ($en -le $st) { $en = $st.AddMinutes(1) }
              }
              if ($stOk -and $st -lt $WindowEnd -and $en -gt $WindowStart) {
                $results.Add($it)
                $count++
                $keep = $true
              }
            }
          }
        }
      } finally {
        if (-not $keep) { Release-ComObject $it }
      }
      $it = $restricted.GetNext()
    }
    if ($null -ne $QueryOk) { $QueryOk.Value = $true }
  } catch {
    Write-Log "Aviso leyendo calendario de Outlook: $($_.Exception.Message)" "WARN"
  } finally {
    Release-ComObject $restricted
    Release-ComObject $items
  }
  return $results.ToArray()
}

function Get-OutlookDeletedFolderEntryId {
  param($OutlookCtx)
  if ($null -eq $OutlookCtx -or $null -eq $OutlookCtx.ns) { return "" }
  $delFolder = $null
  try {
    # olFolderDeletedItems = 3
    $st = Get-Prop $OutlookCtx "store" $null
    $delFolder = if ($null -ne $st) { $st.GetDefaultFolder(3) } else { $OutlookCtx.ns.GetDefaultFolder(3) }
    if ($null -ne $delFolder) { return [string]$delFolder.EntryID }
  } catch {} finally {
    Release-ComObject $delFolder
  }
  return ""
}

function Test-OutlookEventStillActive {
  param(
    $OutlookCtx,
    [string]$EventKey,
    [string]$DeletedFolderEntryId = ""
  )
  if (-not $EventKey -or $null -eq $OutlookCtx -or $null -eq $OutlookCtx.ns) {
    return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false }
  }
  # Las ocurrencias recurrentes (EntryID|occ|yyyy-MM-dd) ya se expandieron en la ventana; si no aparecio en su fecha, fue borrada o movida
  if ($EventKey.Contains("|occ|")) {
    # Si no se puede confirmar el maestro, no se considera borrada (evita falsos borrados)
    $masterKey = $EventKey.Substring(0, $EventKey.IndexOf("|occ|"))
    $m = Test-OutlookEventStillActive -OutlookCtx $OutlookCtx -EventKey $masterKey -DeletedFolderEntryId $DeletedFolderEntryId
    if ($null -ne $m["item"]) { Release-ComObject $m["item"] }
    if ([bool]$m["unknown"] -or [bool]$m["isLegacy"]) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $true } }
    if (-not [bool]$m["exists"]) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false } }
    # La serie sigue activa: comprobar directamente en el patron si la ocurrencia (o su excepcion movida) existe
    $occItem = $null
    try {
      $probeOp = [pscustomobject]@{ externalId = $EventKey; cardId = ""; cardTitle = ""; payload = $null }
      $occItem = Resolve-OutlookAppointment -OutlookCtx $OutlookCtx -Op $probeOp -AllowLooseSubjectMatch $false
    } catch {
      return @{ exists = $false; item = $null; isLegacy = $false; unknown = $true }
    }
    if ($null -ne $occItem) { return @{ exists = $true; item = $occItem; isLegacy = $false; unknown = $false } }
    return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false }
  }
  # IDs legacy de Microsoft Graph (no son EntryID MAPI de Outlook Desktop)
  if ($EventKey.StartsWith("AAMk") -or $EventKey.StartsWith("AQMk")) {
    return @{ exists = $false; item = $null; isLegacy = $true; unknown = $false }
  }
  $item = $null
  $parentFolder = $null
  $keepItem = $false
  try {
    $item = $OutlookCtx.ns.GetItemFromID($EventKey)
    if ($null -eq $item) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false } }
    $cls = 0
    try { $cls = [int]$item.Class } catch {}
    if ($cls -ne 26) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false } }
    $mStatus = 0
    try { $mStatus = [int]$item.MeetingStatus } catch {}
    if ($mStatus -eq 5 -or $mStatus -eq 7) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false } }
    if ($DeletedFolderEntryId) {
      $parentEntryId = ""
      try {
        $parentFolder = $item.Parent
        if ($null -ne $parentFolder) { $parentEntryId = [string]$parentFolder.EntryID }
      } catch {}
      if ($parentEntryId -and $parentEntryId.Equals($DeletedFolderEntryId, [System.StringComparison]::OrdinalIgnoreCase)) {
        return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false }
      }
    }
    $keepItem = $true
    return @{ exists = $true; item = $item; isLegacy = $false; unknown = $false }
  } catch {
    # Solo MAPI_E_NOT_FOUND (0x8004010F) confirma que el elemento ya no existe; cualquier otro error es incierto -> NO borrar
    $hr = 0
    try { $hr = [int]$_.Exception.HResult } catch {}
    $notFound = ($hr -eq -2147221233) -or ($_.Exception.Message -match '0x8004010F|no se pudo encontrar|could not be found|cannot be found')
    if ($notFound) { return @{ exists = $false; item = $null; isLegacy = $false; unknown = $false } }
    return @{ exists = $false; item = $null; isLegacy = $false; unknown = $true }
  } finally {
    Release-ComObject $parentFolder
    if (-not $keepItem) { Release-ComObject $item }
  }
}

function Test-OutlookIsMeetingWithAttendees {
  param($Appt)
  if ($null -eq $Appt) { return $false }
  $mStatus = 0
  try { $mStatus = [int]$Appt.MeetingStatus } catch {}
  # olNonMeeting = 0; 1=olMeeting (organizador), 3=olMeetingReceived (invitado), 5/7=canceled
  if ($mStatus -ne 0) { return $true }
  $recCount = 0
  $recs = $null
  try {
    $recs = $Appt.Recipients
    if ($null -ne $recs) { $recCount = [int]$recs.Count }
  } catch {} finally {
    Release-ComObject $recs
  }
  if ($recCount -gt 0) { return $true }
  $reqAtt = ""
  $optAtt = ""
  try { $reqAtt = ([string]$Appt.RequiredAttendees).Trim() } catch {}
  try { $optAtt = ([string]$Appt.OptionalAttendees).Trim() } catch {}
  if ($reqAtt -or $optAtt) { return $true }
  return $false
}

function Resolve-OutlookAppointment {
  param(
    $OutlookCtx,
    [object]$Op,
    [bool]$AllowLooseSubjectMatch = $true
  )
  if ($null -eq $OutlookCtx) { return $null }
  $ns = $OutlookCtx.ns
  $cal = $OutlookCtx.calendar
  $extId = [string](Get-Prop $Op "externalId" "")
  $cardIdStr = [string](Get-Prop $Op "cardId" "")
  $payload = Get-Prop $Op "payload" $null

  # 1. Resolucion directa por EntryID MAPI (soporta sufijo |occ|yyyy-MM-dd para recurrentes y excepciones movidas)
  if ($extId -and -not $extId.StartsWith("AAMk") -and -not $extId.StartsWith("AQMk")) {
    $baseId = $extId
    $occDateStr = ""
    if ($extId -match '^(.+)\|occ\|(\d{4}-\d{2}-\d{2})$') {
      $baseId = $Matches[1]
      $occDateStr = $Matches[2]
    }
    $item = $null
    $pattern = $null
    $exceptions = $null
    $keepMaster = $false
    try {
      $item = $ns.GetItemFromID($baseId)
      if ($null -ne $item) {
        if ($occDateStr) {
          $occBase = Parse-IsoLocalDateTime -IsoStr $occDateStr
          if ($null -ne $occBase) {
            try {
              $pattern = $item.GetRecurrencePattern()
              $startTimeOfDay = ([DateTime]$item.Start).TimeOfDay
              $occStart = $occBase.Date.Add($startTimeOfDay)
              try {
                $occItem = $pattern.GetOccurrence($occStart)
                if ($null -ne $occItem) { return $occItem }
              } catch {
                # Si la ocurrencia fue movida a otra fecha (Excepcion de Outlook), buscarla en Exceptions
                try {
                  $exceptions = $pattern.Exceptions
                  if ($null -ne $exceptions) {
                    foreach ($ex in $exceptions) {
                      $exDeleted = $false
                      try { $exDeleted = [bool]$ex.Deleted } catch {}
                      if ($exDeleted) { Release-ComObject $ex; continue }
                      $exAppt = $null
                      $matchedEx = $false
                      try {
                        $exAppt = $ex.AppointmentItem
                        if ($null -ne $exAppt) {
                          $exStartDate = ([DateTime]$exAppt.Start).Date
                          $exOrigDate = $occBase.Date.AddDays(-1)
                          try { $exOrigDate = ([DateTime]$ex.OriginalDate).Date } catch {}
                          if ($exStartDate -eq $occBase.Date -or $exOrigDate -eq $occBase.Date) {
                            $matchedEx = $true
                            Release-ComObject $ex
                            return $exAppt
                          }
                        }
                      } catch {} finally {
                        if (-not $matchedEx) { Release-ComObject $exAppt }
                      }
                      Release-ComObject $ex
                    }
                  }
                } catch {}
              }
            } catch {}
          }
          # NUNCA devolver la serie maestra si se buscaba una ocurrencia especifica
          return $null
        }
        $keepMaster = $true
        return $item
      }
    } catch {} finally {
      Release-ComObject $exceptions
      Release-ComObject $pattern
      if (-not $keepMaster) { Release-ComObject $item }
    }
  }

  # 2. Busqueda en ventana de calendario por UserProperty("NexusCardId") o titulo+fecha
  $now = Get-Date
  $winStart = $now.Date.AddDays(-30)
  $winEnd = $now.Date.AddDays(120)
  $appts = @(Get-OutlookWindowAppointments -CalendarFolder $cal -WindowStart $winStart -WindowEnd $winEnd)
  $selectedAppt = $null

  try {
    if ($cardIdStr) {
      foreach ($a in $appts) {
        $isRecA = $false
        try { $isRecA = [bool]$a.IsRecurring } catch {}
        if ($isRecA) { continue }
        $propCard = Get-OutlookUserProp -Appt $a -PropName "NexusCardId"
        if ($propCard -and $propCard -eq $cardIdStr) {
          $selectedAppt = $a
          return $selectedAppt
        }
      }
    }

    if (-not $AllowLooseSubjectMatch) {
      return $null
    }

    $subj = [string](Get-Prop $payload "subject" "")
    if (-not $subj) { $subj = [string](Get-Prop $Op "cardTitle" "") }
    $dueDate = [string](Get-Prop $payload "dueDate" "")
    if ($subj) {
      $subjNorm = $subj.Trim().ToLowerInvariant()
      $subjMatches = @($appts | Where-Object {
        $isRecB = $false
        try { $isRecB = [bool]$_.IsRecurring } catch {}
        if ($isRecB) { return $false }
        $s = ""
        try { $s = [string]$_.Subject } catch {}
        $s -and $s.Trim().ToLowerInvariant() -eq $subjNorm
      })
      if ($subjMatches.Count -eq 1 -and -not (Test-OutlookIsMeetingWithAttendees -Appt $subjMatches[0])) {
        Write-Log "Evento Outlook re-vinculado por asunto unico -> '$subj'" "INFO"
        $selectedAppt = $subjMatches[0]
        return $selectedAppt
      }
      if ($subjMatches.Count -gt 1 -and $dueDate) {
        $dateMatches = @($subjMatches | Where-Object {
          $d = ""
          try { $d = ([DateTime]$_.Start).ToString("yyyy-MM-dd") } catch {}
          $d -eq $dueDate -and -not (Test-OutlookIsMeetingWithAttendees -Appt $_)
        })
        if ($dateMatches.Count -ge 1) {
          Write-Log "Evento Outlook re-vinculado por asunto+fecha -> '$subj' ($dueDate)" "INFO"
          $selectedAppt = $dateMatches[0]
          return $selectedAppt
        }
      }
    }
    return $null
  } finally {
    foreach ($a in $appts) {
      if ($null -ne $selectedAppt -and [object]::ReferenceEquals($a, $selectedAppt)) { continue }
      Release-ComObject $a
    }
  }
}

function Apply-OutlookPayloadToAppointment {
  param(
    $Appt,
    [object]$Op,
    [bool]$IsCreate = $false
  )
  $payload = Get-Prop $Op "payload" $null
  $dirty = $false
  $isMeeting = (-not $IsCreate) -and (Test-OutlookIsMeetingWithAttendees -Appt $Appt)

  # Guardar BusyStatus y Sensitivity originales ANTES de tocar nada
  # (Outlook COM resetea BusyStatus a olFree=0 al tocar AllDayEvent)
  $origBusyStatus = 2 # olBusy (Ocupado)
  $origSensitivity = $null
  $recState = 0
  if (-not $IsCreate) {
    try { $origBusyStatus = [int]$Appt.BusyStatus } catch { $origBusyStatus = 2 }
    try { $origSensitivity = [int]$Appt.Sensitivity } catch { $origSensitivity = $null }
    try { $recState = [int]$Appt.RecurrenceState } catch { $recState = 0 }
  }

  $catsRaw = Get-Prop $payload "categories" $null
  $targetCats = if ($null -ne $catsRaw) { Format-OutlookCategoriesString -CategoriesRaw $catsRaw } else { $null }

  if ($isMeeting) {
    # PROTECCION DE REUNIONES CON PARTICIPANTES:
    # Nunca modificar asunto, fecha, hora, AllDayEvent, BusyStatus, Sensitivity ni UserProperties en una reunion compartida
    # para evitar enviar avisos o cancelaciones a los asistentes. Solo sincronizar categorias locales.
    if ($null -ne $targetCats) {
      $curCats = ""
      try { $curCats = [string]$Appt.Categories } catch {}
      $curSig = ((@(Get-OutlookCategoriesArray -RawCategories $curCats) | Sort-Object) -join "|").ToLowerInvariant()
      $tgtSig = ((@(Get-OutlookCategoriesArray -RawCategories $targetCats) | Sort-Object) -join "|").ToLowerInvariant()
      if ($curSig -ne $tgtSig) {
        $Appt.Categories = $targetCats
        try { $Appt.BusyStatus = $origBusyStatus } catch {}
        if ($null -ne $origSensitivity) { try { $Appt.Sensitivity = $origSensitivity } catch {} }
        $dirty = $true
      }
    }
    return @{ dirty = $dirty; protectedMeeting = $true }
  }

  $subj = [string](Get-Prop $payload "subject" "")
  if (-not $subj) { $subj = [string](Get-Prop $Op "cardTitle" "Sin titulo") }
  $curSubj = ""
  try { $curSubj = [string]$Appt.Subject } catch {}
  if ($IsCreate -or $curSubj -ne $subj) {
    $Appt.Subject = $subj
    $dirty = $true
  }

  $rawChangedFields = Get-Prop $Op "changedFields" $null
  $changedFields = @()
  if ($null -ne $rawChangedFields) {
    $changedFields = @($rawChangedFields | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
  }
  $hasScheduleChange = $false
  foreach ($cf in $changedFields) {
    if ($cf -match '^(dueDate|dueTime|dueEndTime|allDay|startDate|schedule|fecha|hora|inicio|fin)$') {
      $hasScheduleChange = $true
      break
    }
  }
  $shouldUpdateDates = $IsCreate -or ($changedFields.Count -eq 0) -or $hasScheduleChange

  $isAllDay = [bool](Get-Prop $payload "isAllDay" $false)
  $startStr = [string](Get-Prop $payload "startDateTime" "")
  $endStr = [string](Get-Prop $payload "endDateTime" "")
  $dueDateStr = [string](Get-Prop $payload "dueDate" "")

  $startDt = Parse-IsoLocalDateTime -IsoStr $startStr
  $endDt = Parse-IsoLocalDateTime -IsoStr $endStr
  if ($null -eq $startDt -and $dueDateStr) {
    $startDt = Parse-IsoLocalDateTime -IsoStr $dueDateStr
  }

  $curAllDay = $false
  try { $curAllDay = [bool]$Appt.AllDayEvent } catch {}

  if ($shouldUpdateDates -and $null -ne $startDt) {
    # olApptMaster = 1: nunca sobrescribir Start/End de una serie maestra recurrente al editar una tarjeta individual
    if (-not $IsCreate -and $recState -eq 1) {
      Write-Log "Proteccion de serie recurrente: se omitio modificar fechas de la serie maestra '$subj'." "WARN"
    } elseif ($isAllDay) {
      $dayStart = $startDt.Date
      $dayEnd = if ($null -ne $endDt -and $endDt.Date -gt $dayStart) { $endDt.Date } else { $dayStart.AddDays(1) }
      $curStart = [DateTime]::MinValue
      $curEnd = [DateTime]::MinValue
      try { $curStart = [DateTime]$Appt.Start } catch {}
      try { $curEnd = [DateTime]$Appt.End } catch {}
      if ($IsCreate -or -not $curAllDay -or $curStart.Date -ne $dayStart -or $curEnd.Date -ne $dayEnd) {
        $Appt.Start = $dayStart
        $Appt.End = $dayEnd
        if ($IsCreate -or -not $curAllDay) {
          $Appt.AllDayEvent = $true
        }
        $dirty = $true
      }
    } else {
      $targetEndDt = if ($null -ne $endDt -and $endDt -gt $startDt) { $endDt } else { $startDt.AddMinutes(60) }
      $curStart = [DateTime]::MinValue
      $curEnd = [DateTime]::MinValue
      try { $curStart = [DateTime]$Appt.Start } catch {}
      try { $curEnd = [DateTime]$Appt.End } catch {}
      if ($IsCreate -or $curAllDay -or $curStart -ne $startDt -or $curEnd -ne $targetEndDt) {
        # Solo tocar AllDayEvent si realmente cambia (en Outlook COM tocar AllDayEvent resetea BusyStatus a olFree)
        if ($curAllDay) {
          $Appt.AllDayEvent = $false
        }
        $Appt.Start = $startDt
        $Appt.End = $targetEndDt
        $dirty = $true
      }
    }
  }

  # Preservar/fijar BusyStatus: en creacion Ocupado (2) para citas con hora y Disponible (0) para todo el dia;
  # en actualizacion conservar SIEMPRE el estado original del evento en Outlook.
  $targetBusy = if ($IsCreate) {
    if ($isAllDay) { 0 } else { 2 }
  } else {
    $origBusyStatus
  }
  if ($IsCreate -or $dirty) {
    try {
      if ([int]$Appt.BusyStatus -ne $targetBusy) {
        $Appt.BusyStatus = $targetBusy
      }
    } catch {}
  }

  # Privacidad (Sensitivity): en creacion Privado (olPrivate = 2) por defecto;
  # en actualizacion conservar SIEMPRE el estado original del evento en Outlook.
  if ($IsCreate) {
    try { $Appt.Sensitivity = 2 } catch {}
  } elseif ($dirty -and $null -ne $origSensitivity) {
    try {
      if ([int]$Appt.Sensitivity -ne $origSensitivity) {
        $Appt.Sensitivity = $origSensitivity
      }
    } catch {}
  }

  if ($null -ne $targetCats) {
    $curCats = ""
    try { $curCats = [string]$Appt.Categories } catch {}
    $curSig = ((@(Get-OutlookCategoriesArray -RawCategories $curCats) | Sort-Object) -join "|").ToLowerInvariant()
    $tgtSig = ((@(Get-OutlookCategoriesArray -RawCategories $targetCats) | Sort-Object) -join "|").ToLowerInvariant()
    if ($IsCreate -or $curSig -ne $tgtSig) {
      $Appt.Categories = $targetCats
      $dirty = $true
    }
  }

  $cardIdStr = [string](Get-Prop $Op "cardId" "")
  if ($cardIdStr) {
    $existingCardProp = Get-OutlookUserProp -Appt $Appt -PropName "NexusCardId"
    if ($existingCardProp -ne $cardIdStr) {
      Set-OutlookUserProp -Appt $Appt -PropName "NexusCardId" -Value $cardIdStr
      $dirty = $true
    }
  }

  return @{ dirty = $dirty; protectedMeeting = $false }
}

function Invoke-OutlookCreate {
  param($OutlookCtx, [object]$Op)
  if ($null -eq $OutlookCtx) {
    throw "Outlook Desktop no esta disponible (COM Outlook.Application)."
  }
  $appt = $null
  try {
    # olAppointmentItem = 1
    # Items.Add crea el evento en el calendario configurado (no en el predeterminado del perfil)
    $calItems = $null
    try { $calItems = $OutlookCtx.calendar.Items; $appt = $calItems.Add(1) } finally { Release-ComObject $calItems }
    $null = Apply-OutlookPayloadToAppointment -Appt $appt -Op $Op -IsCreate $true
    $appt.Save()
    $eventKey = Get-OutlookAppointmentKey -Appt $appt
    return [ordered]@{
      opId        = [string](Get-Prop $Op "opId" "")
      cardId      = [string](Get-Prop $Op "cardId" "")
      target      = "outlook"
      action      = "create"
      status      = "synced"
      externalId  = $eventKey
      processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
  } finally {
    Release-ComObject $appt
  }
}

function Invoke-OutlookUpdate {
  param($OutlookCtx, [object]$Op)
  if ($null -eq $OutlookCtx) {
    throw "Outlook Desktop no esta disponible (COM Outlook.Application)."
  }
  $appt = $null
  try {
    $appt = Resolve-OutlookAppointment -OutlookCtx $OutlookCtx -Op $Op -AllowLooseSubjectMatch $true
    if ($null -eq $appt) {
      throw "No se encontro el evento '$(Get-Prop $Op 'cardTitle' '')' en el calendario de Outlook Desktop."
    }
    $res = Apply-OutlookPayloadToAppointment -Appt $appt -Op $Op -IsCreate $false
    if ($res.protectedMeeting) {
      if ($res.dirty) {
        $appt.Save()
        Write-Log "Proteccion de reunion: solo se actualizaron categorias locales en '$(Get-Prop $Op 'cardTitle' '')' (sin tocar fecha/hora/asunto ni enviar avisos)." "INFO"
      } else {
        Write-Log "Proteccion de reunion: '$(Get-Prop $Op 'cardTitle' '')' tiene participantes; se omitio modificar fecha/hora/asunto en Outlook para evitar enviar avisos." "WARN"
      }
    } elseif ($res.dirty) {
      $appt.Save()
    }
    $eventKey = Get-OutlookAppointmentKey -Appt $appt
    return [ordered]@{
      opId        = [string](Get-Prop $Op "opId" "")
      cardId      = [string](Get-Prop $Op "cardId" "")
      target      = "outlook"
      action      = "update"
      status      = "synced"
      externalId  = $eventKey
      processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
  } finally {
    Release-ComObject $appt
  }
}

function Invoke-OutlookDelete {
  param($OutlookCtx, [object]$Op)
  if ($null -eq $OutlookCtx) {
    throw "Outlook Desktop no esta disponible (COM Outlook.Application)."
  }
  $appt = $null
  try {
    # En borrados NUNCA usar coincidencia laxa solo por asunto
    $appt = Resolve-OutlookAppointment -OutlookCtx $OutlookCtx -Op $Op -AllowLooseSubjectMatch $false
    if ($null -eq $appt) {
      Write-Log "Evento Outlook '$(Get-Prop $Op 'cardTitle' '')' ya no existia en calendario (marcado como borrado)." "WARN"
      return [ordered]@{
        opId        = [string](Get-Prop $Op "opId" "")
        cardId      = [string](Get-Prop $Op "cardId" "")
        target      = "outlook"
        action      = "delete"
        status      = "synced"
        externalId  = [string](Get-Prop $Op "externalId" "")
        processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
      }
    }
    $eventKey = Get-OutlookAppointmentKey -Appt $appt

    # Proteger serie maestra recurrente (RecurrenceState -eq 1) si una tarjeta sin |occ| fue convertida en serie en Outlook
    $recState = 0
    try { $recState = [int]$appt.RecurrenceState } catch {}
    if ($recState -eq 1) {
      Write-Log "PROTECCION DE SERIE: NO se borro '$(Get-Prop $Op 'cardTitle' '')' en Outlook porque es una serie recurrente maestra." "WARN"
      return [ordered]@{
        opId        = [string](Get-Prop $Op "opId" "")
        cardId      = [string](Get-Prop $Op "cardId" "")
        target      = "outlook"
        action      = "delete"
        status      = "synced"
        externalId  = $eventKey
        processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
      }
    }

    # BLOQUEO CRITICO DE SEGURIDAD: NUNCA borrar/cancelar una reunion con participantes desde NEXUS
    if (Test-OutlookIsMeetingWithAttendees -Appt $appt) {
      $recCount = 0
      try { $recCount = [int]$appt.Recipients.Count } catch {}
      $subjLog = ""
      try { $subjLog = [string]$appt.Subject } catch { $subjLog = [string](Get-Prop $Op "cardTitle" "") }
      Write-Log "PROTECCION DE REUNION: NO se borro ni cancelo '$subjLog' en Outlook porque tiene participantes ($recCount). Si realmente quieres cancelarla, hazlo directamente en Outlook." "WARN"
      return [ordered]@{
        opId        = [string](Get-Prop $Op "opId" "")
        cardId      = [string](Get-Prop $Op "cardId" "")
        target      = "outlook"
        action      = "delete"
        status      = "synced"
        externalId  = $eventKey
        processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
      }
    }

    $appt.Delete()
    return [ordered]@{
      opId        = [string](Get-Prop $Op "opId" "")
      cardId      = [string](Get-Prop $Op "cardId" "")
      target      = "outlook"
      action      = "delete"
      status      = "synced"
      externalId  = $eventKey
      processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
  } finally {
    Release-ComObject $appt
  }
}

function Ensure-OutlookAgendaColumnId {
  param([object]$Data)
  $groupsRaw = Get-Prop $Data "columnGroups" $null
  $groups = [System.Collections.Generic.List[object]]::new()
  if ($null -ne $groupsRaw) { foreach ($g in @($groupsRaw)) { $groups.Add($g) } }

  $colsRaw = Get-Prop $Data "columns" $null
  $cols = [System.Collections.Generic.List[object]]::new()
  if ($null -ne $colsRaw) { foreach ($c in @($colsRaw)) { $cols.Add($c) } }

  $eventosGroup = $groups | Where-Object { ([string](Get-Prop $_ "title" "")).Trim().Equals("Eventos", [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
  if ($null -eq $eventosGroup) {
    $gid = "cgrp_eventos"
    if ($groups | Where-Object { (Get-Prop $_ "id" "") -eq $gid }) {
      $gid = "cgrp_eventos_" + (Get-Date).ToString("yyyyMMddHHmmss")
    }
    $eventosGroup = [pscustomobject]@{ id = $gid; title = "Eventos" }
    $groups.Add($eventosGroup)
    Set-Prop -Obj $Data -Name "columnGroups" -Value $groups.ToArray()
  }
  $eventosGroupId = [string](Get-Prop $eventosGroup "id" "cgrp_eventos")

  $agendaCol = $cols | Where-Object {
    ([string](Get-Prop $_ "groupId" "")) -eq $eventosGroupId -and
    ([string](Get-Prop $_ "title" "")).Trim().Equals("Agenda", [System.StringComparison]::OrdinalIgnoreCase)
  } | Select-Object -First 1
  if ($null -eq $agendaCol) {
    $agendaCol = $cols | Where-Object {
      ([string](Get-Prop $_ "title" "")).Trim().Equals("Agenda", [System.StringComparison]::OrdinalIgnoreCase)
    } | Select-Object -First 1
  }
  if ($null -eq $agendaCol) {
    $cid = "col_agenda"
    if ($cols | Where-Object { (Get-Prop $_ "id" "") -eq $cid }) {
      $cid = "col_agenda_" + (Get-Date).ToString("yyyyMMddHHmmss")
    }
    $agendaCol = [pscustomobject]@{
      id       = $cid
      title    = "Agenda"
      order    = $cols.Count
      wipLimit = $null
      groupId  = $eventosGroupId
    }
    $cols.Add($agendaCol)
    Set-Prop -Obj $Data -Name "columns" -Value $cols.ToArray()
  }
  return [string](Get-Prop $agendaCol "id" "col_agenda")
}

function Sync-OutlookInboundToJson {
  param(
    $OutlookCtx,
    [object]$Data,
    [int]$PastDays = 7,
    [int]$FutureDays = 90,
    [System.Collections.Generic.HashSet[string]]$PendingOutlookCardIds
  )

  $deleteAcks = [System.Collections.Generic.List[object]]::new()
  $stats = @{ changed = $false; added = 0; updated = 0; linked = 0; deleted = 0; deleteAcks = $deleteAcks; queryOk = $false; truncated = $false }
  if ($null -eq $OutlookCtx -or $null -eq $Data) { return $stats }

  $now = Get-Date
  $winStart = $now.Date.AddDays(-[Math]::Abs($PastDays))
  $winEnd = $now.Date.AddDays([Math]::Abs($FutureDays) + 1)
  $winStartStr = $winStart.ToString("yyyy-MM-dd")
  $winEndStr = $now.Date.AddDays([Math]::Abs($FutureDays)).ToString("yyyy-MM-dd")
  $queryOk = $false
  $queryTruncated = $false
  $recIncomplete = $false
  $appts = @(Get-OutlookWindowAppointments -CalendarFolder $OutlookCtx.calendar -WindowStart $winStart -WindowEnd $winEnd -MaxItems 2000 -QueryOk ([ref]$queryOk) -Truncated ([ref]$queryTruncated) -RecurrenceIncomplete ([ref]$recIncomplete))
  $stats.queryOk = $queryOk
  $stats.truncated = $queryTruncated
  if (-not $queryOk) { return $stats }
  if ($queryTruncated) {
    Write-Log "Aviso: ventana de calendario Outlook supera 2000 eventos; se omitio deteccion de borrados en este ciclo para evitar falsos positivos." "WARN"
  }
  if ($recIncomplete) {
    Write-Log "Aviso: Outlook devolvio series recurrentes sin expandir; se omitio deteccion de borrados en este ciclo para evitar falsos positivos." "WARN"
    $queryTruncated = $true
  }

  $cardsList = [System.Collections.Generic.List[object]]::new()
  $rawCards = Get-Prop $Data "cards" $null
  if ($null -ne $rawCards) { foreach ($c in @($rawCards)) { $cardsList.Add($c) } }

  $archivedList = @()
  $rawArchived = Get-Prop $Data "archivedCards" $null
  if ($null -ne $rawArchived) { $archivedList = @($rawArchived) }

  # Construir conjunto de IDs borrados (tombstones)
  $deletedSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
  $rawDeletedIds = Get-Prop $Data "syncDeletedIds" $null
  if ($null -ne $rawDeletedIds) {
    foreach ($did in @($rawDeletedIds)) {
      if ($did) { [void]$deletedSet.Add([string]$did) }
    }
  }
  $rawDeleted = Get-Prop $Data "syncDeleted" $null
  if ($null -ne $rawDeleted) {
    foreach ($d in @($rawDeleted)) {
      foreach ($k in @("cardId", "outlookEventId")) {
        $v = [string](Get-Prop $d $k "")
        if ($v) { [void]$deletedSet.Add($v) }
      }
    }
  }

  $seenCardIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
  $seenEventKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
  $agendaColId = $null
  $nowIso = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

  try {
    foreach ($appt in @($appts)) {
      $eventKey = Get-OutlookAppointmentKey -Appt $appt
      if (-not $eventKey) { continue }
      $isRec = $false
      try { $isRec = [bool]$appt.IsRecurring } catch {}
      $entryIdOnly = ""
      try { $entryIdOnly = [string]$appt.EntryID } catch {}
      $shortId = "out_" + (Get-ShortStableHash -Text $eventKey)
      $propCardId = Get-OutlookUserProp -Appt $appt -PropName "NexusCardId"

      # 1. Respetar tombstones de tarjetas borradas en NEXUS
      if ($deletedSet.Contains($eventKey) -or (-not $isRec -and $entryIdOnly -and $deletedSet.Contains($entryIdOnly)) -or
          $deletedSet.Contains("out_$eventKey") -or $deletedSet.Contains($shortId) -or
          (-not $isRec -and $propCardId -and $deletedSet.Contains($propCardId))) {
        continue
      }

      $subj = ""
      try { $subj = ([string]$appt.Subject).Trim() } catch {}
      if (-not $subj) { $subj = "(Sin asunto)" }

      $isAllDay = $false
      try { $isAllDay = [bool]$appt.AllDayEvent } catch {}
      $isMeetingAppt = Test-OutlookIsMeetingWithAttendees -Appt $appt
      $startDt = [DateTime]$appt.Start
      $endDt = [DateTime]$appt.End
      $dateRange = Get-OutlookAppointmentDateRange -StartDt $startDt -EndDt $endDt -IsAllDay $isAllDay
      $startDate = [string]$dateRange.startDate
      $dueDate = [string]$dateRange.dueDate
      $dueTime = [string]$dateRange.dueTime
      $dueEndTime = [string]$dateRange.dueEndTime
      $recMeta = Get-OutlookRecurrenceMeta -Appt $appt -EventKey $eventKey -StartDt $startDt
      $rawCats = ""
      try { $rawCats = [string]$appt.Categories } catch {}
      $catTags = @(Get-OutlookCategoriesArray -RawCategories $rawCats)

      # 2. Comprobar si ya esta en archivedCards (no resucitar archivadas)
      $inArchive = $false
      foreach ($ac in $archivedList) {
        $acId = [string](Get-Prop $ac "id" "")
        $acEv = [string](Get-Prop $ac "outlookEventId" "")
        $acSync = Get-Prop $ac "sync" $null
        $acSyncOut = Get-Prop $acSync "outlook" $null
        $acSyncEv = [string](Get-Prop $acSyncOut "eventId" "")
        if ($acEv -eq $eventKey -or $acSyncEv -eq $eventKey -or $acId -eq $shortId -or (-not $isRec -and $propCardId -and $acId -eq $propCardId)) {
          $inArchive = $true
          break
        }
      }
      if ($inArchive) { continue }

      # 3. Buscar tarjeta existente en cards (por eventKey, NexusCardId en no recurrentes, o titulo+fecha para migrar legacy Graph AAMk...)
      $matchedCard = $null
      $matchedByLegacy = $false

      foreach ($c in $cardsList) {
        $cId = [string](Get-Prop $c "id" "")
        if ($cId -and $seenCardIds.Contains($cId)) { continue }
        $cEv = [string](Get-Prop $c "outlookEventId" "")
        $cSync = Get-Prop $c "sync" $null
        $cSyncOut = Get-Prop $cSync "outlook" $null
        $cSyncEv = [string](Get-Prop $cSyncOut "eventId" "")
        if ($cEv -eq $eventKey -or $cSyncEv -eq $eventKey -or $cId -eq $shortId -or (-not $isRec -and $propCardId -and $cId -eq $propCardId)) {
          $matchedCard = $c
          break
        }
      }

      if ($null -eq $matchedCard) {
        foreach ($c in $cardsList) {
          $cId = [string](Get-Prop $c "id" "")
          if ($cId -and $seenCardIds.Contains($cId)) { continue }
          $cEv = [string](Get-Prop $c "outlookEventId" "")
          $cTags = @(Get-Prop $c "tags" @())
          $hasOutTag = $false
          foreach ($tg in $cTags) {
            if (([string]$tg).Equals("outlook", [System.StringComparison]::OrdinalIgnoreCase)) { $hasOutTag = $true; break }
          }
          $isOutlookCard = $hasOutTag -or $cId.StartsWith("out_") -or [bool]$cEv
          if (-not $isOutlookCard) { continue }
          $cTitle = ([string](Get-Prop $c "title" "")).Trim()
          $cDate = [string](Get-Prop $c "dueDate" "")
          $cTime = [string](Get-Prop $c "dueTime" "")
          if ($cTitle.Equals($subj, [System.StringComparison]::OrdinalIgnoreCase) -and $cDate -eq $dueDate -and $cTime -eq $dueTime) {
            $matchedCard = $c
            $matchedByLegacy = $true
            break
          }
        }
      }

      if ($null -ne $matchedCard) {
        $mId = [string](Get-Prop $matchedCard "id" "")
        if ($mId) { [void]$seenCardIds.Add($mId) }
        if ($eventKey) { [void]$seenEventKeys.Add($eventKey) }
        # Si NEXUS tiene una operacion saliente pendiente sobre esta tarjeta, NO pisarla
        if ($null -ne $PendingOutlookCardIds -and $PendingOutlookCardIds.Contains($mId)) {
          continue
        }

        $cardChanged = $false
        $contentChanged = $false
        $changedFields = [System.Collections.Generic.List[string]]::new()
        $curEv = [string](Get-Prop $matchedCard "outlookEventId" "")
        $cSyncObj = Ensure-Prop -Obj $matchedCard -Name "sync" -DefaultValue ([pscustomobject]@{})
        $cOutObj = Ensure-Prop -Obj $cSyncObj -Name "outlook" -DefaultValue ([pscustomobject]@{ enabled = $true; eventId = $eventKey; status = "synced"; lastSyncedAt = $nowIso; lastError = "" })

        if ($curEv -ne $eventKey) {
          Set-Prop -Obj $matchedCard -Name "outlookEventId" -Value $eventKey
          Set-Prop -Obj $cOutObj -Name "enabled" -Value $true
          Set-Prop -Obj $cOutObj -Name "eventId" -Value $eventKey
          Set-Prop -Obj $cOutObj -Name "status" -Value "synced"
          Set-Prop -Obj $cOutObj -Name "lastSyncedAt" -Value $nowIso
          $cardChanged = $true
          if ($matchedByLegacy) { $stats.linked++ } else { $changedFields.Add("eventId") }
        }

        if (([string](Get-Prop $matchedCard "title" "")) -ne $subj) {
          Set-Prop -Obj $matchedCard -Name "title" -Value $subj
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("titulo")
        }
        if (([string](Get-Prop $matchedCard "startDate" "")) -ne $startDate) {
          Set-Prop -Obj $matchedCard -Name "startDate" -Value $startDate
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("fecha inicio")
        }
        if (([string](Get-Prop $matchedCard "dueDate" "")) -ne $dueDate) {
          Set-Prop -Obj $matchedCard -Name "dueDate" -Value $dueDate
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("fecha")
        }
        if (([string](Get-Prop $matchedCard "dueTime" "")) -ne $dueTime) {
          Set-Prop -Obj $matchedCard -Name "dueTime" -Value $dueTime
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("inicio")
        }
        if (([string](Get-Prop $matchedCard "dueEndTime" "")) -ne $dueEndTime) {
          Set-Prop -Obj $matchedCard -Name "dueEndTime" -Value $dueEndTime
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("fin")
        }
        $curAllDayProp = Get-Prop $matchedCard "allDay" $null
        if ($null -eq $curAllDayProp -or [bool]$curAllDayProp -ne $isAllDay) {
          Set-Prop -Obj $matchedCard -Name "allDay" -Value $isAllDay
          $cardChanged = $true
        }
        if ($null -ne $recMeta) {
          $curRec = Get-Prop $matchedCard "recurrence" $null
          $curRecSig = if ($null -ne $curRec) {
            "$([string](Get-Prop $curRec 'seriesMasterId' ''))|$([bool](Get-Prop $curRec 'isException' $false))|$([string](Get-Prop $curRec 'originalDate' ''))|$([string](Get-Prop $curRec 'summary' ''))"
          } else { "" }
          $newRecSig = "$($recMeta.seriesMasterId)|$($recMeta.isException)|$($recMeta.originalDate)|$($recMeta.summary)"
          if ($curRecSig -ne $newRecSig) {
            Set-Prop -Obj $matchedCard -Name "recurrence" -Value $recMeta
            $cardChanged = $true
          }
        }

        # Sincronizar etiquetas (conservar "outlook" y actualizar categorias de Outlook)
        $expectedTags = [System.Collections.Generic.List[string]]::new()
        $expectedTags.Add("outlook")
        foreach ($ct in @($catTags)) {
          if ($ct) { $expectedTags.Add([string]$ct) }
        }
        $rawExistingTags = Get-Prop $matchedCard "tags" $null
        $existingTags = @()
        if ($null -ne $rawExistingTags) {
          $existingTags = @($rawExistingTags | Where-Object { $null -ne $_ -and ([string]$_).Trim() } | ForEach-Object { ([string]$_).Trim() })
        }
        $existingSig = (($existingTags | Sort-Object) -join "|").ToLowerInvariant()
        $expectedSig = (($expectedTags.ToArray() | Sort-Object) -join "|").ToLowerInvariant()
        if ($existingSig -ne $expectedSig) {
          Set-Prop -Obj $matchedCard -Name "tags" -Value $expectedTags.ToArray()
          $cardChanged = $true
          $contentChanged = $true
          $changedFields.Add("etiquetas")
        }

        $curIsMeeting = Get-Prop $cOutObj "isMeeting" $null
        if ($null -eq $curIsMeeting -or [bool]$curIsMeeting -ne $isMeetingAppt) {
          Set-Prop -Obj $cOutObj -Name "isMeeting" -Value $isMeetingAppt
          $stats.changed = $true
        }

        if ($cardChanged) {
          Set-Prop -Obj $matchedCard -Name "updatedAt" -Value $nowIso
          if ($contentChanged) {
            Set-Prop -Obj $cOutObj -Name "lastInboundAt" -Value $nowIso
            Set-Prop -Obj $cOutObj -Name "lastSyncedAt" -Value $nowIso
          }
          $stats.changed = $true
          if (-not $matchedByLegacy -or $contentChanged) {
            $stats.updated++
            $fieldsTxt = if ($changedFields.Count -gt 0) { $changedFields.ToArray() -join ", " } else { "vinculo" }
            Write-Log "Outlook -> NEXUS (actualizado): '$subj' ($dueDate $(if ($dueTime) { "$dueTime-$dueEndTime" } else { 'Todo el dia' }) | $fieldsTxt)" "OK"
          }
        }
      } else {
        # 4. Evento nuevo en Outlook -> crear tarjeta en Eventos > Agenda
        if (-not $agendaColId) {
          $agendaColId = Ensure-OutlookAgendaColumnId -Data $Data
        }
        $newTags = [System.Collections.Generic.List[string]]::new()
        $newTags.Add("outlook")
        foreach ($ct in $catTags) { $newTags.Add($ct) }

        $newCard = [ordered]@{
          id             = $shortId
          columnId       = $agendaColId
          title          = $subj
          priority       = "medium"
          startDate      = $startDate
          dueDate        = $dueDate
          dueWeek        = ""
          dueTime        = $dueTime
          dueEndTime     = $dueEndTime
          allDay         = $isAllDay
          tags           = $newTags.ToArray()
          outlookEventId = $eventKey
          onenote        = [ordered]@{
            desktopUri = ""
            webUrl     = ""
            pageId     = ""
            targetType = "page"
          }
          sync           = [ordered]@{
            outlook = [ordered]@{
              enabled       = $true
              eventId       = $eventKey
              status        = "synced"
              source        = "outlook_desktop_bridge"
              isMeeting     = $isMeetingAppt
              lastSyncedAt  = $nowIso
              lastInboundAt = $nowIso
              lastError     = ""
            }
            onenote = [ordered]@{
              enabled = $false
              status  = "idle"
              pageId  = ""
            }
          }
          createdAt      = $nowIso
          updatedAt      = $nowIso
        }
        if ($null -ne $recMeta) {
          $newCard["recurrence"] = $recMeta
        }
        $cardsList.Add($newCard)
        [void]$seenCardIds.Add($shortId)
        if ($eventKey) { [void]$seenEventKeys.Add($eventKey) }
        $stats.changed = $true
        $stats.added++
        Write-Log "Outlook -> NEXUS (nuevo): '$subj' ($dueDate $(if ($dueTime) { $dueTime } else { 'Todo el dia' }))" "OK"
      }
    }
  } finally {
    foreach ($a in @($appts)) {
      Release-ComObject $a
    }
  }

  # 5. Detectar eventos borrados (o movidos fuera de ventana) en Outlook Desktop
  if ($queryOk -and -not $queryTruncated) {
    $deletedFolderId = Get-OutlookDeletedFolderEntryId -OutlookCtx $OutlookCtx
    $keptCards = [System.Collections.Generic.List[object]]::new()

    foreach ($c in $cardsList) {
      $cId = [string](Get-Prop $c "id" "")
      if ($cId -and $seenCardIds.Contains($cId)) {
        $keptCards.Add($c)
        continue
      }
      if ($cId -and $null -ne $PendingOutlookCardIds -and $PendingOutlookCardIds.Contains($cId)) {
        $keptCards.Add($c)
        continue
      }

      $cEv = [string](Get-Prop $c "outlookEventId" "")
      $cSyncObj = Get-Prop $c "sync" $null
      $cSyncOut = Get-Prop $cSyncObj "outlook" $null
      $cSyncEv = [string](Get-Prop $cSyncOut "eventId" "")
      $effEv = if ($cEv) { $cEv } else { $cSyncEv }
      $outEnabled = Get-Prop $cSyncOut "enabled" $true
      $outStatus = [string](Get-Prop $cSyncOut "status" "")
      $outSource = [string](Get-Prop $cSyncOut "source" "")

      # Deduplicar: si otra tarjeta ya reclamo exactamente este mismo eventKey en este ciclo,
      # eliminar el duplicado siempre que NO tenga nota de OneNote ni vinculo BD 2027.
      if ($effEv -and $seenEventKeys.Contains($effEv)) {
        $dupOn = Get-Prop $c "onenote" $null
        $dupHasOn = ($null -ne $dupOn) -and (
          ([string](Get-Prop $dupOn "pageId" "")) -ne "" -or
          ([string](Get-Prop $dupOn "desktopUri" "")) -ne "" -or
          ([string](Get-Prop $dupOn "webUrl" "")) -ne ""
        )
        $dupHasBd27 = (([string](Get-Prop $c "bd27SubId" "")) -ne "") -or (([string](Get-Prop $c "bd27TaskId" "")) -ne "")
        if (-not $dupHasOn -and -not $dupHasBd27) {
          $stats.changed = $true
          $stats.deleted++
          Write-Log "Outlook -> NEXUS (duplicado eliminado): '$(Get-Prop $c 'title' $cId)' ($cId)" "INFO"
          continue
        }
      }

      $isSyncedOutlookCard = ($effEv -ne "") -and ($outEnabled -ne $false) -and (
        $outStatus -eq "synced" -or $cId.StartsWith("out_") -or $outSource -eq "outlook_desktop_bridge"
      )
      if (-not $isSyncedOutlookCard) {
        $keptCards.Add($c)
        continue
      }

      $cStart = [string](Get-Prop $c "startDate" "")
      $cDate = [string](Get-Prop $c "dueDate" "")
      if (-not $cStart) { $cStart = $cDate }
      if (-not $cDate) { $cDate = $cStart }
      $inWindow = ($cStart -match '^\d{4}-\d{2}-\d{2}$') -and ($cDate -match '^\d{4}-\d{2}-\d{2}$') -and ($cStart -le $winEndStr) -and ($cDate -ge $winStartStr)
      if (-not $inWindow) {
        $keptCards.Add($c)
        continue
      }

      # Comprobar si sigue activo en Outlook (p. ej. movido fuera de la ventana -7..+90 dias)
      $stillActive = Test-OutlookEventStillActive -OutlookCtx $OutlookCtx -EventKey $effEv -DeletedFolderEntryId $deletedFolderId
      try {
        $isLegacyEv = $false
        if ($null -ne $stillActive -and $stillActive.ContainsKey("isLegacy")) {
          $isLegacyEv = [bool]$stillActive.isLegacy
        }
        $isUnknownEv = ($null -ne $stillActive -and $stillActive.ContainsKey("unknown") -and [bool]$stillActive.unknown)
        if ($isUnknownEv) {
          Write-Log "Outlook: no se pudo confirmar el estado de '$cId'; se conserva la tarjeta." "WARN"
          $keptCards.Add($c)
          continue
        }
        if ($isLegacyEv -or $effEv.StartsWith("AAMk") -or $effEv.StartsWith("AQMk")) {
          # Nunca eliminar automaticamente tarjetas con IDs legacy de Microsoft Graph sin EntryID MAPI
          $keptCards.Add($c)
          continue
        }

        if ($stillActive.exists -and $null -ne $stillActive.item) {
          $movedAppt = $stillActive.item
          try {
            $mSubj = ([string]$movedAppt.Subject).Trim()
            if (-not $mSubj) { $mSubj = [string](Get-Prop $c "title" "(Sin asunto)") }
            $mAllDay = [bool]$movedAppt.AllDayEvent
            $mStart = [DateTime]$movedAppt.Start
            $mEnd = [DateTime]$movedAppt.End
            $mRange = Get-OutlookAppointmentDateRange -StartDt $mStart -EndDt $mEnd -IsAllDay $mAllDay
            $mStartDate = [string]$mRange.startDate
            $mDate = [string]$mRange.dueDate
            $mTime = [string]$mRange.dueTime
            $mEndTime = [string]$mRange.dueEndTime
            if (([string](Get-Prop $c "title" "")) -ne $mSubj -or ([string](Get-Prop $c "startDate" "")) -ne $mStartDate -or
                ([string](Get-Prop $c "dueDate" "")) -ne $mDate -or ([string](Get-Prop $c "dueTime" "")) -ne $mTime -or
                ([string](Get-Prop $c "dueEndTime" "")) -ne $mEndTime) {
              Set-Prop -Obj $c -Name "title" -Value $mSubj
              Set-Prop -Obj $c -Name "startDate" -Value $mStartDate
              Set-Prop -Obj $c -Name "dueDate" -Value $mDate
              Set-Prop -Obj $c -Name "dueTime" -Value $mTime
              Set-Prop -Obj $c -Name "dueEndTime" -Value $mEndTime
              Set-Prop -Obj $c -Name "allDay" -Value $mAllDay
              Set-Prop -Obj $c -Name "updatedAt" -Value $nowIso
              $mSyncObj = Ensure-Prop -Obj $c -Name "sync" -DefaultValue ([pscustomobject]@{})
              $mOutObj = Ensure-Prop -Obj $mSyncObj -Name "outlook" -DefaultValue ([pscustomobject]@{ enabled = $true; eventId = $effEv; status = "synced"; lastSyncedAt = $nowIso; lastError = "" })
              Set-Prop -Obj $mOutObj -Name "lastInboundAt" -Value $nowIso
              Set-Prop -Obj $mOutObj -Name "lastSyncedAt" -Value $nowIso
              $stats.changed = $true
              $stats.updated++
              Write-Log "Outlook -> NEXUS (movido fuera de ventana): '$mSubj' ($cDate -> $mDate)" "OK"
            }
          } catch {}
          $keptCards.Add($c)
          continue
        }
      } finally {
        if ($null -ne $stillActive -and $null -ne $stillActive.item) {
          Release-ComObject $stillActive.item
        }
      }

      # Eliminado o cancelado en Outlook: si la tarjeta tiene pagina OneNote o vinculo BD 2027,
      # solo desvincular Outlook para no dejar notas huerfanas; si no, eliminar tarjeta.
      $cTitle = [string](Get-Prop $c "title" $cId)
      $cOn = Get-Prop $c "onenote" $null
      $hasOneNoteLink = ($null -ne $cOn) -and (
        ([string](Get-Prop $cOn "pageId" "")).Trim() -ne "" -or
        ([string](Get-Prop $cOn "desktopUri" "")).Trim() -ne "" -or
        ([string](Get-Prop $cOn "webUrl" "")).Trim() -ne ""
      )
      $hasBd27Link = (([string](Get-Prop $c "bd27TaskId" "")).Trim() -ne "") -or (([string](Get-Prop $c "bd27SubId" "")).Trim() -ne "")
      $shouldDetachOnly = ($hasOneNoteLink -or $hasBd27Link)

      if ($shouldDetachOnly) {
        Set-Prop -Obj $c -Name "outlookEventId" -Value ""
        $dTags = @(Get-Prop $c "tags" @() | Where-Object { $_ -and ([string]$_).Trim().ToLowerInvariant() -ne "outlook" })
        Set-Prop -Obj $c -Name "tags" -Value $dTags
        $dSyncObj = Ensure-Prop -Obj $c -Name "sync" -DefaultValue ([pscustomobject]@{})
        $dOutObj = Ensure-Prop -Obj $dSyncObj -Name "outlook" -DefaultValue ([pscustomobject]@{})
        Set-Prop -Obj $dOutObj -Name "enabled" -Value $false
        Set-Prop -Obj $dOutObj -Name "eventId" -Value ""
        Set-Prop -Obj $dOutObj -Name "isMeeting" -Value $false
        Set-Prop -Obj $dOutObj -Name "status" -Value "idle"
        Set-Prop -Obj $dOutObj -Name "lastError" -Value ""
        Set-Prop -Obj $dOutObj -Name "lastInboundAt" -Value $nowIso
        Set-Prop -Obj $c -Name "updatedAt" -Value $nowIso
        $keptCards.Add($c)
      }

      $deleteAcks.Add([ordered]@{
        opId        = "in_out_del_" + (Get-ShortStableHash -Text "$cId|$effEv|$nowIso")
        cardId      = $cId
        cardTitle   = $cTitle
        target      = "outlook"
        action      = "inbound_delete"
        status      = "synced"
        externalId  = $effEv
        detached    = $shouldDetachOnly
        processedAt = $nowIso
      })
      $stats.deleted++
      $stats.changed = $true
      if ($shouldDetachOnly) {
        Write-Log "Outlook -> NEXUS (desvinculado, se conserva nota/BD27): '$cTitle' ($cDate)" "OK"
      } else {
        Write-Log "Outlook -> NEXUS (eliminado): '$cTitle' ($cDate)" "OK"
      }
    }

    # Salvaguarda: si se van a borrar demasiadas tarjetas de golpe es casi seguro un fallo de lectura, no un borrado real
    if ($deleteAcks.Count -gt 3 -and $deleteAcks.Count -gt ([math]::Ceiling($cardsList.Count * 0.5))) {
      Write-Log "Outlook: $($deleteAcks.Count) borrados detectados de golpe; se omiten por seguridad (posible lectura incompleta)." "WARN"
      $stats.deleted -= $deleteAcks.Count
      $deleteAcks.Clear()
    } else {
      $cardsList = $keptCards
    }
  }

  if ($stats.changed) {
    Set-Prop -Obj $Data -Name "cards" -Value $cardsList.ToArray()
  }
  return $stats
}

function Check-OneDriveConflictCopies {
  param([string]$ResolvedJsonPath)
  try {
    $dir = Split-Path -Parent $ResolvedJsonPath
    $base = [System.IO.Path]::GetFileNameWithoutExtension($ResolvedJsonPath)
    $ext = [System.IO.Path]::GetExtension($ResolvedJsonPath)
    $conflicts = @(Get-ChildItem -LiteralPath $dir -Filter "$base-*$ext" -ErrorAction SilentlyContinue)
    if ($conflicts.Count -gt 0) {
      $names = ($conflicts | ForEach-Object { $_.Name }) -join ", "
      Write-Log "Aviso OneDrive: se detecto copia de conflicto ($names). Si ya desactivaste Power Automate, borra esa copia duplicada." "WARN"
    }
  } catch {}
}

function Merge-OneNoteSectionsPreservingManual {
  param([array]$ExportedSections, $ExistingSectionsRaw)
  $merged = [System.Collections.Generic.List[object]]::new()
  $seenKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
  foreach ($s in @($ExportedSections)) {
    if ($null -eq $s) { continue }
    $sid = [string](Get-Prop $s "id" "")
    $sname = [string](Get-Prop $s "name" "")
    $key = if ($sid) { $sid } else { $sname }
    if ($key) { [void]$seenKeys.Add($key) }
    $merged.Add($s)
  }
  if ($null -ne $ExistingSectionsRaw) {
    foreach ($es in @($ExistingSectionsRaw)) {
      if ($null -eq $es) { continue }
      $isManual = [bool](Get-Prop $es "manual" $false)
      if (-not $isManual) { continue }
      $eid = [string](Get-Prop $es "id" "")
      $ename = [string](Get-Prop $es "name" "")
      $ekey = if ($eid) { $eid } else { $ename }
      if (-not $ekey -or -not $seenKeys.Contains($ekey)) {
        if ($ekey) { [void]$seenKeys.Add($ekey) }
        $merged.Add($es)
      }
    }
  }
  return $merged.ToArray()
}

# ==================== CICLO UNIFICADO (ONENOTE + OUTLOOK) ====================

function Sync-Cycle {
  param(
    [string]$ResolvedJsonPath,
    $OneNote,
    $OutlookCtx,
    [bool]$OutlookEnabled = $true,
    [ref]$LastTreeExportAt,
    [ref]$LastRefreshToken,
    [ref]$LastTreeHash,
    [ref]$LastOutlookImportAt,
    [ref]$LastOutlookRefreshToken,
    [ref]$LastTodoPollAt,
    [int]$TreeIntervalSec,
    [int]$OutlookImportIntervalSec = 60,
    [int]$TodoPollIntervalSec = 20,
    [int]$OutlookPastDays = 7,
    [int]$OutlookFutureDays = 90,
    [bool]$ForceTree = $false,
    [bool]$ForceOutlookImport = $false
  )

  $initialWriteUtc = [DateTime]::MinValue
  try {
    $fi0 = Get-Item -LiteralPath $ResolvedJsonPath -ErrorAction SilentlyContinue
    if ($null -ne $fi0) { $initialWriteUtc = $fi0.LastWriteTimeUtc }
  } catch {}
  $initialSha = Get-FileSha256 -Path $ResolvedJsonPath

  $data = Read-NexusJson -Path $ResolvedJsonPath
  if (-not $data) { return }

  $syncConfig = Ensure-Prop -Obj $data -Name "syncConfig" -DefaultValue ([pscustomobject]@{})
  $onCfg = Ensure-Prop -Obj $syncConfig -Name "onenote" -DefaultValue ([pscustomobject]@{})
  $outCfg = Ensure-Prop -Obj $syncConfig -Name "outlook" -DefaultValue ([pscustomobject]@{})
  $rawOutbox = Get-Prop $data "syncOutbox" $null
  $outbox = @()
  if ($null -ne $rawOutbox) { $outbox = @($rawOutbox) }

  $pendingOneNote = @($outbox | Where-Object { (Get-Prop $_ "target" "") -eq "onenote" -and (Get-Prop $_ "status" "") -eq "pending" })
  $pendingOutlook = @($outbox | Where-Object { (Get-Prop $_ "target" "") -eq "outlook" -and (Get-Prop $_ "status" "") -eq "pending" })

  $reqToken = [string](Get-Prop $onCfg "treeRefreshRequestedAt" "")
  $refreshRequested = ($reqToken -and $reqToken -ne $LastRefreshToken.Value)
  $existingTree = Get-Prop $onCfg "tree" $null
  $existingNbs = Get-Prop $existingTree "notebooks" $null
  $treeMissing = ($null -eq $existingTree) -or ($null -eq $existingNbs) -or (@($existingNbs).Count -eq 0)
  $treeDue = ($null -ne $OneNote) -and ($ForceTree -or $treeMissing -or $refreshRequested -or (((Get-Date) - $LastTreeExportAt.Value).TotalSeconds -ge $TreeIntervalSec))

  $outReqToken = [string](Get-Prop $outCfg "inboundRefreshRequestedAt" "")
  $outlookRefreshRequested = ($outReqToken -and $outReqToken -ne $LastOutlookRefreshToken.Value)
  $canRunOutlook = $OutlookEnabled -and ($null -ne $OutlookCtx)
  $outlookOpsToRun = @(if ($canRunOutlook) { $pendingOutlook })
  $outlookImportDue = $canRunOutlook -and ($ForceOutlookImport -or $outlookRefreshRequested -or (((Get-Date) - $LastOutlookImportAt.Value).TotalSeconds -ge $OutlookImportIntervalSec))
  $todoPollDue = ($null -ne $OneNote) -and ($TodoPollIntervalSec -gt 0) -and ($null -ne $LastTodoPollAt) -and (((Get-Date) - $LastTodoPollAt.Value).TotalSeconds -ge $TodoPollIntervalSec)

  if (@($pendingOneNote).Count -eq 0 -and @($outlookOpsToRun).Count -eq 0 -and -not $treeDue -and -not $outlookImportDue -and -not $todoPollDue) {
    return
  }

  # Si Outlook COM esta desactivado y hay ops de Outlook esperando a Power Automate, cedemos el archivo si no hay trabajo local
  if (-not $canRunOutlook -and @($pendingOneNote).Count -eq 0 -and -not $refreshRequested -and -not $treeMissing -and @($pendingOutlook).Count -gt 0) {
    return
  }

  $acks = [System.Collections.Generic.List[object]]::new()
  $processedIds = [System.Collections.Generic.HashSet[string]]::new()
  $processedSnapshots = @{}
  $didProcessOneNote = $false
  $didProcessOutlook = $false
  $didUpdateTree = $false
  $exported = $null
  $mergedSectionsForWrite = $null
  $shouldWriteJson = $false
  $deferredError = $null

  # 1. Procesar operaciones salientes de OneNote Desktop
  if ($null -ne $OneNote -and (@($pendingOneNote).Count -gt 0 -or $treeDue)) {
    $exported = Export-OneNoteTree -OneNote $OneNote
    $flatSections = @($exported.sections)
    $flatPages = @($exported.pages)

    foreach ($op in $pendingOneNote) {
      $opAction = [string](Get-Prop $op "action" "")
      $opTitle = [string](Get-Prop $op "cardTitle" "")
      $opIdStr = [string](Get-Prop $op "opId" "")
      $opUpdatedAt = [string](Get-Prop $op "updatedAt" "")
      try {
        Write-Log "Procesando onenote:$opAction -> '$opTitle'..."
        $ack = switch ($opAction) {
          "create" { Invoke-OneNoteCreate -OneNote $OneNote -Op $op -FlatSections $flatSections }
          "update" { Invoke-OneNoteUpdate -OneNote $OneNote -Op $op -FlatPages $flatPages }
          "delete" { Invoke-OneNoteDelete -OneNote $OneNote -Op $op -FlatPages $flatPages }
          default  { throw "Accion OneNote no soportada: $opAction" }
        }
        $acks.Add($ack)
        [void]$processedIds.Add($opIdStr)
        $processedSnapshots[$opIdStr] = $opUpdatedAt
        $didProcessOneNote = $true
        $shouldWriteJson = $true
        Write-Log "OK onenote:$opAction -> '$opTitle'" "OK"
      } catch {
        if (Test-TransientRpcError $_) {
          if ($shouldWriteJson) {
            $deferredError = $_
            Write-Log "Desconexion COM transitoria durante OneNote; guardando ACKs ya ejecutados antes de reconectar." "WARN"
            break
          }
          throw
        }
        $errLine = if ($_.InvocationInfo) { $_.InvocationInfo.ScriptLineNumber } else { "?" }
        $errMsg = $_.Exception.Message
        Write-Log "Error en onenote:$opAction ('$opTitle', linea $errLine): $errMsg" "ERROR"
        $acks.Add([ordered]@{
          opId        = $opIdStr
          cardId      = [string](Get-Prop $op "cardId" "")
          target      = "onenote"
          action      = $opAction
          status      = "error"
          error       = $errMsg
          processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        })
        [void]$processedIds.Add($opIdStr)
        $processedSnapshots[$opIdStr] = $opUpdatedAt
        $didProcessOneNote = $true
        $shouldWriteJson = $true
      }
    }

    if ($null -eq $deferredError) {
      if ($didProcessOneNote) {
        try {
          $exported = Export-OneNoteTree -OneNote $OneNote
        } catch {
          Write-Log "Aviso re-exportando arbol OneNote tras operaciones: $($_.Exception.Message)" "WARN"
        }
      }

      if ($null -ne $exported) {
        $newTreeSig = Get-OneNoteTreeSignature -TreeObj $exported.tree
        $existingTreeSig = if (-not $treeMissing) {
          if ($LastTreeHash.Value) { $LastTreeHash.Value } else { Get-OneNoteTreeSignature -TreeObj $existingTree }
        } else { "" }

        if ($didProcessOneNote -or $treeMissing -or $refreshRequested -or $newTreeSig -ne $existingTreeSig) {
          $existingSecsRaw = Get-Prop $onCfg "sections" $null
          $mergedSectionsForWrite = Merge-OneNoteSectionsPreservingManual -ExportedSections @($exported.sections) -ExistingSectionsRaw $existingSecsRaw
          Set-Prop -Obj $onCfg -Name "tree" -Value $exported.tree
          Set-Prop -Obj $onCfg -Name "sections" -Value $mergedSectionsForWrite
          $didUpdateTree = $true
          $shouldWriteJson = $true
          $LastTreeHash.Value = $newTreeSig
        } else {
          $LastTreeHash.Value = $newTreeSig
          if ($ForceTree) {
            Write-Log "Arbol de OneNote sin cambios respecto al JSON." "INFO"
          }
        }
        $LastTreeExportAt.Value = Get-Date
        if ($reqToken) { $LastRefreshToken.Value = $reqToken }
      }
    }
  }

  # 1b. OneNote -> NEXUS: casillas To Do de subtareas BD 2027 (solo tarjetas sin cambios NEXUS pendientes)
  if ($null -eq $deferredError -and $todoPollDue) {
    try {
      $todoSkipIds = [System.Collections.Generic.HashSet[string]]::new()
      foreach ($pOp in $pendingOneNote) {
        $pCid = [string](Get-Prop $pOp "cardId" "")
        if ($pCid) { [void]$todoSkipIds.Add($pCid) }
      }
      $todoFlat = $null
      if ($null -ne $exported) { $todoFlat = @($exported.pages) }
      $todoAcks = Sync-OneNoteTodosInbound -OneNote $OneNote -Data $data -SkipCardIds $todoSkipIds -FlatPages $todoFlat
      foreach ($ta in @($todoAcks)) {
        if ($null -ne $ta) {
          $acks.Add($ta)
          $shouldWriteJson = $true
        }
      }
    } catch {
      if (Test-TransientRpcError $_) {
        if ($shouldWriteJson) { $deferredError = $_ } else { throw }
      } else {
        Write-Log "Aviso leyendo casillas To Do de OneNote: $($_.Exception.Message)" "WARN"
      }
    }
    $LastTodoPollAt.Value = Get-Date
  }

  # 2. Procesar operaciones salientes de Outlook Desktop (NEXUS -> Outlook)
  if ($null -eq $deferredError -and @($outlookOpsToRun).Count -gt 0) {
    foreach ($op in $outlookOpsToRun) {
      $opAction = [string](Get-Prop $op "action" "")
      $opTitle = [string](Get-Prop $op "cardTitle" "")
      $opIdStr = [string](Get-Prop $op "opId" "")
      $opUpdatedAt = [string](Get-Prop $op "updatedAt" "")
      try {
        Write-Log "Procesando outlook:$opAction -> '$opTitle'..."
        $ack = switch ($opAction) {
          "create" { Invoke-OutlookCreate -OutlookCtx $OutlookCtx -Op $op }
          "update" { Invoke-OutlookUpdate -OutlookCtx $OutlookCtx -Op $op }
          "delete" { Invoke-OutlookDelete -OutlookCtx $OutlookCtx -Op $op }
          default  { throw "Accion Outlook no soportada: $opAction" }
        }
        $acks.Add($ack)
        [void]$processedIds.Add($opIdStr)
        $processedSnapshots[$opIdStr] = $opUpdatedAt
        $didProcessOutlook = $true
        $shouldWriteJson = $true
        Write-Log "OK outlook:$opAction -> '$opTitle'" "OK"
      } catch {
        if (Test-TransientRpcError $_) {
          if ($shouldWriteJson) {
            $deferredError = $_
            Write-Log "Desconexion COM transitoria durante Outlook; guardando ACKs ya ejecutados antes de reconectar." "WARN"
            break
          }
          throw
        }
        $errLine = if ($_.InvocationInfo) { $_.InvocationInfo.ScriptLineNumber } else { "?" }
        $errMsg = $_.Exception.Message
        Write-Log "Error en outlook:$opAction ('$opTitle', linea $errLine): $errMsg" "ERROR"
        $acks.Add([ordered]@{
          opId        = $opIdStr
          cardId      = [string](Get-Prop $op "cardId" "")
          target      = "outlook"
          action      = $opAction
          status      = "error"
          error       = $errMsg
          processedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
        })
        [void]$processedIds.Add($opIdStr)
        $processedSnapshots[$opIdStr] = $opUpdatedAt
        $didProcessOutlook = $true
        $shouldWriteJson = $true
      }
    }
  }

  # 3. Importar/actualizar/eliminar eventos entrantes de Outlook Desktop (Outlook -> NEXUS)
  $outlookInboundStats = @{ changed = $false; added = 0; updated = 0; linked = 0; deleted = 0; deleteAcks = $null; queryOk = $true }
  $inboundDeleteAcks = @()
  if ($null -eq $deferredError -and $outlookImportDue) {
    $pendingOutCardIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($op in $pendingOutlook) {
      $opIdChk = [string](Get-Prop $op "opId" "")
      if ($processedIds.Contains($opIdChk)) { continue }
      $cid = [string](Get-Prop $op "cardId" "")
      if ($cid) { [void]$pendingOutCardIds.Add($cid) }
    }
    try {
      $outlookInboundStats = Sync-OutlookInboundToJson -OutlookCtx $OutlookCtx -Data $data -PastDays $OutlookPastDays -FutureDays $OutlookFutureDays -PendingOutlookCardIds $pendingOutCardIds
      if (-not $outlookInboundStats.queryOk) {
        if ($shouldWriteJson) {
          $deferredError = "Outlook COM desconectado al leer calendario (se reconectara automaticamente)."
          Write-Log "Outlook COM desconectado al leer calendario; guardando ACKs pendientes antes de reconectar." "WARN"
        } else {
          throw "Outlook COM desconectado al leer calendario (se reconectara automaticamente)."
        }
      } else {
        $LastOutlookImportAt.Value = Get-Date
        if ($outReqToken) { $LastOutlookRefreshToken.Value = $outReqToken }
        if ($null -ne $outlookInboundStats.deleteAcks) {
          $inboundDeleteAcks = @($outlookInboundStats.deleteAcks)
        }
        if ($outlookInboundStats.changed) {
          $shouldWriteJson = $true
          Write-Log "Outlook -> NEXUS sincronizado: +$($outlookInboundStats.added) nuevo(s), ~$($outlookInboundStats.updated) actualizado(s), -$($outlookInboundStats.deleted) eliminado(s), $($outlookInboundStats.linked) vinculado(s)." "OK"
        } elseif ($ForceOutlookImport -or $outlookRefreshRequested) {
          Write-Log "Calendario Outlook sin cambios respecto al JSON." "INFO"
        }
      }
    } catch {
      if ($shouldWriteJson) {
        $deferredError = $_
        Write-Log "Error en lectura entrante de Outlook ($($_.Exception.Message)); guardando ACKs salientes ya ejecutados." "WARN"
      } else {
        throw
      }
    }
  }

  if (-not $shouldWriteJson) {
    if ($null -ne $deferredError) { throw $deferredError }
    return
  }

  # 4. Proteccion TOCTOU: si NEXUS guardo cambios en disco durante el ciclo COM, re-leer y fusionar sobre la ultima revision
  $curWriteUtc = [DateTime]::MinValue
  try {
    $fiCur = Get-Item -LiteralPath $ResolvedJsonPath -ErrorAction SilentlyContinue
    if ($null -ne $fiCur) { $curWriteUtc = $fiCur.LastWriteTimeUtc }
  } catch {}
  $diskChanged = ($curWriteUtc -ne $initialWriteUtc)
  if (-not $diskChanged -and $initialSha) {
    $curSha = Get-FileSha256 -Path $ResolvedJsonPath
    if ($curSha -and $curSha -ne $initialSha) { $diskChanged = $true }
  }

  if ($diskChanged) {
    Write-Log "Detectada escritura concurrente en JSON durante el ciclo; re-fusionando cambios sobre la ultima revision de disco." "INFO"
    $latestData = Read-NexusJson -Path $ResolvedJsonPath
    if ($null -ne $latestData) {
      $data = $latestData
      $syncConfig = Ensure-Prop -Obj $data -Name "syncConfig" -DefaultValue ([pscustomobject]@{})
      $onCfg = Ensure-Prop -Obj $syncConfig -Name "onenote" -DefaultValue ([pscustomobject]@{})
      $outCfg = Ensure-Prop -Obj $syncConfig -Name "outlook" -DefaultValue ([pscustomobject]@{})
      $rawLatestOutbox = Get-Prop $data "syncOutbox" $null
      $outbox = @()
      if ($null -ne $rawLatestOutbox) { $outbox = @($rawLatestOutbox) }

      if ($didUpdateTree -and $null -ne $exported) {
        $latestSecsRaw = Get-Prop $onCfg "sections" $null
        $mergedSectionsForWrite = Merge-OneNoteSectionsPreservingManual -ExportedSections @($exported.sections) -ExistingSectionsRaw $latestSecsRaw
        Set-Prop -Obj $onCfg -Name "tree" -Value $exported.tree
        Set-Prop -Obj $onCfg -Name "sections" -Value $mergedSectionsForWrite
      }

      if ($null -eq $deferredError -and $outlookImportDue -and $canRunOutlook) {
        $latestPendingOutIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($opL in $outbox) {
          if ((Get-Prop $opL "target" "") -ne "outlook" -or (Get-Prop $opL "status" "") -ne "pending") { continue }
          $lOpId = [string](Get-Prop $opL "opId" "")
          $lUpd = [string](Get-Prop $opL "updatedAt" "")
          if ($processedIds.Contains($lOpId) -and $processedSnapshots.ContainsKey($lOpId) -and $processedSnapshots[$lOpId] -eq $lUpd) { continue }
          $lCid = [string](Get-Prop $opL "cardId" "")
          if ($lCid) { [void]$latestPendingOutIds.Add($lCid) }
        }
        try {
          $reInbound = Sync-OutlookInboundToJson -OutlookCtx $OutlookCtx -Data $data -PastDays $OutlookPastDays -FutureDays $OutlookFutureDays -PendingOutlookCardIds $latestPendingOutIds
          if ($reInbound.queryOk -and $null -ne $reInbound.deleteAcks) {
            $inboundDeleteAcks = @($reInbound.deleteAcks)
          }
        } catch {
          Write-Log "Aviso re-fusionando calendario Outlook entrante: $($_.Exception.Message)" "WARN"
        }
      }
    }
  }

  foreach ($dAck in @($inboundDeleteAcks)) {
    $acks.Add($dAck)
  }

  # Actualizar syncOutbox (eliminando solo las ops procesadas cuya revision coincida), syncAcks y syncMeta
  $remainingOutbox = @($outbox | Where-Object {
    $oid = [string](Get-Prop $_ "opId" "")
    if (-not $processedIds.Contains($oid)) { return $true }
    $curOpUpd = [string](Get-Prop $_ "updatedAt" "")
    if ($processedSnapshots.ContainsKey($oid) -and $processedSnapshots[$oid] -ne $curOpUpd) {
      # NEXUS actualizo esta operacion mientras se procesaba: conservar para el siguiente ciclo
      return $true
    }
    return $false
  })
  Set-Prop -Obj $data -Name "syncOutbox" -Value $remainingOutbox

  if ($acks.Count -gt 0) {
    $rawAcks = Get-Prop $data "syncAcks" $null
    $mergedAcksList = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $rawAcks) {
      foreach ($ea in @($rawAcks)) { $mergedAcksList.Add($ea) }
    }
    foreach ($na in $acks.ToArray()) { $mergedAcksList.Add($na) }
    Set-Prop -Obj $data -Name "syncAcks" -Value $mergedAcksList.ToArray()
  }

  $remainingPending = @($remainingOutbox | Where-Object { (Get-Prop $_ "status" "") -eq "pending" }).Count
  $remainingOutlookPending = @($remainingOutbox | Where-Object { (Get-Prop $_ "target" "") -eq "outlook" -and (Get-Prop $_ "status" "") -eq "pending" }).Count
  $remainingOneNotePending = @($remainingOutbox | Where-Object { (Get-Prop $_ "target" "") -eq "onenote" -and (Get-Prop $_ "status" "") -eq "pending" }).Count
  $syncMeta = Ensure-Prop -Obj $data -Name "syncMeta" -DefaultValue ([pscustomobject]@{
    protocolVersion     = "1.0"
    lastWriter          = "nexus_desktop_bridge"
    lastWriteAt         = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    revision            = 1
    pendingCount        = 0
    pendingOutlookCount = 0
    pendingOneNoteCount = 0
  })
  Set-Prop -Obj $syncMeta -Name "pendingCount" -Value $remainingPending
  Set-Prop -Obj $syncMeta -Name "pendingOutlookCount" -Value $remainingOutlookPending
  Set-Prop -Obj $syncMeta -Name "pendingOneNoteCount" -Value $remainingOneNotePending
  Set-Prop -Obj $syncMeta -Name "lastWriteAt" -Value ((Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ"))
  if ($remainingOutlookPending -eq 0) {
    Set-Prop -Obj $syncMeta -Name "lastWriter" -Value "nexus_desktop_bridge"
  }

  Write-NexusJson -Path $ResolvedJsonPath -Data $data

  if ($null -ne $exported -and ($didProcessOneNote -or $treeMissing -or $refreshRequested)) {
    $nbList = @($exported.tree.notebooks)
    $nbCount = $nbList.Count
    $secCount = @($exported.sections).Count
    $pageCount = @($exported.pages).Count
    Write-Log "Arbol OneNote sincronizado en JSON: $nbCount bloc(s), $secCount seccion(es), $pageCount pagina(s)." "OK"
  }

  if ($null -ne $deferredError) {
    throw $deferredError
  }
}

# ==================== ESPEJO BIDIRECCIONAL ONEDRIVE <-> GITHUB PRIVADO ====================

function Get-NexusLocalAppDataDir {
  $baseDir = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } elseif ($env:APPDATA) { $env:APPDATA } else { $ScriptDir }
  $dir = Join-Path $baseDir "Nexus"
  if (-not (Test-Path -LiteralPath $dir)) {
    [void](New-Item -ItemType Directory -Path $dir -Force)
  }
  return $dir
}

function Get-GitHubMirrorConfigPath {
  return (Join-Path (Get-NexusLocalAppDataDir) "github-sync.config.json")
}

function Get-GitHubMirrorStatePath {
  return (Join-Path (Get-NexusLocalAppDataDir) "github-sync.state.json")
}

function Normalize-GitHubRepoName {
  param([string]$RawRepo)
  if (-not $RawRepo) { return "" }
  $s = $RawRepo.Trim()
  $s = $s -replace '^https?://(www\.)?github\.com/', ''
  $s = $s -replace '^git@github\.com:', ''
  $s = $s -replace '\.git$', ''
  $s = $s.Trim('/')
  $parts = @($s.Split('/') | Where-Object { $_ -ne "" })
  if ($parts.Count -lt 2) { return "" }
  $candidate = "$($parts[0])/$($parts[1])"
  if ($candidate -match '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') {
    return $candidate
  }
  return ""
}

function Normalize-GitHubFilePath {
  param([string]$RawPath)
  if (-not $RawPath) { return "onenote-kanban.json" }
  $p = ($RawPath.Trim() -replace '\\', '/').Trim('/')
  if (-not $p) { return "onenote-kanban.json" }
  return $p
}

function Protect-DpapiString {
  param([string]$PlainText)
  if (-not $PlainText) { return "" }
  $sec = ConvertTo-SecureString -String $PlainText -AsPlainText -Force
  return (ConvertFrom-SecureString -SecureString $sec)
}

function Unprotect-DpapiString {
  param([string]$EncryptedText)
  if (-not $EncryptedText) { return "" }
  $sec = ConvertTo-SecureString -String $EncryptedText
  $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
  try {
    return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
  } finally {
    if ($bstr -ne [IntPtr]::Zero) {
      [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
  }
}

function Save-GitHubMirrorConfig {
  param(
    [string]$Repo,
    [string]$Token,
    [string]$FilePath,
    [string]$Branch,
    [int]$SyncSeconds
  )
  $normRepo = Normalize-GitHubRepoName -RawRepo $Repo
  if (-not $normRepo) {
    throw "Formato de repositorio GitHub no valido: '$Repo'. Usa 'propietario/repositorio' (ej. Alonseit/nexus-data)."
  }
  $cleanToken = if ($Token) { $Token.Trim() } else { "" }
  if (-not $cleanToken) {
    throw "El token de GitHub (-GitHubToken) no puede estar vacio."
  }
  $normPath = Normalize-GitHubFilePath -RawPath $FilePath
  $cleanBranch = if ($Branch) { $Branch.Trim() } else { "" }
  $secVal = if ($SyncSeconds -ge 5) { $SyncSeconds } else { 10 }

  $cfgObj = [ordered]@{
    repo           = $normRepo
    filePath       = $normPath
    branch         = $cleanBranch
    syncSeconds    = $secVal
    encryptedToken = (Protect-DpapiString -PlainText $cleanToken)
    updatedAt      = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
  }
  $cfgPath = Get-GitHubMirrorConfigPath
  [System.IO.File]::WriteAllText($cfgPath, ($cfgObj | ConvertTo-Json -Depth 5), $Utf8NoBom)
  return $cfgPath
}

function Clear-GitHubMirrorSavedConfig {
  $cfgPath = Get-GitHubMirrorConfigPath
  $statePath = Get-GitHubMirrorStatePath
  $removed = $false
  if (Test-Path -LiteralPath $cfgPath) {
    Remove-Item -LiteralPath $cfgPath -Force -ErrorAction SilentlyContinue
    $removed = $true
  }
  if (Test-Path -LiteralPath $statePath) {
    Remove-Item -LiteralPath $statePath -Force -ErrorAction SilentlyContinue
  }
  return $removed
}

function Resolve-GitHubMirrorConfig {
  param(
    [string]$CliRepo,
    [string]$CliToken,
    [string]$CliFilePath,
    [string]$CliBranch,
    [int]$CliSyncSeconds,
    [bool]$BoundFilePath = $false,
    [bool]$BoundBranch = $false,
    [bool]$BoundSyncSeconds = $false
  )
  $saved = $null
  $cfgPath = Get-GitHubMirrorConfigPath
  if (Test-Path -LiteralPath $cfgPath) {
    try {
      $raw = [System.IO.File]::ReadAllText($cfgPath, $Utf8NoBom)
      if ($raw -and $raw.Trim()) {
        $saved = $raw | ConvertFrom-Json
      }
    } catch {
      Write-Log "Aviso leyendo configuracion GitHub guardada ($cfgPath): $($_.Exception.Message)" "WARN"
    }
  }

  $repoCandidate = if ($CliRepo -and $CliRepo.Trim()) {
    $CliRepo
  } elseif ($env:NEXUS_GITHUB_REPO) {
    $env:NEXUS_GITHUB_REPO
  } elseif ($null -ne $saved) {
    [string](Get-Prop $saved "repo" "")
  } else {
    ""
  }

  $tokenCandidate = if ($CliToken -and $CliToken.Trim()) {
    $CliToken.Trim()
  } elseif ($env:NEXUS_GITHUB_TOKEN) {
    $env:NEXUS_GITHUB_TOKEN.Trim()
  } elseif ($null -ne $saved) {
    $enc = [string](Get-Prop $saved "encryptedToken" "")
    if ($enc) {
      try { Unprotect-DpapiString -EncryptedText $enc } catch {
        Write-Log "No se pudo descifrar el token GitHub guardado con DPAPI. Ejecuta de nuevo pasando -GitHubToken." "WARN"
        ""
      }
    } else { "" }
  } else {
    ""
  }

  $normRepo = Normalize-GitHubRepoName -RawRepo $repoCandidate
  if (-not $normRepo -or -not $tokenCandidate) {
    return $null
  }

  $resolvedFilePath = if ($BoundFilePath -and $CliFilePath) {
    Normalize-GitHubFilePath -RawPath $CliFilePath
  } elseif ($null -ne $saved -and (Get-Prop $saved "filePath" "")) {
    Normalize-GitHubFilePath -RawPath ([string](Get-Prop $saved "filePath" "onenote-kanban.json"))
  } else {
    Normalize-GitHubFilePath -RawPath $CliFilePath
  }

  $resolvedBranch = if ($BoundBranch) {
    if ($CliBranch) { $CliBranch.Trim() } else { "" }
  } elseif ($null -ne $saved) {
    [string](Get-Prop $saved "branch" "")
  } else {
    if ($CliBranch) { $CliBranch.Trim() } else { "" }
  }

  $resolvedSec = if ($BoundSyncSeconds -and $CliSyncSeconds -ge 5) {
    $CliSyncSeconds
  } elseif ($null -ne $saved -and [int](Get-Prop $saved "syncSeconds" 0) -ge 5) {
    [int](Get-Prop $saved "syncSeconds" 10)
  } elseif ($CliSyncSeconds -ge 5) {
    $CliSyncSeconds
  } else {
    10
  }

  return @{
    repo        = $normRepo
    token       = $tokenCandidate
    filePath    = $resolvedFilePath
    branch      = $resolvedBranch
    syncSeconds = $resolvedSec
  }
}

function Load-GitHubMirrorState {
  param([hashtable]$Config)
  $state = @{
    lastCheckAt               = [DateTime]::MinValue
    cachedEtag                = ""
    cachedRemoteSha           = ""
    lastSyncedLocalSha256     = ""
    lastSyncedGitHubBlobSha   = ""
  }
  if ($null -eq $Config) { return $state }
  $statePath = Get-GitHubMirrorStatePath
  if (Test-Path -LiteralPath $statePath) {
    try {
      $raw = [System.IO.File]::ReadAllText($statePath, $Utf8NoBom)
      if ($raw -and $raw.Trim()) {
        $parsed = $raw | ConvertFrom-Json
        $savedRepo = [string](Get-Prop $parsed "repo" "")
        $savedPath = [string](Get-Prop $parsed "filePath" "")
        $savedBranch = [string](Get-Prop $parsed "branch" "")
        if ($savedRepo -eq $Config.repo -and $savedPath -eq $Config.filePath -and $savedBranch -eq $Config.branch) {
          $state.lastSyncedLocalSha256 = [string](Get-Prop $parsed "lastSyncedLocalSha256" "")
          $state.lastSyncedGitHubBlobSha = [string](Get-Prop $parsed "lastSyncedGitHubBlobSha" "")
          $state.cachedRemoteSha = $state.lastSyncedGitHubBlobSha
        }
      }
    } catch {}
  }
  return $state
}

function Save-GitHubMirrorState {
  param([hashtable]$Config, [hashtable]$MirrorState)
  if ($null -eq $Config -or $null -eq $MirrorState) { return }
  try {
    $obj = [ordered]@{
      repo                    = $Config.repo
      filePath                = $Config.filePath
      branch                  = $Config.branch
      lastSyncedLocalSha256   = [string]$MirrorState.lastSyncedLocalSha256
      lastSyncedGitHubBlobSha = [string]$MirrorState.lastSyncedGitHubBlobSha
      updatedAt               = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }
    $statePath = Get-GitHubMirrorStatePath
    [System.IO.File]::WriteAllText($statePath, ($obj | ConvertTo-Json -Depth 5), $Utf8NoBom)
  } catch {}
}

function Encode-GitHubApiPath {
  param([string]$FilePath)
  $norm = Normalize-GitHubFilePath -RawPath $FilePath
  $segments = @($norm.Split('/') | Where-Object { $_ -ne "" } | ForEach-Object { [System.Uri]::EscapeDataString($_) })
  return ($segments -join '/')
}

function Invoke-GitHubApiRequest {
  param(
    [string]$Method,
    [string]$Uri,
    [string]$Token,
    [string]$IfNoneMatch = "",
    [string]$BodyJson = ""
  )
  $req = [System.Net.HttpWebRequest]::Create($Uri)
  $req.Method = $Method
  $req.UserAgent = "NEXUS-Windows-Bridge/3.8"
  $req.Accept = "application/vnd.github+json"
  $req.Headers["Authorization"] = "Bearer $Token"
  $req.Headers["X-GitHub-Api-Version"] = "2022-11-28"
  $req.CachePolicy = New-Object System.Net.Cache.HttpRequestCachePolicy([System.Net.Cache.HttpRequestCacheLevel]::NoCacheNoStore)
  $req.Timeout = 25000
  $req.ReadWriteTimeout = 25000
  if ($IfNoneMatch) {
    $req.Headers["If-None-Match"] = $IfNoneMatch
  }
  if ($BodyJson) {
    $bytes = $Utf8NoBom.GetBytes($BodyJson)
    $req.ContentType = "application/json; charset=utf-8"
    $req.ContentLength = $bytes.Length
    $reqStream = $req.GetRequestStream()
    try {
      $reqStream.Write($bytes, 0, $bytes.Length)
    } finally {
      $reqStream.Dispose()
    }
  }

  $httpResp = $null
  try {
    $httpResp = [System.Net.HttpWebResponse]$req.GetResponse()
    $status = [int]$httpResp.StatusCode
    $etag = [string]$httpResp.Headers["ETag"]
    $bodyText = ""
    $respStream = $httpResp.GetResponseStream()
    if ($null -ne $respStream) {
      $reader = New-Object System.IO.StreamReader($respStream, $Utf8NoBom)
      try { $bodyText = $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    return @{ status = $status; etag = $etag; body = $bodyText }
  } catch [System.Net.WebException] {
    $httpResp = $_.Exception.Response -as [System.Net.HttpWebResponse]
    if ($null -eq $httpResp) { throw }
    $status = [int]$httpResp.StatusCode
    $etag = [string]$httpResp.Headers["ETag"]
    $bodyText = ""
    try {
      $errStream = $httpResp.GetResponseStream()
      if ($null -ne $errStream) {
        $reader = New-Object System.IO.StreamReader($errStream, $Utf8NoBom)
        try { $bodyText = $reader.ReadToEnd() } finally { $reader.Dispose() }
      }
    } catch {}
    return @{ status = $status; etag = $etag; body = $bodyText }
  } finally {
    if ($null -ne $httpResp) {
      try { $httpResp.Dispose() } catch {}
    }
  }
}

function Test-GitHubMirrorConnection {
  param([hashtable]$Config)
  $uri = "https://api.github.com/repos/$($Config.repo)"
  $resp = Invoke-GitHubApiRequest -Method "GET" -Uri $uri -Token $Config.token
  if ($resp.status -eq 401) {
    throw "Token de GitHub invalido o caducado (HTTP 401)."
  }
  if ($resp.status -eq 403) {
    throw "Acceso denegado por GitHub (HTTP 403). Verifica el permiso Contents: Read and write del token."
  }
  if ($resp.status -eq 404) {
    throw "No se encontro el repositorio '$($Config.repo)' o el token no tiene acceso a el (HTTP 404)."
  }
  if ($resp.status -lt 200 -or $resp.status -ge 300) {
    throw "Error verificando repositorio GitHub '$($Config.repo)' (HTTP $($resp.status))."
  }
  $info = $resp.body | ConvertFrom-Json
  return @{
    fullName      = [string](Get-Prop $info "full_name" $Config.repo)
    isPrivate     = [bool](Get-Prop $info "private" $false)
    defaultBranch = [string](Get-Prop $info "default_branch" "main")
  }
}

function Get-GitHubBlobTextBySha {
  param([hashtable]$Config, [string]$BlobSha)
  $blobUri = "https://api.github.com/repos/$($Config.repo)/git/blobs/$([System.Uri]::EscapeDataString($BlobSha))"
  $resp = Invoke-GitHubApiRequest -Method "GET" -Uri $blobUri -Token $Config.token
  if ($resp.status -lt 200 -or $resp.status -ge 300) {
    throw "No se pudo descargar el blob '$BlobSha' de GitHub (HTTP $($resp.status))."
  }
  $parsed = $resp.body | ConvertFrom-Json
  $b64 = ([string](Get-Prop $parsed "content" "")) -replace '\s+', ''
  if (-not $b64) { return "" }
  return $Utf8NoBom.GetString([Convert]::FromBase64String($b64))
}

function Get-GitHubRemoteFileSnapshot {
  param(
    [hashtable]$Config,
    [string]$IfNoneMatch = "",
    [bool]$DecodeContentIfShaDiffersFrom = $true,
    [string]$KnownSyncedSha = ""
  )
  $encPath = Encode-GitHubApiPath -FilePath $Config.filePath
  $branchQuery = if ($Config.branch) { "?ref=$([System.Uri]::EscapeDataString($Config.branch))" } else { "" }
  $uri = "https://api.github.com/repos/$($Config.repo)/contents/$encPath$branchQuery"
  $resp = Invoke-GitHubApiRequest -Method "GET" -Uri $uri -Token $Config.token -IfNoneMatch $IfNoneMatch

  if ($resp.status -eq 304) {
    return @{ notModified = $true; notFound = $false; sha = $KnownSyncedSha; etag = $(if ($resp.etag) { $resp.etag } else { $IfNoneMatch }); text = "" }
  }
  if ($resp.status -eq 404) {
    [void](Test-GitHubMirrorConnection -Config $Config)
    return @{ notModified = $false; notFound = $true; sha = ""; etag = ""; text = "" }
  }
  if ($resp.status -eq 401) {
    throw "Token de GitHub invalido o caducado (HTTP 401)."
  }
  if ($resp.status -eq 403) {
    # Si el archivo supera 1 MB y /contents devuelve too_large, resolver SHA listando directorio padre y leer via /git/blobs
    $isTooLarge = ($resp.body -like "*too_large*")
    if ($isTooLarge) {
      $normPath = Normalize-GitHubFilePath -RawPath $Config.filePath
      $slashIdx = $normPath.LastIndexOf('/')
      $parentDir = if ($slashIdx -ge 0) { $normPath.Substring(0, $slashIdx) } else { "" }
      $baseName = if ($slashIdx -ge 0) { $normPath.Substring($slashIdx + 1) } else { $normPath }
      $dirUri = if ($parentDir) {
        "https://api.github.com/repos/$($Config.repo)/contents/$(Encode-GitHubApiPath -FilePath $parentDir)$branchQuery"
      } else {
        "https://api.github.com/repos/$($Config.repo)/contents$branchQuery"
      }
      $dirResp = Invoke-GitHubApiRequest -Method "GET" -Uri $dirUri -Token $Config.token
      if ($dirResp.status -ge 200 -and $dirResp.status -lt 300) {
        $items = @($dirResp.body | ConvertFrom-Json)
        $match = $items | Where-Object { [string](Get-Prop $_ "name" "") -eq $baseName } | Select-Object -First 1
        if ($null -ne $match) {
          $mSha = [string](Get-Prop $match "sha" "")
          $txt = ""
          if ($mSha -and (-not $DecodeContentIfShaDiffersFrom -or $mSha -ne $KnownSyncedSha)) {
            $txt = Get-GitHubBlobTextBySha -Config $Config -BlobSha $mSha
          }
          return @{ notModified = $false; notFound = $false; sha = $mSha; etag = $dirResp.etag; text = $txt }
        }
      }
    }
    throw "GitHub rechazo la lectura de '$($Config.filePath)' (HTTP 403)."
  }
  if ($resp.status -lt 200 -or $resp.status -ge 300) {
    throw "Error leyendo '$($Config.filePath)' desde GitHub (HTTP $($resp.status))."
  }

  $data = $resp.body | ConvertFrom-Json
  if ($data -is [System.Array]) {
    throw "La ruta '$($Config.filePath)' en GitHub es un directorio, no un archivo JSON."
  }
  $sha = [string](Get-Prop $data "sha" "")
  $text = ""
  $needsText = (-not $DecodeContentIfShaDiffersFrom) -or ($sha -ne $KnownSyncedSha)
  if ($needsText) {
    $b64 = ([string](Get-Prop $data "content" "")) -replace '\s+', ''
    if ($b64) {
      $text = $Utf8NoBom.GetString([Convert]::FromBase64String($b64))
    } elseif ($sha) {
      $text = Get-GitHubBlobTextBySha -Config $Config -BlobSha $sha
    }
  }
  return @{
    notModified = $false
    notFound    = $false
    sha         = $sha
    etag        = [string]$resp.etag
    text        = $text
  }
}

function Publish-LocalJsonToGitHub {
  param(
    [hashtable]$Config,
    [string]$JsonText,
    [string]$KnownRemoteSha = ""
  )
  $encPath = Encode-GitHubApiPath -FilePath $Config.filePath
  $uri = "https://api.github.com/repos/$($Config.repo)/contents/$encPath"
  $b64Content = [Convert]::ToBase64String($Utf8NoBom.GetBytes($JsonText))

  $shaToUse = $KnownRemoteSha
  if (-not $shaToUse) {
    $probe = Get-GitHubRemoteFileSnapshot -Config $Config -DecodeContentIfShaDiffersFrom $true -KnownSyncedSha "__probe_skip_body__"
    if (-not $probe.notFound -and $probe.sha) {
      $shaToUse = $probe.sha
    }
  }

  for ($attempt = 0; $attempt -lt 2; $attempt++) {
    $payload = [ordered]@{
      message = "sync(bridge): espejo OneDrive -> GitHub ($((Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')))"
      content = $b64Content
    }
    if ($shaToUse) { $payload["sha"] = $shaToUse }
    if ($Config.branch) { $payload["branch"] = $Config.branch }
    $bodyJson = $payload | ConvertTo-Json -Depth 5 -Compress

    $resp = Invoke-GitHubApiRequest -Method "PUT" -Uri $uri -Token $Config.token -BodyJson $bodyJson
    if ($resp.status -ge 200 -and $resp.status -lt 300) {
      $resObj = $resp.body | ConvertFrom-Json
      $contentObj = Get-Prop $resObj "content" $null
      $newSha = [string](Get-Prop $contentObj "sha" "")
      return $newSha
    }
    if (($resp.status -eq 409 -or $resp.status -eq 422) -and $attempt -eq 0) {
      $fresh = Get-GitHubRemoteFileSnapshot -Config $Config -DecodeContentIfShaDiffersFrom $true -KnownSyncedSha "__probe_skip_body__"
      $shaToUse = if ($fresh.notFound) { "" } else { $fresh.sha }
      continue
    }
    throw "Error subiendo '$($Config.filePath)' a GitHub '$($Config.repo)' (HTTP $($resp.status)): $($resp.body)"
  }
  return ""
}

function Parse-JsonTextSafe {
  param([string]$RawText)
  if (-not $RawText) { return $null }
  $clean = $RawText.TrimStart([char]0xFEFF).Trim()
  if (-not $clean) { return $null }
  try {
    return ($clean | ConvertFrom-Json)
  } catch {
    return $null
  }
}

function Get-IsoTimestampTicks {
  param([string]$IsoStr)
  if (-not $IsoStr) { return [long]0 }
  $dt = [DateTimeOffset]::MinValue
  if ([DateTimeOffset]::TryParse($IsoStr, [ref]$dt)) {
    return $dt.UtcTicks
  }
  return [long]0
}

function Merge-LocalBridgeArtifactsIntoRemoteData {
  param(
    [object]$RemoteData,
    [object]$LocalData
  )
  $didMutate = $false
  if ($null -eq $RemoteData -or $null -eq $LocalData) { return $false }

  # 1. Conservar arbol de OneNote local si es mas reciente que el de GitHub
  $localSyncCfg = Get-Prop $LocalData "syncConfig" $null
  $localOnCfg = Get-Prop $localSyncCfg "onenote" $null
  $localTree = Get-Prop $localOnCfg "tree" $null
  $localNbs = Get-Prop $localTree "notebooks" $null
  if ($null -ne $localTree -and $null -ne $localNbs -and @($localNbs).Count -gt 0) {
    $remoteSyncCfg = Ensure-Prop -Obj $RemoteData -Name "syncConfig" -DefaultValue ([pscustomobject]@{})
    $remoteOnCfg = Ensure-Prop -Obj $remoteSyncCfg -Name "onenote" -DefaultValue ([pscustomobject]@{})
    $remoteTree = Get-Prop $remoteOnCfg "tree" $null
    $remoteNbs = Get-Prop $remoteTree "notebooks" $null
    $localTreeTicks = Get-IsoTimestampTicks -IsoStr ([string](Get-Prop $localTree "updatedAt" ""))
    $remoteTreeTicks = Get-IsoTimestampTicks -IsoStr ([string](Get-Prop $remoteTree "updatedAt" ""))
    if ($null -eq $remoteTree -or $null -eq $remoteNbs -or @($remoteNbs).Count -eq 0 -or ($localTreeTicks -gt $remoteTreeTicks)) {
      Set-Prop -Obj $remoteOnCfg -Name "tree" -Value $localTree
      $localSecs = Get-Prop $localOnCfg "sections" $null
      if ($null -ne $localSecs -and @($localSecs).Count -gt 0) {
        $remoteSecs = Get-Prop $remoteOnCfg "sections" $null
        $mergedSecs = Merge-OneNoteSectionsPreservingManual -ExportedSections @($localSecs) -ExistingSectionsRaw $remoteSecs
        Set-Prop -Obj $remoteOnCfg -Name "sections" -Value $mergedSecs
      }
      $didMutate = $true
    }
  }

  # 2. Conservar syncAcks locales pendientes de ser absorbidos por el navegador/movil
  $localAcksRaw = Get-Prop $LocalData "syncAcks" $null
  if ($null -ne $localAcksRaw -and @($localAcksRaw).Count -gt 0) {
    $remoteAcksRaw = Get-Prop $RemoteData "syncAcks" $null
    $ackKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $combinedAcks = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $remoteAcksRaw) {
      foreach ($ra in @($remoteAcksRaw)) {
        if ($null -eq $ra) { continue }
        $k = "$([string](Get-Prop $ra 'opId' ''))|$([string](Get-Prop $ra 'cardId' ''))|$([string](Get-Prop $ra 'target' ''))|$([string](Get-Prop $ra 'processedAt' ''))"
        [void]$ackKeys.Add($k)
        $combinedAcks.Add($ra)
      }
    }
    foreach ($la in @($localAcksRaw)) {
      if ($null -eq $la) { continue }
      $k = "$([string](Get-Prop $la 'opId' ''))|$([string](Get-Prop $la 'cardId' ''))|$([string](Get-Prop $la 'target' ''))|$([string](Get-Prop $la 'processedAt' ''))"
      if (-not $ackKeys.Contains($k)) {
        [void]$ackKeys.Add($k)
        $combinedAcks.Add($la)
        $didMutate = $true
      }
    }
    if ($didMutate) {
      Set-Prop -Obj $RemoteData -Name "syncAcks" -Value $combinedAcks.ToArray()
    }
  }

  # 3. Conservar eventos entrantes importados recientemente por Outlook Desktop Bridge que aun no estaban en movil (salvo que movil los borrara)
  $localCardsRaw = Get-Prop $LocalData "cards" $null
  $remoteCardsRaw = Get-Prop $RemoteData "cards" $null
  if ($null -ne $localCardsRaw -and $null -ne $remoteCardsRaw) {
    $remoteIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $remoteEventIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($rc in @($remoteCardsRaw)) {
      if ($null -eq $rc) { continue }
      $rid = [string](Get-Prop $rc "id" "")
      if ($rid) { [void]$remoteIds.Add($rid) }
      $rev = [string](Get-Prop $rc "outlookEventId" "")
      if ($rev) { [void]$remoteEventIds.Add($rev) }
    }
    $remoteArchRaw = Get-Prop $RemoteData "archivedCards" $null
    if ($null -ne $remoteArchRaw) {
      foreach ($ac in @($remoteArchRaw)) {
        if ($null -eq $ac) { continue }
        $aid = [string](Get-Prop $ac "id" "")
        if ($aid) { [void]$remoteIds.Add($aid) }
        $aev = [string](Get-Prop $ac "outlookEventId" "")
        if ($aev) { [void]$remoteEventIds.Add($aev) }
      }
    }
    $deletedIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $rawDelIds = Get-Prop $RemoteData "syncDeletedIds" $null
    if ($null -ne $rawDelIds) {
      foreach ($did in @($rawDelIds)) {
        if ($did) { [void]$deletedIds.Add([string]$did) }
      }
    }
    $rawDelObjs = Get-Prop $RemoteData "syncDeleted" $null
    if ($null -ne $rawDelObjs) {
      foreach ($dObj in @($rawDelObjs)) {
        if ($null -eq $dObj) { continue }
        $dcid = [string](Get-Prop $dObj "cardId" "")
        $devid = [string](Get-Prop $dObj "outlookEventId" "")
        if ($dcid) { [void]$deletedIds.Add($dcid) }
        if ($devid) { [void]$deletedIds.Add($devid) }
      }
    }

    $cardsList = [System.Collections.Generic.List[object]]::new()
    foreach ($rc in @($remoteCardsRaw)) { $cardsList.Add($rc) }
    $addedInbound = 0
    foreach ($lc in @($localCardsRaw)) {
      if ($null -eq $lc) { continue }
      $lcid = [string](Get-Prop $lc "id" "")
      $lev = [string](Get-Prop $lc "outlookEventId" "")
      if (($lcid -and $remoteIds.Contains($lcid)) -or ($lev -and $remoteEventIds.Contains($lev))) { continue }
      if (($lcid -and $deletedIds.Contains($lcid)) -or ($lev -and $deletedIds.Contains($lev))) { continue }
      $lSync = Get-Prop $lc "sync" $null
      $lOut = Get-Prop $lSync "outlook" $null
      $lSrc = [string](Get-Prop $lOut "source" "")
      if ($lSrc -eq "outlook_desktop_bridge" -or ($lcid.StartsWith("out_") -and $lev)) {
        $cardsList.Add($lc)
        if ($lcid) { [void]$remoteIds.Add($lcid) }
        if ($lev) { [void]$remoteEventIds.Add($lev) }
        $addedInbound++
      }
    }
    if ($addedInbound -gt 0) {
      Set-Prop -Obj $RemoteData -Name "cards" -Value $cardsList.ToArray()
      $didMutate = $true
    }
  }

  return $didMutate
}

function Invoke-GitHubMirrorPreCycle {
  param(
    [string]$ResolvedJsonPath,
    [hashtable]$Config,
    [hashtable]$MirrorState,
    [bool]$ForceCheck = $false
  )
  $outcome = @{
    checked         = $false
    remoteNotFound  = $false
    pulledToLocal   = $false
    needsPostPush   = $false
  }
  if ($null -eq $Config -or $null -eq $MirrorState) { return $outcome }

  $localShaNow = Get-FileSha256 -Path $ResolvedJsonPath
  $localChanged = ($localShaNow -ne "") -and ($localShaNow -ne $MirrorState.lastSyncedLocalSha256)
  $elapsedSec = ((Get-Date) - $MirrorState.lastCheckAt).TotalSeconds
  $checkDue = $ForceCheck -or $localChanged -or ($elapsedSec -ge $Config.syncSeconds)
  if (-not $checkDue) { return $outcome }

  $outcome.checked = $true
  $MirrorState.lastCheckAt = Get-Date

  $etagToUse = if ($MirrorState.cachedRemoteSha) { $MirrorState.cachedEtag } else { "" }
  $knownSha = if ($MirrorState.lastSyncedGitHubBlobSha) { $MirrorState.lastSyncedGitHubBlobSha } else { $MirrorState.cachedRemoteSha }
  $snap = Get-GitHubRemoteFileSnapshot -Config $Config -IfNoneMatch $etagToUse -DecodeContentIfShaDiffersFrom $true -KnownSyncedSha $knownSha

  if ($snap.notFound) {
    $outcome.remoteNotFound = $true
    $outcome.needsPostPush = $true
    $MirrorState.cachedRemoteSha = ""
    $MirrorState.cachedEtag = ""
    return $outcome
  }

  if ($snap.etag) { $MirrorState.cachedEtag = $snap.etag }
  if (-not $snap.notModified -and $snap.sha) {
    $MirrorState.cachedRemoteSha = $snap.sha
  }

  $remoteSha = $MirrorState.cachedRemoteSha
  $remoteChanged = ($remoteSha -ne "") -and ($remoteSha -ne $MirrorState.lastSyncedGitHubBlobSha)

  if (-not $remoteChanged) {
    if ($localChanged) { $outcome.needsPostPush = $true }
    return $outcome
  }

  # El archivo remoto en GitHub cambio respecto al ultimo estado sincronizado: asegurar contenido descargado
  $remoteText = $snap.text
  if (-not $remoteText) {
    $fullSnap = Get-GitHubRemoteFileSnapshot -Config $Config -IfNoneMatch "" -DecodeContentIfShaDiffersFrom $false -KnownSyncedSha ""
    $remoteText = $fullSnap.text
    if ($fullSnap.sha) {
      $remoteSha = $fullSnap.sha
      $MirrorState.cachedRemoteSha = $remoteSha
    }
    if ($fullSnap.etag) { $MirrorState.cachedEtag = $fullSnap.etag }
  }

  $remoteData = Parse-JsonTextSafe -RawText $remoteText
  if ($null -eq $remoteData -or $null -eq (Get-Prop $remoteData "cards" $null) -or $null -eq (Get-Prop $remoteData "columns" $null)) {
    Write-Log "Aviso GitHub: el JSON remoto en '$($Config.repo)/$($Config.filePath)' esta vacio o no tiene esquema Kanban valido; se omite descarga." "WARN"
    return $outcome
  }

  $localData = $null
  try { $localData = Read-NexusJson -Path $ResolvedJsonPath } catch {}

  $shouldApplyRemoteToLocal = $true
  $mergedLocalArtifacts = $false

  if ($localChanged -and $null -ne $localData) {
    $rMeta = Get-Prop $remoteData "syncMeta" $null
    $lMeta = Get-Prop $localData "syncMeta" $null
    $rTicks = Get-IsoTimestampTicks -IsoStr ([string](Get-Prop $rMeta "lastWriteAt" ""))
    $lTicks = Get-IsoTimestampTicks -IsoStr ([string](Get-Prop $lMeta "lastWriteAt" ""))
    $rWriter = [string](Get-Prop $rMeta "lastWriter" "")
    $lWriter = [string](Get-Prop $lMeta "lastWriter" "")
    $wasPreviouslyPaired = ($MirrorState.lastSyncedGitHubBlobSha -ne "")

    if ($wasPreviouslyPaired -and $lWriter -eq "nexus_desktop_bridge" -and $rWriter -eq "nexus") {
      # El cambio local fue solo un sondeo automatico del puente mientras el usuario sincronizo desde Android: priorizar Android fusionando arbol/ACKs/Outlook
      $shouldApplyRemoteToLocal = $true
    } elseif ($rTicks -gt $lTicks) {
      $shouldApplyRemoteToLocal = $true
    } else {
      # El archivo local de OneDrive tiene una edicion manual de escritorio mas reciente que GitHub
      $shouldApplyRemoteToLocal = $false
      $MirrorState.lastSyncedGitHubBlobSha = $remoteSha
      $outcome.needsPostPush = $true
      Write-Log "Espejo GitHub: OneDrive local es mas reciente que GitHub; se subira la version local tras el ciclo." "INFO"
    }
  }

  if ($shouldApplyRemoteToLocal) {
    if ($null -ne $localData) {
      $mergedLocalArtifacts = Merge-LocalBridgeArtifactsIntoRemoteData -RemoteData $remoteData -LocalData $localData
    }
    if ($mergedLocalArtifacts) {
      Write-NexusJson -Path $ResolvedJsonPath -Data $remoteData
      $outcome.needsPostPush = $true
    } else {
      # Escribir exactamente el texto UTF-8 recibido para conservar formato y evitar re-subida innecesaria si no hay ops COM pendientes
      $tmpPath = "$ResolvedJsonPath.nexus.gh.tmp"
      [System.IO.File]::WriteAllText($tmpPath, $remoteText.TrimStart([char]0xFEFF), $Utf8NoBom)
      if (Test-Path -LiteralPath $ResolvedJsonPath) {
        [System.IO.File]::Copy($tmpPath, $ResolvedJsonPath, $true)
        if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
      } else {
        [System.IO.File]::Move($tmpPath, $ResolvedJsonPath)
      }
      try { [System.IO.File]::SetLastWriteTimeUtc($ResolvedJsonPath, [DateTime]::UtcNow) } catch {}
    }

    $newLocalSha = Get-FileSha256 -Path $ResolvedJsonPath
    $MirrorState.lastSyncedLocalSha256 = $newLocalSha
    $MirrorState.lastSyncedGitHubBlobSha = $remoteSha
    Save-GitHubMirrorState -Config $Config -MirrorState $MirrorState
    $outcome.pulledToLocal = $true
    Write-Log "GitHub -> OneDrive sincronizado desde '$($Config.repo)/$($Config.filePath)'." "OK"
  }

  return $outcome
}

function Invoke-GitHubMirrorPostCycle {
  param(
    [string]$ResolvedJsonPath,
    [hashtable]$Config,
    [hashtable]$MirrorState,
    [bool]$ForcePush = $false
  )
  if ($null -eq $Config -or $null -eq $MirrorState) { return }
  $afterSha = Get-FileSha256 -Path $ResolvedJsonPath
  if (-not $afterSha) { return }

  $shouldPush = $ForcePush -or ($afterSha -ne $MirrorState.lastSyncedLocalSha256)
  if (-not $shouldPush) { return }

  $rawText = [System.IO.File]::ReadAllText($ResolvedJsonPath, $Utf8NoBom)
  $cleanText = $rawText.TrimStart([char]0xFEFF)
  $validObj = Parse-JsonTextSafe -RawText $cleanText
  if ($null -eq $validObj -or $null -eq (Get-Prop $validObj "cards" $null)) {
    Write-Log "Aviso GitHub: archivo local temporalmente vacio o en escritura; subida pospuesta al siguiente ciclo." "WARN"
    return
  }

  $newBlobSha = Publish-LocalJsonToGitHub -Config $Config -JsonText $cleanText -KnownRemoteSha $MirrorState.cachedRemoteSha
  if ($newBlobSha) {
    $MirrorState.lastSyncedLocalSha256 = (Get-FileSha256 -Path $ResolvedJsonPath)
    $MirrorState.lastSyncedGitHubBlobSha = $newBlobSha
    $MirrorState.cachedRemoteSha = $newBlobSha
    $MirrorState.cachedEtag = ""
    Save-GitHubMirrorState -Config $Config -MirrorState $MirrorState
    Write-Log "OneDrive -> GitHub sincronizado en '$($Config.repo)/$($Config.filePath)'." "OK"
  }
}

function Stop-RunningBridgeInstances {
  $stopped = 0
  try {
    $procs = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='pwsh.exe'" -ErrorAction SilentlyContinue | Where-Object {
      $_.ProcessId -ne $PID -and $_.CommandLine -like "*nexus-onenote-bridge*"
    })
    foreach ($pr in $procs) {
      Stop-Process -Id $pr.ProcessId -Force -ErrorAction SilentlyContinue
      $stopped++
    }
  } catch {}
  return $stopped
}

function Get-StartupShortcutPath {
  $startupDir = [Environment]::GetFolderPath("Startup")
  return (Join-Path $startupDir "NEXUS OneNote Bridge.lnk")
}

if ($ClearGitHubConfig) {
  $wasCleared = Clear-GitHubMirrorSavedConfig
  if ($wasCleared) {
    Write-Log "Configuracion local de GitHub eliminada de %LOCALAPPDATA%\Nexus." "OK"
  } else {
    Write-Log "No existia configuracion local de GitHub guardada." "INFO"
  }
  if (-not $InstallStartup -and -not $UninstallStartup -and -not $Stop -and -not $Once) {
    exit 0
  }
}

# Si el usuario pasa -GitHubRepo y -GitHubToken, guardarlos cifrados con Windows DPAPI para este usuario
if ($GitHubRepo -and $GitHubToken) {
  $savedCfgPath = Save-GitHubMirrorConfig -Repo $GitHubRepo -Token $GitHubToken -FilePath $GitHubFilePath -Branch $GitHubBranch -SyncSeconds $GitHubSyncSeconds
  $testCfg = Resolve-GitHubMirrorConfig -CliRepo $GitHubRepo -CliToken $GitHubToken -CliFilePath $GitHubFilePath -CliBranch $GitHubBranch -CliSyncSeconds $GitHubSyncSeconds `
    -BoundFilePath $PSBoundParameters.ContainsKey("GitHubFilePath") `
    -BoundBranch $PSBoundParameters.ContainsKey("GitHubBranch") `
    -BoundSyncSeconds $PSBoundParameters.ContainsKey("GitHubSyncSeconds")
  $repoMeta = Test-GitHubMirrorConnection -Config $testCfg
  $privTxt = if ($repoMeta.isPrivate) { "Privado" } else { "PUBLICO - se recomienda cambiarlo a Privado en GitHub" }
  Write-Log "Credenciales GitHub verificadas con '$($repoMeta.fullName)' [$privTxt] y cifradas con Windows DPAPI en: $savedCfgPath" $(if ($repoMeta.isPrivate) { "OK" } else { "WARN" })
}

if ($UninstallStartup) {
  $lnkPath = Get-StartupShortcutPath
  if (Test-Path -LiteralPath $lnkPath) {
    Remove-Item -LiteralPath $lnkPath -Force
    Write-Log "Inicio automatico desactivado (eliminado: $lnkPath)." "OK"
  } else {
    Write-Log "No existia ningun acceso directo de inicio automatico en $lnkPath." "INFO"
  }
  exit 0
}

if ($InstallStartup) {
  $scriptFullPath = $MyInvocation.MyCommand.Path
  if (-not $scriptFullPath) {
    throw "No se pudo determinar la ruta del script actual."
  }
  $lnkPath = Get-StartupShortcutPath
  # Nota de seguridad: -GitHubToken nunca se escribe en texto plano en los argumentos del acceso directo (se lee cifrado con DPAPI desde %LOCALAPPDATA%\Nexus)
  $psArgs = "-WindowStyle Hidden -ExecutionPolicy Bypass -File `"$scriptFullPath`""
  if ($JsonPath) {
    $psArgs = "$psArgs -JsonPath `"$JsonPath`""
  }
  if ($DisableOutlook) {
    $psArgs = "$psArgs -DisableOutlook"
  }
  if ($OutlookAccount) {
    $psArgs = "$psArgs -OutlookAccount `"$OutlookAccount`""
  }
  $wshell = $null
  $shortcut = $null
  try {
    $wshell = New-Object -ComObject WScript.Shell
    $shortcut = $wshell.CreateShortcut($lnkPath)
    $shortcut.TargetPath = "powershell.exe"
    $shortcut.Arguments = $psArgs
    $shortcut.WorkingDirectory = Split-Path -Parent $scriptFullPath
    $shortcut.WindowStyle = 7
    $shortcut.Description = "NEXUS Desktop Bridge (OneNote + Outlook + Espejo GitHub en segundo plano)"
    $shortcut.Save()
  } finally {
    Release-ComObject $shortcut
    Release-ComObject $wshell
  }
  Write-Log "Inicio automatico instalado en: $lnkPath" "OK"

  $prevStopped = Stop-RunningBridgeInstances
  if ($prevStopped -gt 0) {
    Write-Log "Reiniciando puente activo ($prevStopped instancia(s) previa(s) detenida(s))..." "INFO"
  }
  try {
    $bgProc = Start-Process -FilePath "powershell.exe" -ArgumentList $psArgs -WorkingDirectory (Split-Path -Parent $scriptFullPath) -WindowStyle Hidden -PassThru
    Write-Log "Puente NEXUS iniciado ahora mismo en segundo plano (PID $($bgProc.Id)). Ya no necesitas esperar a reiniciar Windows." "OK"
  } catch {
    Write-Log "El puente arrancara al iniciar sesion en Windows (no se pudo lanzar proceso oculto inmediato: $($_.Exception.Message))." "WARN"
  }
  Write-Log "Puedes consultar la actividad en '$ResolvedLogPath' o quitar el autoarranque con -UninstallStartup." "INFO"
  exit 0
}

if ($Stop) {
  $stopped = Stop-RunningBridgeInstances
  if ($stopped -gt 0) {
    Write-Log "Detenido(s) $stopped proceso(s) del puente NEXUS." "OK"
  } else {
    Write-Log "No habia ningun proceso activo del puente NEXUS." "INFO"
  }
  exit 0
}

# ==================== ARRANQUE ====================
$oneNote = $null
$outlookCtx = $null
$outlookEnabled = -not [bool]$DisableOutlook
$githubMirrorCfg = Resolve-GitHubMirrorConfig -CliRepo $GitHubRepo -CliToken $GitHubToken -CliFilePath $GitHubFilePath -CliBranch $GitHubBranch -CliSyncSeconds $GitHubSyncSeconds `
  -BoundFilePath $PSBoundParameters.ContainsKey("GitHubFilePath") `
  -BoundBranch $PSBoundParameters.ContainsKey("GitHubBranch") `
  -BoundSyncSeconds $PSBoundParameters.ContainsKey("GitHubSyncSeconds")
$githubMirrorState = Load-GitHubMirrorState -Config $githubMirrorCfg

try {
  $resolvedPath = Find-NexusJsonFile -ExplicitPath $JsonPath
  Write-Log "NEXUS Desktop Bridge v3.8 (OneNote + Outlook + GitHub Mirror) iniciado (PID $PID)." "OK"
  Write-Log "Archivo JSON: $resolvedPath"
  Write-Log "Archivo log: $ResolvedLogPath"
  if ($null -ne $githubMirrorCfg) {
    Write-Log "Espejo GitHub activo: $($githubMirrorCfg.repo)/$($githubMirrorCfg.filePath) (comprobacion cada $($githubMirrorCfg.syncSeconds) s con ETag)." "OK"
  }
  Check-OneDriveConflictCopies -ResolvedJsonPath $resolvedPath

  try {
    $oneNote = Get-OneNoteCom
    Write-Log "OneNote Desktop COM conectado." "OK"
  } catch {
    Write-Log "Aviso OneNote COM: $($_.Exception.Message)" "WARN"
  }

  if ($outlookEnabled) {
    $outlookCtx = Get-OutlookCom
    if ($null -ne $outlookCtx) {
      Write-Log "Outlook Desktop COM conectado (v$($outlookCtx.version)). Ventana calendario: -$OutlookPastDays..+$OutlookFutureDays dias." "OK"
    } else {
      Write-Log "Outlook Desktop COM no disponible al iniciar (se reintentara automaticamente)." "WARN"
    }
  } else {
    Write-Log "Outlook Desktop COM desactivado por parametro -DisableOutlook." "INFO"
  }

  if ($null -eq $oneNote -and $null -eq $outlookCtx -and $null -eq $githubMirrorCfg) {
    Write-Log "Ni OneNote Desktop ni Outlook Desktop estan disponibles aun; el puente esperara y reconectara automaticamente." "WARN"
  }
} catch {
  $lineNum = if ($_.InvocationInfo) { $_.InvocationInfo.ScriptLineNumber } else { "?" }
  Write-Log "Error fatal al iniciar (linea $lineNum): $($_.Exception.Message)" "ERROR"
  throw
}

$lastTreeAt = [DateTime]::MinValue
$lastReqToken = ""
$lastTreeHash = ""
$lastOutlookAt = [DateTime]::MinValue
$lastOutlookReqToken = ""
$lastTodoPollAt = [DateTime]::MinValue

if ($Once) {
  try {
    if ($null -eq $oneNote -and $null -eq $outlookCtx -and $null -eq $githubMirrorCfg) {
      Write-Log "Ejecucion -Once omitida: abre OneNote Desktop u Outlook Desktop (o configura GitHub) antes de sincronizar." "WARN"
      exit 0
    }
    $preOnce = @{ needsPostPush = $false }
    if ($null -ne $githubMirrorCfg) {
      $preOnce = Invoke-GitHubMirrorPreCycle -ResolvedJsonPath $resolvedPath -Config $githubMirrorCfg -MirrorState $githubMirrorState -ForceCheck $true
    }
    if ($null -ne $oneNote -or $null -ne $outlookCtx) {
      Sync-Cycle -ResolvedJsonPath $resolvedPath -OneNote $oneNote -OutlookCtx $outlookCtx -OutlookEnabled $outlookEnabled `
        -LastTreeExportAt ([ref]$lastTreeAt) -LastRefreshToken ([ref]$lastReqToken) -LastTreeHash ([ref]$lastTreeHash) `
        -LastOutlookImportAt ([ref]$lastOutlookAt) -LastOutlookRefreshToken ([ref]$lastOutlookReqToken) -LastTodoPollAt ([ref]$lastTodoPollAt) `
        -TreeIntervalSec $TreeRefreshSeconds -OutlookImportIntervalSec $OutlookImportSeconds -TodoPollIntervalSec $OneNoteTodoPollSeconds -OutlookPastDays $OutlookPastDays -OutlookFutureDays $OutlookFutureDays `
        -ForceTree $true -ForceOutlookImport $true
    }
    if ($null -ne $githubMirrorCfg) {
      Invoke-GitHubMirrorPostCycle -ResolvedJsonPath $resolvedPath -Config $githubMirrorCfg -MirrorState $githubMirrorState -ForcePush ([bool]$preOnce.needsPostPush)
    }
  } catch {
    $lineNum = if ($_.InvocationInfo) { $_.InvocationInfo.ScriptLineNumber } else { "?" }
    Write-Log "Error en ejecucion -Once (linea $lineNum): $($_.Exception.Message)" "ERROR"
    throw
  } finally {
    Release-OutlookCtx $outlookCtx
    Release-ComObject $oneNote
  }
  exit 0
}

$ghWatchLabel = if ($null -ne $githubMirrorCfg) { "; Espejo GitHub cada $($githubMirrorCfg.syncSeconds) s" } else { "" }
Write-Log "Vigilando JSON cada $PollSeconds s (OneNote arbol cada $TreeRefreshSeconds s; To Do OneNote cada $OneNoteTodoPollSeconds s; Outlook entrante cada $OutlookImportSeconds s$ghWatchLabel; solo escribe si hay cambios). Pulsa Ctrl+C para detener."
$firstRun = $true
$outlookWasConnected = ($null -ne $outlookCtx)
while ($true) {
  try {
    if ($null -eq $oneNote) {
      try {
        $oneNote = Get-OneNoteCom
        if ($null -ne $oneNote) { Write-Log "OneNote Desktop COM reconectado." "OK" }
      } catch {}
    }
    if ($outlookEnabled) {
      if ($null -ne $outlookCtx -and -not (Test-OutlookComAlive -OutlookCtx $outlookCtx)) {
        Release-OutlookCtx $outlookCtx
        $outlookCtx = $null
        if ($outlookWasConnected) {
          Write-Log "Outlook Desktop COM desconectado (suspension o reinicio de Outlook) -> reconectando..." "WARN"
          $outlookWasConnected = $false
        }
      }
      if ($null -eq $outlookCtx) {
        $outlookCtx = Get-OutlookCom
        if ($null -ne $outlookCtx) {
          Write-Log "Outlook Desktop COM reconectado (v$($outlookCtx.version))." "OK"
          $outlookWasConnected = $true
        }
      }
    }

    $ghPre = @{ needsPostPush = $false }
    if ($null -ne $githubMirrorCfg) {
      try {
        $ghPre = Invoke-GitHubMirrorPreCycle -ResolvedJsonPath $resolvedPath -Config $githubMirrorCfg -MirrorState $githubMirrorState -ForceCheck $firstRun
      } catch {
        Write-Log "Aviso en lectura espejo GitHub: $($_.Exception.Message)" "WARN"
      }
    }

    Sync-Cycle -ResolvedJsonPath $resolvedPath -OneNote $oneNote -OutlookCtx $outlookCtx -OutlookEnabled $outlookEnabled `
      -LastTreeExportAt ([ref]$lastTreeAt) -LastRefreshToken ([ref]$lastReqToken) -LastTreeHash ([ref]$lastTreeHash) `
      -LastOutlookImportAt ([ref]$lastOutlookAt) -LastOutlookRefreshToken ([ref]$lastOutlookReqToken) -LastTodoPollAt ([ref]$lastTodoPollAt) `
      -TreeIntervalSec $TreeRefreshSeconds -OutlookImportIntervalSec $OutlookImportSeconds -TodoPollIntervalSec $OneNoteTodoPollSeconds -OutlookPastDays $OutlookPastDays -OutlookFutureDays $OutlookFutureDays `
      -ForceTree $firstRun -ForceOutlookImport $firstRun

    if ($null -ne $githubMirrorCfg) {
      try {
        Invoke-GitHubMirrorPostCycle -ResolvedJsonPath $resolvedPath -Config $githubMirrorCfg -MirrorState $githubMirrorState -ForcePush ([bool]$ghPre.needsPostPush)
      } catch {
        Write-Log "Aviso en subida espejo GitHub: $($_.Exception.Message)" "WARN"
      }
    }

    $firstRun = $false
  } catch {
    $lineNum = if ($_.InvocationInfo) { $_.InvocationInfo.ScriptLineNumber } else { "?" }
    $errMsg = $_.Exception.Message
    $isRpc = Test-TransientRpcError $_
    if ($isRpc) {
      Write-Log "COM desconectado tras suspension/reinicio ($errMsg) -> reconectando OneNote y Outlook..." "WARN"
      Release-ComObject $oneNote
      Release-OutlookCtx $outlookCtx
      $oneNote = $null
      $outlookCtx = $null
      $outlookWasConnected = $false
    } else {
      Write-Log "Error en ciclo de sincronizacion (linea $lineNum): $errMsg" "WARN"
      try {
        $stmt = if ($_.InvocationInfo) { ([string]$_.InvocationInfo.Line).Trim() } else { "" }
        $stk = ([string]$_.ScriptStackTrace -replace "\r?\n", " | ")
        Write-Log "  Detalle: instruccion='$stmt' pila=$stk" "WARN"
      } catch {}
    }
    if ($null -eq $oneNote) {
      try {
        $oneNote = Get-OneNoteCom
        if ($null -ne $oneNote -and $isRpc) {
          Write-Log "OneNote Desktop COM reconectado." "OK"
        }
      } catch { $oneNote = $null }
    }
    if ($outlookEnabled -and $null -eq $outlookCtx) {
      $outlookCtx = Get-OutlookCom
      if ($null -ne $outlookCtx) {
        Write-Log "Outlook Desktop COM reconectado (v$($outlookCtx.version))." "OK"
        $outlookWasConnected = $true
      }
    }
  }
  Start-Sleep -Seconds $PollSeconds
}
