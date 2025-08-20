# OmQuickPaste.ps1 — Quick Switch, no UI
# Usage in OneMore → Plugins
#   Command:  powershell.exe
#   Arguments: -NoProfile -ExecutionPolicy Bypass -File "C:\\Path\\OmQuickPaste.ps1" "$temp"
#   Optional:  -Preset Readable   (or a full path to a .json)
#              -Replace           (overwrite outline instead of appending)
#              -StyleDir "C:\\Path\\styles" (where presets live)

param(
  [Parameter(Mandatory=$true, Position=0)][string]$TempXmlPath,
  [switch]$Replace,
  [string]$Preset,
  [string]$StyleDir
)

$ErrorActionPreference = 'Stop'

# Resolve style dir; prefer local \styles next to this script, else roaming AppData.
if (-not $StyleDir) {
  $c1 = Join-Path $PSScriptRoot 'styles'
  $c2 = Join-Path $env:APPDATA 'OneMore\OmPasteStyled\styles'
  if (Test-Path $c1) { $StyleDir = $c1 }
  elseif (Test-Path $c2) { $StyleDir = $c2 }
  else { $StyleDir = $c1 }
}
if (-not (Test-Path -LiteralPath $StyleDir)) { [void](New-Item -ItemType Directory -Path $StyleDir) }

# Config folder to remember last-used preset
$ConfigRoot = Join-Path $env:APPDATA 'OneMore\OmPasteStyled'
if (-not (Test-Path -LiteralPath $ConfigRoot)) { [void](New-Item -ItemType Directory -Path $ConfigRoot) }
$LastFile = Join-Path $ConfigRoot 'last.txt'

function Resolve-PresetFile([string]$Preset,[string]$StyleDir,[string]$LastFile){
  # 1) Explicit preset argument
  if ($Preset) {
    if (Test-Path -LiteralPath $Preset) { return (Resolve-Path -LiteralPath $Preset).Path }
    $name = $Preset
    if (-not $name.EndsWith('.json',[System.StringComparison]::OrdinalIgnoreCase)) { $name = "$name.json" }
    $candidate = Join-Path $StyleDir $name
    if (Test-Path -LiteralPath $candidate) { return (Resolve-Path -LiteralPath $candidate).Path }
  }
  # 2) Last-used file
  if (Test-Path -LiteralPath $LastFile) {
    try {
      $p = Get-Content -LiteralPath $LastFile -Raw
      if ($p -and (Test-Path -LiteralPath $p)) { return (Resolve-Path -LiteralPath $p).Path }
    } catch {}
  }
  # 3) Default.json or first .json in style dir
  $def = Join-Path $StyleDir 'Default.json'
  if (Test-Path -LiteralPath $def) { return (Resolve-Path -LiteralPath $def).Path }
  $first = Get-ChildItem -LiteralPath $StyleDir -Filter *.json -File -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($first) { return $first.FullName }
  return $null
}

# Seed some presets if folder is empty
if (-not (Get-ChildItem -LiteralPath $StyleDir -Filter *.json -File -ErrorAction SilentlyContinue)) {
  $default = @{ Heading1=@{size=20;bold=$true}; Heading2=@{size=16;bold=$true}; Paragraph=@{size=11;bold=$false}; Code=@{size=10.5;bold=$false;font='Consolas'} } | ConvertTo-Json -Depth 4
  $readable = @{ Heading1=@{size=22;bold=$true}; Heading2=@{size=18;bold=$true}; Paragraph=@{size=12;bold=$false}; Code=@{size=11;bold=$false;font='Cascadia Code'} } | ConvertTo-Json -Depth 4
  $compact = @{ Heading1=@{size=18;bold=$true}; Heading2=@{size=14;bold=$true}; Paragraph=@{size=10;bold=$false}; Code=@{size=10;bold=$false;font='Consolas'} } | ConvertTo-Json -Depth 4
  Set-Content -LiteralPath (Join-Path $StyleDir 'Default.json') -Value $default -Encoding UTF8
  Set-Content -LiteralPath (Join-Path $StyleDir 'Readable.json') -Value $readable -Encoding UTF8
  Set-Content -LiteralPath (Join-Path $StyleDir 'Compact.json') -Value $compact -Encoding UTF8
}

$presetPath = Resolve-PresetFile -Preset $Preset -StyleDir $StyleDir -LastFile $LastFile
if (-not $presetPath) {
  Write-Error "No style presets found in '$StyleDir' and no last-used preset stored. Create a preset JSON or run the selector first."
  exit 3
}

# Locate the paste script next to this Quick Switch
$paste = Join-Path $PSScriptRoot 'OmPasteStyled.ps1'
if (-not (Test-Path -LiteralPath $paste)) {
  Write-Error "Missing OmPasteStyled.ps1 next to OmQuickPaste.ps1. Looked for: $paste"
  exit 2
}

# Invoke paste script
$psParams = @{ TempXmlPath = $TempXmlPath; StyleMap = $presetPath }
if ($Replace) { $psParams['Replace'] = $true }

& $paste @psParams
$code = $LASTEXITCODE

# Persist last-used preset on success or when explicitly specified
if ($code -eq 0) {
  try { Set-Content -LiteralPath $LastFile -Value $presetPath -Encoding UTF8 } catch {}
}

exit $code
