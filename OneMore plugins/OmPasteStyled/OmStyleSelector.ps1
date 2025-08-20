<#
.SYNOPSIS
    Displays a GUI for selecting a style preset to apply to a temporary XML file.

.DESCRIPTION
    This script presents a Windows Forms interface for choosing a style preset (stored as JSON files)
    and optionally whether to replace or append the page outline in the target XML file.
    It resolves the style directory, seeds default presets if none exist, and invokes OmPasteStyled.ps1
    with the selected options. Intended for use in workflows that require formatting pasted content
    with user-selectable style presets.

.PARAMETER TempXmlPath
    Path to the temporary XML file to be styled. (Required)

.PARAMETER Replace
    Switch to indicate if the page outline should be replaced instead of appended. (Optional)

.PARAMETER StyleDir
    Directory containing style preset JSON files. If not specified, defaults to a sibling 'styles'
    folder or %APPDATA%\OneMore\OmPasteStyled\styles. (Optional)

.EXAMPLE
    .\\OmStyleSelector.ps1 -TempXmlPath 'C:\\Temp\\paste.xml'
    Launches the style selector GUI for the specified XML file.

.NOTES
    Author: [Your Name]
    Created: [Date]
    Part of the OneMore
#>

param(
  [Parameter(Mandatory=$true, Position=0)][string]$TempXmlPath,
  [switch]$Replace,
  [string]$StyleDir
)

$ErrorActionPreference = 'Stop'

# Resolve style directory (default to sibling \styles, then %APPDATA%\OneMore\OmPasteStyled\styles)
if (-not $StyleDir) {
  $c1 = Join-Path $PSScriptRoot 'styles'
  $c2 = Join-Path $env:APPDATA 'OneMore\OmPasteStyled\styles'
  if (Test-Path $c1) { $StyleDir = $c1 }
  elseif (Test-Path $c2) { $StyleDir = $c2 }
  else { $StyleDir = $c1 }
}
if (-not (Test-Path -LiteralPath $StyleDir)) { [void](New-Item -ItemType Directory -Path $StyleDir) }

# Seed a few presets if none exist yet
$presets = Get-ChildItem -LiteralPath $StyleDir -Filter *.json -File -ErrorAction SilentlyContinue
if (-not $presets) {
  $default = @{ Heading1=@{size=20;bold=$true}; Heading2=@{size=16;bold=$true}; Paragraph=@{size=11;bold=$false}; Code=@{size=10.5;bold=$false;font='Consolas'} } | ConvertTo-Json -Depth 4
  $readable = @{ Heading1=@{size=22;bold=$true}; Heading2=@{size=18;bold=$true}; Paragraph=@{size=12;bold=$false}; Code=@{size=11;bold=$false;font='Cascadia Code'} } | ConvertTo-Json -Depth 4
  $compact = @{ Heading1=@{size=18;bold=$true}; Heading2=@{size=14;bold=$true}; Paragraph=@{size=10;bold=$false}; Code=@{size=10;bold=$false;font='Consolas'} } | ConvertTo-Json -Depth 4
  Set-Content -LiteralPath (Join-Path $StyleDir 'Default.json') -Value $default -Encoding UTF8
  Set-Content -LiteralPath (Join-Path $StyleDir 'Readable.json') -Value $readable -Encoding UTF8
  Set-Content -LiteralPath (Join-Path $StyleDir 'Compact.json') -Value $compact -Encoding UTF8
  $presets = Get-ChildItem -LiteralPath $StyleDir -Filter *.json -File
}

# --- UI (WinForms) ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$form = New-Object Windows.Forms.Form
$form.Text = 'Choose a style preset'
$form.StartPosition = 'CenterScreen'
$form.Size = New-Object Drawing.Size(480,420)
$form.Topmost = $true

$list = New-Object Windows.Forms.ListBox
$list.Location = New-Object Drawing.Point(12,12)
$list.Size = New-Object Drawing.Size(440,300)
$list.Anchor = 'Top,Left,Right,Bottom'
$list.DisplayMember = 'Name'
$list.Sorted = $true
foreach ($p in $presets) { [void]$list.Items.Add($p) }
if ($list.Items.Count -gt 0) { $list.SelectedIndex = 0 }

$chkReplace = New-Object Windows.Forms.CheckBox
$chkReplace.Text = 'Replace page outline (instead of append)'
$chkReplace.Location = New-Object Drawing.Point(12,320)
$chkReplace.AutoSize = $true
$chkReplace.Checked = [bool]$Replace

$btnOK = New-Object Windows.Forms.Button
$btnOK.Text = 'OK'
$btnOK.Location = New-Object Drawing.Point(272,350)
$btnOK.DialogResult = [Windows.Forms.DialogResult]::OK

$btnCancel = New-Object Windows.Forms.Button
$btnCancel.Text = 'Cancel'
$btnCancel.Location = New-Object Drawing.Point(360,350)
$btnCancel.DialogResult = [Windows.Forms.DialogResult]::Cancel

$form.AcceptButton = $btnOK
$form.CancelButton = $btnCancel
$form.Controls.AddRange(@($list,$chkReplace,$btnOK,$btnCancel))

$result = $form.ShowDialog()
if ($result -ne [Windows.Forms.DialogResult]::OK -or -not $list.SelectedItem) {
  Write-Host 'Cancelled.'
  exit 1
}

$selected = [System.IO.FileInfo]$list.SelectedItem
$doReplace = $chkReplace.Checked

# Locate the paste script (must live next to this selector)
$paste = Join-Path $PSScriptRoot 'OmPasteStyled.ps1'
if (-not (Test-Path -LiteralPath $paste)) {
  [void][System.Windows.Forms.MessageBox]::Show("Missing OmPasteStyled.ps1 next to this selector.`r`nLooked for:`r`n$paste",'Error','OK','Error')
  exit 2
}

# Invoke the paste script in-process (faster, simpler)
$psParams = @{ TempXmlPath = $TempXmlPath; StyleMap = $selected.FullName }
if ($doReplace) { $psParams['Replace'] = $true }

& $paste @psParams
exit $LASTEXITCODE
