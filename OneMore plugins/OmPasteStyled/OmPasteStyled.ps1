<#
.SYNOPSIS
    Applies a selected style preset to a temporary XML file, typically for formatting pasted content.

.DESCRIPTION
    This script processes a temporary XML file by applying formatting and style settings defined in a JSON style preset.
    It is designed to be called from a GUI selector or directly, and supports replacing or appending the page outline.
    The script reads the style preset, applies the formatting to the XML, and outputs the result for further use.

.PARAMETER TempXmlPath
    Path to the temporary XML file to be styled. (Required)

.PARAMETER StyleMap
    Path to the JSON file containing the style preset. (Required)

.PARAMETER Replace
    Switch to indicate if the page outline should be replaced instead of appended. (Optional)

.EXAMPLE
    .\\OmPasteStyled.ps1 -TempXmlPath 'C:\\Temp\\paste.xml' -StyleMap 'C:\\styles\\Default.json'
    Applies the 'Default' style preset to the specified XML file.

.NOTES
    Author: Michael Eibye
    Created: 17-08-2025
    Part of the OneMore plugin OmPasteStyled
#>

param(
  [Parameter(Mandatory=$true, Position=0)][string]$TempXmlPath,
  [Parameter()][switch]$Replace,
  [Parameter()][string]$StyleMap
)

$ErrorActionPreference = 'Stop'

function Get-ClipboardHtml {
  try {
    $html = Get-Clipboard -Format Html -ErrorAction Stop
    if ($null -ne $html -and $html.Trim()) { return $html }
  } catch {}
  try {
    $text = Get-Clipboard -Raw -ErrorAction Stop
    return $text
  } catch {
    throw 'Clipboard is not accessible or empty.'
  }
}

function Get-HtmlFragment([string]$html) {
  # CF_HTML includes StartFragment/EndFragment byte offsets.
  $sf = [regex]::Match($html, 'StartFragment:(\d+)')
  $ef = [regex]::Match($html, 'EndFragment:(\d+)')
  if ($sf.Success -and $ef.Success) {
    $start = [int]$sf.Groups[1].Value
    $end   = [int]$ef.Groups[1].Value
    if ($start -ge 0 -and $end -gt $start -and $end -le $html.Length) {
      return $html.Substring($start, $end - $start)
    }
  }
  return $html
}

function New-HtmlDoc([string]$html) {
  # Use MSHTML COM for tolerant parsing (present on Windows).
  $doc = New-Object -ComObject 'HTMLFILE'
  $doc.IHTMLDocument2_write($html)
  $doc.Close()
  return $doc
}

# Tag → role map (role drives the styling we emit)
$HtmlToRole = @{
  'h1'='Heading1'; 'h2'='Heading2'; 'h3'='Heading3';
  'h4'='Heading4'; 'h5'='Heading5'; 'h6'='Heading6';
  'p'='Paragraph'; 'pre'='Code'; 'code'='Code';
  'blockquote'='Quote'; 'li'='ListItem'
}

# Default formatting approximating OneNote built-ins (overridable via $StyleMap)
$RoleDefaults = [ordered]@{
  'Heading1'=@{ size=20.0; bold=$true }
  'Heading2'=@{ size=16.0; bold=$true }
  'Heading3'=@{ size=14.0; bold=$true }
  'Heading4'=@{ size=12.0; bold=$true }
  'Heading5'=@{ size=11.0; bold=$true }
  'Heading6'=@{ size=10.5; bold=$true }
  'Paragraph'=@{ size=11.0; bold=$false }
  'Code'=@{ size=10.5; bold=$false; font='Consolas' }
  'Quote'=@{ size=11.0; bold=$false }
  'ListItem'=@{ size=11.0; bold=$false }
}

# Optional: JSON style overrides, e.g. {"Heading1":{"size":22,"bold":true},"Code":{"font":"Cascadia Code"}}
if ($StyleMap -and (Test-Path -LiteralPath $StyleMap)) {
  try {
    $json = Get-Content -LiteralPath $StyleMap -Raw | ConvertFrom-Json
    foreach ($k in $json.PSObject.Properties.Name) {
      $RoleDefaults[$k] = @{
        size = [double]$json.$k.size
        bold = [bool]($json.$k.bold)
        font = $json.$k.font
      }
    }
  } catch {
    Write-Warning "Ignoring invalid style map JSON: $($_.Exception.Message)"
  }
}

# Load clipboard HTML → DOM
$htmlRaw = Get-ClipboardHtml
if (-not $htmlRaw) { throw 'Clipboard is empty.' }
$fragment = Get-HtmlFragment -html $htmlRaw
$doc = New-HtmlDoc -html $fragment

# Collect runs (document order, simple DFS)
$runs = New-Object System.Collections.Generic.List[object]
function Add-Run([string]$role,[string]$text){
  $t = ($text -replace '\s+',' ').Trim()
  if ($t) { $runs.Add([pscustomobject]@{Role=$role;Text=$t}) }
}
function Walk([object]$node){
  if ($null -ne $node.tagName) {
    $tag = ($node.tagName.ToString()).ToLowerInvariant()
    if ($HtmlToRole.ContainsKey($tag)) {
      $role = $HtmlToRole[$tag]
      $text = ($node.innerText | Out-String)
      if ($role -eq 'ListItem') {
        foreach ($line in ($text -split "[\r\n]+")) { Add-Run $role $line }
      } else {
        Add-Run $role $text
      }
    }
  }
  if ($node.childNodes) { foreach ($c in @($node.childNodes)) { Walk $c } }
}
Walk $doc.body
if ($runs.Count -eq 0 -and $doc.body -and $doc.body.innerText) { Add-Run 'Paragraph' ($doc.body.innerText) }

# Load OneNote page XML from OneMore
[xml]$xml = Get-Content -LiteralPath $TempXmlPath
$nsUri = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
$nsMgr = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$nsMgr.AddNamespace('one',$nsUri)

$page = $xml.DocumentElement; if (-not $page){ throw 'Invalid OneNote page XML.' }
$outline = $page.SelectSingleNode('//one:Outline',$nsMgr)
if (-not $outline){ $outline = $xml.CreateElement('Outline',$nsUri); [void]$page.AppendChild($outline) }
$children = $outline.SelectSingleNode('one:OEChildren',$nsMgr)
if (-not $children){ $children = $xml.CreateElement('OEChildren',$nsUri); [void]$outline.AppendChild($children) }
if ($Replace){ $children.RemoveAll() }

# Emit content
foreach ($r in $runs) {
  $oe = $xml.CreateElement('OE',$nsUri)

  $oeStyle = $xml.CreateElement('OEStyle',$nsUri)
  $style = if ($RoleDefaults.Contains($r.Role)) { $RoleDefaults[$r.Role] } else { $RoleDefaults['Paragraph'] }
  $oeStyle.SetAttribute('font-size', ([string]::Format([System.Globalization.CultureInfo]::InvariantCulture,'{0}pt',$style.size)))
  if ($style.bold) { $oeStyle.SetAttribute('font-weight','bold') }
  if ($style.ContainsKey('font') -and $style.font) { $oeStyle.SetAttribute('font-family',[string]$style.font) }
  if ($r.Role -eq 'Code') {
    $oeStyle.SetAttribute('border-color','#CCCCCC')
    $oeStyle.SetAttribute('border-left','2px solid #CCCCCC')
    $oeStyle.SetAttribute('background','#F7F7F7')
  }
  [void]$oe.AppendChild($oeStyle)

  if ($r.Role -eq 'ListItem') { $oe.SetAttribute('bullet','1') }

  $textNode = $xml.CreateElement('Text',$nsUri)
  $t = $xml.CreateElement('T',$nsUri)
  $t.SetAttribute('xml:space','preserve')
  $t.InnerText = [string]$r.Text
  [void]$textNode.AppendChild($t)
  [void]$oe.AppendChild($textNode)

  [void]$children.AppendChild($oe)
}

$xml.Save($TempXmlPath)
exit 0
