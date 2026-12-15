param(
  [Parameter(Mandatory=$true)][string]$Path,
  [Parameter(Mandatory=$true)][string]$OutFile
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
function Read-EntryText($name) {
  $e = $zip.Entries | Where-Object { $_.FullName -eq $name } | Select-Object -First 1
  if (-not $e) { return $null }
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
  try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}
function Get-ColLetters([string]$ref) {
  $m = [regex]::Match($ref, '^[A-Z]+')
  if ($m.Success) { return $m.Value } else { return '' }
}
$out = New-Object System.Text.StringBuilder
try {
  # shared strings
  $shared = @()
  $ssText = Read-EntryText 'xl/sharedStrings.xml'
  if ($ssText) {
    [xml]$ss = $ssText
    $ns = New-Object System.Xml.XmlNamespaceManager($ss.NameTable)
    $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    foreach ($si in $ss.SelectNodes('//x:si', $ns)) {
      $parts = @()
      foreach ($t in $si.SelectNodes('.//x:t', $ns)) { $parts += $t.InnerText }
      $shared += ($parts -join '')
    }
  }
  [void]$out.AppendLine("SHARED_STRINGS_COUNT: $($shared.Count)")
  # workbook sheets + rels
  [xml]$wb = Read-EntryText 'xl/workbook.xml'
  [xml]$rels = Read-EntryText 'xl/_rels/workbook.xml.rels'
  $relMap = @{}
  foreach ($r in $rels.Relationships.Relationship) { $relMap[$r.Id] = $r.Target }
  $wns = New-Object System.Xml.XmlNamespaceManager($wb.NameTable)
  $wns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $wns.AddNamespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
  foreach ($sheet in $wb.SelectNodes('//x:sheets/x:sheet', $wns)) {
    $name = $sheet.name
    $rid = $sheet.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $relMap[$rid]
    if ($target -like 'xl/*') { $entryName = $target }
    elseif ($target -like '/xl/*') { $entryName = $target.TrimStart('/') }
    else { $entryName = 'xl/' + $target }
    [void]$out.AppendLine('')
    [void]$out.AppendLine("===== SHEET: $name  ($entryName) =====")
    $xmlText = Read-EntryText $entryName
    if (-not $xmlText) { [void]$out.AppendLine('(missing)'); continue }
    [xml]$sx = $xmlText
    $ns = New-Object System.Xml.XmlNamespaceManager($sx.NameTable)
    $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $dim = $sx.SelectSingleNode('//x:dimension', $ns)
    if ($dim) { [void]$out.AppendLine("DIMENSION: $($dim.ref)") }
    $rowCount = 0
    foreach ($row in $sx.SelectNodes('//x:sheetData/x:row', $ns)) {
      $cells = @()
      foreach ($c in $row.SelectNodes('x:c', $ns)) {
        $ref = $c.r
        $t = $c.t
        $vNode = $c.SelectSingleNode('x:v', $ns)
        $fNode = $c.SelectSingleNode('x:f', $ns)
        $val = ''
        if ($t -eq 's' -and $vNode) {
          $idx = 0
          if ([int]::TryParse($vNode.InnerText, [ref]$idx) -and $idx -lt $shared.Count) { $val = $shared[$idx] } else { $val = $vNode.InnerText }
        } elseif ($t -eq 'inlineStr') {
          $parts = @()
          foreach ($tn in $c.SelectNodes('.//x:t', $ns)) { $parts += $tn.InnerText }
          $val = $parts -join ''
        } elseif ($vNode) {
          $val = $vNode.InnerText
        }
        if ($val -ne '' -or $fNode) {
          $label = if ($ref) { $ref } else { Get-ColLetters '' }
          if ($val -eq '' -and $fNode) { $val = '{=' + $fNode.InnerText + '}' }
          elseif ($fNode -and $t -ne 's') { $val = $val + ' {=' + $fNode.InnerText + '}' }
          $val = $val -replace "`r`n",' ' -replace "`n",' ' -replace "`t",' '
          $cells += "$label=$val"
        }
      }
      if ($cells.Count -gt 0) {
        $rowCount++
        [void]$out.AppendLine("R$($row.r): " + ($cells -join ' | '))
      }
    }
    [void]$out.AppendLine("NONEMPTY_ROWS: $rowCount")
  }
} finally { $zip.Dispose() }
Set-Content -Path $OutFile -Value $out.ToString() -Encoding UTF8
Write-Output "WROTE: $OutFile"
Write-Output ("LINES: " + (($out.ToString() -split "`n").Count))
