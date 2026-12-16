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
function Col-Index([string]$letters) {
  $n = 0
  foreach ($ch in $letters.ToCharArray()) { $n = $n * 26 + ([int][char]$ch - 64) }
  return $n - 1
}
$wanted = @('Exercise Bank','Session Schedule','Session Database','Technical Assessment','Load Plan','Program Levels','Home')
$result = [ordered]@{}
try {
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
  [xml]$wb = Read-EntryText 'xl/workbook.xml'
  [xml]$rels = Read-EntryText 'xl/_rels/workbook.xml.rels'
  $relMap = @{}
  foreach ($r in $rels.Relationships.Relationship) { $relMap[$r.Id] = $r.Target }
  $wns = New-Object System.Xml.XmlNamespaceManager($wb.NameTable)
  $wns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $wns.AddNamespace('r','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
  foreach ($sheet in $wb.SelectNodes('//x:sheets/x:sheet', $wns)) {
    $name = $sheet.name
    if ($wanted -notcontains $name) { continue }
    $rid = $sheet.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $relMap[$rid]
    if ($target -like 'xl/*') { $entryName = $target }
    elseif ($target -like '/xl/*') { $entryName = $target.TrimStart('/') }
    else { $entryName = 'xl/' + $target.TrimStart('/') }
    [xml]$sx = Read-EntryText $entryName
    $ns = New-Object System.Xml.XmlNamespaceManager($sx.NameTable)
    $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $rowsOut = @()
    foreach ($row in $sx.SelectNodes('//x:sheetData/x:row', $ns)) {
      $cells = @{}
      $maxIdx = -1
      foreach ($c in $row.SelectNodes('x:c', $ns)) {
        $ref = $c.r
        $m = [regex]::Match($ref, '^[A-Z]+')
        if (-not $m.Success) { continue }
        $idx = Col-Index $m.Value
        if ($idx -gt $maxIdx) { $maxIdx = $idx }
        $t = $c.t
        $vNode = $c.SelectSingleNode('x:v', $ns)
        $val = ''
        if ($t -eq 's' -and $vNode) {
          $si2 = 0
          if ([int]::TryParse($vNode.InnerText, [ref]$si2) -and $si2 -lt $shared.Count) { $val = $shared[$si2] } else { $val = $vNode.InnerText }
        } elseif ($t -eq 'inlineStr') {
          $parts = @()
          foreach ($tn in $c.SelectNodes('.//x:t', $ns)) { $parts += $tn.InnerText }
          $val = $parts -join ''
        } elseif ($vNode) {
          $val = $vNode.InnerText
        }
        $cells[$idx] = $val
      }
      if ($maxIdx -ge 0) {
        $arr = @()
        for ($i = 0; $i -le $maxIdx; $i++) {
          if ($cells.ContainsKey($i)) { $arr += [string]$cells[$i] } else { $arr += '' }
        }
        # skip fully empty rows
        $joined = ($arr -join '').Trim()
        if ($joined.Length -gt 0) { $rowsOut += ,$arr }
      }
    }
    $result[$name] = $rowsOut
    Write-Output "SHEET $name ROWS $($rowsOut.Count)"
  }
} finally { $zip.Dispose() }
$json = $result | ConvertTo-Json -Depth 10 -Compress
$js = "window.PROGRAM_DATA = $json;"
Set-Content -Path $OutFile -Value $js -Encoding UTF8
Write-Output "WROTE: $OutFile SIZE: $((Get-Item $OutFile).Length)"
