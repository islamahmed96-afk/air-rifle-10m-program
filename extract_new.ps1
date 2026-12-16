param(
  [Parameter(Mandatory=$true)][string]$XlsxPath,
  [Parameter(Mandatory=$true)][string]$DocxPath,
  [Parameter(Mandatory=$true)][string]$OutXlsx,
  [Parameter(Mandatory=$true)][string]$OutDocx,
  [Parameter(Mandatory=$true)][string]$OutJson
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-ZipText($zip, $name) {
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
function Clean-Text([string]$s) {
  if ($null -eq $s) { return '' }
  $t = $s -replace "`r`n", ' ' -replace "`n", ' ' -replace "`t", ' '
  return $t.Trim()
}

# ===== XLSX =====
$zip = [System.IO.Compression.ZipFile]::OpenRead($XlsxPath)
$xlsxResult = [ordered]@{}
$sb = New-Object System.Text.StringBuilder
try {
  Write-Output "ZIP_ENTRIES:"
  $zip.Entries | ForEach-Object { Write-Output ("  " + $_.FullName + "  " + $_.Length) }
  $shared = @()
  $ssText = Read-ZipText $zip 'xl/sharedStrings.xml'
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
  [void]$sb.AppendLine("SHARED_STRINGS: $($shared.Count)")
  [xml]$wb = Read-ZipText $zip 'xl/workbook.xml'
  [xml]$rels = Read-ZipText $zip 'xl/_rels/workbook.xml.rels'
  $relMap = @{}
  foreach ($r in $rels.Relationships.Relationship) { $relMap[$r.Id] = $r.Target }
  $wns = New-Object System.Xml.XmlNamespaceManager($wb.NameTable)
  $wns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  foreach ($sheet in $wb.SelectNodes('//x:sheets/x:sheet', $wns)) {
    $name = $sheet.name
    $rid = $sheet.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $relMap[$rid]
    if ($target -like 'xl/*') { $entryName = $target }
    elseif ($target -like '/xl/*') { $entryName = $target.TrimStart('/') }
    else { $entryName = 'xl/' + $target.TrimStart('/') }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("===== SHEET: $name ($entryName) =====")
    $xmlText = Read-ZipText $zip $entryName
    if (-not $xmlText) { [void]$sb.AppendLine('(missing)'); $xlsxResult[$name] = @(); continue }
    [xml]$sx = $xmlText
    $ns = New-Object System.Xml.XmlNamespaceManager($sx.NameTable)
    $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $dim = $sx.SelectSingleNode('//x:dimension', $ns)
    if ($dim) { [void]$sb.AppendLine("DIMENSION: $($dim.ref)") }
    $rowsOut = @()
    foreach ($row in $sx.SelectNodes('//x:sheetData/x:row', $ns)) {
      $cells = @{}
      $maxIdx = -1
      $cellLabels = @()
      foreach ($c in $row.SelectNodes('x:c', $ns)) {
        $ref = $c.r
        $m = [regex]::Match($ref, '^[A-Z]+')
        if (-not $m.Success) { continue }
        $idx = Col-Index $m.Value
        if ($idx -gt $maxIdx) { $maxIdx = $idx }
        $t = $c.t
        $vNode = $c.SelectSingleNode('x:v', $ns)
        $fNode = $c.SelectSingleNode('x:f', $ns)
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
        if ($fNode -and $t -ne 's') { $val = $val + ' {=' + $fNode.InnerText + '}' }
        elseif ($fNode) { $val = $val + ' {=' + $fNode.InnerText + '}' }
        $cells[$idx] = (Clean-Text $val)
        if ((Clean-Text $val) -ne '') { $cellLabels += ("$ref=" + (Clean-Text $val)) }
      }
      if ($maxIdx -ge 0) {
        $arr = @()
        for ($i = 0; $i -le $maxIdx; $i++) {
          if ($cells.ContainsKey($i)) { $arr += [string]$cells[$i] } else { $arr += '' }
        }
        $joined = ($arr -join '').Trim()
        if ($joined.Length -gt 0) {
          $rowsOut += ,$arr
          [void]$sb.AppendLine("R$($row.r): " + ($cellLabels -join ' | '))
        }
      }
    }
    $xlsxResult[$name] = $rowsOut
    [void]$sb.AppendLine("ROWS: $($rowsOut.Count)")
  }
} finally { $zip.Dispose() }
Set-Content -Path $OutXlsx -Value $sb.ToString() -Encoding UTF8
Write-Output "WROTE_XLSX: $OutXlsx LINES: $(($sb.ToString() -split "`n").Count)"

# ===== DOCX =====
$zip2 = [System.IO.Compression.ZipFile]::OpenRead($DocxPath)
$sb2 = New-Object System.Text.StringBuilder
$paras = @()
$tablesOut = @()
try {
  Write-Output "DOCX_ENTRIES:"
  $zip2.Entries | ForEach-Object { Write-Output ("  " + $_.FullName + "  " + $_.Length) }
  $docText = Read-ZipText $zip2 'word/document.xml'
  [xml]$doc = $docText
  $ns2 = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $ns2.AddNamespace('w','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  $body = $doc.SelectSingleNode('//w:body', $ns2)

  function Para-Text($p, $nsx) {
    $parts = @()
    foreach ($n in $p.SelectNodes('.//w:t | .//w:tab | .//w:br', $nsx)) {
      if ($n.LocalName -eq 't') { $parts += $n.InnerText }
      elseif ($n.LocalName -eq 'tab') { $parts += "`t" }
      elseif ($n.LocalName -eq 'br') { $parts += ' ' }
    }
    return (($parts -join '') -replace '\s+', ' ').Trim()
  }
  function Para-Style($p, $nsx) {
    $st = $p.SelectSingleNode('./w:pPr/w:pStyle', $nsx)
    if ($st) {
      $v = $st.GetAttribute('val','http://schemas.openxmlformats.org/wordprocessingml/2006/main')
      if ($v) { return $v }
    }
    return ''
  }

  $idx = 0
  foreach ($child in $body.ChildNodes) {
    if ($child.LocalName -eq 'p') {
      $txt = Para-Text $child $ns2
      $style = Para-Style $child $ns2
      $idx++
      $paras += ,@($style, $txt)
      if ($txt -ne '') { [void]$sb2.AppendLine("P$idx [$style] $txt") }
    } elseif ($child.LocalName -eq 'tbl') {
      [void]$sb2.AppendLine('')
      [void]$sb2.AppendLine("===== TABLE =====")
      $tRows = @()
      $rIdx = 0
      foreach ($tr in $child.SelectNodes('./w:tr', $ns2)) {
        $rIdx++
        $cells = @()
        foreach ($tc in $tr.SelectNodes('./w:tc', $ns2)) {
          $cellParts = @()
          foreach ($pp in $tc.SelectNodes('./w:p', $ns2)) {
            $tt = Para-Text $pp $ns2
            if ($tt -ne '') { $cellParts += $tt }
          }
          $cells += (($cellParts -join ' / '))
        }
        $tRows += ,$cells
        [void]$sb2.AppendLine("TR$rIdx`: " + ($cells -join ' | '))
      }
      $tablesOut += ,$tRows
      [void]$sb2.AppendLine("END_TABLE rows=$rIdx")
      [void]$sb2.AppendLine('')
    }
  }
} finally { $zip2.Dispose() }
Set-Content -Path $OutDocx -Value $sb2.ToString() -Encoding UTF8
Write-Output "WROTE_DOCX: $OutDocx LINES: $(($sb2.ToString() -split "`n").Count) PARAS: $($paras.Count) TABLES: $($tablesOut.Count)"

# Combined JSON for later build
$combined = [ordered]@{
  xlsx = $xlsxResult
  docx_paragraphs = $paras
  docx_tables = $tablesOut
}
$json = $combined | ConvertTo-Json -Depth 20 -Compress
Set-Content -Path $OutJson -Value $json -Encoding UTF8
Write-Output "WROTE_JSON: $OutJson SIZE: $((Get-Item $OutJson).Length)"
