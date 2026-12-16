param([string]$JsonPath = "extracted_mental.json", [string]$OutFile = "mental_data.js")
$ErrorActionPreference = "Stop"
$j = Get-Content -Path $JsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
function Clean($s){ if($null -eq $s){''}else{([string]$s).Trim()} }
# Convert each sheet (array of rows, first 2 rows are title/notes, 3rd is header) into object with header + rows
$mental = @{}
foreach ($sheetName in $j.xlsx.PSObject.Properties.Name) {
  $rows = $j.xlsx.$sheetName
  # first non-empty row that contains '|' is header
  $header = $null; $data = @(); $started = $false
  foreach ($row in $rows) {
    $cells = @($row)
    $line = ($cells -join " | ")
    if (-not $started) {
      if ($line -match '\|' -and $line -notmatch 'العمود G' -and $line -notmatch 'أولاً:') { $header = $cells; $started = $true; continue }
      continue
    }
    if ($line.Trim() -eq '') { continue }
    $data += ,$cells
  }
  $mental[$sheetName] = @{ header = $header; rows = $data }
}
# Build JS
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("window.MENTAL_DATA = {")
foreach ($k in $mental.Keys) {
  $sh = $mental[$k]
  $hdrJson = ($sh.header | ForEach-Object { '"'+(Clean $_).Replace('\','\\').Replace('"','\"')+'"' }) -join ","
  [void]$sb.AppendLine("  `"$k`": {")
  [void]$sb.AppendLine("    header: [$hdrJson],")
  [void]$sb.AppendLine("    rows: [")
  foreach ($r in $sh.rows) {
    $cellsJson = ($r | ForEach-Object { '"'+(Clean $_).Replace('\','\\').Replace('"','\"').Replace("`n",'\n').Replace("`r",'')+'"' }) -join ","
    [void]$sb.AppendLine("      [$cellsJson],")
  }
  [void]$sb.AppendLine("    ]")
  [void]$sb.AppendLine("  },")
}
[void]$sb.AppendLine("};")
[System.IO.File]::WriteAllText((Join-Path (Get-Location) $OutFile), $sb.ToString(), [System.Text.Encoding]::UTF8)
Write-Output "WROTE $OutFile"