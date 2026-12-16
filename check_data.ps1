$raw = Get-Content .\data.generated.js -Raw
Write-Output ('starts: ' + $raw.Substring(0,60))
$json = $raw -replace '^window\.PROGRAM_DATA = ','' -replace ';\s*$',''
$data = $json | ConvertFrom-Json
foreach ($k in $data.PSObject.Properties.Name) {
  $rows = $data.$k
  Write-Output ($k + ' -> ' + $rows.Count + ' rows; first row cols: ' + $rows[0].Count)
}
Write-Output '--- Exercise Bank idx2 ---'
$data.'Exercise Bank'[2] -join ' | '
Write-Output '--- Session Schedule idx2 ---'
$data.'Session Schedule'[2] -join ' | '
Write-Output '--- Session Database idx5 ---'
$data.'Session Database'[5] -join ' | '
Write-Output '--- Technical Assessment idx2 ---'
$data.'Technical Assessment'[2] -join ' | '
Write-Output '--- Load Plan idx10 ---'
$data.'Load Plan'[10] -join ' | '
