$path = 'c:\Code\New folder\DWN_NCRDATA_D_20260501_20260701103121.csv'
$lines = Select-String -Path $path -Pattern '3733979' | ForEach-Object { $_.Line }
$questions = [System.Collections.Generic.HashSet[string]]::new()
foreach ($line in $lines) {
    if ($line -match '=""(\d+)""","([^"]+)"') {
        [void]$questions.Add($Matches[2])
    }
}
Write-Host "Job 3733979: $($lines.Count) rows, $($questions.Count) unique questions (expected 154 for Layer 2 ISP)"

$lines2 = Select-String -Path $path -Pattern '260409385246' | ForEach-Object { $_.Line }
$q2 = [System.Collections.Generic.HashSet[string]]::new()
foreach ($line in $lines2) {
    if ($line -match '=""(\d+)""","([^"]+)"') {
        [void]$q2.Add($Matches[2])
    }
}
Write-Host "Job 260409385246: $($lines2.Count) rows, $($q2.Count) unique questions (expected 77 for NGA Provisioning)"

$bad = Select-String -Path $path -Pattern '^"Downer",,' | Measure-Object
Write-Host "Empty job rows: $($bad.Count)"
