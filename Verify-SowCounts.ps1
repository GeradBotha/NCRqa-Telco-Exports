param(
    [string]$CsvPath = (Get-ChildItem (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'DWN_NCRDATA_D_202605*.csv') | Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName)
)

$expected = [ordered]@{
    'Build Services'                      = 504
    'Build Services - Layer 2 ISP'        = 154
    'Build Services - L2D Access'         = 432
    'Build Services - L2D Aggregation'    = 100
    'Build Services - L2D Transport'      = 279
    'Build Services - Fibre Subdivisions' = 222
    'Build Services - M18s'               = 371
    'Co-location'                         = 128
    'Target Audit MDU & ROWs'             = 130
    'Target Audit NGA Provisioning'       = 77
    'NGA Maintenance'                     = 128
}

function Get-CollectionCount($v) {
    if ($null -eq $v) { return 0 }
    if ($v -is [System.Collections.ICollection]) { return $v.Count }
    (@($v) | Measure-Object).Count
}

function Normalize-Job($job) {
    $j = [string]$job
    if ($j -match '^="(.+)"$') { return $Matches[1] }
    return $j
}

$rows = @(Import-Csv $CsvPath)
Write-Host "=== SOW Question Count Verification ==="
Write-Host "File: $([IO.Path]::GetFileName($CsvPath))"
Write-Host "Rows: $(Get-CollectionCount $rows)"
Write-Host ""

$jobGroups = @($rows | Group-Object {
    "{0}|{1}" -f (Normalize-Job $_.'Job Number'), [string]$_.'Statement of Work'
})

Write-Host "--- Per SOW: jobs vs expected question count ---"
Write-Host ("{0,-42} {1,6} {2,6} {3,6} {4,6}" -f 'Statement of Work', 'Jobs', 'OK', 'Wrong', 'Expected')
Write-Host ("-" * 74)

$allOk = $true
foreach ($sow in $expected.Keys) {
    $groups = @($jobGroups | Where-Object {
        $parts = $_.Name -split '\|', 2
        $parts[1] -eq $sow
    })
    $jobCount = Get-CollectionCount $groups
    $wrong = @()
    foreach ($g in $groups) {
        $uniq = Get-CollectionCount ($g.Group | Select-Object -ExpandProperty Question -Unique)
        if ($uniq -ne $expected[$sow]) {
            $job = (Normalize-Job ($g.Group[0].'Job Number'))
            $wrong += [PSCustomObject]@{ Job = $job; Actual = $uniq; Expected = $expected[$sow] }
        }
    }
    $wrongCount = Get-CollectionCount $wrong
    $ok = $jobCount - $wrongCount
    $status = if ($wrongCount -eq 0 -and $jobCount -gt 0) { 'PASS' } elseif ($jobCount -eq 0) { 'N/A ' } else { 'FAIL' }
    if ($wrongCount -gt 0) { $allOk = $false }
    Write-Host ("{0,-42} {1,6} {2,6} {3,6} {4,6}  {5}" -f $sow, $jobCount, $ok, $wrongCount, $expected[$sow], $status)
    if ($wrongCount -gt 0 -and $wrongCount -le 5) {
        $wrong | ForEach-Object { Write-Host ("    job {0}: {1} questions (expected {2})" -f $_.Job, $_.Actual, $_.Expected) }
    } elseif ($wrongCount -gt 5) {
        $wrong | Select-Object -First 3 | ForEach-Object { Write-Host ("    job {0}: {1} questions (expected {2})" -f $_.Job, $_.Actual, $_.Expected) }
        Write-Host ("    ... and {0} more jobs with wrong count" -f ($wrongCount - 3))
    }
}

Write-Host ""
Write-Host "--- Duplicate SearchKey+Auditor ---"
$dup = @($rows | Group-Object { "{0}|{1}" -f "$($_.'Job Number')-$($_.Question)", $_.Auditor } | Where-Object { $_.Count -gt 1 })
$extra = ($dup | ForEach-Object { $_.Count - 1 } | Measure-Object -Sum).Sum
Write-Host "Groups: $(Get-CollectionCount $dup)  Extra rows: $(if ($extra) { $extra } else { 0 })"

Write-Host ""
if ($allOk) { Write-Host "RESULT: All jobs match expected question counts for their SOW." }
else { Write-Host "RESULT: Some jobs still have wrong question counts (see above)." }
