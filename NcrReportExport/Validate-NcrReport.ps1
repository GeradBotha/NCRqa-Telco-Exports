param(
    [Parameter(Mandatory = $true)]
    [string]$CsvPath
)

function Get-CollectionCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    (@($Value) | Measure-Object).Count
}

$rows = @(Import-Csv $CsvPath)
$fileName = [System.IO.Path]::GetFileName($CsvPath)

$validSOW = @(
    'Build Services',
    'Build Services - Layer 2 ISP',
    'Build Services - L2D Access',
    'Build Services - L2D Aggregation',
    'Build Services - L2D Transport',
    'Build Services - Fibre Subdivisions',
    'Build Services - M18s',
    'Co-location',
    'Target Audit MDU & ROWs',
    'Target Audit NGA Provisioning',
    'NGA Maintenance'
)

$expectedCounts = @{
    'Build Services' = 504
    'Build Services - Layer 2 ISP' = 154
    'Build Services - L2D Access' = 432
    'Build Services - L2D Aggregation' = 100
    'Build Services - L2D Transport' = 279
    'Build Services - Fibre Subdivisions' = 222
    'Build Services - M18s' = 371
    'Co-location' = 128
    'Target Audit MDU & ROWs' = 130
    'Target Audit NGA Provisioning' = 77
    'NGA Maintenance' = 128
}

$removeQuestions = @{
    'Target Audit MDU & ROWs' = @('110.098', '110.099')
    'NGA Maintenance' = @('5.005', '5.006')
}

$addQuestions = @{
    'Target Audit NGA Provisioning' = @('110.051')
    'Build Services - Layer 2 ISP' = @('14.007')
}

function Get-SearchKey($row) {
    $prop = $row.PSObject.Properties['Search Key']
    if ($null -ne $prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
        return [string]$prop.Value
    }
    return "$($row.'Job Number')-$($row.Question)"
}

Write-Host "=== NCR REPORT VALIDATION ==="
Write-Host "File: $fileName"
Write-Host "Rows: $(Get-CollectionCount $rows)"
Write-Host ""

# 1. Filename
Write-Host "--- Filename ---"
if ($fileName -match '^DWN_NCRDATA_D_(\d{8})_(\d{14})\.csv$') {
    $monthStart = $Matches[1]
    $generated = $Matches[2]
    Write-Host "PASS  Pattern matches DWN_NCRDATA_D_yyyyMMdd_yyyyMMddHHmmss"
    Write-Host "      Month start segment: $monthStart"
    Write-Host "      Generated segment:   $generated"
    if ($monthStart -notmatch '01$') {
        Write-Host "WARN  Month start date does not end in 01 (expected first day of month)"
    }
} else {
    Write-Host "FAIL  Filename does not match DWN_NCRDATA_D_yyyyMMdd_yyyyMMddHHmmss.csv"
}

# 2. Duplicate lines (SearchKey + Auditor matches flow dedup key)
Write-Host ""
Write-Host "--- Duplicate lines ---"
$dupesAuditor = @($rows | Group-Object { "$(Get-SearchKey $_)|$($_.Auditor)" } | Where-Object { $_.Count -gt 1 })
$extraAuditor = (@($dupesAuditor) | ForEach-Object { $_.Count - 1 } | Measure-Object -Sum).Sum
if ($null -eq $extraAuditor) { $extraAuditor = 0 }
Write-Host "Duplicate SearchKey+Auditor groups (flow removes these): $(Get-CollectionCount $dupesAuditor)"
Write-Host "Extra rows the flow would skip:                              $extraAuditor"

$dupesKey = @($rows | Group-Object { Get-SearchKey $_ } | Where-Object { $_.Count -gt 1 })
$extraKey = (@($dupesKey) | ForEach-Object { $_.Count - 1 } | Measure-Object -Sum).Sum
if ($null -eq $extraKey) { $extraKey = 0 }
Write-Host "Duplicate SearchKey-only groups (may include legitimate re-tests): $(Get-CollectionCount $dupesKey)"
Write-Host "Extra rows if deduping by SearchKey only:                            $extraKey"

if ((Get-CollectionCount $dupesAuditor) -gt 0) {
    Write-Host "Top SearchKey+Auditor duplicates:"
    $dupesAuditor | Sort-Object Count -Descending | Select-Object -First 8 | ForEach-Object {
        Write-Host "  $($_.Name) x$($_.Count)"
    }
}
if ((Get-CollectionCount $dupesKey) -gt (Get-CollectionCount $dupesAuditor)) {
    Write-Host "NOTE  SearchKey-only duplicates with different auditors may be legitimate re-tests."
}

# 3. Statement of Work names
Write-Host ""
Write-Host "--- Statement of Work titles ---"
$invalidSOW = @($rows | Where-Object { $_.'Statement of Work' -notin $validSOW } | Group-Object 'Statement of Work')
if ((Get-CollectionCount $invalidSOW) -eq 0) {
    Write-Host "PASS  All Statement of Work values match the approved list"
} else {
    Write-Host "FAIL  Invalid Statement of Work values found:"
    $invalidSOW | ForEach-Object { Write-Host "  $($_.Name) ($($_.Count) rows)" }
}

# 4. Question counts per job
Write-Host ""
Write-Host "--- Question counts per audit ---"
$jobGroups = $rows | Group-Object { "$($_.'Job Number')|$($_.'Statement of Work')" }
$wrongCount = @()
$inflated = @()
foreach ($g in $jobGroups) {
    $parts = $g.Name -split '\|', 2
    $job = $parts[0]; $sow = $parts[1]
    $uniqQ = Get-CollectionCount ($g.Group | Select-Object -ExpandProperty Question -Unique)
    $total = $g.Count
    if ($expectedCounts.ContainsKey($sow) -and $uniqQ -ne $expectedCounts[$sow]) {
        $wrongCount += [PSCustomObject]@{ Job = $job; SOW = $sow; Actual = $uniqQ; Expected = $expectedCounts[$sow] }
    }
    if ($total -gt $uniqQ) {
        $inflated += [PSCustomObject]@{ Job = $job; SOW = $sow; UniqueQ = $uniqQ; TotalRows = $total; Extra = ($total - $uniqQ) }
    }
}

if ((Get-CollectionCount $wrongCount) -eq 0) {
    Write-Host "PASS  All jobs have the expected unique question count for their SOW"
} else {
    Write-Host "FAIL  Jobs with wrong question count: $(Get-CollectionCount $wrongCount)"
    $wrongCount | Format-Table -AutoSize
}

if ((Get-CollectionCount $inflated) -gt 0) {
    Write-Host "WARN  Jobs with duplicate question rows (TotalRows > UniqueQ): $(Get-CollectionCount $inflated)"
    $inflated | Sort-Object Extra -Descending | Select-Object -First 10 | Format-Table -AutoSize
}

# 5. Known SOW question adjustments
Write-Host ""
Write-Host "--- Known SOW question adjustments ---"
foreach ($sow in $removeQuestions.Keys) {
    foreach ($q in $removeQuestions[$sow]) {
        $hits = @($rows | Where-Object { $_.'Statement of Work' -eq $sow -and $_.Question -eq $q })
        if ((Get-CollectionCount $hits) -gt 0) {
            Write-Host "FAIL  $sow should NOT contain question $q ($(Get-CollectionCount $hits) rows)"
        } else {
            Write-Host "PASS  $sow has no rows for removed question $q"
        }
    }
}
foreach ($sow in $addQuestions.Keys) {
    $jobs = @($rows | Where-Object { $_.'Statement of Work' -eq $sow } | Group-Object 'Job Number')
    if ((Get-CollectionCount $jobs) -eq 0) { continue }
    foreach ($q in $addQuestions[$sow]) {
        $missingJobs = @($jobs | Where-Object {
            -not ($_.Group | Where-Object { $_.Question -eq $q })
        })
        if ((Get-CollectionCount $missingJobs) -gt 0) {
            Write-Host "FAIL  $sow missing required question $q on $(Get-CollectionCount $missingJobs) job(s)"
        } else {
            Write-Host "PASS  $sow includes required question $q on all jobs"
        }
    }
}

Write-Host ""
Write-Host "=== VALIDATION COMPLETE ==="
