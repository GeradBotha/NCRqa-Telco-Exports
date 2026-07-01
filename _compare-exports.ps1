$oldPath = 'c:\Code\New folder\DWN_NCRDATA_D_20260429_20260604000625.csv'
$newPath = 'c:\Code\New folder\DWN_NCRDATA_D_20260501_20260701103121.csv'

function Get-Stats($path, $label) {
    Write-Host "=== $label ==="
    Write-Host "File: $([IO.Path]::GetFileName($path))"
    $rows = @(Import-Csv $path)
    Write-Host "Rows: $($rows.Count)"
    if ($rows[0].PSObject.Properties.Name -contains 'Search Key') {
        $dupAud = @($rows | Group-Object { "$($_.'Search Key')|$($_.Auditor)" } | Where-Object { $_.Count -gt 1 })
        Write-Host "Duplicate SearchKey+Auditor groups: $($dupAud.Count)"
        Write-Host "Extra duplicate rows: $(($dupAud | ForEach-Object { $_.Count - 1 } | Measure-Object -Sum).Sum)"
    }
    $emptyJob = @($rows | Where-Object { [string]::IsNullOrWhiteSpace($_.'Job Number') })
    Write-Host "Rows with empty Job Number: $($emptyJob.Count)"
    $validSOW = @(
        'Build Services','Build Services - Layer 2 ISP','Build Services - L2D Access',
        'Build Services - L2D Aggregation','Build Services - L2D Transport',
        'Build Services - Fibre Subdivisions','Build Services - M18s','Co-location',
        'Target Audit MDU & ROWs','Target Audit NGA Provisioning','NGA Maintenance'
    )
    $badSow = @($rows | Where-Object { $_.'Statement of Work' -notin $validSOW })
    Write-Host "Rows with invalid SOW: $($badSow.Count)"
    if ($badSow.Count -gt 0) {
        $badSow | Group-Object 'Statement of Work' | Select-Object -First 10 Name, Count | Format-Table -AutoSize
    }
    $topJobs = $rows | Group-Object 'Job Number' | Sort-Object Count -Descending | Select-Object -First 5 Name, Count
    Write-Host "Top jobs by row count:"
    $topJobs | Format-Table -AutoSize
    Write-Host ""
}

Get-Stats $oldPath 'OLD (client issue file base)'
Get-Stats $newPath 'NEW export'
