$newPath = 'c:\Code\New folder\DWN_NCRDATA_D_20260501_20260701103121.csv'
$rows = Import-Csv $newPath
Write-Host "Rows: $($rows.Count)"

$dup = $rows | Group-Object { "$($_.'Search Key')|$($_.Auditor)" } | Where-Object { $_.Count -gt 1 }
Write-Host "Dup SK+Aud: $($dup.Count) groups, extra $(($dup|%{ $_.Count-1}|Measure -Sum).Sum)"

$job = $rows | Where-Object { $_.'Job Number' -like '*260409000000*' }
Write-Host "Job 260409000000 rows: $($job.Count) unique Q: $(($job|Select -Expand Question -Unique).Count)"

$bad = $rows | Where-Object { $_.'Job Number' -match '260306500080' }
Write-Host "Job 260306500080 rows: $($bad.Count)"

$empty = ($rows | Where-Object { [string]::IsNullOrWhiteSpace($_.'Job Number') }).Count
Write-Host "Empty job rows: $empty"

$expected = 504+154+432+100+279+222+371+128+130+77+128
Write-Host "Sum of max expected per SOW type (not realistic total): $expected"
