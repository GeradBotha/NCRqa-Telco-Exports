#Requires -Version 5.1
<#
.SYNOPSIS
  Run the NCR monthly export with validation.

.EXAMPLE
  .\Run-NcrExport.ps1
  .\Run-NcrExport.ps1 -ReportMonth '2026-06'
  .\Run-NcrExport.ps1 -ReportMonth '2026-05' -UserEmail 'you@downer.co.nz'
#>
[CmdletBinding()]
param(
    [string]$ReportMonth = '2026-05',
    [string]$UserEmail,
    [string]$OutputPath,
    [switch]$NoValidate
)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptDir

$configPath = Join-Path $scriptDir 'NcrExport.config.ps1'
if (Test-Path $configPath) {
    . $configPath
}

if (-not $UserEmail -and $Script:NcrExportUserEmail) {
    $UserEmail = $Script:NcrExportUserEmail
}
if (-not $UserEmail) {
    $UserEmail = $env:USERNAME + '@downer.co.nz'
}

if (-not $OutputPath) {
    $OutputPath = $scriptDir
}

$exportParams = @{
    ReportMonth = $ReportMonth
    OutputPath  = $OutputPath
    UserEmail   = $UserEmail
}
if (-not $NoValidate) {
    $exportParams['Validate'] = $true
}

Write-Host "NCR export starting..."
Write-Host "  Month:  $ReportMonth"
Write-Host "  Output: $OutputPath"
Write-Host "  User:   $UserEmail"
Write-Host ""

& (Join-Path $scriptDir 'Export-NcrReport.ps1') @exportParams
