#Requires -Version 5.1
# Read-only SharePoint probe wrapper (uses Export-NcrReport.ps1 Graph loaders)
param(
    [string[]]$ReportMonths = @('2026-05', '2026-06'),
    [string]$UserEmail = 'gerad.botha3@downer.co.nz'
)
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
& (Join-Path $scriptDir 'Export-NcrReport.ps1') -InvestigateNcrFields -InvestigateMonths $ReportMonths -UserEmail $UserEmail
