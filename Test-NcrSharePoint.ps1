#Requires -Version 5.1

<#

.SYNOPSIS

  Test SharePoint/Graph connectivity for NCR export (loads 5 audit list items).

#>

param(

    [string]$UserEmail = 'gerad.botha3@downer.co.nz',

    [switch]$UseWebLogin

)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

$params = @{

    ReportMonth  = '2026-05'

    UserEmail    = $UserEmail

    ConnectOnly  = $true

    ForceReconnect = $true

}

if ($UseWebLogin) { $params['UseWebLogin'] = $true }

& (Join-Path $scriptDir 'Export-NcrReport.ps1') @params

