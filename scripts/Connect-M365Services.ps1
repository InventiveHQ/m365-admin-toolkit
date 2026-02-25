<#
.SYNOPSIS
    Connects to Microsoft 365 services (Exchange Online, Microsoft Graph, Microsoft Teams).

.DESCRIPTION
    Establishes authenticated connections to one or more Microsoft 365 services.
    Supports MFA authentication and validates each connection after establishing it.

.PARAMETER ServiceName
    The service(s) to connect to. Valid values: Exchange, Graph, Teams, All.
    Default: All.

.EXAMPLE
    .\Connect-M365Services.ps1 -ServiceName All
    Connects to Exchange Online, Microsoft Graph, and Microsoft Teams.

.EXAMPLE
    .\Connect-M365Services.ps1 -ServiceName Exchange
    Connects to Exchange Online only.

.EXAMPLE
    .\Connect-M365Services.ps1 -ServiceName Graph,Teams
    Connects to Microsoft Graph and Microsoft Teams.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: ExchangeOnlineManagement, Microsoft.Graph, MicrosoftTeams modules
#>

[CmdletBinding()]
param(
    [Parameter()]
    [ValidateSet("Exchange", "Graph", "Teams", "All")]
    [string[]]$ServiceName = "All"
)

$ErrorActionPreference = "Stop"

# Resolve "All" to the full list of services
if ($ServiceName -contains "All") {
    $ServiceName = @("Exchange", "Graph", "Teams")
}

$results = @{}

# --- Exchange Online ---
if ($ServiceName -contains "Exchange") {
    Write-Host "`n[Exchange Online] Connecting..." -ForegroundColor Cyan
    try {
        if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
            throw "ExchangeOnlineManagement module is not installed. Run: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
        }

        Import-Module ExchangeOnlineManagement -ErrorAction Stop
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop

        # Validate the connection
        $org = Get-OrganizationConfig -ErrorAction Stop
        Write-Host "[Exchange Online] Connected to: $($org.DisplayName)" -ForegroundColor Green
        $results["Exchange"] = $true
    }
    catch {
        Write-Warning "[Exchange Online] Connection failed: $_"
        $results["Exchange"] = $false
    }
}

# --- Microsoft Graph ---
if ($ServiceName -contains "Graph") {
    Write-Host "`n[Microsoft Graph] Connecting..." -ForegroundColor Cyan
    try {
        if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
            throw "Microsoft.Graph module is not installed. Run: Install-Module Microsoft.Graph -Scope CurrentUser"
        }

        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

        $scopes = @(
            "User.Read.All",
            "Group.Read.All",
            "Directory.Read.All",
            "DeviceManagementManagedDevices.Read.All",
            "Policy.Read.All",
            "Organization.Read.All"
        )

        Connect-MgGraph -Scopes $scopes -ErrorAction Stop

        # Validate the connection
        $context = Get-MgContext
        if ($null -eq $context) {
            throw "Graph connection established but no context returned."
        }
        Write-Host "[Microsoft Graph] Connected as: $($context.Account)" -ForegroundColor Green
        Write-Host "[Microsoft Graph] Scopes: $($context.Scopes -join ', ')" -ForegroundColor Gray
        $results["Graph"] = $true
    }
    catch {
        Write-Warning "[Microsoft Graph] Connection failed: $_"
        $results["Graph"] = $false
    }
}

# --- Microsoft Teams ---
if ($ServiceName -contains "Teams") {
    Write-Host "`n[Microsoft Teams] Connecting..." -ForegroundColor Cyan
    try {
        if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) {
            throw "MicrosoftTeams module is not installed. Run: Install-Module MicrosoftTeams -Scope CurrentUser"
        }

        Import-Module MicrosoftTeams -ErrorAction Stop
        Connect-MicrosoftTeams -ErrorAction Stop

        # Validate the connection
        $tenantInfo = Get-CsTenant -ErrorAction Stop
        Write-Host "[Microsoft Teams] Connected to tenant: $($tenantInfo.DisplayName)" -ForegroundColor Green
        $results["Teams"] = $true
    }
    catch {
        Write-Warning "[Microsoft Teams] Connection failed: $_"
        $results["Teams"] = $false
    }
}

# --- Summary ---
Write-Host "`n--- Connection Summary ---" -ForegroundColor White
foreach ($svc in $results.GetEnumerator()) {
    $status = if ($svc.Value) { "Connected" } else { "Failed" }
    $color  = if ($svc.Value) { "Green" } else { "Red" }
    Write-Host "  $($svc.Key): $status" -ForegroundColor $color
}

$failed = ($results.Values | Where-Object { $_ -eq $false }).Count
if ($failed -gt 0) {
    Write-Warning "`n$failed service(s) failed to connect. Check warnings above."
}
