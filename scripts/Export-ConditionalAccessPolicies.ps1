<#
.SYNOPSIS
    Exports all Entra ID Conditional Access policies to JSON.

.DESCRIPTION
    Retrieves all Conditional Access policies and exports them as structured JSON
    files for documentation, backup, or compliance review. Includes policy state,
    conditions, grant controls, and session controls.

.PARAMETER OutputPath
    Directory path to export the JSON files. One file per policy plus a summary.
    Default: .\ConditionalAccessExport

.EXAMPLE
    .\Export-ConditionalAccessPolicies.ps1
    Exports all policies to .\ConditionalAccessExport\

.EXAMPLE
    .\Export-ConditionalAccessPolicies.ps1 -OutputPath C:\Reports\CA-Policies
    Exports all policies to the specified directory.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: Microsoft.Graph module with Policy.Read.All scope
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$OutputPath = ".\ConditionalAccessExport"
)

$ErrorActionPreference = "Stop"

# Verify Graph connection
$context = Get-MgContext
if ($null -eq $context) {
    throw "Not connected to Microsoft Graph. Run Connect-M365Services.ps1 -ServiceName Graph first."
}

# Ensure output directory exists
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}

Write-Host "Retrieving Conditional Access policies..." -ForegroundColor Cyan

$policies = Get-MgIdentityConditionalAccessPolicy -All

if ($policies.Count -eq 0) {
    Write-Host "No Conditional Access policies found." -ForegroundColor Yellow
    return
}

Write-Host "Found $($policies.Count) policies. Processing..." -ForegroundColor Cyan

# Helper to resolve user/group IDs to display names
function Resolve-Identity {
    param([string[]]$Ids, [string]$Type)

    $resolved = @()
    foreach ($id in $Ids) {
        try {
            if ($Type -eq "User") {
                $obj = Get-MgUser -UserId $id -Property DisplayName, UserPrincipalName -ErrorAction Stop
                $resolved += "$($obj.DisplayName) ($($obj.UserPrincipalName))"
            } elseif ($Type -eq "Group") {
                $obj = Get-MgGroup -GroupId $id -Property DisplayName -ErrorAction Stop
                $resolved += $obj.DisplayName
            } elseif ($Type -eq "ServicePrincipal") {
                $obj = Get-MgServicePrincipal -ServicePrincipalId $id -Property DisplayName -ErrorAction Stop
                $resolved += $obj.DisplayName
            } else {
                $resolved += $id
            }
        } catch {
            $resolved += "$id (unresolved)"
        }
    }
    return $resolved
}

$summary = @()

foreach ($policy in $policies) {
    Write-Host "  Exporting: $($policy.DisplayName)" -ForegroundColor Gray

    $conditions = $policy.Conditions
    $grantControls = $policy.GrantControls
    $sessionControls = $policy.SessionControls

    # Resolve included/excluded users
    $includedUsers = @()
    $excludedUsers = @()

    if ($conditions.Users.IncludeUsers) {
        $includedUsers = foreach ($u in $conditions.Users.IncludeUsers) {
            if ($u -eq "All" -or $u -eq "GuestsOrExternalUsers" -or $u -eq "None") { $u }
            else { (Resolve-Identity -Ids @($u) -Type "User") }
        }
    }
    if ($conditions.Users.ExcludeUsers) {
        $excludedUsers = foreach ($u in $conditions.Users.ExcludeUsers) {
            if ($u -eq "GuestsOrExternalUsers") { $u }
            else { (Resolve-Identity -Ids @($u) -Type "User") }
        }
    }

    # Resolve included/excluded groups
    $includedGroups = @()
    $excludedGroups = @()

    if ($conditions.Users.IncludeGroups) {
        $includedGroups = Resolve-Identity -Ids $conditions.Users.IncludeGroups -Type "Group"
    }
    if ($conditions.Users.ExcludeGroups) {
        $excludedGroups = Resolve-Identity -Ids $conditions.Users.ExcludeGroups -Type "Group"
    }

    # Build structured export
    $policyExport = [ordered]@{
        Id                = $policy.Id
        DisplayName       = $policy.DisplayName
        State             = $policy.State
        CreatedDateTime   = $policy.CreatedDateTime
        ModifiedDateTime  = $policy.ModifiedDateTime
        Conditions        = [ordered]@{
            Users = [ordered]@{
                IncludeUsers  = $includedUsers
                ExcludeUsers  = $excludedUsers
                IncludeGroups = $includedGroups
                ExcludeGroups = $excludedGroups
                IncludeRoles  = $conditions.Users.IncludeRoles
                ExcludeRoles  = $conditions.Users.ExcludeRoles
            }
            Applications = [ordered]@{
                IncludeApplications = $conditions.Applications.IncludeApplications
                ExcludeApplications = $conditions.Applications.ExcludeApplications
                IncludeUserActions  = $conditions.Applications.IncludeUserActions
            }
            Platforms = [ordered]@{
                IncludePlatforms = $conditions.Platforms.IncludePlatforms
                ExcludePlatforms = $conditions.Platforms.ExcludePlatforms
            }
            Locations = [ordered]@{
                IncludeLocations = $conditions.Locations.IncludeLocations
                ExcludeLocations = $conditions.Locations.ExcludeLocations
            }
            ClientAppTypes    = $conditions.ClientAppTypes
            SignInRiskLevels  = $conditions.SignInRiskLevels
            UserRiskLevels    = $conditions.UserRiskLevels
            DeviceFilter      = $conditions.Devices.DeviceFilter
        }
        GrantControls     = [ordered]@{
            Operator                       = $grantControls.Operator
            BuiltInControls                = $grantControls.BuiltInControls
            CustomAuthenticationFactors    = $grantControls.CustomAuthenticationFactors
            TermsOfUse                     = $grantControls.TermsOfUse
        }
        SessionControls   = [ordered]@{
            ApplicationEnforcedRestrictions = $sessionControls.ApplicationEnforcedRestrictions.IsEnabled
            CloudAppSecurity               = $sessionControls.CloudAppSecurity
            PersistentBrowser              = $sessionControls.PersistentBrowser
            SignInFrequency                = [ordered]@{
                Value = $sessionControls.SignInFrequency.Value
                Type  = $sessionControls.SignInFrequency.Type
                IsEnabled = $sessionControls.SignInFrequency.IsEnabled
            }
        }
    }

    # Export individual policy JSON
    $safeName = $policy.DisplayName -replace '[\\/:*?"<>|]', '_'
    $policyFile = Join-Path $OutputPath "$safeName.json"
    $policyExport | ConvertTo-Json -Depth 10 | Out-File -FilePath $policyFile -Encoding UTF8

    # Summary row
    $grantList = if ($grantControls.BuiltInControls) { $grantControls.BuiltInControls -join ", " } else { "None" }
    $summary += [PSCustomObject]@{
        PolicyName    = $policy.DisplayName
        State         = $policy.State
        IncludeUsers  = ($includedUsers -join "; ")
        IncludeGroups = ($includedGroups -join "; ")
        GrantControls = $grantList
        ClientApps    = ($conditions.ClientAppTypes -join ", ")
        Platforms     = if ($conditions.Platforms.IncludePlatforms) { $conditions.Platforms.IncludePlatforms -join ", " } else { "All" }
    }
}

# Export summary
$summaryFile = Join-Path $OutputPath "_PolicySummary.json"
$summary | ConvertTo-Json -Depth 5 | Out-File -FilePath $summaryFile -Encoding UTF8

$summaryCSV = Join-Path $OutputPath "_PolicySummary.csv"
$summary | Export-Csv -Path $summaryCSV -NoTypeInformation -Encoding UTF8

# --- Console summary ---
Write-Host "`n--- Conditional Access Policy Summary ---" -ForegroundColor White

$enabled     = ($policies | Where-Object { $_.State -eq "enabled" }).Count
$disabled    = ($policies | Where-Object { $_.State -eq "disabled" }).Count
$reportOnly  = ($policies | Where-Object { $_.State -eq "enabledForReportingButNotEnforced" }).Count

Write-Host "  Total policies:  $($policies.Count)"
Write-Host "  Enabled:         $enabled" -ForegroundColor Green
Write-Host "  Report-only:     $reportOnly" -ForegroundColor Yellow
Write-Host "  Disabled:        $disabled" -ForegroundColor Gray

$summary | Format-Table PolicyName, State, GrantControls, Platforms -AutoSize

Write-Host "`nExported to: $OutputPath" -ForegroundColor Green
Write-Host "  Individual policy files: $($policies.Count) JSON files"
Write-Host "  Summary: _PolicySummary.csv and _PolicySummary.json"
Write-Host "`nDone." -ForegroundColor Cyan
