<#
.SYNOPSIS
    Generates a Microsoft 365 license usage report.

.DESCRIPTION
    Pulls all M365 license SKUs, maps them to friendly names, and reports on
    assigned vs. available counts. Identifies unlicensed users and optionally
    lists disabled service plans per user.

.PARAMETER OutputPath
    Path to export the report as CSV. If omitted, results are written to the console.

.PARAMETER IncludeDisabledPlans
    Include a breakdown of disabled service plans for each licensed user.

.EXAMPLE
    .\Get-M365LicenseReport.ps1
    Displays the license summary in the console.

.EXAMPLE
    .\Get-M365LicenseReport.ps1 -OutputPath .\reports\licenses.csv -IncludeDisabledPlans
    Exports a full license report with disabled service plans to CSV.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: Microsoft.Graph module and an active Graph connection (run Connect-M365Services.ps1 first)
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$OutputPath,

    [Parameter()]
    [switch]$IncludeDisabledPlans
)

$ErrorActionPreference = "Stop"

# Verify Graph connection
$context = Get-MgContext
if ($null -eq $context) {
    throw "Not connected to Microsoft Graph. Run Connect-M365Services.ps1 -ServiceName Graph first."
}

# --- Friendly name mapping for common SKUs ---
$skuFriendlyNames = @{
    "O365_BUSINESS_ESSENTIALS"       = "Microsoft 365 Business Basic"
    "O365_BUSINESS_PREMIUM"          = "Microsoft 365 Business Standard"
    "SPB"                            = "Microsoft 365 Business Premium"
    "ENTERPRISEPACK"                 = "Office 365 E3"
    "ENTERPRISEPREMIUM"              = "Office 365 E5"
    "SPE_E3"                         = "Microsoft 365 E3"
    "SPE_E5"                         = "Microsoft 365 E5"
    "SPE_F1"                         = "Microsoft 365 F3"
    "FLOW_FREE"                      = "Power Automate Free"
    "POWER_BI_STANDARD"              = "Power BI (Free)"
    "POWER_BI_PRO"                   = "Power BI Pro"
    "EXCHANGESTANDARD"               = "Exchange Online (Plan 1)"
    "EXCHANGEENTERPRISE"             = "Exchange Online (Plan 2)"
    "TEAMS_EXPLORATORY"              = "Microsoft Teams Exploratory"
    "STREAM"                         = "Microsoft Stream"
    "EMS"                            = "Enterprise Mobility + Security E3"
    "EMSPREMIUM"                     = "Enterprise Mobility + Security E5"
    "PROJECTPREMIUM"                 = "Project Plan 5"
    "VISIOCLIENT"                    = "Visio Plan 2"
    "ATP_ENTERPRISE"                 = "Microsoft Defender for Office 365 (Plan 1)"
    "THREAT_INTELLIGENCE"            = "Microsoft Defender for Office 365 (Plan 2)"
    "AAD_PREMIUM"                    = "Entra ID P1"
    "AAD_PREMIUM_P2"                 = "Entra ID P2"
    "INTUNE_A"                       = "Microsoft Intune Plan 1"
    "WIN_DEF_ATP"                    = "Microsoft Defender for Endpoint"
    "IDENTITY_THREAT_PROTECTION"     = "Microsoft 365 E5 Security"
    "INFORMATION_PROTECTION_COMPLIANCE" = "Microsoft 365 E5 Compliance"
}

# --- Pull subscribed SKUs ---
Write-Host "Retrieving license SKUs..." -ForegroundColor Cyan
$subscribedSkus = Get-MgSubscribedSku -All

$licenseSummary = foreach ($sku in $subscribedSkus) {
    $skuPartNumber = $sku.SkuPartNumber
    $friendlyName = if ($skuFriendlyNames.ContainsKey($skuPartNumber)) {
        $skuFriendlyNames[$skuPartNumber]
    } else {
        $skuPartNumber
    }

    [PSCustomObject]@{
        SkuPartNumber  = $skuPartNumber
        FriendlyName   = $friendlyName
        Total          = $sku.PrepaidUnits.Enabled
        Assigned       = $sku.ConsumedUnits
        Available      = $sku.PrepaidUnits.Enabled - $sku.ConsumedUnits
        Suspended      = $sku.PrepaidUnits.Suspended
        Warning        = $sku.PrepaidUnits.Warning
        SkuId          = $sku.SkuId
    }
}

Write-Host "`n--- License Summary ---" -ForegroundColor White
$licenseSummary | Format-Table FriendlyName, Total, Assigned, Available, Suspended -AutoSize

# --- Per-user license assignments ---
Write-Host "Retrieving user license assignments..." -ForegroundColor Cyan
$allUsers = Get-MgUser -All -Property Id, DisplayName, UserPrincipalName, AssignedLicenses, AccountEnabled

$userLicenseData = @()
$unlicensedUsers = @()

foreach ($user in $allUsers) {
    if ($user.AssignedLicenses.Count -eq 0) {
        $unlicensedUsers += [PSCustomObject]@{
            DisplayName       = $user.DisplayName
            UserPrincipalName = $user.UserPrincipalName
            AccountEnabled    = $user.AccountEnabled
        }
        continue
    }

    foreach ($license in $user.AssignedLicenses) {
        $matchingSku = $subscribedSkus | Where-Object { $_.SkuId -eq $license.SkuId }
        $skuPartNumber = if ($matchingSku) { $matchingSku.SkuPartNumber } else { $license.SkuId }
        $friendlyName = if ($skuFriendlyNames.ContainsKey($skuPartNumber)) {
            $skuFriendlyNames[$skuPartNumber]
        } else {
            $skuPartNumber
        }

        $row = [PSCustomObject]@{
            DisplayName       = $user.DisplayName
            UserPrincipalName = $user.UserPrincipalName
            AccountEnabled    = $user.AccountEnabled
            License           = $friendlyName
            SkuPartNumber     = $skuPartNumber
        }

        if ($IncludeDisabledPlans) {
            $disabledPlanIds = $license.DisabledPlans
            if ($disabledPlanIds.Count -gt 0 -and $matchingSku) {
                $disabledNames = foreach ($planId in $disabledPlanIds) {
                    $plan = $matchingSku.ServicePlans | Where-Object { $_.ServicePlanId -eq $planId }
                    if ($plan) { $plan.ServicePlanName } else { $planId }
                }
                $row | Add-Member -NotePropertyName "DisabledPlans" -NotePropertyValue ($disabledNames -join "; ")
            } else {
                $row | Add-Member -NotePropertyName "DisabledPlans" -NotePropertyValue ""
            }
        }

        $userLicenseData += $row
    }
}

# --- Unlicensed users ---
if ($unlicensedUsers.Count -gt 0) {
    Write-Host "`n--- Unlicensed Users ($($unlicensedUsers.Count)) ---" -ForegroundColor Yellow
    $unlicensedUsers | Format-Table DisplayName, UserPrincipalName, AccountEnabled -AutoSize
} else {
    Write-Host "`nAll users have at least one license assigned." -ForegroundColor Green
}

# --- Output ---
if ($OutputPath) {
    $dir = Split-Path -Path $OutputPath -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }

    $userLicenseData | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nLicense report exported to: $OutputPath" -ForegroundColor Green

    # Also export unlicensed users
    $unlicensedPath = $OutputPath -replace '\.csv$', '-unlicensed.csv'
    $unlicensedUsers | Export-Csv -Path $unlicensedPath -NoTypeInformation -Encoding UTF8
    Write-Host "Unlicensed users exported to: $unlicensedPath" -ForegroundColor Green
} else {
    Write-Host "`n--- User License Assignments ---" -ForegroundColor White
    $userLicenseData | Format-Table DisplayName, UserPrincipalName, License -AutoSize
}

Write-Host "`nDone. $($userLicenseData.Count) license assignments across $($allUsers.Count) users." -ForegroundColor Cyan
