<#
.SYNOPSIS
    Generates an Intune managed device compliance and health report.

.DESCRIPTION
    Lists all Intune-managed devices with compliance status, OS version distribution,
    stale check-in detection, and encryption status.

.PARAMETER StaleDays
    Number of days since last check-in to consider a device stale. Default: 30.

.PARAMETER OutputPath
    Path to export the report as CSV. If omitted, results are written to the console.

.EXAMPLE
    .\Get-IntuneDeviceReport.ps1
    Displays the device report in the console.

.EXAMPLE
    .\Get-IntuneDeviceReport.ps1 -StaleDays 14 -OutputPath .\reports\devices.csv
    Exports device report flagging devices with no check-in in 14+ days.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: Microsoft.Graph module with DeviceManagementManagedDevices.Read.All scope
#>

[CmdletBinding()]
param(
    [Parameter()]
    [int]$StaleDays = 30,

    [Parameter()]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"

# Verify Graph connection
$context = Get-MgContext
if ($null -eq $context) {
    throw "Not connected to Microsoft Graph. Run Connect-M365Services.ps1 -ServiceName Graph first."
}

$staleCutoff = (Get-Date).AddDays(-$StaleDays)

Write-Host "Retrieving Intune managed devices..." -ForegroundColor Cyan

$devices = Get-MgDeviceManagementManagedDevice -All -Property `
    DeviceName, UserDisplayName, UserPrincipalName, OperatingSystem, OsVersion, `
    ComplianceState, LastSyncDateTime, IsEncrypted, Manufacturer, Model, `
    SerialNumber, ManagedDeviceOwnerType, EnrolledDateTime, Id

if ($devices.Count -eq 0) {
    Write-Host "No Intune managed devices found." -ForegroundColor Yellow
    return
}

Write-Host "Found $($devices.Count) managed devices. Processing..." -ForegroundColor Cyan

$report = @()
$staleDevices = @()
$nonCompliant = @()
$unencrypted = @()

foreach ($device in $devices) {
    $lastSync = $device.LastSyncDateTime
    $isStale = ($null -eq $lastSync) -or ($lastSync -lt $staleCutoff)

    $row = [PSCustomObject]@{
        DeviceName         = $device.DeviceName
        UserDisplayName    = $device.UserDisplayName
        UserPrincipalName  = $device.UserPrincipalName
        OperatingSystem    = $device.OperatingSystem
        OsVersion          = $device.OsVersion
        ComplianceState    = $device.ComplianceState
        LastSyncDateTime   = $lastSync
        IsStale            = $isStale
        DaysSinceSync      = if ($lastSync) { [math]::Round(((Get-Date) - $lastSync).TotalDays, 0) } else { "Never" }
        IsEncrypted        = $device.IsEncrypted
        Manufacturer       = $device.Manufacturer
        Model              = $device.Model
        SerialNumber       = $device.SerialNumber
        OwnerType          = $device.ManagedDeviceOwnerType
        EnrolledDateTime   = $device.EnrolledDateTime
    }

    $report += $row

    if ($isStale) { $staleDevices += $row }
    if ($device.ComplianceState -ne "compliant") { $nonCompliant += $row }
    if ($device.IsEncrypted -eq $false) { $unencrypted += $row }
}

# --- OS Distribution ---
Write-Host "`n--- OS Distribution ---" -ForegroundColor White
$osGroups = $report | Group-Object -Property OperatingSystem | Sort-Object Count -Descending
foreach ($os in $osGroups) {
    $pct = [math]::Round(($os.Count / $report.Count) * 100, 1)
    Write-Host "  $($os.Name): $($os.Count) ($pct%)"
}

# OS version breakdown
Write-Host "`n--- OS Version Breakdown ---" -ForegroundColor White
$versionGroups = $report | Group-Object -Property OperatingSystem, OsVersion | Sort-Object Count -Descending | Select-Object -First 15
foreach ($ver in $versionGroups) {
    Write-Host "  $($ver.Name): $($ver.Count)"
}

# --- Compliance Summary ---
Write-Host "`n--- Compliance Summary ---" -ForegroundColor White
$complianceGroups = $report | Group-Object -Property ComplianceState
foreach ($state in $complianceGroups) {
    $color = switch ($state.Name) {
        "compliant"    { "Green" }
        "noncompliant" { "Red" }
        "unknown"      { "Yellow" }
        default        { "Gray" }
    }
    Write-Host "  $($state.Name): $($state.Count)" -ForegroundColor $color
}

# --- Stale Devices ---
Write-Host "`n--- Device Health ---" -ForegroundColor White
Write-Host "  Total devices:         $($report.Count)"
Write-Host "  Stale ($StaleDays+ days):     $($staleDevices.Count)" -ForegroundColor $(if ($staleDevices.Count -gt 0) { "Yellow" } else { "Green" })
Write-Host "  Non-compliant:         $($nonCompliant.Count)" -ForegroundColor $(if ($nonCompliant.Count -gt 0) { "Red" } else { "Green" })
Write-Host "  Not encrypted:         $($unencrypted.Count)" -ForegroundColor $(if ($unencrypted.Count -gt 0) { "Red" } else { "Green" })

if ($staleDevices.Count -gt 0 -and $staleDevices.Count -le 20) {
    Write-Host "`n--- Stale Devices ---" -ForegroundColor Yellow
    $staleDevices | Sort-Object DaysSinceSync -Descending |
        Format-Table DeviceName, UserDisplayName, OperatingSystem, DaysSinceSync, ComplianceState -AutoSize
}

if ($unencrypted.Count -gt 0 -and $unencrypted.Count -le 20) {
    Write-Host "`n--- Unencrypted Devices ---" -ForegroundColor Red
    $unencrypted | Format-Table DeviceName, UserDisplayName, OperatingSystem, OsVersion, ComplianceState -AutoSize
}

# --- Ownership breakdown ---
Write-Host "`n--- Device Ownership ---" -ForegroundColor White
$ownerGroups = $report | Group-Object -Property OwnerType
foreach ($owner in $ownerGroups) {
    Write-Host "  $($owner.Name): $($owner.Count)"
}

# --- Export ---
if ($OutputPath) {
    $dir = Split-Path -Path $OutputPath -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }

    $report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nDevice report exported to: $OutputPath" -ForegroundColor Green
} else {
    Write-Host "`n--- All Devices ---" -ForegroundColor White
    $report | Format-Table DeviceName, UserDisplayName, OperatingSystem, OsVersion, ComplianceState, IsStale, IsEncrypted -AutoSize
}

Write-Host "`nDone." -ForegroundColor Cyan
