<#
.SYNOPSIS
    Generates a Microsoft Teams inventory and health report.

.DESCRIPTION
    Lists all Teams with owner count, member count, and channel count. Identifies
    orphaned Teams (no owners), reports guest users, and shows creation dates.

.PARAMETER IncludeGuests
    Include a detailed list of guest users across all Teams.

.PARAMETER OutputPath
    Path to export the report as CSV. If omitted, results are written to the console.

.EXAMPLE
    .\Get-TeamsReport.ps1
    Displays the Teams report in the console.

.EXAMPLE
    .\Get-TeamsReport.ps1 -IncludeGuests -OutputPath .\reports\teams.csv
    Exports the Teams report with guest user details.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: MicrosoftTeams module and an active Teams connection
#>

[CmdletBinding()]
param(
    [Parameter()]
    [switch]$IncludeGuests,

    [Parameter()]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"

# Verify Teams connection
try {
    Get-CsTenant -ErrorAction Stop | Out-Null
} catch {
    throw "Not connected to Microsoft Teams. Run Connect-M365Services.ps1 -ServiceName Teams first."
}

Write-Host "Retrieving all Teams..." -ForegroundColor Cyan
$allTeams = Get-Team

if ($allTeams.Count -eq 0) {
    Write-Host "No Teams found in the tenant." -ForegroundColor Yellow
    return
}

Write-Host "Found $($allTeams.Count) Teams. Gathering details..." -ForegroundColor Cyan

$report = @()
$orphanedTeams = @()
$guestReport = @()

$i = 0
foreach ($team in $allTeams) {
    $i++
    if ($i % 25 -eq 0) {
        Write-Host "  Processing $i of $($allTeams.Count)..." -ForegroundColor Gray
    }

    # Get team members
    try {
        $members = Get-TeamUser -GroupId $team.GroupId -ErrorAction Stop
    } catch {
        Write-Warning "Could not retrieve members for '$($team.DisplayName)': $_"
        $members = @()
    }

    $owners  = $members | Where-Object { $_.Role -eq "Owner" }
    $guests  = $members | Where-Object { $_.Role -eq "Guest" }
    $regularMembers = $members | Where-Object { $_.Role -eq "Member" }

    # Get channels
    try {
        $channels = Get-TeamChannel -GroupId $team.GroupId -ErrorAction Stop
    } catch {
        Write-Warning "Could not retrieve channels for '$($team.DisplayName)': $_"
        $channels = @()
    }

    $isOrphaned = ($owners.Count -eq 0)

    $row = [PSCustomObject]@{
        DisplayName   = $team.DisplayName
        Description   = $team.Description
        Visibility    = $team.Visibility
        GroupId       = $team.GroupId
        OwnerCount    = $owners.Count
        MemberCount   = $regularMembers.Count
        GuestCount    = $guests.Count
        ChannelCount  = $channels.Count
        IsOrphaned    = $isOrphaned
        Archived      = $team.Archived
    }

    $report += $row

    if ($isOrphaned) {
        $orphanedTeams += $row
    }

    # Guest details
    if ($IncludeGuests -and $guests.Count -gt 0) {
        foreach ($guest in $guests) {
            $guestReport += [PSCustomObject]@{
                TeamName = $team.DisplayName
                GroupId  = $team.GroupId
                GuestName = $guest.Name
                GuestUPN  = $guest.User
            }
        }
    }
}

# --- Console summary ---
Write-Host "`n--- Teams Summary ---" -ForegroundColor White
Write-Host "  Total Teams:     $($report.Count)"
Write-Host "  Orphaned (no owners): $($orphanedTeams.Count)" -ForegroundColor $(if ($orphanedTeams.Count -gt 0) { "Red" } else { "Green" })

$totalGuests = ($report | Measure-Object -Property GuestCount -Sum).Sum
Write-Host "  Total guest users:    $totalGuests" -ForegroundColor $(if ($totalGuests -gt 0) { "Yellow" } else { "Green" })

$archivedCount = ($report | Where-Object { $_.Archived -eq $true }).Count
Write-Host "  Archived Teams:       $archivedCount" -ForegroundColor Gray

# Orphaned teams detail
if ($orphanedTeams.Count -gt 0) {
    Write-Host "`n--- Orphaned Teams (No Owners) ---" -ForegroundColor Red
    $orphanedTeams | Format-Table DisplayName, MemberCount, GuestCount, ChannelCount -AutoSize
}

# Guest detail
if ($IncludeGuests -and $guestReport.Count -gt 0) {
    Write-Host "`n--- Guest Users Across Teams ---" -ForegroundColor Yellow
    $guestReport | Format-Table TeamName, GuestName, GuestUPN -AutoSize
}

# --- Export ---
if ($OutputPath) {
    $dir = Split-Path -Path $OutputPath -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }

    $report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nTeams report exported to: $OutputPath" -ForegroundColor Green

    if ($IncludeGuests -and $guestReport.Count -gt 0) {
        $guestPath = $OutputPath -replace '\.csv$', '-guests.csv'
        $guestReport | Export-Csv -Path $guestPath -NoTypeInformation -Encoding UTF8
        Write-Host "Guest report exported to: $guestPath" -ForegroundColor Green
    }
} else {
    $report | Format-Table DisplayName, Visibility, OwnerCount, MemberCount, GuestCount, ChannelCount, IsOrphaned -AutoSize
}

Write-Host "`nDone." -ForegroundColor Cyan
