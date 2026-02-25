<#
.SYNOPSIS
    Generates a comprehensive Exchange Online mailbox report.

.DESCRIPTION
    Lists all mailboxes with size, item count, and last logon time. Identifies
    inactive mailboxes, shared mailboxes with delegates, forwarding rules, and
    mailboxes approaching their quota.

.PARAMETER InactiveDays
    Number of days without logon to consider a mailbox inactive. Default: 90.

.PARAMETER OutputPath
    Path to export the report as CSV. If omitted, results are written to the console.

.PARAMETER IncludeShared
    Include shared mailboxes in the report.

.EXAMPLE
    .\Get-MailboxReport.ps1
    Displays the mailbox report in the console (user mailboxes only).

.EXAMPLE
    .\Get-MailboxReport.ps1 -InactiveDays 60 -IncludeShared -OutputPath .\reports\mailboxes.csv
    Exports all mailboxes including shared, flagging those inactive for 60+ days.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: ExchangeOnlineManagement module and an active Exchange connection
#>

[CmdletBinding()]
param(
    [Parameter()]
    [int]$InactiveDays = 90,

    [Parameter()]
    [string]$OutputPath,

    [Parameter()]
    [switch]$IncludeShared
)

$ErrorActionPreference = "Stop"

# Verify Exchange connection
try {
    Get-OrganizationConfig -ErrorAction Stop | Out-Null
} catch {
    throw "Not connected to Exchange Online. Run Connect-M365Services.ps1 -ServiceName Exchange first."
}

$cutoffDate = (Get-Date).AddDays(-$InactiveDays)

# --- Retrieve mailboxes ---
Write-Host "Retrieving mailboxes..." -ForegroundColor Cyan

$recipientTypes = @("UserMailbox")
if ($IncludeShared) {
    $recipientTypes += "SharedMailbox"
}

$mailboxes = Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails $recipientTypes -Properties DisplayName, UserPrincipalName, RecipientTypeDetails, ForwardingSmtpAddress, ForwardingAddress, ProhibitSendQuota, IssueWarningQuota

Write-Host "Found $($mailboxes.Count) mailboxes. Retrieving statistics..." -ForegroundColor Cyan

$report = @()
$inactive = @()
$forwarding = @()
$nearQuota = @()

$i = 0
foreach ($mbx in $mailboxes) {
    $i++
    if ($i % 50 -eq 0) {
        Write-Host "  Processing $i of $($mailboxes.Count)..." -ForegroundColor Gray
    }

    # Get mailbox statistics
    try {
        $stats = Get-EXOMailboxStatistics -Identity $mbx.UserPrincipalName -ErrorAction Stop
    } catch {
        Write-Warning "Could not retrieve statistics for $($mbx.UserPrincipalName): $_"
        continue
    }

    # Parse sizes for comparison
    $totalSizeBytes = 0
    if ($stats.TotalItemSize -and $stats.TotalItemSize.Value) {
        $sizeString = $stats.TotalItemSize.Value.ToString()
        if ($sizeString -match "\(([0-9,]+) bytes\)") {
            $totalSizeBytes = [int64]($matches[1] -replace ",", "")
        }
    }

    $prohibitSendBytes = 0
    if ($mbx.ProhibitSendQuota -and $mbx.ProhibitSendQuota -ne "Unlimited") {
        $quotaString = $mbx.ProhibitSendQuota.ToString()
        if ($quotaString -match "\(([0-9,]+) bytes\)") {
            $prohibitSendBytes = [int64]($matches[1] -replace ",", "")
        }
    }

    $quotaPercentage = if ($prohibitSendBytes -gt 0) {
        [math]::Round(($totalSizeBytes / $prohibitSendBytes) * 100, 1)
    } else {
        0
    }

    $lastLogon = $stats.LastLogonTime
    $isInactive = ($null -eq $lastLogon) -or ($lastLogon -lt $cutoffDate)

    # Forwarding check
    $forwardTo = $null
    if ($mbx.ForwardingSmtpAddress) {
        $forwardTo = $mbx.ForwardingSmtpAddress -replace "smtp:", ""
    } elseif ($mbx.ForwardingAddress) {
        $forwardTo = $mbx.ForwardingAddress
    }

    $row = [PSCustomObject]@{
        DisplayName       = $mbx.DisplayName
        UserPrincipalName = $mbx.UserPrincipalName
        MailboxType       = $mbx.RecipientTypeDetails
        TotalItemSize     = if ($stats.TotalItemSize) { $stats.TotalItemSize.Value.ToString() } else { "N/A" }
        TotalSizeGB       = [math]::Round($totalSizeBytes / 1GB, 2)
        ItemCount         = $stats.ItemCount
        LastLogon         = $lastLogon
        IsInactive        = $isInactive
        ForwardingTo      = $forwardTo
        QuotaUsedPercent  = $quotaPercentage
        ProhibitSendQuota = $mbx.ProhibitSendQuota
    }

    $report += $row

    if ($isInactive) { $inactive += $row }
    if ($forwardTo) { $forwarding += $row }
    if ($quotaPercentage -ge 85) { $nearQuota += $row }
}

# --- Shared mailbox delegates ---
$sharedDelegates = @()
if ($IncludeShared) {
    Write-Host "Checking shared mailbox delegates..." -ForegroundColor Cyan
    $sharedMailboxes = $mailboxes | Where-Object { $_.RecipientTypeDetails -eq "SharedMailbox" }

    foreach ($shared in $sharedMailboxes) {
        try {
            $permissions = Get-EXOMailboxPermission -Identity $shared.UserPrincipalName -ErrorAction Stop |
                Where-Object { $_.User -ne "NT AUTHORITY\SELF" -and $_.IsInherited -eq $false }

            foreach ($perm in $permissions) {
                $sharedDelegates += [PSCustomObject]@{
                    SharedMailbox = $shared.DisplayName
                    MailboxUPN    = $shared.UserPrincipalName
                    Delegate      = $perm.User
                    AccessRights  = ($perm.AccessRights -join ", ")
                }
            }
        } catch {
            Write-Warning "Could not retrieve permissions for $($shared.UserPrincipalName): $_"
        }
    }
}

# --- Console summary ---
Write-Host "`n--- Mailbox Summary ---" -ForegroundColor White
Write-Host "  Total mailboxes:     $($report.Count)"
Write-Host "  Inactive ($InactiveDays+ days): $($inactive.Count)" -ForegroundColor $(if ($inactive.Count -gt 0) { "Yellow" } else { "Green" })
Write-Host "  With forwarding:     $($forwarding.Count)" -ForegroundColor $(if ($forwarding.Count -gt 0) { "Yellow" } else { "Green" })
Write-Host "  Near quota (85%+):   $($nearQuota.Count)" -ForegroundColor $(if ($nearQuota.Count -gt 0) { "Red" } else { "Green" })

if ($IncludeShared -and $sharedDelegates.Count -gt 0) {
    Write-Host "`n--- Shared Mailbox Delegates ---" -ForegroundColor White
    $sharedDelegates | Format-Table SharedMailbox, Delegate, AccessRights -AutoSize
}

if ($forwarding.Count -gt 0) {
    Write-Host "`n--- Mailboxes with Forwarding ---" -ForegroundColor Yellow
    $forwarding | Format-Table DisplayName, UserPrincipalName, ForwardingTo -AutoSize
}

if ($nearQuota.Count -gt 0) {
    Write-Host "`n--- Mailboxes Near Quota ---" -ForegroundColor Red
    $nearQuota | Format-Table DisplayName, TotalSizeGB, QuotaUsedPercent, ProhibitSendQuota -AutoSize
}

# --- Export ---
if ($OutputPath) {
    $dir = Split-Path -Path $OutputPath -Parent
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }

    $report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nMailbox report exported to: $OutputPath" -ForegroundColor Green

    if ($IncludeShared -and $sharedDelegates.Count -gt 0) {
        $delegatePath = $OutputPath -replace '\.csv$', '-delegates.csv'
        $sharedDelegates | Export-Csv -Path $delegatePath -NoTypeInformation -Encoding UTF8
        Write-Host "Shared mailbox delegates exported to: $delegatePath" -ForegroundColor Green
    }
} else {
    $report | Format-Table DisplayName, MailboxType, TotalSizeGB, ItemCount, LastLogon, IsInactive -AutoSize
}

Write-Host "`nDone." -ForegroundColor Cyan
