<#
.SYNOPSIS
    Verifies DNS records required for Microsoft 365 email and services.

.DESCRIPTION
    Checks MX, SPF, DKIM, DMARC, and Autodiscover DNS records for a domain.
    Tests connectivity to Exchange Online endpoints. Provides pass/fail/warning
    status for each check.

.PARAMETER Domain
    The domain name to check (e.g., contoso.com). Required.

.EXAMPLE
    .\Test-DNSConfiguration.ps1 -Domain contoso.com

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: PowerShell 5.1+ (uses Resolve-DnsName)
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Domain
)

$ErrorActionPreference = "Continue"

function Write-CheckResult {
    param(
        [string]$Check,
        [string]$Status,
        [string]$Detail
    )
    $color = switch ($Status) {
        "PASS"    { "Green" }
        "FAIL"    { "Red" }
        "WARNING" { "Yellow" }
        "INFO"    { "Cyan" }
        default   { "White" }
    }
    Write-Host "  [$Status] " -ForegroundColor $color -NoNewline
    Write-Host "$Check" -NoNewline
    if ($Detail) {
        Write-Host " - $Detail" -ForegroundColor Gray
    } else {
        Write-Host ""
    }
}

Write-Host "`nMicrosoft 365 DNS Configuration Check for: $Domain" -ForegroundColor Cyan
Write-Host ("=" * 60)

$results = @()

# --- MX Record ---
Write-Host "`n[MX Record]" -ForegroundColor White
try {
    $mxRecords = Resolve-DnsName -Name $Domain -Type MX -ErrorAction Stop

    if ($mxRecords) {
        $m365Mx = $mxRecords | Where-Object { $_.NameExchange -like "*.mail.protection.outlook.com" }

        if ($m365Mx) {
            Write-CheckResult -Check "MX Record" -Status "PASS" -Detail "Points to Exchange Online: $($m365Mx.NameExchange) (Priority: $($m365Mx.Preference))"
            $results += [PSCustomObject]@{ Check = "MX Record"; Status = "PASS"; Detail = $m365Mx.NameExchange }
        } else {
            $mxList = ($mxRecords | ForEach-Object { "$($_.NameExchange) (Pri: $($_.Preference))" }) -join ", "
            Write-CheckResult -Check "MX Record" -Status "WARNING" -Detail "MX does not point to Exchange Online. Current: $mxList"
            $results += [PSCustomObject]@{ Check = "MX Record"; Status = "WARNING"; Detail = $mxList }
        }
    }
} catch {
    Write-CheckResult -Check "MX Record" -Status "FAIL" -Detail "Could not resolve MX record: $_"
    $results += [PSCustomObject]@{ Check = "MX Record"; Status = "FAIL"; Detail = $_.Exception.Message }
}

# --- SPF Record ---
Write-Host "`n[SPF Record]" -ForegroundColor White
try {
    $txtRecords = Resolve-DnsName -Name $Domain -Type TXT -ErrorAction Stop
    $spfRecord = $txtRecords | Where-Object { $_.Strings -like "v=spf1*" }

    if ($spfRecord) {
        $spfText = $spfRecord.Strings -join ""

        if ($spfText -like "*include:spf.protection.outlook.com*") {
            Write-CheckResult -Check "SPF Record" -Status "PASS" -Detail $spfText
            $results += [PSCustomObject]@{ Check = "SPF Record"; Status = "PASS"; Detail = $spfText }
        } else {
            Write-CheckResult -Check "SPF Record" -Status "WARNING" -Detail "SPF exists but does not include spf.protection.outlook.com: $spfText"
            $results += [PSCustomObject]@{ Check = "SPF Record"; Status = "WARNING"; Detail = $spfText }
        }

        # Check for multiple SPF records (invalid)
        $spfCount = ($txtRecords | Where-Object { $_.Strings -like "v=spf1*" }).Count
        if ($spfCount -gt 1) {
            Write-CheckResult -Check "SPF Duplicate" -Status "FAIL" -Detail "Multiple SPF records found ($spfCount). Only one is allowed per RFC 7208."
            $results += [PSCustomObject]@{ Check = "SPF Duplicate"; Status = "FAIL"; Detail = "$spfCount records" }
        }
    } else {
        Write-CheckResult -Check "SPF Record" -Status "FAIL" -Detail "No SPF record found."
        $results += [PSCustomObject]@{ Check = "SPF Record"; Status = "FAIL"; Detail = "Not found" }
    }
} catch {
    Write-CheckResult -Check "SPF Record" -Status "FAIL" -Detail "Could not resolve TXT records: $_"
    $results += [PSCustomObject]@{ Check = "SPF Record"; Status = "FAIL"; Detail = $_.Exception.Message }
}

# --- DKIM Records ---
Write-Host "`n[DKIM Records]" -ForegroundColor White
$dkimSelectors = @("selector1", "selector2")

foreach ($selector in $dkimSelectors) {
    $dkimHost = "$selector._domainkey.$Domain"
    try {
        $dkimRecord = Resolve-DnsName -Name $dkimHost -Type CNAME -ErrorAction Stop

        if ($dkimRecord) {
            $target = $dkimRecord.NameHost
            if ($target -like "*._domainkey.*.onmicrosoft.com") {
                Write-CheckResult -Check "DKIM ($selector)" -Status "PASS" -Detail "CNAME -> $target"
                $results += [PSCustomObject]@{ Check = "DKIM ($selector)"; Status = "PASS"; Detail = $target }
            } else {
                Write-CheckResult -Check "DKIM ($selector)" -Status "WARNING" -Detail "CNAME exists but points to unexpected target: $target"
                $results += [PSCustomObject]@{ Check = "DKIM ($selector)"; Status = "WARNING"; Detail = $target }
            }
        }
    } catch {
        Write-CheckResult -Check "DKIM ($selector)" -Status "FAIL" -Detail "No CNAME record found at $dkimHost"
        $results += [PSCustomObject]@{ Check = "DKIM ($selector)"; Status = "FAIL"; Detail = "Not found" }
    }
}

# --- DMARC Record ---
Write-Host "`n[DMARC Record]" -ForegroundColor White
try {
    $dmarcHost = "_dmarc.$Domain"
    $dmarcRecords = Resolve-DnsName -Name $dmarcHost -Type TXT -ErrorAction Stop
    $dmarcRecord = $dmarcRecords | Where-Object { $_.Strings -like "v=DMARC1*" }

    if ($dmarcRecord) {
        $dmarcText = $dmarcRecord.Strings -join ""

        Write-CheckResult -Check "DMARC Record" -Status "PASS" -Detail $dmarcText

        # Check policy strength
        if ($dmarcText -match "p=none") {
            Write-CheckResult -Check "DMARC Policy" -Status "WARNING" -Detail "Policy is 'none' (monitoring only). Consider 'quarantine' or 'reject' for enforcement."
        } elseif ($dmarcText -match "p=quarantine") {
            Write-CheckResult -Check "DMARC Policy" -Status "INFO" -Detail "Policy is 'quarantine'. Consider upgrading to 'reject' for maximum protection."
        } elseif ($dmarcText -match "p=reject") {
            Write-CheckResult -Check "DMARC Policy" -Status "PASS" -Detail "Policy is 'reject' (strongest enforcement)."
        }

        $results += [PSCustomObject]@{ Check = "DMARC Record"; Status = "PASS"; Detail = $dmarcText }
    } else {
        Write-CheckResult -Check "DMARC Record" -Status "FAIL" -Detail "No DMARC record found at $dmarcHost"
        $results += [PSCustomObject]@{ Check = "DMARC Record"; Status = "FAIL"; Detail = "Not found" }
    }
} catch {
    Write-CheckResult -Check "DMARC Record" -Status "FAIL" -Detail "Could not resolve DMARC record: $_"
    $results += [PSCustomObject]@{ Check = "DMARC Record"; Status = "FAIL"; Detail = $_.Exception.Message }
}

# --- Autodiscover ---
Write-Host "`n[Autodiscover]" -ForegroundColor White
try {
    $autodiscoverHost = "autodiscover.$Domain"
    $autodiscoverRecord = Resolve-DnsName -Name $autodiscoverHost -Type CNAME -ErrorAction Stop

    if ($autodiscoverRecord) {
        $target = $autodiscoverRecord.NameHost
        if ($target -eq "autodiscover.outlook.com") {
            Write-CheckResult -Check "Autodiscover CNAME" -Status "PASS" -Detail "CNAME -> $target"
            $results += [PSCustomObject]@{ Check = "Autodiscover"; Status = "PASS"; Detail = $target }
        } else {
            Write-CheckResult -Check "Autodiscover CNAME" -Status "WARNING" -Detail "CNAME points to $target (expected autodiscover.outlook.com)"
            $results += [PSCustomObject]@{ Check = "Autodiscover"; Status = "WARNING"; Detail = $target }
        }
    }
} catch {
    Write-CheckResult -Check "Autodiscover CNAME" -Status "WARNING" -Detail "No CNAME found. Autodiscover may use SRV record or other method."
    $results += [PSCustomObject]@{ Check = "Autodiscover"; Status = "WARNING"; Detail = "No CNAME" }

    # Check for SRV record as fallback
    try {
        $srvRecord = Resolve-DnsName -Name "_autodiscover._tcp.$Domain" -Type SRV -ErrorAction Stop
        if ($srvRecord) {
            Write-CheckResult -Check "Autodiscover SRV" -Status "INFO" -Detail "SRV record found -> $($srvRecord.NameTarget):$($srvRecord.Port)"
        }
    } catch {
        # SRV not found either - that's okay, just informational
    }
}

# --- Exchange Online Connectivity ---
Write-Host "`n[Exchange Online Connectivity]" -ForegroundColor White
$endpoints = @(
    @{ Name = "Outlook (HTTPS)";    Host = "outlook.office365.com";    Port = 443 },
    @{ Name = "SMTP Relay";         Host = "smtp.office365.com";       Port = 587 },
    @{ Name = "Exchange Web Services"; Host = "outlook.office365.com"; Port = 443 }
)

foreach ($ep in $endpoints) {
    try {
        $connection = Test-NetConnection -ComputerName $ep.Host -Port $ep.Port -WarningAction SilentlyContinue
        if ($connection.TcpTestSucceeded) {
            Write-CheckResult -Check "$($ep.Name)" -Status "PASS" -Detail "$($ep.Host):$($ep.Port) reachable"
            $results += [PSCustomObject]@{ Check = $ep.Name; Status = "PASS"; Detail = "$($ep.Host):$($ep.Port)" }
        } else {
            Write-CheckResult -Check "$($ep.Name)" -Status "FAIL" -Detail "$($ep.Host):$($ep.Port) not reachable"
            $results += [PSCustomObject]@{ Check = $ep.Name; Status = "FAIL"; Detail = "$($ep.Host):$($ep.Port)" }
        }
    } catch {
        Write-CheckResult -Check "$($ep.Name)" -Status "FAIL" -Detail "Connection test failed: $_"
        $results += [PSCustomObject]@{ Check = $ep.Name; Status = "FAIL"; Detail = $_.Exception.Message }
    }
}

# --- Final Summary ---
$passCount    = ($results | Where-Object { $_.Status -eq "PASS" }).Count
$failCount    = ($results | Where-Object { $_.Status -eq "FAIL" }).Count
$warnCount    = ($results | Where-Object { $_.Status -eq "WARNING" }).Count

Write-Host "`n" + ("=" * 60)
Write-Host "Summary for $Domain" -ForegroundColor White
Write-Host "  Passed:   $passCount" -ForegroundColor Green
Write-Host "  Warnings: $warnCount" -ForegroundColor Yellow
Write-Host "  Failed:   $failCount" -ForegroundColor $(if ($failCount -gt 0) { "Red" } else { "Green" })

if ($failCount -eq 0 -and $warnCount -eq 0) {
    Write-Host "`nAll checks passed. DNS is properly configured for Microsoft 365." -ForegroundColor Green
} elseif ($failCount -eq 0) {
    Write-Host "`nNo critical issues found, but review warnings above." -ForegroundColor Yellow
} else {
    Write-Host "`nCritical issues found. Review the failed checks above." -ForegroundColor Red
}

Write-Host "`nDone." -ForegroundColor Cyan
