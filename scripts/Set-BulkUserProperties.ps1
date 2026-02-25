<#
.SYNOPSIS
    Bulk updates Entra ID (Azure AD) user properties from a CSV file.

.DESCRIPTION
    Reads a CSV file containing user principal names and properties to update,
    then applies changes to each user in Entra ID via Microsoft Graph.
    Supports WhatIf mode for dry runs and logs all results.

.PARAMETER CsvPath
    Path to the CSV file. Required columns: UserPrincipalName.
    Optional columns: DisplayName, Department, JobTitle, Manager, OfficeLocation,
    City, State, Country, CompanyName, MobilePhone, BusinessPhones.

.PARAMETER WhatIf
    Perform a dry run without making any changes.

.PARAMETER LogPath
    Path to write the operation log. Defaults to .\BulkUserUpdate-log.csv.

.EXAMPLE
    .\Set-BulkUserProperties.ps1 -CsvPath .\users.csv -WhatIf
    Preview what changes would be made without applying them.

.EXAMPLE
    .\Set-BulkUserProperties.ps1 -CsvPath .\users.csv -LogPath .\reports\update-log.csv
    Apply changes and log results.

.NOTES
    Author: Inventive HQ (https://inventivehq.com)
    Requires: Microsoft.Graph module and an active Graph connection with User.ReadWrite.All scope

    CSV template:
    UserPrincipalName,Department,JobTitle,Manager,OfficeLocation,City,State,Country,CompanyName
    user@contoso.com,Engineering,Software Engineer,manager@contoso.com,Building A,Seattle,WA,US,Contoso
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory = $true)]
    [string]$CsvPath,

    [Parameter()]
    [string]$LogPath = ".\BulkUserUpdate-log.csv"
)

$ErrorActionPreference = "Stop"

# Verify Graph connection
$graphContext = Get-MgContext
if ($null -eq $graphContext) {
    throw "Not connected to Microsoft Graph. Run Connect-M365Services.ps1 -ServiceName Graph first."
}

# Verify CSV exists
if (-not (Test-Path $CsvPath)) {
    throw "CSV file not found: $CsvPath"
}

$csvData = Import-Csv -Path $CsvPath

if ($csvData.Count -eq 0) {
    Write-Warning "CSV file is empty."
    return
}

# Validate required column
$columns = $csvData[0].PSObject.Properties.Name
if ("UserPrincipalName" -notin $columns) {
    throw "CSV must contain a 'UserPrincipalName' column."
}

# Supported property mappings (CSV column -> Graph parameter)
$propertyMap = @{
    "DisplayName"    = "DisplayName"
    "Department"     = "Department"
    "JobTitle"       = "JobTitle"
    "OfficeLocation" = "OfficeLocation"
    "City"           = "City"
    "State"          = "State"
    "Country"        = "Country"
    "CompanyName"    = "CompanyName"
    "MobilePhone"    = "MobilePhone"
    "BusinessPhones" = "BusinessPhones"
}

Write-Host "Processing $($csvData.Count) users from: $CsvPath" -ForegroundColor Cyan
if ($WhatIfPreference) {
    Write-Host "[WhatIf mode] No changes will be made.`n" -ForegroundColor Yellow
}

$log = @()
$successCount = 0
$failCount = 0
$skipCount = 0

foreach ($row in $csvData) {
    $upn = $row.UserPrincipalName.Trim()

    if ([string]::IsNullOrWhiteSpace($upn)) {
        Write-Warning "Skipping row with empty UserPrincipalName."
        $skipCount++
        continue
    }

    # Build the update parameters
    $updateParams = @{}
    foreach ($col in $columns) {
        if ($col -eq "UserPrincipalName" -or $col -eq "Manager") { continue }
        if ($propertyMap.ContainsKey($col) -and -not [string]::IsNullOrWhiteSpace($row.$col)) {
            $graphProp = $propertyMap[$col]
            $value = $row.$col.Trim()

            # BusinessPhones expects an array
            if ($graphProp -eq "BusinessPhones") {
                $updateParams[$graphProp] = @($value -split ";\s*")
            } else {
                $updateParams[$graphProp] = $value
            }
        }
    }

    $hasManager = ("Manager" -in $columns) -and -not [string]::IsNullOrWhiteSpace($row.Manager)

    if ($updateParams.Count -eq 0 -and -not $hasManager) {
        Write-Host "  [$upn] No properties to update. Skipping." -ForegroundColor Gray
        $skipCount++
        $log += [PSCustomObject]@{
            UserPrincipalName = $upn
            Status            = "Skipped"
            Detail            = "No properties to update"
        }
        continue
    }

    # Show what will change
    $changeList = ($updateParams.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ", "
    if ($hasManager) { $changeList += ", Manager=$($row.Manager.Trim())" }

    if ($PSCmdlet.ShouldProcess($upn, "Update properties: $changeList")) {
        try {
            # Update standard properties
            if ($updateParams.Count -gt 0) {
                Update-MgUser -UserId $upn @updateParams -ErrorAction Stop
            }

            # Update manager (separate API call)
            if ($hasManager) {
                $managerUpn = $row.Manager.Trim()
                $managerUser = Get-MgUser -UserId $managerUpn -ErrorAction Stop
                $managerRef = @{
                    "@odata.id" = "https://graph.microsoft.com/v1.0/users/$($managerUser.Id)"
                }
                Set-MgUserManagerByRef -UserId $upn -BodyParameter $managerRef -ErrorAction Stop
            }

            Write-Host "  [$upn] Updated: $changeList" -ForegroundColor Green
            $successCount++
            $log += [PSCustomObject]@{
                UserPrincipalName = $upn
                Status            = "Success"
                Detail            = $changeList
            }
        }
        catch {
            Write-Warning "  [$upn] Failed: $_"
            $failCount++
            $log += [PSCustomObject]@{
                UserPrincipalName = $upn
                Status            = "Failed"
                Detail            = $_.Exception.Message
            }
        }
    } else {
        Write-Host "  [$upn] Would update: $changeList" -ForegroundColor Yellow
        $log += [PSCustomObject]@{
            UserPrincipalName = $upn
            Status            = "WhatIf"
            Detail            = $changeList
        }
    }
}

# --- Summary ---
Write-Host "`n--- Summary ---" -ForegroundColor White
Write-Host "  Processed: $($csvData.Count)"
Write-Host "  Success:   $successCount" -ForegroundColor Green
Write-Host "  Failed:    $failCount" -ForegroundColor $(if ($failCount -gt 0) { "Red" } else { "Green" })
Write-Host "  Skipped:   $skipCount" -ForegroundColor Gray

# --- Log ---
if ($log.Count -gt 0) {
    $logDir = Split-Path -Path $LogPath -Parent
    if ($logDir -and -not (Test-Path $logDir)) {
        New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    }

    $log | Export-Csv -Path $LogPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nLog written to: $LogPath" -ForegroundColor Green
}
