# Microsoft 365 Admin Quick Reference

Common PowerShell commands for daily Microsoft 365 administration.

---

## Module Installation

```powershell
# Install all required modules
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module Microsoft.Graph -Scope CurrentUser
Install-Module MicrosoftTeams -Scope CurrentUser

# Update modules
Update-Module ExchangeOnlineManagement
Update-Module Microsoft.Graph
Update-Module MicrosoftTeams
```

---

## Connecting to Services

```powershell
# Exchange Online
Connect-ExchangeOnline

# Microsoft Graph (with common scopes)
Connect-MgGraph -Scopes "User.Read.All", "Group.Read.All", "Directory.Read.All"

# Microsoft Teams
Connect-MicrosoftTeams

# Disconnect when done
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
Disconnect-MicrosoftTeams
```

---

## Exchange Online Commands

### Mailbox Management

```powershell
# List all user mailboxes
Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox

# Get mailbox size and item count
Get-EXOMailboxStatistics -Identity user@contoso.com | Select DisplayName, TotalItemSize, ItemCount

# Get all shared mailboxes
Get-EXOMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited

# Convert user mailbox to shared
Set-Mailbox -Identity user@contoso.com -Type Shared

# Grant full access to a shared mailbox
Add-MailboxPermission -Identity shared@contoso.com -User admin@contoso.com -AccessRights FullAccess -InheritanceType All

# Grant send-as permission
Add-RecipientPermission -Identity shared@contoso.com -Trustee admin@contoso.com -AccessRights SendAs -Confirm:$false

# Check mailbox forwarding
Get-Mailbox -ResultSize Unlimited | Where-Object { $_.ForwardingSmtpAddress -ne $null } | Select DisplayName, ForwardingSmtpAddress

# Set mailbox forwarding
Set-Mailbox -Identity user@contoso.com -ForwardingSmtpAddress "external@example.com" -DeliverToMailboxAndForward $true

# Remove forwarding
Set-Mailbox -Identity user@contoso.com -ForwardingSmtpAddress $null

# Set out-of-office
Set-MailboxAutoReplyConfiguration -Identity user@contoso.com -AutoReplyState Enabled -InternalMessage "I'm out of office" -ExternalMessage "I'm out of office"
```

### Distribution Groups

```powershell
# List all distribution groups
Get-DistributionGroup -ResultSize Unlimited

# Get group members
Get-DistributionGroupMember -Identity "Sales Team"

# Create a distribution group
New-DistributionGroup -Name "Marketing" -PrimarySmtpAddress marketing@contoso.com -ManagedBy admin@contoso.com

# Add member to group
Add-DistributionGroupMember -Identity "Marketing" -Member user@contoso.com
```

### Transport Rules

```powershell
# List all transport rules
Get-TransportRule | Select Name, State, Priority

# Get rule details
Get-TransportRule -Identity "Rule Name" | Format-List

# Disable a rule
Disable-TransportRule -Identity "Rule Name" -Confirm:$false

# Create an external email warning rule
New-TransportRule -Name "External Email Warning" -FromScope NotInOrganization -PrependSubject "[EXTERNAL] "
```

### Message Trace

```powershell
# Trace messages for a user (last 7 days)
Get-MessageTrace -SenderAddress user@contoso.com -StartDate (Get-Date).AddDays(-7) -EndDate (Get-Date)

# Trace messages to a recipient
Get-MessageTrace -RecipientAddress user@contoso.com -StartDate (Get-Date).AddDays(-7) -EndDate (Get-Date)

# Find failed deliveries
Get-MessageTrace -Status Failed -StartDate (Get-Date).AddDays(-7) -EndDate (Get-Date)
```

---

## Microsoft Graph (Entra ID) Commands

### User Management

```powershell
# Get all users
Get-MgUser -All -Property DisplayName, UserPrincipalName, AccountEnabled

# Get a specific user
Get-MgUser -UserId user@contoso.com -Property DisplayName, Department, JobTitle, Manager

# Get disabled users
Get-MgUser -All -Filter "accountEnabled eq false" -Property DisplayName, UserPrincipalName

# Update user properties
Update-MgUser -UserId user@contoso.com -Department "Engineering" -JobTitle "Senior Engineer"

# Get user's manager
Get-MgUserManager -UserId user@contoso.com | Select -ExpandProperty AdditionalProperties

# Set user's manager
$managerRef = @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/manager@contoso.com" }
Set-MgUserManagerByRef -UserId user@contoso.com -BodyParameter $managerRef

# Get user's group memberships
Get-MgUserMemberOf -UserId user@contoso.com | Select -ExpandProperty AdditionalProperties

# Reset user password
Update-MgUser -UserId user@contoso.com -PasswordProfile @{
    Password = "NewTempP@ssw0rd!"
    ForceChangePasswordNextSignIn = $true
}
```

### Group Management

```powershell
# Get all groups
Get-MgGroup -All -Property DisplayName, GroupTypes, SecurityEnabled, MailEnabled

# Get group members
Get-MgGroupMember -GroupId <group-id> -All

# Create a security group
New-MgGroup -DisplayName "VPN Users" -SecurityEnabled -MailEnabled:$false -MailNickname "vpn-users"

# Add user to group
New-MgGroupMember -GroupId <group-id> -DirectoryObjectId <user-id>
```

### License Management

```powershell
# List all license SKUs
Get-MgSubscribedSku | Select SkuPartNumber, ConsumedUnits, @{N="Total";E={$_.PrepaidUnits.Enabled}}

# Get user's licenses
Get-MgUserLicenseDetail -UserId user@contoso.com | Select SkuPartNumber, SkuId

# Assign a license
Set-MgUserLicense -UserId user@contoso.com -AddLicenses @(@{SkuId = "<sku-id>"}) -RemoveLicenses @()

# Remove a license
Set-MgUserLicense -UserId user@contoso.com -AddLicenses @() -RemoveLicenses @("<sku-id>")

# Find unlicensed users
Get-MgUser -All -Property DisplayName, UserPrincipalName, AssignedLicenses |
    Where-Object { $_.AssignedLicenses.Count -eq 0 } |
    Select DisplayName, UserPrincipalName
```

### Sign-In Logs

```powershell
# Recent sign-in failures
Get-MgAuditLogSignIn -Filter "status/errorCode ne 0" -Top 50 |
    Select UserDisplayName, UserPrincipalName, Status, CreatedDateTime, AppDisplayName
```

---

## Microsoft Teams Commands

### Team Management

```powershell
# List all teams
Get-Team

# Get team details
Get-Team -GroupId <group-id>

# Get team members
Get-TeamUser -GroupId <group-id>

# Get team channels
Get-TeamChannel -GroupId <group-id>

# Create a new team
New-Team -DisplayName "Project Alpha" -Description "Project Alpha team" -Visibility Private

# Add a member
Add-TeamUser -GroupId <group-id> -User user@contoso.com -Role Member

# Add an owner
Add-TeamUser -GroupId <group-id> -User admin@contoso.com -Role Owner

# Archive a team
Set-TeamArchivedState -GroupId <group-id> -Archived $true
```

### Teams Policies

```powershell
# Get messaging policies
Get-CsTeamsMessagingPolicy

# Get meeting policies
Get-CsTeamsMeetingPolicy

# Assign a policy to a user
Grant-CsTeamsMessagingPolicy -Identity user@contoso.com -PolicyName "RestrictedMessaging"
```

---

## Useful One-Liners

```powershell
# Export all users with their licenses to CSV
Get-MgUser -All -Property DisplayName, UserPrincipalName, AssignedLicenses |
    Select DisplayName, UserPrincipalName, @{N="Licenses";E={($_ | Get-MgUserLicenseDetail).SkuPartNumber -join ","}} |
    Export-Csv .\user-licenses.csv -NoTypeInformation

# Find all guests in the tenant
Get-MgUser -All -Filter "userType eq 'Guest'" -Property DisplayName, Mail, CreatedDateTime |
    Select DisplayName, Mail, CreatedDateTime

# List all admin role assignments
Get-MgDirectoryRole -All | ForEach-Object {
    $role = $_
    Get-MgDirectoryRoleMember -DirectoryRoleId $role.Id | ForEach-Object {
        [PSCustomObject]@{
            Role = $role.DisplayName
            User = $_.AdditionalProperties.userPrincipalName
        }
    }
}

# Find mailboxes over 40 GB
Get-EXOMailbox -ResultSize Unlimited | Get-EXOMailboxStatistics |
    Where-Object { [int64]($_.TotalItemSize.Value.ToString() -replace '.*\(([0-9,]+) bytes\).*','$1' -replace ',','') -gt 42949672960 } |
    Select DisplayName, TotalItemSize, ItemCount

# Bulk disable users from a text file
Get-Content .\users-to-disable.txt | ForEach-Object {
    Update-MgUser -UserId $_ -AccountEnabled:$false
    Write-Host "Disabled: $_"
}

# Get all forwarding rules (inbox rules, not mailbox forwarding)
Get-EXOMailbox -ResultSize Unlimited | ForEach-Object {
    $rules = Get-InboxRule -Mailbox $_.UserPrincipalName -ErrorAction SilentlyContinue |
        Where-Object { $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.RedirectTo }
    if ($rules) {
        $rules | Select @{N="Mailbox";E={$_.MailboxOwnerId}}, Name, ForwardTo, RedirectTo
    }
}

# Teams with no owners
Get-Team | ForEach-Object {
    $owners = Get-TeamUser -GroupId $_.GroupId | Where-Object { $_.Role -eq "Owner" }
    if ($owners.Count -eq 0) { [PSCustomObject]@{ Team = $_.DisplayName; GroupId = $_.GroupId } }
}

# Conditional Access policies in report-only mode
Get-MgIdentityConditionalAccessPolicy -All |
    Where-Object { $_.State -eq "enabledForReportingButNotEnforced" } |
    Select DisplayName, State, CreatedDateTime
```

---

## Disconnect Sessions

Always disconnect when done to avoid stale sessions:

```powershell
Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MgGraph
Disconnect-MicrosoftTeams
```
