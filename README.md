# Microsoft 365 Admin PowerShell Toolkit

A collection of PowerShell scripts for managing Microsoft 365 environments, built by [Inventive HQ](https://inventivehq.com).

Covers Exchange Online, Microsoft Teams, Intune, Conditional Access, license management, and DNS verification.

---

## Prerequisites

- **PowerShell 5.1+** (PowerShell 7+ recommended)
- **Microsoft 365 admin account** with appropriate roles (Global Admin, Exchange Admin, Teams Admin, or Intune Admin depending on script)
- **Required PowerShell modules:**

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module Microsoft.Graph -Scope CurrentUser
Install-Module MicrosoftTeams -Scope CurrentUser
```

> **Note:** If prompted to install from an untrusted repository, type `Y` to confirm. You may also need to run `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser` if script execution is restricted.

---

## Quick Start

1. Clone this repository:

```powershell
git clone https://github.com/InventiveHQ/m365-admin-toolkit.git
cd m365-admin-toolkit
```

2. Connect to Microsoft 365 services:

```powershell
# Connect to all services at once
.\scripts\Connect-M365Services.ps1 -ServiceName All

# Or connect to a specific service
.\scripts\Connect-M365Services.ps1 -ServiceName Exchange
```

3. Run any script:

```powershell
# Generate a license report
.\scripts\Get-M365LicenseReport.ps1 -OutputPath .\reports\licenses.csv

# Get mailbox report with inactive mailbox detection
.\scripts\Get-MailboxReport.ps1 -InactiveDays 90 -OutputPath .\reports\mailboxes.csv

# Export Conditional Access policies
.\scripts\Export-ConditionalAccessPolicies.ps1 -OutputPath .\reports\ca-policies\
```

---

## Scripts

| Script | Description |
|--------|-------------|
| [Connect-M365Services.ps1](scripts/Connect-M365Services.ps1) | Connect to Exchange Online, Microsoft Graph, and Teams with MFA support |
| [Get-M365LicenseReport.ps1](scripts/Get-M365LicenseReport.ps1) | Report on license assignments, availability, and unlicensed users |
| [Get-MailboxReport.ps1](scripts/Get-MailboxReport.ps1) | Mailbox sizes, inactive mailboxes, forwarding rules, and quota warnings |
| [Set-BulkUserProperties.ps1](scripts/Set-BulkUserProperties.ps1) | Bulk update Entra ID user properties from CSV with WhatIf support |
| [Get-TeamsReport.ps1](scripts/Get-TeamsReport.ps1) | Teams inventory with owner/member counts, orphaned teams, and guest users |
| [Export-ConditionalAccessPolicies.ps1](scripts/Export-ConditionalAccessPolicies.ps1) | Export all Conditional Access policies to JSON for documentation or backup |
| [Get-IntuneDeviceReport.ps1](scripts/Get-IntuneDeviceReport.ps1) | Intune device compliance, OS distribution, stale devices, and encryption status |
| [Test-DNSConfiguration.ps1](scripts/Test-DNSConfiguration.ps1) | Verify MX, SPF, DKIM, DMARC, and Autodiscover DNS records for a domain |

See [docs/QUICK-REFERENCE.md](docs/QUICK-REFERENCE.md) for common commands and one-liners.

---

## Need Managed M365 Administration?

If you need help managing your Microsoft 365 environment, Inventive HQ provides managed productivity suite administration including Exchange Online, Teams, Intune, and Entra ID.

**[Learn more about our Productivity Suite Management services](https://inventivehq.com/services/productivity-suite-management)**

---

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.
