# Get-TenantOverview

A PowerShell 7 script that connects to a Microsoft 365 tenant and generates a self-contained HTML report — useful for onboarding, handovers, audits, and documentation.

## What It Collects

| Section | Data |
|---|---|
| **Tenant Info** | Display name, Tenant ID, country, creation date |
| **Domains** | All registered domains, default/verified status, auth type |
| **Licenses** | SKU names, total seats, assigned, available |
| **Users** | Full user list — enabled/disabled, type, license count, created date |
| **Admin Roles** | All role assignments with display name and UPN |
| **Groups** | M365, Security, Distribution, Dynamic groups |
| **Conditional Access** | All CA policies with state and dates |
| **Exchange Online** | Shared mailboxes, distribution groups, inbound/outbound connectors, transport rules |
| **Notifications** | Technical notification email addresses |

## Prerequisites

### PowerShell Modules
The script checks for required modules on startup and offers to install any that are missing.

| Module | Purpose |
|---|---|
| `Microsoft.Graph.Authentication` | Graph connection |
| `Microsoft.Graph.Users` | User data |
| `Microsoft.Graph.Groups` | Group data |
| `Microsoft.Graph.Identity.DirectoryManagement` | Roles, domains, org info |
| `Microsoft.Graph.Identity.SignIns` | Conditional Access policies |
| `ExchangeOnlineManagement` | Exchange Online data |

Install all at once:
```powershell
Install-PSResource Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups, `
    Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Identity.SignIns, `
    ExchangeOnlineManagement -Scope CurrentUser -TrustRepository
```

### Required Graph Scopes
- `User.Read.All`
- `Directory.Read.All`
- `Policy.Read.All`

## Usage

### Basic — script handles all connections
```powershell
.\Get-TenantOverview.ps1 -TenantId "contoso.com" -AdminUPN "admin@contoso.com" -TenantName "Contoso"
```

### Already connected — skip prompts
If you've already run `Connect-MgGraph` and `Connect-ExchangeOnline` in your session, just run:
```powershell
.\Get-TenantOverview.ps1 -TenantName "Contoso"
```

### Skip Exchange Online
```powershell
.\Get-TenantOverview.ps1 -TenantId "contoso.com" -TenantName "Contoso" -SkipExchangeOnline
```

### Custom output path
```powershell
.\Get-TenantOverview.ps1 -TenantId "contoso.com" -TenantName "Contoso" -OutputPath "C:\Reports\Contoso"
```

## Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-TenantId` | No* | — | Tenant ID or primary domain. Prompted if not connected. |
| `-AdminUPN` | No* | — | Admin UPN for Exchange Online device login. |
| `-TenantName` | No | `M365 Tenant` | Friendly name shown in the report header. |
| `-OutputPath` | No | `C:\Reports` | Folder where the HTML file is saved. |
| `-SkipExchangeOnline` | No | `$false` | Skip EXO data collection entirely. |

*Required only if not already connected.

## Authentication Notes

### Microsoft Graph
- Standard interactive login (browser popup)
- If WAM (Web Account Manager) fails, automatically retries with `-NoWAM`

### Exchange Online
- Uses **device code flow** (`-Device`) to avoid WAM issues on Windows
- You'll be given a URL and a code — open the URL in any browser and enter the code

## Output

The report is saved as an HTML file:
```
C:\Reports\Contoso_TenantOverview_20260227_1430.html
```
The file opens automatically in your default browser when the script completes.

## Notes

- Run in **PowerShell 7** (`pwsh`) — not Windows PowerShell 5.1
- The script degrades gracefully — sections with missing permissions show a warning instead of failing
- Exchange Online data requires an active EXO session; if skipped, the section shows a warning
- Conditional Access requires `Policy.Read.All` scope
