## Features
- Client credentials authentication
- Scan all or specific mailboxes
- Filters: subject, sender, date range, folder
- Results with preview, sorting, CSV export
- Download selected emails as .eml
- Permanent delete with confirmation
- Progress bar and stop button

## Prerequisites
- Azure AD app with Graph permissions (application):
  - `Mail.ReadWrite`
  - `User.Read.All` (if scanning all mailboxes)
- PowerShell 5.1+ on Windows

## Setup & Usage
1. Register Azure AD app → create client secret → grant admin consent
2. Download `Purge Pro.ps1`
3. Unblock file (right-click → Properties → Unblock)
4. Run:
   ```powershell
   powershell.exe -ExecutionPolicy Bypass -File ".\Purge Pro.ps1"
