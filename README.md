# MyAgentsMgmtApp

MyAgentsMgmtApp is a small PowerShell-based solution that creates and configures a Microsoft Entra app registration for app-only Microsoft Graph access, then exports the Agent 365/Copilot agent registry to local files.

## What it does

- Creates or reuses an app registration and service principal (`MyAgentsMgmtApp` by default).
- Creates or reuses a local certificate and uploads the public key to the app registration.
- Assigns Microsoft Graph application permissions required to read Copilot/Agent registry data.
- Authenticates with certificate-based app-only flow.
- Tries known Graph endpoints for agent catalog/registry data and exports results.
- Produces a plain-text, alphabetized agent list plus JSON diagnostics.

## Main scripts

- `Setup-MyAgentsMgmtApp.ps1`: one-time setup for app registration, certificate, and permissions.
- `Export-Agent365Registry.ps1`: runs the Graph export and writes output files.

## Output

Exports are written under `exports/` and include:

- Raw JSON export
- Diagnostics JSON
- Log file
- `AgentsRegistry_*.txt` summary list
