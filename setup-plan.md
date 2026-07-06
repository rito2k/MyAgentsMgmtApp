# MyAgentsMgmtApp setup plan

- Prepare Microsoft Graph PowerShell tooling.
- Create/reuse app registration MyAgentsMgmtApp in M365 tenant.
- Create/reuse local certificate in CurrentUser\My and upload public key to the app registration.
- Resolve Microsoft Graph Agent permissions dynamically and grant app permissions/admin consent.
- Generate app-only certificate export script under the WorkFolder.
- Run export and save registry output locally.
