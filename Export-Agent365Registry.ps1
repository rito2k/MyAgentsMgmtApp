[CmdletBinding()]
param(
    [string]$ConfigPath = '.\MyAgentsMgmtApp.config.json',
    [string]$OutputFolder = '.\exports',
    [string[]]$CandidateUris = @(
        'https://graph.microsoft.com/beta/copilot/admin/catalog/packages',
        'https://graph.microsoft.com/beta/agentManagement/agents',
        'https://graph.microsoft.com/beta/solutions/agentManagement/agents',
        'https://graph.microsoft.com/beta/identity/agentRegistry/agents',
        'https://graph.microsoft.com/beta/agentRegistry/agents',
        'https://graph.microsoft.com/v1.0/copilot/admin/catalog/packages',
        'https://graph.microsoft.com/v1.0/agentManagement/agents',
        'https://graph.microsoft.com/v1.0/solutions/agentManagement/agents'
    )
)

$ErrorActionPreference = 'Stop'

if (-not (Test-Path $ConfigPath)) { throw "Config file not found: $ConfigPath. Run Setup-MyAgentsMgmtApp.ps1 first." }
$config = Get-Content -Path $ConfigPath -Raw | ConvertFrom-Json
New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null

$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$logPath = Join-Path $OutputFolder "agent365-registry-$timestamp.log"
$agentsRegistryPath = Join-Path $OutputFolder "AgentsRegistry_$timestamp.txt"

function Add-RunLog {
    param([Parameter(Mandatory)][string]$Message)
    $line = "[{0}] {1}" -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Message
    Add-Content -Path $logPath -Value $line -Encoding UTF8
}

function Get-AgentDisplayName {
    param([Parameter(Mandatory)]$Agent)

    foreach ($propertyName in 'displayName', 'name', 'title', 'shortName', 'appDisplayName') {
        if ($Agent.PSObject.Properties.Name -contains $propertyName -and -not [string]::IsNullOrWhiteSpace([string]$Agent.$propertyName)) {
            return [string]$Agent.$propertyName
        }
    }

    foreach ($propertyName in 'package', 'app', 'definition', 'manifest') {
        if ($Agent.PSObject.Properties.Name -contains $propertyName -and $Agent.$propertyName) {
            $nestedName = Get-AgentDisplayName -Agent $Agent.$propertyName
            if (-not [string]::IsNullOrWhiteSpace($nestedName)) {
                return $nestedName
            }
        }
    }

    if ($Agent.PSObject.Properties.Name -contains 'id' -and -not [string]::IsNullOrWhiteSpace([string]$Agent.id)) {
        return [string]$Agent.id
    }

    return '<unnamed agent>'
}

Add-RunLog "Starting Agent 365 registry export."
Add-RunLog "Config: $ConfigPath"
Add-RunLog "Tenant: $($config.tenantId)"
Add-RunLog "App/client ID: $($config.clientId)"
Add-RunLog "Certificate thumbprint: $($config.certificateThumbprint)"

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$cert = Get-ChildItem -Path "Cert:\CurrentUser\My\$($config.certificateThumbprint)" -ErrorAction Stop
if (-not $cert.HasPrivateKey) {
    Add-RunLog "FAILED: Certificate $($config.certificateThumbprint) was found but does not have a private key."
    throw "Certificate $($config.certificateThumbprint) was found but does not have a private key."
}
Add-RunLog "Loaded local certificate with private key."
Connect-MgGraph -TenantId $config.tenantId -ClientId $config.clientId -Certificate $cert -NoWelcome
Add-RunLog "Authenticated to Microsoft Graph using app-only certificate authentication."

$diagnostics = [ordered]@{
    attemptedAt = (Get-Date).ToString('o')
    tenantId = $config.tenantId
    clientId = $config.clientId
    attemptedUris = @()
}

foreach ($uri in $CandidateUris) {
    Write-Host "Trying $uri"
    Add-RunLog "Trying endpoint: $uri"
    try {
        $items = @()
        $next = $uri
        do {
            $response = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject
            if ($response.value) { $items += @($response.value) } else { $items += $response }
            $next = $response.'@odata.nextLink'
        } while ($next)

        $jsonPath = Join-Path $OutputFolder "agent365-registry-$timestamp.json"
        $items | ConvertTo-Json -Depth 50 | Set-Content -Path $jsonPath -Encoding UTF8

        $diagPath = Join-Path $OutputFolder "agent365-registry-$timestamp.diagnostics.json"
        $diagnostics.successUri = $uri
        $diagnostics.itemCount = @($items).Count
        $diagnostics.outputPath = $jsonPath
        $diagnostics | ConvertTo-Json -Depth 10 | Set-Content -Path $diagPath -Encoding UTF8

        Add-RunLog "SUCCESS: Exported $(@($items).Count) records from $uri."
        Add-RunLog "JSON export: $jsonPath"
        Add-RunLog "Diagnostics: $diagPath"
        $agentNames = @($items | ForEach-Object { Get-AgentDisplayName -Agent $_ } | Sort-Object -Unique)
        $registryLines = [System.Collections.Generic.List[string]]::new()
        $registryLines.Add("Agent 365 Registry")
        $registryLines.Add("Generated: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))")
        $registryLines.Add("Tenant: $($config.tenantId)")
        $registryLines.Add("Source endpoint: $uri")
        $registryLines.Add("Total agents: $($agentNames.Count)")
        $registryLines.Add("")
        $registryLines.Add("Agents, sorted alphabetically:")
        if ($agentNames.Count -eq 0) {
            $registryLines.Add("No agents were returned.")
        } else {
            for ($i = 0; $i -lt $agentNames.Count; $i++) {
                $registryLines.Add(("{0}. {1}" -f ($i + 1), $agentNames[$i]))
            }
        }
        [System.IO.File]::WriteAllLines(
            $agentsRegistryPath,
            $registryLines.ToArray(),
            [System.Text.UTF8Encoding]::new($false)
        )
        Add-RunLog "Agents registry list: $agentsRegistryPath"

        Write-Host "Export complete: $jsonPath"
        return [pscustomobject]@{ Success = $true; Uri = $uri; Count = @($items).Count; OutputPath = $jsonPath; DiagnosticsPath = $diagPath; LogPath = $logPath; AgentsRegistryPath = $agentsRegistryPath }
    } catch {
        $diagnostics.attemptedUris += [ordered]@{
            uri = $uri
            error = $_.Exception.Message
        }
        Add-RunLog "FAILED: $uri"
        Add-RunLog "Reason: $($_.Exception.Message)"
        Write-Warning "Failed: $($_.Exception.Message)"
    }
}

$failurePath = Join-Path $OutputFolder "agent365-registry-$timestamp.failure.json"
$diagnostics | ConvertTo-Json -Depth 20 | Set-Content -Path $failurePath -Encoding UTF8
Add-RunLog "FAILED: No candidate Agent 365 registry endpoint succeeded."
Add-RunLog "Failure diagnostics: $failurePath"
throw "No candidate Agent 365 registry endpoint succeeded. Diagnostics written to $failurePath"

