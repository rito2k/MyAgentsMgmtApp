[CmdletBinding()]
param(
    [string]$TenantId = '<tenant_domain_or_id>',
    [string]$AppDisplayName = 'MyAgentsMgmtApp',
    [string]$WorkFolder = '<local_FS-path>\MyAgentsMgmtApp',
    [string[]]$PreferredGraphApplicationPermissions = @(
        'CopilotPackages.Read.All',
        'AgentRegistration.Read.All',
        'AgentInstance.Read.All',
        'AgentCardManifest.Read.All',
        'AgentCollection.Read.All',
        'AgentIdentity.Read.All',
        'Directory.Read.All'
    ),
    [string[]]$PreferredGraphDelegatedScopes = @(
        'Directory.Read.All'
    )
)

$ErrorActionPreference = 'Stop'

function Ensure-Module {
    param([Parameter(Mandatory)][string]$Name)
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module $Name -ErrorAction Stop
}

function Get-OrCreate-GraphAppRoleAssignment {
    param(
        [Parameter(Mandatory)][string]$ServicePrincipalId,
        [Parameter(Mandatory)][string]$ResourceServicePrincipalId,
        [Parameter(Mandatory)][string]$AppRoleId,
        [Parameter(Mandatory)][string]$PermissionValue
    )

    $existing = Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipalId -All |
        Where-Object { $_.ResourceId -eq $ResourceServicePrincipalId -and $_.AppRoleId -eq $AppRoleId }

    if ($existing) {
        Write-Host "Application permission already consented: $PermissionValue"
        return $existing
    }

    Write-Host "Granting admin consent for application permission: $PermissionValue"
    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $ServicePrincipalId -PrincipalId $ServicePrincipalId -ResourceId $ResourceServicePrincipalId -AppRoleId $AppRoleId | Out-Null
}

New-Item -ItemType Directory -Path $WorkFolder -Force | Out-Null
Ensure-Module Microsoft.Graph.Authentication
Ensure-Module Microsoft.Graph.Applications

Write-Host "Opening Microsoft Graph sign-in for tenant $TenantId. Sign in as a Global Administrator."
Connect-MgGraph -TenantId $TenantId -Scopes 'Application.ReadWrite.All','AppRoleAssignment.ReadWrite.All','Directory.Read.All' -NoWelcome
$ctx = Get-MgContext
Write-Host "Connected as $($ctx.Account) to tenant $($ctx.TenantId)."

$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'" -Property Id,AppId,DisplayName,AppRoles,Oauth2PermissionScopes
if (-not $graphSp) { throw 'Microsoft Graph service principal was not found in this tenant.' }

$app = Get-MgApplication -Filter "displayName eq '$AppDisplayName'" -Property Id,AppId,DisplayName,RequiredResourceAccess,KeyCredentials | Select-Object -First 1
if (-not $app) {
    Write-Host "Creating app registration: $AppDisplayName"
    $app = New-MgApplication -DisplayName $AppDisplayName -SignInAudience 'AzureADMyOrg'
} else {
    Write-Host "Reusing app registration: $AppDisplayName ($($app.AppId))"
}

$sp = Get-MgServicePrincipal -Filter "appId eq '$($app.AppId)'" -Property Id,AppId,DisplayName | Select-Object -First 1
if (-not $sp) {
    Write-Host "Creating service principal for $AppDisplayName"
    $sp = New-MgServicePrincipal -AppId $app.AppId
} else {
    Write-Host "Reusing service principal: $($sp.Id)"
}

$certSubject = "CN=$AppDisplayName Agent365 Registry Export"
$cert = Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.Subject -eq $certSubject -and $_.NotAfter -gt (Get-Date).AddMonths(1) } | Sort-Object NotAfter -Descending | Select-Object -First 1
if (-not $cert) {
    Write-Host "Creating local self-signed certificate: $certSubject"
    $cert = New-SelfSignedCertificate -Subject $certSubject -CertStoreLocation 'Cert:\CurrentUser\My' -KeyExportPolicy Exportable -KeySpec Signature -KeyLength 2048 -KeyAlgorithm RSA -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(2)
} else {
    Write-Host "Reusing local certificate thumbprint: $($cert.Thumbprint)"
}

$publicCertPath = Join-Path $WorkFolder "$AppDisplayName-public.cer"
Export-Certificate -Cert $cert -FilePath $publicCertPath -Force | Out-Null

$app = Get-MgApplication -ApplicationId $app.Id -Property Id,AppId,DisplayName,RequiredResourceAccess,KeyCredentials
$keyExists = $app.KeyCredentials | Where-Object { $_.CustomKeyIdentifier -and ([System.Convert]::ToBase64String($_.CustomKeyIdentifier) -eq [System.Convert]::ToBase64String($cert.GetCertHash())) }
if (-not $keyExists) {
    Write-Host "Uploading public certificate credential to app registration."
    $newKey = @{
        Type = 'AsymmetricX509Cert'
        Usage = 'Verify'
        Key = $cert.RawData
        DisplayName = "$AppDisplayName local certificate"
        StartDateTime = $cert.NotBefore
        EndDateTime = $cert.NotAfter
        CustomKeyIdentifier = $cert.GetCertHash()
    }
    $existingKeys = @($app.KeyCredentials)
    Update-MgApplication -ApplicationId $app.Id -KeyCredentials ($existingKeys + $newKey)
} else {
    Write-Host "Certificate credential already present on app registration."
}

$resolvedAppRoles = @()
$missingAppRoles = @()
foreach ($permission in $PreferredGraphApplicationPermissions) {
    $role = $graphSp.AppRoles | Where-Object { $_.Value -eq $permission -and $_.AllowedMemberTypes -contains 'Application' -and $_.IsEnabled } | Select-Object -First 1
    if ($role) { $resolvedAppRoles += $role } else { $missingAppRoles += $permission }
}

$resolvedScopes = @()
$missingScopes = @()
foreach ($scope in $PreferredGraphDelegatedScopes) {
    $delegated = $graphSp.Oauth2PermissionScopes | Where-Object { $_.Value -eq $scope -and $_.IsEnabled } | Select-Object -First 1
    if ($delegated) { $resolvedScopes += $delegated } else { $missingScopes += $scope }
}

if (-not $resolvedAppRoles) {
    $agentCandidates = $graphSp.AppRoles | Where-Object { $_.Value -match 'Agent|Copilot|AI' -and $_.AllowedMemberTypes -contains 'Application' -and $_.IsEnabled } | Select-Object Value,DisplayName,Description,Id
    $candidatePath = Join-Path $WorkFolder 'graph-agent-permission-candidates.json'
    $agentCandidates | ConvertTo-Json -Depth 6 | Set-Content -Path $candidatePath -Encoding UTF8
    throw "None of the expected Microsoft Graph application permissions were found: $($PreferredGraphApplicationPermissions -join ', '). Candidate permissions were exported to $candidatePath."
}

$resourceAccess = @()
foreach ($role in ($resolvedAppRoles | Sort-Object Id -Unique)) {
    $resourceAccess += @{ Id = $role.Id; Type = 'Role' }
}
foreach ($scope in ($resolvedScopes | Sort-Object Id -Unique)) {
    $resourceAccess += @{ Id = $scope.Id; Type = 'Scope' }
}

Update-MgApplication -ApplicationId $app.Id -RequiredResourceAccess @(
    @{ ResourceAppId = $graphSp.AppId; ResourceAccess = $resourceAccess }
)

foreach ($role in ($resolvedAppRoles | Sort-Object Id -Unique)) {
    Get-OrCreate-GraphAppRoleAssignment -ServicePrincipalId $sp.Id -ResourceServicePrincipalId $graphSp.Id -AppRoleId $role.Id -PermissionValue $role.Value | Out-Null
}

$config = [ordered]@{
    tenantId = $ctx.TenantId
    tenantDomain = $TenantId
    appDisplayName = $AppDisplayName
    clientId = $app.AppId
    applicationObjectId = $app.Id
    servicePrincipalObjectId = $sp.Id
    certificateSubject = $certSubject
    certificateThumbprint = $cert.Thumbprint
    certificateNotAfter = $cert.NotAfter.ToString('o')
    publicCertificatePath = $publicCertPath
    graphApplicationPermissions = @($resolvedAppRoles | Select-Object -ExpandProperty Value)
    graphDelegatedScopes = @($resolvedScopes | Select-Object -ExpandProperty Value)
    missingApplicationPermissions = $missingAppRoles
    missingDelegatedScopes = $missingScopes
}
$configPath = Join-Path $WorkFolder 'MyAgentsMgmtApp.config.json'
$config | ConvertTo-Json -Depth 8 | Set-Content -Path $configPath -Encoding UTF8

Write-Host "Setup complete. Configuration written to $configPath"
$config | ConvertTo-Json -Depth 8
