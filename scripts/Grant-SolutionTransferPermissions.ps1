<#
.SYNOPSIS
  Erteilt die API-Berechtigungen für das Webpart "PPLF Solution Transfer".

.DESCRIPTION
  Das Webpart ruft im Kontext des angemeldeten Benutzers auf:
    - Dynamics CRM      / user_impersonation  (Dataverse Web API aller Environments: Export, Import, Solutions)
    - PowerApps Service / User                (Environment-Liste über die BAP-API, Verbindungen im Ziel)
  Dieselbe Berechtigung "Dynamics CRM / user_impersonation" ist laut Microsoft-Doku auch die Berechtigung für die
  Dataverse Global Discovery API (globaldisco.crm.dynamics.com – findet Umgebungen, in denen jemand nur System Customizer ist).
  Ob der Aufruf aus SharePoint im Mandanten klappt, zeigt der Diagnose-Reiter des Webparts.

  Nur delegierte Berechtigungen (im Namen der angemeldeten Person) – keine Anwendungsberechtigungen.
  Bereits erteilte Berechtigungen (z. B. durch andere SPFx-Lösungen) werden erkannt und nicht doppelt angelegt.

  Normalerweise genehmigt man diese Anfragen im SharePoint Admin Center unter
  "Erweitert > API-Zugriff", nachdem das .sppkg im App-Katalog bereitgestellt wurde.
  Dieses Skript ist die Alternative: Es legt die delegierten Berechtigungen (Admin Consent, AllPrincipals)
  direkt für den SharePoint-Client-Extensibility-Service-Principal an.

  Anmeldung: interaktiv im Kontext des angemeldeten Benutzers (Connect-MgGraph, keine eigene App).
  Benötigte Rolle: Globaler Administrator oder Privilegierter Rollenadministrator / Cloud-Anwendungsadministrator.

.EXAMPLE
  .\Grant-SolutionTransferPermissions.ps1
#>
[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = 'Stop'

# Get-MgServicePrincipal liegt in Microsoft.Graph.Applications,
# Get-/New-/Update-MgOauth2PermissionGrant in Microsoft.Graph.Identity.SignIns.
# Alle Graph-Module müssen dieselbe Version haben (sonst Fehler beim Laden von Microsoft.Graph.Authentication).
$graphModules = @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications', 'Microsoft.Graph.Identity.SignIns')
$auth = Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication' | Sort-Object Version -Descending | Select-Object -First 1
$graphVersion = if ($auth) { $auth.Version } else { (Find-Module -Name 'Microsoft.Graph.Authentication').Version }
foreach ($module in $graphModules) {
    if (-not (Get-Module -ListAvailable -Name $module | Where-Object { $_.Version -eq $graphVersion })) {
        Write-Host "Installiere $module $graphVersion ..." -ForegroundColor Yellow
        # -WhatIf:$false: Module auch bei einem Probelauf (-WhatIf) installieren, sonst kann das Skript nicht prüfen
        Install-Module -Name $module -RequiredVersion $graphVersion -Scope CurrentUser -Force -WhatIf:$false
    }
}
foreach ($module in $graphModules) {
    Import-Module -Name $module -RequiredVersion $graphVersion
}

Connect-MgGraph -Scopes 'DelegatedPermissionGrant.ReadWrite.All', 'Application.Read.All' -NoWelcome

# Benötigte Berechtigungen: Ressource (AppId) -> Scope
$required = @(
    @{ Name = 'Dynamics CRM';      AppId = '00000007-0000-0000-c000-000000000000'; Scope = 'user_impersonation' },
    @{ Name = 'PowerApps Service'; AppId = '475226c6-020e-4fb2-8a90-7a972cbfc1d4'; Scope = 'User' }
)

# Client: SharePoint Online Client Extensibility (neuer und alter Principal – beide werden versorgt, falls vorhanden)
$clientNames = @('SharePoint Online Web Client Extensibility', 'SharePoint Online Client Extensibility Web Application Principal')
$clients = foreach ($n in $clientNames) {
    Get-MgServicePrincipal -Filter "displayName eq '$n'" -All
}
if (-not $clients) {
    throw "Kein SharePoint-Client-Extensibility-Service-Principal gefunden. Bitte das .sppkg zuerst im App-Katalog bereitstellen."
}

foreach ($client in $clients) {
    Write-Host "`nClient: $($client.DisplayName) ($($client.AppId))" -ForegroundColor Cyan
    foreach ($perm in $required) {
        $resource = Get-MgServicePrincipal -Filter "appId eq '$($perm.AppId)'"
        if (-not $resource) {
            Write-Warning "  $($perm.Name): Service Principal im Tenant nicht gefunden – übersprungen."
            continue
        }
        $grant = Get-MgOauth2PermissionGrant -Filter "clientId eq '$($client.Id)' and resourceId eq '$($resource.Id)' and consentType eq 'AllPrincipals'" -All |
            Select-Object -First 1

        if ($grant) {
            $scopes = @($grant.Scope -split ' ' | Where-Object { $_ })
            if ($scopes -contains $perm.Scope) {
                Write-Host "  $($perm.Name) / $($perm.Scope): bereits erteilt" -ForegroundColor Green
                continue
            }
            $newScope = (($scopes + $perm.Scope) | Select-Object -Unique) -join ' '
            if ($PSCmdlet.ShouldProcess("$($perm.Name)", "Scope ergänzen: $newScope")) {
                Update-MgOauth2PermissionGrant -OAuth2PermissionGrantId $grant.Id -Scope $newScope
                Write-Host "  $($perm.Name) / $($perm.Scope): ergänzt" -ForegroundColor Green
            }
        }
        else {
            if ($PSCmdlet.ShouldProcess("$($perm.Name)", "Berechtigung $($perm.Scope) erteilen")) {
                New-MgOauth2PermissionGrant -BodyParameter @{
                    clientId    = $client.Id
                    consentType = 'AllPrincipals'
                    resourceId  = $resource.Id
                    scope       = $perm.Scope
                } | Out-Null
                Write-Host "  $($perm.Name) / $($perm.Scope): erteilt" -ForegroundColor Green
            }
        }
    }
}

Write-Host "`nFertig. Hinweis: Die Berechtigung allein gibt keine Rechte in den Environments –" -ForegroundColor Yellow
Write-Host "Benutzer brauchen in Quelle und Ziel die Rolle 'System Customizer' oder 'System Administrator'." -ForegroundColor Yellow
