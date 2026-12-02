<#
.SYNOPSIS
  Legt die Protokoll-Liste "Power Platform Transfer" für das Webpart "PPLF Power Platform Transfer" an.

.DESCRIPTION
  Erstellt (oder ergänzt) eine benutzerdefinierte Liste mit den Spalten, die das Webpart schreibt,
  und eine Standardansicht. Das Skript ist idempotent – vorhandene Spalten werden nicht verändert.

  Datenschutz: Jeder Benutzer sieht und bearbeitet NUR seine eigenen Einträge (Zugriff auf Elementebene).
  Site-Besitzer bzw. Benutzer mit "Listenverhalten außer Kraft setzen" (Vollzugriff) sehen weiterhin alle Einträge.
  Wird auch auf eine bereits bestehende Liste angewendet.

  Umbenennung: Gibt es noch die Liste unter dem früheren Namen "Solution Transfers" (und noch keine unter dem neuen),
  wird sie umbenannt – Einträge, Adresse und Verknüpfung im Webpart bleiben erhalten.

  Anmeldung: PnP.PowerShell, interaktiv, mit deiner bestehenden Azure-App-Registrierung (Client ID).

.PARAMETER SiteUrl
  URL der SharePoint-Site, auf der das Webpart liegt.

.PARAMETER ClientId
  Client ID deiner Azure-App-Registrierung für PnP.PowerShell. Wird abgefragt, wenn nicht angegeben.

.PARAMETER ListTitle
  Titel der Liste (Standard: "Power Platform Transfer", wie das Webpart).

.PARAMETER OldListTitle
  Früherer Titel, der umbenannt wird, falls vorhanden (Standard: "Solution Transfers").

.EXAMPLE
  .\New-PowerPlatformTransferLogList.ps1 -SiteUrl https://contoso.sharepoint.com/sites/powerplatform
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $SiteUrl,
    [string] $ClientId,
    [string] $ListTitle = 'Power Platform Transfer',
    [string] $OldListTitle = 'Solution Transfers'
)

$ErrorActionPreference = 'Stop'

if (-not $ClientId) {
    $ClientId = Read-Host 'Client ID der Azure-App-Registrierung (PnP)'
}
if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Write-Host "Installiere PnP.PowerShell ..." -ForegroundColor Yellow
    Install-Module PnP.PowerShell -Scope CurrentUser -Force
}
Import-Module PnP.PowerShell

Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive

$isNew = $false
$list = Get-PnPList -Identity $ListTitle -ErrorAction SilentlyContinue
if (-not $list -and $OldListTitle -and $OldListTitle -ne $ListTitle) {
    # Liste unter dem früheren Namen vorhanden → umbenennen (Einträge, Adresse und Verknüpfung im Webpart bleiben)
    $old = Get-PnPList -Identity $OldListTitle -ErrorAction SilentlyContinue
    if ($old) {
        Set-PnPList -Identity $old -Title $ListTitle | Out-Null
        Write-Host "Liste '$OldListTitle' in '$ListTitle' umbenannt." -ForegroundColor Green
        $list = Get-PnPList -Identity $ListTitle
    }
}
if (-not $list) {
    Write-Host "Lege Liste '$ListTitle' an ..." -ForegroundColor Cyan
    # Adresse aus dem Titel ableiten (nur Buchstaben/Ziffern), damit -ListTitle auch für eine zweite Liste funktioniert
    $urlName = ($ListTitle -replace '[^A-Za-z0-9]', '')
    if (-not $urlName) { $urlName = 'PowerPlatformTransfer' }
    $list = New-PnPList -Title $ListTitle -Template GenericList -Url "Lists/$urlName" -EnableVersioning
    $isNew = $true
    # Spalte "Titel" verständlich benennen (nur bei neuer Liste)
    Set-PnPField -List $list -Identity 'Title' -Values @{ Title = 'Solution' } | Out-Null
}
else {
    Write-Host "Liste '$ListTitle' existiert bereits – ergänze fehlende Spalten, Indizes und Ansichten (bestehende Spalten und angepasste Ansichten bleiben unverändert)." -ForegroundColor Cyan
}

# Interne Namen müssen zu src/webparts/solutionTransfer/services/LogService.ts (LOG_FIELDS) passen
$fields = @(
    @{ Name = 'PPLFSolutionName';      Display = 'Solution (Uniquename)'; Type = 'Text' },
    @{ Name = 'PPLFSolutionVersion';   Display = 'Version';               Type = 'Text' },
    @{ Name = 'PPLFSourceEnvironment'; Display = 'Quelle';                Type = 'Text' },
    @{ Name = 'PPLFTargetEnvironment'; Display = 'Ziel';                  Type = 'Text' },
    @{ Name = 'PPLFManaged';           Display = 'Verwaltet';             Type = 'Boolean' },
    @{ Name = 'PPLFStatus';            Display = 'Status';                Type = 'Choice'; Choices = @('Erfolgreich', 'Fehlgeschlagen', 'Nur Export') },
    @{ Name = 'PPLFMessage';           Display = 'Meldung';               Type = 'Note' },
    @{ Name = 'PPLFDurationSec';       Display = 'Dauer (s)';             Type = 'Number' },
    @{ Name = 'PPLFTransferType';      Display = 'Typ';                   Type = 'Choice'; Choices = @('Solution', 'Flow', 'App', 'Agent') }
)

foreach ($f in $fields) {
    $existing = Get-PnPField -List $list -Identity $f.Name -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Host "  Spalte $($f.Name) vorhanden" -ForegroundColor DarkGray
        continue
    }
    # Nur bei neuer Liste in die Standardansicht aufnehmen – eine angepasste Ansicht einer bestehenden Liste bleibt unverändert
    $addArgs = @{ List = $list; InternalName = $f.Name; DisplayName = $f.Display; Type = $f.Type }
    if ($f.Type -eq 'Choice') { $addArgs.Choices = $f.Choices }
    if ($isNew) { $addArgs.AddToDefaultView = $true }
    Add-PnPField @addArgs | Out-Null
    Write-Host "  Spalte $($f.Name) angelegt" -ForegroundColor Green
}

# Zugriff auf Elementebene: Jeder liest und bearbeitet nur selbst erstellte Einträge
# ReadSecurity: 1 = alle Elemente, 2 = nur eigene | WriteSecurity: 1 = alle, 2 = nur eigene, 4 = keine
$list = Get-PnPList -Identity $ListTitle
$list.ReadSecurity  = 2
$list.WriteSecurity = 2
$list.Update()
Invoke-PnPQuery
Write-Host "  Zugriff auf Elementebene: nur eigene Einträge lesen/bearbeiten" -ForegroundColor Green

# Indizes für große Listen (> 5.000 Einträge): Filter nach Ersteller (Elementebene) und Sortierung
foreach ($indexField in @('Author', 'Created')) {
    $fld = Get-PnPField -List $list -Identity $indexField
    if (-not $fld.Indexed) {
        Set-PnPField -List $list -Identity $indexField -Values @{ Indexed = $true } | Out-Null
        Write-Host "  Index auf '$indexField' angelegt" -ForegroundColor Green
    }
}

# Standardansicht: neueste zuerst. Eine bereits angepasste Ansicht (nach "Erstellt" sortiert) bleibt unverändert.
$viewFields = @('Title', 'PPLFTransferType', 'PPLFSolutionVersion', 'PPLFSourceEnvironment', 'PPLFTargetEnvironment', 'PPLFManaged', 'PPLFStatus', 'PPLFDurationSec', 'Author', 'Created')
# Greift auch bei einem Wiederholungslauf nach einem abgebrochenen ersten Lauf
$view = Get-PnPView -List $list | Where-Object { $_.DefaultView } | Select-Object -First 1
if ($isNew -or ($view.ViewQuery -notmatch 'Name="Created"')) {
    Set-PnPView -List $list -Identity $view.Id -Fields $viewFields -Values @{
        ViewQuery = '<OrderBy><FieldRef Name="Created" Ascending="FALSE" /></OrderBy>'
        RowLimit  = 100
    } | Out-Null
}

# Fehlgeschlagene Transfers als eigene Ansicht
if (-not (Get-PnPView -List $list -Identity 'Fehlgeschlagen' -ErrorAction SilentlyContinue)) {
    Add-PnPView -List $list -Title 'Fehlgeschlagen' -Fields ($viewFields + 'PPLFMessage') `
        -Query '<Where><Eq><FieldRef Name="PPLFStatus" /><Value Type="Choice">Fehlgeschlagen</Value></Eq></Where><OrderBy><FieldRef Name="Created" Ascending="FALSE" /></OrderBy>' | Out-Null
    Write-Host "  Ansicht 'Fehlgeschlagen' angelegt" -ForegroundColor Green
}

Write-Host "`nFertig. Wähle die Liste '$ListTitle' in den Webpart-Einstellungen unter 'Protokoll-Liste' aus." -ForegroundColor Yellow
Write-Host "Benutzer des Webparts brauchen auf dieser Liste mindestens 'Beitragen' (sie sehen nur ihre eigenen Einträge)." -ForegroundColor Yellow
