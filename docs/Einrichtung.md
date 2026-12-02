# Einrichtung – was vorbereitet werden muss

Checkliste für die Inbetriebnahme des Webparts **PPLF Power Platform Transfer** (Version 1.4.1.0).
Alles läuft **im Namen der angemeldeten Person** über **delegierte** Berechtigungen – keine eigene App-Registrierung,
kein Client Secret, keine Anwendungsberechtigungen, keine CoE-Tabellen.

| # | Schritt | Wer | Pflicht? | Dauer |
|---|---|---|---|---|
| 1 | Paket in den App-Katalog laden | SharePoint-Admin | ja | 5 min |
| 2 | API-Berechtigungen prüfen bzw. erteilen | Global-Admin oder Privilegierter Rollenadministrator | ja (einmalig) | 5 min |
| 3 | Protokoll-Liste anlegen | Website-Besitzer | empfohlen | 5 min |
| 4 | Webpart auf einer Seite einfügen und einstellen | Website-Besitzer | ja | 10 min |
| 5 | Rollen der Benutzer in den Umgebungen | Power-Platform- bzw. Umgebungs-Admins | ja | laufend |
| 6 | Erster Test im Mandanten (Diagnose) | Website-Besitzer mit Power-Platform-Zugriff | dringend empfohlen | 20 min |

---

## 1. Paket in den App-Katalog laden

1. Datei `sppkg/pplf-power-platform-transfer.sppkg` aus diesem Repository herunterladen.
2. SharePoint Admin Center → *Weitere Features → Apps → Öffnen* → App-Katalog → **Hochladen**.
3. **„Diese App allen Websites zur Verfügung stellen“** (mandantenweit) auswählen → *Bereitstellen*.
4. Bei einem **Update**: dieselbe Datei hochladen und **Ersetzen** bestätigen. **Ab Version 1.3 heißt die Datei `pplf-power-platform-transfer.sppkg`** (vorher `pplf-solution-transfer.sppkg`): die alte App „PPLF Solution Transfer“ im App-Katalog löschen und die neue hochladen. Die Produkt-ID ist gleich geblieben – vorhandene Webparts auf Seiten funktionieren danach wieder, und die erteilten API-Berechtigungen bleiben bestehen. Seiten mit dem Webpart übernehmen die neue Version automatisch (Browser-Zwischenspeicher ggf. mit Strg+F5 leeren).

Auch Version 1.4 fordert **keine neuen** API-Berechtigungen an – es sind dieselben zwei wie bisher.

## 2. API-Berechtigungen (nur delegiert)

Das Webpart braucht genau zwei **delegierte** Berechtigungen für den SharePoint-Dienst „SharePoint Online Web Client Extensibility“:

| API | Berechtigung | Wofür |
|---|---|---|
| **Dynamics CRM** | `user_impersonation` | Dataverse Web API aller Umgebungen (Solutions, Export, Import, Rechte) und – laut Microsoft-Doku mit derselben Berechtigung – Dataverse Global Discovery (Vorfilter der Umgebungsliste; im Mandanten mit der Diagnose bestätigen, Schritt 6) |
| **PowerApps Service** | `User` | Umgebungsliste (BAP-API) und Verbindungen im Ziel |

**Erst prüfen, ob schon vorhanden:** Andere SPFx-Lösungen (z. B. das CoE Cockpit) haben diese Berechtigungen oft schon erteilt – sie gelten mandantenweit für alle SPFx-Lösungen.
SharePoint Admin Center → *Erweitert → API-Zugriff* → Reiter **„Genehmigt“**: Stehen dort *Dynamics CRM – user_impersonation* und *PowerApps Service – User*, ist nichts zu tun.
Unter „Ausstehend“ erscheinende Anfragen dieses Pakets dann einfach genehmigen.

**Oder per Skript** (prüft selbst, was schon da ist, und ergänzt nur Fehlendes):

```powershell
.\scripts\Grant-PowerPlatformTransferPermissions.ps1 -WhatIf   # zeigt nur an, was geändert würde
.\scripts\Grant-PowerPlatformTransferPermissions.ps1           # erteilt fehlende Berechtigungen
```

- Anmeldung interaktiv mit deinem eigenen Konto (`Connect-MgGraph`), keine eigene App.
- Nötige Rolle: Globaler Administrator oder Privilegierter Rollenadministrator.
- Installiert bei Bedarf die Module `Microsoft.Graph.Authentication`, `Microsoft.Graph.Applications` und `Microsoft.Graph.Identity.SignIns` in einheitlicher Version (nur für dein Benutzerkonto) – auch beim Probelauf mit `-WhatIf`.

## 3. Protokoll-Liste (empfohlen)

Ohne Liste funktioniert alles, nur der Reiter „Verlauf“ bleibt leer.

```powershell
.\scripts\New-PowerPlatformTransferLogList.ps1 -SiteUrl https://<mandant>.sharepoint.com/sites/<website>
```

- Fragt die **Client ID deiner bestehenden PnP-App-Registrierung** ab (oder `-ClientId` angeben) und meldet sich interaktiv an.
- Legt die Liste „Power Platform Transfer“ (anderer Name mit `-ListTitle`) mit allen Spalten, Ansichten und Indizes an. Ist die Liste schon da, ergänzt es nur fehlende Spalten, Indizes und die Ansicht „Fehlgeschlagen“ – vorhandene Spalten bleiben unverändert, und eine bereits angepasste Standardansicht (sortiert nach „Erstellt“) wird nicht angefasst. Die Einstellung „nur eigene Einträge“ setzt es in jedem Fall. Ein abgebrochener Lauf kann einfach wiederholt werden.
- Gibt es noch die Liste unter dem früheren Namen „Solution Transfers“, benennt das Skript sie in „Power Platform Transfer“ um. Einträge, Adresse und die Auswahl im Webpart bleiben erhalten.
- Zugriff auf Elementebene: **Jede Person sieht und bearbeitet nur ihre eigenen Einträge**, Website-Besitzer sehen alle. Das Webpart filtert zusätzlich selbst nach der angemeldeten Person.
- Hinweis: Weil jede Person ihre eigenen Einträge bearbeiten kann, ist die Liste ein Verlauf, kein manipulationssicheres Prüfprotokoll. Für Revisionszwecke den Power-Platform-Verlauf („Solutions → Verlauf“) bzw. das Microsoft-Purview-Überwachungsprotokoll nutzen.

## 4. Webpart einfügen und einstellen

Seite bearbeiten → **+** → „Power Platform Transfer“ → Stift-Symbol:

| Einstellung | Empfehlung |
|---|---|
| Protokoll-Liste | die Liste aus Schritt 3 |
| Link für Rechte-Anfrage | Formular oder Ticket-Link, über den Benutzer fehlende Rollen anfragen |
| Standardmäßig als verwaltet exportieren | Nein (Standard „Nicht verwaltet“; bei Produktion automatisch „Verwaltet“; aus der Standardumgebung nur „Nicht verwaltet“) |
| In der Standardumgebung nur eigene Solutions, Flows, Apps und Agents | An (in der Standardumgebung nur selbst angelegte Solutions und eigene Flows/Apps/Agents; andere Umgebungen unverändert) |
| Ausgeblendete Solutions | Standard lassen (Microsoft-Lists- und SharePoint-Bibliotheksvorlagen). Weitere Muster über Diagnose → „Solution-Namen auswerten“ → „Noch nicht ausgeblendete Muster kopieren“ ergänzen |
| Import in Produktion erlauben | nach eurer Vorgabe (mit Bestätigung) |
| Nicht verwaltete Solutions in Produktion | Nein |
| Diagnosemodus | für den ersten Test **An**, danach **Aus** |
| Seite „Design“ | Vorlage wählen, bei Bedarf anpassen und als eigene Vorlage speichern |

## 5. Rollen der Benutzer in den Umgebungen

Das ist die einzige laufende Aufgabe – sie liegt bei den Power-Platform- bzw. Umgebungs-Admins:

| Wo | Rolle | Wofür |
|---|---|---|
| Quelle und Ziel | **System Customizer** | Solutions lesen, exportieren, importieren; bei Flow/App/Agent die Hilfs-Lösung in der Quelle anlegen und löschen; beim „Verschieben“ Flows, Apps, Agents, Umgebungsvariablen, Verbindungsreferenzen und die Solution in der Quelle löschen |
| Ziel | **System Administrator** | nur wenn die Solution Plug-ins oder Sicherheitsrollen enthält |
| optional | **Environment Maker** | für das Webpart nicht nötig – Umgebungen mit System-Customizer-Rolle findet es über Global Discovery |

- Empfehlung: je Umgebung eine **Entra-Gruppe mit Gruppen-Team** und diesen Rollen.
- Die Auswahl zeigt **nur Umgebungen, in denen die Person System Administrator oder System Customizer ist** (direkt oder über Team/Entra-Gruppen-Team). Beim ersten Öffnen prüft das Webpart das einmal (Fortschrittsanzeige), danach kommt das Ergebnis aus dem Browser-Speicher und wird im Hintergrund aufgefrischt. Nach einer neuen Rollenvergabe: oben rechts „Umgebungen neu laden“. Fehlt eine Umgebung trotzdem (Rolle über eine Entra-Gruppe, Umgebung aber noch nie geöffnet – dann ist man dort noch kein Dataverse-Benutzer), hilft „Umgebung fehlt?“ mit der Umgebungs-URL.
- Verbindungen im Ziel legen die Benutzer selbst an (Knopf „Verbindung anlegen“).

## 6. Erster Test im Mandanten

Alle bisherigen Tests liefen mit Testdaten. Bitte einmal live prüfen:

1. Diagnosemodus einschalten (Schritt 4). Der Reiter **„Diagnose“** erscheint nur für Personen, die die Website verwalten dürfen.
2. Eine **Entwicklungs-Umgebung** wählen → **„Lesetests ausführen“**. Wichtig sind:
   - *Zugriff und Solution-Rechte* → grün
   - *Dataverse Global Discovery* → grün. Sonst prüft die Umgebungsliste nur Umgebungen aus make.powerapps.com einzeln (mehr Aufrufe), und Umgebungen, die man nur als Admin verwaltet, erscheinen nicht automatisch (über „Umgebung fehlt?“ wählbar).
   - *Power-Automate-API* und *PowerApps-API* → Ergebnis notieren (Grundlage für Etappe 2 und 3)
3. Optional **„Schreibtest ausführen“** (legt in der Umgebung kurz eine Hilfs-Lösung an und löscht sie wieder).
4. Mit **„Ergebnis kopieren“** das Ergebnis sichern und weitergeben.
5. Einen echten Transfer **Entwicklung → Test** mit einem Konto durchführen, das **nur System Customizer** ist – einmal mit einer Solution, einmal mit einem Cloud-Flow.
6. Diagnosemodus wieder **ausschalten**.

## Gut zu wissen

- **Netzwerk:** Die Browser der Benutzer müssen `api.bap.microsoft.com`, `api.powerapps.com`, `globaldisco.crm.dynamics.com` und die Dataverse-Adressen (`*.crm*.dynamics.com`) erreichen. Das ist bei Power-Platform-Nutzung normalerweise schon der Fall.
- **Browser-Speicher je Person** (für weniger Aufrufe): Umgebungsliste (Namen und Adressen) und Global-Discovery-Antwort bis 24 bzw. 4 Stunden, Ergebnis der Rollenprüfung je Umgebung (erlaubt/nicht erlaubt) bis 7 Tage als Startwert (nach 24 Stunden im Hintergrund neu geprüft), Merker „kein Zugriff“ bis 24 Stunden. Die Einträge bleiben im Browser, bis sie ersetzt bzw. aufgeräumt oder die Websitedaten gelöscht werden. Der Vorname für die Begrüßung gilt nur für die Sitzung. Keine Inhalte aus Solutions, keine Zugangsdaten.
- **Verschieben und Verbindungen:** Die Option „Verschieben“ löscht nach erfolgreichem Import die Inhalte der Solution in der Quelle (Details im README). Verbindungen löscht sie nur, wenn nachweislich niemand sie nutzt; dafür fragt sie zusätzlich die Power-Automate-Schnittstelle (`api.flow.microsoft.com`) nach Flows außerhalb von Solutions. Diese Schnittstelle braucht eine eigene Berechtigung, die das Paket bewusst **nicht** anfordert – ohne sie bleiben Verbindungen beim Verschieben bestehen (mit Hinweis im Bericht). Alles andere funktioniert ohne.
- **Was nicht nötig ist:** keine App-Registrierung, kein Client Secret, keine Anwendungsberechtigungen, kein CoE Starter Kit, keine Power-Automate-Flows im Hintergrund, keine Premium-Lizenz für das Webpart selbst.
