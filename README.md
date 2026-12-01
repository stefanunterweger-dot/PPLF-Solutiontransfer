# PPLF Solution Transfer – SharePoint-Webpart

Mit diesem SPFx-Webpart (React, Fluent UI) überträgst du eine **Power Platform Solution von einem Environment in ein anderes**.
Es läuft direkt auf einer SharePoint-Seite und arbeitet immer **im Kontext des angemeldeten Benutzers**: kein Client Secret, keine eigene App-Registrierung.

![Startseite](preview/screenshots/30-startseite.png)

## Funktionen

| Bereich | Was passiert |
|---|---|
| **Quelle** | Durchsuchbare Environment-Auswahl (virtualisiert, ausgelegt auf ~600 Environments), Liste der nicht verwalteten Solutions mit Suche |
| **Ziel** | Prüft, ob die Solution im Ziel schon existiert (Version, verwaltet/nicht verwaltet), und blockiert ungültige Kombinationen (Downgrade, managed ↔ unmanaged) |
| **Optionen** | Export verwaltet oder nicht verwaltet, Version vor dem Export erhöhen, alle Anpassungen veröffentlichen, Flows aktivieren, nicht verwaltete Anpassungen überschreiben, **Upgrade** (Holding-Solution + DeleteAndPromote), **Backup** der nicht verwalteten Ziel-Solution |
| **Umgebungsvariablen** | Zeigt die Werte aus Quelle und Ziel. Neue Werte für das Ziel gibst du direkt ein, sie werden beim Import gesetzt |
| **Prüfung: benötigte Verbindungen** | Nach Auswahl der Solution zeigt das Webpart, welche Connectoren sie braucht, und mit Ziel, ob es dort passende Verbindungen gibt (✓ vorhanden / ✗ fehlt). Fehlende Verbindungen legt der Benutzer über „Verbindung anlegen“ an: Der Button öffnet den passenden Connector im Maker-Portal des Ziels. Kehrt er ins Webpart zurück, wird die neue Verbindung automatisch erkannt und zugeordnet. Eine offizielle API zum direkten Anlegen gibt es nicht. |
| **Hinweis zum Umfang** | Übertragen wird nur, was in der Solution enthalten ist, und zwar als Kopie. Daten, Verbindungen, Freigaben und Komponenten außerhalb der Solution werden nicht übertragen. |
| **Verbindungsreferenzen** | Ordnet jede Referenz einer Verbindung im Ziel zu, mit Auswahlliste der Verbindungen des passenden Connectors |
| **Ausführung** | `ExportSolutionAsync` → `ImportSolutionAsync` mit Fortschritt in %, Live-Protokoll, Fehlerdetails aus dem Import-Job (fehlende Abhängigkeiten) |
| **Downloads** | Die exportierte Solution-Datei und das Backup kannst du herunterladen |
| **Nur exportieren** | Exportiert die Solution nur als Datei, ohne Ziel |
| **Sicherheit** | Bei Produktions-Zielen ist eine zusätzliche Bestätigung nötig. Import in Produktion und „unmanaged in Produktion“ sind in den Webpart-Einstellungen sperrbar |
| **Verlauf** | Optionale SharePoint-Liste, in die jeder Transfer geschrieben wird. Der Tab „Verlauf“ zeigt die letzten 200 Einträge |

## Design – frei einstellbar

Das Aussehen stellst du in den **Webpart-Einstellungen auf der Seite „Design“** ein (Seite bearbeiten → Webpart → Stift-Symbol → „Weiter“). Änderungen siehst du sofort. Standard ist das ÖBB-Design mit dem offiziellen ÖBB-Logo. Das Design gilt nur für das Webpart, der Rest der SharePoint-Seite bleibt unverändert.

| Bereich | Einstellungen |
|---|---|
| **Vorlage & Farben** | **Design-Vorlage** als Vorschau-Karten: *ÖBB Standard* (Bühne mit Gleis-Motiv, Illustrationen), *ÖBB Leitstand* (kompakt, dunkle Leiste mit Streckennetz, Rahmen), *Hell & klar* (viel Weiß, runde Ecken), *ÖBB Nacht* (dunkle Seite). Eine Vorlage setzt alles auf einmal; danach ist jede Einstellung einzeln änderbar. **Hauptfarbe** (Buttons, Markierungen) und **Zweitfarbe** (Kopfbereich, Schritt-Nummern) mit Farbwähler, Hex-Eingabe und Markenfarben |
| **Logo** | ÖBB-Logo (färbt sich automatisch weiß/rot passend zum Hintergrund), eigenes Logo (Adresse oder Upload) oder kein Logo |
| **Kopfbereich** | Stil *Banner mit Bild*, *Farbfläche* oder *hell*; eingebaute Motive (Gleise, Streckennetz, Tempo, Punkte, Verlauf) oder eigenes Foto per Upload; Abdunkelung; Höhe (kompakt/normal/groß); Begrüßung (`{vorname}` wird ersetzt) und Untertitel |
| **Seite & Karten** | Seitenhintergrund (Farbe, Motiv oder eigenes Bild), Karten mit Schatten/Rahmen/flach, Ecken-Rundung 0–16 px, Abstände, Fortschritts-Anzeige (Gleis) ein/aus, Schriftart |
| **Startseite** | Überschrift und Einleitung |

**Eigene Vorlagen:** Hast du eine Vorlage angepasst („Angepasst – Grundlage: …“), speicherst du sie mit **„Als neue Vorlage speichern“** unter eigenem Namen (bis zu 6). Eigene Vorlagen erscheinen neben den eingebauten, lassen sich später wieder auswählen, nach Änderungen mit **„… aktualisieren“** überschreiben, **umbenennen** und **löschen**. **„Änderungen verwerfen“** stellt die gewählte Vorlage wieder her. Texte (Titel, Begrüßung, Startseite) gehören nicht zur Vorlage und bleiben beim Wechsel erhalten.

**Bilder hochladen:** „Bild hochladen …“ legt die Datei in den **Website-Ressourcen** der aktuellen Website ab (Ordner `PPLF-SolutionTransfer`). Wer die Seite bearbeiten darf, darf das in der Regel auch; Leser der Seite können die Bilder sehen. Fotos werden vor dem Upload automatisch verkleinert (max. 2400 px Breite, Logos max. 256 px Höhe) und neu kodiert – dabei fallen GPS- und Kamera-Daten weg. Alternativ eine Bild-Adresse aus SharePoint eintragen (`/sites/…/bild.jpg` oder `https://<euer-mandant>.sharepoint.com/…`). Aus Datenschutzgründen sind Bilder von fremden Servern gesperrt. Erlaubt sind PNG, JPG, WEBP und GIF.

**Immer lesbar:** Text-auf-Farbe wird automatisch weiß oder dunkel gewählt; ist eine Hauptfarbe für Text zu hell (z. B. Gelb), verwendet das Webpart für Links und Beschriftungen automatisch eine dunklere Variante (WCAG AA). Fehler bleiben bewusst in einem eigenen Rot (#A4262C), Status steht immer auch als Text da. Eigene Fotos im Kopfbereich bekommen einen Verlauf von links, damit Titel und Logo lesbar bleiben.

**Schrift:** *Frutiger Next* wird verwendet, wenn sie auf den Geräten vorhanden ist (lizenzpflichtig, wird nicht mitgeliefert), sonst Segoe UI bzw. Arial.

**Logo:** Vektor-Wortmarke aus [Simple Icons](https://simpleicons.org) (CC0), dort nach der offiziellen ÖBB-Logo-Seite (presse.oebb.at) nachgezeichnet. Die Marke gehört den ÖBB.

Technisch: `design/designSettings.ts` berechnet aus den Einstellungen ein Fluent-UI-Theme (über `ThemeProvider`, kein globales `loadTheme`) und CSS-Variablen (`--pplf-…`), die auch in Dialogen und Panels gelten (`design/DesignScope.tsx`). Die Einstellungsseite steht in `propertyPane/designPage.ts`; Farb- und Bildfeld sind eigene Property-Pane-Felder ohne Zusatzbibliothek.

In der Vorschau (`preview/index.html`) öffnet **„Design bearbeiten“** dieselbe Einstellungsseite.

![Einstellungsseite „Design“](preview/screenshots/37-einstellungen-design.png)

| Vorlage „ÖBB Leitstand“ | Vorlage „Hell & klar“ | Vorlage „ÖBB Nacht“ | Eigene Farben |
|---|---|---|---|
| ![Leitstand](preview/screenshots/43-vorlage-leitstand.png) | ![Hell](preview/screenshots/40-vorlage-hell.png) | ![Nacht](preview/screenshots/39-vorlage-nacht.png) | ![Eigene Farben](preview/screenshots/41-eigene-farben.png) |

![Eigene Vorlage gespeichert](preview/screenshots/44-eigene-vorlage.png)

### Verwendete Schnittstellen

Das Webpart greift **nicht** auf die CoE-Starter-Kit-Tabellen zu. Es verwendet nur:

- **Power Platform Admin API (BAP)**: Liste der Environments. Admin-Sicht und Benutzer-Sicht werden je einmal mit Paging abgefragt, zusammengeführt und 30 Minuten im Browser zwischengespeichert.
- **Dataverse Web API** von Quelle und Ziel:
  - Lesen: `solutions`, `solutioncomponents`, `workflows`, `environmentvariabledefinitions`, `connectionreferences`
  - Prüfungen: `WhoAmI`, `RetrieveUserSetOfPrivilegesByNames` (Rechte, inklusive Rollen aus Entra-Gruppen-Teams), `RetrieveMissingDependencies`, `StageSolution`
  - Transfer: `ExportSolutionAsync`, `DownloadSolutionExportData`, `ImportSolutionAsync`, `DeleteAndPromoteAsync`, `PublishAllXmlAsync`, `asyncoperations`, `importjobs`
  - Bei älteren Environments greift automatisch ein Fallback auf die synchronen Aktionen.
- **PowerApps API**: Verbindungen im Ziel-Environment für die Verbindungsreferenzen.

Auch bei großen Tenants gibt es keine Schleifen pro Benutzer, Gruppe oder Environment. Pro Transfer laufen nur wenige, gezielt gefilterte Abfragen.

## Was kann übertragen werden?

Die Startseite fragt **„Was möchtest du übertragen?“**:

| Kachel | Stand |
|---|---|
| **Solution** | ✔ fertig |
| **Cloud-Flow** | ✔ Flows, die in Dataverse liegen (Solution-Flows); „Meine Flows“ außerhalb von Dataverse folgt in Etappe 2 |
| **Canvas-App** | ✔ Apps, die in Dataverse liegen; Apps außerhalb von Dataverse folgen in Etappe 3 |
| **Agent** | ✔ Copilot-Studio-Agents, werden im Ziel automatisch bereitgestellt und veröffentlicht |

So funktioniert es bei Flow, App und Agent:
- Das Webpart packt das Objekt in ein **vorübergehendes Transfer-Paket** in der Quelle (`pplf_xfer_<typ>_<id>`). Benötigte Teile wie Verbindungsreferenzen und Umgebungsvariablen nimmt es mit (`AddSolutionComponent` mit `AddRequiredComponents`).
- Danach laufen alle bekannten Prüfungen und der Solution-Transfer.
- Am Ende wird das Paket in der Quelle wieder entfernt. Die Komponenten selbst bleiben unverändert.
- Weil der Paketname je Objekt fest ist, **aktualisiert** ein erneuter Transfer das Ziel, statt ein Duplikat anzulegen.

Nach jedem Transfer zeigt das Webpart eine Checkliste **„Jetzt noch erledigen“** mit Direktlinks, z. B. Flow einschalten oder Quell-Flow ausschalten, App teilen, Anmeldung und Kanäle des Agents einrichten.

**Diagnosemodus (für Admins):** Ist in den Webpart-Einstellungen *Diagnosemodus* aktiv, erscheint der Tab „Diagnose“. Er prüft, welche Microsoft-Schnittstellen in eurem Tenant aus SharePoint funktionieren. Das ist die Grundlage für Etappe 2 und 3. Das Ergebnis lässt sich per „Ergebnis kopieren“ weitergeben.

Konzept und weitere Etappen: [docs/Konzept-Flows-Apps-Agents.md](docs/Konzept-Flows-Apps-Agents.md)

## Installation

1. **Paket bereitstellen:** `sppkg/pplf-solution-transfer.sppkg` in den App-Katalog hochladen und *mandantenweit bereitstellen* auswählen.
2. **API-Zugriff genehmigen.** Dafür gibt es zwei Wege:
   - SharePoint Admin Center → *Erweitert → API-Zugriff* → die Anfragen **Dynamics CRM / user_impersonation** und **PowerApps Service / User** genehmigen, **oder**
   - `scripts/Grant-SolutionTransferPermissions.ps1` ausführen. Das Skript läuft über Microsoft Graph im Kontext des angemeldeten Benutzers.
3. **Protokoll-Liste (optional):**
   ```powershell
   .\scripts\New-SolutionTransferLogList.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site>
   ```
   Das Skript fragt die Client ID deiner PnP-App-Registrierung ab und meldet sich interaktiv an.
   Es stellt die Liste so ein, dass **jeder Benutzer nur seine eigenen Einträge sieht und bearbeitet** (Zugriff auf Elementebene). Site-Besitzer sehen alle Einträge. Indizes auf „Erstellt von“ und „Erstellt“ halten die Liste auch bei mehr als 5.000 Einträgen schnell.
4. Das Webpart **„Solution Transfer“** auf einer Seite einfügen und in den Einstellungen die Protokoll-Liste auswählen.

### Berechtigungen der Benutzer

Das Webpart erklärt das den Benutzern selbst (oben „Welche Rechte brauche ich?“) und prüft die Rechte live, sobald Quelle und Ziel gewählt sind.

| Wo | Rolle | Wofür |
|---|---|---|
| Quelle | **System Customizer** (oder System Administrator) | Solutions lesen, exportieren, Version erhöhen |
| Ziel | **System Customizer** (oder System Administrator) | Solutions importieren, Tabellen anlegen, Prozesse aktivieren |
| Ziel | **System Administrator** | nur, wenn die Solution **Plug-ins** oder **Sicherheitsrollen** enthält |
| Quelle und Ziel | zusätzlich **Environment Maker** | damit das Environment sicher in der Auswahl erscheint |
| Azure Key Vault | „Key Vault Secrets User“ | nur für Umgebungsvariablen vom Typ „Geheimnis“ |

- **Empfehlung für Admins:** je Environment eine Entra-Gruppe mit einem Gruppen-Team und den Rollen *System Customizer* und *Environment Maker*. Owner-Teams zählen für die Environment-Liste nicht.
- **Environment-Liste:** Power-Platform-Admins sehen alle Environments. Alle anderen sehen die Environments, in denen sie Environment Maker oder System Administrator sind. Fehlt eines, z. B. bei einem reinen System Customizer, hilft „Environment fehlt?“: Die Benutzer geben die Environment-URL ein. Solche Environments gelten aus Sicherheitsgründen als **Produktion**, weil ihr Typ unbekannt ist.
- **Verbindungen:** Angeboten werden nur Verbindungen, die dem Benutzer gehören oder mit ihm geteilt sind. Fehlende legt er über „Verbindung anlegen“ an.
- **Link für Rechte-Anfrage:** In den Webpart-Einstellungen lässt sich ein Formular- oder Ticket-Link hinterlegen. Er wird Benutzern angezeigt, denen Rechte fehlen.

### Prüfung vor dem Transfer

Nach Auswahl der Solution zeigt der Abschnitt „Prüfung“:

1. **Inhalt der Solution:** Apps, Cloud-Flows (mit Namen), Tabellen, Umgebungsvariablen usw.
2. **Vollständigkeit:** Komponenten, die die Solution braucht, aber nicht enthält. Außerdem benötigte Solutions, die im Ziel fehlen.
3. **Deine Rechte:** Ampel für Quelle und Ziel. Fehlt ein Pflichtrecht, ist „Transfer starten“ gesperrt. „Rechte erneut prüfen“ lädt die Rechte neu, z. B. nach einer Rollenvergabe.
4. **Benötigte Verbindungen:** siehe oben.

Beim Transfer prüft das Ziel das Paket zusätzlich vorab (`StageSolution`). Fehlen dort Abhängigkeiten, startet der Import gar nicht erst, und das Protokoll listet auf, was fehlt.

![Prüfung mit Route, Gleis und Ampel-Übersicht](preview/screenshots/31-flow-oben.png)

![Ergebnis mit Checkliste](preview/screenshots/34-ergebnis.png)

## Webpart-Einstellungen

| Einstellung | Standard |
|---|---|
| Titel | Solution Transfer |
| Standardmäßig als verwaltet exportieren | Ja |
| Import in Produktions-Environments erlauben | Ja (mit Bestätigung) |
| Nicht verwaltete Solutions in Produktion erlauben | Nein |
| Protokoll-Liste | Auswahl aus den Listen der Site |
| Link für Rechte-Anfrage | leer (optional, z. B. Formular oder Ticket-Link) |
| Diagnosemodus (für Admins) | Aus |
| **Seite „Design“** | ÖBB Standard – siehe [Design – frei einstellbar](#design--frei-einstellbar) |

## Hinweise und Grenzen

- **Verwaltete Solutions lassen sich nicht exportieren.** In der Quelle werden deshalb nur nicht verwaltete Solutions angezeigt, und ein Backup ist nur für nicht verwaltete Ziel-Solutions möglich. Bewahre die heruntergeladene Datei jedes Transfers als Versionsstand auf.
- **Upgrade** setzt voraus, dass die Solution im Ziel verwaltet installiert ist und die neue Version höher ist. Komponenten, die in der neuen Version fehlen, werden im Ziel gelöscht.
- **Lange Importe** (bis 90 Minuten) überwacht das Webpart per Polling. Wird die Seite geschlossen, läuft der Import im Ziel trotzdem weiter. Den Stand siehst du im Maker-Portal unter *Solutions → Verlauf*.
- **Abhängigkeiten:** Fehlt im Ziel eine benötigte Solution, zeigt das Webpart das schon in der Prüfung an. Beim Transfer prüft das Ziel das Paket vorab, und das Protokoll nennt die fehlenden Komponenten.
- **Nicht verwalteter Import:** Danach werden im Ziel *alle* Anpassungen veröffentlicht, auch noch unveröffentlichte Änderungen anderer Personen.
- **Rechteprüfung ist keine Garantie:** Rechte für Key Vault, Verbindungen oder einzelne Komponenten zeigen sich unter Umständen erst beim Import. Das Webpart übersetzt bekannte Fehlercodes dann in verständliche Hinweise.
- **Im Tenant zu testen:** Mehrere Dataverse-Funktionen haben einen automatischen Fallback, falls sie in eurer Umgebung nicht wie dokumentiert antworten: die Sammelabfrage der Rechte, `StageSolution` mit Upload-ID und `PublishAllXmlAsync`. Am besten einmal mit einem Konto testen, das nur System Customizer ist.

## Entwicklung

```bash
npm install
npm run build                    # Lint + Build + .sppkg (sharepoint/solution/)
npm start                        # Hosted Workbench
node preview/build-preview.mjs   # Vorschau mit Testdaten -> preview/index.html
```

- SPFx 1.24.2 (Heft), React 18, Fluent UI 8, Node 22
- Code: `src/webparts/solutionTransfer/`
  - `services/PowerPlatformService.ts`: BAP-API und Verbindungen
  - `services/DataverseService.ts`: Export, Import, Polling, Umgebungsvariablen, Verbindungsreferenzen
  - `services/TransferService.ts`: Ablaufsteuerung
  - `services/LogService.ts`: SharePoint-Protokoll
  - `components/`: Oberfläche
- `preview/`: Vorschau mit simulierten Daten (600 Environments). Es gibt keine echten Aufrufe.
