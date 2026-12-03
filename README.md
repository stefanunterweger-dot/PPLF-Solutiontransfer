# PPLF Power Platform Transfer – SharePoint-Webpart

Mit diesem SPFx-Webpart (React, Fluent UI) überträgst du eine **Power Platform Solution von einem Environment in ein anderes**.
Es läuft direkt auf einer SharePoint-Seite und arbeitet immer **im Kontext des angemeldeten Benutzers**: kein Client Secret, keine eigene App-Registrierung.

![Startseite](preview/screenshots/30-startseite.png)

## Funktionen

| Bereich | Was passiert |
|---|---|
| **Quelle** | Durchsuchbare Environment-Auswahl (virtualisiert, ausgelegt auf ~600 Environments), Liste der nicht verwalteten Solutions mit Suche |
| **Ziel** | Prüft, ob die Solution im Ziel schon existiert (Version, verwaltet/nicht verwaltet), und blockiert ungültige Kombinationen (Downgrade, managed ↔ unmanaged) |
| **Optionen** | Export verwaltet oder nicht verwaltet, Version vor dem Export erhöhen, Änderungen der Solution gezielt veröffentlichen, Flows aktivieren, nicht verwaltete Anpassungen überschreiben, **Upgrade** (Holding-Solution + DeleteAndPromote), **Backup** der nicht verwalteten Ziel-Solution, **Verschieben** – nach erfolgreichem Import in der Quelle löschen (Standard: aus; siehe unten) |
| **Umgebungsvariablen** | Zeigt die Werte aus Quelle und Ziel. Neue Werte für das Ziel gibst du direkt ein, sie werden beim Import gesetzt |
| **Prüfung: benötigte Verbindungen** | Nach Auswahl der Solution zeigt das Webpart, welche Connectoren sie braucht, und mit Ziel, ob es dort passende Verbindungen gibt (✓ vorhanden / ✗ fehlt). Fehlende Verbindungen legt der Benutzer über „Verbindung anlegen“ an: Der Button öffnet den passenden Connector im Maker-Portal des Ziels. Kehrt er ins Webpart zurück, wird die neue Verbindung automatisch erkannt und zugeordnet. Eine offizielle API zum direkten Anlegen gibt es nicht. |
| **Hinweis zum Umfang** | Übertragen wird nur, was in der Solution enthalten ist, und zwar als Kopie. Daten, Verbindungen, Freigaben und Komponenten außerhalb der Solution werden nicht übertragen. |
| **Verbindungsreferenzen** | Ordnet jede Referenz einer Verbindung im Ziel zu, mit Auswahlliste der Verbindungen des passenden Connectors |
| **Ausführung** | `ExportSolutionAsync` → `ImportSolutionAsync` mit Fortschritt in %, Live-Protokoll, Fehlerdetails aus dem Import-Job (fehlende Abhängigkeiten) |
| **Downloads** | Die exportierte Solution-Datei und das Backup kannst du herunterladen |
| **Nur exportieren** | Exportiert die Solution nur als Datei, ohne Ziel |
| **Sicherheit** | Bei Produktions-Zielen ist eine zusätzliche Bestätigung nötig. Import in Produktion und „unmanaged in Produktion“ sind in den Webpart-Einstellungen sperrbar |
| **Verlauf** | Optionale SharePoint-Liste, in die jeder abgeschlossene Transfer geschrieben wird. Der Tab „Verlauf“ zeigt die eigenen Einträge (Website-Verwaltung: alle), 50 je Seite mit „Ältere Transfers laden“ |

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

Das Webpart greift **nicht** auf die CoE-Starter-Kit-Tabellen zu. Alle Daten kommen **live** über Microsoft-Schnittstellen, immer **im Namen der angemeldeten Person** (delegierte Berechtigungen, kein Client Secret, keine eigene App):

| Schnittstelle | Berechtigung | Wofür |
|---|---|---|
| **Power Platform Admin API (BAP)** `api.bap.microsoft.com` | PowerApps Service / User | Kandidaten für die Umgebungsliste: Benutzer-Sicht (wie make.powerapps.com) und Admin-Sicht, je ein gepagter Aufruf, nur Umgebungen mit Dataverse. Angezeigt werden davon nur die, in denen die Person **System Administrator oder System Customizer** ist (siehe Rollenfilter) |
| **Dataverse Global Discovery** `globaldisco.crm.dynamics.com` | Dynamics CRM / user_impersonation | Vorfilter des Rollenfilters (ein Aufruf, je Person 4 h gemerkt): kein Dataverse-Benutzer → ausblenden, System Administrator → anzeigen, je ohne weiteren Aufruf; ergänzt Umgebungen, in denen man Dataverse-Benutzer ist, aber in keiner BAP-Sicht steht (z. B. reiner System Customizer) |
| **PowerApps API** `api.powerapps.com` | PowerApps Service / User | Verbindungen im Ziel (für Verbindungsreferenzen) |
| **Dataverse Web API** von Quelle und Ziel | Dynamics CRM / user_impersonation | siehe unten |
| **SharePoint REST** der aktuellen Website | (Webpart-Kontext) | Protokoll-Liste lesen/schreiben, Vorname für die Begrüßung, Bild-Upload in die Website-Ressourcen |

Dataverse Web API im Einzelnen:
- **Lesen:** `solutions`, `solutioncomponents`, `workflows` (inkl. `clientdata` eines gewählten Flows), `canvasapps`, `bots`, `environmentvariabledefinitions`, `connectionreferences`, `publishers`, `organizations`, `systemusers` (`accessmode`), `EntityDefinitions` (Typcodes, Tabellen- und Spaltennamen), `roles`, `appmodules`, `webresourceset`, `importjobs`, `asyncoperations`
- **Prüfen:** `WhoAmI`, `RetrieveUserSetOfPrivilegesByNames` (Rechte inkl. Rollen aus Entra-Gruppen-Teams; Rückfall `RetrieveUserPrivilegeByPrivilegeName`), `RetrieveMissingDependencies`, `RetrieveCurrentOrganization` (Umgebung per URL), `StageSolution`
- **Übertragen:** `ExportSolutionAsync`, `DownloadSolutionExportData`, `ImportSolutionAsync`, `DeleteAndPromoteAsync`, `PublishAllXmlAsync`, `PvaPublish` (Agents); Rückfall auf die synchronen Aktionen bei älteren Umgebungen
- **Hilfs-Lösung (Flow, App, Agent) in der Quelle:** `solutions` anlegen/ändern/löschen, `AddSolutionComponent`, `RemoveSolutionComponent`
- **Diagnose (nur Website-Verwaltung, nur per Klick):** Lesetests gegen Power-Automate-API, PowerApps-Apps-API und `listPackageResources` sowie ein Schreibtest mit einer Hilfs-Lösung

### Ressourcenschonend

Es gibt keine Schleifen pro Benutzer, Gruppe oder Umgebung. Zusätzlich:

| Was | Wie |
|---|---|
| **Umgebungsliste** | Kandidaten je Person bis 4 Stunden im Browser gemerkt (0 Aufrufe), bis 24 Stunden sofort angezeigt und still im Hintergrund erneuert. **Rollenfilter:** Global Discovery entscheidet ohne weiteren Aufruf, wo man kein Benutzer bzw. System Administrator ist (ist man nirgends Dataverse-Benutzer, wird gar nichts geprüft); nur der Rest wird geprüft (2 kleine Aufrufe je Umgebung, höchstens 100 je Durchlauf – der Rest beim nächsten Laden). Prüfergebnisse 24 h ohne Aufruf, danach bis 7 Tage sofort verwendet und still im Hintergrund neu geprüft. „Umgebungen neu laden“ holt alles frisch |
| **Rechte** | ein Aufruf-Paket je Umgebung für alle Rechte – dieselbe Umgebung als Quelle und Ziel wird nicht doppelt geprüft, nach einem Transfer nicht erneut |
| **Quell-Analyse** | Inhalt, Variablen, Verbindungsreferenzen und Abhängigkeiten 5 Minuten zwischengespeichert – ein Zielwechsel liest nur das Ziel. Nach einem Transfer und bei „Solutions neu laden“ wird frisch gelesen |
| **Namen der Abhängigkeiten** | gebündelt: ein Aufruf je Komponententyp (Blöcke zu 40) statt einer je Komponente, für die Sitzung gemerkt |
| **Benötigte Solutions im Ziel** | ein Aufruf für alle |
| **Warten auf Export/Import** | gestaffelt: 5 s in der ersten Minute, dann 10 s, 20 s, 30 s; Fortschritt nur jede dritte Abfrage; im verborgenen Tab höchstens alle 30 s (10-Minuten-Import: ca. 70 statt 240 Abfragen) |
| **Drosselung (429/503/504)** | zentrale Wiederholung mit `Retry-After` (sonst 1 s / 2 s / 4 s, höchstens 60 s), bis zu drei Wiederholungen; 429 immer, 503/504 nur bei lesenden Aufrufen – schreibende Aufrufe werden dann nie doppelt ausgeführt |
| **Neue Verbindungen erkennen** | nur im sichtbaren Tab, alle 30 s, Ende nach 5 Minuten |
| **Objektliste / Suche** | 5 Minuten zwischengespeichert (Knopf „Liste neu laden“); vollständige Listen werden im Browser gefiltert; Server-Suche erst ab 2 Zeichen und 600 ms Pause |
| **Verlauf** | 50 Einträge je Seite; die erste Seite wird beim Reiterwechsel nicht neu geladen (erst nach einem Transfer oder „Neu laden“) |

## Was kann übertragen werden?

Die Startseite fragt **„Was möchtest du übertragen?“**:

| Kachel | Stand |
|---|---|
| **Solution** | ✔ fertig |
| **Cloud-Flow** | ✔ Flows, die in Dataverse liegen (Solution-Flows); „Meine Flows“ außerhalb von Dataverse folgt in Etappe 2 |
| **Canvas-App** | ✔ Apps, die in Dataverse liegen; Apps außerhalb von Dataverse folgen in Etappe 3 |
| **Agent** | ✔ Copilot-Studio-Agents, werden im Ziel automatisch bereitgestellt und veröffentlicht |

So funktioniert es bei Flow, App und Agent:
- **Nur, was noch in keiner Solution steckt:** Flows, Apps und Agents, die schon in einer (nicht verwalteten) Solution enthalten sind, erscheinen in der Auswahl nicht – sie werden über die Kachel „Solution“ mit der ganzen Solution übertragen. Nicht als Solution zählen die Standard- und System-Solutions, die Hilfs-Pakete des Webparts und die ausgeblendeten Microsoft-Vorlagen. Dafür liest das Webpart einmal die Solutions der Umgebung und deren Flows/Apps/Agents (1 Aufruf + 1 je 40 Solutions, 5 Minuten gemerkt).
- Das Webpart packt das Objekt in ein **vorübergehendes Transfer-Paket** in der Quelle (`pplf_xfer_<typ>_<id>`). Benötigte Teile wie Verbindungsreferenzen und Umgebungsvariablen nimmt es mit (`AddSolutionComponent` mit `AddRequiredComponents`).
- Danach laufen alle bekannten Prüfungen und der Solution-Transfer.
- Am Ende wird das Paket in der Quelle wieder entfernt. Die Komponenten selbst bleiben unverändert.
- Weil der Paketname je Objekt fest ist, **aktualisiert** ein erneuter Transfer das Ziel, statt ein Duplikat anzulegen.

Nach jedem Transfer zeigt das Webpart eine Checkliste **„Jetzt noch erledigen“** mit Direktlinks, z. B. Flow einschalten oder Quell-Flow ausschalten, App teilen, Anmeldung und Kanäle des Agents einrichten.

**Diagnosemodus (für Admins):** Ist in den Webpart-Einstellungen *Diagnosemodus* aktiv, erscheint der Tab „Diagnose“ – nur für Personen, die die Website verwalten dürfen. Dort gibt es auch **„Solution-Namen auswerten“**: Es listet für eine Umgebung Solutions mit wiederkehrendem Namen und Zufallskürzel (z. B. aus Microsoft-Lists-Vorlagen), zeigt, ob sie schon ausgeblendet sind, und kopiert fehlende Muster für die Einstellung „Ausgeblendete Solutions“.

![Diagnose: wiederkehrende Solution-Namen](preview/screenshots/46-diagnose-solution-namen.png) Er prüft, welche Microsoft-Schnittstellen in eurem Tenant aus SharePoint funktionieren. Das ist die Grundlage für Etappe 2 und 3. Das Ergebnis lässt sich per „Ergebnis kopieren“ weitergeben.

Konzept und weitere Etappen: [docs/Konzept-Flows-Apps-Agents.md](docs/Konzept-Flows-Apps-Agents.md)

## Installation

Eine Schritt-für-Schritt-Checkliste mit allen Vorbereitungen steht in **[docs/Einrichtung.md](docs/Einrichtung.md)**.

1. **Paket bereitstellen:** `sppkg/pplf-power-platform-transfer.sppkg` in den App-Katalog hochladen und *mandantenweit bereitstellen* auswählen.
2. **API-Zugriff genehmigen.** Dafür gibt es zwei Wege:
   - SharePoint Admin Center → *Erweitert → API-Zugriff* → die Anfragen **Dynamics CRM / user_impersonation** und **PowerApps Service / User** genehmigen, **oder**
   - `scripts/Grant-PowerPlatformTransferPermissions.ps1` ausführen. Das Skript läuft über Microsoft Graph im Kontext des angemeldeten Benutzers, erteilt nur **delegierte** Berechtigungen und überspringt, was andere SPFx-Lösungen schon erteilt haben.
3. **Protokoll-Liste (optional):**
   ```powershell
   .\scripts\New-PowerPlatformTransferLogList.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/<site>
   ```
   Das Skript fragt die Client ID deiner PnP-App-Registrierung ab und meldet sich interaktiv an.
   Es stellt die Liste so ein, dass **jeder Benutzer nur seine eigenen Einträge sieht und bearbeitet** (Zugriff auf Elementebene). Site-Besitzer sehen alle Einträge. Indizes auf „Erstellt von“ und „Erstellt“ halten die Liste auch bei mehr als 5.000 Einträgen schnell.
4. Das Webpart **„Power Platform Transfer“** auf einer Seite einfügen und in den Einstellungen die Protokoll-Liste auswählen.

### Berechtigungen der Benutzer

Das Webpart erklärt das den Benutzern selbst (oben „Welche Rechte brauche ich?“) und prüft die Rechte live, sobald Quelle und Ziel gewählt sind.

| Wo | Rolle | Wofür |
|---|---|---|
| Quelle | **System Customizer** (oder System Administrator) | Solutions lesen, exportieren, Version erhöhen; bei Flow, App und Agent zusätzlich die Hilfs-Lösung anlegen, füllen und löschen |
| Ziel | **System Customizer** (oder System Administrator) | Solutions importieren, Tabellen anlegen, Prozesse aktivieren |
| Ziel | **System Administrator** | nur, wenn die Solution **Plug-ins** oder **Sicherheitsrollen** enthält |
| Quelle und Ziel | **Environment Maker** | für das Webpart nicht nötig – entscheidend ist, dass die Person in der Umgebung Dataverse-Benutzer ist (siehe unten) |
| Azure Key Vault | „Key Vault Secrets User“ | nur für Umgebungsvariablen vom Typ „Geheimnis“ |

- **Empfehlung für Admins:** je Environment eine Entra-Gruppe mit einem Gruppen-Team und der Rolle *System Customizer*. Wer die Rolle nur über ein Gruppen-Team hat und die Umgebung noch nie geöffnet hat, ist dort noch kein Dataverse-Benutzer – die Umgebung einmal über „Umgebung fehlt?“ per URL hinzufügen.
- **Environment-Liste:** Jede Person sieht nur Umgebungen mit Dataverse, in denen sie **System Administrator oder System Customizer** ist – direkt, über ein Team oder ein Entra-Gruppen-Team. Erkannt wird das an den Rechten „Anpassungen exportieren“ **und** „Anpassungen importieren“, die beide Rollen haben. Kandidaten sind die Umgebungen aus make.powerapps.com, die als Admin verwalteten und die aus Global Discovery (dort ist man Dataverse-Benutzer – so erscheinen auch reine System Customizer ohne Maker-Rolle). Fehlt eine (z. B. Rolle über eine Entra-Gruppe, Umgebung aber noch nie geöffnet), hilft „Umgebung fehlt?“ mit der Environment-URL. Selbst hinzugefügte Umgebungen bleiben sichtbar; die Rechte prüft das Webpart bei der Auswahl.

  ![Dialog „Umgebung fehlt?“](preview/screenshots/45-umgebung-fehlt.png)

- **„Kein Zugriff“:** Umgebungen, in denen die Prüfung keinen Zugriff ergab, werden ausgegraut und ans Ende sortiert. Der Merker gilt 24 Stunden je Person; „Umgebungen neu laden“ (oben rechts) setzt ihn zurück.
- **Verbindungen:** Angeboten werden nur Verbindungen, die dem Benutzer gehören oder mit ihm geteilt sind. Fehlende legt er über „Verbindung anlegen“ an. Bei jeder Verbindung steht, **mit welchem Konto** die Aktionen im Ziel laufen („Läuft als: deine Verbindung“ bzw. z. B. „svc-powerplatform@…“). Bei Zielen vom Typ Produktion weist das Webpart darauf hin, wenn eine persönliche Verbindung gewählt ist (Empfehlung: Service-Konto). Zusätzlich zeigt es, **mit welchem Konto die Verbindung in der Quelle läuft**, und warnt, wenn im Ziel ein anderes Konto gewählt ist (z. B. Quelle: Service-Konto, Ziel: eigene Verbindung). Vorbelegt wird bevorzugt eine Verbindung mit demselben Konto wie in der Quelle; legt man diese danach an (beim Anlegen mit dem Service-Konto anmelden) oder lässt sie sich teilen, wechselt die Zuordnung beim Neuladen automatisch. Dafür liest das Webpart die Verbindungen der Quelle (ein Aufruf je Quelle, zwischengespeichert); nicht geteilte Verbindungen anderer Personen fragt es einzeln ab (höchstens 10) – liefert die API dazu nichts, steht dort „ein anderes Konto (Verbindung nicht mit dir geteilt)“. Microsoft-365-Verbindungen wie SharePoint oder Outlook lassen sich nicht teilen – eine Service-Konto-Verbindung kann dann nur das Service-Konto selbst zuordnen.
- **Link für Rechte-Anfrage:** In den Webpart-Einstellungen lässt sich ein Formular- oder Ticket-Link hinterlegen. Er wird Benutzern angezeigt, denen Rechte fehlen.

### Prüfung vor dem Transfer

Nach Auswahl der Solution zeigt der Abschnitt „Prüfung“:

1. **Inhalt der Solution:** Apps, Cloud-Flows, Tabellen, Rollen, Umgebungsvariablen usw. – Flows, Prozesse, Tabellen, Canvas- und Model-driven Apps sowie Rollen auch mit Namen („Namen anzeigen“).
2. **Vollständigkeit:** Komponenten, die die Solution braucht, aber nicht enthält (Microsofts Prüfung `RetrieveMissingDependencies`). Fehlt etwas, ist **„Transfer starten“ gesperrt**. Mit **„Fehlende Teile hinzufügen“** nimmt das Webpart genau diese Teile in die Quell-Solution auf (eine fehlende Spalte als Spalte, eine fehlende Tabelle vollständig; ein Aufruf je Teil, nur auf Klick) und prüft danach neu. Gibt es die Teile im Ziel schon, kann man das bestätigen („Trotzdem übertragen“) – das Ziel prüft vor dem Import ohnehin selbst (`StageSolution`). Außerdem: benötigte verwaltete Solutions, die im Ziel fehlen.
3. **Deine Rechte:** Ampel für Quelle und Ziel. Fehlt ein Pflichtrecht, ist „Transfer starten“ gesperrt. „Rechte erneut prüfen“ lädt die Rechte neu, z. B. nach einer Rollenvergabe.
4. **Benötigte Verbindungen:** siehe oben. Beim Übertragen eines einzelnen Cloud-Flows (Kachel „Cloud-Flow“) weist das Webpart darauf hin, wenn der Flow Verbindungen direkt nutzt (ohne Verbindungsreferenz): Diese müssen nach dem Transfer im Ziel im Flow neu ausgewählt werden. Bei Solutions wird das nicht geprüft (Flows in Solutions verwenden in der Regel Verbindungsreferenzen).

![Vollständigkeit: fehlendes Teil mit einem Klick hinzufügen](preview/screenshots/48-vollstaendigkeit-fehlt.png)

**Veröffentlichen vor dem Export:** Standardmäßig veröffentlicht das Webpart vor dem Export **nur die Teile dieser Solution** (Tabellen samt Spalten, Formularen und Ansichten, Webressourcen, globale Auswahlen, modellgesteuerte Apps – über `PublishXml`). Unveröffentlichte Änderungen daran kämen sonst nicht mit. Andere Tabellen und Teile der Umgebung bleiben unberührt; offene Änderungen anderer an genau diesen Tabellen werden mitveröffentlicht. Klappt das gezielte Veröffentlichen von Auswahlen oder Apps nicht, steht das als Warnung im Protokoll. Die frühere Option „Alle Anpassungen der Umgebung veröffentlichen“ gibt es nicht mehr – wer das braucht, führt es im Maker-Portal aus. Canvas-Apps und Flows werden darüber nicht veröffentlicht.

**Verschieben (optional, Standard: aus):** Unter „Optionen → Import“ lässt sich wählen, dass die Solution nach **erfolgreichem** Import in der Quelle **samt Inhalt** gelöscht wird.

- **Nur bei Solutions ohne Tabellen.** Enthält die Solution Tabellen, Spalten, Beziehungen, Schlüssel oder Geschäftsprozessflüsse, ist die Option ausgeblendet: Deren Datensätze werden nicht übertragen. Ebenso bei verwalteten Solutions, beim reinen Export und bei einzelnen Flows, Apps oder Agents.
- **Gelöscht werden** Cloud-Flows, Canvas-Apps, modellgesteuerte Apps, Agents, Umgebungsvariablen und Verbindungsreferenzen, danach die Solution selbst und Verbindungen, die sonst niemand nutzt. Alle anderen Arten (z. B. Sicherheitsrollen, Webressourcen, Siteübersichten, klassische Workflows, Desktop-Flows, KI-Modelle, benutzerdefinierte Connectoren) bleiben – mit Grund.
- **Bleibt bestehen (mit Grund):** was andere Flows, Apps oder Solutions verwenden (Dataverse-Funktion `RetrieveDependenciesForDelete`, Mitgliedschaft in anderen Solutions) – samt allem, was dieses Bleibende selbst verwendet –, verwaltete Teile, Flows mit HTTP-Auslöser (andere Systeme könnten die alte Adresse aufrufen) und Canvas-Apps mit gespeicherten, aber nicht veröffentlichten Änderungen.
- **Vorab-Anzeige:** Sobald die Option gewählt ist, zeigt das Webpart, was gelöscht würde und was warum bleibt. Im Bestätigungsdialog ist ein eigenes Häkchen „Ich bestätige das endgültige Löschen“ Pflicht. Gelöscht wird nur, was dort bestätigt wurde.
- **Abgleich mit dem Ziel nach dem Import:** Gelöscht wird nur, was im Ziel angekommen und lauffähig ist – Flows, die in der Quelle an waren, müssen im Ziel eingeschaltet sein; Verbindungsreferenzen müssen im Ziel zugeordnet sein; Umgebungsvariablen mit Wert in der Quelle brauchen im Ziel einen Wert; Agents müssen im Ziel bereitgestellt und – wenn sie in der Quelle veröffentlicht sind – auch dort veröffentlicht sein. Wiedergefunden werden die Teile im Ziel über ihren eindeutigen Namen (Canvas-Apps bekommen beim Import eine neue ID), Flows über ihre ID. Meldet der Import-Job Probleme oder ist er nicht lesbar, ist ein Schritt danach im Ziel fehlgeschlagen, oder konnten modellgesteuerte Apps bzw. Auswahlen vor dem Export nicht veröffentlicht werden, wird nichts gelöscht.
- **Ablauf:** Flows werden erst direkt vor ihrem Löschen ausgeschaltet; klappt das Löschen nicht, werden sie wieder eingeschaltet. Gelöscht wird in sicherer Reihenfolge (wer etwas verwendet, vor dem Verwendeten). Danach wird die Solution selbst gelöscht – auch wenn einzelne Teile bleiben: Diese bleiben einzeln (außerhalb einer Solution) in der Quelle bestehen und stehen mit Namen und Grund im Bericht und in der Ergebnismeldung.
- **Verbindungen** werden nur gelöscht, wenn sie **nachweislich niemand mehr nutzt**: von dir angelegt, mit deinem Konto angemeldet (oder im Ziel ist eine Verbindung mit demselben Konto zugeordnet), nicht geteilt, keine andere Verbindungsreferenz, kein anderer Flow (Dataverse und Power-Automate-Schnittstelle) und keine App mit demselben Connector, auf die du Zugriff hast (eigene und mit dir geteilte). Eine nur aus dem Verbindungsnamen vermutete Kontoangabe zählt dabei nie als sicher. Ist etwas davon nicht prüfbar – z. B. weil das Webpart keine Berechtigung für die Power-Automate-Schnittstelle hat –, bleibt die Verbindung bestehen und der Grund steht im Bericht.
- **Sicherung:** Bei nicht verwaltetem Export ist die exportierte Datei die Sicherung. Bei verwaltetem Export wird vorher zusätzlich eine bearbeitbare (nicht verwaltete) Sicherung exportiert; misslingt das, wird nichts gelöscht. Beide Dateien bitte herunterladen und aufbewahren. Gelöschte Flows kann ein Admin 21 Tage lang wiederherstellen; alles andere nur über die Datei. Verbindungen und Freigaben lassen sich nicht wiederherstellen.
- **Bericht:** Nach dem Transfer zeigt der Abschnitt „In der Quelle“, was gelöscht wurde, was bleibt (mit Grund) und was fehlgeschlagen ist. Rechte in der Quelle: Löschen der jeweiligen Arten und *Solutions löschen* (System Customizer); für die Verbindungsprüfung Lesen von Flows und Verbindungsreferenzen auf Organisationsebene.
- **Aufrufe:** typischerweise ca. 20 für die Vorab-Prüfung und ca. 40 beim Löschen – nur in Quelle und Ziel dieses Transfers.
- **Upgrade-Schutz (gilt immer):** Ist „Als Upgrade importieren“ gewählt, prüft das Webpart vorher, ob das Upgrade im Ziel Teile löschen würde, die in der Quell-Solution fehlen (z. B. nach einem teilweisen Verschieben). Dann wird der Transfer gesperrt, bis man die Teile ausdrücklich bestätigt oder ohne Upgrade importiert. Nach einem teilweisen Verschieben daher **ohne** Upgrade erneut übertragen.

Beim Transfer prüft das Ziel das Paket zusätzlich vorab (`StageSolution`). Fehlen dort Abhängigkeiten, startet der Import gar nicht erst, und das Protokoll listet auf, was fehlt.

![Prüfung mit Route, Gleis und Ampel-Übersicht](preview/screenshots/31-flow-oben.png)

![Ergebnis mit Checkliste](preview/screenshots/34-ergebnis.png)

## Webpart-Einstellungen

| Einstellung | Standard |
|---|---|
| Titel | Power Platform Transfer |
| Standardmäßig als verwaltet exportieren | Nein – Standard ist „Nicht verwaltet“ (links); „Verwaltet“ bleibt empfohlen für Test und Produktion. Bei Zielen vom Typ Produktion stellt das Webpart automatisch auf „Verwaltet“ um, solange „Nicht verwaltete Solutions in Produktion“ aus ist. Aus der Standardumgebung gibt es nur „Nicht verwaltet“ |
| In der Standardumgebung nur eigene Solutions, Flows, Apps und Agents | An – in der Standardumgebung (Default) zeigt das Webpart nur Solutions, die die Person **angelegt** hat (Ersteller), und nur Flows, Apps und Agents, die ihr **gehören** (ohne Umschalter). Gefiltert wird schon beim Abruf. Alle anderen Umgebungen zeigen alle nicht verwalteten Solutions. Hinweis: Das ist eine Einschränkung im Webpart, keine Sperre – über make.powerapps.com bleibt mit passenden Rechten alles erreichbar |
| Ausgeblendete Solutions | `Work_progress_tracker_*`, `Content_scheduler_*`, `Recruitment_tracker_*` (Microsoft-Lists-Vorlagen) und `Media_library_?????`, `Invoices_?????` (SharePoint-Dokumentbibliothek-Vorlagen „Medienbibliothek“ und „Rechnungen“, genau 5 Zeichen Kürzel) – Solutions, die Microsoft für Vorlagen mit vorgefertigten Flows automatisch anlegt. Eine Zeile je Muster (eindeutiger Name, `*` = beliebig viele Zeichen, `?` = genau ein Zeichen). Muster der Form `Name*` werden schon beim Abruf ausgeschlossen, die übrigen im Browser. Welche Namen in einer Umgebung gehäuft vorkommen, zeigt der Diagnose-Reiter („Solution-Namen auswerten“) |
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
- **Gleichzeitiger Transfer:** Überträgt jemand anderes dasselbe Flow-, App- oder Agent-Objekt gerade (Hilfs-Lösung in den letzten 30 Minuten geändert), meldet das Webpart das und bricht das Vorbereiten ab, statt dessen Paket zu überschreiben.
- **Nicht geprüft** werden Dinge außerhalb von Dataverse: Lizenzen/Premium-Connectoren, Datenrichtlinien (DLP), Gateways, Custom Connectoren und feste Adressen der Quelle in Flows oder Apps. Das Webpart sagt das in der Prüfung offen.
- **Im Tenant zu testen:** Mehrere Dataverse-Funktionen haben einen automatischen Fallback, falls sie in eurer Umgebung nicht wie dokumentiert antworten: die Sammelabfrage der Rechte, `StageSolution` mit Upload-ID und `PublishAllXmlAsync`. Am besten einmal mit einem Konto testen, das nur System Customizer ist.

## Entwicklung

```bash
npm install
npm run build                    # Lint + Tests (Jest) + Build + .sppkg (sharepoint/solution/)
npm start                        # Hosted Workbench
node preview/build-preview.mjs   # Vorschau mit Testdaten -> preview/index.html
```

- SPFx 1.24.2 (Heft), React 18, Fluent UI 8, Node 22
- Code: `src/webparts/solutionTransfer/`
  - `services/PowerPlatformService.ts`: BAP-API, Global Discovery und Verbindungen
  - `services/environments.ts`: Zusammenführen der Umgebungsquellen, Zwischenspeicher je Person
  - `services/DataverseService.ts`: Export, Import, Polling, Umgebungsvariablen, Verbindungsreferenzen, gebündelte Namen, Analyse-Zwischenspeicher
  - `services/throttle.ts`: Wiederholung bei Drosselung, gestaffeltes Warten, Zwischenspeicher
  - `services/flowConnections.ts`: eingebettete Flow-Verbindungen erkennen
  - `services/PreflightService.ts`: Rechte und Abhängigkeiten (Quelle zwischengespeichert, Ziel mit einem Aufruf)
  - `services/TransferService.ts`: Ablaufsteuerung
  - `services/LogService.ts`: SharePoint-Protokoll
  - `components/`: Oberfläche
- `preview/`: Vorschau mit simulierten Daten (600 Environments). Es gibt keine echten Aufrufe.
