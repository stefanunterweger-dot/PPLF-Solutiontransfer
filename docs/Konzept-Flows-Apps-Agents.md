# Konzept: Solutions, Flows, Apps und Agents übertragen

Stand: 01.12.2026 · Status: **Vorschlag – Umsetzung nach Freigabe**

Grundlage: drei Recherchen mit unabhängiger Gegenprüfung. Belegt wurde über die Microsoft-Doku-Quellen, über den Code von Microsoft-Tools (pac CLI, PowerShell-Module, Power Apps CLI, Terraform-Provider) und über Community-Projekte. Was nur im Tenant geklärt werden kann, steht in [Abschnitt 7](#7-im-tenant-zu-testen-proof-of-concept).

---

## 1. Leitprinzip: verständlich für Nicht-Techniker

Das Webpart ist für **Benutzer da draußen** gedacht, nicht nur für Admins. Deshalb gilt überall:

- **Geführter Assistent:** pro Schritt eine Frage, mit „Weiter“ und „Zurück“. Experten-Optionen stecken in einem zugeklappten Bereich „Erweitert“ mit sinnvollen Standardwerten.
- **Alltagssprache**, Begriffe wie in Microsofts deutscher Oberfläche („Umgebung“). Fachbegriffe werden beim ersten Auftreten erklärt (ⓘ).
- **Jede Warnung sagt, was zu tun ist**, inklusive Button (z. B. „Verbindung anlegen“, „Zugriff anfragen“).
- **Vor dem Start eine Zusammenfassung** in einem Satz: *„Du kopierst die App ‚Urlaubsantrag‘ und 2 Flows von Entwicklung nach Test.“*
- **Nach dem Transfer eine Checkliste** („Jetzt noch erledigen“) mit Direktlinks.
- **Admin-Modus:** In den Webpart-Einstellungen lassen sich alle Optionen dauerhaft einblenden.

## 2. Startseite „Was möchtest du übertragen?“

Vier große Kacheln. Jede öffnet denselben Assistenten:

| Kachel | Erklärung auf der Kachel |
|---|---|
| **Solution** | „Ein Paket aus Apps, Flows, Tabellen …“ – der heutige Ablauf |
| **Cloud-Flow** | „Einen einzelnen Flow – auch aus ‚Meine Flows‘“ |
| **Canvas-App** | „Eine einzelne App – auch ohne Solution“ |
| **Agent** | „Einen Copilot-Studio-Agent“ |

**Schritte des Assistenten**, für alle Typen gleich:

1. **Woher?** Quell-Umgebung wählen. Die Auswahl gibt es schon, inklusive Rechteprüfung und Kennzeichnung „kein Zugriff“.
2. **Was?** Objekt wählen. Die Liste gilt nur für diese eine Umgebung, ist serverseitig auf den Benutzer gefiltert, wird seitenweise geladen und ist durchsuchbar.
3. **Wohin?** Ziel-Umgebung wählen.
4. **Passt alles?** Prüfung:
   - Inhalt
   - **was zusätzlich gebraucht wird** (siehe Abschnitt 4)
   - Verbindungen
   - Rechte
   - Einstellungen der Ziel-Umgebung
5. **Los!** Zusammenfassung → Ausführen mit Fortschritt → Checkliste „Jetzt noch erledigen“.

Das **Protokoll** (Liste „Power Platform Transfer“) bekommt zusätzlich **Typ**, **Weg** und **Quell-ID → Ziel-ID**. So kann ein späterer Transfer desselben Objekts das Ziel **aktualisieren**, statt eine Kopie anzulegen.

## 3. Wege je Typ

Das Webpart wählt den Weg **automatisch**. Der Benutzer sieht davon nur das Ergebnis.

### 3.1 Solution
Bleibt wie heute.

### 3.2 Flows und Apps, die schon in Dataverse liegen (Solution-Flows, Solution-Apps)
**Weg W1 – temporäre Solution** (offiziell dokumentiert, keine neue Freigabe):

1. In der Quelle eine temporäre, nicht verwaltete Solution `xfer_<id>` anlegen.
2. `AddSolutionComponent` (29 = Flow, 300 = App, mit `AddRequiredComponents`) aufrufen.
3. Mit dem vorhandenen Solution-Transfer übertragen, inklusive Verbindungen und Umgebungsvariablen.
4. Danach den Solution-Container in der Quelle löschen. Die Komponenten bleiben erhalten, die Quelle ist unverändert.

Ergebnis: Im Ziel dieselbe ID. Ein erneuter Transfer aktualisiert das Objekt.

### 3.3 „Meine Flows“ (außerhalb von Solutions)
**Weg W2 – Kopie: lesen über die Power-Automate-API, anlegen über Dataverse.** Das ist der einzige offiziell dokumentierte Schreibweg.

1. **Lesen:** Definition und Verbindungen des Flows über `api.flow.microsoft.com` holen. Das geht nur als Besitzer oder Mitbesitzer.
2. **Prüfen:** Verbindungen je Connector im Ziel zuordnen; fehlende per Direktlink anlegen (gibt es schon). Dazu der Abhängigkeits-Check (Abschnitt 4).
3. **Anlegen im Ziel:**
   - Verbindungsreferenzen wiederverwenden oder neu anlegen.
   - Flow als `workflows`-Datensatz anlegen (`category 5`, `clientdata` = Definition und Referenzen).
4. **Einschalten:** Klappt das nicht (fehlende Verbindung, DLP, Lizenz), bleibt der Flow als Entwurf, und das Webpart zeigt den Grund.
5. **Optional:**
   - Mitbesitzer übernehmen (`GrantAccess`).
   - Quell-Flow ausschalten. Sonst würden Trigger doppelt auslösen.

Ergebnis: ein **neuer Flow mit neuer ID**, Besitzer ist der Benutzer. Er liegt im Ziel in Dataverse und ist damit später per W1 weitertransportierbar.

**Neue Admin-Freigabe nötig:** `Microsoft Flow Service / Flows.Read.All` (nur lesen). Ausnahme: Der PoC zeigt, dass die API den vorhandenen PowerApps-Token akzeptiert. `Flows.Manage.All` braucht es nur, wenn das Webpart den Quell-Flow selbst ausschalten soll. Sonst genügt ein Link dorthin.

*Rückfall für Ziel-Umgebungen ohne Dataverse:* Legacy-Paket über BAP (siehe 3.4).

### 3.4 Canvas-Apps außerhalb von Solutions
**Weg W3 – Legacy-Paket über BAP** (vorhandene Freigabe, aber **nicht dokumentiert**):

1. `listPackageResources` aufrufen. Das liefert App, verknüpfte Flows und Verbindungen.
2. `exportPackage` aufrufen.
3. Im Ziel die Import-Parameter setzen:
   - App: „neu“ oder „aktualisieren“
   - Flows: „neu“ oder „aktualisieren“
   - Verbindungen: vorhandene zuordnen
4. `validateImportPackage` → `importPackage` aufrufen.
5. Die App veröffentlichen.
6. Optional Freigaben übernehmen.

Vorteile:
- Die Quelle bleibt unverändert.
- **Verknüpfte Flows kommen mit.**
- „Aktualisieren“ behält App-ID, Links und Freigaben.

**Einschränkungen:**
- Microsoft positioniert Pakete nur noch für Umgebungen ohne Dataverse.
- In Zielen mit der Einstellung *„Canvas-Apps standardmäßig in Dataverse-Solutions“* ist der Import gesperrt. Microsoft kündigt die weltweite Aktivierung an.
- Funktioniert nur, wenn BAP aus SharePoint die nötigen Header freigibt (CORS) – PoC.

**Rückfälle:**
- **Geführter Weg:** Das Webpart erzeugt das Paket bzw. die `.msapp`, bietet es zum Download an, öffnet das Maker-Portal und erklärt die Schritte. Danach erkennt es die neue App, veröffentlicht sie und protokolliert.
- **Opt-in „Quelle dauerhaft in eine Solution überführen“:** `makeSolutionAware`, danach W1. Das ist **nicht umkehrbar** und deshalb nur mit ausdrücklicher Bestätigung möglich. Es entspricht aber Microsofts Zielbild.

### 3.5 Agents (Copilot Studio)
Agents liegen immer in Dataverse (`bot`, `botcomponent`). **Weg = W1 plus Nacharbeit im Ziel:**

1. **Agent wählen.** Die Liste zeigt Status und das Datum der letzten Veröffentlichung.
2. **Automatisch:**
   - temporäre Solution anlegen
   - Agent mit allen Bestandteilen aufnehmen (Topics, Wissen, Flows, Verbindungsreferenzen, Umgebungsvariablen, AI-Prompts)
   - fehlende Abhängigkeiten prüfen
3. **Vorab prüfen:**
   - Topic-Namen mit Punkt (blockieren den Export)
   - Größe hochgeladener Wissensdateien
   - Custom Connector nicht in einer Solution
4. **Übertragen** wie eine Solution.
5. **Automatisch im Ziel:**
   - Bereitstellung abwarten (bei Status „MissingLicense“ ein klarer Hinweis auf fehlende Copilot-Credits)
   - Agent **veröffentlichen** (`PvaPublish`)
6. **Checkliste mit Direktlinks:**
   - Anmeldung (Authentifizierung) prüfen
   - Kanäle wie Teams oder Website aktivieren
   - Agent teilen
   - Indizierung der Wissensdateien abwarten

Nicht übertragbar sind **Agents aus dem Microsoft-365-„Agent Builder“**. Hinweis an den Benutzer: Erst „Copy to Copilot Studio“ ausführen.

## 4. Abhängigkeits-Check: „Was wird zusätzlich gebraucht?“

Mit einem Flow oder einer App wandert nur die **Definition**. Das Webpart erkennt automatisch, was im Ziel zusätzlich gebraucht wird. Grundlage sind die Flow-Definition, die App-Metadaten und der Abhängigkeitsgraph `listPackageResources`. Daraus zeigt es eine Ampel:

| Was wird gebraucht? | Prüfung im Ziel | Automatisch lösbar? | Hinweis für den Benutzer |
|---|---|---|---|
| **Verbindungen** je Connector | eigene verbundene Verbindungen | teilweise: zuordnen ja, anlegen per Direktlink | „Verbindung anlegen“ → wird automatisch erkannt |
| **Custom Connector** | im Ziel vorhanden? | bedingt: kopieren, Secret fehlt | Secret eintragen, Connector teilen |
| **Gateway (lokale Daten)** | Region von Quelle und Ziel | nein | Gateway-Verbindung im Ziel anlegen |
| **Child Flow** | – | nein | **Solution-Weg nutzen** |
| **Umgebungsvariablen, Desktop-Flows, AI Builder, PCF** | – | nein | **Solution-Weg nutzen** |
| **App ruft Flows auf / Flow hat Power-Apps-Trigger** | – | ja: App und Flows gemeinsam übertragen | Flow nie allein übertragen |
| **Flow-Aufruf per HTTP-URL** | – | teilweise: neue URL einsetzen | Externe Aufrufer informieren |
| **Dataverse-Tabellen, -Spalten** | Tabellen im Ziel vorhanden? | nein (nur per Solution) | Zuerst die Solution mit den Tabellen übertragen |
| **SharePoint-Listen, Teams, Excel, Postfächer** | bleiben im Tenant gleich, Zugriff prüfbar | nicht nötig | **Quell-Flow ausschalten**, sonst doppelte Verarbeitung |
| **Genehmigungen** | Hat das Ziel Dataverse? | nein | Admin einbinden |
| **Premium-Connector / Lizenz** | Connector-Stufe | nein | Warnhinweis |
| **DLP-Richtlinien** | Maker dürfen sie nicht lesen | – | Ampel aus einem nächtlichen Admin-Export (optional), sonst Nachkontrolle nach dem Einschalten |
| **Feste Verweise auf die Quelle** (IDs, URLs) | Suche in der Definition | teilweise: Ersetzen anbieten | Prüfen lassen |
| **Besitzer, Freigaben** | – | ja (`GrantAccess` / `modifyPermissions`) | Optional übernehmen |

Blockierende Treffer wie Child Flow, Desktop-Flow, AI Builder, PCF oder Umgebungsvariablen lenken den Benutzer verständlich auf den Solution-Weg um.

## 5. Rechte

| Typ | Quelle | Ziel |
|---|---|---|
| Solution | System Customizer | System Customizer (Plug-ins/Rollen: System Administrator) |
| Flow (Meine Flows) | Besitzer oder Mitbesitzer des Flows | Environment Maker |
| Canvas-App | Besitzer oder Mitbesitzer der App | Environment Maker |
| Agent | Agent gehört dir oder ist mit dir geteilt; Export-Recht | Import-Recht (Environment Maker/System Customizer) |
| Temporäre Solution (W1) | **im PoC klären:** reicht Environment Maker oder braucht es System Customizer? | wie Solution |

Die bestehende Rechteprüfung wird um diese Fälle erweitert.

## 6. Neue Admin-Freigaben (SharePoint Admin Center → API-Zugriff)

| Freigabe | Wofür | Nötig? |
|---|---|---|
| `Microsoft Flow Service` / `Flows.Read.All` | „Meine Flows“ auflisten und lesen | **ja**, außer der PoC zeigt, dass der vorhandene Token reicht |
| `Microsoft Flow Service` / `Flows.Manage.All` | Quell-Flow automatisch ausschalten | optional (sonst Link) |
| *keine neue* | Apps (BAP/PowerApps), Agents und Solution-Weg (Dataverse) | – |

Hinweis: SPFx-Freigaben gelten **tenantweit für alle SPFx-Lösungen**. Deshalb nur die schmalste Freigabe (Read) beantragen. Das Skript `scripts/Grant-PowerPlatformTransferPermissions.ps1` wird entsprechend erweitert.

## 7. Im Tenant zu testen (Proof of Concept)

Vorschlag: Das Webpart bekommt einen versteckten **Diagnosemodus** (nur für Admins, Einschalten in den Webpart-Einstellungen). Er führt diese Tests mit einem Klick aus und zeigt die Ergebnisse an. So müssen sie nicht von Hand mit F12 durchgegangen werden.

1. **Flow-API mit dem vorhandenen Token:** Liefert die Flow-Liste 200 oder 401? Davon hängt ab, ob eine neue Freigabe nötig ist.
2. **CORS aus SharePoint:**
   - Flow-API: GET, POST und PATCH
   - BAP-Paketkette: Ist der Location-Header lesbar?
   - Blob-Zugriff auf `packageLink`
3. **Solution-Weg für Maker:** Darf ein reiner Environment Maker eine temporäre Solution anlegen, `AddSolutionComponent` aufrufen und exportieren bzw. importieren?
4. **Flow-Anlage über Dataverse** mit einem Environment-Maker-Konto, in Zielen mit und ohne „Flows standardmäßig in Solutions“.
5. **Einstellungen der Ziel-Umgebung lesbar?** `organizations` → `enableflowsinsolutionbydefault`, `enablecanvasappsinsolutionsbydefault`.
6. **Klassifizierung:** Liefern `workflowEntityId` (Flow-API) bzw. `almMode` (App-API) zuverlässig die Unterscheidung „in Dataverse oder nicht“?
7. **Agents:**
   - Ist `componenttype` von `bot` stabil?
   - Bringt `AddRequiredComponents` alle Bestandteile mit?
   - Funktioniert `PvaPublish` mit einem Maker-Token?
   - Werden Kanäle nach dem Import zurückgesetzt?
8. **DLP-/Lizenz-Fehlermeldungen** beim Einschalten bzw. Import, damit das Webpart sie verständlich übersetzt.

## 8. Umsetzung in Etappen

| Etappe | Inhalt | Voraussetzung |
|---|---|---|
| **1** | Startseite mit 4 Kacheln, gemeinsamer Assistent, Solution wie heute; **Agents**; Flows und Apps, **die schon in Dataverse liegen** (W1); Diagnosemodus | keine neue Freigabe |
| **2** | **„Meine Flows“** (W2) mit Abhängigkeits-Check | Freigabe `Flows.Read.All` (falls der PoC das verlangt), PoC-Punkte 1, 2, 4 |
| **3** | **Nicht-Solution-Apps** (W3 Legacy-Paket + geführter Rückfall + Opt-in-Überführung) | PoC-Punkt 2 (CORS/Header) |
| **4** | **Design-Überarbeitung** (ÖBB-Farben, Fluent-Icons, Grafiken, Fortschrittsleiste) und **Verständlichkeits-Review** aus Sicht nicht-technischer Benutzer | – |

## 9. Was Benutzer wissen müssen (kommt so in die Oberfläche)

- Übertragen wird eine **Kopie**, die Quelle bleibt unverändert. Ausnahme ist die bewusst gewählte Option „dauerhaft in eine Solution überführen“.
- Neue Flows und Apps bekommen eine **neue ID**. Links, Teams-Pins und HTTP-Trigger-URLs ändern sich. Ein erneuter Transfer kann das Ziel aktualisieren.
- **Quell-Flow ausschalten**, sonst lösen Trigger doppelt aus.
- **Verbindungen** braucht es im Ziel neu, und sie gehören dem, der sie anlegt.
- Nicht übertragen werden **Daten, Verlauf, Versionen und Freigaben**. Freigaben kann das Webpart auf Wunsch neu setzen.
- Einige automatische Wege nutzen **nicht offiziell dokumentierte Microsoft-Schnittstellen**. Ändert Microsoft sie, bleibt der geführte Weg über das Maker-Portal.
