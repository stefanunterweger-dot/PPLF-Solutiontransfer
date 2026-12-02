export interface IEnvironment {
  /** Environment-ID (GUID bzw. Default-<tenantId>) */
  id: string;
  displayName: string;
  /** Production, Sandbox, Developer, Trial, Default, Teams */
  sku: string;
  region: string;
  /** Dataverse-URL, z. B. https://contoso.crm4.dynamics.com */
  instanceUrl: string;
  isDefault: boolean;
  isManaged: boolean;
  /** Nur über die BAP-Admin-Sicht gefunden (nicht in der Maker-Sicht) */
  viaAdminOnly?: boolean;
  /** Nur über Global Discovery gefunden (Person ist dort Dataverse-Benutzer, aber in keiner BAP-Sicht) */
  viaDiscovery?: boolean;
}

export interface ISolution {
  solutionid: string;
  uniquename: string;
  friendlyname: string;
  version: string;
  ismanaged: boolean;
  modifiedon?: string;
  installedon?: string;
  description?: string;
  publisherName?: string;
}

/** Typen der Umgebungsvariablen (environmentvariabledefinition.type) */
export enum EnvVarType {
  String = 100000000,
  Number = 100000001,
  Boolean = 100000002,
  Json = 100000003,
  DataSource = 100000004,
  Secret = 100000005
}

export interface IEnvironmentVariable {
  schemaname: string;
  displayname: string;
  type: number;
  defaultValue?: string;
  /** Aktueller Wert im Quell-Environment */
  sourceValue?: string;
  /** Aktueller Wert im Ziel-Environment (falls vorhanden) */
  targetValue?: string;
}

export interface IConnectionReference {
  logicalName: string;
  displayName: string;
  /** z. B. /providers/Microsoft.PowerApps/apis/shared_sharepointonline */
  connectorId: string;
  /** Verbindung im Ziel-Environment (falls die Referenz dort bereits existiert) */
  targetConnectionId?: string;
  /** Verbindung, an die die Referenz in der Quelle gebunden ist */
  sourceConnectionId?: string;
  /** Konto hinter dieser Verbindung in der Quelle (falls ermittelbar) */
  sourceOwner?: IConnectionOwner;
}

/** Konto hinter einer Verbindung – mit diesem Konto laufen die Aktionen der Flows */
export interface IConnectionOwner {
  /** Anzeigename (sonst Anmeldename) */
  name: string;
  /** Anmeldename (UPN) */
  upn: string;
  /** Verbindung ist für die angemeldete Person nicht sichtbar (gehört jemand anderem und ist nicht mit ihr geteilt) */
  hidden?: boolean;
  /** Verbindung sichtbar, aber das angemeldete Konto meldet die API nicht (z. B. Connector ohne Benutzerkonto) */
  unknown?: boolean;
  /** Konto nur aus dem Namen der Verbindung geschlossen – „vermutlich“ */
  guessed?: boolean;
}

export interface IConnection {
  /** Name der Verbindung = connectionid für Verbindungsreferenzen */
  id: string;
  displayName: string;
  /** z. B. shared_sharepointonline */
  apiName: string;
  connectorDisplayName: string;
  status: string;
  /** Anzeigename (sonst Anmeldename) der Person, die die Verbindung angelegt hat (Besitzer) */
  createdBy: string;
  /** Anmeldename (UPN) der Person, die die Verbindung angelegt hat */
  createdByUpn?: string;
  /**
   * Konto, mit dem in der Verbindung angemeldet wurde – damit laufen die Aktionen der Flows. Kann vom Ersteller
   * abweichen (z. B. selbst angelegt, aber mit einem Service-Konto angemeldet). Leer = von der API nicht geliefert.
   */
  accountName?: string;
  /** accountName nur aus dem Namen der Verbindung geschlossen (sieht wie eine Mail-Adresse aus) – „vermutlich“ */
  accountGuessed?: boolean;
}

export interface ITransferOptions {
  managed: boolean;
  overwriteUnmanaged: boolean;
  publishWorkflows: boolean;
  /** Upgrade statt Update (Holding-Solution + DeleteAndPromote) */
  upgrade: boolean;
  /** Nicht verwaltete Ziel-Solution vor dem Import exportieren (Download) */
  backupTarget: boolean;
  /** Nur die Teile dieser Solution vor dem Export veröffentlichen (PublishXml) – Standard: an */
  publishSolution?: boolean;
  /** Nach erfolgreichem Import die Solution in der Quelle löschen (nur die Solution, Inhalte bleiben) – Standard: aus */
  deleteSourceAfter?: boolean;
  /** Neue Version in der Quelle setzen (leer = unverändert) */
  newVersion: string;
}

export type StepStatus = 'pending' | 'running' | 'done' | 'skipped' | 'error';

export interface ITransferStep {
  key: string;
  label: string;
  status: StepStatus;
  detail?: string;
  progress?: number;
}

export interface ILogLine {
  time: Date;
  level: 'info' | 'warning' | 'error' | 'success';
  text: string;
}

export interface ISolutionFile {
  fileName: string;
  base64: string;
}

export interface IHistoryEntry {
  id: number;
  title: string;
  solutionName: string;
  version: string;
  sourceEnv: string;
  targetEnv: string;
  managed: boolean;
  status: string;
  message: string;
  durationSec: number;
  created: string;
  author: string;
  /** Art des Transfers (Spalte "Typ"; fehlt bei älteren Einträgen → Solution) */
  kind?: TransferKind;
}

/** Ergebnis der Rechteprüfung in einem Environment. */
export interface IAccessCheck {
  /** ok = geprüft; noAccess = kein Benutzer/keine Rolle im Environment; error = Prüfung nicht möglich */
  status: 'ok' | 'noAccess' | 'error';
  message?: string;
  /** systemuser.accessmode: 0 = Read-Write; andere Werte = eingeschränkt (Rechte werden gefiltert) */
  accessMode?: number;
  /** true = vorhanden, false = fehlt, undefined = unbekannt */
  privileges: Record<string, boolean | undefined>;
}

/** Inhalt einer Solution (Root-Komponenten) für die Übersicht. */
export interface ISolutionContent {
  groups: { key: string; label: string; count: number; names?: string[] }[];
  total: number;
  hasPlugins: boolean;
  hasSecurityRoles: boolean;
  /** Tabellen/Spalten (componenttype 1/2) enthalten */
  hasTables: boolean;
  /** Tabellen-Schema (Tabellen, Spalten, Beziehungen, Schlüssel) oder Geschäftsprozessflüsse – dann kein „Verschieben“ */
  hasTableData?: boolean;
  /** Prozesse, die beim Import mit PublishWorkflows aktiviert werden und ein Aktivierungsrecht brauchen */
  hasBusinessRules: boolean;
  hasBusinessProcessFlows: boolean;
  hasRealtimeProcesses: boolean;
}

/** Fehlende Abhängigkeit einer Solution (aus RetrieveMissingDependencies). */
export interface IMissingComponent {
  label: string;
  neededBy: string[];
  /** Für „Fehlende Teile hinzufügen“: Komponententyp und ID */
  componentType?: number;
  objectId?: string;
}

export interface IDependencyReport {
  /** Komponenten aus dem nicht verwalteten Bereich der Quelle, die nicht in der Solution sind */
  notInSolution: IMissingComponent[];
  /** Verwaltete Solutions, die im Ziel vorhanden sein müssen */
  requiredSolutions: {
    uniqueName: string;
    friendlyName: string;
    version: string;
    /** true = im Ziel installiert, false = im Ziel nicht installiert, undefined = Ziel nicht geprüft */
    presentInTarget?: boolean;
    /** true = im Ziel installiert, aber älter als in der Quelle (kein sicherer Fehler – das Ziel prüft beim Transfer genau) */
    olderInTarget?: boolean;
    targetVersion?: string;
    components: string[];
  }[];
  /** Anzahl ausgeblendeter Plattform-Abhängigkeiten (System/Basic, im Ziel immer vorhanden) */
  ignored: number;
}

/** Was übertragen wird (Startseite) */
export type TransferKind = 'solution' | 'flow' | 'app' | 'agent';

/** Einzelnes Objekt (Flow, App oder Agent), das in Dataverse liegt */
export interface ITransferObject {
  kind: 'flow' | 'app' | 'agent';
  /** Dataverse-ID (workflowid, canvasappid, botid) */
  id: string;
  name: string;
  /** Zusatzinfo für die Liste (z. B. Status, letzte Änderung) */
  detail?: string;
  modifiedon?: string;
  /** Agent: schemaname (für die Suche im Ziel) */
  schemaName?: string;
  isMine?: boolean;
}

/** Ein Punkt der Checkliste "Jetzt noch erledigen" */
export interface INextStep {
  text: string;
  url?: string;
  linkText?: string;
}

/** Ergebnis eines Diagnose-Tests */
export interface IDiagnosticResult {
  key: string;
  title: string;
  status: 'ok' | 'warning' | 'error' | 'info';
  summary: string;
  details?: string;
}
