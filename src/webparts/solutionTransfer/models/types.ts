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
}

export interface IConnection {
  /** Name der Verbindung = connectionid für Verbindungsreferenzen */
  id: string;
  displayName: string;
  /** z. B. shared_sharepointonline */
  apiName: string;
  connectorDisplayName: string;
  status: string;
  createdBy: string;
}

export interface ITransferOptions {
  managed: boolean;
  overwriteUnmanaged: boolean;
  publishWorkflows: boolean;
  /** Upgrade statt Update (Holding-Solution + DeleteAndPromote) */
  upgrade: boolean;
  /** Nicht verwaltete Ziel-Solution vor dem Import exportieren (Download) */
  backupTarget: boolean;
  /** PublishAllXml in der Quelle vor dem Export */
  publishBeforeExport: boolean;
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
}
