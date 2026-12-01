import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IConnection, IEnvironment } from '../models/types';
import { requestJson } from './http';

const POWERAPPS_RESOURCE = 'https://service.powerapps.com/';
const BAP = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';
const POWERAPPS = 'https://api.powerapps.com/providers/Microsoft.PowerApps';
const CACHE_KEY = 'pplf-solutiontransfer-environments-v2';
const MANUAL_KEY = 'pplf-solutiontransfer-manual-environments-v1';
const CACHE_MINUTES = 30;

const CONNECTOR_LABELS: Record<string, string> = {
  shared_sharepointonline: 'SharePoint',
  shared_office365: 'Office 365 Outlook',
  shared_office365users: 'Office 365-Benutzer',
  shared_office365groups: 'Office 365-Gruppen',
  shared_teams: 'Microsoft Teams',
  shared_commondataserviceforapps: 'Microsoft Dataverse',
  shared_onedriveforbusiness: 'OneDrive for Business',
  shared_excelonlinebusiness: 'Excel Online (Business)',
  shared_wordonlinebusiness: 'Word Online (Business)',
  shared_planner: 'Planner',
  shared_approvals: 'Genehmigungen',
  shared_flowpush: 'Benachrichtigungen',
  shared_microsoftforms: 'Microsoft Forms',
  shared_sql: 'SQL Server',
  shared_azuread: 'Microsoft Entra ID',
  shared_webcontents: 'HTTP mit Microsoft Entra ID',
  shared_powerplatformforadmins: 'Power Platform for Admins',
  shared_powerappsforappmakers: 'Power Apps for Makers',
  shared_flowmanagement: 'Power Automate Management',
  shared_outlook: 'Outlook.com',
  shared_sendmail: 'Mail',
  shared_todo: 'Microsoft To Do (Business)',
  shared_onenote: 'OneNote (Business)',
  shared_kusto: 'Azure Data Explorer',
  shared_azureblob: 'Azure Blob Storage'
};

interface IBapEnvironment {
  name: string;
  location: string;
  properties: {
    displayName: string;
    environmentSku?: string;
    isDefault?: boolean;
    governanceConfiguration?: { protectionLevel?: string };
    linkedEnvironmentMetadata?: { instanceUrl?: string };
    states?: { management?: { id?: string } };
  };
}

interface IPaged<T> {
  value: T[];
  nextLink?: string;
  '@odata.nextLink'?: string;
}

interface IPowerAppsConnection {
  name: string;
  properties: {
    displayName?: string;
    apiId?: string;
    statuses?: { status?: string }[];
    createdBy?: { displayName?: string; userPrincipalName?: string };
    connectionParametersSet?: unknown;
  };
}

interface IApiInfo {
  properties?: { displayName?: string };
}

/**
 * Zugriff auf die Power Platform Admin-/Maker-APIs (BAP + PowerApps).
 * Für ~600 Environments: ein einziger, gepagter Aufruf + Session-Cache.
 */
export class PowerPlatformService {
  private _clientPromise: Promise<AadHttpClient>;
  private _connectionCache = new Map<string, Promise<IConnection[]>>();
  private _connectorNames = new Map<string, string>();

  constructor(factory: AadHttpClientFactory) {
    this._clientPromise = factory.getClient(POWERAPPS_RESOURCE);
  }

  /**
   * Environments mit Dataverse, die der Benutzer verwenden kann.
   * Es werden IMMER beide Sichten abgefragt und zusammengeführt (je ein gepagter Aufruf, kein Durchlauf pro Environment):
   *  - Admin-Sicht (scopes/admin): Power-Platform-Admins sehen alle Environments; alle anderen bekommen
   *    keinen Fehler, sondern nur Environments, in denen sie System Administrator sind.
   *  - Benutzer-Sicht: Environments, in denen der Benutzer Environment Maker ist (auch über Entra-Gruppen-Teams).
   * Ein reiner System Customizer (ohne Environment Maker) erscheint in keiner Sicht → "Environment hinzufügen" per URL.
   */
  public async getEnvironments(forceRefresh: boolean = false): Promise<{ environments: IEnvironment[]; adminCount: number; userCount: number }> {
    if (!forceRefresh) {
      const cached = this._readCache();
      if (cached) {
        return { ...cached, environments: this._withManual(cached.environments) };
      }
    }
    const client = await this._clientPromise;
    const [adminRes, userRes] = await Promise.all([
      this._getAll<IBapEnvironment>(client, `${BAP}/scopes/admin/environments?api-version=2021-04-01`)
        .then(v => ({ ok: true as const, v }), (e: unknown) => ({ ok: false as const, e })),
      this._getAll<IBapEnvironment>(client, `${BAP}/environments?api-version=2021-04-01`)
        .then(v => ({ ok: true as const, v }), (e: unknown) => ({ ok: false as const, e }))
    ]);
    // 401/403 = Sicht nicht verfügbar → leer. Andere Fehler (429, 5xx, Netzwerk) nicht verschlucken:
    // sonst fehlen Environments ohne Meldung, und die unvollständige Liste landet 30 Minuten im Cache.
    const isAuthError = (e: unknown): boolean => {
      const status = (e as { status?: number } | undefined)?.status;
      return status === 401 || status === 403;
    };
    if (!adminRes.ok && !userRes.ok) {
      throw isAuthError(adminRes.e) ? userRes.e : adminRes.e;
    }
    if (!adminRes.ok && !isAuthError(adminRes.e)) {
      throw adminRes.e;
    }
    if (!userRes.ok && !isAuthError(userRes.e)) {
      throw userRes.e;
    }
    const admin = adminRes.ok ? adminRes.v : [];
    const user = userRes.ok ? userRes.v : [];

    const byId = new Map<string, IEnvironment>();
    [...admin, ...user]
      .filter(e => !!e.properties?.linkedEnvironmentMetadata?.instanceUrl)
      .forEach(e => {
        if (!byId.has(e.name.toLowerCase())) {
          byId.set(e.name.toLowerCase(), PowerPlatformService._mapEnvironment(e));
        }
      });
    const environments = Array.from(byId.values()).sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));

    const result = { environments, adminCount: admin.length, userCount: user.length };
    this._writeCache(result);
    return { ...result, environments: this._withManual(environments) };
  }

  /**
   * Diagnose: Request mit dem vorhandenen "PowerApps Service"-Token ausführen und Rohergebnis zurückgeben
   * (Status, gekürzter Text, Location-Header). Wirft nicht bei HTTP-Fehlern.
   */
  public async probe(method: 'GET' | 'POST', url: string, body?: unknown): Promise<{ status: number; text: string; location?: string }> {
    const client = await this._clientPromise;
    const response = await client.fetch(url, AadHttpClient.configurations.v1, {
      method,
      headers: { 'Accept': 'application/json', 'Content-Type': 'application/json; charset=utf-8' },
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    let text = '';
    try {
      text = await response.text();
    } catch {
      text = '';
    }
    return { status: response.status, text, location: response.headers.get('Location') || undefined };
  }

  /** Manuell (per URL) hinzugefügtes Environment für diese Browser-Sitzung merken. */
  public addManualEnvironment(env: IEnvironment): void {
    const list = this._readManual().filter(e => e.id.toLowerCase() !== env.id.toLowerCase());
    list.push(env);
    try {
      sessionStorage.setItem(MANUAL_KEY, JSON.stringify(list));
    } catch {
      // egal
    }
  }

  private _withManual(environments: IEnvironment[]): IEnvironment[] {
    const ids = new Set(environments.map(e => e.id.toLowerCase()));
    const extra = this._readManual().filter(e => !ids.has(e.id.toLowerCase()));
    return extra.length === 0 ? environments
      : [...environments, ...extra].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));
  }

  private _readManual(): IEnvironment[] {
    try {
      const raw = sessionStorage.getItem(MANUAL_KEY);
      return raw ? JSON.parse(raw) as IEnvironment[] : [];
    } catch {
      return [];
    }
  }

  private static _mapEnvironment(e: IBapEnvironment): IEnvironment {
    return {
      id: e.name,
      displayName: e.properties.displayName || e.name,
      sku: e.properties.environmentSku || (e.properties.isDefault ? 'Default' : 'Unbekannt'),
      region: e.location,
      instanceUrl: (e.properties.linkedEnvironmentMetadata?.instanceUrl || '').replace(/\/+$/, ''),
      isDefault: !!e.properties.isDefault,
      isManaged: e.properties.governanceConfiguration?.protectionLevel === 'Standard'
    };
  }

  /**
   * Verbindungen im Ziel-Environment, die der angemeldete Benutzer verwenden darf
   * (eigene und mit ihm geteilte). Ein Aufruf pro Environment, gecacht.
   */
  public getConnections(environmentId: string): Promise<IConnection[]> {
    let promise = this._connectionCache.get(environmentId);
    if (!promise) {
      promise = this._loadConnections(environmentId);
      this._connectionCache.set(environmentId, promise);
      promise.catch(() => this._connectionCache.delete(environmentId));
    }
    return promise;
  }

  public invalidateConnections(environmentId: string): void {
    this._connectionCache.delete(environmentId);
  }

  public static apiNameFromConnectorId(connectorId: string): string {
    const parts = (connectorId || '').split('/');
    return parts[parts.length - 1] || connectorId;
  }

  /** Link zum Anlegen einer Verbindung im Maker-Portal. */
  public static makerConnectionsUrl(environmentId: string): string {
    return `https://make.powerapps.com/environments/${encodeURIComponent(environmentId)}/connections`;
  }

  /**
   * Direktlink "Neue Verbindung" für einen Connector im Maker-Portal (nicht offiziell dokumentiert,
   * in der Praxis stabil). Fallback ist die Verbindungsübersicht (makerConnectionsUrl).
   */
  public static makerNewConnectionUrl(environmentId: string, apiName: string): string {
    return `https://make.powerapps.com/environments/${encodeURIComponent(environmentId)}/connections/available/${encodeURIComponent(apiName)}`;
  }

  /** Nur Verbindungen mit Status "Connected" sind für Verbindungsreferenzen verwendbar. */
  public static isUsable(connection: IConnection): boolean {
    return !connection.status || connection.status.toLowerCase() === 'connected';
  }

  /** Lesbarer Name eines Connectors (häufige Microsoft-Connectoren fest hinterlegt). */
  public static connectorLabel(apiName: string): string {
    const key = (apiName || '').toLowerCase();
    return CONNECTOR_LABELS[key] || key.replace(/^shared_/, '').replace(/^\w/, c => c.toUpperCase());
  }

  public static makerSolutionsUrl(environmentId: string): string {
    return `https://make.powerapps.com/environments/${encodeURIComponent(environmentId)}/solutions`;
  }

  private async _loadConnections(environmentId: string): Promise<IConnection[]> {
    const client = await this._clientPromise;
    const url = `${POWERAPPS}/connections?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`;
    const raw = await this._getAll<IPowerAppsConnection>(client, url);
    return raw.map(c => {
      const apiName = PowerPlatformService.apiNameFromConnectorId(c.properties.apiId || '');
      const status = c.properties.statuses && c.properties.statuses.length > 0
        ? c.properties.statuses[0].status || ''
        : '';
      return {
        id: c.name,
        displayName: c.properties.displayName || c.name,
        apiName,
        connectorDisplayName: this._connectorNames.get(apiName) || apiName.replace(/^shared_/, ''),
        status,
        createdBy: c.properties.createdBy?.displayName || c.properties.createdBy?.userPrincipalName || ''
      };
    });
  }

  /** Anzeigename eines Connectors (z. B. "SharePoint"), gecacht. */
  public async getConnectorDisplayName(environmentId: string, apiName: string): Promise<string> {
    const cached = this._connectorNames.get(apiName);
    if (cached) {
      return cached;
    }
    try {
      const client = await this._clientPromise;
      const info = await requestJson<IApiInfo>(client, 'GET',
        `${POWERAPPS}/apis/${encodeURIComponent(apiName)}?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`);
      const name = info.properties?.displayName || apiName;
      this._connectorNames.set(apiName, name);
      return name;
    } catch {
      return apiName.replace(/^shared_/, '');
    }
  }

  private async _getAll<T>(client: AadHttpClient, url: string): Promise<T[]> {
    const all: T[] = [];
    let next: string | undefined = url;
    let guard = 0;
    while (next && guard < 200) {
      const page: IPaged<T> = await requestJson<IPaged<T>>(client, 'GET', next);
      all.push(...(page.value || []));
      next = page.nextLink || page['@odata.nextLink'];
      guard++;
    }
    return all;
  }

  private _readCache(): { environments: IEnvironment[]; adminCount: number; userCount: number } | undefined {
    try {
      const raw = sessionStorage.getItem(CACHE_KEY);
      if (!raw) {
        return undefined;
      }
      const parsed = JSON.parse(raw) as { time: number; environments: IEnvironment[]; adminCount: number; userCount: number };
      if (Date.now() - parsed.time > CACHE_MINUTES * 60 * 1000) {
        return undefined;
      }
      return { environments: parsed.environments, adminCount: parsed.adminCount, userCount: parsed.userCount };
    } catch {
      return undefined;
    }
  }

  private _writeCache(data: { environments: IEnvironment[]; adminCount: number; userCount: number }): void {
    try {
      sessionStorage.setItem(CACHE_KEY, JSON.stringify({ time: Date.now(), ...data }));
    } catch {
      // Speicher voll oder deaktiviert – egal
    }
  }
}
