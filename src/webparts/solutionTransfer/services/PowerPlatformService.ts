import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IConnection, IEnvironment } from '../models/types';
import { ApiError, requestJson } from './http';

const POWERAPPS_RESOURCE = 'https://service.powerapps.com/';
const BAP = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';
const POWERAPPS = 'https://api.powerapps.com/providers/Microsoft.PowerApps';
const CACHE_KEY = 'pplf-solutiontransfer-environments-v1';
const CACHE_MINUTES = 30;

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

  public async getEnvironments(forceRefresh: boolean = false): Promise<{ environments: IEnvironment[]; adminScope: boolean }> {
    if (!forceRefresh) {
      const cached = this._readCache();
      if (cached) {
        return cached;
      }
    }
    const client = await this._clientPromise;
    let adminScope = true;
    let raw: IBapEnvironment[];
    try {
      raw = await this._getAll<IBapEnvironment>(client, `${BAP}/scopes/admin/environments?api-version=2021-04-01`);
    } catch (e) {
      const err = e as ApiError;
      if (err.status !== 401 && err.status !== 403) {
        throw e;
      }
      // Kein Power Platform Admin -> nur Environments, auf die der Benutzer Zugriff hat
      adminScope = false;
      raw = await this._getAll<IBapEnvironment>(client, `${BAP}/environments?api-version=2021-04-01`);
    }

    const environments: IEnvironment[] = raw
      .filter(e => !!e.properties?.linkedEnvironmentMetadata?.instanceUrl)
      .map(e => ({
        id: e.name,
        displayName: e.properties.displayName || e.name,
        sku: e.properties.environmentSku || (e.properties.isDefault ? 'Default' : 'Unbekannt'),
        region: e.location,
        instanceUrl: (e.properties.linkedEnvironmentMetadata?.instanceUrl || '').replace(/\/+$/, ''),
        isDefault: !!e.properties.isDefault,
        isManaged: e.properties.governanceConfiguration?.protectionLevel === 'Standard'
      }))
      .sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));

    const result = { environments, adminScope };
    this._writeCache(result);
    return result;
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

  private _readCache(): { environments: IEnvironment[]; adminScope: boolean } | undefined {
    try {
      const raw = sessionStorage.getItem(CACHE_KEY);
      if (!raw) {
        return undefined;
      }
      const parsed = JSON.parse(raw) as { time: number; environments: IEnvironment[]; adminScope: boolean };
      if (Date.now() - parsed.time > CACHE_MINUTES * 60 * 1000) {
        return undefined;
      }
      return { environments: parsed.environments, adminScope: parsed.adminScope };
    } catch {
      return undefined;
    }
  }

  private _writeCache(data: { environments: IEnvironment[]; adminScope: boolean }): void {
    try {
      sessionStorage.setItem(CACHE_KEY, JSON.stringify({ time: Date.now(), ...data }));
    } catch {
      // Speicher voll oder deaktiviert – egal
    }
  }
}
