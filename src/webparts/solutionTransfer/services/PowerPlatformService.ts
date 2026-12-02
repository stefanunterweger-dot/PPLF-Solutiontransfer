import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IConnection, IEnvironment } from '../models/types';
import { requestJson } from './http';
import { accountFromConnection } from './connectionOwner';
import {
  checkViews, countAdminOnly, ENV_CACHE_FRESH_MS, envCacheKey, IBapEnvironment, IDiscoveryInstance, IEnvironmentList, mergeEnvironments,
  readEnvCache, ViewResult
} from './environments';

const POWERAPPS_RESOURCE = 'https://service.powerapps.com/';
const BAP = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';
const POWERAPPS = 'https://api.powerapps.com/providers/Microsoft.PowerApps';
/** Power Automate (nur für „Verschieben“: Welche Flows nutzen eine Verbindung?) */
const FLOW_RESOURCE = 'https://service.flow.microsoft.com/';
const FLOW = 'https://api.flow.microsoft.com/providers/Microsoft.ProcessSimple';
/** Dataverse Global Discovery (gleiche delegierte Berechtigung „Dynamics CRM – user_impersonation“) */
const GLOBAL_DISCOVERY = 'https://globaldisco.crm.dynamics.com';
const MANUAL_KEY = 'pplf-solutiontransfer-manual-environments-v1';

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
    /** Konto, mit dem in der Verbindung angemeldet wurde (kann vom Ersteller abweichen; nicht bei jedem Connector vorhanden) */
    accountName?: string;
    /** Ersatzfeld (bei anderen Verbindungs-Endpunkten belegt) – nur, wenn accountName fehlt */
    authenticatedUser?: { name?: string };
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
  private _factory: AadHttpClientFactory;
  private _connectionCache = new Map<string, Promise<IConnection[]>>();
  private _connectorNames = new Map<string, string>();
  private _loading: Promise<IEnvironmentList> | undefined;
  private _discovery: Promise<{ list: IDiscoveryInstance[]; error?: string }> | undefined;
  /** Ergebnis des letzten Discovery-Aufrufs (für die Diagnose) */
  public lastDiscoveryError: string | undefined;

  /** @param userKey Anmeldename – der Zwischenspeicher im Browser gilt je Person */
  constructor(factory: AadHttpClientFactory, private _userKey: string = '') {
    this._factory = factory;
    this._clientPromise = factory.getClient(POWERAPPS_RESOURCE);
  }

  /**
   * Umgebungen mit Dataverse, die der Benutzer verwenden kann – live aus zwei Quellen (je ein gepagter Aufruf,
   * kein Durchlauf pro Umgebung), parallel abgefragt und zusammengeführt:
   *  - BAP Benutzer-Sicht: dieselben Umgebungen wie in make.powerapps.com (Maker-Rolle oder Dataverse-Rolle mit Zugriff).
   *  - BAP Admin-Sicht: Power-Platform-Admins sehen alle Umgebungen, andere nur die, die sie verwalten.
   * Global Discovery und der Rollenfilter kommen danach (siehe getDiscovery und EnvironmentRoleFilter).
   * Zwischenspeicher je Benutzer im Browser: bis 4 h ohne Aufruf, bis 24 h sofort anzeigen (`stale` = bitte im Hintergrund erneuern).
   */
  public async getEnvironments(forceRefresh: boolean = false): Promise<IEnvironmentList & { stale: boolean; manualCount: number }> {
    if (!forceRefresh) {
      let raw: string | undefined;
      try {
        raw = localStorage.getItem(envCacheKey(this._userKey)) || undefined;
        // Einträge älterer Versionen entfernen
        ['v3', 'v4'].forEach(v => localStorage.removeItem(`pplf-solutiontransfer-environments-${v}|${(this._userKey || '').toLowerCase()}`));
        localStorage.removeItem(`pplf-solutiontransfer-envroles-v1|${(this._userKey || '').toLowerCase()}`);
      } catch {
        raw = undefined;
      }
      const cached = readEnvCache(raw);
      if (cached) {
        const all = this._withManual(cached.data.environments);
        return { ...cached.data, environments: all, stale: cached.stale, manualCount: all.length - cached.data.environments.length };
      }
      if (raw) {
        // abgelaufen oder unlesbar → aufräumen
        try { localStorage.removeItem(envCacheKey(this._userKey)); } catch { /* egal */ }
      }
    }
    // Gleichzeitige Anfragen (z. B. Hintergrund-Erneuerung und Klick auf „neu laden“) teilen sich einen Abruf
    if (!this._loading) {
      this._loading = this._loadEnvironments();
      const clear = (): void => { this._loading = undefined; };
      this._loading.then(clear, clear);
    }
    const result = await this._loading;
    const all = this._withManual(result.environments);
    return { ...result, environments: all, stale: false, manualCount: all.length - result.environments.length };
  }

  private async _loadEnvironments(): Promise<IEnvironmentList> {
    const client = await this._clientPromise;
    const settle = <T>(p: Promise<T[]>): Promise<ViewResult<T>> =>
      p.then(v => ({ ok: true as const, v }), (e: unknown) => ({ ok: false as const, e }));
    const [adminRes, userRes] = await Promise.all([
      settle(this._getAll<IBapEnvironment>(client, `${BAP}/scopes/admin/environments?api-version=2021-04-01`)),
      settle(this._getAll<IBapEnvironment>(client, `${BAP}/environments?api-version=2021-04-01`))
    ]);
    const views = checkViews(adminRes, userRes);
    const result: IEnvironmentList = {
      environments: mergeEnvironments(views.admin, views.user),
      adminCount: views.admin.length,
      userCount: views.user.length,
      adminOnlyCount: countAdminOnly(views.admin, views.user)
    };
    try {
      localStorage.setItem(envCacheKey(this._userKey), JSON.stringify({ time: Date.now(), ...result }));
    } catch {
      // Speicher voll oder deaktiviert – egal
    }
    return result;
  }

  /**
   * Dataverse Global Discovery: Umgebungen, in denen die Person als Dataverse-Benutzer eingetragen ist (mit
   * IsUserSysAdmin). Grundlage des Rollenfilters. Je Person bis 4 Stunden im Browser gemerkt; `force` holt sie neu
   * („Umgebungen neu laden“ nach einer Rollenvergabe). Fehler → leere Liste mit Fehlertext.
   */
  public getDiscovery(force: boolean = false): Promise<{ list: IDiscoveryInstance[]; error?: string }> {
    const key = `pplf-solutiontransfer-discovery-v1|${(this._userKey || '').toLowerCase()}`;
    if (force) {
      this._discovery = undefined;
    } else if (!this._discovery) {
      try {
        const raw = localStorage.getItem(key);
        const parsed = raw ? JSON.parse(raw) as { time?: number; list?: IDiscoveryInstance[] } : undefined;
        if (parsed && typeof parsed.time === 'number' && Array.isArray(parsed.list) &&
          Date.now() - parsed.time >= 0 && Date.now() - parsed.time < ENV_CACHE_FRESH_MS) {
          this._discovery = Promise.resolve({ list: parsed.list });
        }
      } catch {
        // Speicher nicht verfügbar
      }
    }
    if (!this._discovery) {
      this._discovery = this._getDiscoveryInstances().then(list => {
        const error = this.lastDiscoveryError;
        if (!error) {
          try {
            // Nur die Felder speichern, die der Filter braucht
            const slim = list.map(d => ({ EnvironmentId: d.EnvironmentId, Url: d.Url, FriendlyName: d.FriendlyName, UniqueName: d.UniqueName,
              Region: d.Region, State: d.State, OrganizationType: d.OrganizationType, IsUserSysAdmin: d.IsUserSysAdmin }));
            localStorage.setItem(key, JSON.stringify({ time: Date.now(), list: slim }));
          } catch {
            // egal
          }
        }
        return { list, error };
      });
      this._discovery.then(r => { if (r.error) { this._discovery = undefined; } }, () => { this._discovery = undefined; });
    }
    return this._discovery;
  }

  /** Wurde die Umgebung über „Umgebung fehlt?“ selbst hinzugefügt? (wird nie ausgeblendet) */
  public isManual(environmentId: string): boolean {
    const id = (environmentId || '').toLowerCase();
    return this._readManual().some(e => e.id.toLowerCase() === id);
  }

  /** Diagnose: Global Discovery einmal direkt aufrufen (Anzahl gefundener Umgebungen oder Fehler). */
  public async probeDiscovery(): Promise<{ ok: boolean; count: number; error?: string }> {
    const list = await this._getDiscoveryInstances();
    return { ok: !this.lastDiscoveryError, count: list.length, error: this.lastDiscoveryError };
  }

  /** Global Discovery: Umgebungen, in denen die Person Dataverse-Benutzer ist. Fehler → leere Liste (Grund in lastDiscoveryError). */
  private async _getDiscoveryInstances(): Promise<IDiscoveryInstance[]> {
    try {
      const client = await this._factory.getClient(GLOBAL_DISCOVERY);
      const res = await requestJson<{ value?: IDiscoveryInstance[] }>(client, 'GET', `${GLOBAL_DISCOVERY}/api/discovery/v2.0/Instances`);
      this.lastDiscoveryError = undefined;
      return res && Array.isArray(res.value) ? res.value : [];
    } catch (e) {
      this.lastDiscoveryError = e instanceof Error ? e.message : String(e);
      return [];
    }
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

  /**
   * Verbindungen zu bestimmten Verbindungsnamen (z. B. die der Verbindungsreferenzen in der Quelle): die Liste der
   * verwendbaren Verbindungen (1 Aufruf, gecacht) und für darin fehlende höchstens 10 Einzelabfragen. Verbindungen
   * anderer Personen, die nicht geteilt sind, liefert die API nur, wenn die Person sie sehen darf – sonst fehlen sie.
   */
  public async resolveConnections(environmentId: string, wanted: { id: string; apiName: string }[]): Promise<IConnection[]> {
    const list = await this.getConnections(environmentId);
    const known: Record<string, boolean> = {};
    list.forEach(c => { known[c.id.toLowerCase()] = true; });
    const missing = wanted.filter(w => {
      const k = w.id.toLowerCase();
      const isNew = !!w.id && !!w.apiName && !known[k];
      known[k] = true;
      return isNew;
    }).slice(0, 10);
    if (missing.length === 0) {
      return list;
    }
    const client = await this._clientPromise;
    const extra = await Promise.all(missing.map(w => requestJson<IPowerAppsConnection>(client, 'GET',
      `${POWERAPPS}/apis/${encodeURIComponent(w.apiName)}/connections/${encodeURIComponent(w.id)}` +
      `?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`)
      .then(c => this._mapConnection(c), () => undefined)));
    return list.concat(extra.filter((c): c is IConnection => !!c && !!c.id));
  }

  // ---------------------------------------------------------------- „Verschieben“: Verbindungen prüfen und löschen

  private _connUrl(environmentId: string, apiName: string, connectionName: string, suffix: string = ''): string {
    return `${POWERAPPS}/apis/${encodeURIComponent(apiName)}/connections/${encodeURIComponent(connectionName)}${suffix}` +
      `?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`;
  }

  /** Freigaben einer Verbindung (Rohdaten, Auswertung: parseConnectionPermissions). */
  public async getConnectionPermissions(environmentId: string, apiName: string, connectionName: string): Promise<unknown> {
    return requestJson<unknown>(await this._clientPromise, 'GET', this._connUrl(environmentId, apiName, connectionName, '/permissions'));
  }

  /** Löscht eine Verbindung (nur Besitzer bzw. Admin). Wirkt für Power Apps und Power Automate. */
  public async deleteConnection(environmentId: string, apiName: string, connectionName: string): Promise<void> {
    await requestJson(await this._clientPromise, 'DELETE', this._connUrl(environmentId, apiName, connectionName));
    this.invalidateConnections(environmentId);
  }

  /** Apps der Umgebung, auf die die Person Zugriff hat: Besitzer und verwendete Connectoren. */
  public async listApps(environmentId: string): Promise<{ id: string; displayName: string; ownerUpn: string; apiNames: string[] }[]> {
    const client = await this._clientPromise;
    const raw = await this._getAll<{ name: string; properties?: { displayName?: string;
      owner?: { userPrincipalName?: string; email?: string }; connectionReferences?: Record<string, { id?: string }> } }>(client,
      `${POWERAPPS}/apps?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`, 10);
    return raw.map(a => {
      const p = a.properties || {};
      const refs = p.connectionReferences || {};
      return {
        id: a.name,
        displayName: p.displayName || a.name,
        ownerUpn: (p.owner && (p.owner.userPrincipalName || p.owner.email)) || '',
        apiNames: Object.keys(refs).map(k => PowerPlatformService.apiNameFromConnectorId((refs[k] && refs[k].id) || k).toLowerCase())
      };
    });
  }

  /**
   * Flow-Liste der Power-Automate-Schnittstelle (eigene und geteilte Flows, auch in Solutions) als Rohdaten.
   * Braucht ein Token für Power Automate – ohne entsprechende Berechtigung schlägt der Aufruf fehl (dann „nicht prüfbar“).
   */
  public async listFlowsRaw(environmentId: string): Promise<unknown[]> {
    const client = await this._factory.getClient(FLOW_RESOURCE);
    const base = `${FLOW}/environments/${encodeURIComponent(environmentId)}/flows?api-version=2016-11-01&include=includeSolutionCloudFlows`;
    const all: unknown[] = [];
    for (const scope of ['personal', 'team']) {
      all.push(...await this._getAll<unknown>(client, `${base}&$filter=${encodeURIComponent(`search('${scope}')`)}`, 10));
    }
    return all;
  }

  private async _loadConnections(environmentId: string): Promise<IConnection[]> {
    const client = await this._clientPromise;
    const url = `${POWERAPPS}/connections?api-version=2016-11-01&$filter=environment eq '${encodeURIComponent(environmentId)}'`;
    const raw = await this._getAll<IPowerAppsConnection>(client, url);
    return raw.map(c => this._mapConnection(c));
  }

  private _mapConnection(c: IPowerAppsConnection): IConnection {
    const props = c.properties || {};
    const apiName = PowerPlatformService.apiNameFromConnectorId(props.apiId || '');
    const status = props.statuses && props.statuses.length > 0 ? props.statuses[0].status || '' : '';
    const account = accountFromConnection(props);
    return {
      id: c.name,
      displayName: props.displayName || c.name,
      apiName,
      connectorDisplayName: this._connectorNames.get(apiName) || apiName.replace(/^shared_/, ''),
      status,
      createdBy: props.createdBy?.displayName || props.createdBy?.userPrincipalName || '',
      createdByUpn: props.createdBy?.userPrincipalName || '',
      accountName: account.name || undefined,
      accountGuessed: account.guessed || undefined
    };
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

  /** Alle Seiten lesen; maxPages begrenzt große Listen (darüber: Fehler statt stiller Kürzung). */
  private async _getAll<T>(client: AadHttpClient, url: string, maxPages: number = 200): Promise<T[]> {
    const all: T[] = [];
    let next: string | undefined = url;
    let guard = 0;
    while (next) {
      if (guard >= maxPages) {
        throw new Error(`Liste zu groß (mehr als ${maxPages} Seiten) – nicht vollständig prüfbar.`);
      }
      const page: IPaged<T> = await requestJson<IPaged<T>>(client, 'GET', next);
      all.push(...(page.value || []));
      next = page.nextLink || page['@odata.nextLink'];
      guard++;
    }
    return all;
  }
}
