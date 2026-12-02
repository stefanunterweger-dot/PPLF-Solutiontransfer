/* Vorschau-Mock: 600 Environments wie im echten Tenant. */
import { IConnection, IEnvironment } from '../../src/webparts/solutionTransfer/models/types';
import { buildDiscoveryIndex, IDiscoveryIndex } from '../../src/webparts/solutionTransfer/services/environmentAccess';
const wait = (ms: number): Promise<void> => new Promise(r => setTimeout(r, ms));
const SKUS = ['Production', 'Sandbox', 'Developer', 'Sandbox', 'Developer', 'Trial'];
const REGIONS = ['europe', 'europe', 'europe', 'unitedstates'];
const named: IEnvironment[] = [
  { id: 'env-dev', displayName: 'PPLF Entwicklung', sku: 'Sandbox', region: 'europe', instanceUrl: 'https://pplf-dev.crm4.dynamics.com', isDefault: false, isManaged: true },
  { id: 'env-test', displayName: 'PPLF Test', sku: 'Sandbox', region: 'europe', instanceUrl: 'https://pplf-test.crm4.dynamics.com', isDefault: false, isManaged: true },
  { id: 'env-prod', displayName: 'PPLF Produktion', sku: 'Production', region: 'europe', instanceUrl: 'https://pplf-prod.crm4.dynamics.com', isDefault: false, isManaged: true }
];
const generated: IEnvironment[] = Array.from({ length: 597 }, (_, i) => ({
  id: `env-${i}`, displayName: `Environment ${String(i + 1).padStart(3, '0')}`, sku: SKUS[i % SKUS.length], region: REGIONS[i % 4],
  instanceUrl: `https://org${i}.crm4.dynamics.com`, isDefault: false, isManaged: i % 3 === 0
}));
export class PowerPlatformService {
  private _manual: IEnvironment[] = [];
  public async getEnvironments(): Promise<{ environments: IEnvironment[]; adminCount: number; userCount: number; adminOnlyCount: number; manualCount: number; stale: boolean }> {
    await wait(700);
    return { environments: [...named, ...generated, ...this._manual].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')), adminCount: 600, userCount: 12, adminOnlyCount: 588, manualCount: this._manual.length, stale: false };
  }
  public addManualEnvironment(env: IEnvironment): void { this._manual.push(env); }
  public isManual(id: string): boolean { return this._manual.some(e => e.id === id); }
  /** Testfall Rollenfilter: Dataverse-Benutzer in den PPLF-Umgebungen und 12 weiteren, System Administrator nur in „PPLF Entwicklung“ */
  public async getDiscoveryIndex(): Promise<IDiscoveryIndex> {
    await wait(300);
    const member = [...named, ...generated.slice(0, 12)];
    return buildDiscoveryIndex(member.map(e => ({ EnvironmentId: e.id, Url: e.instanceUrl, FriendlyName: e.displayName, State: 0, IsUserSysAdmin: e.id === 'env-dev' })), false);
  }
  public async probeDiscovery(): Promise<{ ok: boolean; count: number; error?: string }> { await wait(300); return { ok: true, count: 42 }; }
  public async getDiscoverySuggestions(known: IEnvironment[]): Promise<{ environments: IEnvironment[]; error?: string }> {
    await wait(500);
    const ids = new Set(known.map(e => e.id));
    return { environments: [
      { id: 'disco-1', displayName: 'HR Fachbereich (nur Customizer)', sku: 'Sandbox', region: 'europe', instanceUrl: 'https://hr-fach.crm4.dynamics.com', isDefault: false, isManaged: false },
      { id: 'disco-2', displayName: 'Kulturbuddy Produktion', sku: 'Production', region: 'europe', instanceUrl: 'https://kultur.crm4.dynamics.com', isDefault: false, isManaged: false }
    ].filter(e => !ids.has(e.id)) };
  }
  private _calls = 0;
  public async getConnections(): Promise<IConnection[]> {
    await wait(400);
    this._calls++;
    // Ab dem zweiten Abruf: simuliert eine soeben im Maker-Portal angelegte Teams-Verbindung
    const created: IConnection[] = this._calls > 1
      ? [{ id: 'conn-teams-new', displayName: 'max.muster@contoso.com', apiName: 'shared_teams', connectorDisplayName: 'Teams', status: 'Connected', createdBy: 'Max Muster' }]
      : [];
    return [
      ...created,
      { id: 'conn-sp-1', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Service Account' },
      { id: 'conn-sp-2', displayName: 'max.muster@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Max Muster' },
      { id: 'conn-o365', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_office365', connectorDisplayName: 'Office 365 Outlook', status: 'Connected', createdBy: 'Service Account' }
    ];
  }
  public invalidateConnections(): void { /* */ }
  public async probe(method: string, url: string): Promise<{ status: number; text: string }> {
    await wait(400);
    if (url.indexOf('api.flow.microsoft.com') >= 0) { return { status: 401, text: '{"error":{"code":"InvalidAuthenticationAudience"}}' }; }
    if (url.indexOf('/apps?') >= 0) { return { status: 200, text: JSON.stringify({ value: [{ name: 'a1', properties: { almMode: 'Environment' } }, { name: 'a2', properties: { almMode: 'Solution' } }] }) }; }
    return { status: 200, text: JSON.stringify({ resources: { a: {}, b: {}, c: {} } }) };
  }
  public static apiNameFromConnectorId(id: string): string { const p = (id || '').split('/'); return p[p.length - 1]; }
  public static makerConnectionsUrl(id: string): string { return `https://make.powerapps.com/environments/${id}/connections`; }
  public static makerNewConnectionUrl(id: string, api: string): string { return `https://make.powerapps.com/environments/${id}/connections/available/${api}`; }
  public static isUsable(c: IConnection): boolean { return !c.status || c.status.toLowerCase() === 'connected'; }
  public static connectorLabel(api: string): string {
    const m: Record<string, string> = { shared_sharepointonline: 'SharePoint', shared_office365: 'Office 365 Outlook', shared_teams: 'Microsoft Teams' };
    return m[api.toLowerCase()] || api.replace(/^shared_/, '');
  }
  public static makerSolutionsUrl(id: string): string { return `https://make.powerapps.com/environments/${id}/solutions`; }
}
