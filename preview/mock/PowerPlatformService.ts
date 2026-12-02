/* Vorschau-Mock: 600 Environments wie im echten Tenant. */
import { IConnection, IEnvironment } from '../../src/webparts/solutionTransfer/models/types';
const wait = (ms: number): Promise<void> => new Promise(r => setTimeout(r, ms));
const SKUS = ['Production', 'Sandbox', 'Developer', 'Sandbox', 'Developer', 'Trial'];
const REGIONS = ['europe', 'europe', 'europe', 'unitedstates'];
const named: IEnvironment[] = [
  { id: 'env-dev', displayName: 'PPLF Entwicklung', sku: 'Sandbox', region: 'europe', instanceUrl: 'https://pplf-dev.crm4.dynamics.com', isDefault: false, isManaged: true },
  { id: 'env-test', displayName: 'PPLF Test', sku: 'Sandbox', region: 'europe', instanceUrl: 'https://pplf-test.crm4.dynamics.com', isDefault: false, isManaged: true },
  { id: 'env-prod', displayName: 'PPLF Produktion', sku: 'Production', region: 'europe', instanceUrl: 'https://pplf-prod.crm4.dynamics.com', isDefault: false, isManaged: true },
  { id: 'env-default', displayName: 'Contoso (Standard)', sku: 'Default', region: 'europe', instanceUrl: 'https://contoso-default.crm4.dynamics.com', isDefault: true, isManaged: false }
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
  public async probeDiscovery(): Promise<{ ok: boolean; count: number; error?: string }> { await wait(300); return { ok: true, count: 16 }; }
  /** Testfall Rollenfilter: Dataverse-Benutzer in den PPLF-Umgebungen, 12 weiteren und einer nur über Discovery; System Administrator nur in „PPLF Entwicklung“ */
  public async getDiscovery(): Promise<{ list: { EnvironmentId?: string; Url?: string; FriendlyName?: string; State?: number; IsUserSysAdmin?: boolean; OrganizationType?: number }[]; error?: string }> {
    await wait(300);
    const member = [...named, ...generated.slice(0, 12)];
    return { list: [
      ...member.map(e => ({ EnvironmentId: e.id, Url: e.instanceUrl, FriendlyName: e.displayName, State: 0, IsUserSysAdmin: e.id === 'env-dev' })),
      { EnvironmentId: 'disco-1', Url: 'https://hr-fach.crm4.dynamics.com', FriendlyName: 'HR Fachbereich (nur Customizer)', State: 0, OrganizationType: 5 }
    ] };
  }
  private _calls = 0;
  public async getConnections(): Promise<IConnection[]> {
    await wait(400);
    this._calls++;
    // Ab dem zweiten Abruf: simuliert soeben im Maker-Portal angelegte Verbindungen (Teams; SharePoint selbst angelegt,
    // dabei mit dem Service-Konto der Quelle angemeldet → wird automatisch zugeordnet)
    const created: IConnection[] = this._calls > 1
      ? [
        { id: 'conn-teams-new', displayName: 'max.muster@contoso.com', apiName: 'shared_teams', connectorDisplayName: 'Teams', status: 'Connected', createdBy: 'Max Muster', accountName: 'max.muster@contoso.com', accountGuessed: true },
        { id: 'conn-sp-new', displayName: 'svc-sharepoint@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Vorschau', createdByUpn: 'vorschau@contoso.com', accountName: 'svc-sharepoint@contoso.com' }
      ]
      : [];
    return [
      ...created,
      { id: 'conn-sp-1', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Service Account', createdByUpn: 'svc-powerplatform@contoso.com', accountName: 'svc-powerplatform@contoso.com' },
      { id: 'conn-sp-2', displayName: 'vorschau@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Vorschau', createdByUpn: 'vorschau@contoso.com', accountName: 'vorschau@contoso.com' },
      { id: 'conn-o365', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_office365', connectorDisplayName: 'Office 365 Outlook', status: 'Connected', createdBy: 'Service Account', accountName: 'svc-powerplatform@contoso.com' }
    ];
  }
  public invalidateConnections(): void { /* */ }
  /** Verbindungen in der Quelle (Konto hinter den Verbindungsreferenzen) */
  public async resolveConnections(): Promise<IConnection[]> {
    await wait(300);
    return [
      { id: 'src-sp', displayName: 'SPService', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Vorschau', createdByUpn: 'vorschau@contoso.com', accountName: 'svc-sharepoint@contoso.com' },
      { id: 'src-o365', displayName: 'urlaub-svc@contoso.com', apiName: 'shared_office365', connectorDisplayName: 'Office 365 Outlook', status: 'Connected', createdBy: 'Urlaub Postfach', createdByUpn: 'urlaub-svc@contoso.com', accountName: 'urlaub-svc@contoso.com' },
      { id: 'src-teams', displayName: 'vorschau@contoso.com', apiName: 'shared_teams', connectorDisplayName: 'Teams', status: 'Connected', createdBy: 'Vorschau', createdByUpn: 'vorschau@contoso.com', accountName: 'vorschau@contoso.com' }
    ];
  }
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
