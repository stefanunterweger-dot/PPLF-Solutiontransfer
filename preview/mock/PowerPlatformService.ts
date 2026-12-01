/* Vorschau-Mock: 600 Environments wie im echten Tenant. */
import { IConnection, IEnvironment } from '../../src/webparts/solutionTransfer/models/types';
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
  public async getEnvironments(): Promise<{ environments: IEnvironment[]; adminScope: boolean }> {
    await wait(700);
    return { environments: [...named, ...generated].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')), adminScope: true };
  }
  public async getConnections(): Promise<IConnection[]> {
    await wait(400);
    return [
      { id: 'conn-sp-1', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Service Account' },
      { id: 'conn-sp-2', displayName: 'max.muster@contoso.com', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy: 'Max Muster' },
      { id: 'conn-o365', displayName: 'svc-powerplatform@contoso.com', apiName: 'shared_office365', connectorDisplayName: 'Office 365 Outlook', status: 'Connected', createdBy: 'Service Account' }
    ];
  }
  public invalidateConnections(): void { /* */ }
  public static apiNameFromConnectorId(id: string): string { const p = (id || '').split('/'); return p[p.length - 1]; }
  public static makerConnectionsUrl(id: string): string { return `https://make.powerapps.com/environments/${id}/connections`; }
  public static makerSolutionsUrl(id: string): string { return `https://make.powerapps.com/environments/${id}/solutions`; }
}
