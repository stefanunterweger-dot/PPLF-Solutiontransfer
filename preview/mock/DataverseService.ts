/* Vorschau-Mock: simuliert Dataverse mit Testdaten (keine echten Aufrufe). */
import { IConnectionReference, IEnvironmentVariable, ISolution } from '../../src/webparts/solutionTransfer/models/types';

const wait = (ms: number): Promise<void> => new Promise(r => setTimeout(r, ms));

const SOLUTIONS: ISolution[] = [
  ['CoE Cockpit Helfer', 'PPLF_CoECockpit', '1.4.2.7', 'PPLF'],
  ['Urlaubsantrag', 'PPLF_Urlaubsantrag', '2.0.1.3', 'PPLF'],
  ['Fahrzeugbuchung', 'PPLF_Fahrzeugbuchung', '1.0.0.12', 'PPLF'],
  ['Einkauf Freigabe', 'PPLF_EinkaufFreigabe', '3.1.0.0', 'Einkauf'],
  ['Onboarding Prozess', 'HR_Onboarding', '1.2.0.4', 'HR'],
  ['Störungsmeldung', 'IT_Stoerungsmeldung', '0.9.0.1', 'IT'],
  ['Schulungsverwaltung', 'HR_Schulungen', '1.1.0.0', 'HR'],
  ['Vertragsdatenbank', 'Legal_Vertraege', '2.3.4.0', 'Recht']
].map((s, i) => ({
  solutionid: `0000000${i}-0000-0000-0000-000000000000`,
  friendlyname: s[0], uniquename: s[1], version: s[2], publisherName: s[3],
  ismanaged: false, modifiedon: new Date(Date.now() - i * 86400000 * 3).toISOString()
}));

export interface IImportFailure { component: string; error: string; }
export type ProgressCallback = (text: string, percent?: number) => void;

export class DataverseService {
  private static _i = new Map<string, DataverseService>();
  public static get(_f: unknown, url: string): DataverseService {
    let s = DataverseService._i.get(url);
    if (!s) { s = new DataverseService(url); DataverseService._i.set(url, s); }
    return s;
  }
  constructor(public readonly instanceUrl: string) {}
  private get isTarget(): boolean { return this.instanceUrl.indexOf('prod') >= 0 || this.instanceUrl.indexOf('test') >= 0; }

  public async getSolutions(): Promise<ISolution[]> { await wait(600); return SOLUTIONS; }
  public async getSolutionByUniqueName(name: string): Promise<ISolution | undefined> {
    await wait(400);
    if (name === 'PPLF_Urlaubsantrag' && this.isTarget) {
      return { ...SOLUTIONS[1], version: '2.0.1.2', ismanaged: true };
    }
    return undefined;
  }
  public async setSolutionVersion(): Promise<void> { await wait(500); }
  public async publishAll(): Promise<void> { await wait(1500); }
  public async getSolutionEnvironmentVariables(): Promise<IEnvironmentVariable[]> {
    await wait(500);
    return [
      { schemaname: 'pplf_SharePointSite', displayname: 'SharePoint-Site', type: 100000000, sourceValue: 'https://contoso.sharepoint.com/sites/urlaub-dev' },
      { schemaname: 'pplf_GenehmigerMail', displayname: 'Genehmiger E-Mail', type: 100000000, defaultValue: 'hr@contoso.com' },
      { schemaname: 'pplf_MaxTage', displayname: 'Maximale Urlaubstage', type: 100000001, sourceValue: '30' },
      { schemaname: 'pplf_DebugModus', displayname: 'Debug-Modus', type: 100000002, sourceValue: 'yes' }
    ];
  }
  public async getEnvironmentVariableValues(names: string[]): Promise<Map<string, IEnvironmentVariable>> {
    await wait(300);
    const m = new Map<string, IEnvironmentVariable>();
    if (this.isTarget && names.length) {
      m.set('pplf_sharepointsite', { schemaname: 'pplf_SharePointSite', displayname: '', type: 100000000, sourceValue: 'https://contoso.sharepoint.com/sites/urlaub' });
      m.set('pplf_debugmodus', { schemaname: 'pplf_DebugModus', displayname: '', type: 100000002, sourceValue: 'no' });
    }
    return m;
  }
  public async getSolutionConnectionReferences(): Promise<IConnectionReference[]> {
    await wait(400);
    return [
      { logicalName: 'pplf_sharedsharepointonline_1', displayName: 'Urlaub – SharePoint', connectorId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline' },
      { logicalName: 'pplf_sharedoffice365_1', displayName: 'Urlaub – Office 365 Outlook', connectorId: '/providers/Microsoft.PowerApps/apis/shared_office365' },
      { logicalName: 'pplf_sharedteams_1', displayName: 'Urlaub – Teams', connectorId: '/providers/Microsoft.PowerApps/apis/shared_teams' }
    ];
  }
  public async getConnectionReferenceBindings(): Promise<Map<string, string>> {
    await wait(300);
    const m = new Map<string, string>();
    if (this.isTarget) { m.set('pplf_sharedsharepointonline_1', 'conn-sp-1'); }
    return m;
  }
  public async exportSolution(_n: string, _m: boolean, p: ProgressCallback): Promise<string> {
    for (let i = 1; i <= 3; i++) { p(`Export läuft (asynchron) … (0:0${i * 5} min)`); await wait(700); }
    return btoa('PK-Vorschau-Datei'.repeat(4000));
  }
  public async importSolutionAsync(): Promise<{ asyncOperationId: string; importJobId: string }> {
    await wait(500); return { asyncOperationId: 'a', importJobId: 'b' };
  }
  public async waitForAsyncOperation(_id: string, p: ProgressCallback, label: string): Promise<{ succeeded: boolean; message: string }> {
    for (let i = 0; i <= 100; i += 20) { p(`${label} läuft … (0:${i < 50 ? '0' : ''}${Math.round(i / 10)} min, ${i} %)`, i); await wait(600); }
    return { succeeded: true, message: 'OK' };
  }
  public async deleteAndPromote(_n: string, p: ProgressCallback): Promise<void> { p('Upgrade läuft …'); await wait(1500); }
  public async getImportFailures(): Promise<IImportFailure[]> { return []; }
}
