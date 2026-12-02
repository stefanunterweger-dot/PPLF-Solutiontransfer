/* Vorschau-Mock: simuliert Dataverse mit Testdaten (keine echten Aufrufe). */
import { IAccessCheck, IConnectionReference, IEnvironmentVariable, ISolution, ISolutionContent, ITransferObject } from '../../src/webparts/solutionTransfer/models/types';
import { isHiddenSolution } from '../../src/webparts/solutionTransfer/services/solutionFilter';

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

/** Testfall: automatisch angelegte Solutions aus Microsoft-Lists-Vorlagen (Zufallskürzel) */
const TEMPLATE_SOLUTIONS: ISolution[] = [
  ['Arbeitsstatus-Tracker', 'Work_progress_tracker_rg83l'], ['Arbeitsstatus-Tracker', 'Work_progress_tracker_jsypg'],
  ['Arbeitsstatus-Tracker', 'Work_progress_tracker_6hjuw'], ['Arbeitsstatus-Tracker', 'Work_progress_tracker_uyf54'],
  ['Inhaltsplaner', 'Content_scheduler_jof1z'], ['Inhaltsplaner', 'Content_scheduler_t8vaj'], ['Inhaltsplaner', 'Content_scheduler_747ic'],
  ['Problemverfolgung', 'Issue_tracker_a1b2c'], ['Problemverfolgung', 'Issue_tracker_x9y8z'], ['Problemverfolgung', 'Issue_tracker_k3l4m']
].map((t, i) => ({
  solutionid: `1000000${i}-0000-0000-0000-000000000000`, friendlyname: t[0], uniquename: t[1], version: '1.0.0.1',
  publisherName: 'CDS Default Publisher', ismanaged: false, modifiedon: new Date(Date.now() - (i + 30) * 86400000).toISOString()
}));

export interface IImportFailure { component: string; error: string; }
export interface IRawDependency {
  requiredcomponentobjectid: string; requiredcomponenttype: number; requiredcomponentparentid?: string; requiredcomponentbasesolutionid?: string;
  dependentcomponentobjectid: string; dependentcomponenttype: number; dependentcomponentparentid?: string;
}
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

  /** Testfall Standardumgebung: nur die ersten beiden Solutions „gehören“ der angemeldeten Person */
  public async getMySolutions(unmanaged?: boolean, hidden: string[] = []): Promise<ISolution[]> {
    return (await this.getSolutions(unmanaged, hidden)).filter(s => s.uniquename === 'PPLF_CoECockpit' || s.uniquename === 'PPLF_Urlaubsantrag');
  }
  public async getSolutions(_unmanaged?: boolean, hidden: string[] = []): Promise<ISolution[]> {
    await wait(600);
    return SOLUTIONS.concat(TEMPLATE_SOLUTIONS).filter(s => !isHiddenSolution(s.uniquename, hidden));
  }
  public async getSolutionByUniqueName(name: string): Promise<ISolution | undefined> {
    await wait(400);
    if (name === 'PPLF_Urlaubsantrag' && this.isTarget) {
      return { ...SOLUTIONS[1], version: '2.0.1.2', ismanaged: true };
    }
    if (name === 'CreatorKitCore' && this.instanceUrl.indexOf('prod') >= 0) {
      return { solutionid: 'ck', uniquename: 'CreatorKitCore', friendlyname: 'Creator Kit', version: '1.0.20240301.1', ismanaged: true };
    }
    return undefined;
  }
  /** Testfälle: org0 = kein Zugriff, org1 = Import-Recht fehlt, sonst alles vorhanden */
  public async checkAccess(names: string[]): Promise<IAccessCheck> {
    await wait(500);
    const all: Record<string, boolean | undefined> = {};
    names.forEach(n => { all[n] = n !== 'prvCreatePluginAssembly' && n !== 'prvCreateRole'; });
    if (this.instanceUrl.indexOf('//org0.') >= 0) {
      return { status: 'noAccess', message: 'Du hast in diesem Environment keinen Zugriff (kein Dataverse-Benutzer oder keine Sicherheitsrolle).', privileges: {} };
    }
    if (this.instanceUrl.indexOf('//org1.') >= 0) {
      all.prvImportCustomization = false;
    }
    return { status: 'ok', accessMode: 0, privileges: all };
  }
  public clearAccessCache(): void { /* */ }
  public checkCustomizerAccess(): Promise<IAccessCheck> { return this.checkAccess(['prvExportCustomization', 'prvImportCustomization']); }
  public async getOrganizationInfo(): Promise<{ environmentId: string; friendlyName: string; uniqueName: string }> {
    await wait(500);
    const host = this.instanceUrl.replace('https://', '').split('.')[0];
    return { environmentId: `manual-${host}`, friendlyName: `${host} (manuell hinzugefügt)`, uniqueName: host };
  }
  public async getSolutionContent(solutionId?: string): Promise<ISolutionContent> {
    await wait(700);
    if (solutionId === '00000002-0000-0000-0000-000000000000') {
      // Testfall „Verschieben“: Solution ohne Tabellen
      return {
        total: 9, hasPlugins: false, hasSecurityRoles: false, hasTables: false, hasTableData: false, hasBusinessRules: false,
        hasBusinessProcessFlows: false, hasRealtimeProcesses: false,
        groups: [
          { key: 'flow', label: 'Cloud-Flows', count: 3, names: ['Fahrzeug buchen', 'Buchung bestätigen', 'Erinnerung Rückgabe'] },
          { key: 'connref', label: 'Verbindungsreferenzen', count: 3 },
          { key: 'env', label: 'Umgebungsvariablen', count: 2 },
          { key: 't300', label: 'Canvas-Apps', count: 1, names: ['Fahrzeugbuchung'] }
        ]
      };
    }
    return {
      total: 15, hasPlugins: false, hasSecurityRoles: false, hasTables: true, hasTableData: true, hasBusinessRules: true, hasBusinessProcessFlows: false, hasRealtimeProcesses: false,
      groups: [
        { key: 'env', label: 'Umgebungsvariablen', count: 4 },
        { key: 'flow', label: 'Cloud-Flows', count: 3, names: ['Urlaub – Antrag genehmigen', 'Urlaub – Erinnerung', 'Urlaub – Kalender eintragen'] },
        { key: 'connref', label: 'Verbindungsreferenzen', count: 3 },
        { key: 't1', label: 'Tabellen', count: 2, names: ['Abteilung', 'Urlaubsantrag'] },
        { key: 't300', label: 'Canvas-Apps', count: 1, names: ['Urlaubsantrag'] },
        { key: 't80', label: 'Model-driven Apps', count: 1, names: ['Urlaub Verwaltung'] },
        { key: 'wf2', label: 'Geschäftsregeln', count: 1, names: ['Urlaubstage prüfen'] }
      ]
    };
  }
  private _added = new Set<string>();
  public async addMissingComponents(_u: string, items: { objectId: string; label: string }[], p?: (d: number, t: number) => void): Promise<{ added: number; failed: { label: string; error: string }[] }> {
    for (let i = 0; i < items.length; i++) { await wait(400); this._added.add(items[i].objectId); if (p) { p(i + 1, items.length); } }
    this.invalidateAnalysis();
    return { added: items.length, failed: [] };
  }
  public async publishSolutionComponents(): Promise<{ targets: { entities: string[]; webresources: string[]; optionsets: string[]; appmodules: string[] }; published: boolean }> {
    await wait(900);
    return { targets: { entities: ['pplf_urlaub', 'pplf_abteilung'], webresources: [], optionsets: [], appmodules: ['pplf_UrlaubVerwaltung'] }, published: true };
  }
  public async getMissingDependencies(name: string): Promise<IRawDependency[]> {
    await wait(600);
    if (name !== 'PPLF_Urlaubsantrag') { return []; }
    return ([
      { requiredcomponentobjectid: 'col1', requiredcomponenttype: 2, requiredcomponentbasesolutionid: 'active', dependentcomponentobjectid: 'form1', dependentcomponenttype: 60 },
      { requiredcomponentobjectid: 'ck1', requiredcomponenttype: 66, requiredcomponentbasesolutionid: 'ck', dependentcomponentobjectid: 'app1', dependentcomponenttype: 300 },
      { requiredcomponentobjectid: 'sys1', requiredcomponenttype: 1, requiredcomponentbasesolutionid: 'system', dependentcomponentobjectid: 'app1', dependentcomponenttype: 300 }
    ] as IRawDependency[]).filter(d => !this._added.has(d.requiredcomponentobjectid));
  }
  public async getSolutionsByIds(): Promise<Map<string, ISolution>> {
    await wait(200);
    return new Map<string, ISolution>([
      ['active', { solutionid: 'active', uniquename: 'Active', friendlyname: 'Active', version: '1.0', ismanaged: false }],
      ['ck', { solutionid: 'ck', uniquename: 'CreatorKitCore', friendlyname: 'Creator Kit', version: '1.0.20240301.1', ismanaged: true }],
      ['system', { solutionid: 'system', uniquename: 'System', friendlyname: 'System', version: '9.2', ismanaged: true }]
    ]);
  }
  public static nameKey(type: number, id: string): string { return `${type}|${(id || '').toLowerCase()}`; }
  public static fallbackName(type: number, id: string): string { return `Komponente (Typ ${type}, ${id.substring(0, 8)}…)`; }
  public static componentTypeLabel(type: number): string { return `Typ ${type}`; }
  private _cache = new Map<string, Promise<unknown>>();
  public cachedAnalysis<T>(key: string, load: () => Promise<T>): Promise<T> {
    let p = this._cache.get(key) as Promise<T> | undefined;
    if (!p) { p = load(); this._cache.set(key, p); }
    return p;
  }
  public invalidateAnalysis(): void { this._cache.clear(); }
  public invalidateObjectLists(): void { /* */ }
  public invalidateSolutionList(): void { /* */ }
  public invalidateCached(): void { /* */ }
  public static clearAllAccessCaches(): void { /* */ }
  public async resolveComponentNames(items: { type: number; id: string }[]): Promise<Map<string, string>> {
    await wait(200);
    const names: Record<string, string> = {
      col1: 'Spalte „Abteilung“ (pplf_urlaub.pplf_abteilung)', form1: 'Formular „Urlaubsantrag – Hauptformular“',
      ck1: 'Benutzerdefiniertes Steuerelement „Fluent Details List“', app1: 'Canvas-App „Urlaubsantrag“'
    };
    const m = new Map<string, string>();
    items.forEach(i => { if (names[i.id]) { m.set(DataverseService.nameKey(i.type, i.id), names[i.id]); } });
    return m;
  }
  public async getSolutionsByUniqueNames(names: string[]): Promise<Map<string, ISolution>> {
    const m = new Map<string, ISolution>();
    for (const n of names) {
      const s = await this.getSolutionByUniqueName(n);
      if (s) { m.set(n.toLowerCase(), s); }
    }
    return m;
  }
  public async getFlowConnectionInfo(id: string): Promise<{ viaReference: string[]; embedded: string[] }> {
    await wait(200);
    // Testfall: der zweite Flow nutzt Outlook direkt (ohne Verbindungsreferenz)
    return id.indexOf('flow-1-') === 0 ? { viaReference: ['shared_sharepointonline'], embedded: ['shared_office365'] } : { viaReference: ['shared_sharepointonline'], embedded: [] };
  }
  public async getTableInfo(): Promise<{ id: string; logicalName: string; displayName: string; isManaged: boolean }[]> { return []; }
  public async stageSolution(): Promise<{ ok: boolean; missing: string[]; validationErrors: string[] }> {
    await wait(900); return { ok: true, missing: [], validationErrors: [] };
  }
  public async publishAllCustomizations(): Promise<void> { await wait(800); }
  public async publishAll(): Promise<void> { await wait(800); }
  public async getUserId(): Promise<string> { return 'me'; }
  public async getEntityTypeCode(): Promise<number> { return 10074; }
  /** Upgrade-Schutz: Ziel-Solution „Urlaubsantrag“ enthält einen Flow, der in der Quelle fehlt */
  public async getSolutionRows(): Promise<{ componenttype: number; objectid: string }[]> {
    await wait(300);
    return this.isTarget ? [{ componenttype: 29, objectid: 'f-alt' }] : [];
  }
  public async listObjects(kind: 'flow' | 'app' | 'agent', search: string): Promise<{ items: ITransferObject[]; more: boolean }> {
    await wait(500);
    const data: Record<string, [string, string][]> = {
      flow: [['Urlaub – Antrag genehmigen', 'eingeschaltet'], ['Urlaub – Erinnerung', 'eingeschaltet'], ['Rechnungseingang verarbeiten', 'ausgeschaltet'], ['Teams-Benachrichtigung Störung', 'eingeschaltet']],
      app: [['Urlaubsantrag', 'veröffentlicht'], ['Fahrzeugbuchung', 'veröffentlicht'], ['Schulungskatalog', 'nicht veröffentlicht']],
      agent: [['IT-Helpdesk-Agent', 'veröffentlicht'], ['HR-Fragen', 'veröffentlicht'], ['Reiseassistent', 'nicht veröffentlicht']]
    };
    const items = data[kind]
      .filter(d => !search || d[0].toLowerCase().indexOf(search.toLowerCase()) >= 0)
      .map((d, i) => ({ kind, id: `${kind}-${i}-0000-0000-0000-000000000000`, name: d[0], detail: d[1], isMine: i !== 1,
        modifiedon: new Date(Date.now() - i * 86400000 * 2).toISOString(), schemaName: kind === 'agent' ? `cr_${d[0].replace(/\W/g, '')}` : undefined }));
    return { items, more: false };
  }
  public async ensureTransferSolution(uniqueName: string, friendlyName: string, version: string): Promise<{ solution: ISolution; existed: boolean }> {
    await wait(700); return { solution: { solutionid: `tmp-${uniqueName}`, uniquename: uniqueName, friendlyname: friendlyName, version, ismanaged: false }, existed: false };
  }
  public async addSolutionComponent(): Promise<void> { await wait(600); }
  public async deleteStaleTransferPackages(): Promise<void> { await wait(100); }
  public async removeManagedTables(): Promise<number> { await wait(100); return 0; }
  public async deleteSolution(): Promise<void> { await wait(300); }
  public async findBot(): Promise<{ botid: string; statuscode: number }> { await wait(300); return { botid: 'bot-1', statuscode: 3 }; }
  public async waitForBotProvisioning(_id: string, p: (t: string) => void): Promise<number> { p('Agent wird im Ziel bereitgestellt …'); await wait(1500); return 1; }
  public async publishBot(): Promise<void> { await wait(1000); }
  public async getOrganizationFlags(): Promise<Record<string, unknown>> { await wait(200); return { enableflowsinsolutionbydefault: true, enablecanvasappsinsolutionsbydefault: false }; }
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
      // Quelle: SharePoint selbst angelegt, aber mit einem Service-Konto angemeldet; Outlook über ein Service-Konto; Teams über das eigene Konto
      { logicalName: 'pplf_sharedsharepointonline_1', displayName: 'Urlaub – SharePoint', connectorId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline', sourceConnectionId: 'src-sp' },
      { logicalName: 'pplf_sharedoffice365_1', displayName: 'Urlaub – Office 365 Outlook', connectorId: '/providers/Microsoft.PowerApps/apis/shared_office365', sourceConnectionId: 'src-o365' },
      { logicalName: 'pplf_sharedteams_1', displayName: 'Urlaub – Teams', connectorId: '/providers/Microsoft.PowerApps/apis/shared_teams', sourceConnectionId: 'src-teams' }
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
