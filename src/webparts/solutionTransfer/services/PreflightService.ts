import { IAccessCheck, IDependencyReport } from '../models/types';
import { DataverseService } from './DataverseService';
import { compareVersions } from './utils';

/**
 * Rechte, die das Webpart prüft. Namen = Dataverse-Privilegien (prv…).
 * Rollen-Empfehlung: Quelle und Ziel "System Customizer" (oder System Administrator);
 * Plug-ins und Sicherheitsrollen im Ziel erfordern "System Administrator".
 */
export const PRIVILEGE_LABELS: Record<string, string> = {
  prvReadSolution: 'Solutions lesen',
  prvExportCustomization: 'Anpassungen exportieren',
  prvWriteSolution: 'Solutions ändern',
  prvCreateSolution: 'Solutions anlegen',
  prvImportCustomization: 'Anpassungen importieren',
  prvDeleteSolution: 'Solutions löschen (für Upgrade)',
  prvCreatePluginAssembly: 'Plug-in-Assemblies anlegen',
  prvCreateRole: 'Sicherheitsrollen anlegen',
  prvCreateEntity: 'Tabellen anlegen',
  prvWriteEntity: 'Tabellen ändern',
  prvActivateBusinessRule: 'Geschäftsregeln aktivieren',
  prvActivateBusinessProcessFlow: 'Geschäftsprozessflüsse aktivieren',
  prvActivateSynchronousWorkflow: 'Echtzeit-Prozesse aktivieren'
};

export const SOURCE_PRIVILEGES = ['prvReadSolution', 'prvExportCustomization', 'prvWriteSolution'];
export const TARGET_PRIVILEGES = [
  'prvReadSolution', 'prvCreateSolution', 'prvWriteSolution', 'prvImportCustomization',
  'prvDeleteSolution', 'prvExportCustomization', 'prvCreatePluginAssembly', 'prvCreateRole',
  'prvCreateEntity', 'prvWriteEntity', 'prvActivateBusinessRule', 'prvActivateBusinessProcessFlow', 'prvActivateSynchronousWorkflow'
];

/**
 * Alle Rechte, die das Webpart kennt – je Umgebung EIN Aufruf für alle (zwischengespeichert).
 * Dieselbe Umgebung kann so als Quelle und als Ziel dienen, ohne erneut zu prüfen.
 */
export const ACCESS_PRIVILEGES = TARGET_PRIVILEGES.concat(SOURCE_PRIVILEGES.filter(p => TARGET_PRIVILEGES.indexOf(p) < 0));

export interface IRequirement {
  privilege: string;
  label: string;
  /** Wann das Recht gebraucht wird (für die Anzeige) */
  when: string;
  required: boolean;
  /** Rolle, die der Benutzer anfragen soll */
  role: string;
}

/**
 * Welche Rechte im Quell-Environment für den gewählten Ablauf nötig sind.
 * Flow, App oder Agent: Das Webpart legt in der Quelle eine Hilfs-Lösung an, füllt sie und löscht sie danach wieder.
 */
export function sourceRequirements(bumpVersion: boolean, objectMode: boolean = false, deleteAfter: boolean = false): IRequirement[] {
  const reqs: IRequirement[] = [
    { privilege: 'prvReadSolution', label: PRIVILEGE_LABELS.prvReadSolution, when: 'immer', required: true, role: 'System Customizer' },
    { privilege: 'prvExportCustomization', label: PRIVILEGE_LABELS.prvExportCustomization, when: 'immer', required: true, role: 'System Customizer' }
  ];
  if (objectMode) {
    reqs.push(
      { privilege: 'prvCreateSolution', label: 'Solutions anlegen (Hilfs-Lösung)', when: 'Flow, App oder Agent vorbereiten', required: true, role: 'System Customizer' },
      { privilege: 'prvWriteSolution', label: 'Solutions ändern (Hilfs-Lösung füllen)', when: 'Flow, App oder Agent vorbereiten', required: true, role: 'System Customizer' },
      { privilege: 'prvDeleteSolution', label: 'Solutions löschen (Hilfs-Lösung aufräumen)', when: 'nach dem Transfer', required: false, role: 'System Customizer' }
    );
  } else {
    reqs.push({ privilege: 'prvWriteSolution', label: 'Solutions ändern (Version erhöhen)', when: 'Version erhöhen', required: bumpVersion, role: 'System Customizer' });
    if (deleteAfter) {
      reqs.push({ privilege: 'prvDeleteSolution', label: 'Solutions löschen', when: 'Solution nach dem Transfer in der Quelle löschen', required: true, role: 'System Customizer' });
    }
  }
  return reqs;
}

/** Welche Rechte im Ziel-Environment für den gewählten Ablauf nötig sind. */
export function targetRequirements(opts: {
  solutionExists: boolean;
  upgrade: boolean;
  backup: boolean;
  hasPlugins: boolean;
  hasSecurityRoles: boolean;
  hasTables: boolean;
  /** PublishWorkflows aktiv und Prozess-Art enthalten */
  activateBusinessRules: boolean;
  activateBusinessProcessFlows: boolean;
  activateRealtimeProcesses: boolean;
}): IRequirement[] {
  return [
    { privilege: 'prvReadSolution', label: PRIVILEGE_LABELS.prvReadSolution, when: 'immer', required: true, role: 'System Customizer' },
    { privilege: 'prvImportCustomization', label: PRIVILEGE_LABELS.prvImportCustomization, when: 'immer', required: true, role: 'System Customizer' },
    { privilege: 'prvCreateSolution', label: PRIVILEGE_LABELS.prvCreateSolution, when: opts.upgrade ? 'Upgrade (legt Holding-Solution an)' : 'Erstinstallation', required: !opts.solutionExists || opts.upgrade, role: 'System Customizer' },
    { privilege: 'prvWriteSolution', label: PRIVILEGE_LABELS.prvWriteSolution, when: 'Update/Upgrade', required: opts.solutionExists, role: 'System Customizer' },
    { privilege: 'prvDeleteSolution', label: PRIVILEGE_LABELS.prvDeleteSolution, when: 'Upgrade', required: opts.upgrade, role: 'System Customizer' },
    { privilege: 'prvExportCustomization', label: 'Anpassungen exportieren (Backup)', when: 'Backup', required: opts.backup, role: 'System Customizer' },
    { privilege: 'prvCreatePluginAssembly', label: PRIVILEGE_LABELS.prvCreatePluginAssembly, when: 'Solution enthält Plug-ins', required: opts.hasPlugins, role: 'System Administrator' },
    { privilege: 'prvCreateRole', label: PRIVILEGE_LABELS.prvCreateRole, when: 'Solution enthält Sicherheitsrollen', required: opts.hasSecurityRoles, role: 'System Administrator' },
    { privilege: 'prvCreateEntity', label: PRIVILEGE_LABELS.prvCreateEntity, when: 'Solution enthält Tabellen', required: opts.hasTables, role: 'System Customizer' },
    { privilege: 'prvWriteEntity', label: PRIVILEGE_LABELS.prvWriteEntity, when: 'Solution enthält Tabellen', required: opts.hasTables, role: 'System Customizer' },
    { privilege: 'prvActivateBusinessRule', label: PRIVILEGE_LABELS.prvActivateBusinessRule, when: 'Prozesse aktivieren', required: opts.activateBusinessRules, role: 'System Customizer' },
    { privilege: 'prvActivateBusinessProcessFlow', label: PRIVILEGE_LABELS.prvActivateBusinessProcessFlow, when: 'Prozesse aktivieren', required: opts.activateBusinessProcessFlows, role: 'System Customizer' },
    { privilege: 'prvActivateSynchronousWorkflow', label: PRIVILEGE_LABELS.prvActivateSynchronousWorkflow, when: 'Prozesse aktivieren', required: opts.activateRealtimeProcesses, role: 'System Customizer' }
  ];
}

/** Fehlende Pflichtrechte (nur sicher fehlende – "unbekannt" blockiert nicht). */
export function missingRequired(check: IAccessCheck | undefined, reqs: IRequirement[]): IRequirement[] {
  if (!check || check.status !== 'ok') {
    return [];
  }
  return reqs.filter(r => r.required && check.privileges[r.privilege] === false);
}

/**
 * Wertet RetrieveMissingDependencies der Quelle aus (nur Quelle, unabhängig vom Ziel – 5 Minuten zwischengespeichert):
 * - Basis-Solution "Active" (nicht verwaltet) → Komponente ist in der Quelle vorhanden, aber nicht in der Solution
 * - verwaltete Basis-Solution → muss im Ziel installiert sein (Abgleich mit dem Ziel: checkRequiredSolutionsInTarget)
 * - System/Basic → Plattform, ignorieren
 * Namen werden gebündelt aufgelöst (ein Aufruf je Komponententyp statt einer je Komponente).
 */
export function analyzeSourceDependencies(source: DataverseService, uniqueName: string): Promise<IDependencyReport> {
  return source.cachedAnalysis(`depreport|${uniqueName.toLowerCase()}`, () => loadSourceDependencies(source, uniqueName));
}

async function loadSourceDependencies(source: DataverseService, uniqueName: string): Promise<IDependencyReport> {
  const deps = await source.getMissingDependencies(uniqueName);
  const report: IDependencyReport = { notInSolution: [], requiredSolutions: [], ignored: 0 };
  if (deps.length === 0) {
    return report;
  }

  const baseIds = Array.from(new Set(deps.map(d => (d.requiredcomponentbasesolutionid || '').toLowerCase()).filter(id => !!id)));
  const baseSolutions = await source.getSolutionsByIds(baseIds);

  // Komponenten deduplizieren, Abhängige sammeln
  interface IEntry { dep: typeof deps[0]; dependents: { type: number; id: string; parent?: string }[] }
  const byComponent = new Map<string, IEntry>();
  deps.forEach(d => {
    const key = DataverseService.nameKey(Number(d.requiredcomponenttype), d.requiredcomponentobjectid);
    const entry = byComponent.get(key) || { dep: d, dependents: [] };
    if (!entry.dependents.some(x => x.id === d.dependentcomponentobjectid && x.type === Number(d.dependentcomponenttype))) {
      entry.dependents.push({ type: Number(d.dependentcomponenttype), id: d.dependentcomponentobjectid, parent: d.dependentcomponentparentid || undefined });
    }
    byComponent.set(key, entry);
  });

  // 1) Einträge einordnen (ohne weitere Aufrufe)
  const active: IEntry[] = [];
  const solutionGroups = new Map<string, { uniqueName: string; friendlyName: string; version: string; sample: IEntry[] }>();
  byComponent.forEach(entry => {
    const base = baseSolutions.get((entry.dep.requiredcomponentbasesolutionid || '').toLowerCase());
    const baseName = base ? base.uniquename : '';
    if (baseName === 'System' || baseName === 'Basic') {
      report.ignored++;
    } else if (!base || baseName === 'Active' || !base.ismanaged) {
      active.push(entry);
    } else {
      const g = solutionGroups.get(base.uniquename) ||
        { uniqueName: base.uniquename, friendlyName: base.friendlyname, version: base.version, sample: [] };
      if (g.sample.length < 5) {
        g.sample.push(entry);
      }
      solutionGroups.set(base.uniquename, g);
    }
  });

  // 2) Namen gebündelt auflösen: benötigte Komponenten + je bis zu zwei abhängige
  const wanted: { type: number; id: string; parent?: string }[] = [];
  const req = (e: IEntry): { type: number; id: string; parent?: string } =>
    ({ type: Number(e.dep.requiredcomponenttype), id: e.dep.requiredcomponentobjectid, parent: e.dep.requiredcomponentparentid || undefined });
  active.forEach(e => { wanted.push(req(e)); wanted.push(...e.dependents.slice(0, 2)); });
  solutionGroups.forEach(g => g.sample.forEach(e => wanted.push(req(e))));
  const names = await source.resolveComponentNames(wanted).catch(() => new Map<string, string>());
  const nameOf = (c: { type: number; id: string }): string =>
    names.get(DataverseService.nameKey(c.type, c.id)) || DataverseService.fallbackName(c.type, c.id);

  report.notInSolution = active.map(e => ({
    label: nameOf(req(e)), neededBy: e.dependents.slice(0, 2).map(nameOf),
    componentType: Number(e.dep.requiredcomponenttype), objectId: e.dep.requiredcomponentobjectid
  }));
  report.requiredSolutions = Array.from(solutionGroups.values()).map(g => ({
    uniqueName: g.uniqueName, friendlyName: g.friendlyName, version: g.version, components: g.sample.map(e => nameOf(req(e)))
  }));
  report.notInSolution.sort((a, b) => a.label.localeCompare(b.label, 'de'));
  report.requiredSolutions.sort((a, b) => a.friendlyName.localeCompare(b.friendlyName, 'de'));
  return report;
}

/**
 * Abgleich mit dem Ziel: Sind die benötigten verwalteten Solutions dort installiert (und aktuell genug)?
 * Ein einziger Aufruf für alle Solutions (OR-Filter) – das Quell-Ergebnis bleibt unverändert.
 */
export async function checkRequiredSolutionsInTarget(target: DataverseService | undefined, report: IDependencyReport): Promise<IDependencyReport> {
  if (!target || report.requiredSolutions.length === 0) {
    return report;
  }
  let installed: Map<string, { version: string }> | undefined;
  try {
    installed = await target.getSolutionsByUniqueNames(report.requiredSolutions.map(g => g.uniqueName));
  } catch {
    installed = undefined; // nicht prüfbar → "unbekannt"
  }
  return {
    ...report,
    requiredSolutions: report.requiredSolutions.map(g => {
      if (!installed) {
        return { ...g, presentInTarget: undefined, olderInTarget: undefined, targetVersion: undefined };
      }
      const t = installed.get(g.uniqueName.toLowerCase());
      return {
        ...g,
        presentInTarget: !!t,
        olderInTarget: !!t && compareVersions(t.version, g.version) < 0,
        targetVersion: t ? t.version : undefined
      };
    })
  };
}

/** Quelle analysieren (zwischengespeichert) und – falls gewählt – mit dem Ziel abgleichen. */
export async function analyzeDependencies(
  source: DataverseService,
  target: DataverseService | undefined,
  uniqueName: string
): Promise<IDependencyReport> {
  return checkRequiredSolutionsInTarget(target, await analyzeSourceDependencies(source, uniqueName));
}

/** Verständlicher Zusatztext für bekannte Dataverse-Fehlercodes. */
export function friendlyErrorHint(code?: string, message?: string): string | undefined {
  const c = (code || '').toLowerCase();
  const m = (message || '').toLowerCase();
  if (c === '0x80040220' || m.indexOf('missing prv') >= 0 || (m.indexOf('privilege') >= 0 && m.indexOf('missing') >= 0)) {
    return 'Dir fehlt ein Recht im Environment. Die Meldung nennt das fehlende Privileg – bitte beim Environment-Admin die Rolle „System Customizer“ (bei Plug-ins/Sicherheitsrollen „System Administrator“) anfragen.';
  }
  if (c === '0x80072560') {
    return 'Du bist in diesem Environment kein Benutzer. Bitte Zugriff beim Environment-Admin anfragen.';
  }
  if (c === '0x80042f09') {
    return 'Dir ist in diesem Environment keine Sicherheitsrolle zugewiesen.';
  }
  if (c === '0x80072043') {
    return 'Im Ziel sind nicht verwaltete Anpassungen gesperrt („Block unmanaged customizations“). Bitte als verwaltete Solution übertragen.';
  }
  if (c === '0x80048018' || c === '0x80048d3c') {
    return 'Die Solution enthält Sicherheitsrollen. Dafür ist im Ziel die Rolle „System Administrator“ nötig.';
  }
  if (c === '0x80072041') {
    return 'Für Umgebungsvariablen vom Typ „Geheimnis“ brauchst du im Azure Key Vault die Rolle „Key Vault Secrets User“.';
  }
  if (c === '0x80045016') {
    return 'Dir fehlt das Recht, Prozesse/Geschäftsregeln zu aktivieren. Option „Flows und Plug-in-Schritte aktivieren“ abwählen oder Rechte anfragen.';
  }
  return undefined;
}
