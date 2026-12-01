import { IAccessCheck, IDependencyReport, IMissingComponent } from '../models/types';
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

export interface IRequirement {
  privilege: string;
  label: string;
  /** Wann das Recht gebraucht wird (für die Anzeige) */
  when: string;
  required: boolean;
  /** Rolle, die der Benutzer anfragen soll */
  role: string;
}

/** Welche Rechte im Quell-Environment für den gewählten Ablauf nötig sind. */
export function sourceRequirements(bumpVersion: boolean): IRequirement[] {
  return [
    { privilege: 'prvReadSolution', label: PRIVILEGE_LABELS.prvReadSolution, when: 'immer', required: true, role: 'System Customizer' },
    { privilege: 'prvExportCustomization', label: PRIVILEGE_LABELS.prvExportCustomization, when: 'immer', required: true, role: 'System Customizer' },
    { privilege: 'prvWriteSolution', label: 'Solutions ändern (Version erhöhen)', when: 'Version erhöhen', required: bumpVersion, role: 'System Customizer' }
  ];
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
 * Wertet RetrieveMissingDependencies der Quelle aus:
 * - Basis-Solution "Active" (nicht verwaltet) → Komponente ist in der Quelle vorhanden, aber nicht in der Solution
 * - verwaltete Basis-Solution → muss im Ziel installiert sein (wird gegen das Ziel geprüft)
 * - System/Basic → Plattform, ignorieren
 */
export async function analyzeDependencies(
  source: DataverseService,
  target: DataverseService | undefined,
  uniqueName: string
): Promise<IDependencyReport> {
  const deps = await source.getMissingDependencies(uniqueName);
  const report: IDependencyReport = { notInSolution: [], requiredSolutions: [], ignored: 0 };
  if (deps.length === 0) {
    return report;
  }

  const baseIds = Array.from(new Set(deps.map(d => (d.requiredcomponentbasesolutionid || '').toLowerCase()).filter(id => !!id)));
  const baseSolutions = await source.getSolutionsByIds(baseIds);

  // Komponenten deduplizieren, Abhängige sammeln
  interface IEntry { dep: typeof deps[0]; dependents: string[] }
  const byComponent = new Map<string, IEntry>();
  deps.forEach(d => {
    const key = `${d.requiredcomponenttype}|${(d.requiredcomponentobjectid || '').toLowerCase()}`;
    const entry = byComponent.get(key) || { dep: d, dependents: [] };
    const dependent = `${d.dependentcomponenttype}|${d.dependentcomponentobjectid}|${d.dependentcomponentparentid || ''}`;
    if (entry.dependents.indexOf(dependent) < 0) {
      entry.dependents.push(dependent);
    }
    byComponent.set(key, entry);
  });

  // 1) ALLE Einträge einordnen (ohne weitere Requests)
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

  // 2) Namen begrenzt und gedrosselt auflösen (Dataverse lehnt > 52 parallele Requests je Benutzer mit 429 ab)
  const MAX_PARALLEL = 6;
  const MAX_NAMED = 30;
  let running = 0;
  const queue: (() => void)[] = [];
  const limited = (fn: () => Promise<string>): Promise<string> => new Promise<string>((resolve, reject) => {
    const run = (): void => {
      running++;
      fn().then(resolve, reject).then(() => {
        running--;
        const next = queue.shift();
        if (next) {
          next();
        }
      }, () => undefined);
    };
    if (running < MAX_PARALLEL) {
      run();
    } else {
      queue.push(run);
    }
  });
  const nameCache = new Map<string, Promise<string>>();
  const nameOf = (type: number, id: string, parent?: string): Promise<string> => {
    const k = `${type}|${id}`;
    let p = nameCache.get(k);
    if (!p) {
      p = limited(() => source.getComponentName(type, id, parent));
      nameCache.set(k, p);
    }
    return p;
  };
  const fallbackName = (d: typeof deps[0]): string =>
    `${DataverseService.componentTypeLabel(Number(d.requiredcomponenttype), true)} (${(d.requiredcomponentobjectid || '').substring(0, 8)}…)`;

  report.notInSolution = await Promise.all(active.map(async (entry, i): Promise<IMissingComponent> => {
    if (i >= MAX_NAMED) {
      return { label: fallbackName(entry.dep), neededBy: [] };
    }
    const label = await nameOf(Number(entry.dep.requiredcomponenttype), entry.dep.requiredcomponentobjectid, entry.dep.requiredcomponentparentid);
    const neededBy = await Promise.all(entry.dependents.slice(0, 2).map(s => {
      const [t, id, parent] = s.split('|');
      return nameOf(Number(t), id, parent || undefined);
    }));
    return { label, neededBy };
  }));

  // 3) Verwaltete Basis-Solutions im Ziel prüfen (installiert? Version?)
  const groups = Array.from(solutionGroups.values());
  await Promise.all(groups.map(async g => {
    const components = await Promise.all(g.sample.map(e =>
      nameOf(Number(e.dep.requiredcomponenttype), e.dep.requiredcomponentobjectid, e.dep.requiredcomponentparentid)));
    let presentInTarget: boolean | undefined;
    let olderInTarget: boolean | undefined;
    let targetVersion: string | undefined;
    if (target) {
      try {
        const t = await target.getSolutionByUniqueName(g.uniqueName);
        targetVersion = t ? t.version : undefined;
        presentInTarget = !!t;
        olderInTarget = !!t && compareVersions(t.version, g.version) < 0;
      } catch {
        presentInTarget = undefined;
      }
    }
    report.requiredSolutions.push({
      uniqueName: g.uniqueName, friendlyName: g.friendlyName, version: g.version,
      presentInTarget, olderInTarget, targetVersion, components
    });
  }));
  report.notInSolution.sort((a, b) => a.label.localeCompare(b.label, 'de'));
  report.requiredSolutions.sort((a, b) => a.friendlyName.localeCompare(b.friendlyName, 'de'));
  return report;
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
