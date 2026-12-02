import { AadHttpClientFactory } from '@microsoft/sp-http';
import {
  IEnvironment, ILogLine, INextStep, ISolution, ISolutionFile, ITransferObject, ITransferOptions, ITransferStep, StepStatus, TransferKind
} from '../models/types';
import { KIND_LABELS, nextSteps, removeTransferPackage } from './ObjectTransferService';
import { DataverseService, IStageResult } from './DataverseService';
import { ILogEntry, LogService } from './LogService';
import { errorMessage, fileSizeFromBase64, solutionFileName } from './utils';
import { isApiError } from './http';
import { friendlyErrorHint } from './PreflightService';

export interface ITransferPlan {
  source: IEnvironment;
  /** undefined = nur exportieren */
  target?: IEnvironment;
  solution: ISolution;
  targetSolution?: ISolution;
  options: ITransferOptions;
  envVarValues: { schemaname: string; value: string }[];
  connectionBindings: { logicalName: string; displayName: string; connectorId: string; connectionId: string }[];
  /** Was übertragen wird (Standard: Solution) */
  kind?: TransferKind;
  /** Bei Flow/App/Agent: das Objekt; plan.solution ist dann das vorübergehende Transfer-Paket */
  object?: ITransferObject;
  /** Nicht verwaltet: "Alle Anpassungen veröffentlichen" im Ziel überspringen (z. B. Flow ohne Tabellen/Formulare) */
  skipTargetPublish?: boolean;
}

export interface ITransferCallbacks {
  onStep: (key: string, status: StepStatus, detail?: string, progress?: number) => void;
  onLog: (level: ILogLine['level'], text: string) => void;
  onFile: (kind: 'export' | 'backup', file: ISolutionFile) => void;
}

export interface ITransferResult {
  succeeded: boolean;
  message: string;
  durationSec: number;
  /** Checkliste "Jetzt noch erledigen" (nur bei Erfolg) */
  nextSteps?: INextStep[];
  /** Übertragen, aber ein Nachbearbeitungsschritt hat nicht geklappt */
  warning?: boolean;
  /** Die Solution wurde danach in der Quelle gelöscht */
  sourceDeleted?: boolean;
}

export function buildSteps(plan: ITransferPlan): ITransferStep[] {
  const o = plan.options;
  const exportOnly = !plan.target;
  const steps: ITransferStep[] = [];
  if (o.newVersion && o.newVersion !== plan.solution.version) {
    steps.push({ key: 'version', label: `Version in Quelle auf ${o.newVersion} setzen`, status: 'pending' });
  }
  if (o.publishSolution) {
    steps.push({ key: 'publishSolution', label: `Änderungen ${plan.object ? 'des Transfer-Pakets' : 'dieser Solution'} in der Quelle veröffentlichen`, status: 'pending' });
  }
  steps.push({ key: 'export', label: `Export aus "${plan.source.displayName}" (${o.managed ? 'verwaltet' : 'nicht verwaltet'})`, status: 'pending' });
  if (!exportOnly) {
    if (o.backupTarget && plan.targetSolution && !plan.targetSolution.ismanaged) {
      steps.push({ key: 'backup', label: 'Backup der bestehenden Ziel-Solution', status: 'pending' });
    }
    steps.push({ key: 'stage', label: 'Abhängigkeiten im Ziel prüfen', status: 'pending' });
    steps.push({ key: 'import', label: `Import in "${plan.target?.displayName}"${o.upgrade ? ' (als Upgrade)' : ''}`, status: 'pending' });
    if (o.upgrade) {
      steps.push({ key: 'upgrade', label: 'Upgrade anwenden (alte Version entfernen)', status: 'pending' });
    }
    if (!o.managed && !plan.skipTargetPublish) {
      steps.push({ key: 'publishTarget', label: 'Alle Anpassungen im Ziel veröffentlichen (auch offene Änderungen anderer)', status: 'pending' });
    }
    if (plan.object && plan.object.kind === 'agent') {
      steps.push({ key: 'agent', label: 'Agent im Ziel bereitstellen und veröffentlichen', status: 'pending' });
    }
  }
  if (plan.object) {
    steps.push({ key: 'cleanup', label: 'Vorübergehendes Transfer-Paket in der Quelle entfernen', status: 'pending' });
  } else if (!exportOnly && o.deleteSourceAfter && !plan.solution.ismanaged) {
    steps.push({ key: 'deleteSource', label: `Solution „${plan.solution.friendlyname}“ in der Quelle löschen (Inhalte bleiben)`, status: 'pending' });
  }
  return steps;
}

/** Führt Export (+ optional Backup, Import, Upgrade) aus und protokolliert das Ergebnis. */
export async function runTransfer(
  factory: AadHttpClientFactory,
  plan: ITransferPlan,
  cb: ITransferCallbacks,
  log?: { service: LogService; listId: string }
): Promise<ITransferResult> {
  const startTime = Date.now();
  const o = plan.options;
  let version = plan.solution.version;
  let currentStep = '';

  const step = (key: string, status: StepStatus, detail?: string, progress?: number): void => {
    currentStep = key;
    cb.onStep(key, status, detail, progress);
  };

  let result: ITransferResult;
  const post: { agentNotPublished?: boolean; licenseMissing?: boolean; targetNotPublished?: boolean; cleanupFailed?: string } = {};
  let agentId: string | undefined;
  try {
    const source = DataverseService.get(factory, plan.source.instanceUrl);
    const target = plan.target ? DataverseService.get(factory, plan.target.instanceUrl) : undefined;

    // 1. Version
    if (o.newVersion && o.newVersion !== plan.solution.version) {
      step('version', 'running');
      await source.setSolutionVersion(plan.solution.solutionid, o.newVersion);
      version = o.newVersion;
      cb.onLog('info', `Version von ${plan.solution.version} auf ${version} gesetzt.`);
      step('version', 'done', version);
    }

    // 2. Gezielt nur die Teile dieser Solution veröffentlichen, damit unveröffentlichte Änderungen mitkommen
    if (o.publishSolution) {
      step('publishSolution', 'running', 'Tabellen, Formulare, Ansichten, Webressourcen und Apps dieser Solution …');
      try {
        const r = await source.publishSolutionComponents(plan.solution.solutionid);
        const t = r.targets;
        const what = [
          t.entities.length ? `${t.entities.length} Tabelle${t.entities.length === 1 ? '' : 'n'}` : '',
          t.webresources.length ? `${t.webresources.length} Webressource${t.webresources.length === 1 ? '' : 'n'}` : '',
          !r.minimal && t.optionsets.length ? `${t.optionsets.length} Auswahl${t.optionsets.length === 1 ? '' : 'en'}` : '',
          !r.minimal && t.appmodules.length ? `${t.appmodules.length} App${t.appmodules.length === 1 ? '' : 's'}` : ''
        ].filter(x => !!x).join(', ');
        cb.onLog('info', r.published ? `Veröffentlicht: ${what}.` : 'Nichts zu veröffentlichen (keine Tabellen, Webressourcen oder Apps in der Solution).');
        if (r.minimal) {
          cb.onLog('warning', 'Globale Auswahlen und modellgesteuerte Apps konnten nicht gezielt veröffentlicht werden. ' +
            'Haben sie unveröffentlichte Änderungen, vorher im Maker-Portal „Alle Anpassungen veröffentlichen“ ausführen.');
        }
        if (r.unresolvedOptionsets > 0) {
          cb.onLog('warning', `${r.unresolvedOptionsets} globale Auswahl${r.unresolvedOptionsets === 1 ? '' : 'en'} konnte${r.unresolvedOptionsets === 1 ? '' : 'n'} nicht zugeordnet und daher nicht veröffentlicht werden.`);
        }
        step('publishSolution', r.published ? 'done' : 'skipped', r.published ? what : 'nichts zu veröffentlichen');
      } catch (e) {
        throw new Error(`Die Änderungen ${plan.object ? 'des Transfer-Pakets' : 'der Solution'} konnten nicht veröffentlicht werden: ${errorMessage(e)}. ` +
          'Ohne Veröffentlichen kämen unveröffentlichte Änderungen nicht mit. ' +
          (plan.object
            ? 'Tipp: in einigen Minuten erneut versuchen, oder unter „Optionen“ das Veröffentlichen abwählen, wenn du sicher alles veröffentlicht hast.'
            : 'Tipp: im Maker-Portal „Alle Anpassungen veröffentlichen“ ausführen, unter „Optionen“ das Veröffentlichen abwählen und den Transfer wiederholen.'));
      }
    }

    // 3. Export
    step('export', 'running');
    cb.onLog('info', `Export von ${plan.solution.uniquename} ${version} gestartet.`);
    const exported = await source.exportSolution(plan.solution.uniquename, o.managed, text => step('export', 'running', text));
    const exportFile: ISolutionFile = { fileName: solutionFileName(plan.solution.uniquename, version, o.managed), base64: exported };
    cb.onFile('export', exportFile);
    cb.onLog('success', `Export abgeschlossen (${fileSizeFromBase64(exported)}).`);
    step('export', 'done', fileSizeFromBase64(exported));

    if (!target || !plan.target) {
      result = { succeeded: true, message: 'Export abgeschlossen.', durationSec: (Date.now() - startTime) / 1000 };
    } else {
      // 4. Backup
      if (o.backupTarget && plan.targetSolution && !plan.targetSolution.ismanaged) {
        step('backup', 'running');
        const backup = await target.exportSolution(plan.targetSolution.uniquename, false, text => step('backup', 'running', text));
        cb.onFile('backup', {
          fileName: solutionFileName(plan.targetSolution.uniquename, plan.targetSolution.version, false, '_backup'),
          base64: backup
        });
        cb.onLog('success', `Backup der Ziel-Solution ${plan.targetSolution.version} erstellt (${fileSizeFromBase64(backup)}).`);
        step('backup', 'done', fileSizeFromBase64(backup));
      }

      // 5. Vorab-Prüfung im Ziel (StageSolution): fehlende Abhängigkeiten erkennen, bevor importiert wird.
      //    Ist die Prüfung technisch nicht möglich, wird trotzdem importiert (der Import prüft selbst).
      step('stage', 'running', 'Paket wird im Ziel geprüft …');
      let staged: IStageResult | undefined;
      try {
        staged = await target.stageSolution(exported);
      } catch (e) {
        cb.onLog('warning', `Vorab-Prüfung im Ziel nicht möglich (${errorMessage(e)}) – Import wird trotzdem versucht.`);
        step('stage', 'skipped', 'nicht verfügbar');
      }
      if (staged) {
        if (!staged.ok) {
          staged.missing.forEach(m => cb.onLog('error', `Fehlt im Ziel: ${m}`));
          staged.validationErrors.forEach(m => cb.onLog('error', m));
          throw new Error(staged.missing.length > 0
            ? `Im Ziel fehlen ${staged.missing.length} benötigte Komponente(n) – Import wurde nicht gestartet. Details im Protokoll. ` +
              'Nimm die Komponenten in die Solution auf oder installiere die benötigten Solutions zuerst im Ziel.'
            : `Das Paket ist für das Ziel nicht gültig: ${staged.validationErrors.join('; ')}`);
        }
        cb.onLog('success', 'Vorab-Prüfung im Ziel ohne Befund.');
        step('stage', 'done');
      }

      // 6. Import
      step('import', 'running', 'Import wird gestartet …', 0);
      const componentParameters: unknown[] = [
        ...plan.envVarValues.map(v => ({
          '@odata.type': 'Microsoft.Dynamics.CRM.environmentvariablevalue',
          schemaname: v.schemaname,
          value: v.value
        })),
        ...plan.connectionBindings.map(c => ({
          '@odata.type': 'Microsoft.Dynamics.CRM.connectionreference',
          connectionreferencelogicalname: c.logicalName,
          connectionreferencedisplayname: c.displayName,
          connectorid: c.connectorId,
          connectionid: c.connectionId
        }))
      ];
      if (componentParameters.length > 0) {
        cb.onLog('info', `${plan.envVarValues.length} Umgebungsvariable(n) und ${plan.connectionBindings.length} Verbindungsreferenz(en) werden gesetzt.`);
      }
      const started = await target.importSolutionAsync(exported, {
        overwriteUnmanaged: o.overwriteUnmanaged,
        publishWorkflows: o.publishWorkflows,
        holdingSolution: o.upgrade
      }, componentParameters, staged ? staged.uploadId : undefined);
      cb.onLog('info', `Import gestartet (Job ${started.importJobId}).`);
      const importResult = await target.waitForAsyncOperation(
        started.asyncOperationId,
        (text, percent) => step('import', 'running', text, percent),
        'Import',
        started.importJobId);
      if (!importResult.succeeded) {
        const failures = await target.getImportFailures(started.importJobId);
        failures.forEach(f => cb.onLog('error', `${f.component} – ${f.error}`));
        throw new Error(`Import fehlgeschlagen: ${importResult.message}`);
      }
      const warnings = await target.getImportFailures(started.importJobId);
      warnings.forEach(f => cb.onLog('warning', `${f.component} – ${f.error}`));
      cb.onLog('success', 'Import abgeschlossen.');
      step('import', 'done', undefined, 100);

      // 7. Upgrade
      if (o.upgrade) {
        step('upgrade', 'running');
        await target.deleteAndPromote(plan.solution.uniquename, text => step('upgrade', 'running', text));
        cb.onLog('success', 'Upgrade angewendet.');
        step('upgrade', 'done');
      }

      // 8. Nicht verwaltet: Anpassungen im Ziel veröffentlichen (Fehler nur als Warnung)
      if (!o.managed && !plan.skipTargetPublish) {
        step('publishTarget', 'running', 'Nötig nach nicht verwaltetem Import – kann einige Minuten dauern …');
        try {
          await target.publishAllCustomizations(text => step('publishTarget', 'running', text));
          cb.onLog('success', 'Alle Anpassungen im Ziel veröffentlicht (inkl. bisher unveröffentlichter Änderungen anderer).');
          step('publishTarget', 'done');
        } catch (e) {
          cb.onLog('warning', `Veröffentlichen im Ziel fehlgeschlagen: ${errorMessage(e)} – bitte im Maker-Portal „Alle Anpassungen veröffentlichen“ ausführen.`);
          step('publishTarget', 'error', 'bitte manuell veröffentlichen');
          post.targetNotPublished = true;
        }
      }
      // 9. Agent: Bereitstellung abwarten und veröffentlichen (Fehler nur als Warnung)
      if (plan.object && plan.object.kind === 'agent' && plan.object.schemaName) {
        step('agent', 'running', 'Agent wird gesucht …');
        try {
          const bot = await target.findBot(plan.object.schemaName);
          if (!bot) {
            throw new Error('Agent im Ziel nicht gefunden.');
          }
          agentId = bot.botid;
          const status = await target.waitForBotProvisioning(bot.botid, text => step('agent', 'running', text));
          if (status === 5) {
            cb.onLog('warning', 'Im Ziel fehlt die Copilot-Studio-Kapazität (Lizenz/Credits). Bitte beim Admin anfragen – danach den Agent in Copilot Studio veröffentlichen.');
            step('agent', 'error', 'Lizenz/Kapazität fehlt im Ziel');
            post.licenseMissing = true;
          } else if (status === 4) {
            cb.onLog('warning', 'Die Bereitstellung des Agents im Ziel ist fehlgeschlagen. Bitte in Copilot Studio prüfen.');
            step('agent', 'error', 'Bereitstellung fehlgeschlagen');
            post.agentNotPublished = true;
          } else {
            step('agent', 'running', 'Agent wird veröffentlicht …');
            await target.publishBot(bot.botid);
            cb.onLog('success', 'Agent im Ziel veröffentlicht.');
            step('agent', 'done');
          }
        } catch (e) {
          cb.onLog('warning', `Agent konnte nicht automatisch veröffentlicht werden: ${errorMessage(e)} – bitte in Copilot Studio „Veröffentlichen“ klicken.`);
          step('agent', 'error', 'bitte in Copilot Studio veröffentlichen');
          post.agentNotPublished = true;
        }
      }

      const what = plan.object ? `${KIND_LABELS[plan.object.kind].one} „${plan.object.name}“` : `${plan.solution.friendlyname} ${version}`;
      result = {
        succeeded: true,
        message: `${what} erfolgreich nach "${plan.target.displayName}" übertragen.`,
        durationSec: (Date.now() - startTime) / 1000
      };
    }
  } catch (e) {
    const hint = isApiError(e) ? friendlyErrorHint(e.code, e.message) : friendlyErrorHint(undefined, errorMessage(e));
    const msg = hint ? `${errorMessage(e)} – ${hint}` : errorMessage(e);
    if (currentStep) {
      cb.onStep(currentStep, 'error', msg);
    }
    cb.onLog('error', msg);
    result = { succeeded: false, message: msg, durationSec: (Date.now() - startTime) / 1000 };
  }

  // Vorübergehendes Transfer-Paket in der Quelle entfernen (auch nach Fehlern)
  if (plan.object) {
    cb.onStep('cleanup', 'running');
    try {
      await removeTransferPackage(DataverseService.get(factory, plan.source.instanceUrl), plan.solution.solutionid);
      cb.onStep('cleanup', 'done');
    } catch (e) {
      cb.onLog('warning', `Die Hilfs-Lösung „${plan.solution.friendlyname}“ konnte in der Quelle nicht gelöscht werden: ${errorMessage(e)}. Sie kann gefahrlos gelöscht werden.`);
      cb.onStep('cleanup', 'error', 'bitte manuell löschen');
      post.cleanupFailed = plan.solution.friendlyname;
    }
  }

  // Auf Wunsch: Solution nach erfolgreichem Import in der Quelle löschen. Bei nicht verwalteten Solutions löscht
  // Dataverse nur die Solution selbst – Flows, Apps, Tabellen usw. bleiben in der Quelle erhalten.
  let deleteSourceFailed = false;
  if (result.succeeded && plan.target && !plan.object && o.deleteSourceAfter && !plan.solution.ismanaged) {
    cb.onStep('deleteSource', 'running');
    try {
      await DataverseService.get(factory, plan.source.instanceUrl).deleteSolution(plan.solution.solutionid);
      cb.onStep('deleteSource', 'done');
      cb.onLog('success', `Solution „${plan.solution.friendlyname}“ in „${plan.source.displayName}“ gelöscht – ihre Inhalte bleiben dort erhalten.`);
      result.sourceDeleted = true;
      result.message = `${result.message} Die Solution wurde in der Quelle gelöscht.`;
    } catch (e) {
      deleteSourceFailed = true;
      cb.onStep('deleteSource', 'error', 'bitte manuell löschen');
      cb.onLog('warning', `Die Solution konnte in der Quelle nicht gelöscht werden: ${errorMessage(e)}`);
    }
  }

  // Checkliste "Jetzt noch erledigen" (inkl. nicht geglückter Nachbearbeitung)
  if (result.succeeded && plan.target) {
    result.nextSteps = nextSteps(plan.kind || 'solution', plan.source, plan.target, o.managed, agentId, post);
    if (deleteSourceFailed) {
      result.nextSteps.unshift({
        text: `Die Solution „${plan.solution.friendlyname}“ konnte in der Quelle nicht gelöscht werden – bitte unter „Lösungen“ löschen (die Inhalte bleiben erhalten).`,
        url: `https://make.powerapps.com/environments/${encodeURIComponent(plan.source.id)}/solutions`,
        linkText: 'Lösungen in der Quelle'
      });
    }
    if (post.agentNotPublished || post.licenseMissing || post.targetNotPublished || deleteSourceFailed) {
      result.warning = true;
      result.message = `${result.message} Ein Schritt danach hat nicht geklappt – siehe „Jetzt noch erledigen“.`;
    }
  }

  if (log && log.listId) {
    const entry: ILogEntry = {
      kind: plan.kind || 'solution',
      title: plan.object ? plan.object.name : plan.solution.friendlyname,
      solutionName: plan.solution.uniquename,
      version,
      sourceEnv: plan.source.displayName,
      targetEnv: plan.target ? plan.target.displayName : '–',
      managed: o.managed,
      status: !result.succeeded ? 'Fehlgeschlagen' : plan.target ? 'Erfolgreich' : 'Nur Export',
      message: result.message,
      durationSec: Math.round(result.durationSec)
    };
    try {
      await log.service.write(log.listId, entry);
      cb.onLog('info', 'Eintrag in die Protokoll-Liste geschrieben.');
    } catch (e) {
      cb.onLog('warning', `Protokoll konnte nicht geschrieben werden: ${errorMessage(e)}`);
    }
  }
  return result;
}
