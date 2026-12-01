import { AadHttpClientFactory } from '@microsoft/sp-http';
import {
  IEnvironment, ILogLine, ISolution, ISolutionFile, ITransferOptions, ITransferStep, StepStatus
} from '../models/types';
import { DataverseService } from './DataverseService';
import { ILogEntry, LogService } from './LogService';
import { errorMessage, fileSizeFromBase64, solutionFileName } from './utils';

export interface ITransferPlan {
  source: IEnvironment;
  /** undefined = nur exportieren */
  target?: IEnvironment;
  solution: ISolution;
  targetSolution?: ISolution;
  options: ITransferOptions;
  envVarValues: { schemaname: string; value: string }[];
  connectionBindings: { logicalName: string; displayName: string; connectorId: string; connectionId: string }[];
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
}

export function buildSteps(plan: ITransferPlan): ITransferStep[] {
  const o = plan.options;
  const exportOnly = !plan.target;
  const steps: ITransferStep[] = [];
  if (o.newVersion && o.newVersion !== plan.solution.version) {
    steps.push({ key: 'version', label: `Version in Quelle auf ${o.newVersion} setzen`, status: 'pending' });
  }
  if (o.publishBeforeExport) {
    steps.push({ key: 'publish', label: 'Alle Anpassungen in der Quelle veröffentlichen', status: 'pending' });
  }
  steps.push({ key: 'export', label: `Export aus "${plan.source.displayName}" (${o.managed ? 'verwaltet' : 'nicht verwaltet'})`, status: 'pending' });
  if (!exportOnly) {
    if (o.backupTarget && plan.targetSolution && !plan.targetSolution.ismanaged) {
      steps.push({ key: 'backup', label: 'Backup der bestehenden Ziel-Solution', status: 'pending' });
    }
    steps.push({ key: 'import', label: `Import in "${plan.target?.displayName}"${o.upgrade ? ' (als Upgrade)' : ''}`, status: 'pending' });
    if (o.upgrade) {
      steps.push({ key: 'upgrade', label: 'Upgrade anwenden (alte Version entfernen)', status: 'pending' });
    }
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

    // 2. Veröffentlichen
    if (o.publishBeforeExport) {
      step('publish', 'running', 'Kann bei großen Environments einige Minuten dauern …');
      await source.publishAll();
      cb.onLog('info', 'Alle Anpassungen in der Quelle veröffentlicht.');
      step('publish', 'done');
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

      // 5. Import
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
      }, componentParameters);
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

      // 6. Upgrade
      if (o.upgrade) {
        step('upgrade', 'running');
        await target.deleteAndPromote(plan.solution.uniquename, text => step('upgrade', 'running', text));
        cb.onLog('success', 'Upgrade angewendet.');
        step('upgrade', 'done');
      }
      result = {
        succeeded: true,
        message: `${plan.solution.friendlyname} ${version} erfolgreich nach "${plan.target.displayName}" übertragen.`,
        durationSec: (Date.now() - startTime) / 1000
      };
    }
  } catch (e) {
    const msg = errorMessage(e);
    if (currentStep) {
      cb.onStep(currentStep, 'error', msg);
    }
    cb.onLog('error', msg);
    result = { succeeded: false, message: msg, durationSec: (Date.now() - startTime) / 1000 };
  }

  if (log && log.listId) {
    const entry: ILogEntry = {
      title: plan.solution.friendlyname,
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
