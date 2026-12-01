import * as React from 'react';
import {
  ActionButton, Checkbox, ChoiceGroup, DefaultButton, Dialog, DialogFooter, DialogType, Icon, Link, MessageBar, MessageBarType, Pivot,
  PivotItem, PrimaryButton, Spinner, SpinnerSize, Stack, Text, TextField, TooltipHost, IconButton
} from '@fluentui/react';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import { oebbTheme } from '../oebbTheme';
import styles from './SolutionTransfer.module.scss';
import type { ISolutionTransferProps } from './ISolutionTransferProps';
import {
  IAccessCheck, IConnection, IConnectionReference, IDependencyReport, IEnvironment, IEnvironmentVariable, ILogLine, INextStep, ISolution,
  ISolutionContent, ISolutionFile, ITransferObject, ITransferOptions, ITransferStep, StepStatus, TransferKind
} from '../models/types';
import {
  analyzeDependencies, friendlyErrorHint, missingRequired, sourceRequirements, SOURCE_PRIVILEGES, targetRequirements, TARGET_PRIVILEGES
} from '../services/PreflightService';
import { isApiError } from '../services/http';
import { RightsHelpPanel } from './RightsHelpPanel';
import { AddEnvironmentDialog } from './AddEnvironmentDialog';
import { AccessCheckView, ContentSummary, DependencyReportView } from './PreflightViews';
import { DataverseService } from '../services/DataverseService';
import { PowerPlatformService } from '../services/PowerPlatformService';
import { buildSteps, ITransferPlan, runTransfer } from '../services/TransferService';
import { compareVersions, errorMessage, incrementVersion, isValidVersion } from '../services/utils';
import { EnvironmentPicker, skuLabel } from './EnvironmentPicker';
import { SolutionPicker } from './SolutionPicker';
import { ParametersSection } from './ParametersSection';
import { ConnectionsCheck } from './ConnectionsCheck';
import { StartPage } from './StartPage';
import { ObjectPicker } from './ObjectPicker';
import { DiagnosticsView } from './DiagnosticsView';
import { KIND_LABELS, prepareTransferPackage, removeTransferPackage } from '../services/ObjectTransferService';
import { ProgressSection } from './ProgressSection';
import { HistoryView } from './HistoryView';

interface IIssue {
  level: 'error' | 'warning' | 'info';
  text: string;
}

const NO_ACCESS_KEY = 'pplf-solutiontransfer-noaccess-v1';

function readNoAccess(): Set<string> {
  try {
    const raw = sessionStorage.getItem(NO_ACCESS_KEY);
    return new Set<string>(raw ? JSON.parse(raw) as string[] : []);
  } catch {
    return new Set<string>();
  }
}

function writeNoAccess(ids: Set<string>): void {
  try {
    const list: string[] = [];
    ids.forEach(id => list.push(id));
    sessionStorage.setItem(NO_ACCESS_KEY, JSON.stringify(list));
  } catch {
    // Speicher nicht verfügbar – nur für diese Ansicht merken
  }
}

const Section: React.FC<{ n: number; title: string; extra?: React.ReactNode; children?: React.ReactNode }> = ({ n, title, extra, children }) => (
  <div className={styles.card}>
    <Stack horizontal horizontalAlign="space-between" verticalAlign="start">
      <h3 className={styles.cardTitle}><span className={styles.stepNumber}>{n}</span>{title}</h3>
      {extra}
    </Stack>
    {children}
  </div>
);

const SolutionTransferApp: React.FC<ISolutionTransferProps> = (props) => {
  const { powerPlatform, aadHttpClientFactory, logService } = props;

  // Environments
  const [environments, setEnvironments] = React.useState<IEnvironment[]>([]);
  const [envLoading, setEnvLoading] = React.useState(true);
  const [envError, setEnvError] = React.useState<string>();
  const [source, setSource] = React.useState<IEnvironment>();
  const [target, setTarget] = React.useState<IEnvironment>();

  // Solutions
  const [solutions, setSolutions] = React.useState<ISolution[]>([]);
  const [solLoading, setSolLoading] = React.useState(false);
  const [solError, setSolError] = React.useState<string>();
  const [solution, setSolution] = React.useState<ISolution>();
  const [solReload, setSolReload] = React.useState(0);

  // Ziel-Analyse
  const [analyzing, setAnalyzing] = React.useState(false);
  const [analysisError, setAnalysisError] = React.useState<string>();
  const [targetSolution, setTargetSolution] = React.useState<ISolution | null>();
  const [envVars, setEnvVars] = React.useState<IEnvironmentVariable[]>([]);
  const [connRefs, setConnRefs] = React.useState<IConnectionReference[]>([]);
  const [connections, setConnections] = React.useState<IConnection[]>([]);
  const [connectionsError, setConnectionsError] = React.useState<string>();
  const [envVarValues, setEnvVarValues] = React.useState<Record<string, string>>({});
  const [connectionSelection, setConnectionSelection] = React.useState<Record<string, string>>({});
  const [analysisReload, setAnalysisReload] = React.useState(0);
  const [waitingForConnection, setWaitingForConnection] = React.useState(false);
  const [connRefreshing, setConnRefreshing] = React.useState(false);

  // Optionen
  const [options, setOptions] = React.useState<ITransferOptions>({
    managed: props.defaultManaged,
    overwriteUnmanaged: false,
    publishWorkflows: true,
    upgrade: false,
    backupTarget: true,
    publishBeforeExport: false,
    newVersion: ''
  });
  const [bumpVersion, setBumpVersion] = React.useState(false);

  // Ausführung
  const [confirmOpen, setConfirmOpen] = React.useState<'transfer' | 'export' | undefined>();
  const [prodConfirmed, setProdConfirmed] = React.useState(false);
  const [running, setRunning] = React.useState(false);
  const [steps, setSteps] = React.useState<ITransferStep[]>([]);
  const [log, setLog] = React.useState<ILogLine[]>([]);
  const [result, setResult] = React.useState<{ succeeded: boolean; message: string; nextSteps?: INextStep[] }>();
  const [exportFile, setExportFile] = React.useState<ISolutionFile>();
  const [backupFile, setBackupFile] = React.useState<ISolutionFile>();
  const [historyToken, setHistoryToken] = React.useState(0);
  const [lastTarget, setLastTarget] = React.useState<IEnvironment>();
  const [tab, setTab] = React.useState<'transfer' | 'history' | 'diagnose'>('transfer');

  // Was wird übertragen? (undefined = Startseite)
  const [kind, setKind] = React.useState<TransferKind>();
  const [selectedObject, setSelectedObject] = React.useState<ITransferObject>();
  const [preparing, setPreparing] = React.useState(false);
  const [prepareError, setPrepareError] = React.useState<string>();
  const [preparedObjectId, setPreparedObjectId] = React.useState<string>();
  // Vorbereitetes Transfer-Paket in der Quelle – wird nach dem Transfer bzw. beim Abbrechen wieder entfernt
  const tempPackageRef = React.useRef<{ instanceUrl: string; solutionId: string } | undefined>();
  const isObjectMode = !!kind && kind !== 'solution';

  // Prüfung: Rechte, Inhalt, Abhängigkeiten
  const [sourceAccess, setSourceAccess] = React.useState<IAccessCheck>();
  const [sourceAccessLoading, setSourceAccessLoading] = React.useState(false);
  const [targetAccess, setTargetAccess] = React.useState<IAccessCheck>();
  const [targetAccessLoading, setTargetAccessLoading] = React.useState(false);
  const [content, setContent] = React.useState<ISolutionContent>();
  const [contentLoading, setContentLoading] = React.useState(false);
  const [contentError, setContentError] = React.useState<string>();
  const [depReport, setDepReport] = React.useState<IDependencyReport>();
  const [depLoading, setDepLoading] = React.useState(false);
  const [depError, setDepError] = React.useState<string>();
  const [rightsHelpOpen, setRightsHelpOpen] = React.useState(false);
  const [addEnvFor, setAddEnvFor] = React.useState<'source' | 'target'>();
  const [scopeDetails, setScopeDetails] = React.useState(false);
  const [accessReload, setAccessReload] = React.useState(0);
  // Environments mit Ergebnis "kein Zugriff" (für diese Browser-Sitzung gemerkt)
  const [noAccessIds, setNoAccessIds] = React.useState<Set<string>>(() => readNoAccess());
  const markAccess = React.useCallback((envId: string, check: IAccessCheck): void => {
    if (check.status === 'error') {
      return; // Prüfung nicht möglich – nichts ändern
    }
    const id = envId.toLowerCase();
    setNoAccessIds(prev => {
      const has = prev.has(id);
      const blocked = check.status === 'noAccess';
      if (has === blocked) {
        return prev;
      }
      const next = new Set(prev);
      if (blocked) {
        next.add(id);
      } else {
        next.delete(id);
      }
      writeNoAccess(next);
      return next;
    });
  }, []);
  const idBase = React.useId();
  const tabIdOf = (key: string): string => `${idBase}-tab-${key}`;
  const panelId = `${idBase}-panel`;

  // ------------------------------------------------------------ Laden

  const loadEnvironments = React.useCallback((force: boolean) => {
    setEnvLoading(true);
    setEnvError(undefined);
    powerPlatform.getEnvironments(force)
      .then(r => {
        setEnvironments(r.environments);
      })
      .catch(e => setEnvError(errorMessage(e)))
      .then(() => setEnvLoading(false), () => undefined);
  }, [powerPlatform]);

  React.useEffect(() => loadEnvironments(false), [loadEnvironments]);

  // Rechte erneut prüfen (z. B. nachdem der Admin eine Rolle vergeben hat): Cache leeren, Prüfung neu auslösen
  const recheckAccess = (): void => {
    [source, target].forEach(e => { if (e) { DataverseService.get(aadHttpClientFactory, e.instanceUrl).clearAccessCache(); } });
    setAccessReload(x => x + 1);
  };

  // Solutions der Quelle – bei „Solutions neu laden“ (gleiche Quelle) bleibt die Auswahl erhalten
  const solSourceRef = React.useRef<string | undefined>();
  React.useEffect(() => {
    const sameSource = !!source && solSourceRef.current === source.id;
    solSourceRef.current = source?.id;
    if (!sameSource) {
      setSolution(undefined);
    }
    setSolutions([]);
    setSolError(undefined);
    if (!source || kind !== 'solution') {
      return;
    }
    let cancelled = false;
    setSolLoading(true);
    DataverseService.get(aadHttpClientFactory, source.instanceUrl).getSolutions(true)
      .then(r => {
        if (!cancelled) {
          setSolutions(r);
          setSolution(prev => prev ? r.filter(x => x.solutionid === prev.solutionid)[0] : prev);
        }
      })
      .catch(e => { if (!cancelled) { setSolError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setSolLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, solReload, kind]);

  // ------------------------------------------------------------ Einzelobjekte (Flow, App, Agent)

  /** Vorbereitetes Transfer-Paket verwerfen (in der Quelle löschen – Komponenten bleiben unverändert). */
  const discardPackage = React.useCallback((): void => {
    const temp = tempPackageRef.current;
    tempPackageRef.current = undefined;
    if (temp) {
      removeTransferPackage(DataverseService.get(aadHttpClientFactory, temp.instanceUrl), temp.solutionId).catch(() => undefined);
    }
    setPreparedObjectId(undefined);
    setPrepareError(undefined);
  }, [aadHttpClientFactory]);

  // Beim Schließen der Seite nicht verwendetes Paket aufräumen (Best effort)
  React.useEffect(() => () => {
    const temp = tempPackageRef.current;
    if (temp) {
      removeTransferPackage(DataverseService.get(aadHttpClientFactory, temp.instanceUrl), temp.solutionId).catch(() => undefined);
    }
  }, []);

  const selectKind = (k: TransferKind | undefined): void => {
    discardPackage();
    setSelectedObject(undefined);
    setSolution(undefined);
    setSteps([]);
    setResult(undefined);
    setKind(k);
    setOptions(o => ({ ...o, managed: k === 'solution' || k === undefined ? props.defaultManaged : false, upgrade: false }));
    setBumpVersion(false);
  };

  const selectObject = (o: ITransferObject | undefined): void => {
    if (running || preparing || (o && selectedObject && o.id === selectedObject.id)) {
      return;
    }
    discardPackage();
    setSolution(undefined);
    setSelectedObject(o);
  };

  /** Objekt in ein vorübergehendes Transfer-Paket packen → danach laufen alle Prüfungen wie bei einer Solution. */
  const prepare = async (): Promise<void> => {
    if (!source || !selectedObject) {
      return;
    }
    const obj = selectedObject;
    setPreparing(true);
    setPrepareError(undefined);
    try {
      const svc = DataverseService.get(aadHttpClientFactory, source.instanceUrl);
      const pkg = await prepareTransferPackage(svc, obj);
      tempPackageRef.current = { instanceUrl: source.instanceUrl, solutionId: pkg.solutionid };
      setPreparedObjectId(obj.id);
      setSolution(pkg);
    } catch (e) {
      const hint = friendlyErrorHint(isApiError(e) ? e.code : undefined, errorMessage(e));
      setPrepareError(`${errorMessage(e)}${hint ? ` – ${hint}` : ''}`);
    } finally {
      setPreparing(false);
    }
  };

  // Neue Version vorschlagen
  React.useEffect(() => {
    setOptions(o => ({ ...o, newVersion: solution ? incrementVersion(solution.version) : '' }));
  }, [solution?.solutionid]);

  // Analyse: Ziel-Solution, Umgebungsvariablen, Verbindungsreferenzen, Verbindungen.
  // Bei erneuter Analyse derselben Kombination (nach Transfer / „neu laden“) bleiben Eingaben erhalten.
  const analysisGenRef = React.useRef(0);
  const analysisKeyRef = React.useRef('');
  const envVarValuesRef = React.useRef<Record<string, string>>({});
  envVarValuesRef.current = envVarValues;
  const connectionSelectionRef = React.useRef<Record<string, string>>({});
  connectionSelectionRef.current = connectionSelection;
  React.useEffect(() => {
    analysisGenRef.current++;
    const key = `${source?.id}|${target?.id}|${solution?.solutionid}`;
    const sameKey = analysisKeyRef.current === key;
    analysisKeyRef.current = key;
    const keepValues = sameKey ? envVarValuesRef.current : {};
    const keepSelection = sameKey ? connectionSelectionRef.current : {};
    setTargetSolution(undefined);
    setEnvVars([]);
    setConnRefs([]);
    setConnections([]);
    setConnectionsError(undefined);
    setAnalysisError(undefined);
    if (!sameKey) {
      setEnvVarValues({});
      setConnectionSelection({});
    }
    setWaitingForConnection(false);
    if (!source || !solution) {
      return;
    }
    let cancelled = false;
    setAnalyzing(true);

    const run = async (): Promise<void> => {
      const src = DataverseService.get(aadHttpClientFactory, source.instanceUrl);
      const [vars, refs] = await Promise.all([
        src.getSolutionEnvironmentVariables(solution.solutionid),
        src.getSolutionConnectionReferences(solution.solutionid)
      ]);
      if (!target) {
        if (!cancelled) {
          setEnvVars(vars);
          setConnRefs(refs);
        }
        return;
      }
      const tgt = DataverseService.get(aadHttpClientFactory, target.instanceUrl);
      const [tSol, tVars, tBindings, conns] = await Promise.all([
        tgt.getSolutionByUniqueName(solution.uniquename),
        vars.length > 0 ? tgt.getEnvironmentVariableValues(vars.map(v => v.schemaname)) : Promise.resolve(new Map<string, IEnvironmentVariable>()),
        refs.length > 0 ? tgt.getConnectionReferenceBindings(refs.map(r => r.logicalName)) : Promise.resolve(new Map<string, string>()),
        refs.length > 0
          ? powerPlatform.getConnections(target.id).catch(e => { if (!cancelled) { setConnectionsError(errorMessage(e)); } return [] as IConnection[]; })
          : Promise.resolve([] as IConnection[])
      ]);
      if (cancelled) {
        return;
      }
      const mergedVars = vars.map(v => {
        const t = tVars.get(v.schemaname.toLowerCase());
        return { ...v, targetValue: t ? t.sourceValue : undefined };
      });
      const mergedRefs = refs.map(r => ({ ...r, targetConnectionId: tBindings.get(r.logicalName.toLowerCase()) }));

      // Vorbelegung: bestehender Zielwert, sonst aktueller Quellwert
      const values: Record<string, string> = {};
      mergedVars.forEach(v => {
        const k = v.schemaname.toLowerCase();
        values[k] = keepValues[k] !== undefined ? keepValues[k] : (v.targetValue ?? v.sourceValue ?? '');
      });
      // Vorbelegung Verbindungen: bestehende Zuordnung, sonst eindeutige Verbindung
      const selection: Record<string, string> = {};
      mergedRefs.forEach(r => {
        const apiName = PowerPlatformService.apiNameFromConnectorId(r.connectorId).toLowerCase();
        const matching = conns.filter(c => c.apiName.toLowerCase() === apiName && PowerPlatformService.isUsable(c));
        const kept = keepSelection[r.logicalName.toLowerCase()];
        if (kept && matching.some(c => c.id === kept)) {
          selection[r.logicalName.toLowerCase()] = kept;
        } else if (r.targetConnectionId && matching.some(c => c.id === r.targetConnectionId)) {
          selection[r.logicalName.toLowerCase()] = r.targetConnectionId;
        } else if (!r.targetConnectionId && matching.length === 1) {
          selection[r.logicalName.toLowerCase()] = matching[0].id;
        }
      });

      setTargetSolution(tSol || null);
      setEnvVars(mergedVars);
      setConnRefs(mergedRefs);
      setConnections(conns);
      setEnvVarValues(values);
      setConnectionSelection(selection);
    };

    run()
      .catch(e => { if (!cancelled) { setAnalysisError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setAnalyzing(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, target?.id, solution?.solutionid, analysisReload]);

  // Nur die Verbindungen im Ziel neu laden – Eingaben (Umgebungsvariablen, Zuordnungen) bleiben erhalten.
  // Neu angelegte, verwendbare Verbindungen werden offenen Verbindungsreferenzen automatisch zugeordnet.
  const connectionsRef = React.useRef<IConnection[]>([]);
  connectionsRef.current = connections;
  const refreshConnections = React.useCallback(async (): Promise<void> => {
    if (!target || connRefs.length === 0) {
      return;
    }
    const envId = target.id;
    const gen = analysisGenRef.current;
    setConnRefreshing(true);
    try {
      powerPlatform.invalidateConnections(envId);
      const conns = await powerPlatform.getConnections(envId);
      if (analysisGenRef.current !== gen) {
        return; // Ziel/Quelle/Solution wurde inzwischen gewechselt oder neu analysiert
      }
      const previousIds = new Set(connectionsRef.current.map(c => c.id));
      setConnections(conns);
      setConnectionsError(undefined);
      setConnectionSelection(prev => {
        const next = { ...prev };
        let added = false;
        connRefs.forEach(r => {
          const key = r.logicalName.toLowerCase();
          if (next[key] || r.targetConnectionId) {
            return;
          }
          const api = PowerPlatformService.apiNameFromConnectorId(r.connectorId).toLowerCase();
          const usable = conns.filter(c => c.apiName.toLowerCase() === api && PowerPlatformService.isUsable(c));
          const fresh = usable.filter(c => !previousIds.has(c.id));
          const pick = fresh.length > 0 ? fresh[0] : usable.length === 1 ? usable[0] : undefined;
          if (pick) {
            next[key] = pick.id;
            added = true;
          }
        });
        return added ? next : prev;
      });
    } catch (e) {
      if (analysisGenRef.current === gen) {
        setConnectionsError(errorMessage(e));
      }
    } finally {
      setConnRefreshing(false);
    }
  }, [target?.id, connRefs, powerPlatform]);

  // Nach "Verbindung anlegen": beim Zurückkehren in den Tab und alle 15 s erneut prüfen (max. 10 Minuten)
  React.useEffect(() => {
    if (!waitingForConnection || !target) {
      return;
    }
    const check = (): void => {
      if (document.visibilityState === 'visible') {
        refreshConnections().catch(() => undefined);
      }
    };
    window.addEventListener('focus', check);
    document.addEventListener('visibilitychange', check);
    const interval = window.setInterval(check, 15000);
    const stop = window.setTimeout(() => setWaitingForConnection(false), 10 * 60 * 1000);
    return () => {
      window.removeEventListener('focus', check);
      document.removeEventListener('visibilitychange', check);
      window.clearInterval(interval);
      window.clearTimeout(stop);
    };
  }, [waitingForConnection, target?.id, refreshConnections]);

  // Warten beenden, sobald jede Verbindungsreferenz eine Verbindung hat
  React.useEffect(() => {
    if (waitingForConnection && connRefs.length > 0 &&
      connRefs.every(r => !!connectionSelection[r.logicalName.toLowerCase()] || !!r.targetConnectionId)) {
      setWaitingForConnection(false);
    }
  }, [waitingForConnection, connRefs, connectionSelection]);

  // Rechte im Quell-Environment (einmal je Environment, gecacht)
  React.useEffect(() => {
    setSourceAccess(undefined);
    if (!source) {
      return;
    }
    let cancelled = false;
    setSourceAccessLoading(true);
    DataverseService.get(aadHttpClientFactory, source.instanceUrl).checkAccess(SOURCE_PRIVILEGES)
      .then(r => { if (!cancelled) { setSourceAccess(r); markAccess(source.id, r); } })
      .catch(e => { if (!cancelled) { setSourceAccess({ status: 'error', message: errorMessage(e), privileges: {} }); } })
      .then(() => { if (!cancelled) { setSourceAccessLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, accessReload]);

  // Rechte im Ziel-Environment
  React.useEffect(() => {
    setTargetAccess(undefined);
    if (!target) {
      return;
    }
    let cancelled = false;
    setTargetAccessLoading(true);
    DataverseService.get(aadHttpClientFactory, target.instanceUrl).checkAccess(TARGET_PRIVILEGES)
      .then(r => { if (!cancelled) { setTargetAccess(r); markAccess(target.id, r); } })
      .catch(e => { if (!cancelled) { setTargetAccess({ status: 'error', message: errorMessage(e), privileges: {} }); } })
      .then(() => { if (!cancelled) { setTargetAccessLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [target?.id, accessReload]);

  // Inhalt der Solution
  React.useEffect(() => {
    setContent(undefined);
    setContentError(undefined);
    if (!source || !solution) {
      return;
    }
    let cancelled = false;
    setContentLoading(true);
    DataverseService.get(aadHttpClientFactory, source.instanceUrl).getSolutionContent(solution.solutionid)
      .then(r => { if (!cancelled) { setContent(r); } })
      .catch(e => { if (!cancelled) { setContentError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setContentLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, solution?.solutionid, analysisReload]);

  // Vollständigkeit: fehlende Abhängigkeiten (Quelle) + benötigte Solutions im Ziel
  React.useEffect(() => {
    setDepReport(undefined);
    setDepError(undefined);
    if (!source || !solution) {
      return;
    }
    let cancelled = false;
    setDepLoading(true);
    analyzeDependencies(
      DataverseService.get(aadHttpClientFactory, source.instanceUrl),
      target ? DataverseService.get(aadHttpClientFactory, target.instanceUrl) : undefined,
      solution.uniquename)
      .then(r => { if (!cancelled) { setDepReport(r); } })
      .catch(e => { if (!cancelled) { setDepError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setDepLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, target?.id, solution?.solutionid, analysisReload]);

  // Optionen an Zielzustand anpassen
  React.useEffect(() => {
    setOptions(o => ({
      ...o,
      upgrade: o.upgrade && !!targetSolution && targetSolution.ismanaged && o.managed
    }));
  }, [targetSolution, options.managed]);

  // ------------------------------------------------------------ Prüfungen

  const effectiveVersion = bumpVersion && options.newVersion ? options.newVersion : solution?.version || '';
  const srcReqs = sourceRequirements(bumpVersion);
  const tgtReqs = targetRequirements({
    solutionExists: !!targetSolution,
    upgrade: options.upgrade,
    backup: options.backupTarget && !!targetSolution && !targetSolution.ismanaged,
    hasPlugins: !!content?.hasPlugins,
    hasSecurityRoles: !!content?.hasSecurityRoles,
    hasTables: !!content?.hasTables,
    activateBusinessRules: options.publishWorkflows && !!content?.hasBusinessRules,
    activateBusinessProcessFlows: options.publishWorkflows && !!content?.hasBusinessProcessFlows,
    activateRealtimeProcesses: options.publishWorkflows && !!content?.hasRealtimeProcesses
  });
  const sourceMissing = missingRequired(sourceAccess, srcReqs);
  const targetMissing = missingRequired(targetAccess, tgtReqs);
  const sourceBlocked = sourceAccess?.status === 'noAccess' || sourceMissing.length > 0;
  const targetBlocked = targetAccess?.status === 'noAccess' || targetMissing.length > 0;
  // Fail-closed: Ziel mit unbekanntem Typ (per URL hinzugefügt) wird wie Produktion behandelt
  const targetSkuUnknown = !!target && (target.sku === 'Unbekannt' || !target.sku);
  const isProd = !!target && (target.sku === 'Production' || targetSkuUnknown);
  const prodSuffix = targetSkuUnknown ? ' (Typ des Ziel-Environments unbekannt – wird wie Produktion behandelt)' : '';

  const issues: IIssue[] = React.useMemo(() => {
    const list: IIssue[] = [];
    if (!solution || !target) {
      return list;
    }
    if (isProd && !props.allowProductionTarget) {
      list.push({ level: 'error', text: `Import in Produktions-Environments ist in den Webpart-Einstellungen deaktiviert${prodSuffix}.` });
    }
    if (isProd && !options.managed && !props.allowUnmanagedToProduction) {
      list.push({ level: 'error', text: `Nicht verwaltete Solutions dürfen nicht in Produktion importiert werden${prodSuffix}. Bitte "Verwaltet" wählen.` });
    }
    if (bumpVersion && !isValidVersion(options.newVersion)) {
      list.push({ level: 'error', text: `"${options.newVersion}" ist keine gültige Versionsnummer (z. B. 1.0.0.1).` });
    }
    if (targetSolution) {
      if (targetSolution.ismanaged && !options.managed) {
        list.push({ level: 'error', text: `Im Ziel ist die Solution verwaltet installiert (${targetSolution.version}). Ein nicht verwalteter Import ist nicht möglich.` });
      }
      if (!targetSolution.ismanaged && options.managed) {
        list.push({ level: 'error', text: `Im Ziel existiert die Solution nicht verwaltet (${targetSolution.version}). Ein verwalteter Import ist erst nach dem Löschen der nicht verwalteten Solution möglich.` });
      }
      const cmp = compareVersions(effectiveVersion, targetSolution.version);
      if (targetSolution.ismanaged && options.managed && cmp < 0) {
        list.push({ level: 'error', text: `Die Version ${effectiveVersion} ist älter als die installierte Version ${targetSolution.version}. Ein Downgrade ist nicht möglich – Version erhöhen.` });
      } else if (targetSolution.ismanaged && options.managed && cmp === 0) {
        list.push({
          level: options.upgrade ? 'error' : 'warning',
          text: `Die Version ${effectiveVersion} ist bereits im Ziel installiert.${options.upgrade ? ' Ein Upgrade benötigt eine höhere Version.' : ' Tipp: Version vor dem Export erhöhen.'}`
        });
      } else {
        list.push({ level: 'info', text: `Im Ziel installiert: ${targetSolution.version} (${targetSolution.ismanaged ? 'verwaltet' : 'nicht verwaltet'}) → wird auf ${effectiveVersion} aktualisiert.` });
      }
    } else if (targetSolution === null) {
      list.push({ level: 'info', text: `Die Solution ist im Ziel noch nicht vorhanden – Neuinstallation von ${effectiveVersion}.` });
    }
    if (sourceBlocked) {
      list.push({ level: 'error', text: `Dir fehlen Rechte in der Quelle (${sourceAccess?.status === 'noAccess' ? 'kein Zugriff' : sourceMissing.map(m => m.label).join(', ')}). Details unter „Prüfung → Deine Rechte“.` });
    }
    if (targetBlocked) {
      list.push({ level: 'error', text: `Dir fehlen Rechte im Ziel (${targetAccess?.status === 'noAccess' ? 'kein Zugriff' : targetMissing.map(m => m.label).join(', ')}). Details unter „Prüfung → Deine Rechte“.` });
    }
    if (depReport && depReport.notInSolution.length > 0) {
      list.push({ level: 'warning', text: `${depReport.notInSolution.length} benötigte Komponente(n) sind nicht in der Solution enthalten. Siehe „Prüfung → Vollständigkeit“.` });
    }
    const missingSolutions = depReport ? depReport.requiredSolutions.filter(x => x.presentInTarget === false) : [];
    if (missingSolutions.length > 0) {
      list.push({ level: 'warning', text: `Im Ziel fehlen benötigte Solutions: ${missingSolutions.map(x => x.friendlyName).join(', ')}. Der Import wird voraussichtlich scheitern.` });
    }
    const olderSolutions = depReport ? depReport.requiredSolutions.filter(x => x.olderInTarget) : [];
    if (olderSolutions.length > 0) {
      list.push({ level: 'info', text: `Im Ziel sind benötigte Solutions in älterer Version installiert (${olderSolutions.map(x => x.friendlyName).join(', ')}). Das Ziel prüft beim Transfer, ob das reicht.` });
    }
    const missingVars = envVars.filter(v => !(envVarValues[v.schemaname.toLowerCase()] || v.targetValue || v.defaultValue));
    if (missingVars.length > 0) {
      list.push({ level: 'warning', text: `${missingVars.length} Umgebungsvariable(n) ohne Wert im Ziel: ${missingVars.map(v => v.displayname).join(', ')}` });
    }
    const unbound = connRefs.filter(r => !connectionSelection[r.logicalName.toLowerCase()] && !r.targetConnectionId);
    if (unbound.length > 0) {
      list.push({ level: 'warning', text: `${unbound.length} Verbindungsreferenz(en) ohne Verbindung – betroffene Flows bleiben nach dem Import aus. Siehe „Prüfung → Benötigte Verbindungen“.` });
    }
    return list;
  }, [solution, target, targetSolution, options, bumpVersion, envVars, envVarValues, connRefs, connectionSelection, effectiveVersion,
    sourceBlocked, targetBlocked, sourceAccess, targetAccess, depReport, content]);

  const hasErrors = issues.some(i => i.level === 'error');
  // Erst starten, wenn alle Prüfungen fertig sind (Rechte, Inhalt → Plug-ins/Rollen, Abhängigkeiten)
  const checksPending = sourceAccessLoading || targetAccessLoading || contentLoading || depLoading;
  const canTransfer = !!source && !!target && !!solution && !analyzing && !checksPending && !running && !hasErrors &&
    targetSolution !== undefined && !analysisError;
  const canExport = !!source && !!solution && !sourceAccessLoading && !running && !sourceBlocked &&
    !(bumpVersion && !isValidVersion(options.newVersion));

  // ------------------------------------------------------------ Ausführen

  const updateStep = (key: string, status: StepStatus, detail?: string, progress?: number): void => {
    setSteps(prev => prev.map(s => s.key === key ? { ...s, status, detail: detail !== undefined ? detail : (status === 'running' ? s.detail : undefined), progress } : s));
  };

  const addLog = (level: ILogLine['level'], text: string): void => {
    setLog(prev => [...prev, { time: new Date(), level, text }]);
  };

  const start = async (exportOnly: boolean): Promise<void> => {
    if (!source || !solution || (exportOnly ? !canExport : !canTransfer)) {
      return;
    }
    setConfirmOpen(undefined);
    setProdConfirmed(false);
    const plan: ITransferPlan = {
      source,
      target: exportOnly ? undefined : target,
      solution,
      targetSolution: targetSolution || undefined,
      options: {
        ...options,
        newVersion: bumpVersion ? options.newVersion.trim() : '',
        upgrade: exportOnly ? false : options.upgrade,
        backupTarget: exportOnly ? false : options.backupTarget
      },
      envVarValues: exportOnly ? [] : envVars
        .map(v => ({ schemaname: v.schemaname, value: envVarValues[v.schemaname.toLowerCase()] || '' }))
        .filter(v => v.value !== ''),
      connectionBindings: exportOnly ? [] : connRefs
        .map(r => ({
          logicalName: r.logicalName,
          displayName: r.displayName,
          connectorId: r.connectorId,
          connectionId: connectionSelection[r.logicalName.toLowerCase()] || ''
        }))
        .filter(c => c.connectionId !== ''),
      kind: kind || 'solution',
      object: isObjectMode && selectedObject && preparedObjectId === selectedObject.id ? selectedObject : undefined
    };
    if (plan.object) {
      // Das Paket wird vom Transfer selbst wieder entfernt
      tempPackageRef.current = undefined;
    }
    setSteps(buildSteps(plan));
    setLog([]);
    setResult(undefined);
    setExportFile(undefined);
    setBackupFile(undefined);
    setLastTarget(plan.target);
    setRunning(true);
    try {
      const r = await runTransfer(aadHttpClientFactory, plan, {
        onStep: updateStep,
        onLog: addLog,
        onFile: (kind, file) => kind === 'export' ? setExportFile(file) : setBackupFile(file)
      }, props.logListId ? { service: logService, listId: props.logListId } : undefined);
      setResult({ succeeded: r.succeeded, message: r.message, nextSteps: r.nextSteps });
      if (plan.object) {
        // Transfer-Paket existiert nicht mehr – für einen weiteren Transfer neu vorbereiten
        setSolution(undefined);
        setPreparedObjectId(undefined);
      }
      if (r.succeeded && plan.options.newVersion && !plan.object) {
        // Neue Version in der Liste übernehmen
        setSolution(s => s ? { ...s, version: plan.options.newVersion } : s);
        setSolutions(list => list.map(s => s.solutionid === solution.solutionid ? { ...s, version: plan.options.newVersion } : s));
        setBumpVersion(false);
      }
    } catch (e) {
      addLog('error', errorMessage(e));
      setResult({ succeeded: false, message: errorMessage(e) });
    } finally {
      setRunning(false);
      setHistoryToken(t => t + 1);
      if (!exportOnly) {
        setAnalysisReload(x => x + 1);
        recheckAccess();
      }
    }
  };

  // ------------------------------------------------------------ Render

  const unmanagedAllowed = !(isProd && !props.allowUnmanagedToProduction);

  return (
    <section className={styles.solutionTransfer}>
      <div className={styles.header}>
        <div className={styles.brand}>
          <span className={styles.brandMark} aria-hidden="true"><Icon iconName="Switch" /></span>
          <div>
            <h2 className={styles.title}>{props.title || 'Solution Transfer'}</h2>
            <p className={styles.subtitle}>Solutions, Flows, Apps und Agents zwischen Umgebungen übertragen</p>
          </div>
        </div>
        <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 8 }}>
          <ActionButton iconProps={{ iconName: 'Permissions' }} onClick={() => setRightsHelpOpen(true)}>
            Welche Rechte brauche ich?
          </ActionButton>
          {!envLoading && <Text variant="small" className={styles.muted}>{environments.length} Environments mit Dataverse</Text>}
          <TooltipHost content="Environment-Liste neu laden (wird sonst 30 Minuten zwischengespeichert)">
            <IconButton iconProps={{ iconName: 'Refresh' }} onClick={() => loadEnvironments(true)} disabled={envLoading || running} ariaLabel="Environments neu laden" />
          </TooltipHost>
        </Stack>
      </div>

      <div className={styles.tabs}>
        <Pivot
          headersOnly
          selectedKey={tab}
          getTabId={tabIdOf}
          onLinkClick={item => {
            const k = item?.props.itemKey;
            setTab(k === 'history' ? 'history' : k === 'diagnose' ? 'diagnose' : 'transfer');
          }}
          aria-label="Ansicht wählen"
        >
          <PivotItem headerText="Transfer" itemKey="transfer" itemIcon="Switch" headerButtonProps={{ 'aria-controls': panelId }} />
          <PivotItem headerText="Verlauf" itemKey="history" itemIcon="History" headerButtonProps={{ 'aria-controls': panelId }} />
          {props.diagnosticsMode && (
            <PivotItem headerText="Diagnose" itemKey="diagnose" itemIcon="TestBeaker" headerButtonProps={{ 'aria-controls': panelId }} />
          )}
        </Pivot>
      </div>

      <div className={styles.body} role="tabpanel" id={panelId} aria-labelledby={tabIdOf(tab)}>
        {tab === 'transfer' && (
        <div>
          {envError && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline>
              Environments konnten nicht geladen werden: {envError}
              <br />Prüfe, ob die API-Berechtigungen („PowerApps Service“ und „Dynamics CRM“) im SharePoint Admin Center genehmigt sind.
            </MessageBar>
          )}
          {envLoading ? <Spinner label="Environments werden geladen …" styles={{ root: { marginTop: 16 } }} /> : !kind ? (
            <StartPage onSelect={selectKind} />
          ) : (
            <>
              <div className={styles.kindBar}>
                <ActionButton iconProps={{ iconName: 'Back' }} disabled={running || preparing} onClick={() => selectKind(undefined)}>
                  Andere Auswahl
                </ActionButton>
                <span className={styles.kindChip}>{KIND_LABELS[kind].one} übertragen</span>
              </div>
              <Section n={1} title={kind === 'solution' ? 'Quelle' : `Quelle: ${KIND_LABELS[kind].one} wählen`}>
                <div className={styles.columns}>
                  <EnvironmentPicker
                    label="Quell-Environment"
                    environments={environments}
                    selectedId={source?.id}
                    noAccessIds={noAccessIds}
                    disabled={running}
                    onChange={env => {
                      if (isObjectMode && (!env || !source || env.id !== source.id)) {
                        discardPackage();
                        setSelectedObject(undefined);
                        setSolution(undefined);
                      }
                      setSource(env);
                      if (env && target && env.id === target.id) {
                        setTarget(undefined);
                      }
                    }}
                  />
                  <div />
                </div>
                <div className={styles.envHelp}>
                  <Link onClick={() => setAddEnvFor('source')} disabled={running} underline>Environment fehlt?</Link>
                </div>
                {source && isObjectMode && kind && (
                  <Stack tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 12 } }}>
                    <ObjectPicker
                      kind={kind}
                      service={DataverseService.get(aadHttpClientFactory, source.instanceUrl)}
                      environmentId={source.id}
                      selectedId={selectedObject?.id}
                      disabled={running || preparing}
                      onSelect={selectObject}
                    />
                    {selectedObject && preparedObjectId !== selectedObject.id && (
                      <div className={styles.prepareBox}>
                        <Text block>
                          <strong>{KIND_LABELS[kind].one} „{selectedObject.name}“</strong> wird für die Übertragung in ein
                          vorübergehendes <strong>Transfer-Paket</strong> gepackt – zusammen mit allem, was dazugehört
                          (z. B. Verbindungen, Umgebungsvariablen{kind === 'agent' ? ', Themen, Wissen und Aktionen' : ''}).
                          In der Quelle ändert sich dabei nichts; das Paket wird nach dem Transfer wieder entfernt.
                        </Text>
                        <PrimaryButton
                          text={preparing ? 'Wird vorbereitet …' : 'Weiter: vorbereiten und prüfen'}
                          iconProps={{ iconName: 'Forward' }}
                          disabled={preparing || running}
                          onClick={() => { prepare().catch(() => undefined); }}
                          styles={{ root: { marginTop: 10 } }}
                        />
                        {preparing && <Spinner size={SpinnerSize.small} label="Transfer-Paket wird vorbereitet …" labelPosition="right" styles={{ root: { marginTop: 8, justifyContent: 'flex-start' } }} />}
                        {prepareError && (
                          <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
                            Vorbereiten nicht möglich: {prepareError}
                          </MessageBar>
                        )}
                      </div>
                    )}
                    {selectedObject && preparedObjectId === selectedObject.id && (
                      <MessageBar messageBarType={MessageBarType.success} isMultiline>
                        Transfer-Paket für „{selectedObject.name}“ ist vorbereitet. Unter <strong>Prüfung</strong> siehst du, was alles mitkommt.
                      </MessageBar>
                    )}
                  </Stack>
                )}
                {source && kind === 'solution' && (
                  <div style={{ marginTop: 12 }}>
                    <SolutionPicker
                      solutions={solutions}
                      loading={solLoading}
                      error={solError}
                      selectedId={solution?.solutionid}
                      onSelect={s => { if (!running) { setSolution(s); } }}
                      onRefresh={() => { setSolReload(x => x + 1); setAnalysisReload(x => x + 1); recheckAccess(); }}
                    />
                  </div>
                )}
              </Section>

              <Section n={2} title="Ziel">
                <div className={styles.columns}>
                  <EnvironmentPicker
                    label="Ziel-Environment"
                    environments={environments}
                    selectedId={target?.id}
                    excludeId={source?.id}
                    noAccessIds={noAccessIds}
                    disabled={running}
                    onChange={setTarget}
                  />
                  <Stack tokens={{ childrenGap: 6 }} styles={{ root: { paddingTop: 28 } }}>
                    {target && solution && analyzing && <Spinner label="Ziel wird geprüft …" labelPosition="right" />}
                    {target && isProd && (
                      <MessageBar messageBarType={MessageBarType.severeWarning}>
                        {targetSkuUnknown
                          ? <>Typ des Ziel-Environments ist unbekannt – es wird wie ein <strong>Produktions</strong>-Environment behandelt.</>
                          : <>Ziel ist ein <strong>Produktions</strong>-Environment.</>}
                      </MessageBar>
                    )}
                  </Stack>
                </div>
                <div className={styles.envHelp}>
                  <Link onClick={() => setAddEnvFor('target')} disabled={running} underline>Environment fehlt?</Link>
                </div>
                {analysisError && (
                  <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
                    Analyse fehlgeschlagen: {analysisError}
                    <br />Du benötigst in beiden Environments die Rolle „System Customizer“ oder „System Administrator“.
                  </MessageBar>
                )}
                {!analyzing && issues.length > 0 && (
                  <Stack tokens={{ childrenGap: 4 }} styles={{ root: { marginTop: 8 } }}>
                    {issues.map((i, idx) => (
                      <MessageBar
                        key={idx}
                        messageBarType={i.level === 'error' ? MessageBarType.error : i.level === 'warning' ? MessageBarType.warning : MessageBarType.info}
                        isMultiline
                      >
                        {i.text}
                      </MessageBar>
                    ))}
                  </Stack>
                )}
              </Section>

              {solution && (
                <Section n={3} title="Prüfung">
                  <Stack tokens={{ childrenGap: 16 }}>
                    <MessageBar messageBarType={MessageBarType.info} isMultiline>
                      <strong>Übertragen wird nur, was in der Solution enthalten ist – als Kopie.</strong> In der Quelle bleibt alles
                      unverändert (außer der Versionsnummer, wenn du sie erhöhst). Nicht übertragen werden u. a. Daten (Datensätze), SharePoint-Listen, Verbindungen (nur die
                      Verweise darauf), Freigaben von Apps und Flows sowie alles, was nicht in der Solution liegt.{' '}
                      <Link onClick={() => setScopeDetails(v => !v)} underline
                        aria-expanded={scopeDetails} aria-controls={scopeDetails ? `${idBase}-scope` : undefined}>
                        {scopeDetails ? 'Weniger' : 'Mehr dazu'}
                      </Link>
                      {scopeDetails && (
                        <ul id={`${idBase}-scope`} className={styles.helpList}>
                          <li><strong>Kopieren statt Verschieben:</strong> Willst du verschieben, lösche die Teile in der Quelle erst, wenn im Ziel alles getestet ist – einzeln, denn das Löschen einer nicht verwalteten Solution entfernt nur den „Container“, Apps und Flows bleiben bestehen.</li>
                          <li><strong>Nicht verwaltet importieren</strong> überschreibt vorhandene Anpassungen im Ziel unwiderruflich. Danach werden im Ziel <strong>alle</strong> Anpassungen veröffentlicht – auch noch unveröffentlichte Änderungen anderer Personen.</li>
                          <li><strong>Im Ziel gehören dir</strong> danach alle importierten Teile. Apps und Flows dort neu freigeben und prüfen, ob die Flows eingeschaltet sind.</li>
                          <li><strong>Umgebungsvariablen:</strong> Aktuelle Werte reisen mit, wenn sie in der Solution sind – Werte für das Ziel legst du unten fest.</li>
                          <li><strong>Nicht enthalten:</strong> Flow-Verläufe, ältere App-Versionen, Flows unter „Meine Flows“, Power-BI-Berichte, Dataflow-Daten, Custom Connectors außerhalb der Solution.</li>
                        </ul>
                      )}
                    </MessageBar>

                    <div>
                      <h4 className={styles.subsectionTitle}>Inhalt der Solution</h4>
                      <ContentSummary loading={contentLoading} error={contentError} content={content} />
                    </div>

                    <div className={styles.subsection}>
                      <h4 className={styles.subsectionTitle}>Vollständigkeit</h4>
                      <DependencyReportView loading={depLoading} error={depError} report={depReport} targetName={target?.displayName} />
                    </div>

                    <div className={styles.subsection}>
                      <Stack horizontal wrap verticalAlign="baseline" tokens={{ childrenGap: 12 }}>
                        <h4 className={styles.subsectionTitle}>Deine Rechte</h4>
                        <Link onClick={() => setRightsHelpOpen(true)} underline>Welche Rechte brauche ich?</Link>
                        <Link onClick={recheckAccess} disabled={running || sourceAccessLoading || targetAccessLoading} underline>Rechte erneut prüfen</Link>
                      </Stack>
                      <div className={styles.columns}>
                        <AccessCheckView
                          title="Quelle"
                          environmentName={source?.displayName}
                          loading={sourceAccessLoading}
                          check={sourceAccess}
                          requirements={srcReqs}
                          helpUrl={props.helpUrl}
                          onShowHelp={() => setRightsHelpOpen(true)}
                          onRecheck={running ? undefined : recheckAccess}
                        />
                        <AccessCheckView
                          title="Ziel"
                          environmentName={target?.displayName}
                          loading={targetAccessLoading}
                          check={targetAccess}
                          requirements={tgtReqs}
                          helpUrl={props.helpUrl}
                          onShowHelp={() => setRightsHelpOpen(true)}
                          onRecheck={running ? undefined : recheckAccess}
                        />
                      </div>
                    </div>

                    <div className={styles.subsection}>
                      <h4 className={styles.subsectionTitle}>Benötigte Verbindungen</h4>
                      <ConnectionsCheck
                        loading={analyzing}
                        connRefs={connRefs}
                        targetEnvironmentId={target?.id}
                        targetName={target?.displayName}
                        connections={connections}
                        connectionSelection={connectionSelection}
                        connectionsError={connectionsError}
                        waitingForConnection={waitingForConnection}
                        refreshing={connRefreshing}
                        disabled={running}
                        onCreateClicked={() => setWaitingForConnection(true)}
                        onRefresh={() => { refreshConnections().catch(() => undefined); }}
                      />
                    </div>
                  </Stack>
                </Section>
              )}

              <Section n={4} title="Optionen">
                <div className={styles.columns}>
                  <Stack tokens={{ childrenGap: 10 }}>
                    <ChoiceGroup
                      label={isObjectMode ? 'Im Ziel anlegen als' : 'Exportieren als'}
                      selectedKey={options.managed ? 'managed' : 'unmanaged'}
                      disabled={running}
                      options={isObjectMode ? [
                        { key: 'unmanaged', text: 'Bearbeitbare Kopie (nicht verwaltet) – empfohlen', disabled: !unmanagedAllowed },
                        { key: 'managed', text: 'Fertige, schreibgeschützte Version (verwaltet) – für Produktion' }
                      ] : [
                        { key: 'managed', text: 'Verwaltet (managed) – empfohlen für Test/Produktion' },
                        { key: 'unmanaged', text: 'Nicht verwaltet (unmanaged) – für Entwicklung', disabled: !unmanagedAllowed }
                      ]}
                      onChange={(_, o) => setOptions({ ...options, managed: o?.key === 'managed' })}
                    />
                    {!isObjectMode && (<>
                    <Checkbox
                      label="Version in der Quelle vor dem Export erhöhen"
                      checked={bumpVersion}
                      disabled={running || !solution}
                      onChange={(_, c) => setBumpVersion(!!c)}
                    />
                    {bumpVersion && (
                      <TextField
                        label="Neue Version"
                        value={options.newVersion}
                        disabled={running}
                        onChange={(_, v) => setOptions({ ...options, newVersion: v || '' })}
                        description={solution ? `Aktuell: ${solution.version}` : undefined}
                        styles={{ root: { maxWidth: 200 } }}
                      />
                    )}
                    <Checkbox
                      label="Alle Anpassungen in der Quelle vor dem Export veröffentlichen"
                      checked={options.publishBeforeExport}
                      disabled={running}
                      onChange={(_, c) => setOptions({ ...options, publishBeforeExport: !!c })}
                    />
                    </>)}
                  </Stack>
                  <Stack tokens={{ childrenGap: 10 }}>
                    <Text styles={{ root: { fontWeight: 600 } }}>Import</Text>
                    <Checkbox
                      label="Flows und Plug-in-Schritte nach dem Import aktivieren"
                      checked={options.publishWorkflows}
                      disabled={running}
                      onChange={(_, c) => setOptions({ ...options, publishWorkflows: !!c })}
                    />
                    <Checkbox
                      label="Nicht verwaltete Anpassungen im Ziel überschreiben"
                      checked={options.overwriteUnmanaged}
                      disabled={running}
                      onChange={(_, c) => setOptions({ ...options, overwriteUnmanaged: !!c })}
                    />
                    <Checkbox
                      label="Als Upgrade importieren (im Ziel entfernte Komponenten werden gelöscht)"
                      checked={options.upgrade}
                      disabled={running || !targetSolution || !targetSolution.ismanaged || !options.managed}
                      onChange={(_, c) => setOptions({ ...options, upgrade: !!c })}
                    />
                    <Checkbox
                      label="Backup der Ziel-Solution vor dem Import erstellen"
                      checked={options.backupTarget && !!targetSolution && !targetSolution.ismanaged}
                      disabled={running || !targetSolution || targetSolution.ismanaged}
                      onChange={(_, c) => setOptions({ ...options, backupTarget: !!c })}
                    />
                    {targetSolution && targetSolution.ismanaged && (
                      <Text variant="small" className={styles.muted}>
                        Verwaltete Solutions können nicht exportiert werden – ein Backup ist nur bei nicht verwalteten Ziel-Solutions möglich.
                        Bewahre die heruntergeladene Datei jedes Transfers als Versionsstand auf.
                      </Text>
                    )}
                  </Stack>
                </div>
              </Section>

              {solution && (
                <Section n={5} title="Werte für das Ziel: Umgebungsvariablen & Verbindungen">
                  {!target ? (
                    <Text className={styles.muted}>Wähle ein Ziel-Environment, um die Werte festzulegen.</Text>
                  ) : (
                    <ParametersSection
                      loading={analyzing}
                      error={analysisError ? 'Analyse fehlgeschlagen.' : undefined}
                      connectionsError={connectionsError}
                      targetEnvironmentId={target.id}
                      envVars={envVars}
                      connRefs={connRefs}
                      connections={connections}
                      envVarValues={envVarValues}
                      connectionSelection={connectionSelection}
                      disabled={running}
                      onEnvVarChange={(k, v) => setEnvVarValues(prev => ({ ...prev, [k]: v }))}
                      onConnectionChange={(k, v) => setConnectionSelection(prev => ({ ...prev, [k]: v }))}
                      onReloadConnections={() => { refreshConnections().catch(() => undefined); }}
                      onCreateClicked={() => setWaitingForConnection(true)}
                    />
                  )}
                </Section>
              )}

              <Section n={6} title="Ausführen">
                <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
                  <PrimaryButton
                    iconProps={{ iconName: 'Switch' }}
                    text="Transfer starten"
                    disabled={!canTransfer}
                    onClick={() => setConfirmOpen('transfer')}
                  />
                  <DefaultButton
                    iconProps={{ iconName: 'Download' }}
                    text="Nur exportieren"
                    disabled={!canExport}
                    onClick={() => setConfirmOpen('export')}
                  />
                  {target && (
                    <Link href={PowerPlatformService.makerSolutionsUrl(target.id)} target="_blank" rel="noreferrer" underline styles={{ root: { alignSelf: 'center' } }}>
                      Solutions im Ziel öffnen
                    </Link>
                  )}
                </Stack>
                {steps.length > 0 && (
                  <div style={{ marginTop: 16 }}>
                    <ProgressSection
                      steps={steps}
                      log={log}
                      running={running}
                      result={result}
                      exportFile={exportFile}
                      backupFile={backupFile}
                      targetSolutionsUrl={lastTarget ? PowerPlatformService.makerSolutionsUrl(lastTarget.id) : undefined}
                      nextSteps={result?.nextSteps}
                    />
                  </div>
                )}
              </Section>
            </>
          )}
        </div>
        )}
        {tab === 'diagnose' && props.diagnosticsMode && (
          <DiagnosticsView environments={environments} factory={aadHttpClientFactory} powerPlatform={powerPlatform} />
        )}
        {tab === 'history' && (
          <HistoryView logService={logService} listId={props.logListId} refreshToken={historyToken} />
        )}
      </div>

      <Dialog
        hidden={!confirmOpen}
        onDismiss={() => { setConfirmOpen(undefined); setProdConfirmed(false); }}
        dialogContentProps={{
          type: DialogType.normal,
          title: confirmOpen === 'export' ? `${kind ? KIND_LABELS[kind].one : 'Solution'} exportieren?` : 'Transfer starten?'
        }}
        minWidth={460}
      >
        {solution && source && (
          <Stack tokens={{ childrenGap: 6 }}>
            {isObjectMode && selectedObject && kind
              ? <Text><strong>{KIND_LABELS[kind].one}:</strong> {selectedObject.name} <span className={styles.muted}>(mit allen benötigten Teilen)</span></Text>
              : <Text><strong>Solution:</strong> {solution.friendlyname} ({solution.uniquename}) {effectiveVersion}</Text>}
            <Text><strong>Quelle:</strong> {source.displayName} ({skuLabel(source.sku)})</Text>
            {confirmOpen === 'transfer' && target && (
              <>
                <Text><strong>Ziel:</strong> {target.displayName} ({skuLabel(target.sku)})</Text>
                <Text><strong>Typ:</strong> {options.managed ? 'verwaltet' : 'nicht verwaltet'}{options.upgrade ? ', Upgrade' : ''}</Text>
                {!options.managed && (
                  <Text variant="small" className={styles.muted}>
                    Nach dem Import werden im Ziel alle offenen Anpassungen veröffentlicht – auch die anderer Personen.
                  </Text>
                )}
                {checksPending && <Text variant="small" className={styles.muted}>Prüfungen laufen noch …</Text>}
                {issues.filter(i => i.level !== 'info').map((i, idx) => (
                  <MessageBar key={idx} messageBarType={i.level === 'error' ? MessageBarType.error : MessageBarType.warning} isMultiline>{i.text}</MessageBar>
                ))}
                {isProd && (
                  <Checkbox
                    label={targetSkuUnknown
                      ? `Ich bestätige den Import in "${target.displayName}" (Typ unbekannt – möglicherweise Produktion).`
                      : `Ich bestätige den Import in das Produktions-Environment "${target.displayName}".`}
                    checked={prodConfirmed}
                    onChange={(_, c) => setProdConfirmed(!!c)}
                  />
                )}
              </>
            )}
            {confirmOpen === 'export' && (
              <Text variant="small" className={styles.muted}>Die Solution wird exportiert und steht danach zum Download bereit.</Text>
            )}
          </Stack>
        )}
        <DialogFooter>
          <PrimaryButton
            text={confirmOpen === 'export' ? 'Exportieren' : 'Starten'}
            disabled={confirmOpen === 'export' ? !canExport : (!canTransfer || (isProd && !prodConfirmed))}
            onClick={() => { start(confirmOpen === 'export').catch(() => undefined); }}
          />
          <DefaultButton text="Abbrechen" onClick={() => { setConfirmOpen(undefined); setProdConfirmed(false); }} />
        </DialogFooter>
      </Dialog>

      <RightsHelpPanel isOpen={rightsHelpOpen} helpUrl={props.helpUrl} onDismiss={() => setRightsHelpOpen(false)} />
      <AddEnvironmentDialog
        hidden={!addEnvFor}
        factory={aadHttpClientFactory}
        onDismiss={() => setAddEnvFor(undefined)}
        onAdded={env => {
          powerPlatform.addManualEnvironment(env);
          setEnvironments(list => list.some(e => e.id.toLowerCase() === env.id.toLowerCase())
            ? list
            : [...list, env].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')));
          const existing = environments.find(e => e.id.toLowerCase() === env.id.toLowerCase()) || env;
          if (addEnvFor === 'source') {
            setSource(existing);
            if (target && target.id === existing.id) {
              setTarget(undefined);
            }
          } else if (addEnvFor === 'target' && (!source || source.id !== existing.id)) {
            setTarget(existing);
          }
          setAddEnvFor(undefined);
        }}
      />
    </section>
  );
};

/** Wurzel mit ÖBB-Theme – gilt nur für dieses Webpart (auch für Dialoge/Callouts), nicht für die Seite. */
const SolutionTransfer: React.FC<ISolutionTransferProps> = (props) => (
  <ThemeProvider theme={oebbTheme} applyTo="none" className={styles.root}>
    <SolutionTransferApp {...props} />
  </ThemeProvider>
);

export default SolutionTransfer;
