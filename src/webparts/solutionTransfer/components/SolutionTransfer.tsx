import * as React from 'react';
import {
  Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Icon, Link, MessageBar, MessageBarType, Pivot,
  PivotItem, PrimaryButton, Spinner, SpinnerSize, Stack, Text, TextField
} from '@fluentui/react';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import { resolveDesignSafe } from '../design/designSettings';
import { rgba } from '../design/color';
import { backgroundStyle, isCustomImage, motifOf, presetValue } from '../design/backgrounds';
import { DesignContext, DesignStyle, scopeClassFor, useDesign, useLayerProps } from '../design/DesignScope';
import styles from './SolutionTransfer.module.scss';
import type { ISolutionTransferProps } from './ISolutionTransferProps';
import {
  IAccessCheck, IConnection, IConnectionReference, IDependencyReport, IEnvironment, IEnvironmentVariable, ILogLine, INextStep, ISolution,
  ISolutionContent, ISolutionFile, ITransferObject, ITransferOptions, ITransferStep, StepStatus, TransferKind
} from '../models/types';
import {
  ACCESS_PRIVILEGES, analyzeDependencies, friendlyErrorHint, missingRequired, sourceRequirements, targetRequirements
} from '../services/PreflightService';
import { isApiError } from '../services/http';
import { RightsHelpPanel } from './RightsHelpPanel';
import { AddEnvironmentDialog } from './AddEnvironmentDialog';
import { AccessCheckView, ContentSummary, DependencyReportView } from './PreflightViews';
import { isDefaultEnvironment } from '../services/environments';
import { attachSourceOwners, isOwnConnection, ownerMismatches, preferredConnection, refreshedConnection, runAccount } from '../services/connectionOwner';
import { readNoAccess, writeNoAccess } from './noAccessStore';
import { filterEnvironmentsByRole } from '../services/EnvironmentRoleFilter';
import { environmentHint, IEnvFilterInfo } from './environmentHint';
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
import { AppHeader } from './AppHeader';
import { IStation, JourneyBar, StationStatus } from './JourneyBar';
import { CheckOverview, CheckState, ICheckTile } from './CheckOverview';
import { OptionCards } from './OptionCards';
import { ImportOptions } from './ImportOptions';
import { MoveConfirm, MovePlanView, useMovePlan } from './MovePlanView';
import { UpgradeLossView, useUpgradeLoss } from './UpgradeCheck';
import { ICleanupReport } from '../services/movePlan';
import { jumpTo } from './jump';
import { Section, SectionStatus } from './Section';

interface IIssue {
  level: 'error' | 'warning' | 'info';
  text: string;
  /** Betroffener Abschnitt (für Status von Station/Abschnitt "Optionen") */
  section?: 'optionen';
  /** Abschnitt, in dem das Thema gelöst wird (Sprung-Link) */
  targetId?: string;
}

/** Passende Übersicht im Ziel je Typ (Flows, Apps, Agents oder Lösungen). */
function targetListUrl(kind: TransferKind | undefined, envId: string): string {
  const env = encodeURIComponent(envId);
  switch (kind) {
    case 'flow': return `https://make.powerautomate.com/environments/${env}/flows`;
    case 'app': return `https://make.powerapps.com/environments/${env}/apps`;
    case 'agent': return `https://copilotstudio.microsoft.com/environments/${env}/bots`;
    default: return PowerPlatformService.makerSolutionsUrl(envId);
  }
}

const KIND_ICONS: Record<TransferKind, string> = { solution: 'Package', flow: 'Flow', app: 'AppIconDefault', agent: 'Robot' };

const SolutionTransferApp: React.FC<ISolutionTransferProps> = (props) => {
  const { powerPlatform, aadHttpClientFactory, logService } = props;
  const layerProps = useLayerProps();
  const designCtx = useDesign();

  // Environments
  const [environments, setEnvironments] = React.useState<IEnvironment[]>([]);
  // Rollenfilter: alle Kandidaten (BAP), Ergebnis-Infos und Fortschritt der ersten Prüfung
  const [uncheckedEnvs, setUncheckedEnvs] = React.useState<IEnvironment[]>([]);
  const [envFilterInfo, setEnvFilterInfo] = React.useState<IEnvFilterInfo>({ candidates: 0, unknown: 0, unchecked: 0, discoveryFailed: false });
  const [envProgress, setEnvProgress] = React.useState<{ done: number; total: number }>();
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
  // Flow: Verbindungen, die direkt im Flow stecken (ohne Verbindungsreferenz) – werden im Ziel nicht automatisch gesetzt
  const [embeddedConnectors, setEmbeddedConnectors] = React.useState<string[]>([]);
  const [flowConnError, setFlowConnError] = React.useState(false);
  const [connRefreshing, setConnRefreshing] = React.useState(false);

  // Optionen
  const [options, setOptions] = React.useState<ITransferOptions>({
    managed: props.defaultManaged,
    overwriteUnmanaged: false,
    publishWorkflows: true,
    upgrade: false,
    backupTarget: true,
    publishSolution: true,
    deleteSourceAfter: false,
    newVersion: ''
  });
  const [bumpVersion, setBumpVersion] = React.useState(false);

  // Ausführung
  const [confirmOpen, setConfirmOpen] = React.useState<'transfer' | 'export' | undefined>();
  const [prodConfirmed, setProdConfirmed] = React.useState(false);
  const [running, setRunning] = React.useState(false);
  const [steps, setSteps] = React.useState<ITransferStep[]>([]);
  const [log, setLog] = React.useState<ILogLine[]>([]);
  const [result, setResult] = React.useState<{ succeeded: boolean; message: string; nextSteps?: INextStep[]; warning?: boolean; exportOnly?: boolean;
    cleanup?: ICleanupReport }>();
  // Zu welcher Auswahl gehört das Ergebnis? Ändert sich Quelle/Ziel/Inhalt danach, gilt es als veraltet
  const [resultKey, setResultKey] = React.useState<string>();
  const [prepareCount, setPrepareCount] = React.useState(0);
  const [exportFile, setExportFile] = React.useState<ISolutionFile>();
  const [backupFile, setBackupFile] = React.useState<ISolutionFile>();
  const [sourceBackupFile, setSourceBackupFile] = React.useState<ISolutionFile>();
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
  // Generation der Vorbereitung – veraltete Ergebnisse (Quelle/Objekt gewechselt) werden verworfen
  const prepareGenRef = React.useRef(0);
  // Zuletzt übertragenes Objekt (für die Anzeige "übertragen – noch einmal?")
  const [transferredObjectId, setTransferredObjectId] = React.useState<string>();
  // Solution, die nach dem Transfer in der Quelle gelöscht wurde (kein zweiter Transfer/Export mehr möglich)
  const [deletedSolutionId, setDeletedSolutionId] = React.useState<string>();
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
  // Fehlende Teile hinzufügen (Vollständigkeit) bzw. bewusst trotzdem übertragen
  const [addingMissing, setAddingMissing] = React.useState<{ done: number; total: number }>();
  const [addMissingResult, setAddMissingResult] = React.useState<{ added: number; failed: { label: string; error: string }[] }>();
  const [acceptMissing, setAcceptMissing] = React.useState(false);
  const [rightsHelpOpen, setRightsHelpOpen] = React.useState(false);
  const [addEnvFor, setAddEnvFor] = React.useState<'source' | 'target'>();
  const [scopeDetails, setScopeDetails] = React.useState(false);
  const [accessReload, setAccessReload] = React.useState(0);
  // Environments mit Ergebnis "kein Zugriff" (für diese Browser-Sitzung gemerkt)
  const [noAccessIds, setNoAccessIds] = React.useState<Set<string>>(() => readNoAccess(props.userLogin));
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
      writeNoAccess(props.userLogin, next);
      return next;
    });
  }, [props.userLogin]);
  const idBase = React.useId();
  const tabIdOf = (key: string): string => `${idBase}-tab-${key}`;
  const panelId = `${idBase}-panel`;

  // ------------------------------------------------------------ Laden

  // Generation des Ladevorgangs – ältere (z. B. Hintergrund-Erneuerung) dürfen neuere nicht überschreiben
  const envGenRef = React.useRef(0);
  const loadEnvironments = React.useCallback((force: boolean) => {
    const gen = ++envGenRef.current;
    setEnvLoading(true);
    setEnvError(undefined);
    setEnvProgress(undefined);
    if (force) {
      // Ausdrücklich neu laden: Merker „kein Zugriff“ zurücksetzen und Rechte neu prüfen (Rollen können sich geändert haben)
      writeNoAccess(props.userLogin, new Set<string>());
      setNoAccessIds(new Set<string>());
      DataverseService.clearAllAccessCaches();
      setAccessReload(x => x + 1);
    }
    // Nur Umgebungen zeigen, in denen die Person System Administrator oder System Customizer ist
    const applyRoleFilter = (candidates: IEnvironment[], mode: { force: boolean; recheckStale: boolean; showProgress: boolean }): Promise<number> =>
      filterEnvironmentsByRole(aadHttpClientFactory, powerPlatform, props.userLogin, candidates, {
        force: mode.force,
        recheckStale: mode.recheckStale,
        isManual: id => powerPlatform.isManual(id),
        onProgress: mode.showProgress ? (done, total) => { if (gen === envGenRef.current) { setEnvProgress({ done, total }); } } : undefined
      }).then(f => {
        if (gen === envGenRef.current) {
          setUncheckedEnvs(f.unchecked);
          // Inzwischen über „Umgebung fehlt?“ hinzugefügte Umgebungen nicht verlieren
          setEnvironments(prev => {
            const keep = prev.filter(e => powerPlatform.isManual(e.id) && !f.environments.some(x => x.id.toLowerCase() === e.id.toLowerCase()));
            return keep.length ? [...f.environments, ...keep].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')) : f.environments;
          });
          setEnvFilterInfo({ candidates: f.candidates, unknown: f.unknown, unchecked: f.unchecked.length, discoveryFailed: f.discoveryFailed });
        }
        return f.staleCount;
      });
    powerPlatform.getEnvironments(force)
      .then(r => applyRoleFilter(r.environments, { force, recheckStale: false, showProgress: true }).then(staleCount => {
        if (gen !== envGenRef.current) {
          return;
        }
        // Liste bzw. gemerkte Rollen älter als 4 h bzw. 24 h: sofort gezeigt, still im Hintergrund erneuern
        if (r.stale) {
          powerPlatform.getEnvironments(true)
            .then(fresh => gen === envGenRef.current ? applyRoleFilter(fresh.environments, { force: false, recheckStale: staleCount > 0, showProgress: false }) : 0)
            .catch(() => undefined);
        } else if (staleCount > 0) {
          applyRoleFilter(r.environments, { force: false, recheckStale: true, showProgress: false }).catch(() => undefined);
        }
      }))
      .catch(e => { if (gen === envGenRef.current) { setEnvError(errorMessage(e)); } })
      .then(() => { if (gen === envGenRef.current) { setEnvLoading(false); setEnvProgress(undefined); } }, () => undefined);
  }, [powerPlatform, props.userLogin, aadHttpClientFactory]);

  React.useEffect(() => loadEnvironments(false), [loadEnvironments]);

  // Rechte erneut prüfen (z. B. nachdem der Admin eine Rolle vergeben hat): Cache leeren, Prüfung neu auslösen
  const recheckAccess = (): void => {
    [source, target].forEach(e => { if (e) { DataverseService.get(aadHttpClientFactory, e.instanceUrl).clearAccessCache(); } });
    setAccessReload(x => x + 1);
  };

  // In der Standardumgebung nur eigene Solutions bzw. Flows, Apps und Agents (Webpart-Einstellung, Standard: an)
  const ownOnly = props.ownOnlyInDefault !== false && isDefaultEnvironment(source);
  // Aus der Standardumgebung nur als bearbeitbare Kopie (nicht verwaltet) – „Verwaltet“ entfällt dort
  const fromDefault = isDefaultEnvironment(source);
  const currentUser = React.useMemo(() => ({ displayName: props.userDisplayName, login: props.userLogin }), [props.userDisplayName, props.userLogin]);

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
    const svcSol = DataverseService.get(aadHttpClientFactory, source.instanceUrl);
    // Standardumgebung: nur Solutions, die die Person selbst angelegt hat (Einstellung, Standard: an)
    (ownOnly ? svcSol.getMySolutions(true, props.hiddenSolutions || []) : svcSol.getSolutions(true, props.hiddenSolutions || []))
      .then(r => {
        if (!cancelled) {
          setSolutions(r);
          setSolution(prev => prev ? r.filter(x => x.solutionid === prev.solutionid)[0] : prev);
        }
      })
      .catch(e => { if (!cancelled) { setSolError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setSolLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [source?.id, solReload, kind, (props.hiddenSolutions || []).join('|'), ownOnly]);

  // ------------------------------------------------------------ Einzelobjekte (Flow, App, Agent)

  /** Vorbereitetes Transfer-Paket verwerfen (in der Quelle löschen – Komponenten bleiben unverändert). */
  const discardPackage = React.useCallback((): void => {
    prepareGenRef.current++;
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
    prepareGenRef.current++;
    const temp = tempPackageRef.current;
    if (temp) {
      removeTransferPackage(DataverseService.get(aadHttpClientFactory, temp.instanceUrl), temp.solutionId).catch(() => undefined);
    }
  }, []);

  // Seite verlassen, während ein Paket vorbereitet ist oder ein Transfer läuft → Rückfrage des Browsers
  React.useEffect(() => {
    if (!running && !preparing && !preparedObjectId) {
      return undefined;
    }
    const onBeforeUnload = (e: BeforeUnloadEvent): void => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [running, preparing, preparedObjectId]);

  const selectKind = (k: TransferKind | undefined): void => {
    discardPackage();
    setSelectedObject(undefined);
    setSolution(undefined);
    setSteps([]);
    setResult(undefined);
    setKind(k);
    setTransferredObjectId(undefined);
    setOptions(o => ({ ...o, managed: k === 'solution' || k === undefined ? props.defaultManaged : false, upgrade: false, deleteSourceAfter: false }));
    setBumpVersion(false);
  };

  /** Quelle wechseln (auch über "Umgebung fehlt?"): im Objektmodus Auswahl und Paket verwerfen */
  const changeSource = (env: IEnvironment | undefined): void => {
    if (addingMissing) {
      return; // während „Fehlende Teile hinzufügen“ nicht wechseln
    }
    if (isObjectMode && (!env || !source || env.id !== source.id)) {
      discardPackage();
      setSelectedObject(undefined);
      setSolution(undefined);
      setTransferredObjectId(undefined);
    }
    setSource(env);
    if (env && target && env.id === target.id) {
      setTarget(undefined);
    }
  };

  const selectObject = (o: ITransferObject | undefined): void => {
    if (running || preparing || addingMissing || (o && selectedObject && o.id === selectedObject.id)) {
      return;
    }
    discardPackage();
    setSolution(undefined);
    setTransferredObjectId(undefined);
    setSelectedObject(o);
  };

  /** Objekt in ein vorübergehendes Transfer-Paket packen → danach laufen alle Prüfungen wie bei einer Solution. */
  const prepare = async (): Promise<void> => {
    if (!source || !selectedObject) {
      return;
    }
    const obj = selectedObject;
    const src = source;
    const gen = ++prepareGenRef.current;
    setPreparing(true);
    setPrepareError(undefined);
    try {
      const svc = DataverseService.get(aadHttpClientFactory, src.instanceUrl);
      const pkg = await prepareTransferPackage(svc, obj);
      if (prepareGenRef.current !== gen) {
        // Inzwischen Quelle/Objekt gewechselt oder Seite verlassen → Paket gleich wieder entfernen
        removeTransferPackage(svc, pkg.solutionid).catch(() => undefined);
        return;
      }
      tempPackageRef.current = { instanceUrl: src.instanceUrl, solutionId: pkg.solutionid };
      setPrepareCount(c => c + 1);
      setPreparedObjectId(obj.id);
      setTransferredObjectId(undefined);
      setSolution(pkg);
    } catch (e) {
      if (prepareGenRef.current === gen) {
        const hint = friendlyErrorHint(isApiError(e) ? e.code : undefined, errorMessage(e));
        setPrepareError(`${errorMessage(e)}${hint ? ` – ${hint}` : ''}`);
      }
    } finally {
      setPreparing(false);
    }
  };

  // Neue Version vorschlagen
  React.useEffect(() => {
    setOptions(o => ({ ...o, newVersion: solution ? incrementVersion(solution.version) : '', deleteSourceAfter: false }));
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
    const subject = isObjectMode ? (selectedObject ? selectedObject.id : '') : (solution ? solution.solutionid : '');
    const key = `${source?.id}|${target?.id}|${subject}`;
    const sameKey = analysisKeyRef.current === key;
    if (solution) {
      analysisKeyRef.current = key;
    }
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
      // Konto hinter den Verbindungen in der Quelle (für „anderes Konto als in der Quelle“) – Fehler sind hier kein Abbruchgrund
      const bound = refs.filter(r => !!r.sourceConnectionId)
        .map(r => ({ id: r.sourceConnectionId as string, apiName: PowerPlatformService.apiNameFromConnectorId(r.connectorId) }));
      const [tSol, tVars, tBindings, conns, srcConns] = await Promise.all([
        tgt.getSolutionByUniqueName(solution.uniquename),
        vars.length > 0 ? tgt.getEnvironmentVariableValues(vars.map(v => v.schemaname)) : Promise.resolve(new Map<string, IEnvironmentVariable>()),
        refs.length > 0 ? tgt.getConnectionReferenceBindings(refs.map(r => r.logicalName)) : Promise.resolve(new Map<string, string>()),
        refs.length > 0
          ? powerPlatform.getConnections(target.id).catch(e => { if (!cancelled) { setConnectionsError(errorMessage(e)); } return [] as IConnection[]; })
          : Promise.resolve([] as IConnection[]),
        bound.length > 0 ? powerPlatform.resolveConnections(source.id, bound).catch(() => undefined) : Promise.resolve(undefined)
      ]);
      if (cancelled) {
        return;
      }
      const mergedVars = vars.map(v => {
        const t = tVars.get(v.schemaname.toLowerCase());
        return { ...v, targetValue: t ? t.sourceValue : undefined };
      });
      const mergedRefs = (srcConns ? attachSourceOwners(refs, srcConns) : refs)
        .map(r => ({ ...r, targetConnectionId: tBindings.get(r.logicalName.toLowerCase()) }));

      // Vorbelegung: bestehender Zielwert, sonst aktueller Quellwert
      const values: Record<string, string> = {};
      mergedVars.forEach(v => {
        const k = v.schemaname.toLowerCase();
        values[k] = keepValues[k] !== undefined ? keepValues[k] : (v.targetValue ?? v.sourceValue ?? '');
      });
      // Vorbelegung Verbindungen: bestehende Zuordnung, sonst eindeutige Verbindung (bevorzugt mit dem Konto der Quelle)
      const selection: Record<string, string> = {};
      mergedRefs.forEach(r => {
        const apiName = PowerPlatformService.apiNameFromConnectorId(r.connectorId).toLowerCase();
        const matching = conns.filter(c => c.apiName.toLowerCase() === apiName && PowerPlatformService.isUsable(c));
        const kept = keepSelection[r.logicalName.toLowerCase()];
        if (kept === '') {
          selection[r.logicalName.toLowerCase()] = ''; // bewusst „nicht zuordnen“ bleibt
        } else if (kept && matching.some(c => c.id === kept)) {
          selection[r.logicalName.toLowerCase()] = kept;
        } else if (r.targetConnectionId && matching.some(c => c.id === r.targetConnectionId)) {
          selection[r.logicalName.toLowerCase()] = r.targetConnectionId;
        } else if (!r.targetConnectionId && preferredConnection(matching, r.sourceOwner)) {
          selection[r.logicalName.toLowerCase()] = (preferredConnection(matching, r.sourceOwner) as IConnection).id;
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
      const previousIds: Record<string, boolean> = {};
      connectionsRef.current.forEach(c => { previousIds[c.id] = true; });
      setConnections(conns);
      setConnectionsError(undefined);
      setConnectionSelection(prev => {
        const next = { ...prev };
        let added = false;
        connRefs.forEach(r => {
          const key = r.logicalName.toLowerCase();
          if (!next[key] && r.targetConnectionId) {
            return;
          }
          const api = PowerPlatformService.apiNameFromConnectorId(r.connectorId).toLowerCase();
          const usable = conns.filter(c => c.apiName.toLowerCase() === api && PowerPlatformService.isUsable(c));
          const pick = refreshedConnection(next[key], usable, r.sourceOwner, previousIds);
          if (pick && pick !== next[key]) {
            next[key] = pick;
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

  // Nach "Verbindung anlegen": beim Zurückkehren in den Tab sofort, sonst alle 30 s erneut prüfen –
  // nur solange der Tab sichtbar ist, mindestens 10 s Abstand, Ende nach 5 Minuten sichtbarer Wartezeit (max. 15 Minuten)
  const refreshConnectionsRef = React.useRef(refreshConnections);
  refreshConnectionsRef.current = refreshConnections;
  React.useEffect(() => {
    if (!waitingForConnection || !target) {
      return;
    }
    let last = 0;
    let visibleChecks = 0;
    let busy = false;
    const check = (): void => {
      if (document.visibilityState !== 'visible' || busy || Date.now() - last < 10000) {
        return;
      }
      last = Date.now();
      busy = true;
      visibleChecks++;
      refreshConnectionsRef.current().catch(() => undefined).then(() => { busy = false; }, () => { busy = false; });
      if (visibleChecks >= 10) {
        setWaitingForConnection(false);
      }
    };
    document.addEventListener('visibilitychange', check);
    const interval = window.setInterval(check, 30000);
    const stop = window.setTimeout(() => setWaitingForConnection(false), 15 * 60 * 1000);
    return () => {
      document.removeEventListener('visibilitychange', check);
      window.clearInterval(interval);
      window.clearTimeout(stop);
    };
  }, [waitingForConnection, target?.id]);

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
    DataverseService.get(aadHttpClientFactory, source.instanceUrl).checkAccess(ACCESS_PRIVILEGES)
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
    DataverseService.get(aadHttpClientFactory, target.instanceUrl).checkAccess(ACCESS_PRIVILEGES)
      .then(r => { if (!cancelled) { setTargetAccess(r); markAccess(target.id, r); } })
      .catch(e => { if (!cancelled) { setTargetAccess({ status: 'error', message: errorMessage(e), privileges: {} }); } })
      .then(() => { if (!cancelled) { setTargetAccessLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [target?.id, accessReload]);

  // Flow: direkt eingebettete Verbindungen erkennen (ein Aufruf je Flow, zwischengespeichert)
  React.useEffect(() => {
    setEmbeddedConnectors([]);
    setFlowConnError(false);
    if (!source || !isObjectMode || kind !== 'flow' || !selectedObject) {
      return;
    }
    let cancelled = false;
    DataverseService.get(aadHttpClientFactory, source.instanceUrl).getFlowConnectionInfo(selectedObject.id)
      .then(r => { if (!cancelled) { setEmbeddedConnectors(r.embedded); } }, () => { if (!cancelled) { setFlowConnError(true); } });
    return () => { cancelled = true; };
  }, [source?.id, kind, selectedObject?.id, analysisReload]);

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

  // Bestätigung „trotzdem übertragen“ und Ergebnis des Hinzufügens gelten nur für diese Auswahl
  React.useEffect(() => {
    setAcceptMissing(false);
    setAddMissingResult(undefined);
  }, [source?.id, target?.id, solution?.solutionid]);

  /** Fehlende Teile (Vollständigkeit) in die Quell-Solution bzw. das Transfer-Paket aufnehmen und neu prüfen. */
  const addMissingParts = async (): Promise<void> => {
    if (!source || !solution || !depReport || addingMissing) {
      return;
    }
    const items = depReport.notInSolution
      .filter(m => m.componentType !== undefined && !!m.objectId)
      .map(m => ({ componentType: m.componentType as number, objectId: m.objectId as string, label: m.label }));
    if (items.length === 0) {
      return;
    }
    setAddMissingResult(undefined);
    setAcceptMissing(false); // eine frühere Bestätigung gilt nicht für die neue Prüfung
    setAddingMissing({ done: 0, total: items.length });
    // Quelle und Solution sind während des Hinzufügens gesperrt (Auswahl, Transfer, Export)
    try {
      const r = await DataverseService.get(aadHttpClientFactory, source.instanceUrl)
        .addMissingComponents(solution.uniquename, items, (done, total) => setAddingMissing({ done, total }));
      setAddMissingResult(r);
    } catch (e) {
      setAddMissingResult({ added: 0, failed: [{ label: 'Hinzufügen', error: errorMessage(e) }] });
    } finally {
      setAddingMissing(undefined);
      // Inhalt und Vollständigkeit neu prüfen
      setAnalysisReload(x => x + 1);
    }
  };

  // Optionen an Zielzustand anpassen
  React.useEffect(() => {
    setOptions(o => ({
      ...o,
      upgrade: o.upgrade && !!targetSolution && targetSolution.ismanaged && o.managed
    }));
  }, [targetSolution, options.managed]);

  // ------------------------------------------------------------ Prüfungen

  const effectiveVersion = bumpVersion && options.newVersion ? options.newVersion : solution?.version || '';
  // „Verschieben“ (in der Quelle löschen) nur bei nicht verwalteten Solutions OHNE Tabellen – deren Datensätze werden nicht
  // übertragen. Erst anbieten, wenn der Inhalt sicher gelesen ist (lädt noch / Fehler → ausgeblendet).
  const moveAvailable = !isObjectMode && !!solution && !solution.ismanaged && !!content && !contentLoading && !contentError &&
    !content.hasTables && content.hasTableData === false;
  // Nur abwählen, wenn feststeht, dass Verschieben nicht geht – nicht, während der Inhalt (neu) geladen wird
  const moveImpossible = isObjectMode || !solution || solution.ismanaged ||
    (!!content && !contentLoading && (content.hasTables || content.hasTableData !== false));
  React.useEffect(() => {
    if (moveImpossible && options.deleteSourceAfter) {
      setOptions(o => ({ ...o, deleteSourceAfter: false }));
    }
  }, [moveImpossible, options.deleteSourceAfter]);
  const moveActive = moveAvailable && options.deleteSourceAfter === true;
  const move = useMovePlan(aadHttpClientFactory, source, solution, moveActive);
  const [moveConfirmed, setMoveConfirmed] = React.useState(false);
  const upgradeCheck = useUpgradeLoss(aadHttpClientFactory, source, target, solution, targetSolution || undefined, options.upgrade && !isObjectMode);
  const [upgradeLossAccepted, setUpgradeLossAccepted] = React.useState(false);
  React.useEffect(() => setUpgradeLossAccepted(false), [upgradeCheck.lost, upgradeCheck.error]);
  const srcReqs = sourceRequirements(bumpVersion, isObjectMode, moveActive);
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
  const prodSuffix = targetSkuUnknown ? ' (Typ der Ziel-Umgebung unbekannt – wird wie Produktion behandelt)' : '';

  /** Connectoren, für die im Ziel noch keine Verbindung zugeordnet ist (für Hinweise in Tafel und Optionen) */
  const unboundNames = React.useMemo(() => {
    const names: string[] = [];
    connRefs.filter(r => !connectionSelection[r.logicalName.toLowerCase()] && !r.targetConnectionId).forEach(r => {
      const label = PowerPlatformService.connectorLabel(PowerPlatformService.apiNameFromConnectorId(r.connectorId));
      if (names.indexOf(label) < 0) {
        names.push(label);
      }
    });
    return names;
  }, [connRefs, connectionSelection]);
  const unboundJoined = unboundNames.length > 1
    ? `${unboundNames.slice(0, -1).join(', ')} und ${unboundNames[unboundNames.length - 1]}`
    : unboundNames[0] || '';

  const issues: IIssue[] = React.useMemo(() => {
    const list: IIssue[] = [];
    if (!solution || !target) {
      return list;
    }
    if (options.upgrade && !upgradeLossAccepted && (upgradeCheck.error || (upgradeCheck.lost && upgradeCheck.lost.length > 0))) {
      list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: 'Das Upgrade würde im Ziel Teile löschen, die in der Quell-Solution fehlen (oder das ließ sich nicht prüfen) – bitte unter „Optionen“ entscheiden.' });
    }
    if (moveActive && (move.error || (move.plan && (move.plan.tooLarge || move.plan.blockedByTables)))) {
      list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: move.error
        ? `Der Löschumfang für „Verschieben“ konnte nicht geprüft werden (${move.error}). Bitte erneut prüfen oder die Option abwählen.`
        : move.plan && move.plan.blockedByTables ? 'Die Solution enthält Tabellen – „Verschieben“ ist nicht möglich. Bitte die Option abwählen.'
          : 'Die Solution hat zu viele Teile für automatisches Verschieben – bitte die Option abwählen.' });
    }
    if (!isObjectMode && solution.solutionid === deletedSolutionId) {
      list.push({ level: 'error', text: 'Diese Solution wurde nach dem Transfer in der Quelle gelöscht. Bitte eine andere Solution wählen.', targetId: `${idBase}-sec1` });
    }
    if (analysisError) {
      list.push({ level: 'error', text: `Die Prüfung im Ziel ist fehlgeschlagen: ${analysisError}`, targetId: `${idBase}-sec2` });
    }
    if (contentError) {
      // Ohne Inhalt ist der Rechte-Bedarf im Ziel (Plug-ins, Rollen, Tabellen) unbekannt → lieber nicht starten
      list.push({
        level: 'error',
        text: `Der Inhalt konnte nicht gelesen werden (${contentError}). Bitte ${isObjectMode ? '„Andere Auswahl“ und neu vorbereiten' : '„Solutions neu laden“'} oder später erneut versuchen.`,
        targetId: `${idBase}-sec31`
      });
    }
    if (content && content.total === 0) {
      list.push({ level: 'warning', text: `${isObjectMode ? 'Das Transfer-Paket' : 'Die Solution'} ist leer – es würde nichts übertragen.`, targetId: `${idBase}-sec31` });
    }
    if (isProd && !props.allowProductionTarget) {
      list.push({ level: 'error', text: `Import in Produktionsumgebungen ist in den Webpart-Einstellungen deaktiviert${prodSuffix}.` });
    }
    if (isProd && !options.managed && !props.allowUnmanagedToProduction) {
      list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: fromDefault
        ? `Aus der Standardumgebung ist nur eine bearbeitbare Kopie (nicht verwaltet) möglich, in Produktion ist das nicht erlaubt${prodSuffix}. ` +
          'Bitte zuerst in eine Entwicklungsumgebung übertragen und von dort weiter.'
        : isObjectMode
          ? `In Produktionsumgebungen ist nur die „Fertige, schreibgeschützte Version“ erlaubt${prodSuffix} – bitte unter „Optionen“ auswählen.`
          : `Nicht verwaltete Solutions dürfen nicht in Produktion importiert werden${prodSuffix}. Bitte "Verwaltet" wählen.` });
    }
    if (isProd) {
      // In Produktion sollten Flows nicht mit persönlichen Verbindungen laufen
      const personal: string[] = [];
      connRefs.forEach(r => {
        const id = connectionSelection[r.logicalName.toLowerCase()] || r.targetConnectionId;
        const c = id ? connections.filter(x => x.id === id)[0] : undefined;
        const label = PowerPlatformService.connectorLabel(PowerPlatformService.apiNameFromConnectorId(r.connectorId));
        const likelyOwn = !!c && !runAccount(c) && !!currentUser.login && (c.createdByUpn || '').toLowerCase() === currentUser.login.toLowerCase();
        const l = likelyOwn ? `${label} (vermutlich)` : label;
        if (c && (isOwnConnection(c, currentUser) || likelyOwn) && personal.indexOf(l) < 0) {
          personal.push(l);
        }
      });
      if (personal.length > 0) {
        list.push({
          level: 'warning',
          text: `In Produktion ${personal.length === 1 ? 'läuft' : 'laufen'} ${personal.join(', ')} mit deinem persönlichen Konto. ` +
            'Empfehlung: die Verbindung eines Service-Kontos verwenden – sonst stoppt der Flow, wenn dein Konto deaktiviert wird.',
          targetId: `${idBase}-sec34`
        });
      }
    }
    // Verbindung läuft im Ziel mit einem anderen Konto als in der Quelle (z. B. Quelle: Service-Konto, Ziel: eigene Verbindung)
    const mismatches = ownerMismatches(connRefs, connections, connectionSelection, currentUser);
    if (mismatches.length > 0) {
      list.push({
        level: 'warning',
        targetId: `${idBase}-sec34`,
        text: `Anderes Konto als in der Quelle: ${mismatches.map(m => `„${m.ref.displayName}“ läuft in der Quelle als ${m.source}, im Ziel als ${m.target}`).join('; ')}. ` +
          'Flows laufen im Ziel dann mit diesem anderen Konto. Soll es dasselbe Konto bleiben: im Ziel eine Verbindung mit diesem Konto anlegen ' +
          '(dabei mit diesem Konto anmelden) oder vom Besitzer teilen lassen und unter „Verbindungen“ zuordnen.'
      });
    }
    if (bumpVersion && !isValidVersion(options.newVersion)) {
      list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: `"${options.newVersion}" ist keine gültige Versionsnummer (z. B. 1.0.0.1).` });
    }
    if (targetSolution) {
      if (targetSolution.ismanaged && !options.managed) {
        list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: `Im Ziel ist die Solution verwaltet installiert (${targetSolution.version}). Ein nicht verwalteter Import ist nicht möglich.` });
      }
      if (!targetSolution.ismanaged && options.managed) {
        list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: `Im Ziel existiert die Solution nicht verwaltet (${targetSolution.version}). Ein verwalteter Import ist erst nach dem Löschen der nicht verwalteten Solution möglich.` });
      }
      const cmp = compareVersions(effectiveVersion, targetSolution.version);
      if (targetSolution.ismanaged && options.managed && cmp < 0) {
        list.push({ level: 'error', section: 'optionen', targetId: `${idBase}-sec4`, text: `Die Version ${effectiveVersion} ist älter als die installierte Version ${targetSolution.version}. Ein Downgrade ist nicht möglich – Version erhöhen.` });
      } else if (targetSolution.ismanaged && options.managed && cmp === 0) {
        list.push({
          level: options.upgrade ? 'error' : 'warning',
          section: 'optionen',
          targetId: `${idBase}-sec4`,
          text: isObjectMode
            ? 'Diese Version ist im Ziel schon installiert. Bitte „Andere Auswahl“ und neu vorbereiten.'
            : `Die Version ${effectiveVersion} ist bereits im Ziel installiert.${options.upgrade ? ' Ein Upgrade benötigt eine höhere Version.' : ' Tipp: Version vor dem Export erhöhen.'}`
        });
      } else {
        list.push({ level: 'info', text: isObjectMode && kind
          ? `${KIND_LABELS[kind].one} wurde bereits nach „${target.displayName}“ übertragen und wird jetzt aktualisiert.`
          : `Im Ziel installiert: ${targetSolution.version} (${targetSolution.ismanaged ? 'verwaltet' : 'nicht verwaltet'}) → wird auf ${effectiveVersion} aktualisiert.` });
      }
    } else if (targetSolution === null) {
      list.push({ level: 'info', text: isObjectMode && kind
        ? `${KIND_LABELS[kind].one} ist in „${target.displayName}“ noch nicht vorhanden und wird neu angelegt.`
        : `Die Solution ist im Ziel noch nicht vorhanden – Neuinstallation von ${effectiveVersion}.` });
    }
    if (sourceBlocked) {
      list.push({ level: 'error', text: `Dir fehlen Rechte in der Quelle (${sourceAccess?.status === 'noAccess' ? 'kein Zugriff' : sourceMissing.map(m => m.label).join(', ')}). Details unter „Prüfung → Deine Rechte“.`, targetId: `${idBase}-sec33` });
    }
    if (targetBlocked) {
      list.push({ level: 'error', text: `Dir fehlen Rechte im Ziel (${targetAccess?.status === 'noAccess' ? 'kein Zugriff' : targetMissing.map(m => m.label).join(', ')}). Details unter „Prüfung → Deine Rechte“.`, targetId: `${idBase}-sec33` });
    }
    if (depReport && depReport.notInSolution.length > 0) {
      const n = depReport.notInSolution.length;
      // Fehlende Teile sperren den Transfer – außer die Person bestätigt bewusst, dass es sie im Ziel schon gibt
      list.push({
        level: acceptMissing ? 'warning' : 'error',
        text: `${n === 1 ? 'Ein benötigtes Teil fehlt' : `${n} benötigte Teile fehlen`} ${isObjectMode ? 'im Transfer-Paket' : 'in der Solution'}` +
          (acceptMissing ? ' – du hast bestätigt, dass es sie im Ziel schon gibt.' : '. Unter „Vollständigkeit“ mit einem Klick hinzufügen.'),
        targetId: `${idBase}-sec32`
      });
    }
    const missingSolutions = depReport ? depReport.requiredSolutions.filter(x => x.presentInTarget === false) : [];
    if (missingSolutions.length > 0) {
      list.push({ level: 'warning', text: `Im Ziel fehlen benötigte Solutions: ${missingSolutions.map(x => x.friendlyName).join(', ')}. Der Import wird voraussichtlich scheitern.` });
    }
    const olderSolutions = depReport ? depReport.requiredSolutions.filter(x => x.olderInTarget) : [];
    if (olderSolutions.length > 0) {
      list.push({ level: 'info', text: `Im Ziel sind benötigte Solutions in älterer Version installiert (${olderSolutions.map(x => x.friendlyName).join(', ')}). Das Ziel prüft beim Transfer, ob das reicht.` });
    }
    if (isObjectMode && content && content.hasTables) {
      const tableGroup = content.groups.filter(g => g.key === 't1')[0];
      const tableNames = tableGroup && tableGroup.names ? tableGroup.names : [];
      list.push({
        level: 'warning',
        text: `Das Transfer-Paket enthält auch ${tableNames.length === 1 ? 'eine eigene Tabelle' : 'eigene Tabellen'}` +
          `${tableNames.length > 0 ? ` (${tableNames.slice(0, 5).join(', ')}${tableNames.length > 5 ? ' …' : ''})` : ''}. ` +
          'Sie werden im Ziel samt Spalten, Formularen und Ansichten angelegt bzw. aktualisiert – Daten (Datensätze) werden nicht übertragen.',
        targetId: `${idBase}-sec31`
      });
    }
    if (flowConnError) {
      list.push({ level: 'warning', text: 'Die Verbindungen im Flow konnten nicht geprüft werden. Nach dem Transfer im Ziel kontrollieren, ob der Flow eingeschaltet ist.', targetId: `${idBase}-sec34` });
    }
    if (embeddedConnectors.length > 0) {
      list.push({
        level: 'warning',
        text: `Der Flow nutzt ${embeddedConnectors.length === 1 ? 'eine Verbindung' : 'Verbindungen'} direkt, ohne Verbindungsreferenz ` +
          `(${embeddedConnectors.map(a => PowerPlatformService.connectorLabel(a)).join(', ')}). Nach dem Transfer im Ziel den Flow öffnen, ` +
          'diese Verbindungen neu auswählen und den Flow einschalten.',
        targetId: `${idBase}-sec34`
      });
    }
    const missingVars = envVars.filter(v => !(envVarValues[v.schemaname.toLowerCase()] || v.targetValue || v.defaultValue));
    if (missingVars.length > 0) {
      list.push({
        level: 'warning',
        text: `${missingVars.length === 1 ? 'Eine Umgebungsvariable hat' : `${missingVars.length} Umgebungsvariablen haben`} im Ziel noch keinen Wert: ${missingVars.map(v => v.displayname).join(', ')}.`,
        targetId: `${idBase}-sec5`
      });
    }
    const unbound = connRefs.filter(r => !connectionSelection[r.logicalName.toLowerCase()] && !r.targetConnectionId);
    if (unbound.length > 0) {
      const joined = unboundJoined;
      list.push({
        level: 'warning',
        text: `Für ${joined} fehlt im Ziel noch eine Verbindung – ohne sie ${isObjectMode && kind === 'flow' ? 'bleibt der Flow' : 'bleiben die betroffenen Flows'} nach dem Transfer ausgeschaltet.`,
        targetId: `${idBase}-sec34`
      });
    }
    return list;
  }, [solution, target, targetSolution, options, bumpVersion, envVars, envVarValues, connRefs, connectionSelection, effectiveVersion,
    sourceBlocked, targetBlocked, sourceAccess, targetAccess, depReport, content, contentError, analysisError, unboundJoined, embeddedConnectors, flowConnError,
    acceptMissing, connections, currentUser, fromDefault, deletedSolutionId, moveActive, move.plan, move.error, upgradeCheck.lost, upgradeCheck.error,
    upgradeLossAccepted]);

  const hasErrors = issues.some(i => i.level === 'error');
  // Erst starten, wenn alle Prüfungen fertig sind (Rechte, Inhalt → Plug-ins/Rollen, Abhängigkeiten)
  const checksPending = sourceAccessLoading || targetAccessLoading || contentLoading || depLoading || (moveActive && move.loading) ||
    (options.upgrade && upgradeCheck.loading);
  const objectReady = !isObjectMode || (!!selectedObject && preparedObjectId === selectedObject.id);
  const canTransfer = !!source && !!target && !!solution && objectReady && !analyzing && !checksPending && !running && !preparing && !addingMissing &&
    !hasErrors && targetSolution !== undefined && !analysisError;
  const canExport = !!source && !!solution && objectReady && !sourceAccessLoading && !running && !preparing && !addingMissing && !sourceBlocked &&
    (isObjectMode || solution.solutionid !== deletedSolutionId) &&
    !(bumpVersion && !isValidVersion(options.newVersion));

  // ------------------------------------------------------------ Fortschritt (Gleis) und Prüf-Übersicht

  const secId = (n: number): string => `${idBase}-sec${n}`;
  const quelleDone = !!source && !!solution && objectReady;
  const pruefungActive = !!solution && !!target;
  const pruefungPending = checksPending || analyzing;
  const hasWarnings = issues.some(i => i.level === 'warning');
  const pruefungStatus: SectionStatus = pruefungActive && !pruefungPending
    ? (hasErrors ? 'error' : hasWarnings ? 'warning' : 'done')
    : undefined;
  const stationOf = (done: boolean, error?: boolean, warning?: boolean): StationStatus =>
    error ? 'error' : done ? (warning ? 'warning' : 'done') : 'todo';

  // Ergebnis nur zeigen, solange es zur aktuellen Auswahl gehört (sonst z. B. nach Ziel-Wechsel veraltet)
  const runKeyNow = `${kind || ''}|${source ? source.id : ''}|${target ? target.id : ''}|` +
    `${isObjectMode ? (selectedObject ? selectedObject.id : '') : (solution ? solution.solutionid : '')}|${isObjectMode ? prepareCount : 0}`;
  const resultCurrent = result && !running && resultKey === runKeyNow ? result : undefined;
  const transferDone = !!resultCurrent && resultCurrent.succeeded && !resultCurrent.exportOnly;

  const missingVarCount = envVars.filter(v => !(envVarValues[v.schemaname.toLowerCase()] || v.targetValue || v.defaultValue)).length;
  const unboundRefCount = connRefs.filter(r => !connectionSelection[r.logicalName.toLowerCase()] && !r.targetConnectionId).length;
  const werteOpen = missingVarCount + unboundRefCount;
  const werteReady = pruefungActive && !pruefungPending && !analysisError;
  const werteStatus: SectionStatus = werteReady ? (werteOpen > 0 ? 'warning' : 'done') : undefined;
  const optionErrors = issues.filter(i => i.section === 'optionen' && i.level === 'error').length;
  const optionWarnings = issues.filter(i => i.section === 'optionen' && i.level === 'warning').length;
  const optionenStatus: SectionStatus = pruefungActive && !pruefungPending
    ? (optionErrors > 0 ? 'error' : optionWarnings > 0 ? 'warning' : undefined)
    : undefined;
  const optionNote = isObjectMode ? (options.managed ? 'schreibgeschützt' : 'bearbeitbare Kopie') : (options.managed ? 'verwaltet' : 'nicht verwaltet');
  const errorCount = issues.filter(i => i.level === 'error').length;
  const warningCount = issues.filter(i => i.level === 'warning').length;
  const stations: IStation[] = [
    { key: 'quelle', label: 'Quelle', status: stationOf(quelleDone, sourceBlocked), targetId: secId(1), note: quelleDone && source ? source.displayName : undefined },
    {
      key: 'ziel', label: 'Ziel', status: stationOf(!!target, !!target && isProd && !props.allowProductionTarget), targetId: secId(2),
      note: target ? target.displayName : undefined
    },
    {
      key: 'pruefung', label: 'Prüfung', targetId: secId(3),
      status: pruefungActive && !pruefungPending ? stationOf(true, hasErrors, hasWarnings) : 'todo',
      note: pruefungActive && pruefungPending ? 'läuft …'
        : pruefungActive ? (hasErrors ? `${errorCount} Problem${errorCount === 1 ? '' : 'e'}`
          : hasWarnings ? `${warningCount} Hinweis${warningCount === 1 ? '' : 'e'}` : 'alles ok')
          : undefined
    },
    {
      key: 'optionen', label: 'Optionen', targetId: secId(4),
      status: pruefungActive && !pruefungPending ? stationOf(true, optionErrors > 0, optionWarnings > 0) : 'todo',
      note: pruefungActive && !pruefungPending ? optionNote : undefined
    },
    {
      key: 'werte', label: 'Werte', targetId: secId(5),
      status: werteReady ? stationOf(true, false, werteOpen > 0) : 'todo',
      note: werteReady ? (werteOpen > 0 ? `${werteOpen} offen` : 'vollständig') : undefined
    },
    {
      key: 'ausfuehren', label: 'Ausführen', targetId: secId(6),
      status: resultCurrent ? stationOf(resultCurrent.succeeded, !resultCurrent.succeeded, !!resultCurrent.warning) : 'todo',
      note: running ? 'läuft …' : resultCurrent
        ? (resultCurrent.succeeded ? (resultCurrent.exportOnly ? 'exportiert' : 'abgeschlossen') : 'fehlgeschlagen')
        : undefined
    }
  ];
  if (transferDone) {
    // Der erfolgreiche Transfer belegt, dass die Schritte davor erledigt waren
    for (let i = 0; i < stations.length - 1; i++) {
      stations[i] = { ...stations[i], status: 'done' };
    }
  }
  // Aktueller Schritt: zuerst ein Problem, sonst der erste offene Schritt
  let currentIdx = -1;
  for (let i = 0; i < stations.length && currentIdx < 0; i++) {
    if (stations[i].status === 'error') {
      currentIdx = i;
    }
  }
  for (let i = 0; i < stations.length && currentIdx < 0; i++) {
    if (stations[i].status === 'todo') {
      currentIdx = i;
      stations[i] = { ...stations[i], status: 'current' };
    }
  }
  const activeKey = currentIdx >= 0 ? stations[currentIdx].key : '';
  const activeSec = activeKey === 'quelle' ? 1 : activeKey === 'ziel' ? 2 : activeKey === 'pruefung' ? 3 : activeKey === 'optionen' ? 4
    : activeKey === 'werte' ? 5 : activeKey === 'ausfuehren' ? 6 : 0;

  const unboundRefs = unboundRefCount;
  const missingTargetSolutions = depReport ? depReport.requiredSolutions.filter(x => x.presentInTarget === false).length : 0;
  const checkTiles: ICheckTile[] = [
    {
      key: 'inhalt', icon: isObjectMode ? 'Package' : 'Package', label: isObjectMode ? 'Das kommt mit' : 'Inhalt', targetId: secId(31),
      state: (contentLoading ? 'pending' : contentError ? 'warning' : content ? (content.total === 0 ? 'warning' : 'ok') : 'idle') as CheckState,
      value: contentLoading ? 'wird gelesen …' : contentError ? 'nicht lesbar' : content ? (content.total === 0 ? 'leer' : `${content.total} Teil${content.total === 1 ? '' : 'e'}`) : '–'
    },
    {
      key: 'vollstaendig', icon: 'BulletedTreeList', label: 'Vollständigkeit', targetId: secId(32),
      state: (depLoading ? 'pending' : depError ? 'warning' : !depReport ? 'idle'
        : depReport.notInSolution.length > 0 && !acceptMissing ? 'error'
        : missingTargetSolutions > 0 || depReport.notInSolution.length > 0 ? 'warning' : 'ok') as CheckState,
      value: depLoading ? 'wird geprüft …' : depError ? 'nicht prüfbar' : !depReport ? '–'
        : missingTargetSolutions > 0 ? `${missingTargetSolutions} Solution${missingTargetSolutions === 1 ? '' : 's'} fehlt im Ziel`
          : depReport.notInSolution.length > 0 ? `${depReport.notInSolution.length} Teil${depReport.notInSolution.length === 1 ? '' : 'e'} fehlt${depReport.notInSolution.length === 1 ? '' : 'en'}` : 'alles dabei'
    },
    {
      key: 'rechte', icon: 'Permissions', label: 'Deine Rechte', targetId: secId(33),
      state: (sourceAccessLoading || targetAccessLoading ? 'pending' : sourceBlocked ? 'error' : !target ? 'idle'
        : targetBlocked ? 'error'
          : sourceAccess?.status === 'error' || targetAccess?.status === 'error' ? 'warning' : 'ok') as CheckState,
      value: sourceAccessLoading || targetAccessLoading ? 'wird geprüft …'
        : sourceBlocked && !target ? 'fehlen in der Quelle' : !target ? 'Ziel wählen'
        : sourceBlocked || targetBlocked ? `fehlen ${sourceBlocked && targetBlocked ? 'in Quelle und Ziel' : sourceBlocked ? 'in der Quelle' : 'im Ziel'}`
          : sourceAccess?.status === 'error' || targetAccess?.status === 'error' ? 'nicht prüfbar' : 'Quelle und Ziel ok'
    },
    {
      key: 'verbindungen', icon: 'PlugConnected', label: 'Verbindungen', targetId: secId(34),
      state: (analyzing ? 'pending' : analysisError || flowConnError ? 'warning' : embeddedConnectors.length > 0 ? 'warning'
        : connRefs.length === 0 ? 'ok' : !target ? 'idle' : unboundRefs > 0 ? 'warning' : 'ok') as CheckState,
      value: analyzing ? 'wird geprüft …' : analysisError || flowConnError ? 'nicht prüfbar'
        : embeddedConnectors.length > 0 && (connRefs.length === 0 || unboundRefs === 0) ? 'im Ziel neu wählen'
        : connRefs.length === 0 ? 'keine nötig' : !target ? `${connRefs.length} benötigt`
        : unboundRefs > 0 ? `${unboundRefs} noch offen` : 'alle zugeordnet'
    }
  ];

  // "Bereit"-Tafel im Abschnitt Ausführen
  const errorIssues = issues.filter(i => i.level === 'error');
  const warningIssues = issues.filter(i => i.level === 'warning');
  let readyTitle: string;
  let readyText = '';
  let readyState: 'ok' | 'warn' | 'wait' | 'error' = 'wait';
  let readyJump: string | undefined;
  if (running) {
    readyTitle = 'Transfer läuft …';
    readyText = 'Bitte das Fenster offen lassen. Den Fortschritt siehst du unten.';
  } else if (resultCurrent && resultCurrent.exportOnly) {
    readyTitle = resultCurrent.succeeded ? 'Export abgeschlossen' : 'Export fehlgeschlagen';
    readyText = resultCurrent.succeeded ? 'Die Datei steht unten zum Herunterladen bereit.' : 'Die Details stehen unten im Protokoll.';
    readyState = resultCurrent.succeeded ? 'ok' : 'error';
  } else if (resultCurrent) {
    readyTitle = resultCurrent.succeeded ? 'Transfer abgeschlossen' : 'Transfer fehlgeschlagen';
    readyText = resultCurrent.succeeded ? 'Das Ergebnis und was du jetzt noch tun solltest, steht unten.' : 'Die Details stehen unten im Protokoll.';
    readyState = resultCurrent.succeeded ? (resultCurrent.warning ? 'warn' : 'ok') : 'error';
  } else if (!source || !solution || !objectReady) {
    readyTitle = 'Noch nicht bereit';
    readyText = isObjectMode ? 'Wähle zuerst Quelle und Objekt und tippe auf „Weiter: vorbereiten und prüfen“.' : 'Wähle zuerst die Quell-Umgebung und eine Solution.';
  } else if (sourceBlocked) {
    readyTitle = 'Noch nicht bereit – dir fehlen Rechte in der Quelle';
    readyText = sourceAccess?.status === 'noAccess' ? 'Du hast keinen Zugriff auf die Quell-Umgebung.' : `Es fehlt: ${sourceMissing.map(m => m.label).join(', ')}.`;
    readyState = 'error';
    readyJump = target ? secId(33) : secId(1);
  } else if (!target) {
    readyTitle = 'Noch nicht bereit';
    readyText = 'Wähle eine Ziel-Umgebung – danach prüft das Webpart alles automatisch.';
  } else if (pruefungPending) {
    readyTitle = 'Prüfung läuft …';
    readyText = 'Rechte, Inhalt und Verbindungen werden geprüft.';
  } else if (errorIssues.length > 0) {
    readyTitle = `Noch nicht bereit – ${errorIssues.length === 1 ? 'ein Punkt muss' : `${errorIssues.length} Punkte müssen`} gelöst werden`;
    readyText = errorIssues[0].text;
    readyJump = errorIssues[0].targetId;
  } else if (canTransfer) {
    readyState = warningIssues.length > 0 ? 'warn' : 'ok';
    readyTitle = warningIssues.length > 0
      ? `Bereit zum Transfer – mit ${warningIssues.length === 1 ? 'einem Hinweis' : `${warningIssues.length} Hinweisen`}`
      : 'Bereit zum Transfer';
    readyText = warningIssues.length > 0
      ? warningIssues[0].text
      : `Von „${source.displayName}“ nach „${target.displayName}“ – alle Prüfungen sind in Ordnung.`;
    readyJump = warningIssues.length > 0 ? warningIssues[0].targetId : undefined;
  } else {
    readyTitle = 'Noch nicht bereit';
    readyText = 'Bitte die Hinweise oben ansehen.';
  }
  const readyDark = readyState === 'ok' || readyState === 'warn' || running;
  const readyArt = designCtx ? backgroundStyle(
    motifOf(designCtx.design.settings.headerImage) ? designCtx.design.settings.headerImage : presetValue('gleise'),
    { base: designCtx.design.headerBase, line: '#FFFFFF', accent: designCtx.design.settings.primaryColor }
  ) : undefined;

  // In Produktion ist (ohne Freigabe in den Einstellungen) nur „verwaltet“ erlaubt → automatisch umstellen.
  // Aus der Standardumgebung gibt es „verwaltet“ nicht → dort immer nicht verwaltet.
  const [autoManagedHint, setAutoManagedHint] = React.useState(false);
  React.useEffect(() => {
    if (fromDefault) {
      if (options.managed) {
        setOptions(o => ({ ...o, managed: false }));
      }
      setAutoManagedHint(false);
      return;
    }
    const blocked = isProd && !props.allowUnmanagedToProduction;
    if (blocked && !options.managed) {
      setOptions(o => ({ ...o, managed: true }));
      setAutoManagedHint(true);
    } else if (!blocked) {
      setAutoManagedHint(false);
    }
  }, [isObjectMode, isProd, props.allowUnmanagedToProduction, fromDefault]);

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
    setMoveConfirmed(false);
    const plan: ITransferPlan = {
      source,
      target: exportOnly ? undefined : target,
      solution,
      targetSolution: targetSolution || undefined,
      options: {
        ...options,
        newVersion: bumpVersion ? options.newVersion.trim() : '',
        upgrade: exportOnly ? false : options.upgrade,
        backupTarget: exportOnly || isObjectMode ? false : options.backupTarget,
        // Beim Verschieben immer veröffentlichen – unveröffentlichte Änderungen gingen sonst mit dem Löschen verloren
        publishSolution: options.publishSolution !== false || (!exportOnly && moveActive),
        // Löschen nur bei Solutions (das Transfer-Paket bei Flow/App/Agent räumt der Transfer ohnehin weg)
        deleteSourceAfter: !exportOnly && moveActive && !!move.plan
      },
      move: !exportOnly && moveActive && move.plan
        ? { powerPlatform, user: currentUser, confirmedIds: move.plan.toDelete.map(i => i.id) }
        : undefined,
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
      object: isObjectMode && selectedObject && preparedObjectId === selectedObject.id ? selectedObject : undefined,
      // Einzelobjekte ohne Tabellen/Formulare brauchen kein "Alle Anpassungen veröffentlichen" im Ziel
      // Nur überspringen, wenn sicher bekannt ist, dass keine Tabellen dabei sind
      skipTargetPublish: isObjectMode && !!content && !content.hasTables
    };
    if (isObjectMode && !plan.object) {
      return;
    }
    if (plan.object) {
      // Das Paket wird vom Transfer selbst wieder entfernt
      tempPackageRef.current = undefined;
    }
    setSteps(buildSteps(plan));
    setLog([]);
    setResult(undefined);
    setResultKey(runKeyNow);
    setExportFile(undefined);
    setBackupFile(undefined);
    setSourceBackupFile(undefined);
    setLastTarget(plan.target);
    setRunning(true);
    let sourceDeleted = false;
    try {
      const r = await runTransfer(aadHttpClientFactory, plan, {
        onStep: updateStep,
        onLog: addLog,
        onFile: (kind, file) => kind === 'export' ? setExportFile(file) : kind === 'sourceBackup' ? setSourceBackupFile(file) : setBackupFile(file)
      }, props.logListId ? { service: logService, listId: props.logListId } : undefined);
      setResult({ succeeded: r.succeeded, message: r.message, nextSteps: r.nextSteps, warning: r.warning, exportOnly, cleanup: r.cleanup });
      if (r.sourceDeleted) {
        sourceDeleted = true;
        setDeletedSolutionId(plan.solution.solutionid);
        DataverseService.get(aadHttpClientFactory, plan.source.instanceUrl).invalidateSolutionList();
      }
      if (r.cleanup && !r.cleanup.skipped) {
        // In der Quelle wurde gelöscht: Listen, Verbindungen und Löschumfang frisch lesen
        DataverseService.get(aadHttpClientFactory, plan.source.instanceUrl).invalidateObjectLists();
        powerPlatform.invalidateConnections(plan.source.id);
        move.reload();
      }
      if (plan.object) {
        // Transfer-Paket existiert nicht mehr – für einen weiteren Transfer neu vorbereiten
        setSolution(undefined);
        setPreparedObjectId(undefined);
        setTransferredObjectId(plan.object.id);
      }
      if (r.succeeded && plan.options.newVersion && !plan.object) {
        // Neue Version in der Liste übernehmen
        setSolution(s => s ? { ...s, version: plan.options.newVersion } : s);
        setSolutions(list => list.map(s => s.solutionid === solution.solutionid ? { ...s, version: plan.options.newVersion } : s));
        DataverseService.get(aadHttpClientFactory, plan.source.instanceUrl).invalidateSolutionList();
        setBumpVersion(false);
      }
    } catch (e) {
      addLog('error', errorMessage(e));
      setResult({ succeeded: false, message: errorMessage(e), exportOnly });
    } finally {
      setRunning(false);
      setHistoryToken(t => t + 1);
      if (!exportOnly && !sourceDeleted) {
        // Nach dem Transfer frisch lesen: Das Ziel hat sich geändert, und die Quelle kann zwischendurch im Portal
        // geändert worden sein. Rechte ändern sich durch einen Transfer nicht („Rechte erneut prüfen“ bleibt verfügbar).
        DataverseService.get(aadHttpClientFactory, plan.source.instanceUrl).invalidateAnalysis(true);
        if (plan.target) {
          DataverseService.get(aadHttpClientFactory, plan.target.instanceUrl).invalidateAnalysis();
        }
        setAnalysisReload(x => x + 1);
      }
    }
  };

  // ------------------------------------------------------------ Render

  const unmanagedAllowed = !(isProd && !props.allowUnmanagedToProduction);

  return (
    <section className={styles.solutionTransfer}>
      <AppHeader
        title={props.title}
        firstName={props.firstName}
        environmentCount={envLoading ? undefined : environments.length}
        environmentHint={envLoading ? undefined : environmentHint(environments.length, envFilterInfo)}
        refreshDisabled={envLoading || running}
        onShowRights={() => setRightsHelpOpen(true)}
        onRefresh={() => loadEnvironments(true)}
      >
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
          {props.diagnosticsMode && props.canManageSite && (
            <PivotItem headerText="Diagnose" itemKey="diagnose" itemIcon="TestBeaker" headerButtonProps={{ 'aria-controls': panelId }} />
          )}
        </Pivot>
      </AppHeader>

      <div className={styles.body} role="tabpanel" id={panelId} aria-labelledby={tabIdOf(tab)}>
        {tab === 'transfer' && (
        <div>
          {envError && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline>
              Umgebungen konnten nicht geladen werden: {envError}
              <br />Prüfe, ob die API-Berechtigungen („PowerApps Service“ und „Dynamics CRM“) im SharePoint Admin Center genehmigt sind.
            </MessageBar>
          )}
          {envLoading ? (
            <Spinner
              label={envProgress ? `Deine Rollen werden geprüft … (${envProgress.done} von ${envProgress.total} Umgebungen)` : 'Umgebungen werden geladen …'}
              styles={{
                root: { marginTop: 24 },
                label: { color: 'var(--pplf-on-page-muted, #5c5c5c)' },
                circle: {
                  borderTopColor: 'var(--pplf-focus-page, #111b42)',
                  borderRightColor: 'var(--pplf-line-page, #e3e6ec)',
                  borderBottomColor: 'var(--pplf-line-page, #e3e6ec)',
                  borderLeftColor: 'var(--pplf-line-page, #e3e6ec)'
                }
              }}
            />
          ) : !kind ? (
            <StartPage
              onSelect={selectKind}
              title={designCtx ? designCtx.design.settings.welcomeTitle : 'Was möchtest du übertragen?'}
              intro={designCtx ? designCtx.design.settings.welcomeText : ''}
              illustrations={!designCtx || designCtx.design.settings.tileStyle === 'bild'}
            />
          ) : (
            <>
              <JourneyBar
                kindLabel={KIND_LABELS[kind].one}
                kindIcon={KIND_ICONS[kind]}
                backDisabled={running || preparing}
                onBack={() => selectKind(undefined)}
                source={source}
                target={target}
                objectName={isObjectMode ? selectedObject?.name : solution?.friendlyname}
                stations={stations}
                showStepper={!!designCtx && designCtx.design.settings.showStepper}
              />
              <Section n={1} id={secId(1)} active={activeSec === 1} status={sourceBlocked ? 'error' : quelleDone ? 'done' : undefined}
                title={kind === 'solution' ? 'Quelle: Umgebung und Solution wählen' : `Quelle: ${KIND_LABELS[kind].one} wählen`}>
                <div className={styles.columns}>
                  <EnvironmentPicker
                    label="Quell-Umgebung"
                    environments={environments}
                    selectedId={source?.id}
                    noAccessIds={noAccessIds}
                    disabled={running || preparing || !!addingMissing}
                    onChange={changeSource}
                  />
                  <div />
                </div>
                <div className={styles.envHelp}>
                  <Link onClick={() => setAddEnvFor('source')} disabled={running || preparing} underline>Umgebung fehlt?</Link>
                </div>
                {source && isObjectMode && kind && (
                  <Stack tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 12 } }}>
                    <ObjectPicker
                      kind={kind}
                      service={DataverseService.get(aadHttpClientFactory, source.instanceUrl)}
                      environmentId={source.id}
                      selectedId={selectedObject?.id}
                      disabled={running || preparing || !!addingMissing}
                      onSelect={selectObject}
                      forceOnlyMine={ownOnly}
                      hiddenPatterns={props.hiddenSolutions || []}
                    />
                    {selectedObject && transferredObjectId === selectedObject.id && !preparedObjectId && (
                      <MessageBar messageBarType={MessageBarType.success} isMultiline>
                        „{selectedObject.name}“ wurde übertragen. Das Ergebnis und was du jetzt noch tun solltest, findest du
                        unten unter „Ausführen“.{' '}
                        <Link onClick={() => { prepare().catch(() => undefined); }} disabled={preparing || running} underline>
                          Noch einmal übertragen (z. B. in eine weitere Umgebung)
                        </Link>
                      </MessageBar>
                    )}
                    {selectedObject && preparedObjectId !== selectedObject.id && transferredObjectId !== selectedObject.id && (
                      <div className={styles.prepareBox}>
                        <Text block>
                          Für die Übertragung legt das Webpart in der Quelle kurz eine <strong>Hilfs-Lösung</strong> „Transfer:{' '}
                          {selectedObject.name}“ an und packt {KIND_LABELS[kind].article} mit allem hinein, was dazugehört
                          (z. B. Verbindungen, Umgebungsvariablen{kind === 'agent' ? ', Themen, Wissen und Aktionen' : ''}).
                          {' '}{kind === 'app' ? 'Die App' : kind === 'agent' ? 'Der Agent' : 'Der Flow'} selbst wird nicht verändert. Die Hilfs-Lösung wird nach dem Transfer (oder
                          bei „Andere Auswahl“) automatisch gelöscht. Findest du sie später trotzdem noch unter „Lösungen“, kannst
                          du sie gefahrlos löschen.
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
                      onSelect={s => { if (!running && !addingMissing) { setSolution(s); } }}
                      hiddenPatterns={props.hiddenSolutions}
                      ownOnly={ownOnly}
                      onRefresh={() => {
                        if (source) {
                          const svc = DataverseService.get(aadHttpClientFactory, source.instanceUrl);
                          svc.invalidateAnalysis();
                          // Rechte nur neu prüfen, wenn sie nicht in Ordnung waren (z. B. Rolle inzwischen vergeben)
                          if (sourceAccess && (sourceAccess.status !== 'ok' || sourceBlocked)) {
                            svc.clearAccessCache();
                            setAccessReload(x => x + 1);
                          }
                        }
                        setSolReload(x => x + 1);
                        setAnalysisReload(x => x + 1);
                      }}
                    />
                  </div>
                )}
              </Section>

              <Section n={2} id={secId(2)} active={activeSec === 2} title="Ziel: Wohin soll kopiert werden?"
                status={isProd && !props.allowProductionTarget && !!target ? 'error' : target ? 'done' : undefined}>
                <div className={styles.columns}>
                  <EnvironmentPicker
                    label="Ziel-Umgebung"
                    environments={environments}
                    selectedId={target?.id}
                    excludeId={source?.id}
                    noAccessIds={noAccessIds}
                    disabled={running || !!addingMissing}
                    onChange={setTarget}
                  />
                  <Stack tokens={{ childrenGap: 6 }} className={styles.alignToField}>
                    {target && solution && analyzing && <Spinner label="Ziel wird geprüft …" labelPosition="right" />}
                    {target && isProd && (
                      <MessageBar messageBarType={MessageBarType.severeWarning}>
                        {targetSkuUnknown
                          ? <>Der Typ der Ziel-Umgebung ist unbekannt – sie wird wie eine <strong>Produktionsumgebung</strong> behandelt.</>
                          : <>Das Ziel ist eine <strong>Produktionsumgebung</strong>.</>}
                      </MessageBar>
                    )}
                  </Stack>
                </div>
                <div className={styles.envHelp}>
                  <Link onClick={() => setAddEnvFor('target')} disabled={running || preparing} underline>Umgebung fehlt?</Link>
                </div>
                {analysisError && (
                  <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
                    Analyse fehlgeschlagen: {analysisError}
                    <br />Du benötigst in beiden Umgebungen die Rolle „System Customizer“ oder „System Administrator“.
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

              {!solution && (
                <Section n={3} id={secId(3)} title="Prüfung: Passt alles?" status={transferDone ? 'done' : undefined}>
                  <p className={styles.placeholderText}>
                    <Icon iconName="ProcessMetaTask" aria-hidden="true" />
                    {transferDone
                      ? 'Für diesen Transfer abgeschlossen. Für eine weitere Übertragung oben „Noch einmal übertragen“ wählen – dann wird neu geprüft.'
                      : isObjectMode
                      ? 'Sobald das Transfer-Paket vorbereitet und ein Ziel gewählt ist, prüft das Webpart hier automatisch Inhalt, Rechte und Verbindungen.'
                      : 'Sobald Solution und Ziel gewählt sind, prüft das Webpart hier automatisch Inhalt, Rechte und Verbindungen.'}
                  </p>
                </Section>
              )}

              {solution && (
                <Section n={3} id={secId(3)} active={activeSec === 3} title="Prüfung: Passt alles?" status={pruefungStatus}>
                  <Stack tokens={{ childrenGap: 16 }}>
                    <CheckOverview tiles={checkTiles} />
                    <MessageBar messageBarType={MessageBarType.info} isMultiline>
                      {isObjectMode && kind ? (
                        <><strong>Übertragen wird {KIND_LABELS[kind].article} mit den Teilen aus dem Transfer-Paket – als Kopie.</strong>{' '}
                        {kind === 'app' ? 'Die App' : kind === 'agent' ? 'Der Agent' : 'Der Flow'} selbst bleibt in der Quelle unverändert;
                        die Hilfs-Lösung wird danach wieder entfernt. Nicht übertragen werden u. a. Daten (Datensätze), SharePoint-Listen, Verbindungen (nur die
                        Verweise darauf) und Freigaben.{' '}</>
                      ) : (
                        <><strong>Übertragen wird nur, was in der Solution enthalten ist – als Kopie.</strong> Die Inhalte in der Quelle bleiben
                        unverändert (außer der Versionsnummer, wenn du sie erhöhst; auf Wunsch wird die Solution selbst danach in der Quelle gelöscht).
                        Nicht übertragen werden u. a. Daten (Datensätze), SharePoint-Listen, Verbindungen (nur die
                        Verweise darauf), Freigaben von Apps und Flows sowie alles, was nicht in der Solution liegt.{' '}</>
                      )}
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

                    <div id={secId(31)}>
                      <h4 className={styles.subsectionTitle}>{isObjectMode ? 'Das kommt mit' : 'Inhalt der Solution'}</h4>
                      <ContentSummary loading={contentLoading} error={contentError} content={content} objectMode={isObjectMode} />
                    </div>

                    <div className={styles.subsection} id={secId(32)}>
                      <h4 className={styles.subsectionTitle}>Vollständigkeit</h4>
                      <DependencyReportView
                        loading={depLoading} error={depError} report={depReport} targetName={target?.displayName} objectMode={isObjectMode}
                        disabled={running || preparing}
                        onAddMissing={() => { addMissingParts().catch(() => undefined); }}
                        addDisabledReason={sourceAccess?.status === 'ok' && sourceAccess.privileges.prvWriteSolution === false
                          ? 'Zum Hinzufügen brauchst du in der Quelle das Recht „Solutions ändern“ (Rolle System Customizer).' : undefined}
                        adding={addingMissing}
                        addResult={addMissingResult}
                        acceptMissing={acceptMissing}
                        onAcceptMissingChange={setAcceptMissing}
                      />
                    </div>

                    <div className={styles.subsection} id={secId(33)}>
                      <div className={styles.subsectionHead}>
                        <h4 className={styles.subsectionTitle}>Deine Rechte</h4>
                        <Link onClick={() => setRightsHelpOpen(true)} underline>Welche Rechte brauche ich?</Link>
                        <Link onClick={recheckAccess} disabled={running || sourceAccessLoading || targetAccessLoading} underline>Rechte erneut prüfen</Link>
                      </div>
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

                    <div className={styles.subsection} id={secId(34)}>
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
                        embeddedConnectors={embeddedConnectors}
                        embeddedError={flowConnError}
                        currentUser={currentUser}
                      />
                    </div>
                  </Stack>
                </Section>
              )}

              <Section n={4} id={secId(4)} active={activeSec === 4} title="Optionen" status={optionenStatus}>
                <div className={styles.columns}>
                  <Stack tokens={{ childrenGap: 10 }}>
                    <OptionCards
                      label={isObjectMode ? 'Im Ziel anlegen als' : 'Exportieren als'}
                      selectedKey={options.managed ? 'managed' : 'unmanaged'}
                      disabled={running}
                      options={(isObjectMode ? [
                        { key: 'unmanaged', icon: 'Edit', title: 'Bearbeitbare Kopie', badge: unmanagedAllowed ? 'Empfohlen' : undefined,
                          text: unmanagedAllowed ? 'Nicht verwaltet – du kannst im Ziel weiterarbeiten. Ideal für Test.' : 'In Produktion nicht erlaubt.',
                          disabled: !unmanagedAllowed },
                        { key: 'managed', icon: 'Lock', title: 'Fertige Version', text: 'Verwaltet und schreibgeschützt – für Produktion.' }
                      ] : [
                        { key: 'unmanaged', icon: 'Edit', title: 'Nicht verwaltet',
                          text: unmanagedAllowed ? 'Im Ziel bearbeitbar – für Entwicklung.' : 'In Produktion nicht erlaubt.', disabled: !unmanagedAllowed },
                        { key: 'managed', icon: 'Lock', title: 'Verwaltet', badge: 'Empfohlen', text: 'Schreibgeschützt im Ziel – für Test und Produktion.' }
                      ]).filter(o => o.key !== 'managed' || !fromDefault)}
                      onChange={k => setOptions({ ...options, managed: k === 'managed' && !fromDefault })}
                    />
                    {fromDefault && (
                      <Text variant="small" className={styles.muted}>
                        Aus der Standardumgebung ist nur eine bearbeitbare Kopie (nicht verwaltet) möglich.
                      </Text>
                    )}
                    {autoManagedHint && !isObjectMode && (
                      <Text variant="small" className={styles.muted}>
                        Für Produktionsumgebungen ist nur „Verwaltet“ erlaubt – es wurde automatisch ausgewählt.
                      </Text>
                    )}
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
                      label="Änderungen dieser Solution vor dem Export veröffentlichen (empfohlen)"
                      checked={options.publishSolution !== false}
                      disabled={running}
                      onChange={(_, c) => setOptions({ ...options, publishSolution: !!c })}
                    />
                    <Text variant="small" className={styles.muted} styles={{ root: { marginTop: -6 } }}>
                      Veröffentlicht die Tabellen (samt Formularen und Ansichten), Webressourcen, Auswahlen und Apps dieser Solution –
                      unveröffentlichte Änderungen kämen sonst nicht mit. Andere Tabellen und Teile der Umgebung bleiben unberührt; offene
                      Änderungen anderer an genau diesen Tabellen werden mitveröffentlicht.
                    </Text>
                    </>)}
                  </Stack>
                  <ImportOptions
                    isObjectMode={isObjectMode}
                    kind={kind}
                    options={options}
                    setOptions={setOptions}
                    running={running}
                    solution={solution}
                    hasTarget={!!target}
                    targetSolution={targetSolution || undefined}
                    autoManagedHint={autoManagedHint}
                    unboundNames={unboundNames}
                    unboundJoined={unboundJoined}
                    connectionsAnchor={`${idBase}-sec34`}
                    moveAvailable={moveAvailable}
                    upgradeCheckView={<UpgradeLossView {...upgradeCheck} accepted={upgradeLossAccepted} onAccept={setUpgradeLossAccepted} />}
                    movePlanView={<MovePlanView plan={move.plan} loading={move.loading} error={move.error}
                      sourceName={source ? source.displayName : ''} onReload={move.reload} />}
                  />
                </div>
              </Section>

              {!solution && (
                <Section n={5} id={secId(5)} title="Werte für das Ziel: Umgebungsvariablen & Verbindungen" status={transferDone ? 'done' : undefined}>
                  <p className={styles.placeholderText}>
                    <Icon iconName="Variable" aria-hidden="true" />
                    {transferDone
                      ? 'Für diesen Transfer übernommen.'
                      : 'Hier legst du fest, welche Werte und Verbindungen im Ziel verwendet werden – sobald die Quelle gewählt ist.'}
                  </p>
                </Section>
              )}

              {solution && (
                <Section n={5} id={secId(5)} active={activeSec === 5} title="Werte für das Ziel: Umgebungsvariablen & Verbindungen"
                  status={werteStatus}>
                  {!target ? (
                    <Text className={styles.muted}>Wähle eine Ziel-Umgebung, um die Werte festzulegen.</Text>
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
                      currentUser={currentUser}
                    />
                  )}
                </Section>
              )}

              <Section n={6} id={secId(6)} active={activeSec === 6} title="Ausführen">
                <div className={[styles.readyPanel, readyDark ? '' : styles.readyLight, readyState === 'error' ? styles.readyError : ''].join(' ')}>
                  {readyDark && readyArt && <div className={styles.readyArt} style={readyArt} aria-hidden="true" />}
                  <div className={styles.readyHead}>
                    <span
                      className={[styles.readyIcon, readyState === 'ok' ? styles.readyIconOk : readyState === 'warn' ? styles.readyIconWarn
                        : readyState === 'error' ? styles.readyIconError : ''].join(' ')}
                      aria-hidden="true"
                    >
                      <Icon iconName={readyState === 'ok' ? 'CheckMark' : readyState === 'warn' ? 'Warning' : readyState === 'error' ? 'Cancel'
                        : running ? 'Sync' : 'Clock'} />
                    </span>
                    <div role="status">
                      <p className={styles.readyTitle}>{readyTitle}</p>
                      {readyText && (
                        <p className={styles.readyText}>
                          {readyText}
                          {readyJump && !running && <> <Link onClick={() => jumpTo(readyJump)} underline className={styles.readyJump}>Ansehen</Link></>}
                        </p>
                      )}
                    </div>
                  </div>
                  <div className={styles.readyActions}>
                    {running ? null : resultCurrent && !resultCurrent.exportOnly ? (
                      <>
                        <PrimaryButton iconProps={{ iconName: 'Home' }} text="Neuen Transfer beginnen" onClick={() => selectKind(undefined)} />
                        {!isObjectMode && canTransfer && (
                          <DefaultButton className={readyDark ? styles.ghostButton : undefined} iconProps={{ iconName: 'Switch' }}
                            text="Noch einmal übertragen" onClick={() => setConfirmOpen('transfer')} />
                        )}
                        {canExport && (
                          <DefaultButton className={readyDark ? styles.ghostButton : undefined} iconProps={{ iconName: 'Download' }}
                            text="Nur exportieren" onClick={() => setConfirmOpen('export')} />
                        )}
                      </>
                    ) : (
                      <>
                        <PrimaryButton
                          iconProps={{ iconName: 'Switch' }}
                          text="Transfer starten"
                          disabled={!canTransfer}
                          onClick={() => setConfirmOpen('transfer')}
                        />
                        <DefaultButton
                          className={readyDark ? styles.ghostButton : undefined}
                          iconProps={{ iconName: 'Download' }}
                          text="Nur exportieren"
                          disabled={!canExport}
                          onClick={() => setConfirmOpen('export')}
                        />
                      </>
                    )}
                    {!running && (target || (resultCurrent && lastTarget)) && (
                      <Link href={targetListUrl(kind, (resultCurrent && lastTarget ? lastTarget : target as IEnvironment).id)} target="_blank" rel="noreferrer" underline>
                        {kind === 'flow' ? 'Flows im Ziel öffnen' : kind === 'app' ? 'Apps im Ziel öffnen' : kind === 'agent' ? 'Agents im Ziel öffnen' : 'Lösungen im Ziel öffnen'}
                      </Link>
                    )}
                  </div>
                </div>
                {steps.length > 0 && (
                  <div style={{ marginTop: 16 }}>
                    <ProgressSection
                      steps={steps}
                      log={log}
                      running={running}
                      result={result}
                      exportFile={exportFile}
                      backupFile={backupFile}
                      sourceBackupFile={sourceBackupFile}
                      cleanup={result?.cleanup}
                      targetSolutionsUrl={lastTarget ? targetListUrl(kind, lastTarget.id) : undefined}
                      nextSteps={result?.nextSteps}
                    />
                  </div>
                )}
              </Section>
            </>
          )}
        </div>
        )}
        {tab === 'diagnose' && props.diagnosticsMode && props.canManageSite && (
          <DiagnosticsView environments={environments} factory={aadHttpClientFactory} powerPlatform={powerPlatform}
            hiddenPatterns={props.hiddenSolutions || []} />
        )}
        {tab === 'history' && (
          <HistoryView logService={logService} listId={props.logListId} refreshToken={historyToken}
            authorId={props.canManageSite ? undefined : props.userSpId} />
        )}
      </div>

      <Dialog
        hidden={!confirmOpen}
        onDismiss={() => { setConfirmOpen(undefined); setProdConfirmed(false); setMoveConfirmed(false); }}
        dialogContentProps={{
          type: DialogType.normal,
          title: confirmOpen === 'export' ? `${kind ? KIND_LABELS[kind].one : 'Solution'} exportieren?` : 'Transfer starten?'
        }}
        minWidth={460}
        modalProps={{ layerProps }}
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
                {isObjectMode
                  ? <Text><strong>Im Ziel als:</strong> {options.managed ? 'schreibgeschützte Version' : 'bearbeitbare Kopie'}</Text>
                  : <Text><strong>Typ:</strong> {options.managed ? 'verwaltet' : 'nicht verwaltet'}{options.upgrade ? ', Upgrade' : ''}</Text>}
                {isObjectMode && targetSolution && kind && (
                  <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                    Achtung: {KIND_LABELS[kind].one} wurde schon einmal nach „{target.displayName}“ übertragen. Die Kopie dort wird
                    ersetzt – Änderungen, die direkt im Ziel gemacht wurden, gehen dabei verloren.
                  </MessageBar>
                )}
                {!options.managed && !(isObjectMode && !content?.hasTables) && (
                  <Text variant="small" className={styles.muted}>
                    Hinweis: Dabei werden in „{target.displayName}“ auch noch nicht veröffentlichte Änderungen von Kolleginnen und
                    Kollegen (z. B. an Tabellen oder Formularen) veröffentlicht. Arbeitet dort gerade jemand, sprich dich kurz ab.
                  </Text>
                )}
                {moveActive && (
                  <MoveConfirm plan={move.plan} sourceName={source.displayName} managed={options.managed}
                    confirmed={moveConfirmed} onChange={setMoveConfirmed} />
                )}
                {checksPending && <Text variant="small" className={styles.muted}>Prüfungen laufen noch …</Text>}
                {issues.filter(i => i.level !== 'info').map((i, idx) => (
                  <MessageBar key={idx} messageBarType={i.level === 'error' ? MessageBarType.error : MessageBarType.warning} isMultiline>{i.text}</MessageBar>
                ))}
                {isProd && (
                  <Checkbox
                    label={targetSkuUnknown
                      ? `Ich bestätige den Import in "${target.displayName}" (Typ unbekannt – möglicherweise Produktion).`
                      : `Ich bestätige den Import in die Produktionsumgebung "${target.displayName}".`}
                    checked={prodConfirmed}
                    onChange={(_, c) => setProdConfirmed(!!c)}
                  />
                )}
              </>
            )}
            {confirmOpen === 'export' && (
              <Text variant="small" className={styles.muted}>
                {isObjectMode && kind ? `${KIND_LABELS[kind].one} wird mit allen benötigten Teilen exportiert` : 'Die Solution wird exportiert'} und steht danach zum Download bereit.
              </Text>
            )}
          </Stack>
        )}
        <DialogFooter>
          <PrimaryButton
            text={confirmOpen === 'export' ? 'Exportieren' : 'Starten'}
            disabled={confirmOpen === 'export' ? !canExport : (!canTransfer || (isProd && !prodConfirmed) || (moveActive && (!moveConfirmed || !move.plan)))}
            onClick={() => { start(confirmOpen === 'export').catch(() => undefined); }}
          />
          <DefaultButton text="Abbrechen" onClick={() => { setConfirmOpen(undefined); setProdConfirmed(false); setMoveConfirmed(false); }} />
        </DialogFooter>
      </Dialog>

      <RightsHelpPanel isOpen={rightsHelpOpen} helpUrl={props.helpUrl} onDismiss={() => setRightsHelpOpen(false)} />
      <AddEnvironmentDialog
        hidden={!addEnvFor}
        factory={aadHttpClientFactory}
        loadSuggestions={() => Promise.resolve({ environments: uncheckedEnvs.filter(u => !environments.some(e => e.id.toLowerCase() === u.id.toLowerCase())) })}
        onDismiss={() => setAddEnvFor(undefined)}
        onAdded={env => {
          powerPlatform.addManualEnvironment(env);
          setEnvironments(list => list.some(e => e.id.toLowerCase() === env.id.toLowerCase())
            ? list
            : [...list, env].sort((a, b) => a.displayName.localeCompare(b.displayName, 'de')));
          const existing = environments.find(e => e.id.toLowerCase() === env.id.toLowerCase()) || env;
          if (addEnvFor === 'source') {
            changeSource(existing);
          } else if (addEnvFor === 'target' && (!source || source.id !== existing.id)) {
            setTarget(existing);
          }
          setAddEnvFor(undefined);
        }}
      />
    </section>
  );
};

/** Fängt unerwartete Fehler ab: lieber eine klare Meldung als ein leeres Webpart. */
class AppErrorBoundary extends React.Component<{ children?: React.ReactNode }, { error?: string }> {
  public state: { error?: string } = {};

  public static getDerivedStateFromError(e: unknown): { error: string } {
    return { error: errorMessage(e) };
  }

  public render(): React.ReactNode {
    if (this.state.error) {
      return (
        <div style={{ padding: 16 }}>
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            Das Webpart konnte nicht angezeigt werden: {this.state.error}. Bitte die Seite neu laden. Bleibt der Fehler,
            die Webpart-Einstellungen prüfen (z. B. Design-Vorlage „ÖBB Standard“ wählen).
          </MessageBar>
        </div>
      );
    }
    return this.props.children;
  }
}

/**
 * Wurzel mit dem Design aus den Webpart-Einstellungen. Theme und CSS-Variablen gelten nur für dieses Webpart
 * (auch für seine Dialoge/Panels), nicht für die restliche SharePoint-Seite.
 */
const SolutionTransfer: React.FC<ISolutionTransferProps> = (props) => {
  const designKey = JSON.stringify(props.design || {});
  const design = React.useMemo(() => resolveDesignSafe(JSON.parse(designKey)), [designKey]);
  const scopeClass = scopeClassFor(props.instanceId);
  const ctx = React.useMemo(() => ({ design, scopeClass }), [design, scopeClass]);
  const pageArt = React.useMemo(() => {
    const st = design.settings;
    const art = backgroundStyle(st.pageImage, { base: st.pageColor, line: design.darkPage ? '#FFFFFF' : st.accentColor, accent: st.primaryColor });
    if (art && isCustomImage(st.pageImage)) {
      // Eigene Fotos: Schleier in Seitenfarbe darüber, damit Texte direkt auf der Seite (Überschrift, Hinweise)
      // mit der aus der Seitenfarbe berechneten Textfarbe lesbar bleiben
      const veil = rgba(st.pageColor, 0.8);
      return { ...art, backgroundImage: `linear-gradient(${veil}, ${veil}), ${art.backgroundImage}`, backgroundAttachment: 'fixed' };
    }
    return art;
  }, [design]);
  return (
    <DesignContext.Provider value={ctx}>
      <ThemeProvider theme={design.theme} applyTo="none" className={`${styles.root} ${scopeClass}`}>
        <DesignStyle scopeClass={scopeClass} vars={design.vars} />
        {pageArt && (
          <div
            className={isCustomImage(design.settings.pageImage) ? styles.pageArt : `${styles.pageArt} ${styles.pageArtMotif}`}
            style={pageArt}
            aria-hidden="true"
          />
        )}
        <AppErrorBoundary>
          <SolutionTransferApp {...props} />
        </AppErrorBoundary>
      </ThemeProvider>
    </DesignContext.Provider>
  );
};

export default SolutionTransfer;
