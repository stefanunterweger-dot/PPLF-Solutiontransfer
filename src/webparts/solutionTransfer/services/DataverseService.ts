import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IAccessCheck, IConnectionReference, IEnvironmentVariable, ISolution, ISolutionContent, ITransferObject } from '../models/types';
import { ApiError, chunk, delay, isApiError, odataString, requestJson } from './http';
import { pageHidden, pollDelayMs, PromiseCache } from './throttle';
import { IFlowConnectionInfo, parseFlowConnections } from './flowConnections';
import { isHiddenSolution, odataExclusion, serverPrefixes } from './solutionFilter';
import { buildPublishXml, cleanPublishTargets, hasPublishTargets, IPublishTargets } from './publishXml';
import { isIgnorableSolution } from './movePlan';

interface IODataList<T> {
  value: T[];
  '@odata.nextLink'?: string;
}

interface IRawSolution {
  solutionid: string;
  uniquename: string;
  friendlyname: string;
  version: string;
  ismanaged: boolean;
  modifiedon?: string;
  installedon?: string;
  description?: string;
  publisherid?: { friendlyname?: string };
}

interface IAsyncOperation {
  statecode: number;
  statuscode: number;
  message?: string;
  friendlymessage?: string;
}

interface IRawEnvVarDef {
  environmentvariabledefinitionid: string;
  schemaname: string;
  displayname?: string;
  type: number;
  defaultvalue?: string;
  environmentvariabledefinition_environmentvariablevalue?: { value?: string }[];
}

interface IRawConnRef {
  connectionreferenceid: string;
  connectionreferencelogicalname: string;
  connectionreferencedisplayname?: string;
  connectorid?: string;
  connectionid?: string;
}

export interface IAsyncResult {
  succeeded: boolean;
  message: string;
}

/** Roh-Datensatz aus RetrieveMissingDependencies (Tabelle dependency). */
export interface IRawDependency {
  requiredcomponentobjectid: string;
  requiredcomponenttype: number;
  requiredcomponentparentid?: string;
  requiredcomponentbasesolutionid?: string;
  dependentcomponentobjectid: string;
  dependentcomponenttype: number;
  dependentcomponentparentid?: string;
}

export interface IStageResult {
  ok: boolean;
  missing: string[];
  validationErrors: string[];
  /** Kennung des im Ziel bereitgestellten Pakets – Import ohne erneuten Upload */
  uploadId?: string;
}

export interface IOrganizationInfo {
  environmentId: string;
  friendlyName: string;
  uniqueName: string;
  /** Organisationstyp (z. B. Customer = Produktion, CustomerTest = Sandbox) */
  organizationType?: number | string;
}

export interface IImportFailure {
  component: string;
  error: string;
}

/** Fortschritts-Callback: Text + optional Prozent (0–100). */
export type ProgressCallback = (text: string, percent?: number) => void;

const ASYNC_TIMEOUT_MS = 90 * 60 * 1000;
/** Quell-Analyse (Inhalt, Variablen, Verbindungsreferenzen, Abhängigkeiten) so lange wiederverwenden */
const ANALYSIS_TTL_MS = 5 * 60 * 1000;
/** Höchstens so viele Namen je Komponententyp auflösen (Anzeige) */
const MAX_NAMES_PER_TYPE = 60;
const SYSTEM_SOLUTIONS = ['Default', 'Active', 'Basic', 'Cr', 'System'];


/** componenttype → [Mehrzahl, Einzahl] */
const COMPONENT_TYPES: Record<number, [string, string]> = {
  1: ['Tabellen', 'Tabelle'],
  2: ['Spalten', 'Spalte'],
  3: ['Beziehungen', 'Beziehung'],
  9: ['Auswahlen (Optionssätze)', 'Auswahl'],
  10: ['Beziehungen', 'Beziehung'],
  14: ['Schlüssel', 'Schlüssel'],
  20: ['Sicherheitsrollen', 'Sicherheitsrolle'],
  26: ['Ansichten', 'Ansicht'],
  36: ['E-Mail-Vorlagen', 'E-Mail-Vorlage'],
  59: ['Diagramme', 'Diagramm'],
  60: ['Formulare', 'Formular'],
  61: ['Webressourcen', 'Webressource'],
  62: ['Siteübersichten', 'Siteübersicht'],
  66: ['Benutzerdefinierte Steuerelemente', 'Benutzerdefiniertes Steuerelement'],
  70: ['Feldsicherheitsprofile', 'Feldsicherheitsprofil'],
  80: ['Model-driven Apps', 'Model-driven App'],
  90: ['Plug-in-Typen', 'Plug-in-Typ'],
  91: ['Plug-in-Assemblies', 'Plug-in-Assembly'],
  92: ['Plug-in-Schritte', 'Plug-in-Schritt'],
  93: ['Plug-in-Schritt-Images', 'Plug-in-Schritt-Image'],
  95: ['Dienstendpunkte', 'Dienstendpunkt'],
  150: ['Routing-Regeln', 'Routing-Regel'],
  300: ['Canvas-Apps', 'Canvas-App'],
  371: ['Connectoren', 'Connector'],
  372: ['Connectoren', 'Connector'],
  380: ['Umgebungsvariablen', 'Umgebungsvariable'],
  381: ['Umgebungsvariablen-Werte', 'Umgebungsvariablen-Wert'],
  400: ['KI-Projekttypen', 'KI-Projekttyp'],
  401: ['KI-Projekte', 'KI-Projekt'],
  402: ['KI-Konfigurationen', 'KI-Konfiguration']
};

/** workflow.category → Gruppe */
const WORKFLOW_CATEGORIES: Record<number, { key: string; label: string }> = {
  0: { key: 'wf0', label: 'Klassische Workflows' },
  1: { key: 'wf1', label: 'Dialoge' },
  2: { key: 'wf2', label: 'Geschäftsregeln' },
  3: { key: 'wf3', label: 'Aktionen' },
  4: { key: 'wf4', label: 'Geschäftsprozessflüsse' },
  5: { key: 'flow', label: 'Cloud-Flows' },
  6: { key: 'desktopflow', label: 'Desktop-Flows' }
};

/**
 * Dataverse-Web-API eines Environments (im Kontext des angemeldeten Benutzers).
 */
export class DataverseService {
  private static _instances = new Map<string, DataverseService>();

  public readonly instanceUrl: string;
  private readonly _api: string;
  private readonly _clientPromise: Promise<AadHttpClient>;
  /** Zwischenspeicher der Quell-Analyse (5 Minuten; „Neu laden“ leert ihn) */
  private readonly _analysis = new PromiseCache(ANALYSIS_TTL_MS);
  /** Anzeigenamen von Komponenten für die ganze Sitzung (Schlüssel: Typ|ID) */
  private readonly _names = new Map<string, string>();
  private _publisherId: Promise<string> | undefined;
  private _staleCleanupDone = false;

  public static get(factory: AadHttpClientFactory, instanceUrl: string): DataverseService {
    const key = instanceUrl.toLowerCase().replace(/\/+$/, '');
    let svc = DataverseService._instances.get(key);
    if (!svc) {
      svc = new DataverseService(factory, key);
      DataverseService._instances.set(key, svc);
    }
    return svc;
  }

  private constructor(factory: AadHttpClientFactory, instanceUrl: string) {
    this.instanceUrl = instanceUrl;
    this._api = `${instanceUrl}/api/data/v9.2/`;
    this._clientPromise = factory.getClient(instanceUrl);
  }

  // ---------------------------------------------------------------- Solutions

  /** Alle sichtbaren Solutions (ohne System-Solutions). */
  /**
   * Solutions der Umgebung. `hiddenPatterns`: ausgeblendete eindeutige Namen (Einstellung „Ausgeblendete Solutions“) –
   * Muster der Form „Name*“ werden schon beim Abruf ausgeschlossen (weniger Daten), alle übrigen im Browser.
   */
  public getSolutions(onlyUnmanaged: boolean, hiddenPatterns: string[] = [], createdBy?: string): Promise<ISolution[]> {
    return this._analysis.get(`list|${onlyUnmanaged}|${hiddenPatterns.join(',').toLowerCase()}|${(createdBy || '').toLowerCase()}`,
      () => this._loadSolutions(onlyUnmanaged, hiddenPatterns, createdBy));
  }

  /** Solutions, die die angemeldete Person angelegt hat (Ersteller) – z. B. für die Standardumgebung. */
  public async getMySolutions(onlyUnmanaged: boolean, hiddenPatterns: string[] = []): Promise<ISolution[]> {
    let me: string;
    try {
      me = await this.getUserId();
    } catch (e) {
      throw new Error(`Dein Benutzer konnte in dieser Umgebung nicht ermittelt werden (${e instanceof Error ? e.message : String(e)}).`);
    }
    return this.getSolutions(onlyUnmanaged, hiddenPatterns, me);
  }

  /**
   * Zwischengespeicherte Analyse-Daten verwerfen (Solution-Liste, Inhalt, Variablen, Verbindungsreferenzen,
   * Abhängigkeiten). Für „Neu laden“ und nach dem Vorbereiten eines Transfer-Pakets.
   */
  public invalidateAnalysis(keepObjectLists: boolean = false): void {
    if (!keepObjectLists) {
      this._analysis.clear();
      return;
    }
    ['list|', 'vars|', 'refs|', 'content|', 'deps|', 'x|', 'flowconn|'].forEach(p => this._analysis.clear(p));
  }

  /** Flow-, App- und Agent-Listen sowie Flow-Verbindungen neu laden (Knopf „Liste neu laden“). */
  public invalidateObjectLists(): void {
    this._analysis.clear('obj|');
    this._analysis.clear('flowconn|');
  }

  /** Rechte-Zwischenspeicher aller bekannten Umgebungen leeren (z. B. bei „Umgebungen neu laden“). */
  public static clearAllAccessCaches(): void {
    DataverseService._instances.forEach(s => s.clearAccessCache());
  }

  /** Nur die zwischengespeicherte Solution-Liste verwerfen (z. B. nach dem Erhöhen der Version). */
  public invalidateSolutionList(): void {
    this._analysis.clear('list|');
  }

  /** Ergebnis einer Analyse der Quelle für 5 Minuten wiederverwenden (z. B. beim Wechsel des Ziels). */
  public cachedAnalysis<T>(key: string, load: () => Promise<T>): Promise<T> {
    return this._analysis.get(`x|${key}`, load);
  }

  /** Eine mit cachedAnalysis gemerkte Analyse verwerfen (Schlüssel bzw. Schlüssel-Anfang). */
  public invalidateCached(keyPrefix: string): void {
    this._analysis.clear(`x|${keyPrefix}`);
  }

  private async _loadSolutions(onlyUnmanaged: boolean, hiddenPatterns: string[], createdBy?: string): Promise<ISolution[]> {
    let filter = 'isvisible eq true';
    if (onlyUnmanaged) {
      filter += ' and ismanaged eq false';
    }
    if (createdBy) {
      if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(createdBy)) {
        throw new Error('Ungültige Benutzer-ID.');
      }
      filter += ` and _createdby_value eq ${createdBy}`;
    }
    filter += odataExclusion(serverPrefixes(hiddenPatterns));
    const raw = await this._getAll<IRawSolution>(
      `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged,modifiedon,installedon,description` +
      `&$expand=publisherid($select=friendlyname)&$filter=${encodeURIComponent(filter)}&$orderby=friendlyname`);
    return raw
      .filter(s => SYSTEM_SOLUTIONS.indexOf(s.uniquename) < 0 && !isHiddenSolution(s.uniquename, hiddenPatterns))
      .map(DataverseService._mapSolution);
  }

  public async getSolutionByUniqueName(uniqueName: string): Promise<ISolution | undefined> {
    const raw = await this._get<IODataList<IRawSolution>>(
      `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged,modifiedon,installedon,description` +
      `&$expand=publisherid($select=friendlyname)&$filter=${encodeURIComponent(`uniquename eq ${odataString(uniqueName)}`)}`);
    return raw.value.length > 0 ? DataverseService._mapSolution(raw.value[0]) : undefined;
  }

  public async setSolutionVersion(solutionId: string, version: string): Promise<void> {
    await requestJson(await this._clientPromise, 'PATCH', `${this._api}solutions(${solutionId})`, { version });
  }

  /**
   * Veröffentlicht alle Anpassungen. Bevorzugt PublishAllXmlAsync (kein Timeout des synchronen Requests in
   * großen Environments), Rückfall auf PublishAllXml, wenn die Action unbekannt ist.
   */
  public async publishAll(onProgress?: ProgressCallback): Promise<void> {
    let started: { AsyncOperationId?: string } | undefined;
    try {
      started = await this._post<{ AsyncOperationId?: string }>('PublishAllXmlAsync', {});
    } catch (e) {
      if (!DataverseService._isUnknownAction(e)) {
        throw e;
      }
    }
    if (!started || !started.AsyncOperationId) {
      await this._post('PublishAllXml', {});
      return;
    }
    const result = await this.waitForAsyncOperation(started.AsyncOperationId, onProgress || (() => undefined), 'Veröffentlichen');
    if (!result.succeeded) {
      throw new Error(`Veröffentlichen fehlgeschlagen: ${result.message}`);
    }
  }

  // ------------------------------------------- Umgebungsvariablen / Verbindungsreferenzen

  /** Umgebungsvariablen einer Solution inkl. aktuellem Wert. */
  public getSolutionEnvironmentVariables(solutionId: string): Promise<IEnvironmentVariable[]> {
    return this._analysis.get(`vars|${solutionId}`, () => this._loadSolutionEnvironmentVariables(solutionId));
  }

  private async _loadSolutionEnvironmentVariables(solutionId: string): Promise<IEnvironmentVariable[]> {
    const ids = await this._getSolutionComponentIds(solutionId, 380);
    const result: IEnvironmentVariable[] = [];
    for (const part of chunk(ids, 40)) {
      const filter = part.map(id => `environmentvariabledefinitionid eq ${id}`).join(' or ');
      const defs = await this._getAll<IRawEnvVarDef>(
        `environmentvariabledefinitions?$select=environmentvariabledefinitionid,schemaname,displayname,type,defaultvalue` +
        `&$expand=environmentvariabledefinition_environmentvariablevalue($select=value)&$filter=${encodeURIComponent(filter)}`);
      result.push(...defs.map(DataverseService._mapEnvVar));
    }
    return result.sort((a, b) => a.displayname.localeCompare(b.displayname, 'de'));
  }

  /** Aktuelle Werte von Umgebungsvariablen (per Schemaname) – z. B. im Ziel-Environment. */
  public async getEnvironmentVariableValues(schemaNames: string[]): Promise<Map<string, IEnvironmentVariable>> {
    const map = new Map<string, IEnvironmentVariable>();
    for (const part of chunk(schemaNames, 25)) {
      const filter = part.map(n => `schemaname eq ${odataString(n)}`).join(' or ');
      const defs = await this._getAll<IRawEnvVarDef>(
        `environmentvariabledefinitions?$select=environmentvariabledefinitionid,schemaname,displayname,type,defaultvalue` +
        `&$expand=environmentvariabledefinition_environmentvariablevalue($select=value)&$filter=${encodeURIComponent(filter)}`);
      defs.forEach(d => map.set(d.schemaname.toLowerCase(), DataverseService._mapEnvVar(d)));
    }
    return map;
  }

  /** Verbindungsreferenzen einer Solution. */
  public getSolutionConnectionReferences(solutionId: string): Promise<IConnectionReference[]> {
    return this._analysis.get(`refs|${solutionId}`, () => this._loadSolutionConnectionReferences(solutionId));
  }

  private async _loadSolutionConnectionReferences(solutionId: string): Promise<IConnectionReference[]> {
    const typeCode = await this.getEntityTypeCode('connectionreference');
    if (typeCode === undefined) {
      // Nicht still „keine Verbindungen nötig“ melden – das wäre eine falsche Entwarnung
      throw new Error('Die Verbindungsreferenzen konnten nicht gelesen werden (Tabellen-Information nicht abrufbar). Bitte später erneut versuchen.');
    }
    const ids = await this._getSolutionComponentIds(solutionId, typeCode);
    const result: IConnectionReference[] = [];
    for (const part of chunk(ids, 40)) {
      const filter = part.map(id => `connectionreferenceid eq ${id}`).join(' or ');
      const refs = await this._getAll<IRawConnRef>(
        `connectionreferences?$select=connectionreferenceid,connectionreferencelogicalname,connectionreferencedisplayname,connectorid,connectionid` +
        `&$filter=${encodeURIComponent(filter)}`);
      result.push(...refs.map(r => ({
        logicalName: r.connectionreferencelogicalname,
        displayName: r.connectionreferencedisplayname || r.connectionreferencelogicalname,
        connectorId: r.connectorid || '',
        sourceConnectionId: r.connectionid || undefined
      })));
    }
    return result.sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));
  }

  /** Bestehende Bindungen von Verbindungsreferenzen (per logischem Namen). */
  public async getConnectionReferenceBindings(logicalNames: string[]): Promise<Map<string, string>> {
    const map = new Map<string, string>();
    for (const part of chunk(logicalNames, 25)) {
      const filter = part.map(n => `connectionreferencelogicalname eq ${odataString(n)}`).join(' or ');
      const refs = await this._getAll<IRawConnRef>(
        `connectionreferences?$select=connectionreferenceid,connectionreferencelogicalname,connectionid&$filter=${encodeURIComponent(filter)}`);
      refs.forEach(r => {
        if (r.connectionid) {
          map.set(r.connectionreferencelogicalname.toLowerCase(), r.connectionid);
        }
      });
    }
    return map;
  }

  // ---------------------------------------------------------------- Export

  /**
   * Exportiert eine Solution. Bevorzugt ExportSolutionAsync (kein 2-Minuten-Timeout),
   * fällt bei älteren Environments auf ExportSolution zurück.
   */
  public async exportSolution(uniqueName: string, managed: boolean, onProgress: ProgressCallback): Promise<string> {
    try {
      const started = await this._post<{ AsyncOperationId: string; ExportJobId: string }>(
        'ExportSolutionAsync', { SolutionName: uniqueName, Managed: managed });
      onProgress('Export läuft (asynchron) …');
      const result = await this.waitForAsyncOperation(started.AsyncOperationId, onProgress, 'Export');
      if (!result.succeeded) {
        throw new Error(`Export fehlgeschlagen: ${result.message}`);
      }
      const data = await this._post<{ ExportSolutionFile: string }>(
        'DownloadSolutionExportData', { ExportJobId: started.ExportJobId });
      return data.ExportSolutionFile;
    } catch (e) {
      if (!DataverseService._isUnknownAction(e)) {
        throw e;
      }
      onProgress('Export läuft (synchron) …');
      const data = await this._post<{ ExportSolutionFile: string }>(
        'ExportSolution', { SolutionName: uniqueName, Managed: managed });
      return data.ExportSolutionFile;
    }
  }

  // ---------------------------------------------------------------- Import

  public async importSolutionAsync(
    customizationFile: string,
    options: { overwriteUnmanaged: boolean; publishWorkflows: boolean; holdingSolution: boolean },
    componentParameters: unknown[],
    stageSolutionUploadId?: string
  ): Promise<{ asyncOperationId: string; importJobId: string }> {
    const build = (useUploadId: boolean): Record<string, unknown> => {
      const body: Record<string, unknown> = {
        OverwriteUnmanagedCustomizations: options.overwriteUnmanaged,
        PublishWorkflows: options.publishWorkflows,
        HoldingSolution: options.holdingSolution,
        SkipProductUpdateDependencies: false,
        ConvertToManaged: false
      };
      if (useUploadId && stageSolutionUploadId) {
        // Paket wurde per StageSolution bereits hochgeladen – nicht erneut senden
        body.SolutionParameters = { StageSolutionUploadId: stageSolutionUploadId };
      } else {
        body.CustomizationFile = customizationFile;
      }
      if (componentParameters.length > 0) {
        body.ComponentParameters = componentParameters;
      }
      return body;
    };
    let result: { AsyncOperationId: string; ImportJobKey: string };
    try {
      result = await this._post<{ AsyncOperationId: string; ImportJobKey: string }>('ImportSolutionAsync', build(true));
    } catch (e) {
      // Wird die Upload-ID nicht akzeptiert, mit der Datei erneut versuchen
      if (!stageSolutionUploadId || !isApiError(e) || e.status !== 400) {
        throw e;
      }
      result = await this._post<{ AsyncOperationId: string; ImportJobKey: string }>('ImportSolutionAsync', build(false));
    }
    return { asyncOperationId: result.AsyncOperationId, importJobId: result.ImportJobKey };
  }

  /** Wendet ein Upgrade an (Holding-Solution übernehmen, alte Version entfernen). */
  public async deleteAndPromote(uniqueName: string, onProgress: ProgressCallback): Promise<void> {
    try {
      const started = await this._post<{ AsyncOperationId: string }>('DeleteAndPromoteAsync', { UniqueName: uniqueName });
      const result = await this.waitForAsyncOperation(started.AsyncOperationId, onProgress, 'Upgrade');
      if (!result.succeeded) {
        throw new Error(`Upgrade fehlgeschlagen: ${result.message}`);
      }
    } catch (e) {
      if (!DataverseService._isUnknownAction(e)) {
        throw e;
      }
      onProgress('Upgrade läuft (synchron) …');
      await this._post('DeleteAndPromote', { UniqueName: uniqueName });
    }
  }

  public async getImportProgress(importJobId: string): Promise<number | undefined> {
    try {
      const job = await this._get<{ progress?: number }>(`importjobs(${importJobId})?$select=progress`);
      return typeof job.progress === 'number' ? job.progress : undefined;
    } catch {
      return undefined;
    }
  }

  /**
   * Liest fehlgeschlagene Komponenten und fehlende Abhängigkeiten aus dem Import-Job.
   * @param strict Lesefehler weiterwerfen statt „keine Fehler“ zu melden (z. B. bevor in der Quelle gelöscht wird)
   */
  public async getImportFailures(importJobId: string, strict: boolean = false): Promise<IImportFailure[]> {
    try {
      const job = await this._get<{ data?: string }>(`importjobs(${importJobId})?$select=data`);
      if (!job.data) {
        return [];
      }
      const doc = new DOMParser().parseFromString(job.data, 'text/xml');
      const failures: IImportFailure[] = [];
      const results = doc.getElementsByTagName('result');
      for (let i = 0; i < results.length && failures.length < 50; i++) {
        const r = results[i];
        if ((r.getAttribute('result') || '').toLowerCase() !== 'failure') {
          continue;
        }
        const parent = r.parentElement;
        const component = parent
          ? `${parent.tagName}: ${parent.getAttribute('LocalizedName') || parent.getAttribute('name') || parent.getAttribute('id') || ''}`
          : 'Komponente';
        failures.push({ component, error: r.getAttribute('errortext') || r.getAttribute('errorcode') || 'Unbekannter Fehler' });
      }
      const missing = doc.getElementsByTagName('missingdependency');
      for (let i = 0; i < missing.length && failures.length < 100; i++) {
        const required = missing[i].getElementsByTagName('required')[0];
        const dependent = missing[i].getElementsByTagName('dependent')[0];
        if (required) {
          const reqName = required.getAttribute('displayName') || required.getAttribute('schemaName') || required.getAttribute('id') || '';
          const reqSolution = required.getAttribute('solution') || '';
          const depName = dependent ? (dependent.getAttribute('displayName') || dependent.getAttribute('schemaName') || '') : '';
          failures.push({
            component: `Fehlende Abhängigkeit: ${reqName}${reqSolution ? ` (Solution ${reqSolution})` : ''}`,
            error: depName ? `benötigt von ${depName}` : 'fehlt im Ziel-Environment'
          });
        }
      }
      return failures;
    } catch (e) {
      if (strict) {
        throw e;
      }
      return [];
    }
  }

  // ---------------------------------------------------------------- Async-Operationen

  public async waitForAsyncOperation(
    asyncOperationId: string,
    onProgress: ProgressCallback,
    label: string,
    importJobId?: string
  ): Promise<IAsyncResult> {
    const started = Date.now();
    let tick = 0;
    let lastPercent: number | undefined;
    while (Date.now() - started < ASYNC_TIMEOUT_MS) {
      // Gestaffelt: 5 s in der ersten Minute, dann seltener; im verborgenen Tab höchstens alle 30 s
      await delay(pollDelayMs(Date.now() - started, pageHidden()));
      tick++;
      let op: IAsyncOperation;
      try {
        op = await this._get<IAsyncOperation>(
          `asyncoperations(${asyncOperationId})?$select=statecode,statuscode,message,friendlymessage`);
      } catch (e) {
        // Kurzzeitige Fehler (429/5xx) tolerieren – requestJson hat bereits mit Retry-After wiederholt
        const err = e as ApiError;
        if (isApiError(err) && (err.status === 429 || err.status >= 500)) {
          continue;
        }
        throw e;
      }
      const minutes = Math.floor((Date.now() - started) / 60000);
      const seconds = Math.floor(((Date.now() - started) % 60000) / 1000);
      const elapsed = `${minutes}:${(seconds < 10 ? '0' : '') + seconds} min`;
      if (op.statecode === 3) {
        const succeeded = op.statuscode === 30;
        return { succeeded, message: op.friendlymessage || op.message || (succeeded ? 'OK' : `Status ${op.statuscode}`) };
      }
      // Fortschritt nur bei jeder dritten Abfrage lesen (spart Aufrufe, Anzeige bleibt aktuell genug)
      if (importJobId && tick % 3 === 1) {
        lastPercent = await this.getImportProgress(importJobId);
      }
      const percent = lastPercent;
      onProgress(`${label} läuft … (${elapsed}${percent !== undefined ? `, ${Math.round(percent)} %` : ''})`, percent);
    }
    return { succeeded: false, message: `${label}: Zeitüberschreitung nach ${ASYNC_TIMEOUT_MS / 60000} Minuten. Bitte im Maker-Portal unter "Solutions > Verlauf" prüfen.` };
  }


  // ---------------------------------------------------------------- Rechteprüfung

  private _accessCache = new Map<string, Promise<IAccessCheck>>();

  /**
   * Prüft, ob der angemeldete Benutzer die angegebenen Privilegien in diesem Environment hat.
   * 1) WhoAmI (löst bei Entra-Gruppen-Teams die Just-in-time-Anlage des Benutzers aus),
   * 2) accessmode lesen (≠ 0 = eingeschränkter Zugriff),
   * 3) RetrieveUserSetOfPrivilegesByNames (zählt auch Rollen aus Teams/Entra-Gruppen-Teams),
   *    Rückfall: einzelne RetrieveUserPrivilegeByPrivilegeName-Aufrufe.
   * Ergebnis wird pro Sitzung gecacht.
   */
  public checkAccess(privilegeNames: string[]): Promise<IAccessCheck> {
    const key = privilegeNames.slice().sort().join('|');
    let p = this._accessCache.get(key);
    if (!p) {
      p = this._checkAccess(privilegeNames);
      this._accessCache.set(key, p);
      p.then(r => { if (r.status === 'error') { this._accessCache.delete(key); } }, () => this._accessCache.delete(key));
    }
    return p;
  }

  public clearAccessCache(): void {
    this._accessCache.clear();
  }

  /**
   * Schlanke Prüfung für die Umgebungsliste: Hat die Person „Anpassungen exportieren“ und „importieren“
   * (System Administrator/System Customizer)? Zwei Aufrufe (WhoAmI, gecacht + eine Sammelabfrage), ohne accessmode und
   * ohne Einzel-Rückfall. Liegt schon eine vollständige Rechteprüfung dieser Sitzung vor, wird diese genutzt.
   */
  public checkCustomizerAccess(): Promise<IAccessCheck> {
    const names = ['prvExportCustomization', 'prvImportCustomization'];
    let full: Promise<IAccessCheck> | undefined;
    this._accessCache.forEach((p, key) => {
      if (!full && key.indexOf('prvExportCustomization') >= 0 && key.indexOf('prvImportCustomization') >= 0) {
        full = p;
      }
    });
    if (full) {
      return full;
    }
    let p = this._accessCache.get('lean');
    if (!p) {
      p = this._checkCustomizerAccess(names);
      this._accessCache.set('lean', p);
      p.then(r => { if (r.status === 'error') { this._accessCache.delete('lean'); } }, () => this._accessCache.delete('lean'));
    }
    return p;
  }

  private async _checkCustomizerAccess(names: string[]): Promise<IAccessCheck> {
    const privileges: Record<string, boolean | undefined> = {};
    let userId: string;
    try {
      userId = await this.getUserId();
    } catch (e) {
      const err = e as ApiError;
      if (isApiError(err) && (err.status === 401 || err.status === 403 || (err.code || '').toLowerCase() === '0x80072560')) {
        return { status: 'noAccess', message: 'Kein Zugriff', privileges };
      }
      return { status: 'error', message: err && err.message ? err.message : String(e), privileges };
    }
    try {
      const alias = encodeURIComponent(JSON.stringify(names));
      const res = await this._get<{ RolePrivileges?: { PrivilegeName?: string }[] }>(
        `systemusers(${userId})/Microsoft.Dynamics.CRM.RetrieveUserSetOfPrivilegesByNames(PrivilegeNames=@p1)?@p1=${alias}`);
      const rows = res.RolePrivileges || [];
      if (rows.length > 0 && rows.some(r => !r.PrivilegeName)) {
        return { status: 'error', message: 'Antwort ohne PrivilegeName', privileges };
      }
      const held = new Set(rows.map(r => (r.PrivilegeName || '').toLowerCase()));
      names.forEach(n => { privileges[n] = held.has(n.toLowerCase()); });
      return { status: 'ok', privileges };
    } catch (e) {
      return { status: 'error', message: e instanceof Error ? e.message : String(e), privileges };
    }
  }

  private async _checkAccess(privilegeNames: string[]): Promise<IAccessCheck> {
    const unknown: Record<string, boolean | undefined> = {};
    privilegeNames.forEach(n => { unknown[n] = undefined; });
    let userId: string;
    try {
      userId = await this.getUserId();
    } catch (e) {
      const err = e as ApiError;
      if (isApiError(err) && (err.status === 401 || err.status === 403 || (err.code || '').toLowerCase() === '0x80072560')) {
        return {
          status: 'noAccess',
          message: 'Du hast in diesem Environment keinen Zugriff (kein Dataverse-Benutzer oder keine Sicherheitsrolle).',
          privileges: unknown
        };
      }
      return { status: 'error', message: err.message, privileges: unknown };
    }

    let accessMode: number | undefined;
    try {
      const user = await this._get<{ accessmode?: number }>(`systemusers(${userId})?$select=accessmode`);
      accessMode = user.accessmode;
    } catch {
      // nicht kritisch
    }

    const privileges: Record<string, boolean | undefined> = { ...unknown };
    try {
      const alias = encodeURIComponent(JSON.stringify(privilegeNames));
      const res = await this._get<{ RolePrivileges?: { PrivilegeName?: string }[] }>(
        `systemusers(${userId})/Microsoft.Dynamics.CRM.RetrieveUserSetOfPrivilegesByNames(PrivilegeNames=@p1)?@p1=${alias}`);
      const rows = res.RolePrivileges || [];
      if (rows.length > 0 && rows.some(r => !r.PrivilegeName)) {
        throw new Error('Antwort ohne PrivilegeName');
      }
      const held = new Set(rows.map(r => (r.PrivilegeName || '').toLowerCase()));
      privilegeNames.forEach(n => { privileges[n] = held.has(n.toLowerCase()); });
    } catch {
      // Rückfall: Einzelaufrufe (parallel)
      await Promise.all(privilegeNames.map(async n => {
        try {
          const res = await this._get<{ RolePrivileges?: unknown[] }>(
            `systemusers(${userId})/Microsoft.Dynamics.CRM.RetrieveUserPrivilegeByPrivilegeName(PrivilegeName=@p1)?@p1=${encodeURIComponent(odataString(n))}`);
          privileges[n] = (res.RolePrivileges || []).length > 0;
        } catch {
          privileges[n] = undefined;
        }
      }));
    }
    return { status: 'ok', accessMode, privileges };
  }

  /** Umgebungsinfo (Environment-ID, Name) – für manuell eingegebene Environment-URLs. */
  public async getOrganizationInfo(): Promise<IOrganizationInfo> {
    const res = await this._get<{ Detail: { EnvironmentId?: string; FriendlyName?: string; UniqueName?: string; UrlName?: string; OrganizationType?: number | string } }>(
      `RetrieveCurrentOrganization(AccessType=@p1)?@p1=${encodeURIComponent("Microsoft.Dynamics.CRM.EndpointAccessType'Default'")}`);
    return {
      environmentId: res.Detail.EnvironmentId || '',
      friendlyName: res.Detail.FriendlyName || res.Detail.UrlName || this.instanceUrl,
      uniqueName: res.Detail.UniqueName || '',
      organizationType: res.Detail.OrganizationType
    };
  }

  // ---------------------------------------------------------------- Inhalt & Abhängigkeiten

  /** Übersicht über die Root-Komponenten einer Solution (Apps, Flows, Tabellen …). */
  public getSolutionContent(solutionId: string): Promise<ISolutionContent> {
    return this._analysis.get(`content|${solutionId}`, () => this._loadSolutionContent(solutionId));
  }

  private async _loadSolutionContent(solutionId: string): Promise<ISolutionContent> {
    // Nur Root-Komponenten (ohne Spalten/Formulare/Ansichten einer Tabelle).
    // rootsolutioncomponentid ist ein Uniqueidentifier (kein Lookup) → kein _..._value
    const rows = await this._getAll<{ componenttype: number; objectid: string }>(
      `solutioncomponents?$select=componenttype,objectid&$filter=${encodeURIComponent(`_solutionid_value eq ${solutionId} and rootsolutioncomponentid eq null`)}`);
    const connRefType = await this.getEntityTypeCode('connectionreference');
    const groups = new Map<string, { key: string; label: string; count: number; names?: string[] }>();
    const add = (key: string, label: string, name?: string): void => {
      const g = groups.get(key) || { key, label, count: 0 };
      g.count++;
      if (name) {
        g.names = g.names || [];
        g.names.push(name);
      }
      groups.set(key, g);
    };

    const workflowIds: string[] = [];
    const wfFlags = { br: false, bpf: false, rt: false };
    // Für diese Typen zeigt die Übersicht auch die Namen (gebündelt geladen, je Typ höchstens 60)
    const NAMED_TYPES = [1, 20, 80, 300];
    const toName: { type: number; id: string }[] = [];
    rows.forEach(r => {
      const type = Number(r.componenttype);
      if (type === 29) {
        workflowIds.push(r.objectid);
      } else if (connRefType !== undefined && type === connRefType) {
        add('connref', 'Verbindungsreferenzen');
      } else {
        add(`t${type}`, DataverseService.componentTypeLabel(type));
        if (NAMED_TYPES.indexOf(type) >= 0) {
          toName.push({ type, id: r.objectid });
        }
      }
    });
    if (toName.length > 0) {
      const names = await this.resolveComponentNames(toName, true).catch(() => new Map<string, string>());
      toName.forEach(c => {
        const n = names.get(DataverseService.nameKey(c.type, c.id));
        const g = groups.get(`t${c.type}`);
        if (n && g) {
          g.names = g.names || [];
          g.names.push(n);
        }
      });
    }

    // Prozesse nach Kategorie unterscheiden (Cloud-Flow, Geschäftsregel, …) inkl. Namen
    // Fehler hier nicht abfangen: Ohne Prozess-Arten wäre der Rechte-Bedarf (Geschäftsregeln, Echtzeit-Prozesse)
    // unvollständig – dann lieber „nicht lesbar“ anzeigen und nichts zwischenspeichern
    for (const part of chunk(workflowIds, 40)) {
      const filter = part.map(id => `workflowid eq ${id}`).join(' or ');
      const wfs = await this._getAll<{ workflowid: string; name: string; category: number; mode?: number }>(
        `workflows?$select=workflowid,name,category,mode&$filter=${encodeURIComponent(filter)}`);
      wfs.forEach(w => {
        const c = Number(w.category);
        wfFlags.br = wfFlags.br || c === 2;
        wfFlags.bpf = wfFlags.bpf || c === 4;
        wfFlags.rt = wfFlags.rt || c === 3 || (c === 0 && Number(w.mode) === 1);
        const cat = WORKFLOW_CATEGORIES[w.category] || { key: 'wf', label: 'Prozesse' };
        add(cat.key, cat.label, w.name);
      });
    }

    const list = Array.from(groups.values()).sort((a, b) => b.count - a.count || a.label.localeCompare(b.label, 'de'));
    list.forEach(g => { if (g.names) { g.names.sort((a, b) => a.localeCompare(b, 'de')); } });
    return {
      groups: list,
      total: rows.length,
      hasPlugins: rows.some(r => [90, 91, 92, 93].indexOf(Number(r.componenttype)) >= 0),
      hasSecurityRoles: rows.some(r => Number(r.componenttype) === 20),
      hasTables: rows.some(r => [1, 2].indexOf(Number(r.componenttype)) >= 0),
      hasTableData: rows.some(r => [1, 2, 3, 10, 14].indexOf(Number(r.componenttype)) >= 0) || wfFlags.bpf,
      hasBusinessRules: wfFlags.br,
      hasBusinessProcessFlows: wfFlags.bpf,
      hasRealtimeProcesses: wfFlags.rt
    };
  }

  /** Komponenten, die die Solution benötigt, die aber nicht in ihr enthalten sind. */
  public getMissingDependencies(uniqueName: string): Promise<IRawDependency[]> {
    return this._analysis.get(`deps|${uniqueName.toLowerCase()}`, async () => {
      const client = await this._clientPromise;
      const url = `${this._api}RetrieveMissingDependencies(SolutionUniqueName=@p1)?@p1=${encodeURIComponent(odataString(uniqueName))}`;
      const res = await requestJson<IODataList<IRawDependency> | undefined>(client, 'GET', url);
      return res && res.value ? res.value : [];
    });
  }

  /** Solutions per ID (für die Zuordnung von Abhängigkeiten). */
  public async getSolutionsByIds(ids: string[]): Promise<Map<string, ISolution>> {
    const map = new Map<string, ISolution>();
    for (const part of chunk(ids, 40)) {
      const filter = part.map(id => `solutionid eq ${id}`).join(' or ');
      const raw = await this._getAll<IRawSolution>(
        `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged&$filter=${encodeURIComponent(filter)}`);
      raw.forEach(r => map.set(r.solutionid.toLowerCase(), DataverseService._mapSolution(r)));
    }
    return map;
  }

  /** Solutions per eindeutigem Namen (ein Aufruf für bis zu 40 Namen) – Schlüssel: uniquename in Kleinbuchstaben. */
  public async getSolutionsByUniqueNames(uniqueNames: string[]): Promise<Map<string, ISolution>> {
    const map = new Map<string, ISolution>();
    for (const part of chunk(uniqueNames, 40)) {
      const filter = part.map(n => `uniquename eq ${odataString(n)}`).join(' or ');
      const raw = await this._getAll<IRawSolution>(
        `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged&$filter=${encodeURIComponent(filter)}`);
      raw.forEach(r => map.set(r.uniquename.toLowerCase(), DataverseService._mapSolution(r)));
    }
    return map;
  }

  /** Schlüssel für Komponentennamen (Typ|ID). */
  public static nameKey(type: number, objectId: string): string {
    return `${type}|${(objectId || '').toLowerCase()}`;
  }

  /** Ersatzname, wenn ein Name nicht ermittelbar ist. */
  public static fallbackName(type: number, objectId: string): string {
    return `${DataverseService.componentTypeLabel(type, true)} (${(objectId || '').substring(0, 8)}…)`;
  }

  /**
   * Lesbare Namen vieler Komponenten mit wenigen Aufrufen: je Typ EIN Aufruf mit OR-Filter (Blöcke zu 40),
   * Spalten je Tabelle ein Aufruf. Ergebnisse bleiben für die Sitzung gespeichert.
   * `plain` = nur der Name (für die Inhaltsübersicht), sonst „Typ „Name““.
   * Nicht auflösbare Komponenten fehlen in der Ergebnisliste (Aufrufer nutzt fallbackName).
   */
  public async resolveComponentNames(items: { type: number; id: string; parent?: string }[], plain: boolean = false): Promise<Map<string, string>> {
    const result = new Map<string, string>();
    const prefix = plain ? 'p|' : 'l|';
    const todo = new Map<number, { id: string; parent?: string }[]>();
    items.forEach(i => {
      const key = DataverseService.nameKey(i.type, i.id);
      const known = this._names.get(prefix + key);
      if (known !== undefined) {
        result.set(key, known);
        return;
      }
      const list = todo.get(i.type) || [];
      if (list.length < MAX_NAMES_PER_TYPE && !list.some(x => x.id.toLowerCase() === i.id.toLowerCase())) {
        list.push({ id: i.id, parent: i.parent });
      }
      todo.set(i.type, list);
    });
    const connRefType = todo.size > 0 ? await this.getEntityTypeCode('connectionreference') : undefined;
    const label = (type: number, name: string): string => {
      if (plain) {
        return name;
      }
      switch (type) {
        case 29: return `Prozess/Flow „${name}“`;
        case 300: return `Canvas-App „${name}“`;
        case 61: return `Webressource „${name}“`;
        case 380: return `Umgebungsvariable „${name}“`;
        case 20: return `Sicherheitsrolle „${name}“`;
        case 80: return `Model-driven App „${name}“`;
        default: return `Verbindungsreferenz „${name}“`;
      }
    };
    const putText = (type: number, id: string, text: string): void => {
      const key = DataverseService.nameKey(type, id);
      this._names.set(prefix + key, text);
      result.set(key, text);
    };
    const put = (type: number, id: string, name: string | undefined): void => {
      if (name) {
        putText(type, id, label(type, name));
      }
    };
    // Tabelle → Abfrage (Entitätsname, ID-Spalte, Namensspalte(n))
    const tables: Record<number, [string, string, string[]]> = {
      29: ['workflows', 'workflowid', ['name']],
      300: ['canvasapps', 'canvasappid', ['displayname', 'name']],
      61: ['webresourceset', 'webresourceid', ['displayname', 'name']],
      380: ['environmentvariabledefinitions', 'environmentvariabledefinitionid', ['displayname', 'schemaname']],
      20: ['roles', 'roleid', ['name']],
      80: ['appmodules', 'appmoduleid', ['name']]
    };
    const jobs: Promise<void>[] = [];
    todo.forEach((list, type) => {
      const t = type === connRefType && connRefType !== undefined
        ? ['connectionreferences', 'connectionreferenceid', ['connectionreferencedisplayname', 'connectionreferencelogicalname']] as [string, string, string[]]
        : tables[type];
      if (t) {
        const [entity, idField, nameFields] = t;
        chunk(list, 40).forEach(part => {
          jobs.push(this._getAll<Record<string, string>>(
            `${entity}?$select=${idField},${nameFields.join(',')}&$filter=${encodeURIComponent(part.map(x => `${idField} eq ${x.id}`).join(' or '))}`)
            .then(rows => rows.forEach(r => put(type, r[idField], nameFields.map(f => r[f]).filter(v => !!v)[0])), () => undefined));
        });
      } else if (type === 1) {
        jobs.push(this._resolveTableNames(list.map(x => x.id), plain).then(m => m.forEach((n, id) => putText(1, id, n)), () => undefined));
      } else if (type === 2) {
        const byParent = new Map<string, string[]>();
        list.filter(x => !!x.parent).forEach(x => {
          const p = (x.parent as string).toLowerCase();
          byParent.set(p, [...(byParent.get(p) || []), x.id]);
        });
        byParent.forEach((ids, parent) => {
          jobs.push(this._resolveColumnNames(parent, ids, plain).then(m => m.forEach((n, id) => putText(2, id, n)), () => undefined));
        });
      }
    });
    await Promise.all(jobs);
    return result;
  }

  /** Tabellennamen: ein Metadaten-Aufruf mit OR-Filter; falls nicht unterstützt, höchstens 10 Einzelaufrufe. */
  private async _resolveTableNames(ids: string[], plain: boolean): Promise<Map<string, string>> {
    interface IEntityDef { MetadataId: string; LogicalName: string; DisplayName?: { UserLocalizedLabel?: { Label?: string } } }
    const map = new Map<string, string>();
    const text = (e: IEntityDef): string => {
      const display = e.DisplayName?.UserLocalizedLabel?.Label || e.LogicalName;
      return plain ? display : `Tabelle „${display}“ (${e.LogicalName})`;
    };
    try {
      for (const part of chunk(ids, 40)) {
        const filter = part.map(id => `MetadataId eq ${id}`).join(' or ');
        const res = await this._get<IODataList<IEntityDef>>(
          `EntityDefinitions?$select=MetadataId,LogicalName,DisplayName&$filter=${encodeURIComponent(filter)}`);
        res.value.forEach(e => map.set(e.MetadataId.toLowerCase(), text(e)));
      }
    } catch {
      await Promise.all(ids.slice(0, 10).map(id => this._get<IEntityDef>(`EntityDefinitions(${id})?$select=MetadataId,LogicalName,DisplayName`)
        .then(e => { map.set(id.toLowerCase(), text(e)); }, () => undefined)));
    }
    return map;
  }

  /** Spaltennamen einer Tabelle: ein Aufruf (Attribute mit OR-Filter), Rückfall: höchstens 10 Einzelaufrufe. */
  private async _resolveColumnNames(parentId: string, ids: string[], plain: boolean): Promise<Map<string, string>> {
    interface IAttr { MetadataId: string; LogicalName: string; DisplayName?: { UserLocalizedLabel?: { Label?: string } } }
    const map = new Map<string, string>();
    let tableName = '';
    const text = (a: IAttr): string => {
      const display = a.DisplayName?.UserLocalizedLabel?.Label || a.LogicalName;
      return plain ? display : `Spalte „${display}“ (${tableName ? `${tableName}.` : ''}${a.LogicalName})`;
    };
    try {
      const filter = ids.map(id => `MetadataId eq ${id}`).join(' or ');
      const res = await this._get<{ LogicalName: string; Attributes?: IAttr[] }>(
        `EntityDefinitions(${parentId})?$select=LogicalName&$expand=Attributes($select=MetadataId,LogicalName,DisplayName;$filter=${encodeURIComponent(filter)})`);
      tableName = res.LogicalName;
      (res.Attributes || []).forEach(a => map.set(a.MetadataId.toLowerCase(), text(a)));
    } catch {
      await Promise.all(ids.slice(0, 10).map(id => this._get<IAttr>(`EntityDefinitions(${parentId})/Attributes(${id})?$select=MetadataId,LogicalName,DisplayName`)
        .then(a => { map.set(id.toLowerCase(), text(a)); }, () => undefined)));
    }
    return map;
  }

  /**
   * Prüft das exportierte Paket im Ziel, ohne es zu importieren (StageSolution).
   * Liefert fehlende Abhängigkeiten und Validierungsfehler.
   */
  public async stageSolution(customizationFile: string): Promise<IStageResult> {
    interface IMissing { [key: string]: unknown }
    const res = await this._post<{ StageSolutionResults?: {
      StageSolutionStatus?: number | string;
      StageSolutionUploadId?: string;
      MissingDependencies?: IMissing[];
      SolutionValidationResults?: { SolutionValidationResultType?: number | string; Message?: string; ErrorCode?: number }[];
    } }>('StageSolution', { CustomizationFile: customizationFile });
    const r = res.StageSolutionResults || {};
    const missing = (r.MissingDependencies || []).map(m => {
      const pick = (...keys: string[]): string => {
        for (const k of keys) {
          const v = m[k];
          if (typeof v === 'string' && v) {
            return v;
          }
        }
        return '';
      };
      const required = pick('RequiredComponentDisplayName', 'RequiredComponentSchemaName', 'RequiredComponentName') || 'Komponente';
      const solution = pick('RequiredSolutionName', 'RequiredComponentSolutionName', 'RequiredSolution');
      const dependent = pick('DependentComponentDisplayName', 'DependentComponentSchemaName');
      return `${required}${solution ? ` (aus Solution ${solution})` : ''}${dependent ? ` – benötigt von ${dependent}` : ''}`;
    });
    const validationErrors = (r.SolutionValidationResults || [])
      .filter(v => String(v.SolutionValidationResultType).toLowerCase() === 'error' || v.SolutionValidationResultType === 2)
      .map(v => v.Message || `Fehler ${v.ErrorCode || ''}`);
    return { ok: missing.length === 0 && validationErrors.length === 0, missing, validationErrors, uploadId: r.StageSolutionUploadId };
  }

  /** Veröffentlicht alle Anpassungen (z. B. nach einem nicht verwalteten Import im Ziel). */
  public publishAllCustomizations(onProgress?: ProgressCallback): Promise<void> {
    return this.publishAll(onProgress);
  }

  /** Lesbarer Name eines Komponententyps (solutioncomponent.componenttype). */
  public static componentTypeLabel(type: number, singular: boolean = false): string {
    const entry = COMPONENT_TYPES[type];
    if (entry) {
      return singular ? entry[1] : entry[0];
    }
    return singular ? `Komponente (Typ ${type})` : 'Sonstige Komponenten';
  }


  // ---------------------------------------------------------------- Einzelobjekte (Flow, App, Agent)

  private _typeCodes = new Map<string, Promise<number | undefined>>();
  private _userId: Promise<string> | undefined;

  /** ID des angemeldeten Benutzers in diesem Environment (WhoAmI, gecacht). */
  public getUserId(): Promise<string> {
    if (!this._userId) {
      this._userId = this._get<{ UserId: string }>('WhoAmI').then(r => r.UserId);
      this._userId.catch(() => { this._userId = undefined; });
    }
    return this._userId;
  }

  /** ObjectTypeCode einer Tabelle = solutioncomponent.componenttype für tabellenbasierte Komponenten (z. B. bot). */
  public getEntityTypeCode(logicalName: string): Promise<number | undefined> {
    let p = this._typeCodes.get(logicalName);
    if (!p) {
      p = this._get<{ ObjectTypeCode: number }>(`EntityDefinitions(LogicalName='${logicalName}')?$select=ObjectTypeCode`)
        .then(r => r.ObjectTypeCode, () => {
          // Fehler nicht für die ganze Sitzung merken – beim nächsten Mal erneut versuchen
          this._typeCodes.delete(logicalName);
          return undefined;
        });
      this._typeCodes.set(logicalName, p);
    }
    return p;
  }

  /**
   * Flows, Canvas-Apps oder Agents in diesem Environment (nur was in Dataverse liegt).
   * Serverseitig gefiltert (Suche, "nur meine") und auf 200 Einträge begrenzt – bei großen Environments suchen.
   */
  /**
   * Flows, Apps bzw. Agents der Quelle – ohne solche, die schon in einer Solution stecken (die werden über die Solution
   * übertragen). Als Solution zählen nicht: Standard-/System-Solutions, die Hilfs-Pakete des Webparts und die
   * ausgeblendeten Microsoft-Vorlagen (hiddenPatterns).
   */
  public listObjects(kind: 'flow' | 'app' | 'agent', search: string, onlyMine: boolean, hiddenPatterns: string[] = []): Promise<{ items: ITransferObject[]; more: boolean }> {
    const term = (search || '').trim();
    const base = `obj|${kind}|${onlyMine}|${hiddenPatterns.join(',').toLowerCase()}|`;
    if (term) {
      // Liegt die ungefilterte Liste schon vollständig vor, nur im Browser filtern (kein Aufruf)
      return this._analysis.get(base, () => this._loadObjects(kind, '', onlyMine, hiddenPatterns)).then(all => {
        if (!all.more) {
          const t = term.toLowerCase();
          return { items: all.items.filter(i => i.name.toLowerCase().indexOf(t) >= 0), more: false };
        }
        return this._analysis.get(base + term.toLowerCase(), () => this._loadObjects(kind, term, onlyMine, hiddenPatterns));
      });
    }
    return this._analysis.get(base, () => this._loadObjects(kind, '', onlyMine, hiddenPatterns));
  }

  /**
   * IDs der Flows/Apps/Agents, die in einer „echten“ nicht verwalteten Solution stecken (ID → Name der Solution).
   * 1 Aufruf für die Solutions + 1 je 40 Solutions; je Umgebung und Art 5 Minuten gemerkt (mit „Liste neu laden“ geleert).
   */
  private _solutionBoundIds(kind: 'flow' | 'app' | 'agent', hiddenPatterns: string[]): Promise<Record<string, string>> {
    return this._analysis.get(`obj|bound|${kind}|${hiddenPatterns.join(',').toLowerCase()}`, async () => {
      const type = kind === 'flow' ? 29 : kind === 'app' ? 300 : await this.getEntityTypeCode('bot');
      if (type === undefined) {
        throw new Error('Typ der Agents nicht ermittelbar');
      }
      const sols = (await this._getAll<{ solutionid: string; uniquename: string; friendlyname: string }>(
        `solutions?$select=solutionid,uniquename,friendlyname&$filter=${encodeURIComponent('ismanaged eq false and isvisible eq true')}`))
        .filter(s => !isIgnorableSolution(s) && SYSTEM_SOLUTIONS.indexOf(s.uniquename) < 0 && !isHiddenSolution(s.uniquename, hiddenPatterns));
      const result: Record<string, string> = {};
      for (const part of chunk(sols, 40)) {
        const rows = await this._getAll<{ objectid: string; _solutionid_value: string }>(`solutioncomponents?$select=objectid,_solutionid_value&$filter=${
          encodeURIComponent(`componenttype eq ${type} and (${part.map(s => `_solutionid_value eq ${s.solutionid}`).join(' or ')})`)}`);
        rows.forEach(r => {
          const s = part.filter(x => x.solutionid.toLowerCase() === (r._solutionid_value || '').toLowerCase())[0];
          result[(r.objectid || '').toLowerCase()] = s ? s.friendlyname : '';
        });
      }
      return result;
    });
  }

  private async _loadObjects(kind: 'flow' | 'app' | 'agent', search: string, onlyMine: boolean, hiddenPatterns: string[] = []): Promise<{ items: ITransferObject[]; more: boolean }> {
    const me = await this.getUserId().then(id => id, () => undefined);
    if (onlyMine && !me) {
      // Sonst käme still die ungefilterte Liste – und würde als „nur meine“ zwischengespeichert
      throw new Error('Dein Benutzer konnte in dieser Umgebung nicht ermittelt werden. Bitte erneut versuchen oder „Nur von mir erstellte“ ausschalten.');
    }
    const userId = onlyMine ? me : undefined;
    // Teile einer Solution ausblenden; ist das nicht prüfbar, wie bisher alle zeigen (Auswahl ist nicht zerstörend)
    const bound = await this._solutionBoundIds(kind, hiddenPatterns).catch(() => ({} as Record<string, string>));
    // So viele mehr lesen, wie ausgeblendet werden könnten – damit nach dem Ausblenden noch bis zu 200 übrig bleiben
    const top = 201 + Math.min(Object.keys(bound).length, 1800);
    const term = (search || '').trim().replace(/'/g, "''");
    const filters: string[] = [];
    let path: string;
    if (kind === 'flow') {
      filters.push('category eq 5', 'type eq 1', 'ismanaged eq false');
      if (term) { filters.push(`contains(name,'${term}')`); }
      if (userId) { filters.push(`_ownerid_value eq ${userId}`); }
      path = `workflows?$select=workflowid,name,statecode,modifiedon,_ownerid_value&$orderby=name&$top=${top}&$filter=${encodeURIComponent(filters.join(' and '))}`;
    } else if (kind === 'app') {
      // Nur klassische Canvas-Apps (keine Komponentenbibliotheken/benutzerdefinierten Seiten), nur bearbeitbare
      filters.push('canvasapptype eq 0', 'ismanaged eq false');
      if (term) { filters.push(`contains(displayname,'${term}')`); }
      if (userId) { filters.push(`_ownerid_value eq ${userId}`); }
      path = `canvasapps?$select=canvasappid,displayname,name,lastpublishtime,_ownerid_value` +
        (filters.length ? `&$filter=${encodeURIComponent(filters.join(' and '))}` : '');
    } else {
      filters.push('statecode eq 0', 'ismanaged eq false');
      if (term) { filters.push(`contains(name,'${term}')`); }
      if (userId) { filters.push(`_ownerid_value eq ${userId}`); }
      path = `bots?$select=botid,name,schemaname,statuscode,publishedon,modifiedon,_ownerid_value&$orderby=name&$top=${top}&$filter=${encodeURIComponent(filters.join(' and '))}`;
    }
    // canvasapps kennt $top/$orderby nicht überall – Seitengröße per Prefer-Header begrenzen (nur erste Seite lesen)
    const res = await requestJson<IODataList<Record<string, unknown>>>(await this._clientPromise, 'GET', this._api + path, undefined,
      kind === 'app' ? { 'Prefer': `odata.maxpagesize=${top}` } : undefined);
    const idField = kind === 'flow' ? 'workflowid' : kind === 'app' ? 'canvasappid' : 'botid';
    const rows = (res.value || []).slice(0, top).filter(r => bound[String(r[idField] || '').toLowerCase()] === undefined);
    const items: ITransferObject[] = rows.slice(0, 201).map(r => {
      const owner = (r._ownerid_value as string || '').toLowerCase();
      const isMine = !!me && owner === me.toLowerCase();
      if (kind === 'flow') {
        return {
          kind, id: r.workflowid as string, name: (r.name as string) || '(ohne Name)', modifiedon: r.modifiedon as string,
          detail: Number(r.statecode) === 1 ? 'eingeschaltet' : 'ausgeschaltet', isMine
        };
      }
      if (kind === 'app') {
        return {
          kind, id: r.canvasappid as string, name: (r.displayname as string) || (r.name as string) || '(ohne Name)',
          modifiedon: r.lastpublishtime as string, detail: r.lastpublishtime ? 'veröffentlicht' : 'nicht veröffentlicht', isMine
        };
      }
      return {
        kind, id: r.botid as string, name: (r.name as string) || (r.schemaname as string) || '(ohne Name)', schemaName: r.schemaname as string,
        modifiedon: (r.publishedon || r.modifiedon) as string,
        detail: r.publishedon ? 'veröffentlicht' : 'nicht veröffentlicht', isMine
      };
    });
    // canvasapps unterstützt $orderby/$top nicht überall – clientseitig sortieren/begrenzen
    items.sort((a, b) => a.name.localeCompare(b.name, 'de'));
    // Volle Seite gelesen → es gibt vermutlich weitere (auch wenn nach dem Ausblenden weniger als 200 übrig sind)
    return { items: items.slice(0, 200), more: items.length > 200 || (res.value || []).length >= top || (kind === 'app' && !!res['@odata.nextLink']) };
  }

  /** Verbindungen eines Cloud-Flows: über Verbindungsreferenz oder direkt eingebettet (ein Aufruf, zwischengespeichert). */
  public getFlowConnectionInfo(workflowId: string): Promise<IFlowConnectionInfo> {
    return this._analysis.get(`flowconn|${workflowId.toLowerCase()}`, async () => {
      const w = await this._get<{ clientdata?: string }>(`workflows(${workflowId})?$select=clientdata`);
      return parseFlowConnections(w.clientdata);
    });
  }

  /** Herausgeber für Transfer-Pakete: "CDS Default Publisher", sonst Herausgeber der Default-Solution. */
  private _getTransferPublisherId(): Promise<string> {
    if (!this._publisherId) {
      this._publisherId = this._loadTransferPublisherId();
      this._publisherId.catch(() => { this._publisherId = undefined; });
    }
    return this._publisherId;
  }

  private async _loadTransferPublisherId(): Promise<string> {
    const pubs = await this._get<IODataList<{ publisherid: string }>>(
      `publishers?$select=publisherid&$filter=${encodeURIComponent("friendlyname eq 'CDS Default Publisher'")}`);
    if (pubs.value.length > 0) {
      return pubs.value[0].publisherid;
    }
    const def = await this._get<IODataList<{ _publisherid_value: string }>>(
      `solutions?$select=_publisherid_value&$filter=${encodeURIComponent("uniquename eq 'Default'")}`);
    if (def.value.length === 0) {
      throw new Error('Kein Herausgeber für das Transfer-Paket gefunden.');
    }
    return def.value[0]._publisherid_value;
  }

  /**
   * Legt das Transfer-Paket (nicht verwaltete Solution) an bzw. verwendet ein vorhandenes mit gleichem Namen.
   * Der eindeutige Name ist je Objekt fest – so aktualisiert ein erneuter Transfer das Ziel statt zu duplizieren.
   */
  public async ensureTransferSolution(uniqueName: string, friendlyName: string, version: string): Promise<{ solution: ISolution; existed: boolean }> {
    const found = await this._get<IODataList<IRawSolution & { _modifiedby_value?: string; modifiedby?: { fullname?: string } }>>(
      `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged,modifiedon,_modifiedby_value` +
      `&$expand=modifiedby($select=fullname)&$filter=${encodeURIComponent(`uniquename eq ${odataString(uniqueName)}`)}`);
    const raw = found.value[0];
    if (raw) {
      const existing = DataverseService._mapSolution(raw);
      if (existing.ismanaged) {
        throw new Error('In dieser Umgebung ist das Objekt eine fertige, schreibgeschützte Version (aus einem früheren Transfer). ' +
          'Bitte aus der ursprünglichen Umgebung übertragen.');
      }
      // Gerade von jemand anderem in Arbeit? (gleiches Objekt, Paket in den letzten 30 Minuten von einer anderen Person geändert)
      const me = await this.getUserId();
      const recent = !!raw.modifiedon && Date.now() - new Date(raw.modifiedon).getTime() < 30 * 60 * 1000;
      if (recent && raw._modifiedby_value && raw._modifiedby_value.toLowerCase() !== me.toLowerCase()) {
        const who = raw.modifiedby && raw.modifiedby.fullname ? raw.modifiedby.fullname : 'Eine andere Person';
        throw new Error(`${who} überträgt dieses Objekt gerade. Bitte in etwa einer halben Stunde erneut versuchen.`);
      }
      await this.setSolutionVersion(existing.solutionid, version);
      return { solution: { ...existing, version }, existed: true };
    }
    const publisherId = await this._getTransferPublisherId();
    const created = await requestJson<IRawSolution | undefined>(await this._clientPromise, 'POST',
      `${this._api}solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged,modifiedon`, {
      uniquename: uniqueName,
      friendlyname: friendlyName.substring(0, 255),
      version,
      description: 'Hilfs-Lösung des Webparts "Power Platform Transfer". In der Quelle nach dem Transfer überflüssig (wird automatisch gelöscht). ' +
        'Im Ziel als verwaltete Version installiert: NICHT löschen – das würde das übertragene Objekt entfernen.',
      'publisherid@odata.bind': `/publishers(${publisherId})`
    }, { 'Prefer': 'return=representation' });
    // Antwort enthält den neuen Datensatz – nur wenn nicht, nachlesen
    const solution = created && created.solutionid ? DataverseService._mapSolution(created) : await this.getSolutionByUniqueName(uniqueName);
    if (!solution) {
      throw new Error('Das Transfer-Paket konnte nicht angelegt werden.');
    }
    return { solution, existed: false };
  }

  /** Nimmt eine Komponente (inkl. benötigter Komponenten) in eine Solution auf. */
  public async addSolutionComponent(
    solutionUniqueName: string, componentId: string, componentType: number, addRequired: boolean, doNotIncludeSubcomponents: boolean = false
  ): Promise<void> {
    await this._post('AddSolutionComponent', {
      ComponentId: componentId,
      ComponentType: componentType,
      SolutionUniqueName: solutionUniqueName,
      AddRequiredComponents: addRequired,
      DoNotIncludeSubcomponents: doNotIncludeSubcomponents
    });
  }

  /**
   * Fehlende Teile (aus der Vollständigkeitsprüfung) genau so in die Solution aufnehmen: eine fehlende Spalte kommt als
   * Spalte, nicht die ganze Tabelle; eine fehlende Tabelle kommt vollständig. Ein Aufruf je Teil, nacheinander.
   */
  public async addMissingComponents(
    solutionUniqueName: string,
    items: { componentType: number; objectId: string; label: string }[],
    onProgress?: (done: number, total: number) => void
  ): Promise<{ added: number; failed: { label: string; error: string }[] }> {
    let added = 0;
    const failed: { label: string; error: string }[] = [];
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      try {
        await this.addSolutionComponent(solutionUniqueName, it.objectId, it.componentType, false, it.componentType !== 1);
        added++;
      } catch (e) {
        failed.push({ label: it.label, error: e instanceof Error ? e.message : String(e) });
      }
      if (onProgress) {
        onProgress(i + 1, items.length);
      }
    }
    // Inhalt und Abhängigkeiten haben sich geändert
    this.invalidateAnalysis(true);
    return { added, failed };
  }

  /**
   * Nur die Teile dieser Solution veröffentlichen (PublishXml): Tabellen (samt Spalten, Formularen, Ansichten),
   * Webressourcen, globale Auswahlen und modellgesteuerte Apps. Unveröffentlichte Änderungen daran kämen sonst
   * beim Export nicht mit. Wenige Aufrufe: Komponentenliste, Namen, ein PublishXml.
   * Rückfall: nur Tabellen und Webressourcen, falls die Umgebung weitere Abschnitte nicht annimmt.
   */
  public async publishSolutionComponents(solutionId: string): Promise<{ targets: IPublishTargets; published: boolean; minimal: boolean; unresolvedOptionsets: number }> {
    const rows = await this._getAll<{ componenttype: number; objectid: string }>(
      `solutioncomponents?$select=componenttype,objectid&$filter=${encodeURIComponent(
        `_solutionid_value eq ${solutionId} and (componenttype eq 1 or componenttype eq 61 or componenttype eq 9 or componenttype eq 80)`)}`);
    const ids = (type: number): string[] => rows.filter(r => Number(r.componenttype) === type).map(r => r.objectid);
    const tables = await this.getTableInfo(ids(1));
    // Namen globaler Auswahlen: ein Aufruf für alle (nur Name und ID), dann im Browser zuordnen
    const optionsetIds = ids(9).map(id => id.toLowerCase());
    const optionsets: string[] = [];
    if (optionsetIds.length > 0) {
      const all = await this._get<IODataList<{ MetadataId: string; Name?: string }>>('GlobalOptionSetDefinitions?$select=Name')
        .then(r => r.value, () => [] as { MetadataId: string; Name?: string }[]);
      all.forEach(o => { if (o.Name && optionsetIds.indexOf((o.MetadataId || '').toLowerCase()) >= 0) { optionsets.push(o.Name); } });
    }
    const unresolvedOptionsets = optionsetIds.length - optionsets.length;
    // Modellgesteuerte Apps: PublishXml erwartet die appmoduleid (= objectid der Komponente)
    const targets = cleanPublishTargets({ entities: tables.map(t => t.logicalName), webresources: ids(61), optionsets, appmodules: ids(80) });
    if (!hasPublishTargets(targets)) {
      return { targets, published: false, minimal: false, unresolvedOptionsets };
    }
    try {
      await this._post('PublishXml', { ParameterXml: buildPublishXml(targets) });
      return { targets, published: true, minimal: false, unresolvedOptionsets };
    } catch (e) {
      if (!targets.optionsets.length && !targets.appmodules.length) {
        throw e;
      }
      // Rückfall: nur Tabellen und Webressourcen (Auswahlen und Apps werden dann NICHT veröffentlicht – Aufrufer meldet das)
      const minimalTargets: IPublishTargets = { entities: targets.entities, webresources: targets.webresources, optionsets: [], appmodules: [] };
      if (!hasPublishTargets(minimalTargets)) {
        throw e;
      }
      await this._post('PublishXml', { ParameterXml: buildPublishXml(minimalTargets, true) });
      return { targets, published: true, minimal: true, unresolvedOptionsets };
    }
  }

  /**
   * Löscht liegen gebliebene eigene Transfer-Pakete (z. B. nach geschlossenem Browser-Tab), älter als die angegebene Zeit.
   * Nicht verwaltete Solutions: nur der Container wird gelöscht, die Komponenten bleiben erhalten.
   */
  public async deleteStaleTransferPackages(keepUniqueName: string, olderThanHours: number): Promise<void> {
    if (this._staleCleanupDone) {
      return; // einmal je Sitzung und Umgebung genügt
    }
    this._staleCleanupDone = true;
    const me = await this.getUserId();
    const cutoff = new Date(Date.now() - olderThanHours * 3600000).toISOString();
    const filter = `startswith(uniquename,'pplf_xfer_') and ismanaged eq false and _createdby_value eq ${me} and modifiedon lt ${cutoff}`;
    const res = await this._get<IODataList<{ solutionid: string; uniquename: string }>>(
      `solutions?$select=solutionid,uniquename&$filter=${encodeURIComponent(filter)}`);
    for (const s of res.value) {
      if (s.uniquename !== keepUniqueName) {
        await this.deleteSolution(s.solutionid).then(() => undefined, () => undefined);
      }
    }
  }

  /**
   * Entfernt verwaltete Tabellen (z. B. Systemtabellen wie account), die AddRequiredComponents mit ins Paket gezogen hat.
   * Sie existieren im Ziel bereits bzw. gehören zu einer anderen Solution – die Vollständigkeitsprüfung meldet Fehlendes.
   */
  public async removeManagedTables(solutionUniqueName: string, solutionId: string): Promise<number> {
    const rows = await this._getAll<{ objectid: string }>(
      `solutioncomponents?$select=objectid&$filter=${encodeURIComponent(`_solutionid_value eq ${solutionId} and componenttype eq 1`)}`);
    const tables = await this.getTableInfo(rows.map(r => r.objectid));
    let removed = 0;
    for (const t of tables) {
      if (!t.isManaged) {
        continue;
      }
      try {
        await this._post('RemoveSolutionComponent', { ComponentId: t.id, ComponentType: 1, SolutionUniqueName: solutionUniqueName });
        removed++;
      } catch {
        // einzelne Tabelle nicht entfernbar – bleibt im Paket
      }
    }
    return removed;
  }

  /**
   * Tabellen-Infos (Name, verwaltet?) mit einem Metadaten-Aufruf je 40 Tabellen.
   * Rückfall, falls der OR-Filter nicht unterstützt wird: Einzelaufrufe.
   */
  public async getTableInfo(ids: string[]): Promise<{ id: string; logicalName: string; displayName: string; isManaged: boolean }[]> {
    interface IDef { MetadataId: string; LogicalName: string; IsManaged?: boolean; DisplayName?: { UserLocalizedLabel?: { Label?: string } } }
    const map = (d: IDef): { id: string; logicalName: string; displayName: string; isManaged: boolean } => ({
      id: d.MetadataId, logicalName: d.LogicalName, displayName: d.DisplayName?.UserLocalizedLabel?.Label || d.LogicalName, isManaged: !!d.IsManaged
    });
    if (ids.length === 0) {
      return [];
    }
    try {
      const all: IDef[] = [];
      for (const part of chunk(ids, 40)) {
        const res = await this._get<IODataList<IDef>>(
          `EntityDefinitions?$select=MetadataId,LogicalName,IsManaged,DisplayName&$filter=${encodeURIComponent(part.map(id => `MetadataId eq ${id}`).join(' or '))}`);
        all.push(...res.value);
      }
      return all.map(map);
    } catch {
      const list: IDef[] = [];
      for (const id of ids) {
        await this._get<IDef>(`EntityDefinitions(${id})?$select=MetadataId,LogicalName,IsManaged,DisplayName`).then(d => { list.push(d); }, () => undefined);
      }
      return list.map(map);
    }
  }

  /** Löscht eine (nicht verwaltete) Solution. Bei nicht verwalteten Solutions bleiben die Komponenten erhalten. */
  public async deleteSolution(solutionId: string): Promise<void> {
    await requestJson(await this._clientPromise, 'DELETE', `${this._api}solutions(${solutionId})`);
  }

  /** Agent im Ziel per Schemaname finden. */
  public async findBot(schemaName: string): Promise<{ botid: string; statuscode: number; publishedon?: string } | undefined> {
    const res = await this._get<IODataList<{ botid: string; statuscode: number; publishedon?: string }>>(
      `bots?$select=botid,statuscode,publishedon&$filter=${encodeURIComponent(`schemaname eq ${odataString(schemaName)}`)}`);
    return res.value.length > 0 ? res.value[0] : undefined;
  }

  /** Wartet, bis der Agent bereitgestellt ist (statuscode 1). 4 = fehlgeschlagen, 5 = Lizenz/Kapazität fehlt. */
  public async waitForBotProvisioning(botId: string, onProgress: ProgressCallback): Promise<number> {
    const started = Date.now();
    while (Date.now() - started < 10 * 60 * 1000) {
      const b = await this._get<{ statuscode: number }>(`bots(${botId})?$select=statuscode`);
      const code = Number(b.statuscode);
      if (code !== 3) {
        return code;
      }
      onProgress('Agent wird im Ziel bereitgestellt …');
      await delay(pollDelayMs(Date.now() - started, pageHidden()));
    }
    return 3;
  }

  /** Veröffentlicht einen Copilot-Studio-Agent (wie pac copilot publish). */
  public async publishBot(botId: string): Promise<void> {
    await requestJson(await this._clientPromise, 'POST', `${this._api}bots(${botId})/Microsoft.Dynamics.CRM.PvaPublish`, {});
  }

  /** Umgebungs-Einstellungen, die für Flows/Apps relevant sind (für Diagnose und Hinweise). */
  public async getOrganizationFlags(): Promise<Record<string, unknown>> {
    const res = await this._get<IODataList<Record<string, unknown>>>(
      'organizations?$select=enableflowsinsolutionbydefault,enablecanvasappsinsolutionsbydefault');
    return res.value.length > 0 ? res.value[0] : {};
  }

  // ---------------------------------------------------------------- Bausteine für „Verschieben“ (MoveService)

  /** Alle Zeilen einer Solution (auch Unterkomponenten wie Werte von Umgebungsvariablen). */
  public getSolutionRows(solutionId: string): Promise<{ componenttype: number; objectid: string }[]> {
    return this._getAll<{ componenttype: number; objectid: string }>(
      `solutioncomponents?$select=componenttype,objectid&$filter=${encodeURIComponent(`_solutionid_value eq ${solutionId}`)}`);
  }

  /** Lesende Abfrage mit allen Seiten (Pfad relativ zu /api/data/v9.2/). */
  public queryAll<T>(path: string): Promise<T[]> {
    return this._getAll<T>(path);
  }

  public async deleteRecord(entitySet: string, id: string): Promise<void> {
    await requestJson(await this._clientPromise, 'DELETE', `${this._api}${entitySet}(${id})`);
  }

  public async updateRecord(entitySet: string, id: string, body: unknown): Promise<void> {
    await requestJson(await this._clientPromise, 'PATCH', `${this._api}${entitySet}(${id})`, body);
  }

  /** Gebundene oder ungebundene Aktion ausführen (z. B. bots(id)/Microsoft.Dynamics.CRM.PvaDeleteBot). */
  public async runAction(path: string, body: unknown): Promise<void> {
    await this._post(path, body);
  }

  /** Was verhindert das Löschen dieser Komponente? (Dataverse-Funktion RetrieveDependenciesForDelete) */
  public async retrieveDependenciesForDelete(objectId: string, componentType: number): Promise<IRawDependency[]> {
    const res = await this._get<IODataList<IRawDependency> | undefined>(
      `RetrieveDependenciesForDelete(ObjectId=@p1,ComponentType=@p2)?@p1=${objectId}&@p2=${Number(componentType)}`);
    return res && res.value ? res.value : [];
  }

  /** Name des Lese-Rechts einer Tabelle (z. B. prvReadWorkflow) aus den Metadaten – je Umgebung gemerkt. */
  public getReadPrivilegeName(logicalName: string): Promise<string | undefined> {
    return this._analysis.get(`priv|${logicalName}`, async () => {
      const res = await this._get<{ Privileges?: { Name?: string; PrivilegeType?: string | number }[] }>(
        `EntityDefinitions(LogicalName=${odataString(logicalName)})?$select=Privileges`);
      const read = (res.Privileges || []).filter(p => String(p.PrivilegeType) === 'Read' || Number(p.PrivilegeType) === 2)[0];
      return read && read.Name ? read.Name : undefined;
    });
  }

  /**
   * Größte Rechte-Tiefe je Recht über alle Rollen (auch über Teams): 'Basic' | 'Local' | 'Deep' | 'Global',
   * undefined = Recht nicht vorhanden oder nicht lesbar.
   */
  public async getPrivilegeDepths(privilegeNames: string[]): Promise<Record<string, string | undefined>> {
    const order = ['Basic', 'Local', 'Deep', 'Global'];
    const result: Record<string, string | undefined> = {};
    const userId = await this.getUserId();
    const alias = encodeURIComponent(JSON.stringify(privilegeNames));
    const res = await this._get<{ RolePrivileges?: { PrivilegeName?: string; Depth?: string | number }[] }>(
      `systemusers(${userId})/Microsoft.Dynamics.CRM.RetrieveUserSetOfPrivilegesByNames(PrivilegeNames=@p1)?@p1=${alias}`);
    (res.RolePrivileges || []).forEach(r => {
      const name = privilegeNames.filter(n => n.toLowerCase() === (r.PrivilegeName || '').toLowerCase())[0];
      const depth = typeof r.Depth === 'number' ? order[r.Depth] : order.filter(o => o.toLowerCase() === String(r.Depth || '').toLowerCase())[0];
      if (name && depth && (!result[name] || order.indexOf(depth) > order.indexOf(result[name] as string))) {
        result[name] = depth;
      }
    });
    return result;
  }

  // ---------------------------------------------------------------- intern

  private async _getSolutionComponentIds(solutionId: string, componentType: number): Promise<string[]> {
    const rows = await this._getAll<{ objectid: string }>(
      `solutioncomponents?$select=objectid&$filter=${encodeURIComponent(`_solutionid_value eq ${solutionId} and componenttype eq ${componentType}`)}`);
    return rows.map(r => r.objectid);
  }

  private async _get<T>(path: string): Promise<T> {
    return requestJson<T>(await this._clientPromise, 'GET', this._api + path);
  }

  private async _post<T>(action: string, body: unknown): Promise<T> {
    return requestJson<T>(await this._clientPromise, 'POST', this._api + action, body);
  }

  private async _getAll<T>(path: string): Promise<T[]> {
    const client = await this._clientPromise;
    const all: T[] = [];
    let next: string | undefined = this._api + path;
    while (next) {
      const page: IODataList<T> = await requestJson<IODataList<T>>(client, 'GET', next, undefined,
        { 'Prefer': 'odata.maxpagesize=5000' });
      all.push(...page.value);
      next = page['@odata.nextLink'];
    }
    return all;
  }

  private static _isUnknownAction(e: unknown): boolean {
    const err = e as ApiError;
    const msg = (err && err.message ? err.message : '').toLowerCase();
    return isApiError(err) &&
      (err.status === 404 || msg.indexOf('resource not found for the segment') >= 0 || msg.indexOf('not found for the segment') >= 0);
  }

  private static _mapSolution(s: IRawSolution): ISolution {
    return {
      solutionid: s.solutionid,
      uniquename: s.uniquename,
      friendlyname: s.friendlyname || s.uniquename,
      version: s.version,
      ismanaged: s.ismanaged,
      modifiedon: s.modifiedon,
      installedon: s.installedon,
      description: s.description,
      publisherName: s.publisherid?.friendlyname
    };
  }

  private static _mapEnvVar(d: IRawEnvVarDef): IEnvironmentVariable {
    const values = d.environmentvariabledefinition_environmentvariablevalue || [];
    return {
      schemaname: d.schemaname,
      displayname: d.displayname || d.schemaname,
      type: d.type,
      defaultValue: d.defaultvalue,
      sourceValue: values.length > 0 ? values[0].value : undefined
    };
  }
}
