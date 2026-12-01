import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IConnectionReference, IEnvironmentVariable, ISolution } from '../models/types';
import { ApiError, chunk, delay, odataString, requestJson } from './http';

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

export interface IImportFailure {
  component: string;
  error: string;
}

/** Fortschritts-Callback: Text + optional Prozent (0–100). */
export type ProgressCallback = (text: string, percent?: number) => void;

const ASYNC_POLL_MS = 5000;
const ASYNC_TIMEOUT_MS = 90 * 60 * 1000;
const SYSTEM_SOLUTIONS = ['Default', 'Active', 'Basic', 'Cr', 'System'];

/**
 * Dataverse-Web-API eines Environments (im Kontext des angemeldeten Benutzers).
 */
export class DataverseService {
  private static _instances = new Map<string, DataverseService>();

  public readonly instanceUrl: string;
  private readonly _api: string;
  private readonly _clientPromise: Promise<AadHttpClient>;
  private _connRefTypeCode: number | undefined;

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
  public async getSolutions(onlyUnmanaged: boolean): Promise<ISolution[]> {
    let filter = 'isvisible eq true';
    if (onlyUnmanaged) {
      filter += ' and ismanaged eq false';
    }
    const raw = await this._getAll<IRawSolution>(
      `solutions?$select=solutionid,uniquename,friendlyname,version,ismanaged,modifiedon,installedon,description` +
      `&$expand=publisherid($select=friendlyname)&$filter=${encodeURIComponent(filter)}&$orderby=friendlyname`);
    return raw
      .filter(s => SYSTEM_SOLUTIONS.indexOf(s.uniquename) < 0)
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

  public async publishAll(): Promise<void> {
    await this._post('PublishAllXml', {});
  }

  // ------------------------------------------- Umgebungsvariablen / Verbindungsreferenzen

  /** Umgebungsvariablen einer Solution inkl. aktuellem Wert. */
  public async getSolutionEnvironmentVariables(solutionId: string): Promise<IEnvironmentVariable[]> {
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
  public async getSolutionConnectionReferences(solutionId: string): Promise<IConnectionReference[]> {
    const typeCode = await this._getConnectionReferenceTypeCode();
    if (typeCode === undefined) {
      return [];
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
        connectorId: r.connectorid || ''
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
    componentParameters: unknown[]
  ): Promise<{ asyncOperationId: string; importJobId: string }> {
    const body: Record<string, unknown> = {
      OverwriteUnmanagedCustomizations: options.overwriteUnmanaged,
      PublishWorkflows: options.publishWorkflows,
      HoldingSolution: options.holdingSolution,
      SkipProductUpdateDependencies: false,
      ConvertToManaged: false,
      CustomizationFile: customizationFile
    };
    if (componentParameters.length > 0) {
      body.ComponentParameters = componentParameters;
    }
    const result = await this._post<{ AsyncOperationId: string; ImportJobKey: string }>('ImportSolutionAsync', body);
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

  /** Liest fehlgeschlagene Komponenten und fehlende Abhängigkeiten aus dem Import-Job. */
  public async getImportFailures(importJobId: string): Promise<IImportFailure[]> {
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
    } catch {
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
    while (Date.now() - started < ASYNC_TIMEOUT_MS) {
      await delay(ASYNC_POLL_MS);
      let op: IAsyncOperation;
      try {
        op = await this._get<IAsyncOperation>(
          `asyncoperations(${asyncOperationId})?$select=statecode,statuscode,message,friendlymessage`);
      } catch (e) {
        // Kurzzeitige Fehler (z. B. 429/503) tolerieren
        const err = e as ApiError;
        if (err.status === 429 || err.status >= 500) {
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
      let percent: number | undefined;
      if (importJobId) {
        percent = await this.getImportProgress(importJobId);
      }
      onProgress(`${label} läuft … (${elapsed}${percent !== undefined ? `, ${Math.round(percent)} %` : ''})`, percent);
    }
    return { succeeded: false, message: `${label}: Zeitüberschreitung nach ${ASYNC_TIMEOUT_MS / 60000} Minuten. Bitte im Maker-Portal unter "Solutions > Verlauf" prüfen.` };
  }

  // ---------------------------------------------------------------- intern

  private async _getConnectionReferenceTypeCode(): Promise<number | undefined> {
    if (this._connRefTypeCode === undefined) {
      try {
        const def = await this._get<{ ObjectTypeCode: number }>(`EntityDefinitions(LogicalName='connectionreference')?$select=ObjectTypeCode`);
        this._connRefTypeCode = def.ObjectTypeCode;
      } catch {
        return undefined;
      }
    }
    return this._connRefTypeCode;
  }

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
    return err instanceof ApiError &&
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
