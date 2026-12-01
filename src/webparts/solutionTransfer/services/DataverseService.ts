import { AadHttpClient, AadHttpClientFactory } from '@microsoft/sp-http';
import { IAccessCheck, IConnectionReference, IEnvironmentVariable, ISolution, ISolutionContent, ITransferObject } from '../models/types';
import { ApiError, chunk, delay, isApiError, odataString, requestJson } from './http';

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

  private async _checkAccess(privilegeNames: string[]): Promise<IAccessCheck> {
    const unknown: Record<string, boolean | undefined> = {};
    privilegeNames.forEach(n => { unknown[n] = undefined; });
    let userId: string;
    try {
      const who = await this._get<{ UserId: string }>('WhoAmI');
      userId = who.UserId;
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
    const res = await this._get<{ Detail: { EnvironmentId?: string; FriendlyName?: string; UniqueName?: string; UrlName?: string } }>(
      `RetrieveCurrentOrganization(AccessType=@p1)?@p1=${encodeURIComponent("Microsoft.Dynamics.CRM.EndpointAccessType'Default'")}`);
    return {
      environmentId: res.Detail.EnvironmentId || '',
      friendlyName: res.Detail.FriendlyName || res.Detail.UrlName || this.instanceUrl,
      uniqueName: res.Detail.UniqueName || ''
    };
  }

  // ---------------------------------------------------------------- Inhalt & Abhängigkeiten

  /** Übersicht über die Root-Komponenten einer Solution (Apps, Flows, Tabellen …). */
  public async getSolutionContent(solutionId: string): Promise<ISolutionContent> {
    // Nur Root-Komponenten (ohne Spalten/Formulare/Ansichten einer Tabelle).
    // rootsolutioncomponentid ist ein Uniqueidentifier (kein Lookup) → kein _..._value
    const rows = await this._getAll<{ componenttype: number; objectid: string }>(
      `solutioncomponents?$select=componenttype,objectid&$filter=${encodeURIComponent(`_solutionid_value eq ${solutionId} and rootsolutioncomponentid eq null`)}`);
    const connRefType = await this._getConnectionReferenceTypeCode();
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
    rows.forEach(r => {
      const type = Number(r.componenttype);
      if (type === 29) {
        workflowIds.push(r.objectid);
      } else if (connRefType !== undefined && type === connRefType) {
        add('connref', 'Verbindungsreferenzen');
      } else {
        const label = DataverseService.componentTypeLabel(type);
        add(`t${type}`, label);
      }
    });

    // Prozesse nach Kategorie unterscheiden (Cloud-Flow, Geschäftsregel, …) inkl. Namen
    for (const part of chunk(workflowIds, 40)) {
      try {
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
      } catch {
        part.forEach(() => add('wf', 'Prozesse'));
      }
    }

    const list = Array.from(groups.values()).sort((a, b) => b.count - a.count || a.label.localeCompare(b.label, 'de'));
    list.forEach(g => { if (g.names) { g.names.sort((a, b) => a.localeCompare(b, 'de')); } });
    return {
      groups: list,
      total: rows.length,
      hasPlugins: rows.some(r => [90, 91, 92, 93].indexOf(Number(r.componenttype)) >= 0),
      hasSecurityRoles: rows.some(r => Number(r.componenttype) === 20),
      hasTables: rows.some(r => [1, 2].indexOf(Number(r.componenttype)) >= 0),
      hasBusinessRules: wfFlags.br,
      hasBusinessProcessFlows: wfFlags.bpf,
      hasRealtimeProcesses: wfFlags.rt
    };
  }

  /** Komponenten, die die Solution benötigt, die aber nicht in ihr enthalten sind. */
  public async getMissingDependencies(uniqueName: string): Promise<IRawDependency[]> {
    const client = await this._clientPromise;
    const url = `${this._api}RetrieveMissingDependencies(SolutionUniqueName=@p1)?@p1=${encodeURIComponent(odataString(uniqueName))}`;
    const res = await requestJson<IODataList<IRawDependency> | undefined>(client, 'GET', url);
    return res && res.value ? res.value : [];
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

  /** Lesbarer Name einer Komponente (Best effort, sonst Typ + ID). */
  public async getComponentName(type: number, objectId: string, parentId?: string): Promise<string> {
    const typeLabel = DataverseService.componentTypeLabel(type, true);
    try {
      switch (type) {
        case 1: {
          const e = await this._get<{ LogicalName: string; DisplayName?: { UserLocalizedLabel?: { Label?: string } } }>(
            `EntityDefinitions(${objectId})?$select=LogicalName,DisplayName`);
          return `Tabelle „${e.DisplayName?.UserLocalizedLabel?.Label || e.LogicalName}“ (${e.LogicalName})`;
        }
        case 2: {
          if (parentId) {
            const a = await this._get<{ LogicalName: string; DisplayName?: { UserLocalizedLabel?: { Label?: string } } }>(
              `EntityDefinitions(${parentId})/Attributes(${objectId})?$select=LogicalName,DisplayName`);
            const t = await this._get<{ LogicalName: string }>(`EntityDefinitions(${parentId})?$select=LogicalName`);
            return `Spalte „${a.DisplayName?.UserLocalizedLabel?.Label || a.LogicalName}“ (${t.LogicalName}.${a.LogicalName})`;
          }
          break;
        }
        case 29: {
          const w = await this._get<{ name: string }>(`workflows(${objectId})?$select=name`);
          return `Prozess/Flow „${w.name}“`;
        }
        case 300: {
          const c = await this._get<{ displayname?: string; name?: string }>(`canvasapps(${objectId})?$select=displayname,name`);
          return `Canvas-App „${c.displayname || c.name}“`;
        }
        case 61: {
          const w = await this._get<{ name: string }>(`webresourceset(${objectId})?$select=name`);
          return `Webressource „${w.name}“`;
        }
        case 380: {
          const v = await this._get<{ schemaname: string; displayname?: string }>(
            `environmentvariabledefinitions(${objectId})?$select=schemaname,displayname`);
          return `Umgebungsvariable „${v.displayname || v.schemaname}“`;
        }
        case 20: {
          const r = await this._get<{ name: string }>(`roles(${objectId})?$select=name`);
          return `Sicherheitsrolle „${r.name}“`;
        }
        case 80: {
          const m = await this._get<{ name: string }>(`appmodules(${objectId})?$select=name`);
          return `Model-driven App „${m.name}“`;
        }
        default: {
          const connRefType = await this._getConnectionReferenceTypeCode();
          if (connRefType !== undefined && type === connRefType) {
            const c = await this._get<{ connectionreferencedisplayname?: string; connectionreferencelogicalname: string }>(
              `connectionreferences(${objectId})?$select=connectionreferencedisplayname,connectionreferencelogicalname`);
            return `Verbindungsreferenz „${c.connectionreferencedisplayname || c.connectionreferencelogicalname}“`;
          }
        }
      }
    } catch {
      // Name nicht ermittelbar
    }
    return `${typeLabel} (${objectId.substring(0, 8)}…)`;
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
        .then(r => r.ObjectTypeCode, () => undefined);
      this._typeCodes.set(logicalName, p);
    }
    return p;
  }

  /**
   * Flows, Canvas-Apps oder Agents in diesem Environment (nur was in Dataverse liegt).
   * Serverseitig gefiltert (Suche, "nur meine") und auf 200 Einträge begrenzt – bei großen Environments suchen.
   */
  public async listObjects(kind: 'flow' | 'app' | 'agent', search: string, onlyMine: boolean): Promise<{ items: ITransferObject[]; more: boolean }> {
    const me = await this.getUserId().then(id => id, () => undefined);
    const userId = onlyMine ? me : undefined;
    const term = (search || '').trim().replace(/'/g, "''");
    const filters: string[] = [];
    let path: string;
    if (kind === 'flow') {
      filters.push('category eq 5', 'type eq 1', 'ismanaged eq false');
      if (term) { filters.push(`contains(name,'${term}')`); }
      if (userId) { filters.push(`_ownerid_value eq ${userId}`); }
      path = `workflows?$select=workflowid,name,statecode,modifiedon,_ownerid_value&$orderby=name&$top=201&$filter=${encodeURIComponent(filters.join(' and '))}`;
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
      path = `bots?$select=botid,name,schemaname,statuscode,publishedon,modifiedon,_ownerid_value&$orderby=name&$top=201&$filter=${encodeURIComponent(filters.join(' and '))}`;
    }
    const res = await this._get<IODataList<Record<string, unknown>>>(path);
    const rows = res.value || [];
    const items: ITransferObject[] = rows.map(r => {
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
    return { items: items.slice(0, 200), more: items.length > 200 };
  }

  /** Herausgeber für Transfer-Pakete: "CDS Default Publisher", sonst Herausgeber der Default-Solution. */
  private async _getTransferPublisherId(): Promise<string> {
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
  public async ensureTransferSolution(uniqueName: string, friendlyName: string, version: string): Promise<ISolution> {
    const existing = await this.getSolutionByUniqueName(uniqueName);
    if (existing) {
      if (existing.ismanaged) {
        throw new Error('In dieser Umgebung ist das Objekt eine fertige, schreibgeschützte Version (aus einem früheren Transfer). ' +
          'Bitte aus der ursprünglichen Umgebung übertragen.');
      }
      await this.setSolutionVersion(existing.solutionid, version);
      return { ...existing, version };
    }
    const publisherId = await this._getTransferPublisherId();
    await requestJson(await this._clientPromise, 'POST', `${this._api}solutions`, {
      uniquename: uniqueName,
      friendlyname: friendlyName.substring(0, 255),
      version,
      description: 'Hilfs-Lösung des Webparts "Solution Transfer". In der Quelle nach dem Transfer überflüssig (wird automatisch gelöscht). ' +
        'Im Ziel als verwaltete Version installiert: NICHT löschen – das würde das übertragene Objekt entfernen.',
      'publisherid@odata.bind': `/publishers(${publisherId})`
    });
    const created = await this.getSolutionByUniqueName(uniqueName);
    if (!created) {
      throw new Error('Das Transfer-Paket konnte nicht angelegt werden.');
    }
    return created;
  }

  /** Nimmt eine Komponente (inkl. benötigter Komponenten) in eine Solution auf. */
  public async addSolutionComponent(solutionUniqueName: string, componentId: string, componentType: number, addRequired: boolean): Promise<void> {
    await this._post('AddSolutionComponent', {
      ComponentId: componentId,
      ComponentType: componentType,
      SolutionUniqueName: solutionUniqueName,
      AddRequiredComponents: addRequired,
      DoNotIncludeSubcomponents: false
    });
  }

  /**
   * Löscht liegen gebliebene eigene Transfer-Pakete (z. B. nach geschlossenem Browser-Tab), älter als die angegebene Zeit.
   * Nicht verwaltete Solutions: nur der Container wird gelöscht, die Komponenten bleiben erhalten.
   */
  public async deleteStaleTransferPackages(keepUniqueName: string, olderThanHours: number): Promise<void> {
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
    let removed = 0;
    for (const r of rows) {
      try {
        const e = await this._get<{ IsManaged?: boolean }>(`EntityDefinitions(${r.objectid})?$select=IsManaged`);
        if (e.IsManaged) {
          await this._post('RemoveSolutionComponent', { ComponentId: r.objectid, ComponentType: 1, SolutionUniqueName: solutionUniqueName });
          removed++;
        }
      } catch {
        // einzelne Tabelle nicht prüfbar – bleibt im Paket
      }
    }
    return removed;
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
      await delay(5000);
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
