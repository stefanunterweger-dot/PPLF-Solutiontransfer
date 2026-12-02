import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IHistoryEntry } from '../models/types';
import { toApiError } from './http';

/** Interne Feldnamen der Protokoll-Liste (siehe scripts/New-PowerPlatformTransferLogList.ps1). */
export const LOG_FIELDS = {
  solutionName: 'PPLFSolutionName',
  version: 'PPLFSolutionVersion',
  sourceEnv: 'PPLFSourceEnvironment',
  targetEnv: 'PPLFTargetEnvironment',
  managed: 'PPLFManaged',
  status: 'PPLFStatus',
  message: 'PPLFMessage',
  duration: 'PPLFDurationSec',
  kind: 'PPLFTransferType'
};

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Listen-ID landet im REST-Pfad → nur echte GUIDs zulassen */
function checkListId(listId: string): string {
  if (!GUID_RE.test(listId || '')) {
    throw new Error('Ungültige Protokoll-Liste. Bitte in den Webpart-Einstellungen neu auswählen.');
  }
  return listId;
}

const KIND_TEXT: Record<string, string> = { solution: 'Solution', flow: 'Flow', app: 'App', agent: 'Agent' };

function kindFromText(text: string | undefined): 'solution' | 'flow' | 'app' | 'agent' | undefined {
  const t = (text || '').toLowerCase();
  return t === 'flow' ? 'flow' : t === 'app' ? 'app' : t === 'agent' ? 'agent' : t === 'solution' ? 'solution' : undefined;
}

export interface ILogEntry {
  /** solution | flow | app | agent */
  kind?: string;
  title: string;
  solutionName: string;
  version: string;
  sourceEnv: string;
  targetEnv: string;
  managed: boolean;
  status: 'Erfolgreich' | 'Fehlgeschlagen' | 'Nur Export';
  message: string;
  durationSec: number;
}

const NOMETA = 'application/json;odata=nometadata';
const NO_KIND_KEY = 'pplf-solutiontransfer-log-nokind-v1';

/** Ältere Protokoll-Liste ohne Spalte „Typ“? (für diese Browser-Sitzung gemerkt – spart den Fehlversuch) */
function listHasNoKind(listId: string): boolean {
  try {
    return (sessionStorage.getItem(NO_KIND_KEY) || '').toLowerCase().indexOf(listId.toLowerCase()) >= 0;
  } catch {
    return false;
  }
}

function rememberNoKind(listId: string): void {
  try {
    const current = sessionStorage.getItem(NO_KIND_KEY) || '';
    if (current.toLowerCase().indexOf(listId.toLowerCase()) < 0) {
      sessionStorage.setItem(NO_KIND_KEY, `${current}|${listId.toLowerCase()}`);
    }
  } catch {
    // egal
  }
}

export interface IHistoryPage {
  items: IHistoryEntry[];
  /** Es gibt ältere Einträge („Weitere laden“) */
  more: boolean;
}

export class LogService {
  /** Zuletzt geladener Verlauf (Wechsel zwischen den Reitern lädt nicht neu) */
  private _historyCache: { key: string; promise: Promise<IHistoryPage> } | undefined;

  constructor(private _spHttp: SPHttpClient, private _webUrl: string) {}

  /** Zwischengespeicherten Verlauf verwerfen („Neu laden“). */
  public clearHistoryCache(): void {
    this._historyCache = undefined;
  }

  public async getLists(): Promise<{ id: string; title: string }[]> {
    const url = `${this._webUrl}/_api/web/lists?$select=Id,Title&$filter=Hidden eq false and BaseTemplate eq 100&$orderby=Title`;
    const response = await this._spHttp.get(url, SPHttpClient.configurations.v1, { headers: { Accept: NOMETA } });
    if (!response.ok) {
      throw await toApiError(response);
    }
    const data = await response.json() as { value: { Id: string; Title: string }[] };
    return data.value.map(l => ({ id: l.Id, title: l.Title }));
  }

  public async write(listId: string, entry: ILogEntry): Promise<void> {
    const body: Record<string, unknown> = {
      Title: entry.title.substring(0, 255),
      [LOG_FIELDS.solutionName]: entry.solutionName,
      [LOG_FIELDS.version]: entry.version,
      [LOG_FIELDS.sourceEnv]: entry.sourceEnv.substring(0, 255),
      [LOG_FIELDS.targetEnv]: entry.targetEnv.substring(0, 255),
      [LOG_FIELDS.managed]: entry.managed,
      [LOG_FIELDS.status]: entry.status,
      [LOG_FIELDS.message]: entry.message.substring(0, 60000),
      [LOG_FIELDS.duration]: entry.durationSec
    };
    if (entry.kind && !listHasNoKind(listId)) {
      body[LOG_FIELDS.kind] = KIND_TEXT[entry.kind] || entry.kind;
    }
    const post = (b: Record<string, unknown>): Promise<SPHttpClientResponse> => this._spHttp.post(
      `${this._webUrl}/_api/web/lists(guid'${checkListId(listId)}')/items`,
      SPHttpClient.configurations.v1,
      {
        headers: { 'Accept': NOMETA, 'Content-Type': NOMETA },
        body: JSON.stringify(b)
      });
    let response = await post(body);
    if (!response.ok && response.status === 400 && body[LOG_FIELDS.kind] !== undefined) {
      // Ältere Liste ohne Spalte "Typ" – ohne diese Spalte erneut schreiben
      delete body[LOG_FIELDS.kind];
      response = await post(body);
      if (response.ok) {
        rememberNoKind(listId);
      }
    }
    if (!response.ok) {
      throw await toApiError(response);
    }
  }

  /**
   * Verlauf (neueste zuerst), seitenweise zu `top` Einträgen.
   * `authorId`: nur Einträge dieser Person (zusätzlich zur Listeneinstellung „nur eigene Elemente“).
   * `beforeId`: ältere Einträge nachladen. `cacheToken`: gleicher Wert = zwischengespeichertes Ergebnis verwenden.
   */
  public getHistory(listId: string, opts: { top?: number; authorId?: number; beforeId?: number; cacheToken?: string } = {}): Promise<IHistoryPage> {
    const key = `${listId}|${opts.authorId || ''}|${opts.top || 50}|${opts.cacheToken || ''}`;
    if (opts.beforeId === undefined && opts.cacheToken !== undefined && this._historyCache && this._historyCache.key === key) {
      return this._historyCache.promise;
    }
    const promise = this._loadHistory(listId, opts.top || 50, opts.authorId, opts.beforeId);
    if (opts.beforeId === undefined && opts.cacheToken !== undefined) {
      const entry = { key, promise };
      this._historyCache = entry;
      promise.catch(() => { if (this._historyCache === entry) { this._historyCache = undefined; } });
    }
    return promise;
  }

  private async _loadHistory(listId: string, top: number, authorId?: number, beforeId?: number): Promise<IHistoryPage> {
    const f = LOG_FIELDS;
    const base = ['Id', 'Title', 'Created', 'Author/Title', f.solutionName, f.version, f.sourceEnv, f.targetEnv,
      f.managed, f.status, f.message, f.duration];
    const filters: string[] = [];
    if (authorId !== undefined && isFinite(authorId)) {
      filters.push(`AuthorId eq ${Math.floor(authorId)}`); // Spalte „Author“ ist indiziert (Listen-Skript)
    }
    if (beforeId !== undefined && isFinite(beforeId)) {
      filters.push(`Id lt ${Math.floor(beforeId)}`);
    }
    const url = (fields: string[]): string =>
      `${this._webUrl}/_api/web/lists(guid'${checkListId(listId)}')/items?$select=${fields.join(',')}&$expand=Author` +
      `${filters.length ? `&$filter=${encodeURIComponent(filters.join(' and '))}` : ''}&$orderby=Id desc&$top=${top + 1}`;
    const noKind = listHasNoKind(listId);
    let response = await this._spHttp.get(url(noKind ? base : [...base, f.kind]), SPHttpClient.configurations.v1, { headers: { Accept: NOMETA } });
    if (!response.ok && response.status === 400 && !noKind) {
      // Ältere Protokoll-Listen ohne Spalte "Typ"
      response = await this._spHttp.get(url(base), SPHttpClient.configurations.v1, { headers: { Accept: NOMETA } });
      if (response.ok) {
        rememberNoKind(listId);
      }
    }
    if (!response.ok) {
      throw await toApiError(response);
    }
    const data = await response.json() as { value: Record<string, unknown>[] };
    const more = data.value.length > top;
    const items = data.value.slice(0, top).map(i => ({
      id: i.Id as number,
      title: (i.Title as string) || '',
      solutionName: (i[f.solutionName] as string) || '',
      version: (i[f.version] as string) || '',
      sourceEnv: (i[f.sourceEnv] as string) || '',
      targetEnv: (i[f.targetEnv] as string) || '',
      managed: !!i[f.managed],
      status: (i[f.status] as string) || '',
      message: (i[f.message] as string) || '',
      durationSec: (i[f.duration] as number) || 0,
      created: i.Created as string,
      author: ((i.Author as { Title?: string }) || {}).Title || '',
      // Ältere Listen ohne Spalte "Typ": Art aus dem Namen des Transfer-Pakets ableiten (pplf_xfer_<art>_…)
      kind: kindFromText(i[f.kind] as string | undefined) ||
        kindFromText((/^pplf_xfer_(flow|app|agent)_/i.exec((i[f.solutionName] as string) || '') || ['', ''])[1])
    }));
    return { items, more };
  }
}
