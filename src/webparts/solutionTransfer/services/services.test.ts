/// <reference types="jest" />
/* eslint-disable @typescript-eslint/no-require-imports */
// SPFx-Bibliothek durch eine kleine Attrappe ersetzen (die Dienste brauchen nur Konfigurations-Konstanten).
// Die Dienste werden danach per require geladen, damit die Attrappe sicher greift.
jest.mock('@microsoft/sp-http', () => ({
  AadHttpClient: { configurations: { v1: {} } },
  SPHttpClient: { configurations: { v1: {} } }
}));
import { MAX_RETRIES, pollDelayMs, PromiseCache, retryDelayMs, shouldRetry } from './throttle';
import { parseFlowConnections } from './flowConnections';
import {
  checkViews, countAdminOnly, discoveryOnly, envCacheKey, IBapEnvironment, mergeEnvironments, readEnvCache, skuFromOrganizationType
} from './environments';
const http = require('./http') as typeof import('./http');
const preflight = require('./PreflightService') as typeof import('./PreflightService');
const logs = require('./LogService') as typeof import('./LogService');
const dataverse = require('./DataverseService') as typeof import('./DataverseService');

interface IFakeResponse { ok: boolean; status: number; statusText: string; headers: { get: (n: string) => string | undefined }; text: () => Promise<string>; json: () => Promise<unknown> }

function response(status: number, body: unknown = {}, headers: Record<string, string> = {}): IFakeResponse {
  const text = typeof body === 'string' ? body : JSON.stringify(body);
  return {
    ok: status >= 200 && status < 300, status, statusText: String(status),
    headers: { get: (n: string) => headers[n] || headers[n.toLowerCase()] || undefined },
    text: () => Promise.resolve(text),
    json: () => Promise.resolve(JSON.parse(text))
  };
}

describe('Drosselung und Wiederholung', () => {
  it('wiederholt 429 immer, 503/504 nur bei Lese-Aufrufen', () => {
    expect(shouldRetry(429, 'POST')).toBe(true);
    expect(shouldRetry(503, 'GET')).toBe(true);
    expect(shouldRetry(504, 'POST')).toBe(false);
    expect(shouldRetry(500, 'GET')).toBe(false);
    expect(shouldRetry(404, 'GET')).toBe(false);
  });

  it('beachtet Retry-After (Sekunden und HTTP-Datum) und begrenzt die Wartezeit', () => {
    expect(retryDelayMs(1, '3')).toBe(3000);
    expect(retryDelayMs(1, '600')).toBe(60000);
    const now = Date.parse('2026-12-02T10:00:00Z');
    expect(retryDelayMs(1, 'Wed, 02 Dec 2026 10:00:05 GMT', now)).toBe(5000);
    // ohne Angabe: 1 s / 2 s / 4 s (± Zufall)
    expect(retryDelayMs(1, undefined, now, 0.5)).toBe(1000);
    expect(retryDelayMs(3, undefined, now, 0.5)).toBe(4000);
    expect(retryDelayMs(2, 'unsinn', now, 0)).toBe(1500);
  });

  it('fragt lange Vorgänge seltener ab (und im verborgenen Tab höchstens alle 30 s)', () => {
    expect(pollDelayMs(10 * 1000)).toBe(5000);
    expect(pollDelayMs(2 * 60 * 1000)).toBe(10000);
    expect(pollDelayMs(10 * 60 * 1000)).toBe(20000);
    expect(pollDelayMs(40 * 60 * 1000)).toBe(30000);
    expect(pollDelayMs(10 * 1000, true)).toBe(30000);
    // 10-Minuten-Vorgang: deutlich weniger Abfragen als im festen 5-s-Takt (120)
    let t = 0;
    let n = 0;
    while (t < 10 * 60 * 1000) { t += pollDelayMs(t); n++; }
    expect(n).toBeLessThan(55);
  });

  it('requestJson wiederholt nach 429 und liefert dann das Ergebnis', async () => {
    jest.useFakeTimers();
    const calls: string[] = [];
    const queue = [response(429, {}, { 'Retry-After': '1' }), response(200, { value: [1] })];
    const client = { fetch: (url: string) => { calls.push(url); return Promise.resolve(queue.shift()); } };
    const p = http.requestJson<{ value: number[] }>(client as never, 'GET', 'https://x/api');
    await jest.advanceTimersByTimeAsync(1000);
    await expect(p).resolves.toEqual({ value: [1] });
    expect(calls.length).toBe(2);
    jest.useRealTimers();
  });

  it('requestJson gibt nach höchstens drei Wiederholungen auf', async () => {
    jest.useFakeTimers();
    let count = 0;
    const client = { fetch: () => { count++; return Promise.resolve(response(429, { error: { message: 'Zu viele Anfragen' } }, { 'Retry-After': '1' })); } };
    const p = http.requestJson(client as never, 'GET', 'https://x/api');
    const caught = p.catch(e => e);
    await jest.advanceTimersByTimeAsync(10000);
    const err = await caught as { status: number; message: string };
    expect(err.status).toBe(429);
    expect(count).toBe(MAX_RETRIES + 1);
    jest.useRealTimers();
  });

  it('requestJson wiederholt einen schreibenden Aufruf nach 504 nicht', async () => {
    let count = 0;
    const client = { fetch: () => { count++; return Promise.resolve(response(504, 'Gateway Timeout')); } };
    await expect(http.requestJson(client as never, 'POST', 'https://x/api', {})).rejects.toMatchObject({ status: 504 });
    expect(count).toBe(1);
  });
});

describe('Zwischenspeicher', () => {
  it('teilt gleichzeitige Anfragen, läuft ab und merkt sich keine Fehler', async () => {
    const cache = new PromiseCache(1000);
    let loads = 0;
    const load = (): Promise<number> => { loads++; return Promise.resolve(loads); };
    await Promise.all([cache.get('a', load, 0), cache.get('a', load, 10)]);
    expect(loads).toBe(1);
    await cache.get('a', load, 2000);
    expect(loads).toBe(2);
    await expect(cache.get('b', () => Promise.reject(new Error('x')), 0)).rejects.toThrow('x');
    await Promise.resolve();
    await expect(cache.get('b', () => Promise.resolve(5), 1)).resolves.toBe(5);
    cache.clear('a');
    await cache.get('a', load, 2001);
    expect(loads).toBe(3);
  });
});

describe('Flow-Verbindungen', () => {
  it('unterscheidet Verbindungsreferenzen und eingebettete Verbindungen', () => {
    const clientdata = JSON.stringify({ properties: { connectionReferences: {
      shared_sharepointonline: { api: { name: 'shared_sharepointonline' }, connection: { connectionReferenceLogicalName: 'pplf_sp' } },
      shared_office365: { connectionName: 'shared-office365-123', source: 'Embedded', id: '/providers/Microsoft.PowerApps/apis/shared_office365' },
      shared_teams_1: { api: { name: 'shared_teams' }, connection: { name: 'shared-teams-abc' } }
    } } });
    const info = parseFlowConnections(clientdata);
    expect(info.viaReference).toEqual(['shared_sharepointonline']);
    expect(info.embedded).toEqual(['shared_office365', 'shared_teams']);
  });

  it('meldet bei unlesbaren Daten keine Warnung', () => {
    expect(parseFlowConnections('{kaputt').embedded).toEqual([]);
    expect(parseFlowConnections(undefined).embedded).toEqual([]);
  });
});

describe('Umgebungsliste', () => {
  const bap = (id: string, url: string, sku: string = 'Sandbox'): IBapEnvironment => ({
    name: id, location: 'europe', properties: { displayName: `Umgebung ${id}`, environmentSku: sku, linkedEnvironmentMetadata: { instanceUrl: url } }
  });

  it('übersetzt den Organisationstyp vorsichtig (Unbekanntes bleibt „Unbekannt“ = wie Produktion)', () => {
    expect(skuFromOrganizationType(0)).toBe('Production');
    expect(skuFromOrganizationType('CustomerTest')).toBe('Sandbox');
    expect(skuFromOrganizationType('13')).toBe('Developer');
    expect(skuFromOrganizationType(99)).toBe('Unbekannt');
    expect(skuFromOrganizationType(undefined)).toBe('Unbekannt');
  });

  it('ignoriert 401/403 einer Sicht, meldet aber Drosselung und Serverfehler', () => {
    const ok = { ok: true as const, v: [bap('a', 'https://a.crm4.dynamics.com/')] };
    expect(checkViews({ ok: false, e: { status: 403 } }, ok).user.length).toBe(1);
    expect(() => checkViews({ ok: false, e: { status: 429 } }, ok)).toThrow();
    expect(() => checkViews({ ok: false, e: { status: 401 } }, { ok: false, e: { status: 500 } })).toThrow();
  });

  it('führt die BAP-Sichten ohne Doppelte zusammen – nur Umgebungen mit Dataverse, ohne Global Discovery', () => {
    const admin = [bap('a', 'https://a.crm4.dynamics.com/'), bap('ohne-dataverse', ''), bap('x', 'https://x.crm4.dynamics.com')];
    const user = [bap('A', 'https://a.crm4.dynamics.com'), bap('b', 'https://b.crm4.dynamics.com'), bap('basic', '')];
    const list = mergeEnvironments(admin, user);
    expect(list.map(e => e.id).sort()).toEqual(['A', 'b', 'x']);
    // nur „x“ kommt allein über die Admin-Sicht
    expect(countAdminOnly(admin, user)).toBe(1);
  });

  it('ergänzt Discovery-Umgebungen, die in keiner BAP-Sicht stehen (ohne bekannte, unsichere oder deaktivierte)', () => {
    const known = mergeEnvironments([], [bap('a', 'https://a.crm4.dynamics.com')]);
    const list = discoveryOnly([
      { EnvironmentId: 'a', Url: 'https://a.crm4.dynamics.com', FriendlyName: 'doppelt' },
      { EnvironmentId: 'z', Url: 'https://A.crm4.dynamics.com/', FriendlyName: 'gleiche Adresse' },
      { EnvironmentId: 'c', Url: 'https://c.crm4.dynamics.com/', FriendlyName: 'Nur Customizer', OrganizationType: 5, State: 0 },
      // eslint-disable-next-line no-script-url
      { EnvironmentId: 'd', Url: 'javascript:alert(1)', FriendlyName: 'unsicher' },
      { EnvironmentId: 'e', Url: 'https://e.crm4.dynamics.com', FriendlyName: 'deaktiviert', State: 1 }
    ], known);
    expect(list.map(e => e.id)).toEqual(['c']);
    expect(list[0].sku).toBe('Sandbox');
    expect(list[0].instanceUrl).toBe('https://c.crm4.dynamics.com');
    expect(list[0].viaDiscovery).toBe(true);
  });

  it('nutzt den Zwischenspeicher 4 h ohne Aufruf, bis 24 h mit Erneuerung im Hintergrund', () => {
    const now = Date.parse('2026-12-02T10:00:00Z');
    const raw = (ageH: number): string => JSON.stringify({ time: now - ageH * 3600000, environments: [{ id: 'a', instanceUrl: 'https://a.crm4.dynamics.com' }], adminCount: 1 });
    expect(readEnvCache(raw(1), now)?.stale).toBe(false);
    expect(readEnvCache(raw(6), now)?.stale).toBe(true);
    expect(readEnvCache(raw(30), now)).toBeUndefined();
    expect(readEnvCache('{"time":"x"}', now)).toBeUndefined();
    expect(envCacheKey('Max@Contoso.com')).toBe(envCacheKey('max@contoso.com'));
  });
});

describe('Rechte', () => {
  it('prüft je Umgebung alle Rechte in einem Aufruf (Quelle und Ziel gemeinsam)', () => {
    preflight.SOURCE_PRIVILEGES.concat(preflight.TARGET_PRIVILEGES).forEach(p => {
      expect(preflight.ACCESS_PRIVILEGES).toContain(p);
    });
  });

  it('verlangt für Flow/App/Agent in der Quelle das Anlegen und Ändern der Hilfs-Lösung', () => {
    const reqs = preflight.sourceRequirements(false, true).filter(r => r.required).map(r => r.privilege);
    expect(reqs).toEqual(expect.arrayContaining(['prvReadSolution', 'prvExportCustomization', 'prvCreateSolution', 'prvWriteSolution']));
    expect(preflight.sourceRequirements(false, false).filter(r => r.required).map(r => r.privilege)).not.toContain('prvWriteSolution');
    expect(preflight.sourceRequirements(true, false).filter(r => r.required).map(r => r.privilege)).toContain('prvWriteSolution');
  });

  it('meldet nur sicher fehlende Pflichtrechte (unbekannt blockiert nicht)', () => {
    const reqs = preflight.targetRequirements({
      solutionExists: false, upgrade: false, backup: false, hasPlugins: true, hasSecurityRoles: false, hasTables: false,
      activateBusinessRules: false, activateBusinessProcessFlows: false, activateRealtimeProcesses: false
    });
    const missing = preflight.missingRequired({ status: 'ok', privileges: { prvCreateSolution: false, prvImportCustomization: undefined, prvCreatePluginAssembly: false, prvReadSolution: true } }, reqs);
    expect(missing.map(m => m.privilege).sort()).toEqual(['prvCreatePluginAssembly', 'prvCreateSolution']);
    expect(preflight.missingRequired({ status: 'error', privileges: {} }, reqs)).toEqual([]);
  });

  it('gleicht benötigte Solutions mit EINEM Aufruf im Ziel ab', async () => {
    let calls = 0;
    const target = {
      getSolutionsByUniqueNames: (names: string[]) => {
        calls++;
        expect(names).toEqual(['CreatorKitCore', 'Andere']);
        return Promise.resolve(new Map([['creatorkitcore', { version: '1.0.0.1' }]]));
      }
    };
    const report = await preflight.checkRequiredSolutionsInTarget(target as never, {
      notInSolution: [], ignored: 0, requiredSolutions: [
        { uniqueName: 'CreatorKitCore', friendlyName: 'Creator Kit', version: '1.0.0.2', components: [] },
        { uniqueName: 'Andere', friendlyName: 'Andere', version: '1.0', components: [] }
      ]
    });
    expect(calls).toBe(1);
    expect(report.requiredSolutions[0]).toMatchObject({ presentInTarget: true, olderInTarget: true, targetVersion: '1.0.0.1' });
    expect(report.requiredSolutions[1]).toMatchObject({ presentInTarget: false });
  });
});

describe('Hilfsfunktionen', () => {
  it('teilt Listen in Blöcke und maskiert OData-Texte', () => {
    expect(http.chunk([1, 2, 3, 4, 5], 2)).toEqual([[1, 2], [3, 4], [5]]);
    expect(http.odataString("O'Brien")).toBe("'O''Brien'");
  });
});

describe('Protokoll-Liste', () => {
  const LIST = '11111111-2222-3333-4444-555555555555';

  it('schreibt die Felder mit den internen Namen aus dem Listen-Skript', async () => {
    let body: Record<string, unknown> = {};
    const sp = { post: (_url: string, _c: unknown, opts: { body: string }) => { body = JSON.parse(opts.body); return Promise.resolve(response(201)); } };
    const svc = new logs.LogService(sp as never, 'https://contoso.sharepoint.com/sites/x');
    await svc.write(LIST, {
      kind: 'flow', title: 'T', solutionName: 'S', version: '1.0', sourceEnv: 'A', targetEnv: 'B', managed: true,
      status: 'Erfolgreich', message: 'M', durationSec: 5
    });
    expect(body).toMatchObject({
      Title: 'T', PPLFSolutionName: 'S', PPLFSolutionVersion: '1.0', PPLFSourceEnvironment: 'A', PPLFTargetEnvironment: 'B',
      PPLFManaged: true, PPLFStatus: 'Erfolgreich', PPLFMessage: 'M', PPLFDurationSec: 5, PPLFTransferType: 'Flow'
    });
  });

  it('lädt nur eigene Einträge seitenweise und merkt sich das Ergebnis', async () => {
    const urls: string[] = [];
    const rows = Array.from({ length: 51 }, (_, i) => ({ Id: 100 - i, Title: `T${i}`, Author: { Title: 'Max' } }));
    const sp = { get: (url: string) => { urls.push(url); return Promise.resolve(response(200, { value: rows })); } };
    const svc = new logs.LogService(sp as never, 'https://contoso.sharepoint.com/sites/x');
    const page = await svc.getHistory(LIST, { top: 50, authorId: 7, cacheToken: '1' });
    expect(page.items.length).toBe(50);
    expect(page.more).toBe(true);
    expect(decodeURIComponent(urls[0])).toContain('AuthorId eq 7');
    await svc.getHistory(LIST, { top: 50, authorId: 7, cacheToken: '1' });
    expect(urls.length).toBe(1);
    await svc.getHistory(LIST, { top: 50, authorId: 7, beforeId: 51 });
    expect(decodeURIComponent(urls[1])).toContain('Id lt 51');
  });

  it('lehnt eine ungültige Listen-ID ab (landet im REST-Pfad)', async () => {
    const svc = new logs.LogService({} as never, 'https://contoso.sharepoint.com/sites/x');
    await expect(svc.getHistory("x')/delete", {})).rejects.toThrow('Ungültige Protokoll-Liste');
  });
});

describe('Dataverse-Dienst', () => {
  /** Kleine Dataverse-Attrappe: Antworten je URL-Muster, alle Aufrufe werden mitgeschrieben. */
  function fakeDataverse(url: string, routes: [RegExp, (u: string, init: { method: string; body?: string }) => IFakeResponse][]): { svc: ReturnType<typeof dataverse.DataverseService.get>; calls: string[] } {
    const calls: string[] = [];
    const client = {
      fetch: (u: string, _c: unknown, init: { method: string; body?: string }) => {
        calls.push(`${init.method} ${decodeURIComponent(u)}`);
        for (const [re, fn] of routes) {
          if (re.test(decodeURIComponent(u))) {
            return Promise.resolve(fn(u, init));
          }
        }
        return Promise.resolve(response(404, { error: { message: 'nicht gefunden' } }));
      }
    };
    const factory = { getClient: () => Promise.resolve(client) };
    return { svc: dataverse.DataverseService.get(factory as never, url), calls };
  }

  it('sperrt die Hilfs-Lösung, wenn eine andere Person sie gerade geändert hat (nicht nach Ersteller)', async () => {
    const recent = new Date(Date.now() - 5 * 60 * 1000).toISOString();
    const { svc } = fakeDataverse('https://sperre1.crm4.dynamics.com', [
      [/WhoAmI/, () => response(200, { UserId: 'ich' })],
      [/solutions\?\$select/, () => response(200, { value: [{ solutionid: 's1', uniquename: 'pplf_xfer_flow_x', friendlyname: 'T', version: '1.0', ismanaged: false,
        modifiedon: recent, _modifiedby_value: 'andere', modifiedby: { fullname: 'Max Muster' }, _createdby_value: 'ich' }] })]
    ]);
    await expect(svc.ensureTransferSolution('pplf_xfer_flow_x', 'T', '1.0.1')).rejects.toThrow('Max Muster überträgt dieses Objekt gerade');
  });

  it('lässt die eigene, kürzlich geänderte Hilfs-Lösung weiterverwenden (auch wenn sie jemand anderes angelegt hat)', async () => {
    const recent = new Date(Date.now() - 5 * 60 * 1000).toISOString();
    const { svc, calls } = fakeDataverse('https://sperre2.crm4.dynamics.com', [
      [/WhoAmI/, () => response(200, { UserId: 'ich' })],
      [/solutions\?\$select/, () => response(200, { value: [{ solutionid: 's1', uniquename: 'pplf_xfer_flow_x', friendlyname: 'T', version: '1.0', ismanaged: false,
        modifiedon: recent, _modifiedby_value: 'ICH', _createdby_value: 'andere' }] })],
      [/solutions\(s1\)/, () => response(204, '')]
    ]);
    const r = await svc.ensureTransferSolution('pplf_xfer_flow_x', 'T', '1.0.1');
    expect(r.existed).toBe(true);
    expect(calls.some(c => c.indexOf('PATCH') === 0)).toBe(true);
  });

  it('meldet bei „nur meine“ ohne Benutzer-ID einen Fehler statt still alle zu zeigen', async () => {
    const { svc } = fakeDataverse('https://mine.crm4.dynamics.com', [
      [/WhoAmI/, () => response(500, { error: { message: 'kaputt' } })],
      [/workflows/, () => response(200, { value: [] })]
    ]);
    await expect(svc.listObjects('flow', '', true)).rejects.toThrow('nicht ermittelt');
  });

  it('blendet Flows aus, die schon in einer Solution stecken (nicht: System-Solutions, Hilfs-Pakete, ausgeblendete Vorlagen)', async () => {
    const { svc, calls } = fakeDataverse('https://inloesung.crm4.dynamics.com', [
      [/WhoAmI/, () => response(200, { UserId: 'ich' })],
      [/solutions\?\$select=solutionid,uniquename,friendlyname/, () => response(200, { value: [
        { solutionid: 's1', uniquename: 'pplf_urlaub', friendlyname: 'Urlaub' },
        { solutionid: 'fd140aad-4df4-11dd-bd17-0019b9312238', uniquename: 'Default', friendlyname: 'Default Solution' },
        { solutionid: 's3', uniquename: 'pplf_xfer_flow_x', friendlyname: 'Hilfs-Paket' },
        { solutionid: 's4', uniquename: 'Work_progress_tracker_ab', friendlyname: 'Vorlage' }] })],
      [/solutioncomponents\?\$select=objectid,_solutionid_value/, u => response(200, { value: decodeURIComponent(u).indexOf('_solutionid_value eq s1') >= 0
        ? [{ objectid: 'F1', _solutionid_value: 's1' }] : [] })],
      [/workflows\?\$select=workflowid,name/, () => response(200, { value: [
        { workflowid: 'f1', name: 'In Solution' }, { workflowid: 'f2', name: 'Ohne Solution' }, { workflowid: 'f3', name: 'Im Hilfs-Paket' }] })]
    ]);
    const r = await svc.listObjects('flow', '', false, ['Work_progress_tracker*']);
    expect(r.items.map(i => i.name)).toEqual(['Im Hilfs-Paket', 'Ohne Solution']);
    // Nur die echte Solution wird abgefragt; es wird eine Zeile mehr gelesen, damit nach dem Ausblenden bis zu 200 übrig bleiben
    expect(calls.filter(c => c.indexOf('solutioncomponents') >= 0)[0]).toContain('_solutionid_value eq s1)');
    expect(calls.filter(c => c.indexOf('workflows?') >= 0)[0]).toContain('$top=202');
  });

  it('filtert eine vollständige Objektliste im Browser und lädt erst nach „neu laden“ erneut', async () => {
    const { svc, calls } = fakeDataverse('https://liste.crm4.dynamics.com', [
      [/WhoAmI/, () => response(200, { UserId: 'ich' })],
      [/workflows/, () => response(200, { value: [
        { workflowid: 'w1', name: 'Urlaub – Antrag', statecode: 1, _ownerid_value: 'ich' },
        { workflowid: 'w2', name: 'Rechnung', statecode: 0, _ownerid_value: 'ich' }
      ] })]
    ]);
    const all = await svc.listObjects('flow', '', true);
    expect(all.items.length).toBe(2);
    const hit = await svc.listObjects('flow', 'urlaub', true);
    expect(hit.items.map(i => i.id)).toEqual(['w1']);
    expect(calls.filter(c => c.indexOf('workflows') >= 0).length).toBe(1);
    svc.invalidateObjectLists();
    await svc.listObjects('flow', '', true);
    expect(calls.filter(c => c.indexOf('workflows') >= 0).length).toBe(2);
  });

  it('löst Namen gebündelt auf: ein Aufruf je Komponententyp', async () => {
    const { svc, calls } = fakeDataverse('https://namen.crm4.dynamics.com', [
      [/EntityDefinitions\(LogicalName='connectionreference'\)/, () => response(200, { ObjectTypeCode: 10001 })],
      [/^https:\/\/namen[^?]+\/workflows\?/, () => response(200, { value: [{ workflowid: 'a', name: 'Flow A' }, { workflowid: 'b', name: 'Flow B' }] })],
      [/roles\?/, () => response(200, { value: [{ roleid: 'r', name: 'Rolle R' }] })]
    ]);
    const names = await svc.resolveComponentNames([{ type: 29, id: 'a' }, { type: 29, id: 'b' }, { type: 20, id: 'r' }]);
    expect(names.get('29|a')).toBe('Prozess/Flow „Flow A“');
    expect(names.get('20|r')).toBe('Sicherheitsrolle „Rolle R“');
    expect(calls.filter(c => c.indexOf('/workflows?') >= 0).length).toBe(1);
    // zweiter Aufruf: aus dem Sitzungsspeicher
    const before = calls.length;
    await svc.resolveComponentNames([{ type: 29, id: 'a' }]);
    expect(calls.length).toBe(before);
  });
});

describe('Rollenfilter der Umgebungsliste', () => {
  const ea = require('./environmentAccess') as typeof import('./environmentAccess');
  const env = (id: string, url: string, viaAdminOnly?: boolean): import('../models/types').IEnvironment =>
    ({ id, displayName: id, sku: 'Sandbox', region: 'europe', instanceUrl: url, isDefault: false, isManaged: false, viaAdminOnly });

  it('entscheidet über Global Discovery vorab: kein Benutzer = ausblenden, System Administrator = anzeigen, sonst prüfen', () => {
    const index = ea.buildDiscoveryIndex([
      { EnvironmentId: 'ADMIN', Url: 'https://admin.crm4.dynamics.com', IsUserSysAdmin: true, State: 0 },
      { EnvironmentId: 'member', Url: 'https://member.crm4.dynamics.com/', IsUserSysAdmin: false, State: 0 },
      { EnvironmentId: 'aus', Url: 'https://aus.crm4.dynamics.com', IsUserSysAdmin: true, State: 1 }
    ], false);
    expect(ea.preDecide(env('admin', 'https://admin.crm4.dynamics.com'), index)).toBe('allow');
    expect(ea.preDecide(env('andere-id', 'https://member.crm4.dynamics.com'), index)).toBe('check');
    expect(ea.preDecide(env('fremd', 'https://fremd.crm4.dynamics.com'), index)).toBe('deny');
    expect(ea.preDecide(env('aus', 'https://aus.crm4.dynamics.com'), index)).toBe('deny');
    // Discovery fehlgeschlagen → Maker-Sicht prüfen, nur-Admin-Umgebungen nicht anfassen
    const failed = ea.buildDiscoveryIndex([], true);
    expect(ea.preDecide(env('fremd', 'https://fremd.crm4.dynamics.com'), failed)).toBe('check');
    expect(ea.preDecide(env('nuradmin', 'https://nuradmin.crm4.dynamics.com', true), failed)).toBe('skip');
    // Discovery fehlerfrei, aber leer → nirgends Dataverse-Benutzer → nichts prüfen (niemand wird angelegt)
    const empty = ea.buildDiscoveryIndex([], false);
    expect(ea.preDecide(env('maker', 'https://maker.crm4.dynamics.com'), empty)).toBe('deny');
    expect(ea.preDecide(env('admin', 'https://admin.crm4.dynamics.com'), ea.buildDiscoveryIndex([{ EnvironmentId: 'admin', IsUserSysAdmin: true }], true))).toBe('check');
  });

  it('verlangt BEIDE Rechte (Anpassungen exportieren UND importieren), wie System Administrator und System Customizer', () => {
    expect(ea.decideFromAccess({ status: 'ok', privileges: { prvExportCustomization: true, prvImportCustomization: true } })).toBe('allow');
    expect(ea.decideFromAccess({ status: 'ok', privileges: { prvExportCustomization: true, prvImportCustomization: false } })).toBe('deny');
    expect(ea.decideFromAccess({ status: 'ok', privileges: { prvExportCustomization: false, prvImportCustomization: false } })).toBe('deny');
    expect(ea.decideFromAccess({ status: 'noAccess', privileges: {} })).toBe('deny');
    // unklar → nicht ausblenden
    expect(ea.decideFromAccess({ status: 'error', privileges: {} })).toBeUndefined();
    expect(ea.decideFromAccess({ status: 'ok', privileges: { prvExportCustomization: true } })).toBeUndefined();
  });

  it('merkt Prüfergebnisse 24 h ohne Aufruf, danach bis 7 Tage als Startwert mit Neuprüfung', () => {
    const t0 = Date.parse('2026-12-02T08:00:00Z');
    const raw1 = ea.writeRoleCache(undefined, { a: 'allow', b: 'deny' }, t0);
    expect(ea.readRoleCache(raw1, t0 + 3600000)).toEqual({ a: { d: 'allow', stale: false }, b: { d: 'deny', stale: false } });
    expect(ea.readRoleCache(raw1, t0 + 30 * 3600000)).toEqual({ a: { d: 'allow', stale: true }, b: { d: 'deny', stale: true } });
    expect(ea.readRoleCache(raw1, t0 + 8 * 24 * 3600000)).toEqual({});
    // erneut geprüft → neuer Zeitpunkt
    const raw2 = ea.writeRoleCache(raw1, { a: 'deny' }, t0 + 30 * 3600000);
    expect(ea.readRoleCache(raw2, t0 + 31 * 3600000).a).toEqual({ d: 'deny', stale: false });
    expect(ea.readRoleCache('{kaputt', t0)).toEqual({});
    expect(ea.roleCacheKey('Max@Contoso.com')).toBe(ea.roleCacheKey('max@contoso.com'));
  });
});

describe('Rollenfilter – Ablauf und Aufrufe', () => {
  const rf = require('./EnvironmentRoleFilter') as typeof import('./EnvironmentRoleFilter');
  const ea = require('./environmentAccess') as typeof import('./environmentAccess');
  const env = (id: string, viaAdminOnly?: boolean): import('../models/types').IEnvironment =>
    ({ id, displayName: id, sku: 'Sandbox', region: 'europe', instanceUrl: `https://${id}.crm4.dynamics.com`, isDefault: false, isManaged: false, viaAdminOnly });

  /** Attrappe: „cust“ in der Adresse = System Customizer (beide Rechte), „exp“ = eigene Rolle nur mit Export, sonst keine Rechte */
  function setup(discovery: { list: import('./environments').IDiscoveryInstance[]; error?: string }): {
    calls: string[]; factory: unknown; pp: { getDiscovery: () => Promise<typeof discovery>; isManual: (id: string) => boolean };
  } {
    const calls: string[] = [];
    const client = {
      fetch: (u: string) => {
        const url = decodeURIComponent(u);
        calls.push(url);
        if (url.indexOf('WhoAmI') >= 0) { return Promise.resolve(response(200, { UserId: 'ich' })); }
        const rows = url.indexOf('cust') >= 0 ? [{ PrivilegeName: 'prvExportCustomization' }, { PrivilegeName: 'prvImportCustomization' }]
          : url.indexOf('exp') >= 0 ? [{ PrivilegeName: 'prvExportCustomization' }] : [];
        return Promise.resolve(response(200, { RolePrivileges: rows }));
      }
    };
    const pp = { getDiscovery: () => Promise.resolve(discovery), isManual: (id: string) => id.indexOf('manuell') === 0 };
    return { calls, factory: { getClient: () => Promise.resolve(client) }, pp };
  }

  it('prüft nur, was Discovery offen lässt, nimmt reine Customizer-Umgebungen aus Discovery dazu und merkt nur Geprüftes', async () => {
    const user = 'rf-test1@contoso.com';
    const { calls, factory, pp } = setup({ list: [
      { EnvironmentId: 't1-admin', IsUserSysAdmin: true }, { EnvironmentId: 't1-cust' }, { EnvironmentId: 't1-exp' },
      { EnvironmentId: 't1-zusatz-cust', Url: 'https://t1-zusatz-cust.crm4.dynamics.com', FriendlyName: 't1-zusatz-cust', State: 0 }
    ] });
    const candidates = ['t1-admin', 't1-cust', 't1-exp', 't1-fremd', 'manuell-t1'].map(id => env(id));
    const r = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, candidates, { force: false, isManual: pp.isManual });
    expect(r.environments.map(e => e.id)).toEqual(['manuell-t1', 't1-admin', 't1-cust', 't1-zusatz-cust']);
    expect(r.checked).toBe(3); // t1-cust, t1-exp, t1-zusatz-cust
    // keine Aufrufe an Umgebungen mit System Administrator laut Discovery, ohne Benutzer (wird nicht angelegt) oder selbst hinzugefügte
    expect(calls.some(c => /https:\/\/(t1-admin|t1-fremd|manuell-t1)\./.test(c))).toBe(false);
    // je geprüfter Umgebung genau 2 Aufrufe (WhoAmI + Sammelabfrage, kein accessmode)
    expect(calls.length).toBe(6);
    // zweiter Durchlauf: nichts mehr einzeln geprüft
    const before = calls.length;
    const r2 = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, candidates, { force: false, isManual: pp.isManual });
    expect(r2.environments.map(e => e.id)).toEqual(r.environments.map(e => e.id));
    expect(calls.length).toBe(before);
    // gemerkt werden nur geprüfte Ergebnisse – Vorentscheidungen aus Discovery nicht
    expect(Object.keys(ea.readRoleCache(localStorage.getItem(ea.roleCacheKey(user)) || undefined)).sort()).toEqual(['t1-cust', 't1-exp', 't1-zusatz-cust']);
  });

  it('„Umgebungen neu laden“ prüft trotz gemerktem Ergebnis erneut', async () => {
    const user = 'rf-test2@contoso.com';
    const { calls, factory, pp } = setup({ list: [{ EnvironmentId: 't2-cust' }] });
    await rf.filterEnvironmentsByRole(factory as never, pp as never, user, [env('t2-cust')], { force: false, isManual: pp.isManual });
    const before = calls.length;
    await rf.filterEnvironmentsByRole(factory as never, pp as never, user, [env('t2-cust')], { force: true, isManual: pp.isManual });
    // Rechte neu abgefragt (die Benutzer-ID der Umgebung ändert sich nicht und bleibt gespeichert)
    expect(calls.length).toBe(before + 1);
  });

  it('über der Obergrenze von 100: gemerkte Ergebnisse bleiben gültig, auch bei Neuprüfung und „neu laden“', async () => {
    const user = 'rf-test4@contoso.com';
    const ids = Array.from({ length: 105 }, (_, i) => `t4-${String(1000 + i)}-cust`);
    const { factory, pp } = setup({ list: ids.map(id => ({ EnvironmentId: id })) });
    const candidates = ids.map(id => env(id));
    const r1 = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, candidates, { force: false, isManual: pp.isManual });
    expect(r1.checked).toBe(100);
    expect(r1.unchecked.length).toBe(5);
    const r2 = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, candidates, { force: false, isManual: pp.isManual });
    expect(r2.environments.length).toBe(105);
    // „neu laden“: 100 werden geprüft, die übrigen 5 behalten ihr gemerktes Ergebnis und bleiben sichtbar
    const r3 = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, candidates, { force: true, isManual: pp.isManual });
    expect(r3.checked).toBe(100);
    expect(r3.environments.length).toBe(105);
    expect(r3.unchecked.length).toBe(0);
  });

  it('ohne Discovery: Maker-Sicht prüfen, nur-Admin-Umgebungen nicht anfassen und nicht anzeigen', async () => {
    const user = 'rf-test3@contoso.com';
    const { calls, factory, pp } = setup({ list: [], error: 'gesperrt' });
    const r = await rf.filterEnvironmentsByRole(factory as never, pp as never, user, [env('t3-cust'), env('t3-nuradmin', true)], { force: false, isManual: pp.isManual });
    expect(r.environments.map(e => e.id)).toEqual(['t3-cust']);
    expect(r.unchecked.map(e => e.id)).toEqual(['t3-nuradmin']);
    expect(r.discoveryFailed).toBe(true);
    expect(calls.some(c => c.indexOf('https://t3-nuradmin.') === 0)).toBe(false);
  });
});

describe('Ausgeblendete Solutions', () => {
  const sf = require('./solutionFilter') as typeof import('./solutionFilter');

  it('liest die Einstellung: ohne Wert die drei Lists-Vorlagen, sonst eine Zeile je Muster, unsichere Muster verworfen', () => {
    expect(sf.parseHiddenPatterns(undefined)).toEqual(['Work_progress_tracker_*', 'Content_scheduler_*', 'Recruitment_tracker_*', 'Media_library_?????', 'Invoices_?????']);
    // SharePoint-Bibliotheksvorlagen (Medienbibliothek, Rechnungen)
    expect(sf.isHiddenSolution('Media_library_36k00', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(true);
    expect(sf.isHiddenSolution('Invoices_c2yle', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(true);
    expect(sf.isHiddenSolution('Media_library_bilds', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(true);
    expect(sf.isHiddenSolution('PPLF_Invoices', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(false);
    // eigene Solutions mit ähnlichem Namen bleiben sichtbar
    expect(sf.isHiddenSolution('Invoices_Freigabe', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(false);
    expect(sf.isHiddenSolution('Media_library_App', sf.DEFAULT_HIDDEN_SOLUTIONS)).toBe(false);
    // Muster mit ? werden nicht schon beim Abruf gefiltert
    expect(sf.serverPrefixes(['Invoices_?????', 'Content_scheduler_*'])).toEqual(['Content_scheduler_']);
    expect(sf.parseHiddenPatterns('')).toEqual([]);
    expect(sf.parseHiddenPatterns("Issue_tracker_*\n  Asset_*  ;foo') or (x\n*\nissue_tracker_*")).toEqual(['Issue_tracker_*', 'Asset_*']);
    expect(sf.parseHiddenPatterns(42)).toEqual([]);
  });

  it('schließt Präfix-Muster schon beim Abruf aus, alle Muster zusätzlich im Browser', () => {
    const patterns = ['Work_progress_tracker_*', 'Content_*_x', 'Exakt'];
    expect(sf.serverPrefixes(patterns)).toEqual(['Work_progress_tracker_']);
    expect(sf.odataExclusion(['A_'])).toBe(" and not startswith(uniquename,'A_')");
    expect(sf.isHiddenSolution('Work_progress_tracker_rg83l', patterns)).toBe(true);
    expect(sf.isHiddenSolution('work_PROGRESS_tracker_rg83l', patterns)).toBe(true);
    expect(sf.isHiddenSolution('Content_scheduler_x', patterns)).toBe(true);
    expect(sf.isHiddenSolution('Exakt', patterns)).toBe(true);
    expect(sf.isHiddenSolution('Exakt2', patterns)).toBe(false);
    expect(sf.isHiddenSolution('PPLF_Urlaubsantrag', patterns)).toBe(false);
  });

  it('findet wiederkehrende Namen mit Zufallskürzel (mind. 3×) und zeigt, ob sie schon ausgeblendet sind', () => {
    const sol = (u: string, f: string): { uniquename: string; friendlyname: string; publisherName: string } => ({ uniquename: u, friendlyname: f, publisherName: 'CDS Default Publisher' });
    const list = sf.findRecurringNamePatterns([
      sol('Work_progress_tracker_rg83l', 'Arbeitsstatus-Tracker'), sol('Work_progress_tracker_jsypg', 'Arbeitsstatus-Tracker'),
      sol('Work_progress_tracker_6hjuw', 'Arbeitsstatus-Tracker'), sol('Issue_tracker_a1b2c', 'Problemverfolgung'),
      sol('Issue_tracker_x9y8z', 'Problemverfolgung'), sol('Issue_tracker_k3l4m', 'Problemverfolgung'), sol('Issue_tracker_k3l4n', 'Problemverfolgung'),
      sol('Einzel_abcde', 'Einzeln'), sol('PPLF_Urlaubsantrag', 'Urlaubsantrag'), sol('Grossbuchstaben_ABCDE', 'x')
    ], ['Work_progress_tracker_*']);
    expect(list.map(p => `${p.pattern}:${p.count}:${p.hidden}`)).toEqual(['Issue_tracker_*:4:false', 'Work_progress_tracker_*:3:true']);
    expect(list[0].sampleName).toBe('Problemverfolgung');
  });
});

describe('Platzhalter-Vergleich', () => {
  const sf = require('./solutionFilter') as typeof import('./solutionFilter');
  it('vergleicht * an Anfang, Mitte und Ende korrekt', () => {
    expect(sf.isHiddenSolution('abc_x_def', ['abc*def'])).toBe(true);
    expect(sf.isHiddenSolution('abcdef', ['abc*def'])).toBe(true);
    expect(sf.isHiddenSolution('abdef', ['abc*def'])).toBe(false);
    expect(sf.isHiddenSolution('x_test_y', ['*test*'])).toBe(true);
    expect(sf.isHiddenSolution('a_b_c', ['a*b*c'])).toBe(true);
    expect(sf.isHiddenSolution('a_c_b', ['a*b*c'])).toBe(false);
    expect(sf.isHiddenSolution('abc', ['abc*bc'])).toBe(false);
    expect(sf.isHiddenSolution('ab_12345', ['ab_?????'])).toBe(true);
    expect(sf.isHiddenSolution('ab_1234', ['ab_?????'])).toBe(false);
    expect(sf.isHiddenSolution('ab_123456', ['ab_?????'])).toBe(false);
    expect(sf.isHiddenSolution('xa_y_z', ['?a*z'])).toBe(true);
  });
});

describe('Standardumgebung: nur eigene Solutions', () => {
  const envs = require('./environments') as typeof import('./environments');

  it('erkennt die Standardumgebung am BAP-Kennzeichen oder am Typ „Default“', () => {
    const base = { id: 'x', displayName: 'x', region: 'europe', instanceUrl: 'https://x.crm4.dynamics.com', isManaged: false };
    expect(envs.isDefaultEnvironment({ ...base, sku: 'Default', isDefault: true })).toBe(true);
    expect(envs.isDefaultEnvironment({ ...base, sku: 'Default', isDefault: false })).toBe(true);
    expect(envs.isDefaultEnvironment({ ...base, sku: 'Sandbox', isDefault: false })).toBe(false);
    expect(envs.isDefaultEnvironment(undefined)).toBe(false);
  });

  it('filtert schon beim Abruf nach dem Ersteller (ein Aufruf zusätzlich nur für WhoAmI, das sonst ohnehin läuft)', async () => {
    const calls: string[] = [];
    const client = {
      fetch: (u: string) => {
        const url = decodeURIComponent(u);
        calls.push(url);
        if (url.indexOf('WhoAmI') >= 0) {
          return Promise.resolve(response(200, { UserId: '11111111-2222-3333-4444-555555555555' }));
        }
        return Promise.resolve(response(200, { value: [{ solutionid: 's1', uniquename: 'Meine_Solution', friendlyname: 'Meine', version: '1.0', ismanaged: false }] }));
      }
    };
    const svc = dataverse.DataverseService.get({ getClient: () => Promise.resolve(client) } as never, 'https://standard-test.crm4.dynamics.com');
    const list = await svc.getMySolutions(true, ['Work_progress_tracker_*']);
    expect(list.map(s => s.uniquename)).toEqual(['Meine_Solution']);
    const query = calls.filter(c => c.indexOf('/solutions?') >= 0)[0];
    expect(query).toContain('_createdby_value eq 11111111-2222-3333-4444-555555555555');
    expect(query).toContain("not startswith(uniquename,'Work_progress_tracker_')");
  });

  it('zeigt bei unbekanntem Benutzer einen Fehler statt aller Solutions', async () => {
    const client = { fetch: () => Promise.resolve(response(403, { error: { message: 'kein Zugriff' } })) };
    const svc = dataverse.DataverseService.get({ getClient: () => Promise.resolve(client) } as never, 'https://standard-test2.crm4.dynamics.com');
    await expect(svc.getMySolutions(true, [])).rejects.toThrow('Dein Benutzer konnte in dieser Umgebung nicht ermittelt werden');
  });
});

describe('Vollständigkeit: fehlende Teile hinzufügen und gezielt veröffentlichen', () => {
  const px = require('./publishXml') as typeof import('./publishXml');

  it('baut das PublishXml nur aus gültigen Namen und IDs (nichts kann das XML verändern)', () => {
    const xml = px.buildPublishXml({
      entities: ['pplf_Urlaub', 'pplf_urlaub', 'x</entity><evil>'],
      webresources: ['11111111-2222-3333-4444-555555555555', 'keine-guid'],
      optionsets: ['pplf_status'],
      appmodules: ['cccccccc-0000-0000-0000-000000000003', 'pplf_App']
    });
    expect(xml).toBe('<importexportxml><entities><entity>pplf_urlaub</entity></entities>' +
      '<webresources><webresource>{11111111-2222-3333-4444-555555555555}</webresource></webresources>' +
      '<optionsets><optionset>pplf_status</optionset></optionsets>' +
      '<appmodules><appmodule>{cccccccc-0000-0000-0000-000000000003}</appmodule></appmodules></importexportxml>');
    expect(px.buildPublishXml({ entities: ['a'], webresources: [], optionsets: ['o'], appmodules: ['cccccccc-0000-0000-0000-000000000003'] }, true))
      .toBe('<importexportxml><entities><entity>a</entity></entities></importexportxml>');
    expect(px.hasPublishTargets(px.cleanPublishTargets({ entities: [], webresources: [], optionsets: [], appmodules: [] }))).toBe(false);
  });

  function fakeService(url: string, onPost: (action: string, body: Record<string, unknown>) => IFakeResponse): { svc: ReturnType<typeof dataverse.DataverseService.get>; posts: { action: string; body: Record<string, unknown> }[] } {
    const posts: { action: string; body: Record<string, unknown> }[] = [];
    const client = {
      fetch: (u: string, _c: unknown, init: { method: string; body?: string }) => {
        const dec = decodeURIComponent(u);
        if (init.method === 'POST') {
          const action = dec.split('/').pop() || '';
          const body = init.body ? JSON.parse(init.body) as Record<string, unknown> : {};
          posts.push({ action, body });
          return Promise.resolve(onPost(action, body));
        }
        if (dec.indexOf('solutioncomponents') >= 0) {
          return Promise.resolve(response(200, { value: [
            { componenttype: 1, objectid: 'aaaaaaaa-0000-0000-0000-000000000001' },
            { componenttype: 61, objectid: 'bbbbbbbb-0000-0000-0000-000000000002' },
            { componenttype: 80, objectid: 'cccccccc-0000-0000-0000-000000000003' }
          ] }));
        }
        if (dec.indexOf('EntityDefinitions') >= 0) {
          return Promise.resolve(response(200, { value: [{ MetadataId: 'aaaaaaaa-0000-0000-0000-000000000001', LogicalName: 'pplf_urlaub', IsManaged: false }] }));
        }
        if (dec.indexOf('appmodules') >= 0) {
          return Promise.resolve(response(200, { value: [{ uniquename: 'pplf_UrlaubApp' }] }));
        }
        return Promise.resolve(response(404, {}));
      }
    };
    return { svc: dataverse.DataverseService.get({ getClient: () => Promise.resolve(client) } as never, url), posts };
  }

  it('nimmt fehlende Teile genau so auf: Spalte ohne die ganze Tabelle, Tabelle vollständig', async () => {
    const { svc, posts } = fakeService('https://vollst1.crm4.dynamics.com', () => response(204, ''));
    const r = await svc.addMissingComponents('PPLF_Urlaubsantrag', [
      { componentType: 2, objectId: 'col', label: 'Spalte' },
      { componentType: 1, objectId: 'tab', label: 'Tabelle' }
    ]);
    expect(r).toEqual({ added: 2, failed: [] });
    expect(posts.map(p => [p.action, p.body.ComponentType, p.body.DoNotIncludeSubcomponents, p.body.AddRequiredComponents]))
      .toEqual([['AddSolutionComponent', 2, true, false], ['AddSolutionComponent', 1, false, false]]);
  });

  it('veröffentlicht nur die Teile der Solution und weicht bei Ablehnung auf Tabellen und Webressourcen aus', async () => {
    let first = true;
    const { svc, posts } = fakeService('https://vollst2.crm4.dynamics.com', () => {
      if (first) { first = false; return response(400, { error: { message: 'unbekannter Abschnitt' } }); }
      return response(204, '');
    });
    const r = await svc.publishSolutionComponents('dddddddd-0000-0000-0000-000000000004');
    expect(r.published).toBe(true);
    // Rückfall wird gemeldet: Apps/Auswahlen dann NICHT veröffentlicht
    expect(r.minimal).toBe(true);
    expect(r.targets.entities).toEqual(['pplf_urlaub']);
    expect(r.targets.appmodules).toEqual(['cccccccc-0000-0000-0000-000000000003']);
    expect(posts.length).toBe(2);
    expect(String(posts[0].body.ParameterXml)).toContain('<appmodule>{cccccccc-0000-0000-0000-000000000003}</appmodule>');
    expect(String(posts[1].body.ParameterXml)).toBe('<importexportxml><entities><entity>pplf_urlaub</entity></entities>' +
      '<webresources><webresource>{bbbbbbbb-0000-0000-0000-000000000002}</webresource></webresources></importexportxml>');
  });
});

describe('Besitzer einer Verbindung', () => {
  const co = require('./connectionOwner') as typeof import('./connectionOwner');
  // Verbindung: Ersteller (Anzeigename, Anmeldename) und angemeldetes Konto (accountName)
  const conn = (createdBy: string, createdByUpn?: string, accountName?: string): import('../models/types').IConnection =>
    ({ id: 'c', displayName: 'x', apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy, createdByUpn, accountName });
  const me = { displayName: 'Stefan Unterweger', login: 'Stefan.Unterweger@contoso.com' };

  it('erkennt die eigene Verbindung am angemeldeten Konto – ohne gemeldetes Konto ist es unbekannt', () => {
    expect(co.isOwnConnection(conn('Stefan Unterweger', 'stefan.unterweger@contoso.com', 'stefan.unterweger@contoso.com'), me)).toBe(true);
    expect(co.isOwnConnection(conn('Stefan Unterweger', 'stefan.unterweger@contoso.com', 'svc@contoso.com'), me)).toBe(false);
    expect(co.isOwnConnection(conn('Stefan Unterweger', 'stefan.unterweger@contoso.com'), me)).toBe(false);
    expect(co.isOwnConnection(conn('Service Account', 'svc-powerplatform@contoso.com', 'svc-powerplatform@contoso.com'), me)).toBe(false);
  });

  it('beschreibt das Konto, mit dem die Aktionen laufen', () => {
    expect(co.ownerLabel(conn('Stefan Unterweger', 'stefan.unterweger@contoso.com', 'stefan.unterweger@contoso.com'), me)).toBe('dein Konto');
    expect(co.ownerLabel(conn('Service Account', 'svc-powerplatform@contoso.com', 'svc-powerplatform@contoso.com'), me)).toBe('svc-powerplatform@contoso.com');
    expect(co.ownerLabel(conn('Stefan Unterweger', 'stefan.unterweger@contoso.com'), me)).toBe('Konto unbekannt (von dir angelegt)');
    expect(co.ownerLabel(conn('Max Muster', 'max@contoso.com'), me)).toBe('Konto unbekannt (angelegt von Max Muster)');
  });

  it('liest das angemeldete Konto aus der API-Antwort (accountName, Ersatz, Name der Verbindung nur „vermutlich“)', () => {
    expect(co.accountFromConnection({ accountName: ' dwds_s@contoso.com ', displayName: 'SPTESTService' })).toEqual({ name: 'dwds_s@contoso.com', guessed: false });
    expect(co.accountFromConnection({ authenticatedUser: { name: 'svc@contoso.com' } })).toEqual({ name: 'svc@contoso.com', guessed: false });
    expect(co.accountFromConnection({ accountName: 'a@contoso.com', authenticatedUser: { name: 'b@contoso.com' } }).name).toBe('a@contoso.com');
    expect(co.accountFromConnection({ displayName: 'stefan.unterweger@contoso.com' })).toEqual({ name: 'stefan.unterweger@contoso.com', guessed: true });
    expect(co.accountFromConnection({ displayName: 'SPTESTService' })).toEqual({ name: '', guessed: false });
    expect(co.accountFromConnection({ displayName: 'Meine Verbindung @ Team' })).toEqual({ name: '', guessed: false });
    const guessed = { ...conn('Stefan Unterweger', 'stefan.unterweger@contoso.com', 'svc@contoso.com'), accountGuessed: true };
    expect(co.ownerLabel(guessed, me)).toBe('svc@contoso.com (vermutlich) (von dir angelegt)');
  });
  // Fall aus dem Mandanten: SPService läuft in der Quelle über ein Service-Konto, SPUS über das eigene Konto
  const c2 = (id: string, createdBy: string, createdByUpn: string): import('../models/types').IConnection =>
    ({ id, displayName: createdByUpn, apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected', createdBy, createdByUpn, accountName: createdByUpn });
  const ref = (logicalName: string, sourceConnectionId?: string): import('../models/types').IConnectionReference =>
    ({ logicalName, displayName: logicalName, connectorId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline', sourceConnectionId });
  const sourceConns = [c2('src-svc', 'DWDS Service', 'dwds_s@contoso.com'), c2('src-own', 'Stefan Unterweger', 'stefan.unterweger@contoso.com')];

  it('ermittelt das Konto der Verbindung in der Quelle (nicht sichtbar = gehört jemand anderem)', () => {
    const refs = co.attachSourceOwners([ref('SPService', 'SRC-SVC'), ref('SPUS', 'src-own'), ref('Fremd', 'src-unbekannt'), ref('Offen')], sourceConns);
    expect(refs[0].sourceOwner?.upn).toBe('dwds_s@contoso.com');
    expect(refs[0].sourceOwner?.unknown).toBeUndefined();
    expect(refs[1].sourceOwner?.upn).toBe('stefan.unterweger@contoso.com');
    expect(refs[2].sourceOwner?.hidden).toBe(true);
    expect(refs[3].sourceOwner).toBeUndefined();
    expect(co.sourceOwnerLabel(refs[0].sourceOwner!, me)).toBe('dwds_s@contoso.com');
    expect(co.sourceOwnerLabel(refs[1].sourceOwner!, me)).toBe('dein Konto');
  });

  it('meldet, wenn im Ziel ein anderes Konto verwendet wird als in der Quelle', () => {
    const refs = co.attachSourceOwners([ref('SPService', 'src-svc'), ref('SPUS', 'src-own'), ref('Fremd', 'src-unbekannt')], sourceConns);
    const target = [c2('t-own', 'Stefan Unterweger', 'stefan.unterweger@contoso.com'), c2('t-svc', 'DWDS Service', 'dwds_s@contoso.com')];
    const allOwn = { spservice: 't-own', spus: 't-own', fremd: 't-own' };
    const m = co.ownerMismatches(refs, target, allOwn, me);
    expect(m.map(x => x.ref.logicalName)).toEqual(['SPService', 'Fremd']);
    expect(m[0].source).toBe('dwds_s@contoso.com');
    expect(m[0].target).toBe('dein Konto');
    // Mit der Verbindung des Service-Kontos passt es; eine nicht sichtbare Quelle + fremde Verbindung ist nicht feststellbar
    expect(co.ownerMismatches(refs, target, { spservice: 't-svc', spus: 't-own', fremd: 't-svc' }, me)).toEqual([]);
  });

  it('belegt bevorzugt die Verbindung mit dem Konto der Quelle vor', () => {
    const svc = { name: 'DWDS Service', upn: 'dwds_s@contoso.com' };
    const own = c2('t-own', 'Stefan Unterweger', 'stefan.unterweger@contoso.com');
    const tsvc = c2('t-svc', 'DWDS Service', 'dwds_s@contoso.com');
    expect(co.preferredConnection([own, tsvc], svc)?.id).toBe('t-svc');
    expect(co.preferredConnection([own], svc)?.id).toBe('t-own');
    expect(co.preferredConnection([own, c2('t-2', 'Max', 'max@contoso.com')], svc)).toBeUndefined();
    expect(co.preferredConnection([own, tsvc], { name: '', upn: '', hidden: true })).toBeUndefined();
  });

  it('wechselt nach dem Neuladen auf eine neu angelegte Verbindung mit dem Konto der Quelle', () => {
    const svc = { name: 'DWDS Service', upn: 'dwds_s@contoso.com' };
    const own = c2('t-own', 'Stefan Unterweger', 'stefan.unterweger@contoso.com');
    const tsvc = c2('t-svc', 'DWDS Service', 'dwds_s@contoso.com');
    expect(co.refreshedConnection('t-own', [own, tsvc], svc, { 't-own': true })).toBe('t-svc');
    // Bestand die Verbindung schon vorher, bleibt die bewusst getroffene Auswahl
    expect(co.refreshedConnection('t-own', [own, tsvc], svc, { 't-own': true, 't-svc': true })).toBe('t-own');
    expect(co.refreshedConnection(undefined, [own, tsvc], svc, { 't-own': true })).toBe('t-svc');
    expect(co.refreshedConnection(undefined, [own], undefined, { 't-own': true })).toBe('t-own');
    // Bewusst „nicht zuordnen“ ('') bleibt – nur eine neu angelegte Verbindung wird übernommen
    expect(co.refreshedConnection('', [own], undefined, { 't-own': true })).toBeUndefined();
    expect(co.refreshedConnection('', [own, tsvc], svc, { 't-own': true })).toBe('t-svc');
  });
});

describe('Angemeldetes Konto einer Verbindung', () => {
  const co = require('./connectionOwner') as typeof import('./connectionOwner');
  const me = { displayName: 'Stefan Unterweger', login: 'stefan.unterweger@contoso.com' };
  const c = (id: string, createdByUpn: string, accountName?: string): import('../models/types').IConnection =>
    ({ id, displayName: id, apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected',
      createdBy: createdByUpn, createdByUpn, accountName });
  const ref = (logicalName: string, sourceConnectionId: string): import('../models/types').IConnectionReference =>
    ({ logicalName, displayName: logicalName, connectorId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline', sourceConnectionId });

  it('maßgeblich ist das angemeldete Konto, nicht der Ersteller', () => {
    // Fall aus dem Mandanten: selbst angelegt, aber mit dem Service-Konto angemeldet
    const selbstAngelegtService = c('src-svc', 'stefan.unterweger@contoso.com', 'dwds_s@contoso.com');
    expect(co.isOwnConnection(selbstAngelegtService, me)).toBe(false);
    expect(co.ownerLabel(selbstAngelegtService, me)).toBe('dwds_s@contoso.com (von dir angelegt)');
    expect(co.runAccount(selbstAngelegtService)).toBe('dwds_s@contoso.com');
    // Von jemand anderem angelegt, aber mit dem eigenen Konto angemeldet → eigenes Konto
    expect(co.isOwnConnection(c('x', 'kollege@contoso.com', 'Stefan.Unterweger@contoso.com'), me)).toBe(true);
    // Ohne angemeldetes Konto: unbekannt – der Ersteller zählt nicht als ausführendes Konto, und es gibt keine Warnung
    expect(co.isOwnConnection(c('y', 'stefan.unterweger@contoso.com'), me)).toBe(false);
    expect(co.sameAccount({ name: 'svc@contoso.com', upn: 'svc@contoso.com' }, c('y', 'stefan.unterweger@contoso.com'))).toBeUndefined();
    expect(co.sameAccount(co.ownerOf(c('y', 'stefan.unterweger@contoso.com')), c('t', 'x@contoso.com', 'x@contoso.com'))).toBeUndefined();
    expect(co.ownerLabel(c('z', 'svc@contoso.com', 'svc@contoso.com'), me)).toBe('svc@contoso.com');
  });

  it('warnt, wenn die Quelle über ein Service-Konto läuft und im Ziel das eigene Konto gewählt ist', () => {
    const source = [c('src-svc', 'stefan.unterweger@contoso.com', 'dwds_s@contoso.com'), c('src-own', 'stefan.unterweger@contoso.com', 'stefan.unterweger@contoso.com')];
    const refs = co.attachSourceOwners([ref('SPService', 'src-svc'), ref('SPUS', 'src-own')], source);
    expect(refs[0].sourceOwner?.upn).toBe('dwds_s@contoso.com');
    const target = [c('t-own', 'stefan.unterweger@contoso.com', 'stefan.unterweger@contoso.com'),
      c('t-svc', 'stefan.unterweger@contoso.com', 'dwds_s@contoso.com')];
    const m = co.ownerMismatches(refs, target, { spservice: 't-own', spus: 't-own' }, me);
    expect(m.map(x => x.ref.logicalName)).toEqual(['SPService']);
    expect(m[0].source).toBe('dwds_s@contoso.com');
    // Im Ziel selbst angelegt und mit dem Service-Konto angemeldet → passt
    expect(co.ownerMismatches(refs, target, { spservice: 't-svc', spus: 't-own' }, me)).toEqual([]);
    // Vorbelegung bevorzugt die Verbindung mit dem Service-Konto
    expect(co.preferredConnection(target, refs[0].sourceOwner)?.id).toBe('t-svc');
    expect(co.preferredConnection(target, refs[1].sourceOwner)?.id).toBe('t-own');
  });
});

describe('Verschieben: Ablaufschritte und Rechte', () => {
  const ts = require('./TransferService') as typeof import('./TransferService');
  const env = (id: string): import('../models/types').IEnvironment =>
    ({ id, displayName: id, sku: 'Sandbox', region: 'europe', instanceUrl: `https://${id}.crm4.dynamics.com`, isDefault: false, isManaged: false });
  const plan = (deleteSourceAfter: boolean, opts: { target?: boolean; managed?: boolean; exportManaged?: boolean; move?: boolean } = {}): import('./TransferService').ITransferPlan => ({
    source: env('quelle'),
    target: opts.target === false ? undefined : env('ziel'),
    solution: { solutionid: 's1', uniquename: 'pplf_urlaub', friendlyname: 'Urlaub', version: '1.0.0.0', ismanaged: !!opts.managed } as import('../models/types').ISolution,
    options: { managed: !!opts.exportManaged, overwriteUnmanaged: false, publishWorkflows: true, upgrade: false, backupTarget: false, publishSolution: true, newVersion: '', deleteSourceAfter },
    envVarValues: [],
    connectionBindings: [],
    move: opts.move === false ? undefined : { powerPlatform: {}, user: { displayName: 'Ich', login: 'ich@contoso.com' }, confirmedIds: [] }
  } as unknown as import('./TransferService').ITransferPlan);

  it('hängt die Lösch-Schritte nur bei Transfer mit Bestätigung an (nicht beim Export, nicht bei verwalteten Solutions)', () => {
    const keys = ts.buildSteps(plan(true)).map(s => s.key);
    expect(keys.slice(-4)).toEqual(['moveCheck', 'moveDelete', 'deleteSource', 'moveConnections']);
    expect(keys).not.toContain('moveBackup');
    expect(ts.buildSteps(plan(true, { exportManaged: true })).map(s => s.key)).toContain('moveBackup');
    expect(ts.buildSteps(plan(false)).map(s => s.key)).not.toContain('moveDelete');
    expect(ts.buildSteps(plan(true, { target: false })).map(s => s.key)).not.toContain('moveDelete');
    expect(ts.buildSteps(plan(true, { managed: true })).map(s => s.key)).not.toContain('moveDelete');
    expect(ts.buildSteps(plan(true, { move: false })).map(s => s.key)).not.toContain('moveDelete');
  });

  it('verlangt das Recht „Solutions löschen“ nur, wenn die Option gewählt ist', () => {
    const req = (del: boolean, obj: boolean): string[] => preflight.sourceRequirements(false, obj, del).filter(r => r.required).map(r => r.privilege);
    expect(req(true, false)).toContain('prvDeleteSolution');
    expect(req(false, false)).not.toContain('prvDeleteSolution');
  });
});

describe('Verschieben: Regeln (rein)', () => {
  const mp = require('./movePlan') as typeof import('./movePlan');
  const item = (id: string, kind: import('./movePlan').MoveKind, name: string = id): import('./movePlan').IMoveItem =>
    ({ id, componentType: kind === 'cloudflow' ? 29 : kind === 'envvar' ? 380 : 10100, kind, name });

  it('erkennt Tabellen, Spalten, Beziehungen, Schlüssel und Geschäftsprozessflüsse', () => {
    expect(mp.containsTableData([{ componenttype: 29, objectid: 'a' }, { componenttype: 300, objectid: 'b' }], [5])).toBe(false);
    [1, 2, 3, 10, 14].forEach(t => expect(mp.containsTableData([{ componenttype: t, objectid: 'x' }], [])).toBe(true));
    expect(mp.containsTableData([{ componenttype: 29, objectid: 'a' }], [5, 4])).toBe(true);
  });

  it('zählt nur ausdrücklich bekannte System-Solutions nicht als „andere Solution“', () => {
    expect(mp.isIgnorableSolution({ solutionid: 'fd140aad-4df4-11dd-bd17-0019b9312238', uniquename: 'Default' })).toBe(true);
    expect(mp.isIgnorableSolution({ solutionid: 'x', uniquename: 'Crc00f1', friendlyname: 'Common Data Services Default Solution' })).toBe(true);
    expect(mp.isIgnorableSolution({ solutionid: 'x', uniquename: 'pplf_xfer_flow_abc' })).toBe(true);
    expect(mp.isIgnorableSolution({ solutionid: 'x', uniquename: 'Crc00f1', friendlyname: 'Finanzen' })).toBe(false);
    expect(mp.isIgnorableSolution({ solutionid: 'y', uniquename: 'msdyn_unsichtbar' })).toBe(false);
  });

  it('liest HTTP-Auslöser und direkt eingebettete Verbindungen aus der Flow-Definition', () => {
    const cd = (triggers: Record<string, unknown>, refs: Record<string, unknown> = {}): string =>
      JSON.stringify({ properties: { definition: { triggers }, connectionReferences: refs } });
    expect(mp.flowDetails(cd({ manual: { type: 'Request', kind: 'Http' } })).httpTrigger).toBe(true);
    expect(mp.flowDetails(cd({ manual: { type: 'Request' } })).httpTrigger).toBe(true);
    expect(mp.flowDetails(cd({ manual: { type: 'Request', kind: 'Button' } })).httpTrigger).toBe(false);
    expect(mp.flowDetails(cd({ r: { type: 'Recurrence' } })).httpTrigger).toBe(false);
    const d = mp.flowDetails(cd({ r: { type: 'Recurrence' } }, {
      shared_office365: { connectionName: 'shared-office365-1', source: 'Embedded', id: '/providers/Microsoft.PowerApps/apis/shared_office365' },
      shared_sharepointonline: { connection: { connectionReferenceLogicalName: 'pplf_sp' }, api: { name: 'shared_sharepointonline' } }
    }));
    expect(d.embedded).toEqual([{ apiName: 'shared_office365', connectionName: 'shared-office365-1' }]);
    expect(mp.flowDetails('kaputt').readable).toBe(false);
    expect(mp.flowDetails(JSON.stringify({ properties: {} })).readable).toBe(false);
  });

  it('lässt über mehrere Ebenen bestehen, was von Bleibendem verwendet wird', () => {
    // Fremde App nutzt Flow A → A bleibt; A ruft B, B nutzt R und V → alle bleiben
    const edges = [{ dependent: 'a', required: 'b' }, { dependent: 'b', required: 'r' }, { dependent: 'b', required: 'v' }];
    const kept = mp.propagateKeeps(['a', 'b', 'r', 'v', 'x'], edges, { a: mp.keepOf('usedBy', 'App') }, id => id.toUpperCase());
    expect(Object.keys(kept).sort()).toEqual(['a', 'b', 'r', 'v']);
    expect(kept.v.code).toBe('usedByKept');
    expect(kept.v.final).toBe(true);
    expect(mp.propagateKeeps(['a', 'b'], [{ dependent: 'a', required: 'b' }], { a: mp.keepOf('checkFailed', 'x') }, id => id).b.final).toBe(false);
  });

  it('löscht Verwender vor dem Verwendeten, auch bei Zyklen ohne Endlosschleife', () => {
    const items = [item('r', 'connref'), item('b', 'cloudflow', 'B'), item('v', 'envvar'), item('a', 'cloudflow', 'A')];
    const order = mp.deletionOrder(items, [{ dependent: 'b', required: 'a' }, { dependent: 'a', required: 'r' }, { dependent: 'b', required: 'v' }]);
    expect(order.map(i => i.id)).toEqual(['b', 'a', 'v', 'r']);
    const cyc = mp.deletionOrder([item('a', 'cloudflow', 'A'), item('b', 'cloudflow', 'B')], [{ dependent: 'a', required: 'b' }, { dependent: 'b', required: 'a' }]);
    expect(cyc.length).toBe(2);
  });

  it('zählt „nicht gefunden“ nur mit dem Dataverse-Code als bereits gelöscht', () => {
    expect(mp.deleteOutcome(204)).toBe('deleted');
    expect(mp.deleteOutcome(404, '0x80040217')).toBe('gone');
    expect(mp.deleteOutcome(404, '0x8006088a', 'Resource not found for the segment')).toBe('unknownAction');
    expect(mp.deleteOutcome(404, '0x8006088a', 'irgendwas')).toBe('error');
    expect(mp.deleteOutcome(400, '0x8004F01F')).toBe('inUse');
    expect(mp.deleteOutcome(400, '0x8004500F')).toBe('active');
    expect(mp.deleteOutcome(403)).toBe('noRights');
    expect(mp.deleteOutcome(500)).toBe('error');
  });

  it('löscht eine Verbindung nur, wenn sie nachweislich niemand mehr nutzt', () => {
    const ok: import('./movePlan').IConnectionFacts = {
      id: 'c', apiName: 'shared_sharepointonline', label: 'x', usedByKept: [], visible: true, createdByMe: true, createdByLabel: 'Ich',
      runAccount: 'ich@contoso.com', runAccountGuessed: false, runIsMe: true, sameAccountInTarget: false, shared: 'no', readDepthGlobal: true,
      otherRefs: [], otherFlows: [], ownAppsSameConnector: []
    };
    expect(mp.decideConnection(ok).remove).toBe(true);
    const keep = (patch: Partial<import('./movePlan').IConnectionFacts>): string | undefined => {
      const d = mp.decideConnection({ ...ok, ...patch });
      expect(d.remove).toBe(false);
      return d.reason;
    };
    expect(keep({ usedByKept: ['Flow X'] })).toContain('bestehen bleibt');
    expect(keep({ visible: false })).toContain('nicht mit dir geteilt');
    expect(keep({ createdByMe: false, createdByLabel: 'Max' })).toContain('angelegt von Max');
    expect(keep({ runAccountGuessed: true })).toContain('nicht sicher');
    expect(keep({ runIsMe: false, runAccount: 'svc@contoso.com' })).toContain('svc@contoso.com');
    expect(mp.decideConnection({ ...ok, runIsMe: false, runAccount: 'svc@contoso.com', sameAccountInTarget: true }).remove).toBe(true);
    expect(keep({ shared: 'yes', sharedCount: 2 })).toContain('geteilt');
    expect(keep({ shared: 'unknown' })).toContain('nicht prüfen');
    expect(keep({ readDepthGlobal: false })).toContain('Rechten');
    expect(keep({ readDepthGlobal: false, readDepthDetail: 'Lesen von Flows: Organisation, Lesen von Verbindungsreferenzen: Benutzer' }))
      .toContain('gefunden: Lesen von Flows: Organisation, Lesen von Verbindungsreferenzen: Benutzer');
    expect(keep({ otherRefs: undefined })).toContain('nicht prüfen');
    expect(keep({ otherRefs: ['Andere Referenz'] })).toContain('Andere Referenz');
    expect(keep({ otherFlows: undefined })).toContain('Power-Automate');
    expect(keep({ otherFlows: ['Mein Flow'] })).toContain('Mein Flow');
    expect(keep({ ownAppsSameConnector: ['Meine App'] })).toContain('Meine App');
  });

  it('erkennt, was ein Upgrade im Ziel löschen würde (nur Arten mit stabiler ID)', () => {
    const src = [{ componenttype: 29, objectid: 'B' }];
    const tgt = [{ componenttype: 29, objectid: 'a' }, { componenttype: 29, objectid: 'b' }, { componenttype: 26, objectid: 'view1' }];
    expect(mp.upgradeLosses(src, tgt, [29, 300]).map(r => r.objectid)).toEqual(['a']);
  });

  it('wertet Freigaben und Flow-Liste fehlertolerant aus (Unbekanntes gilt als nicht prüfbar)', () => {
    const own = { properties: { roleName: 'Owner', principal: { type: 'User' } } };
    expect(mp.parseConnectionPermissions({ value: [own] })).toEqual({ shared: 'no', count: 0 });
    expect(mp.parseConnectionPermissions({ value: [own, { properties: { roleName: 'CanEdit', principal: { type: 'User' } } }] }).shared).toBe('yes');
    expect(mp.parseConnectionPermissions({ value: [{ properties: { roleName: 'Owner', principal: { type: 'Tenant' } } }] }).shared).toBe('yes');
    expect(mp.parseConnectionPermissions({}).shared).toBe('unknown');
    const flows = mp.flowConnectionUsage({ value: [
      { name: 'F1', properties: { displayName: 'Mein Flow', connectionReferences: { a: { connectionName: 'shared-sp-1' } } } },
      { name: 'F2', properties: { displayName: 'Ohne Verbindungen' } }
    ] });
    expect(flows && flows[0].connectionNames).toEqual(['shared-sp-1']);
    expect(flows && flows[1].connectionNames).toEqual([]);
    expect(mp.flowConnectionUsage({ value: [{ name: 'F', properties: { connectionReferences: 'kaputt' } }] })).toBeUndefined();
    expect(mp.flowConnectionUsage({})).toBeUndefined();
  });
});

describe('Verschieben: Ablauf gegen nachgebildetes Dataverse', () => {
  const ms = require('./MoveService') as typeof import('./MoveService');
  const ME = 'ich@contoso.com';
  const CONNREF = 10100;
  interface IRoute { re: RegExp; fn: (u: string, init: { method: string; body?: string }) => IFakeResponse }

  /** Quelle und Ziel mit je eigenen Antworten; alle Aufrufe in einer gemeinsamen Liste (Reihenfolge prüfbar). */
  function setup(name: string, opts: { targetFlowOn?: boolean; tables?: boolean; agentTargetStatus?: number; agentTargetPublished?: boolean; canvas?: boolean } = {}): {
    ctx: import('./MoveService').IMoveContext; calls: string[]; deletedConnections: string[]
  } {
    const calls: string[] = [];
    const src = `https://${name}-q.crm4.dynamics.com`;
    const tgt = `https://${name}-z.crm4.dynamics.com`;
    const flowData = JSON.stringify({ properties: { definition: { triggers: { r: { type: 'Recurrence' } } },
      connectionReferences: { shared_sharepointonline: { connection: { connectionReferenceLogicalName: 'pplf_sp' } } } } });
    const sourceRoutes: IRoute[] = [
      { re: /solutioncomponents\?\$select=componenttype,objectid&/, fn: () => response(200, { value: [
        { componenttype: 29, objectid: 'f1' }, { componenttype: CONNREF, objectid: 'r1' }, { componenttype: 380, objectid: 'v1' },
        { componenttype: opts.tables ? 1 : 62, objectid: 'm1' }].concat(opts.agentTargetStatus !== undefined ? [{ componenttype: 10200, objectid: 'b1' }] : [])
        .concat(opts.canvas ? [{ componenttype: 300, objectid: 'c1' }] : []) }) },
      { re: /^GET .*canvasapps\?\$select=canvasappid,displayname/, fn: () => response(200, { value: [
        { canvasappid: 'c1', displayname: 'TEST APP', name: 'cr_testapp_1a2b3', canvasapptype: 0, ismanaged: false,
          lastmodifiedtime: '2026-01-01T00:00:00Z', lastpublishtime: '2026-01-01T00:00:30Z' }] }) },
      { re: /^GET .*bots\?\$select=botid,name,schemaname/, fn: () => response(200, { value: [
        { botid: 'b1', name: 'Helfer', schemaname: 'pplf_helfer', ismanaged: false, publishedon: '2026-01-01T00:00:00Z' }] }) },
      { re: /EntityDefinitions\(LogicalName='connectionreference'\)\?\$select=ObjectTypeCode/, fn: () => response(200, { ObjectTypeCode: CONNREF }) },
      { re: /EntityDefinitions\(LogicalName='bot'\)\?\$select=ObjectTypeCode/, fn: () => response(200, { ObjectTypeCode: 10200 }) },
      { re: /EntityDefinitions\(LogicalName='botcomponent'\)\?\$select=ObjectTypeCode/, fn: () => response(200, { ObjectTypeCode: 10201 }) },
      { re: /EntityDefinitions\(LogicalName='workflow'\)\?\$select=Privileges/, fn: () => response(200, { Privileges: [{ Name: 'prvReadWorkflow', PrivilegeType: 'Read' }] }) },
      { re: /EntityDefinitions\(LogicalName='connectionreference'\)\?\$select=Privileges/, fn: () => response(200, { Privileges: [{ Name: 'prvReadconnectionreference', PrivilegeType: 'Read' }] }) },
      { re: /WhoAmI/, fn: () => response(200, { UserId: 'u1' }) },
      { re: /RetrieveUserSetOfPrivilegesByNames/, fn: () => response(200, { RolePrivileges: [{ PrivilegeName: 'prvReadWorkflow', Depth: 'Global' }, { PrivilegeName: 'prvReadconnectionreference', Depth: 'Global' }] }) },
      { re: /^GET .*workflows\?\$select=workflowid,name,category/, fn: () => response(200, { value: [{ workflowid: 'f1', name: 'Urlaub melden', category: 5, statecode: 1, ismanaged: false, clientdata: flowData }] }) },
      { re: /^GET .*connectionreferences\?\$select=connectionreferenceid,connectionreferencedisplayname/, fn: () => response(200, { value: [
        { connectionreferenceid: 'r1', connectionreferencedisplayname: 'SharePoint', connectionreferencelogicalname: 'pplf_sp',
          connectorid: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline', connectionid: 'shared-sp-1', ismanaged: false }] }) },
      { re: /^GET .*environmentvariabledefinitions\?\$select=environmentvariabledefinitionid,displayname/, fn: () => response(200, { value: [
        { environmentvariabledefinitionid: 'v1', displayname: 'Liste', schemaname: 'pplf_Liste', ismanaged: false,
          environmentvariabledefinition_environmentvariablevalue: [{ value: 'Urlaub' }] }] }) },
      { re: /solutioncomponents\?\$select=objectid,_solutionid_value/, fn: () => response(200, { value: [{ objectid: 'v1', _solutionid_value: 'fd140aad-4df4-11dd-bd17-0019b9312238' }] }) },
      { re: /^GET .*solutions\?\$select=solutionid,uniquename/, fn: () => response(200, { value: [{ solutionid: 'fd140aad-4df4-11dd-bd17-0019b9312238', uniquename: 'Default', friendlyname: 'Default', version: '1', ismanaged: false }] }) },
      { re: /RetrieveDependenciesForDelete.*@p1=r1/, fn: () => response(200, { value: [{ dependentcomponentobjectid: 'f1', dependentcomponenttype: 29, requiredcomponentobjectid: 'r1', requiredcomponenttype: CONNREF }] }) },
      { re: /RetrieveDependenciesForDelete.*@p1=v1/, fn: () => response(200, { value: [{ dependentcomponentobjectid: 'f1', dependentcomponenttype: 29, requiredcomponentobjectid: 'v1', requiredcomponenttype: 380 }] }) },
      { re: /RetrieveDependenciesForDelete/, fn: () => response(200, { value: [] }) },
      { re: /^(PATCH|DELETE) /, fn: () => response(204, '') },
      { re: /^GET .*connectionreferences\?\$select=connectionreferencedisplayname,connectionreferencelogicalname&\$filter=connectionid/, fn: () => response(200, { value: [] }) },
      { re: /^GET .*workflows\?\$select=workflowid,name&\$filter=category eq 5 and contains/, fn: () => response(200, { value: [] }) }
    ];
    const targetRoutes: IRoute[] = [
      // Canvas-App hat im Ziel eine andere ID, aber denselben eindeutigen Namen
      { re: /canvasapps\?\$select=canvasappid,name&\$filter=name eq 'cr_testapp_1a2b3'/, fn: () => response(200, { value: [{ canvasappid: 'neu-im-ziel', name: 'cr_testapp_1a2b3' }] }) },
      { re: /bots\?\$select=botid,schemaname,statuscode,publishedon/, fn: () => response(200, { value: [
        { botid: 'anders-im-ziel', schemaname: 'pplf_helfer', statuscode: opts.agentTargetStatus, publishedon: opts.agentTargetPublished ? '2026-02-01T00:00:00Z' : null }] }) },
      { re: /workflows\?\$select=workflowid,statecode/, fn: () => response(200, { value: [{ workflowid: 'f1', statecode: opts.targetFlowOn === false ? 0 : 1 }] }) },
      { re: /connectionreferences\?\$select=connectionreferenceid,connectionreferencelogicalname,connectionid/, fn: () => response(200, { value: [
        { connectionreferenceid: 'r1', connectionreferencelogicalname: 'pplf_sp', connectionid: 'shared-sp-ziel' }] }) },
      { re: /environmentvariabledefinitions\?\$select=environmentvariabledefinitionid,schemaname/, fn: () => response(200, { value: [
        { environmentvariabledefinitionid: 'v1', schemaname: 'pplf_Liste', environmentvariabledefinition_environmentvariablevalue: [{ value: 'Urlaub' }] }] }) }
    ];
    const client = {
      fetch: (u: string, _c: unknown, init: { method: string; body?: string }) => {
        const line = `${init.method} ${decodeURIComponent(u)}`;
        calls.push(line);
        const routes = u.indexOf(src) === 0 ? sourceRoutes : targetRoutes;
        for (const r of routes) {
          if (r.re.test(line)) {
            return Promise.resolve(r.fn(u, init));
          }
        }
        return Promise.resolve(response(404, { error: { code: '0x8006088a', message: 'nicht nachgebildet' } }));
      }
    };
    const factory = { getClient: () => Promise.resolve(client) };
    const deletedConnections: string[] = [];
    const me = { id: 'shared-sp-1', displayName: ME, apiName: 'shared_sharepointonline', connectorDisplayName: 'SharePoint', status: 'Connected',
      createdBy: 'Ich', createdByUpn: ME, accountName: ME };
    const pp = {
      invalidateConnections: () => undefined,
      getConnections: (envId: string) => Promise.resolve(envId === 'q' ? [me] : [{ ...me, id: 'shared-sp-ziel' }]),
      getConnectionPermissions: () => Promise.resolve({ value: [{ properties: { roleName: 'Owner', principal: { type: 'User' } } }] }),
      listFlowsRaw: () => Promise.resolve([]),
      listApps: () => Promise.resolve([]),
      deleteConnection: (_e: string, _a: string, n: string) => { deletedConnections.push(n); calls.push(`DELETE Verbindung ${n}`); return Promise.resolve(); }
    };
    const env = (id: string, url: string): import('../models/types').IEnvironment => ({ id, displayName: id, sku: 'Sandbox', region: 'europe', instanceUrl: url, isDefault: false, isManaged: false });
    const ctx: import('./MoveService').IMoveContext = {
      factory: factory as never, powerPlatform: pp as never, user: { displayName: 'Ich', login: ME },
      source: env('q', src), target: env('z', tgt),
      solution: { solutionid: 's1', uniquename: 'pplf_urlaub', friendlyname: 'Urlaub', version: '1.0.0.0', ismanaged: false } as import('../models/types').ISolution,
      confirmedIds: ['f1', 'r1', 'v1'], onStep: () => undefined, onLog: () => undefined
    };
    return { ctx, calls, deletedConnections };
  }

  it('Vorab-Prüfung: Flow, Variable und Referenz werden gelöscht, die Siteübersicht bleibt mit Grund', async () => {
    const { ctx } = setup('vorab');
    const plan = await ms.analyzeMove(dataverse.DataverseService.get(ctx.factory, ctx.source.instanceUrl), ctx.solution);
    expect(plan.blockedByTables).toBe(false);
    expect(plan.toDelete.map(i => i.id)).toEqual(['f1', 'v1', 'r1']);
    expect(plan.kept.map(k => k.keep.code)).toEqual(['neverType']);
  });

  it('löscht in sicherer Reihenfolge: Flow aus, Flow, Variable, Referenz, Solution, zuletzt die ungenutzte Verbindung', async () => {
    const { ctx, calls, deletedConnections } = setup('ablauf');
    const report = await ms.executeMove(ctx);
    const writes = calls.filter(c => /^(PATCH|DELETE)/.test(c)).map(c => c.replace(/https:\/\/[^/]+\/api\/data\/v9\.2\//, ''));
    expect(writes).toEqual(['PATCH workflows(f1)', 'DELETE workflows(f1)', 'DELETE environmentvariabledefinitions(v1)',
      'DELETE connectionreferences(r1)', 'DELETE solutions(s1)', 'DELETE Verbindung shared-sp-1']);
    expect(report.containerDeleted).toBe(true);
    expect(deletedConnections).toEqual(['shared-sp-1']);
    expect(report.kept.map(k => k.text)).toEqual(['Siteübersicht – wird nicht automatisch gelöscht']);
  });

  it('löscht nichts, was im Ziel nicht lauffähig ist – die Solution selbst wird trotzdem gelöscht', async () => {
    const { ctx, calls } = setup('zielaus', { targetFlowOn: false });
    const report = await ms.executeMove(ctx);
    expect(calls.filter(c => /^(PATCH|DELETE)/.test(c)).map(c => c.replace(/https:\/\/[^/]+\/api\/data\/v9\.2\//, ''))).toEqual(['DELETE solutions(s1)']);
    expect(report.containerDeleted).toBe(true);
    expect(report.kept.filter(k => !k.final).map(k => k.name).sort()).toEqual(['Liste', 'SharePoint', 'Urlaub melden']);
  });

  it('löscht bei Tabellen in der Solution gar nichts', async () => {
    const { ctx, calls } = setup('tabelle', { tables: true });
    const report = await ms.executeMove(ctx);
    expect(report.skipped).toContain('Tabellen');
    expect(calls.filter(c => /^(PATCH|DELETE)/.test(c))).toEqual([]);
  });

  it('löscht einen Agent nur, wenn er im Ziel bereitgestellt und (wie in der Quelle) veröffentlicht ist', async () => {
    for (const c of [{ status: 5, published: true }, { status: 1, published: false }]) {
      const { ctx, calls } = setup(`agent${c.status}${c.published}`, { agentTargetStatus: c.status, agentTargetPublished: c.published });
      ctx.confirmedIds = ['f1', 'r1', 'v1', 'b1'];
      const report = await ms.executeMove(ctx);
      expect(calls.some(x => x.indexOf('PvaDeleteBot') >= 0)).toBe(false);
      expect(report.kept.filter(k => k.name === 'Helfer')[0].text).toContain(c.status === 5 ? 'nicht bereitgestellt' : 'nicht veröffentlicht');
    }
  });

  it('findet die Canvas-App im Ziel über ihren eindeutigen Namen (neue ID) und löscht sie in der Quelle', async () => {
    const { ctx, calls } = setup('canvas', { canvas: true });
    ctx.confirmedIds = ['f1', 'r1', 'v1', 'c1'];
    const report = await ms.executeMove(ctx);
    expect(calls.some(c => /DELETE .*canvasapps\(c1\)/.test(c))).toBe(true);
    expect(report.kept.map(k => k.name)).not.toContain('TEST APP');
    expect(report.containerDeleted).toBe(true);
  });

  it('löscht nur, was bestätigt wurde', async () => {
    const { ctx, calls } = setup('bestaetigt');
    ctx.confirmedIds = ['f1'];
    const report = await ms.executeMove(ctx);
    // Variable und Referenz nicht bestätigt → bleiben einzeln bestehen; die Solution selbst wird gelöscht
    expect(calls.filter(c => /^DELETE/.test(c)).map(c => c.replace(/https:\/\/[^/]+\/api\/data\/v9\.2\//, ''))).toEqual(['DELETE workflows(f1)', 'DELETE solutions(s1)']);
    expect(report.containerDeleted).toBe(true);
    expect(report.kept.map(k => k.name)).toContain('Liste');
  });
});
