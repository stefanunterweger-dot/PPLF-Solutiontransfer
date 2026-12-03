/**
 * „Verschieben“: Nach erfolgreichem Import die Inhalte der Solution in der Quelle löschen – Cloud-Flows, Canvas-Apps,
 * modellgesteuerte Apps, Agents, Umgebungsvariablen, Verbindungsreferenzen und Verbindungen, die sonst niemand nutzt.
 * Was noch anderswo verwendet wird, nicht sicher prüfbar ist oder im Ziel nicht nachweislich lauffähig angekommen ist,
 * bleibt bestehen – immer mit Grund. Tabellen werden nie angefasst (Solutions mit Tabellen sind ausgeschlossen).
 *
 * Aufrufe (typische Solution mit 12 Teilen): Vorab-Prüfung ≈ 20, Ausführung ≈ 40 – nur in Quelle und Ziel dieses
 * Transfers. Gelesen wird gebündelt (ODER-Filter), gelöscht wird einzeln in sicherer Reihenfolge.
 */
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IConnection, IEnvironment, ILogLine, ISolution, StepStatus } from '../models/types';
import { DataverseService, IRawDependency } from './DataverseService';
import { PowerPlatformService } from './PowerPlatformService';
import { ICurrentUser, ownerOf, runAccount, sameAccount } from './connectionOwner';
import { chunk, isApiError, odataString } from './http';
import {
  containsTableData, decideConnection, deleteOutcome, deletionOrder, emptyReport, flowConnectionUsage, flowDetails, ICleanupReport,
  IConnectionFacts, IKeep, IMoveEdge, IMoveItem, IMovePlan, isIgnorableSolution, itemLabel, keepOf, MOVE_KIND_LABELS,
  MOVE_MAX_CANDIDATES, MoveKind, parseConnectionPermissions, propagateKeeps
} from './movePlan';
import { errorMessage } from './utils';

const TYPE_WORKFLOW = 29;
const TYPE_CANVASAPP = 300;
const TYPE_APPMODULE = 80;
const TYPE_ENVVAR = 380;
const TYPE_ENVVALUE = 381;

const ENTITY_SETS: Record<MoveKind, string> = {
  cloudflow: 'workflows', canvasapp: 'canvasapps', appmodule: 'appmodules', agent: 'bots',
  envvar: 'environmentvariabledefinitions', connref: 'connectionreferences'
};
const WORKFLOW_KINDS: Record<number, string> = {
  0: 'Klassischer Workflow', 1: 'Dialog', 2: 'Geschäftsregel', 3: 'Aktion', 4: 'Geschäftsprozessfluss', 6: 'Desktop-Flow', 7: 'KI-Flow'
};

const typeLabel = (t: number): string => DataverseService.componentTypeLabel(t, true);
/** Rechte-Tiefe in Worten (wie im Power Platform Admin Center) */
const depthLabel = (d: string | undefined): string => ({ Basic: 'Benutzer', Local: 'Unternehmenseinheit', Deep: 'Unternehmenseinheit und darunter',
  Global: 'Organisation' } as Record<string, string>)[d || ''] || 'kein Recht';
const idFilter = (field: string, ids: string[]): string => encodeURIComponent(`(${ids.map(id => `${field} eq ${id}`).join(' or ')})`);

/** Liest Datensätze in Blöcken zu 40 IDs. */
async function readByIds<T>(dv: DataverseService, entitySet: string, idField: string, select: string, ids: string[], expand: string = ''): Promise<T[]> {
  const out: T[] = [];
  for (const part of chunk(ids, 40)) {
    out.push(...await dv.queryAll<T>(`${entitySet}?$select=${select}${expand}&$filter=${idFilter(idField, part)}`));
  }
  return out;
}

/** Führt Aufgaben mit begrenzter Parallelität aus (schont die Dienstgrenzen). */
async function limited<T, R>(items: T[], max: number, fn: (item: T) => Promise<R>): Promise<R[]> {
  const results: R[] = new Array(items.length);
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length) {
      const i = next++;
      results[i] = await fn(items[i]);
    }
  };
  const workers: Promise<void>[] = [];
  for (let w = 0; w < Math.min(max, items.length); w++) {
    workers.push(worker());
  }
  await Promise.all(workers);
  return results;
}

interface IRawWorkflow { workflowid: string; name: string; category: number; statecode: number; ismanaged: boolean; clientdata?: string }
interface IRawCanvas { canvasappid: string; displayname?: string; name?: string; canvasapptype?: number; ismanaged: boolean;
  lastmodifiedtime?: string; lastpublishtime?: string }
interface IRawAppModule { appmoduleid: string; name?: string; uniquename?: string; ismanaged: boolean }
interface IRawBot { botid: string; name?: string; schemaname?: string; ismanaged: boolean; publishedon?: string }
interface IRawConnRef { connectionreferenceid: string; connectionreferencedisplayname?: string; connectionreferencelogicalname?: string;
  connectorid?: string; connectionid?: string; ismanaged: boolean }
interface IRawEnvVarDef { environmentvariabledefinitionid: string; displayname?: string; schemaname?: string; ismanaged: boolean;
  defaultvalue?: string; environmentvariabledefinition_environmentvariablevalue?: { value?: string }[] }

/** Interne Arbeitsdaten der Analyse (für die Ausführung wiederverwendet). */
interface IAnalysis {
  plan: IMovePlan;
  /** alle Kandidaten (auch die, die bleiben) */
  candidates: IMoveItem[];
  /** IDs der Agent-Bestandteile, die mit ihrem Agent gehen */
  agentParts: Record<string, string>;
}

/**
 * Vorab-Prüfung „was würde gelöscht, was bleibt warum“ – nur lesend, 5 Minuten gemerkt.
 */
export function analyzeMove(dv: DataverseService, solution: ISolution): Promise<IMovePlan> {
  return dv.cachedAnalysis(`move|${solution.solutionid}`, async () => (await buildAnalysis(dv, solution.solutionid)).plan);
}

async function buildAnalysis(dv: DataverseService, solutionId: string): Promise<IAnalysis> {
  const rows = await dv.getSolutionRows(solutionId);
  const empty = (blocked: boolean): IAnalysis => ({
    plan: { solutionId, blockedByTables: blocked, tooLarge: false, toDelete: [], kept: [], edges: [] }, candidates: [], agentParts: {}
  });
  if (containsTableData(rows, [])) {
    return empty(true);
  }
  const [connRefType, botType, botPartType] = await Promise.all([
    dv.getEntityTypeCode('connectionreference'), dv.getEntityTypeCode('bot'), dv.getEntityTypeCode('botcomponent')
  ]);
  const ids = (t: number | undefined): string[] => t === undefined ? [] : rows.filter(r => Number(r.componenttype) === t).map(r => r.objectid.toLowerCase());

  const kept: Record<string, IKeep> = {};
  const items: Record<string, IMoveItem> = {};
  const add = (item: IMoveItem, keep?: IKeep): void => {
    items[item.id] = item;
    if (keep) {
      kept[item.id] = keep;
    }
  };
  // Lesen je Art – ein Fehler betrifft nur diese Art (bleibt dann mit „nicht lesbar“)
  const read = async <T>(fn: () => Promise<T[]>): Promise<T[] | undefined> => {
    try {
      return await fn();
    } catch {
      return undefined;
    }
  };
  const wfIds = ids(TYPE_WORKFLOW);
  const canvasIds = ids(TYPE_CANVASAPP);
  const appIds = ids(TYPE_APPMODULE);
  const botIds = ids(botType);
  const refIds = ids(connRefType);
  const varIds = ids(TYPE_ENVVAR);
  const [wfs, canvases, apps, bots, refs, vars, botParts, values] = await Promise.all([
    read(() => readByIds<IRawWorkflow>(dv, 'workflows', 'workflowid', 'workflowid,name,category,statecode,ismanaged,clientdata', wfIds)),
    read(() => readByIds<IRawCanvas>(dv, 'canvasapps', 'canvasappid',
      'canvasappid,displayname,name,canvasapptype,ismanaged,lastmodifiedtime,lastpublishtime', canvasIds)),
    read(() => readByIds<IRawAppModule>(dv, 'appmodules', 'appmoduleid', 'appmoduleid,name,uniquename,ismanaged', appIds)),
    read(() => readByIds<IRawBot>(dv, 'bots', 'botid', 'botid,name,schemaname,ismanaged,publishedon', botIds)),
    read(() => readByIds<IRawConnRef>(dv, 'connectionreferences', 'connectionreferenceid',
      'connectionreferenceid,connectionreferencedisplayname,connectionreferencelogicalname,connectorid,connectionid,ismanaged', refIds)),
    read(() => readByIds<IRawEnvVarDef>(dv, 'environmentvariabledefinitions', 'environmentvariabledefinitionid',
      'environmentvariabledefinitionid,displayname,schemaname,ismanaged,defaultvalue', varIds,
      '&$expand=environmentvariabledefinition_environmentvariablevalue($select=value)')),
    read(() => readByIds<{ botcomponentid: string; name?: string; _parentbotid_value?: string }>(dv, 'botcomponents', 'botcomponentid',
      'botcomponentid,name,_parentbotid_value', ids(botPartType))),
    read(() => readByIds<{ environmentvariablevalueid: string; _environmentvariabledefinitionid_value?: string }>(dv,
      'environmentvariablevalues', 'environmentvariablevalueid', 'environmentvariablevalueid,_environmentvariabledefinitionid_value', ids(TYPE_ENVVALUE)))
  ]);
  if (wfs && wfs.some(w => Number(w.category) === 4)) {
    return empty(true);
  }

  // Datensatz fehlt oder Art nicht lesbar → bleibt (nicht endgültig)
  const missing = (type: number, list: string[], found: { id: string }[] | undefined, kind: MoveKind): void => {
    list.forEach(id => {
      if (!found || !found.some(f => f.id === id)) {
        add({ id, componentType: type, kind, name: DataverseService.fallbackName(type, id) },
          keepOf('notReadable', 'konnte nicht gelesen werden'));
      }
    });
  };
  const lc = (s: string | undefined): string => (s || '').toLowerCase();

  (wfs || []).forEach(w => {
    const id = lc(w.workflowid);
    const cat = Number(w.category);
    if (cat !== 5) {
      add({ id, componentType: TYPE_WORKFLOW, name: w.name }, keepOf('neverType', `${WORKFLOW_KINDS[cat] || 'Prozess'} – wird nicht automatisch gelöscht`));
      return;
    }
    const d = flowDetails(w.clientdata);
    const item: IMoveItem = { id, componentType: TYPE_WORKFLOW, kind: 'cloudflow', name: w.name, managed: !!w.ismanaged,
      on: Number(w.statecode) === 1, httpTrigger: d.httpTrigger, embeddedConnections: d.embedded };
    add(item, !d.readable ? keepOf('notReadable', 'Flow-Definition nicht lesbar') : d.httpTrigger
      ? keepOf('httpTrigger', 'hat einen HTTP-Auslöser – ob andere Systeme die alte Adresse aufrufen, ist nicht prüfbar; bei Bedarf selbst löschen')
      : undefined);
  });
  missing(TYPE_WORKFLOW, wfIds, wfs && wfs.map(w => ({ id: lc(w.workflowid) })), 'cloudflow');

  (canvases || []).forEach(c => {
    const id = lc(c.canvasappid);
    const name = c.displayname || c.name || id;
    if (Number(c.canvasapptype || 0) !== 0) {
      add({ id, componentType: TYPE_CANVASAPP, name }, keepOf('neverType', `${Number(c.canvasapptype) === 1 ? 'Komponentenbibliothek' : 'Benutzerdefinierte Seite'} – wird nicht automatisch gelöscht`));
      return;
    }
    const modified = Date.parse(c.lastmodifiedtime || '');
    const published = Date.parse(c.lastpublishtime || '');
    const unpublished = !isNaN(modified) && (isNaN(published) || modified - published > 60 * 1000);
    add({ id, componentType: TYPE_CANVASAPP, kind: 'canvasapp', name, uniqueName: c.name, managed: !!c.ismanaged, unpublishedChanges: unpublished },
      unpublished ? keepOf('unpublished', 'hat gespeicherte, aber nicht veröffentlichte Änderungen – die fehlen im Ziel; erst veröffentlichen und erneut übertragen') : undefined);
  });
  missing(TYPE_CANVASAPP, canvasIds, canvases && canvases.map(c => ({ id: lc(c.canvasappid) })), 'canvasapp');

  (apps || []).forEach(a => add({ id: lc(a.appmoduleid), componentType: TYPE_APPMODULE, kind: 'appmodule', name: a.name || a.uniquename || a.appmoduleid,
    uniqueName: a.uniquename, managed: !!a.ismanaged }));
  missing(TYPE_APPMODULE, appIds, apps && apps.map(a => ({ id: lc(a.appmoduleid) })), 'appmodule');

  if (botType !== undefined) {
    (bots || []).forEach(b => add({ id: lc(b.botid), componentType: botType, kind: 'agent', name: b.name || b.schemaname || b.botid,
      managed: !!b.ismanaged, schemaName: b.schemaname, published: !!b.publishedon }));
    missing(botType, botIds, bots && bots.map(b => ({ id: lc(b.botid) })), 'agent');
  }
  if (connRefType !== undefined) {
    (refs || []).forEach(r => add({ id: lc(r.connectionreferenceid), componentType: connRefType, kind: 'connref',
      name: r.connectionreferencedisplayname || r.connectionreferencelogicalname || r.connectionreferenceid, managed: !!r.ismanaged,
      logicalName: r.connectionreferencelogicalname, connectionId: r.connectionid || undefined, connectorId: r.connectorid }));
    missing(connRefType, refIds, refs && refs.map(r => ({ id: lc(r.connectionreferenceid) })), 'connref');
  }
  (vars || []).forEach(v => {
    const values2 = v.environmentvariabledefinition_environmentvariablevalue || [];
    add({ id: lc(v.environmentvariabledefinitionid), componentType: TYPE_ENVVAR, kind: 'envvar', name: v.displayname || v.schemaname || '',
      managed: !!v.ismanaged, schemaName: v.schemaname, hasValue: !!v.defaultvalue || values2.some(x => !!x.value) });
  });
  missing(TYPE_ENVVAR, varIds, vars && vars.map(v => ({ id: lc(v.environmentvariabledefinitionid) })), 'envvar');

  // Agent-Bestandteile gehen mit ihrem Agent; Werte gehen mit ihrer Umgebungsvariable (Cascade)
  const agentParts: Record<string, string> = {};
  const others: { type: number; id: string; text?: string }[] = [];
  ids(botPartType).forEach(id => {
    const part = (botParts || []).filter(p => lc(p.botcomponentid) === id)[0];
    const parent = part ? lc(part._parentbotid_value) : '';
    if (parent && botIds.indexOf(parent) >= 0) {
      agentParts[id] = parent;
    } else {
      others.push({ type: botPartType as number, id, text: 'Bestandteil eines anderen Agents – wird nicht automatisch gelöscht' });
    }
  });
  ids(TYPE_ENVVALUE).forEach(id => {
    const v = (values || []).filter(x => lc(x.environmentvariablevalueid) === id)[0];
    if (!v || varIds.indexOf(lc(v._environmentvariabledefinitionid_value)) < 0) {
      others.push({ type: TYPE_ENVVALUE, id, text: 'Wert einer Umgebungsvariable außerhalb dieser Solution – wird nicht automatisch gelöscht' });
    }
  });
  const handled = [TYPE_WORKFLOW, TYPE_CANVASAPP, TYPE_APPMODULE, TYPE_ENVVAR, TYPE_ENVVALUE, connRefType, botType, botPartType];
  rows.filter(r => handled.indexOf(Number(r.componenttype)) < 0).forEach(r => others.push({ type: Number(r.componenttype), id: r.objectid.toLowerCase() }));
  if (others.length > 0) {
    let names = new Map<string, string>();
    try {
      names = await dv.resolveComponentNames(others.map(o => ({ type: o.type, id: o.id })), true);
    } catch {
      // Namen sind nur Anzeige
    }
    others.forEach(o => add({ id: o.id, componentType: o.type, name: names.get(DataverseService.nameKey(o.type, o.id)) || DataverseService.fallbackName(o.type, o.id) },
      keepOf('neverType', o.text || `${typeLabel(o.type)} – wird nicht automatisch gelöscht`)));
  }

  const all = Object.keys(items).map(k => items[k]);
  const candidates = all.filter(i => !!i.kind);
  candidates.filter(i => i.managed && !kept[i.id]).forEach(i => { kept[i.id] = keepOf('managed', 'ist verwaltet (gehört zu einer installierten Solution)'); });
  const open = (): IMoveItem[] => candidates.filter(i => !kept[i.id]);
  if (open().length > MOVE_MAX_CANDIDATES) {
    return {
      plan: { solutionId, blockedByTables: false, tooLarge: true, toDelete: [], edges: [],
        kept: all.map(i => ({ item: i, keep: kept[i.id] || keepOf('checkFailed', 'zu viele Teile für automatisches Verschieben') })) },
      candidates, agentParts
    };
  }

  // Auch in einer anderen Solution enthalten? (nur ausdrücklich bekannte System-Solutions zählen nicht)
  try {
    const memberships: { objectid: string; _solutionid_value: string }[] = [];
    for (const part of chunk(open().map(i => i.id), 40)) {
      memberships.push(...await dv.queryAll<{ objectid: string; _solutionid_value: string }>(
        `solutioncomponents?$select=objectid,_solutionid_value&$filter=${encodeURIComponent(
          `(${part.map(id => `objectid eq ${id}`).join(' or ')}) and _solutionid_value ne ${solutionId}`)}`));
    }
    const solIds = memberships.map(m => lc(m._solutionid_value)).filter((s, i, a) => !!s && a.indexOf(s) === i);
    const sols = solIds.length > 0 ? await dv.getSolutionsByIds(solIds) : new Map<string, ISolution>();
    memberships.forEach(m => {
      const sid = lc(m._solutionid_value);
      const s = sols.get(sid);
      if (s && isIgnorableSolution(s)) {
        return;
      }
      const id = lc(m.objectid);
      if (!kept[id]) {
        kept[id] = keepOf('otherSolution', s ? `ist auch in der Solution „${s.friendlyname}“${s.ismanaged ? ' (verwaltet)' : ''} enthalten`
          : 'ist auch in einer weiteren Solution enthalten (Name nicht lesbar)');
      }
    });
  } catch (e) {
    open().forEach(i => { kept[i.id] = keepOf('checkFailed', `Prüfung auf andere Solutions fehlgeschlagen (${errorMessage(e)})`); });
  }

  // Wer verwendet die Komponente sonst noch? (RetrieveDependenciesForDelete je Komponente)
  const candidateIds = candidates.map(i => i.id);
  const valueOfVar: Record<string, boolean> = {};
  ids(TYPE_ENVVALUE).forEach(id => { valueOfVar[id] = true; });
  const edges: IMoveEdge[] = [];
  const external: Record<string, { type: number; id: string }[]> = {};
  await limited(open(), 4, async item => {
    let deps: IRawDependency[];
    try {
      deps = await dv.retrieveDependenciesForDelete(item.id, item.componentType);
    } catch (e) {
      kept[item.id] = keepOf('checkFailed', `Prüfung, wer sie verwendet, fehlgeschlagen (${errorMessage(e)})`);
      return;
    }
    deps.forEach(d => {
      const dep = lc(d.dependentcomponentobjectid);
      const parent = lc(d.dependentcomponentparentid);
      if (!dep || dep === item.id || valueOfVar[dep]) {
        return;
      }
      const owner = candidateIds.indexOf(dep) >= 0 ? dep : agentParts[dep] || (candidateIds.indexOf(parent) >= 0 ? parent : '');
      if (owner && owner !== item.id) {
        edges.push({ dependent: owner, required: item.id });
      } else if (!owner) {
        (external[item.id] = external[item.id] || []).push({ type: Number(d.dependentcomponenttype), id: dep });
      }
    });
  });
  const extIds = Object.keys(external);
  if (extIds.length > 0) {
    let names = new Map<string, string>();
    try {
      const flat: { type: number; id: string }[] = [];
      extIds.forEach(k => external[k].forEach(x => flat.push(x)));
      names = await dv.resolveComponentNames(flat, true);
    } catch {
      // Namen sind nur Anzeige
    }
    extIds.forEach(id => {
      const users = external[id].map(x => `${typeLabel(x.type)} „${names.get(DataverseService.nameKey(x.type, x.id)) || DataverseService.fallbackName(x.type, x.id)}“`)
        .filter((u, i, a) => a.indexOf(u) === i);
      kept[id] = keepOf('usedBy', `wird von ${users.slice(0, 3).join(', ')}${users.length > 3 ? ` und ${users.length - 3} weiteren` : ''} verwendet`);
    });
  }

  const nameOf = (id: string): string => (items[id] ? items[id].name : id);
  const finalKept = propagateKeeps(candidateIds, edges, kept, nameOf);
  return {
    plan: {
      solutionId, blockedByTables: false, tooLarge: false, edges,
      toDelete: deletionOrder(candidates.filter(i => !finalKept[i.id]), edges),
      kept: all.filter(i => !!finalKept[i.id]).map(i => ({ item: i, keep: finalKept[i.id] }))
    },
    candidates, agentParts
  };
}

// ------------------------------------------------------------------ Ziel-Abgleich

/**
 * Nach dem Import: Ist jede zu löschende Komponente im Ziel angekommen und lauffähig? Sonst bleibt sie in der Quelle
 * (nicht endgültig – nach dem Beheben kann man erneut verschieben).
 */
/**
 * Woran eine Komponente im Ziel wiedererkannt wird. Flows behalten beim Import ihre ID; Canvas-Apps bekommen im Ziel
 * eine neue ID und werden deshalb – wie Apps, Agents, Variablen und Referenzen – über ihren eindeutigen Namen gesucht.
 */
const TARGET_KEYS: Record<MoveKind, { field: string; value: (i: IMoveItem) => string | undefined; guid?: boolean }> = {
  cloudflow: { field: 'workflowid', value: i => i.id, guid: true },
  canvasapp: { field: 'name', value: i => i.uniqueName },
  appmodule: { field: 'uniquename', value: i => i.uniqueName },
  agent: { field: 'schemaname', value: i => i.schemaName },
  connref: { field: 'connectionreferencelogicalname', value: i => i.logicalName },
  envvar: { field: 'schemaname', value: i => i.schemaName }
};

async function verifyInTarget(tgt: DataverseService, items: IMoveItem[]): Promise<Record<string, IKeep>> {
  const kept: Record<string, IKeep> = {};
  const check = async (kind: MoveKind, select: string, judge: (item: IMoveItem, row: Record<string, unknown>) => IKeep | undefined,
    expand: string = ''): Promise<void> => {
    const list = items.filter(i => i.kind === kind);
    if (list.length === 0) {
      return;
    }
    const key = TARGET_KEYS[kind];
    const keyOf = (i: IMoveItem): string => (key.value(i) || '').toLowerCase();
    const rows: Record<string, unknown>[] = [];
    try {
      for (const part of chunk(list.filter(i => !!keyOf(i)), 25)) {
        const filter = part.map(i => `${key.field} eq ${key.guid ? key.value(i) : odataString(key.value(i) as string)}`).join(' or ');
        const found = await tgt.queryAll<Record<string, unknown>>(`${ENTITY_SETS[kind]}?$select=${select}${expand}&$filter=${encodeURIComponent(filter)}`);
        found.forEach(r => rows.push(r));
      }
    } catch (e) {
      list.forEach(i => { kept[i.id] = keepOf('checkFailed', `Abgleich mit dem Ziel fehlgeschlagen (${errorMessage(e)})`); });
      return;
    }
    list.forEach(i => {
      const row = keyOf(i) ? rows.filter(r => String(r[key.field] || '').toLowerCase() === keyOf(i))[0] : undefined;
      const keep = row ? judge(i, row) : keepOf('notInTarget', 'ist im Ziel nicht vorhanden');
      if (keep) {
        kept[i.id] = keep;
      }
    });
  };
  await Promise.all([
    check('cloudflow', 'workflowid,statecode', (i, r) => i.on && Number(r.statecode) !== 1
      ? keepOf('targetOff', 'ist im Ziel nicht eingeschaltet – sonst liefe der Flow nirgends') : undefined),
    check('canvasapp', 'canvasappid,name', () => undefined),
    check('appmodule', 'appmoduleid,uniquename', () => undefined),
    // Agent: im Ziel bereitgestellt (statuscode 1) und – falls in der Quelle veröffentlicht – auch dort veröffentlicht
    check('agent', 'botid,schemaname,statuscode,publishedon', (i, r) => Number(r.statuscode) !== 1
      ? keepOf('targetOff', 'ist im Ziel nicht bereitgestellt (läuft noch, fehlgeschlagen oder Copilot-Studio-Kapazität fehlt) – sonst liefe der Agent nirgends')
      : i.published && !r.publishedon
        ? keepOf('targetOff', 'ist im Ziel noch nicht veröffentlicht – sonst liefe der Agent nirgends')
        : undefined),
    check('connref', 'connectionreferenceid,connectionreferencelogicalname,connectionid', (i, r) => r.connectionid
      ? undefined : keepOf('targetUnbound', 'ist im Ziel keiner Verbindung zugeordnet')),
    check('envvar', 'environmentvariabledefinitionid,schemaname,defaultvalue', (i, r) => {
      const values = (r.environmentvariabledefinition_environmentvariablevalue || []) as { value?: string }[];
      const hasValue = !!r.defaultvalue || values.some(v => !!v.value);
      return i.hasValue && !hasValue ? keepOf('targetNoValue', 'hat im Ziel keinen Wert – der Wert aus der Quelle ginge verloren') : undefined;
    }, '&$expand=environmentvariabledefinition_environmentvariablevalue($select=value)')
  ]);
  return kept;
}

// ------------------------------------------------------------------ Ausführung

export interface IMoveContext {
  factory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
  user: ICurrentUser;
  source: IEnvironment;
  target: IEnvironment;
  solution: ISolution;
  /** IDs, die die Person im Bestätigungsdialog gesehen hat (nur diese werden gelöscht) */
  confirmedIds: string[];
  onStep: (key: string, status: StepStatus, detail?: string) => void;
  onLog: (level: ILogLine['level'], text: string) => void;
}

/** Schritte für die Fortschrittsanzeige. */
export const MOVE_STEPS: { key: string; label: string }[] = [
  { key: 'moveCheck', label: 'Löschumfang erneut prüfen und mit dem Ziel abgleichen' },
  { key: 'moveDelete', label: 'Flows, Apps, Agents, Variablen und Verbindungsreferenzen in der Quelle löschen' },
  { key: 'deleteSource', label: 'Solution in der Quelle löschen' },
  { key: 'moveConnections', label: 'Nicht mehr verwendete Verbindungen löschen' }
];

/**
 * Löscht nach erfolgreichem Import in der Quelle. Fängt alle Fehler ab und liefert immer einen Bericht.
 */
export async function executeMove(ctx: IMoveContext): Promise<ICleanupReport> {
  const report = emptyReport();
  const log = ctx.onLog;
  const label = (i: IMoveItem): string => itemLabel(i, typeLabel);
  const kindLabel = (i: IMoveItem): string => (i.kind ? MOVE_KIND_LABELS[i.kind].one : typeLabel(i.componentType));
  const skipAll = (reason: string): ICleanupReport => {
    report.skipped = reason;
    MOVE_STEPS.forEach(s => ctx.onStep(s.key, 'skipped', 'nichts gelöscht'));
    log('warning', `In der Quelle wurde nichts gelöscht: ${reason}`);
    return report;
  };
  if (ctx.source.instanceUrl.toLowerCase() === ctx.target.instanceUrl.toLowerCase()) {
    return skipAll('Quelle und Ziel sind dieselbe Umgebung.');
  }
  const src = DataverseService.get(ctx.factory, ctx.source.instanceUrl);
  const tgt = DataverseService.get(ctx.factory, ctx.target.instanceUrl);

  // 1. Frisch prüfen und mit dem Ziel abgleichen
  ctx.onStep('moveCheck', 'running');
  let analysis: IAnalysis;
  let targetKept: Record<string, IKeep>;
  try {
    src.invalidateCached(`move|${ctx.solution.solutionid}`);
    analysis = await buildAnalysis(src, ctx.solution.solutionid);
    if (analysis.plan.blockedByTables) {
      return skipAll('Die Solution enthält inzwischen Tabellen.');
    }
    if (analysis.plan.tooLarge) {
      return skipAll('Die Solution hat zu viele Teile für automatisches Verschieben.');
    }
    targetKept = await verifyInTarget(tgt, analysis.plan.toDelete);
  } catch (e) {
    ctx.onStep('moveCheck', 'error', errorMessage(e));
    return skipAll(`Die erneute Prüfung ist fehlgeschlagen (${errorMessage(e)}).`);
  }
  const kept: Record<string, IKeep> = { ...targetKept };
  analysis.plan.kept.forEach(k => { kept[k.item.id] = k.keep; });
  analysis.plan.toDelete.forEach(i => {
    if (!kept[i.id] && ctx.confirmedIds.indexOf(i.id) < 0) {
      kept[i.id] = keepOf('notConfirmed', 'ist seit der Bestätigung neu dazugekommen – wurde nicht mitbestätigt', false);
    }
  });
  const items: Record<string, IMoveItem> = {};
  analysis.candidates.forEach(i => { items[i.id] = i; });
  analysis.plan.kept.forEach(k => { items[k.item.id] = k.item; });
  const nameOf = (id: string): string => (items[id] ? items[id].name : id);
  const finalKept = propagateKeeps(analysis.candidates.map(i => i.id), analysis.plan.edges, kept, nameOf);
  const order = deletionOrder(analysis.candidates.filter(i => !finalKept[i.id]), analysis.plan.edges);
  ctx.onStep('moveCheck', 'done', `${order.length} zu löschen, ${Object.keys(finalKept).length} bleiben`);

  // 2. Löschen in sicherer Reihenfolge (Flows erst direkt davor ausschalten)
  ctx.onStep('moveDelete', 'running');
  const deleted: Record<string, boolean> = {};
  const failed: Record<string, boolean> = {};
  const turnedOff: IMoveItem[] = [];
  const setFlow = (id: string, on: boolean): Promise<void> => src.updateRecord('workflows', id, on ? { statecode: 1, statuscode: 2 } : { statecode: 0, statuscode: 1 });
  let n = 0;
  for (const item of order) {
    n++;
    ctx.onStep('moveDelete', 'running', `${n} von ${order.length}: ${label(item)}`);
    // Konnte etwas, das diese Komponente verwendet, nicht gelöscht werden, bleibt sie auch
    const blocker = analysis.plan.edges.filter(e => e.required === item.id && !deleted[e.dependent] && (failed[e.dependent] || !!finalKept[e.dependent]))[0];
    if (blocker) {
      finalKept[item.id] = keepOf('failedDependency', `bleibt, weil „${nameOf(blocker.dependent)}“ nicht gelöscht werden konnte`, false);
      continue;
    }
    const del = async (): Promise<void> => {
      if (item.kind === 'agent') {
        await src.runAction(`bots(${item.id})/Microsoft.Dynamics.CRM.PvaDeleteBot`, {});
      } else {
        await src.deleteRecord(ENTITY_SETS[item.kind as MoveKind], item.id);
      }
    };
    try {
      if (item.kind === 'cloudflow' && item.on) {
        await setFlow(item.id, false);
        turnedOff.push(item);
      }
      try {
        await del();
      } catch (e) {
        const out = isApiError(e) ? deleteOutcome(e.status, e.code, e.message) : 'error';
        if (out === 'active' && item.kind === 'cloudflow') {
          await setFlow(item.id, false);
          await del();
        } else {
          throw e;
        }
      }
      deleted[item.id] = true;
      report.deleted.push({ kind: item.kind as MoveKind, name: item.name });
      log('success', `Gelöscht: ${label(item)}.`);
    } catch (e) {
      const out = isApiError(e) ? deleteOutcome(e.status, e.code, e.message) : 'error';
      if (out === 'gone') {
        deleted[item.id] = true;
        report.deleted.push({ kind: item.kind as MoveKind, name: item.name });
        log('info', `${label(item)} war bereits gelöscht.`);
      } else if (out === 'unknownAction' && item.kind === 'agent') {
        finalKept[item.id] = keepOf('manualDelete', 'kann hier nicht automatisch gelöscht werden – bitte in Copilot Studio löschen');
      } else if (out === 'inUse') {
        failed[item.id] = true;
        finalKept[item.id] = keepOf('usedBy', `wird noch verwendet (beim Löschen gemeldet: ${errorMessage(e)})`, false);
      } else {
        failed[item.id] = true;
        report.failed.push({ kindLabel: kindLabel(item), name: item.name,
          error: out === 'noRights' ? `keine Berechtigung (${errorMessage(e)})` : errorMessage(e) });
        log('warning', `${label(item)} konnte nicht gelöscht werden: ${errorMessage(e)}`);
      }
    }
  }
  // Ausgeschaltete, aber nicht gelöschte Flows wieder einschalten
  for (const f of turnedOff.filter(t => !deleted[t.id])) {
    try {
      await setFlow(f.id, true);
      report.reEnabled.push(f.name);
    } catch {
      report.leftOff.push(f.name);
      log('warning', `Der Flow „${f.name}“ konnte in der Quelle nicht wieder eingeschaltet werden – bitte prüfen.`);
    }
  }
  Object.keys(finalKept).forEach(id => {
    const i = items[id];
    if (i && !deleted[id]) {
      report.kept.push({ kindLabel: kindLabel(i), name: i.name, text: finalKept[id].text, final: finalKept[id].final });
    }
  });
  ctx.onStep('moveDelete', report.failed.length ? 'error' : 'done', `${report.deleted.length} gelöscht` +
    (report.failed.length ? `, ${report.failed.length} fehlgeschlagen` : ''));

  // 3. Solution selbst löschen. Was bleibt, bleibt einzeln (außerhalb der Solution) in der Quelle bestehen und steht mit
  //    Grund im Bericht – die Solution selbst wird nicht mehr gebraucht (sie liegt jetzt im Ziel).
  ctx.onStep('deleteSource', 'running');
  try {
    await src.deleteSolution(ctx.solution.solutionid);
    Object.assign(report, { containerDeleted: true });
    ctx.onStep('deleteSource', 'done', report.kept.length > 0 ? `${report.kept.length} Teil${report.kept.length === 1 ? ' bleibt' : 'e bleiben'} einzeln bestehen` : undefined);
    log('success', `Solution „${ctx.solution.friendlyname}“ in der Quelle gelöscht.`);
  } catch (e) {
    report.containerKeptReason = `Löschen fehlgeschlagen (${errorMessage(e)}) – bitte im Maker-Portal löschen.`;
    report.failed.push({ kindLabel: 'Solution', name: ctx.solution.friendlyname, error: errorMessage(e) });
    ctx.onStep('deleteSource', 'error', 'bitte manuell löschen');
  }

  // 4. Verbindungen, die nur noch die gelöschten Teile verwendet haben
  await removeUnusedConnections(ctx, src, tgt, analysis.candidates, deleted, finalKept, report);
  return report;
}

async function removeUnusedConnections(
  ctx: IMoveContext, src: DataverseService, tgt: DataverseService, candidates: IMoveItem[], deleted: Record<string, boolean>,
  kept: Record<string, IKeep>, report: ICleanupReport
): Promise<void> {
  // Kandidaten: Verbindungen gelöschter Verbindungsreferenzen und direkt eingebettete Verbindungen gelöschter Flows
  const conns: Record<string, { rawId: string; apiName: string; refs: IMoveItem[]; usedByKept: string[] }> = {};
  const addConn = (id: string | undefined, apiName: string, ref?: IMoveItem): void => {
    if (!id) {
      return;
    }
    const k = id.toLowerCase();
    conns[k] = conns[k] || { rawId: id, apiName, refs: [], usedByKept: [] };
    if (ref) {
      conns[k].refs.push(ref);
    }
  };
  candidates.filter(i => deleted[i.id]).forEach(i => {
    if (i.kind === 'connref') {
      addConn(i.connectionId, PowerPlatformService.apiNameFromConnectorId(i.connectorId || ''), i);
    }
    (i.embeddedConnections || []).forEach(e => addConn(e.connectionName, e.apiName));
  });
  const ids = Object.keys(conns);
  if (ids.length === 0) {
    ctx.onStep('moveConnections', 'skipped', 'keine');
    return;
  }
  // Bleibende Teile dieser Solution, die dieselbe Verbindung nutzen
  candidates.filter(i => !deleted[i.id]).forEach(i => {
    const own = [i.connectionId || '', ...(i.embeddedConnections || []).map(e => e.connectionName)].map(x => x.toLowerCase());
    ids.filter(id => own.indexOf(id) >= 0).forEach(id => conns[id].usedByKept.push(i.name));
  });
  ctx.onStep('moveConnections', 'running', 'Verwendung wird geprüft …');
  const pp = ctx.powerPlatform;
  const env = ctx.source.id;
  pp.invalidateConnections(env);
  const settle = async <T>(p: Promise<T>): Promise<T | undefined> => { try { return await p; } catch { return undefined; } };
  const [srcConns, tgtConns, readDepth, flowsRaw, apps] = await Promise.all([
    settle(pp.getConnections(env)),
    settle(pp.getConnections(ctx.target.id)),
    // Lesetiefe für Flows und Verbindungsreferenzen (nur „Organisation“ sieht alle) – mit lesbarem Ergebnis für den Bericht
    (async (): Promise<{ global: boolean; detail: string }> => {
      try {
        const [wf, cr] = await Promise.all([src.getReadPrivilegeName('workflow'), src.getReadPrivilegeName('connectionreference')]);
        if (!wf || !cr) {
          return { global: false, detail: 'Namen der Leserechte nicht ermittelbar' };
        }
        const depths = await src.getPrivilegeDepths([wf, cr]);
        return { global: depths[wf] === 'Global' && depths[cr] === 'Global',
          detail: `Lesen von Flows: ${depthLabel(depths[wf])}, Lesen von Verbindungsreferenzen: ${depthLabel(depths[cr])}` };
      } catch (e) {
        return { global: false, detail: `Rechte nicht lesbar: ${errorMessage(e)}` };
      }
    })(),
    settle(pp.listFlowsRaw(env)),
    settle(pp.listApps(env))
  ]);
  const flowUsage = flowsRaw ? flowConnectionUsage({ value: flowsRaw }) : undefined;
  const deletedFlowIds = candidates.filter(i => i.kind === 'cloudflow' && deleted[i.id]).map(i => i.id);
  // Im Ziel: Welche Verbindung ist der gleichnamigen Verbindungsreferenz zugeordnet?
  const refNames = ids.reduce<string[]>((a, id) => a.concat(conns[id].refs.map(r => r.logicalName || '').filter(x => !!x)), []);
  const tgtBindings = refNames.length > 0 ? await settle(tgt.getConnectionReferenceBindings(refNames)) : undefined;

  for (const id of ids) {
    const c = conns[id];
    const conn = (srcConns || []).filter(x => x.id.toLowerCase() === id)[0];
    const name = conn ? `${conn.displayName} (${PowerPlatformService.connectorLabel(c.apiName)})` : `${PowerPlatformService.connectorLabel(c.apiName)}-Verbindung`;
    const owner = conn ? ownerOf(conn) : undefined;
    const targetSame = !!owner && c.refs.some(r => {
      const bound = tgtBindings && tgtBindings.get((r.logicalName || '').toLowerCase());
      const tc = bound ? (tgtConns || []).filter((x: IConnection) => x.id === bound)[0] : undefined;
      return !!tc && !tc.accountGuessed && !(owner && owner.guessed) && sameAccount(owner, tc) === true;
    });
    let shared: { shared: 'no' | 'yes' | 'unknown'; count: number } = { shared: 'unknown', count: 0 };
    if (conn) {
      const perms = await settle(pp.getConnectionPermissions(env, c.apiName, conn.id));
      shared = perms === undefined ? { shared: 'unknown', count: 0 } : parseConnectionPermissions(perms);
    }
    const connId = conn ? conn.id : c.rawId;
    const otherRefs = await settle(src.queryAll<{ connectionreferencedisplayname?: string; connectionreferencelogicalname?: string }>(
      `connectionreferences?$select=connectionreferencedisplayname,connectionreferencelogicalname&$filter=${encodeURIComponent(`connectionid eq ${odataString(connId)}`)}`));
    const dvFlows = await settle(src.queryAll<{ workflowid: string; name: string }>(
      `workflows?$select=workflowid,name&$filter=${encodeURIComponent(`category eq 5 and contains(clientdata,${odataString(connId)})`)}`));
    const apiFlows = flowUsage ? flowUsage.filter(f => deletedFlowIds.indexOf(f.flowId) < 0 && f.connectionNames.some(x => x.toLowerCase() === id)).map(f => f.name) : undefined;
    const otherFlows = dvFlows && apiFlows
      ? dvFlows.filter(f => deletedFlowIds.indexOf(f.workflowid.toLowerCase()) < 0).map(f => f.name).concat(apiFlows).filter((x, i, a) => a.indexOf(x) === i)
      : undefined;
    const facts: IConnectionFacts = {
      id, apiName: c.apiName, label: name, usedByKept: c.usedByKept,
      visible: !!conn,
      createdByMe: !!conn && !!ctx.user.login && (conn.createdByUpn || '').toLowerCase() === ctx.user.login.toLowerCase(),
      createdByLabel: conn ? conn.createdBy || conn.createdByUpn || '' : '',
      runAccount: conn ? runAccount(conn) : '',
      runAccountGuessed: !!(conn && conn.accountGuessed),
      runIsMe: !!conn && !!ctx.user.login && runAccount(conn).toLowerCase() === ctx.user.login.toLowerCase() && !conn.accountGuessed,
      sameAccountInTarget: targetSame,
      shared: shared.shared, sharedCount: shared.count,
      readDepthGlobal: readDepth.global,
      readDepthDetail: readDepth.detail,
      otherRefs: otherRefs ? otherRefs.map(r => r.connectionreferencedisplayname || r.connectionreferencelogicalname || '?') : undefined,
      otherFlows,
      // Alle Apps, auf die die Person Zugriff hat (eigene und mit ihr geteilte) – sie nutzen beim Öffnen ihre Verbindungen
      ownAppsSameConnector: apps ? apps.filter(a => a.apiNames.indexOf(c.apiName.toLowerCase()) >= 0).map(a => a.displayName) : undefined
    };
    const decision = decideConnection(facts);
    if (!decision.remove || !conn) {
      report.connectionsKept.push({ name, text: decision.reason || '' });
      continue;
    }
    try {
      await pp.deleteConnection(env, c.apiName, conn.id);
      report.connectionsDeleted.push(name);
      ctx.onLog('success', `Verbindung gelöscht: ${name}.`);
    } catch (e) {
      report.connectionsKept.push({ name, text: `Löschen fehlgeschlagen (${errorMessage(e)})` });
    }
  }
  ctx.onStep('moveConnections', 'done', `${report.connectionsDeleted.length} gelöscht, ${report.connectionsKept.length} bleiben`);
}

