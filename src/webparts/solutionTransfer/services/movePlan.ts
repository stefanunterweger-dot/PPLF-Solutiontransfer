/**
 * „Verschieben“: Welche Teile einer Solution werden nach erfolgreichem Import in der Quelle gelöscht – und welche
 * bleiben, weil sie noch anderswo verwendet werden oder nicht sicher gelöscht werden können?
 * Grundsatz: im Zweifel bleibt eine Komponente bestehen – immer mit angezeigtem Grund. Tabellen werden nie angefasst
 * (enthält die Solution Tabellen, ist „Verschieben“ gar nicht wählbar).
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

/** Arten, die gelöscht werden können. Alles andere bleibt („wird nicht automatisch gelöscht“). */
export type MoveKind = 'cloudflow' | 'canvasapp' | 'appmodule' | 'agent' | 'envvar' | 'connref';

export const MOVE_KIND_LABELS: Record<MoveKind, { one: string; many: string }> = {
  cloudflow: { one: 'Cloud-Flow', many: 'Cloud-Flows' },
  canvasapp: { one: 'Canvas-App', many: 'Canvas-Apps' },
  appmodule: { one: 'Modellgesteuerte App', many: 'Modellgesteuerte Apps' },
  agent: { one: 'Agent', many: 'Agents' },
  envvar: { one: 'Umgebungsvariable', many: 'Umgebungsvariablen' },
  connref: { one: 'Verbindungsreferenz', many: 'Verbindungsreferenzen' }
};

/** Löschreihenfolge bei Gleichstand: wer etwas verwendet, kommt vor dem, was er verwendet */
export const MOVE_KIND_ORDER: MoveKind[] = ['agent', 'appmodule', 'canvasapp', 'cloudflow', 'envvar', 'connref'];

/** Mehr Kandidaten → kein automatisches Verschieben (zu viele Aufrufe, zu unübersichtlich) */
export const MOVE_MAX_CANDIDATES = 100;

/** Tabellen-Schema: Tabelle, Spalte, Beziehung (1:N, N:N), Schlüssel */
export const TABLE_COMPONENT_TYPES = [1, 2, 3, 10, 14];

/** Zeile aus solutioncomponents */
export interface ISolutionRow {
  componenttype: number;
  objectid: string;
}

export interface IMoveItem {
  /** objectid (klein geschrieben) */
  id: string;
  componentType: number;
  /** undefined = Art wird nicht automatisch gelöscht */
  kind?: MoveKind;
  name: string;
  managed?: boolean;
  /** Cloud-Flow: war in der Quelle eingeschaltet */
  on?: boolean;
  /** Cloud-Flow: wird über eine HTTP-Adresse von außen aufgerufen */
  httpTrigger?: boolean;
  /** Cloud-Flow: direkt eingebettete Verbindungen (ohne Verbindungsreferenz) */
  embeddedConnections?: { apiName: string; connectionName: string }[];
  /** Canvas-App: gespeicherte, aber nicht veröffentlichte Änderungen */
  unpublishedChanges?: boolean;
  /** Verbindungsreferenz */
  logicalName?: string;
  connectionId?: string;
  connectorId?: string;
  /** Umgebungsvariable / Agent */
  schemaName?: string;
  /** Canvas-App / modellgesteuerte App: eindeutiger Name (zum Wiederfinden im Ziel – Canvas-Apps bekommen dort eine neue ID) */
  uniqueName?: string;
  /** Umgebungsvariable: hat in der Quelle einen Wert (aktuell oder Standard) */
  hasValue?: boolean;
  /** Agent: in der Quelle veröffentlicht (z. B. in Teams) */
  published?: boolean;
}

export type KeepCode = 'neverType' | 'managed' | 'otherSolution' | 'usedBy' | 'usedByKept' | 'httpTrigger' | 'unpublished'
  | 'manualDelete' | 'notReadable' | 'checkFailed' | 'notInTarget' | 'targetOff' | 'targetUnbound' | 'targetNoValue'
  | 'notConfirmed' | 'deleteFailed' | 'failedDependency';

/**
 * Warum eine Komponente bleibt. `final` = endgültiger Grund (z. B. von anderen verwendet); nicht endgültige Gründe
 * (Prüfung fehlgeschlagen, im Ziel nicht angekommen …) lassen die Solution in der Quelle bestehen, damit man nachsehen
 * und es später erneut versuchen kann.
 */
export interface IKeep {
  code: KeepCode;
  text: string;
  final: boolean;
}

const FINAL_CODES: KeepCode[] = ['neverType', 'managed', 'otherSolution', 'usedBy', 'httpTrigger', 'unpublished', 'manualDelete'];

export function keepOf(code: KeepCode, text: string, final?: boolean): IKeep {
  return { code, text, final: final === undefined ? FINAL_CODES.indexOf(code) >= 0 : final };
}

/** Kante: `dependent` verwendet `required` – `dependent` muss vorher gelöscht werden */
export interface IMoveEdge {
  dependent: string;
  required: string;
}

export interface IMovePlan {
  solutionId: string;
  /** Solution enthält Tabellen → es wird nichts gelöscht */
  blockedByTables: boolean;
  /** Zu viele Kandidaten → kein automatisches Verschieben */
  tooLarge: boolean;
  /** wird gelöscht – in Löschreihenfolge */
  toDelete: IMoveItem[];
  /** bleibt bestehen, mit Grund */
  kept: { item: IMoveItem; keep: IKeep }[];
  edges: IMoveEdge[];
}

/** Enthält die Solution Tabellen (inkl. Spalten, Beziehungen, Schlüssel) oder Geschäftsprozessflüsse (eigene Tabelle)? */
export function containsTableData(rows: ISolutionRow[], workflowCategories: number[]): boolean {
  return rows.some(r => TABLE_COMPONENT_TYPES.indexOf(Number(r.componenttype)) >= 0) ||
    workflowCategories.some(c => Number(c) === 4);
}

const IGNORABLE_SOLUTION_NAMES = ['default', 'active', 'basic', 'system'];
/** Default-Solution und „Common Data Services Default Solution“ */
const IGNORABLE_SOLUTION_IDS = ['fd140aad-4df4-11dd-bd17-0019b9312238', '00000001-0000-0000-0001-00000000009b'];
const CDS_DEFAULT_NAME = /^common data services? default solution$/i;

/**
 * Solutions, in denen jede Komponente der Umgebung ohnehin steckt (System-Solutions) bzw. die Hilfs-Pakete des Webparts.
 * Nur ausdrücklich bekannte – jede andere Solution (auch eine unsichtbare) zählt als „wird dort verwendet“.
 */
export function isIgnorableSolution(s: { solutionid: string; uniquename: string; friendlyname?: string }): boolean {
  const name = (s.uniquename || '').toLowerCase();
  return IGNORABLE_SOLUTION_NAMES.indexOf(name) >= 0 ||
    IGNORABLE_SOLUTION_IDS.indexOf((s.solutionid || '').toLowerCase()) >= 0 ||
    name.indexOf('pplf_xfer_') === 0 ||
    CDS_DEFAULT_NAME.test(s.friendlyname || '');
}

export interface IFlowDetails {
  /** Definition lesbar? Sonst bleibt der Flow (Auslöser und Verbindungen unbekannt) */
  readable: boolean;
  httpTrigger: boolean;
  embedded: { apiName: string; connectionName: string }[];
}

interface IRawFlowConnRef {
  id?: string;
  api?: { name?: string };
  connectionName?: string;
  connection?: { connectionReferenceLogicalName?: string; name?: string };
  connectionReferenceLogicalName?: string;
}

/** Wertet workflow.clientdata aus: HTTP-Auslöser und direkt eingebettete Verbindungen. */
export function flowDetails(clientdata: unknown): IFlowDetails {
  const none: IFlowDetails = { readable: false, httpTrigger: false, embedded: [] };
  if (!clientdata || typeof clientdata !== 'string') {
    return none;
  }
  let parsed: { properties?: { definition?: { triggers?: Record<string, { type?: string; kind?: string }> };
    connectionReferences?: Record<string, IRawFlowConnRef> } };
  try {
    parsed = JSON.parse(clientdata);
  } catch {
    return none;
  }
  const props = parsed && parsed.properties;
  const triggers = props && props.definition && props.definition.triggers;
  if (!props || !triggers || typeof triggers !== 'object') {
    return none;
  }
  const httpTrigger = Object.keys(triggers).some(k => {
    const t = triggers[k] || {};
    return (t.type || '').toLowerCase() === 'request' && (!t.kind || t.kind.toLowerCase() === 'http');
  });
  const embedded: { apiName: string; connectionName: string }[] = [];
  const refs = props.connectionReferences || {};
  Object.keys(refs).forEach(key => {
    const r = refs[key] || {};
    const logical = (r.connection && r.connection.connectionReferenceLogicalName) || r.connectionReferenceLogicalName;
    const connectionName = r.connectionName || (r.connection && r.connection.name) || '';
    if (logical || !connectionName) {
      return;
    }
    const apiName = (r.api && r.api.name) || (r.id ? r.id.split('/').pop() || key : key);
    embedded.push({ apiName, connectionName });
  });
  return { readable: true, httpTrigger, embedded };
}

/**
 * Bleibt eine Komponente, bleibt auch alles, was sie verwendet (sonst wäre sie danach kaputt) – wiederholt bis nichts
 * mehr dazukommt. Der Grund ist endgültig, wenn der Grund der verwendenden Komponente endgültig ist.
 */
export function propagateKeeps(
  candidateIds: string[], edges: IMoveEdge[], kept: Record<string, IKeep>, nameOf: (id: string) => string
): Record<string, IKeep> {
  const result: Record<string, IKeep> = { ...kept };
  let changed = true;
  while (changed) {
    changed = false;
    edges.forEach(e => {
      const d = result[e.dependent];
      if (d && !result[e.required] && candidateIds.indexOf(e.required) >= 0) {
        result[e.required] = keepOf('usedByKept', `wird von „${nameOf(e.dependent)}“ verwendet, das bestehen bleibt`, d.final);
        changed = true;
      }
    });
  }
  return result;
}

/** Löschreihenfolge: zuerst, was niemand mehr (unter den noch zu Löschenden) verwendet; bei Gleichstand/Zyklus feste Reihenfolge. */
export function deletionOrder(items: IMoveItem[], edges: IMoveEdge[]): IMoveItem[] {
  const rank = (i: IMoveItem): number => (i.kind ? MOVE_KIND_ORDER.indexOf(i.kind) : 99);
  const remaining = items.slice().sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name, 'de'));
  const out: IMoveItem[] = [];
  while (remaining.length > 0) {
    const ids = remaining.map(i => i.id);
    let idx = -1;
    for (let k = 0; k < remaining.length && idx < 0; k++) {
      const id = remaining[k].id;
      const stillUsed = edges.some(e => e.required === id && e.dependent !== id && ids.indexOf(e.dependent) >= 0);
      if (!stillUsed) {
        idx = k;
      }
    }
    out.push(remaining.splice(idx < 0 ? 0 : idx, 1)[0]);
  }
  return out;
}

export type DeleteOutcome = 'deleted' | 'gone' | 'inUse' | 'active' | 'noRights' | 'unknownAction' | 'error';

/**
 * Ergebnis eines Lösch-Aufrufs. „Nicht gefunden“ zählt nur mit dem Dataverse-Code für „Datensatz existiert nicht“
 * als bereits gelöscht – ein 404 wegen falscher Adresse ist ein Fehler (sonst würde z. B. die Verbindung eines noch
 * vorhandenen Flows gelöscht).
 */
export function deleteOutcome(status: number | undefined, code?: string, message?: string): DeleteOutcome {
  if (status === 200 || status === 202 || status === 204) {
    return 'deleted';
  }
  const c = (code || '').toLowerCase();
  if (status === 404 && c === '0x80040217') {
    return 'gone';
  }
  if (c === '0x8004f01f' || c === '0x80072360') {
    return 'inUse';
  }
  if (c === '0x8004500f' || c === '0x80060466') {
    return 'active';
  }
  if (status === 403 || status === 401 || c === '0x80040220') {
    return 'noRights';
  }
  if (status === 404 && /not found for the segment/i.test(message || '')) {
    return 'unknownAction';
  }
  return 'error';
}

// ------------------------------------------------------------------ Verbindungen

/** Was über eine Verbindung bekannt ist, die nach dem Löschen nicht mehr gebraucht werden könnte. */
export interface IConnectionFacts {
  /** connectionName (z. B. shared-sharepointonl-…) */
  id: string;
  apiName: string;
  /** Anzeige (Name der Verbindung bzw. Connector) */
  label: string;
  /** Komponenten dieser Solution, die bestehen bleiben und die Verbindung verwenden */
  usedByKept: string[];
  /** in der Verbindungsliste der Quelle sichtbar (eigene oder geteilte) */
  visible: boolean;
  createdByMe: boolean;
  createdByLabel: string;
  /** angemeldetes Konto (leer = unbekannt) */
  runAccount: string;
  runAccountGuessed: boolean;
  runIsMe: boolean;
  /** im Ziel ist der passenden Verbindungsreferenz eine Verbindung mit demselben Konto zugeordnet */
  sameAccountInTarget: boolean;
  /** Freigaben: 'no' = nur Besitzer, 'yes' = geteilt, 'unknown' = nicht prüfbar */
  shared: 'no' | 'yes' | 'unknown';
  sharedCount?: number;
  /** Lesetiefe „Organisation“ für Flows und Verbindungsreferenzen (sonst ist „sonst niemand“ nicht prüfbar) */
  readDepthGlobal: boolean;
  /** gefundene Rechte in Worten (für den Grund) */
  readDepthDetail?: string;
  /** andere Verbindungsreferenzen der Umgebung (undefined = nicht prüfbar) */
  otherRefs?: string[];
  /** andere Flows (undefined = nicht prüfbar) */
  otherFlows?: string[];
  /** Apps, auf die die Person Zugriff hat (eigene und mit ihr geteilte), mit demselben Connector (undefined = nicht prüfbar) */
  ownAppsSameConnector?: string[];
}

const list = (names: string[]): string => {
  const shown = names.slice(0, 3).map(n => `„${n}“`).join(', ');
  return names.length > 3 ? `${shown} und ${names.length - 3} weiteren` : shown;
};

/**
 * Darf die Verbindung gelöscht werden? Nur, wenn sie nachweislich niemand mehr nutzt (Vorgabe: „wirklich gar keiner“).
 * Die erste nicht erfüllte Regel ist der angezeigte Grund.
 */
export function decideConnection(f: IConnectionFacts): { remove: boolean; reason?: string } {
  const keepIt = (reason: string): { remove: boolean; reason: string } => ({ remove: false, reason });
  if (f.usedByKept.length > 0) {
    return keepIt(`wird von ${list(f.usedByKept)} verwendet, das bestehen bleibt`);
  }
  if (!f.visible) {
    return keepIt('gehört einer anderen Person und ist nicht mit dir geteilt');
  }
  if (!f.createdByMe) {
    return keepIt(`angelegt von ${f.createdByLabel || 'einer anderen Person'} – nur diese Person oder ein Admin kann sie löschen`);
  }
  if (!f.runAccount || f.runAccountGuessed) {
    return keepIt('mit welchem Konto sie angemeldet ist, ist nicht sicher bekannt');
  }
  if (!f.runIsMe && !f.sameAccountInTarget) {
    return keepIt(`ist mit dem Konto ${f.runAccount} angemeldet, und im Ziel ist keine Verbindung mit diesem Konto zugeordnet – ` +
      'zum Neuanlegen bräuchte man dessen Anmeldedaten');
  }
  if (f.shared !== 'no') {
    return keepIt(f.shared === 'yes'
      ? `ist mit ${f.sharedCount && f.sharedCount > 0 ? `${f.sharedCount} weiteren Personen oder Gruppen` : 'anderen'} geteilt`
      : 'ob sie mit anderen geteilt ist, ließ sich nicht prüfen');
  }
  if (!f.readDepthGlobal) {
    return keepIt('mit deinen Rechten ist nicht vollständig prüfbar, ob andere Flows oder Verbindungsreferenzen sie nutzen – ' +
      `dafür braucht es Lesen auf Ebene „Organisation“${f.readDepthDetail ? ` (gefunden: ${f.readDepthDetail})` : ''}`);
  }
  if (!f.otherRefs) {
    return keepIt('ob andere Verbindungsreferenzen sie nutzen, ließ sich nicht prüfen');
  }
  if (f.otherRefs.length > 0) {
    return keepIt(`wird von der Verbindungsreferenz ${list(f.otherRefs)} verwendet`);
  }
  if (!f.otherFlows) {
    return keepIt('ob Flows außerhalb von Solutions sie nutzen, ließ sich nicht prüfen (Power-Automate-Schnittstelle nicht erreichbar)');
  }
  if (f.otherFlows.length > 0) {
    return keepIt(`wird vom Flow ${list(f.otherFlows)} verwendet`);
  }
  if (!f.ownAppsSameConnector) {
    return keepIt('ob Apps, die du besitzt oder verwendest, sie nutzen, ließ sich nicht prüfen');
  }
  if (f.ownAppsSameConnector.length > 0) {
    return keepIt(`die App ${list(f.ownAppsSameConnector)} (eigene oder mit dir geteilte) nutzt denselben Connector – ob genau diese Verbindung, ist nicht feststellbar`);
  }
  return { remove: true };
}

/** Freigaben einer Verbindung (api.powerapps.com …/permissions): nur der Besitzer? */
export function parseConnectionPermissions(json: unknown): { shared: 'no' | 'yes' | 'unknown'; count: number } {
  const value = json && (json as { value?: unknown }).value;
  if (!Array.isArray(value)) {
    return { shared: 'unknown', count: 0 };
  }
  const others = value.filter(p => {
    const props = (p && (p as { properties?: { roleName?: string; principal?: { type?: string } } }).properties) || {};
    const role = (props.roleName || '').toLowerCase();
    const type = ((props.principal && props.principal.type) || '').toLowerCase();
    return role !== 'owner' || type === 'tenant' || type === 'group';
  });
  return { shared: others.length > 0 ? 'yes' : 'no', count: others.length };
}

/**
 * Flow-Liste der Power-Automate-Schnittstelle: Welche Flows nutzen welche Verbindung? undefined = Aufbau nicht wie
 * erwartet (dann gilt „nicht prüfbar“).
 */
export function flowConnectionUsage(json: unknown): { flowId: string; name: string; connectionNames: string[] }[] | undefined {
  const value = json && (json as { value?: unknown }).value;
  if (!Array.isArray(value)) {
    return undefined;
  }
  const out: { flowId: string; name: string; connectionNames: string[] }[] = [];
  for (const f of value) {
    const flow = (f || {}) as { name?: string; properties?: { displayName?: string; workflowEntityId?: string; connectionReferences?: unknown } };
    const props = flow.properties || {};
    const refs = props.connectionReferences;
    const names: string[] = [];
    if (refs !== undefined && refs !== null) {
      if (typeof refs !== 'object') {
        return undefined;
      }
      const entries = Array.isArray(refs) ? refs : Object.keys(refs).map(k => (refs as Record<string, unknown>)[k]);
      for (const r of entries) {
        const name = r && (r as { connectionName?: unknown }).connectionName;
        if (typeof name === 'string' && name) {
          names.push(name);
        }
      }
    }
    out.push({ flowId: (props.workflowEntityId || flow.name || '').toLowerCase(), name: props.displayName || flow.name || 'Flow', connectionNames: names });
  }
  return out;
}

// ------------------------------------------------------------------ Bericht

export interface ICleanupReport {
  /** Grund, warum gar nichts gelöscht wurde */
  skipped?: string;
  deleted: { kind: MoveKind; name: string }[];
  kept: { kindLabel: string; name: string; text: string; final: boolean }[];
  failed: { kindLabel: string; name: string; error: string }[];
  /** ausgeschaltet und danach wieder eingeschaltet (Löschen hat nicht geklappt) */
  reEnabled: string[];
  /** konnten nicht wieder eingeschaltet werden */
  leftOff: string[];
  containerDeleted: boolean;
  /** Grund, warum die Solution selbst bleibt */
  containerKeptReason?: string;
  connectionsDeleted: string[];
  connectionsKept: { name: string; text: string }[];
}

export function emptyReport(): ICleanupReport {
  return { deleted: [], kept: [], failed: [], reEnabled: [], leftOff: [], containerDeleted: false, connectionsDeleted: [], connectionsKept: [] };
}

/** Bezeichnung einer Komponente in Meldungen („Cloud-Flow „Rechnung ablegen““). */
export function itemLabel(item: IMoveItem, typeLabel: (type: number) => string): string {
  return `${item.kind ? MOVE_KIND_LABELS[item.kind].one : typeLabel(item.componentType)} „${item.name}“`;
}

/** Kurzfassung für Ergebnis und Protokoll-Liste. */
export function summarizeCleanup(r: ICleanupReport): string {
  if (r.skipped) {
    return `In der Quelle wurde nichts gelöscht: ${r.skipped}`;
  }
  const parts: string[] = [];
  parts.push(`In der Quelle gelöscht: ${r.deleted.length} Komponente${r.deleted.length === 1 ? '' : 'n'}` +
    (r.connectionsDeleted.length ? ` und ${r.connectionsDeleted.length} Verbindung${r.connectionsDeleted.length === 1 ? '' : 'en'}` : '') +
    (r.containerDeleted ? ' sowie die Solution selbst' : '') + '.');
  const keptNames = r.kept.map(k => `${k.kindLabel} „${k.name}“`).concat(r.connectionsKept.map(c => `Verbindung ${c.name}`));
  if (keptNames.length > 0) {
    parts.push(`Bestehen ${keptNames.length === 1 ? 'bleibt' : 'bleiben'}: ${keptNames.slice(0, 4).join(', ')}` +
      `${keptNames.length > 4 ? ` und ${keptNames.length - 4} weitere` : ''} (Gründe unter „In der Quelle“).`);
  }
  if (r.failed.length > 0) {
    parts.push(`${r.failed.length} Löschung${r.failed.length === 1 ? '' : 'en'} fehlgeschlagen.`);
  }
  if (!r.containerDeleted && r.containerKeptReason) {
    parts.push(`Die Solution bleibt in der Quelle: ${r.containerKeptReason}`);
  }
  return parts.join(' ');
}

/** Kurzübersicht „2 Cloud-Flows · 1 Canvas-App“ */
export function countByKind(items: { kind?: MoveKind }[]): string {
  return MOVE_KIND_ORDER
    .map(k => ({ k, n: items.filter(i => i.kind === k).length }))
    .filter(x => x.n > 0)
    .map(x => `${x.n} ${x.n === 1 ? MOVE_KIND_LABELS[x.k].one : MOVE_KIND_LABELS[x.k].many}`)
    .join(' · ');
}

/**
 * Upgrade-Schutz: Welche Komponenten der Ziel-Solution fehlen in der Quell-Solution? Ein Upgrade (Holding-Solution +
 * DeleteAndPromote) würde sie im Ziel löschen – z. B. nach einem teilweisen „Verschieben“. Verglichen werden nur Arten,
 * deren ID beim Import erhalten bleibt (Workflows, Canvas-Apps, modellgesteuerte Apps, Umgebungsvariablen sowie die
 * je Umgebung ermittelten Typen für Verbindungsreferenzen und Agents).
 */
export function upgradeLosses(sourceRows: ISolutionRow[], targetRows: ISolutionRow[], watchedTypes: number[]): ISolutionRow[] {
  const inSource: Record<string, boolean> = {};
  sourceRows.forEach(r => { inSource[(r.objectid || '').toLowerCase()] = true; });
  return targetRows.filter(r => watchedTypes.indexOf(Number(r.componenttype)) >= 0 && !inSource[(r.objectid || '').toLowerCase()]);
}
