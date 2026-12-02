import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment } from '../models/types';
import { DataverseService } from './DataverseService';
import { PowerPlatformService } from './PowerPlatformService';
import { discoveryOnly } from './environments';
import { buildDiscoveryIndex, decideFromAccess, preDecide, readRoleCache, RoleDecision, roleCacheKey, writeRoleCache } from './environmentAccess';

/** Gleichzeitige Prüfungen (je Umgebung 2 kleine Aufrufe: WhoAmI und eine Sammelabfrage der Rechte) */
const PARALLEL = 4;
/** Höchstens so viele Umgebungen je Durchlauf einzeln prüfen – der Rest folgt beim nächsten Laden (Ergebnisse werden gemerkt) */
const MAX_CHECKS_PER_RUN = 100;

export interface IRoleFilterResult {
  environments: IEnvironment[];
  /** Kandidaten insgesamt (BAP-Sichten, Global Discovery, selbst hinzugefügte) */
  candidates: number;
  /** davon in diesem Durchlauf einzeln geprüft */
  checked: number;
  /** Rechte nicht eindeutig prüfbar – trotzdem angezeigt */
  unknown: number;
  /** nicht geprüft (Obergrenze erreicht oder ohne Discovery nur über die Admin-Sicht) – nicht angezeigt, aber im Dialog „Umgebung fehlt?“ wählbar */
  unchecked: IEnvironment[];
  /** gemerkte, ältere Entscheidungen verwendet – bitte im Hintergrund neu prüfen (recheckStale) */
  staleCount: number;
  /** Global Discovery war nicht verfügbar */
  discoveryFailed: boolean;
}

/**
 * Nur Umgebungen, in denen die Person System Administrator oder System Customizer ist (Rollen direkt, über Teams
 * oder Entra-Gruppen-Teams – erkannt an den Rechten „Anpassungen exportieren“ UND „importieren“).
 *
 * Kandidaten: BAP-Sichten (make.powerapps.com + als Admin) und Umgebungen aus Global Discovery, die in keiner BAP-Sicht
 * stehen (z. B. reiner System Customizer ohne Maker-Rolle). Sparsam:
 *  1. gemerkte Prüfergebnisse (24 h ohne Aufruf, bis 7 Tage als Startwert mit Neuprüfung im Hintergrund),
 *  2. Global Discovery als Vorfilter (ein Aufruf, 4 h gemerkt): kein Dataverse-Benutzer → ausblenden,
 *     System Administrator → anzeigen – beides ohne weiteren Aufruf und ohne die Person irgendwo anzulegen,
 *  3. nur der Rest wird geprüft (höchstens 100 je Durchlauf).
 * Selbst hinzugefügte Umgebungen werden nie ausgeblendet. Gemerkt werden nur tatsächlich geprüfte Ergebnisse.
 */
export async function filterEnvironmentsByRole(
  factory: AadHttpClientFactory,
  pp: PowerPlatformService,
  userKey: string,
  bapCandidates: IEnvironment[],
  opts: {
    /** „Umgebungen neu laden“: gemerkte Ergebnisse und Discovery ignorieren, alles neu prüfen */
    force: boolean;
    /** gemerkte, ältere Entscheidungen erneut prüfen (Hintergrund) */
    recheckStale?: boolean;
    isManual: (id: string) => boolean;
    onProgress?: (done: number, total: number) => void;
  }
): Promise<IRoleFilterResult> {
  let raw: string | undefined;
  try {
    raw = localStorage.getItem(roleCacheKey(userKey)) || undefined;
  } catch {
    raw = undefined;
  }
  // Alle gemerkten Ergebnisse – bei „neu laden“ nur noch als Rückfall für Umgebungen, die in diesem Durchlauf nicht geprüft werden können
  const remembered = readRoleCache(raw);
  const cached = opts.force ? {} : remembered;
  const discovery = await pp.getDiscovery(opts.force);
  const index = buildDiscoveryIndex(discovery.list, !!discovery.error);
  const candidates = index.usable
    ? bapCandidates.concat(discoveryOnly(discovery.list, bapCandidates)).sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'))
    : bapCandidates;

  const decided: Record<string, RoleDecision | undefined> = {};
  const toCheck: IEnvironment[] = [];
  const unchecked: IEnvironment[] = [];
  let staleCount = 0;
  candidates.forEach(env => {
    const id = env.id.toLowerCase();
    const hit = cached[id];
    if (opts.isManual(env.id)) {
      decided[id] = 'allow';
      return;
    }
    const pre = preDecide(env, index);
    if (pre === 'allow' || pre === 'deny') {
      decided[id] = pre; // aus Discovery – kostet nichts, wird nicht gemerkt
    } else if (hit && !(hit.stale && opts.recheckStale)) {
      decided[id] = hit.d;
      if (hit.stale) {
        staleCount++;
      }
    } else if (pre === 'check' && toCheck.length < MAX_CHECKS_PER_RUN) {
      toCheck.push(env);
    } else if (remembered[id]) {
      // Nicht prüfbar (Obergrenze erreicht oder nur-Admin-Umgebung ohne Discovery): gemerktes Ergebnis weiterverwenden
      decided[id] = remembered[id].d;
    } else {
      unchecked.push(env);
    }
  });

  let done = 0;
  let unknown = 0;
  const checkedDecisions: Record<string, RoleDecision> = {};
  if (opts.onProgress && toCheck.length > 0) {
    opts.onProgress(0, toCheck.length);
  }
  const queue = toCheck.slice();
  const worker = async (): Promise<void> => {
    let env = queue.shift();
    while (env) {
      const svc = DataverseService.get(factory, env.instanceUrl);
      if (opts.force || opts.recheckStale) {
        svc.clearAccessCache();
      }
      const decision = await svc.checkCustomizerAccess().then(decideFromAccess, () => undefined);
      const id = env.id.toLowerCase();
      decided[id] = decision;
      if (decision) {
        checkedDecisions[id] = decision;
      } else {
        unknown++;
      }
      done++;
      if (opts.onProgress) {
        opts.onProgress(done, toCheck.length);
      }
      env = queue.shift();
    }
  };
  const workers: Promise<void>[] = [];
  for (let i = 0; i < Math.min(PARALLEL, toCheck.length); i++) {
    workers.push(worker());
  }
  await Promise.all(workers);

  try {
    // Geprüfte Ergebnisse überschreiben die alten; nicht geprüfte behalten ihren alten Stand (auch bei „neu laden“)
    localStorage.setItem(roleCacheKey(userKey), writeRoleCache(raw, checkedDecisions));
  } catch {
    // Speicher nicht verfügbar – nächstes Mal neu prüfen
  }

  const uncheckedIds = new Set(unchecked.map(e => e.id.toLowerCase()));
  return {
    environments: candidates.filter(env => {
      const id = env.id.toLowerCase();
      return !uncheckedIds.has(id) && decided[id] !== 'deny';
    }),
    candidates: candidates.length,
    checked: toCheck.length,
    unknown,
    unchecked,
    staleCount,
    discoveryFailed: !!discovery.error
  };
}
