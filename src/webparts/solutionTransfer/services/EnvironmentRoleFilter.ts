import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment } from '../models/types';
import { DataverseService } from './DataverseService';
import { PowerPlatformService } from './PowerPlatformService';
import { ACCESS_PRIVILEGES } from './PreflightService';
import { decideFromAccess, preDecide, readRoleCache, RoleDecision, roleCacheKey, writeRoleCache } from './environmentAccess';

/** Gleichzeitige Rechteprüfungen (je Umgebung 3 kleine Aufrufe, ergebnisgleich mit der späteren Prüfung bei der Auswahl) */
const PARALLEL = 4;
/** Ohne Global Discovery als Vorfilter höchstens so viele Umgebungen einzeln prüfen (sonst ungefiltert anzeigen) */
const MAX_CHECKS_WITHOUT_DISCOVERY = 80;

export interface IRoleFilterResult {
  environments: IEnvironment[];
  /** Umgebungen vor dem Filter (BAP-Sichten + selbst hinzugefügte) */
  candidates: number;
  /** davon in dieser Runde einzeln geprüft (Aufrufe) */
  checked: number;
  /** Rechte nicht eindeutig prüfbar – trotzdem angezeigt */
  unknown: number;
  /** Vorfilter nicht möglich und zu viele Umgebungen – ungefiltert angezeigt */
  skipped: boolean;
}

/**
 * Nur Umgebungen, in denen die Person System Administrator oder System Customizer ist.
 * Sparsam: gemerkte Entscheidungen (24 h) → Global Discovery als Vorfilter (ein Aufruf: kein Dataverse-Benutzer = ausblenden,
 * System Administrator = anzeigen) → nur der Rest wird einzeln geprüft (gleiche Prüfung wie später bei der Auswahl,
 * Ergebnis bleibt für die Sitzung gespeichert). Selbst hinzugefügte Umgebungen werden nicht ausgeblendet.
 */
export async function filterEnvironmentsByRole(
  factory: AadHttpClientFactory,
  pp: PowerPlatformService,
  userKey: string,
  candidates: IEnvironment[],
  opts: { force: boolean; isManual: (id: string) => boolean; onProgress?: (done: number, total: number) => void }
): Promise<IRoleFilterResult> {
  let raw: string | undefined;
  try {
    raw = localStorage.getItem(roleCacheKey(userKey)) || undefined;
  } catch {
    raw = undefined;
  }
  const cached = opts.force ? {} : readRoleCache(raw);
  const decided: Record<string, RoleDecision | undefined> = {};
  const toCheck: IEnvironment[] = [];
  const needsDiscovery = candidates.some(e => !opts.isManual(e.id) && !cached[e.id.toLowerCase()]);
  const index = needsDiscovery ? await pp.getDiscoveryIndex() : undefined;

  candidates.forEach(env => {
    const id = env.id.toLowerCase();
    if (opts.isManual(env.id)) {
      decided[id] = 'allow';
    } else if (cached[id]) {
      decided[id] = cached[id];
    } else {
      const pre = index ? preDecide(env, index) : 'check';
      if (pre === 'check') {
        toCheck.push(env);
      } else {
        decided[id] = pre;
      }
    }
  });

  if (index && !index.usable && toCheck.length > MAX_CHECKS_WITHOUT_DISCOVERY) {
    return { environments: candidates, candidates: candidates.length, checked: 0, unknown: toCheck.length, skipped: true };
  }

  let done = 0;
  let unknown = 0;
  if (opts.onProgress && toCheck.length > 0) {
    opts.onProgress(0, toCheck.length);
  }
  const queue = toCheck.slice();
  const worker = async (): Promise<void> => {
    let env = queue.shift();
    while (env) {
      const svc = DataverseService.get(factory, env.instanceUrl);
      if (opts.force) {
        svc.clearAccessCache();
      }
      const decision = await svc.checkAccess(ACCESS_PRIVILEGES).then(decideFromAccess, () => undefined);
      decided[env.id.toLowerCase()] = decision;
      if (!decision) {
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

  // Eindeutige Entscheidungen merken (nicht die selbst hinzugefügten, nicht die unklaren)
  const toStore: Record<string, RoleDecision> = {};
  candidates.forEach(env => {
    const id = env.id.toLowerCase();
    const d = decided[id];
    if (d && !opts.isManual(env.id)) {
      toStore[id] = d;
    }
  });
  try {
    localStorage.setItem(roleCacheKey(userKey), writeRoleCache(opts.force ? undefined : raw, toStore));
  } catch {
    // Speicher nicht verfügbar – nächstes Mal neu prüfen
  }

  return {
    environments: candidates.filter(env => decided[env.id.toLowerCase()] !== 'deny'),
    candidates: candidates.length,
    checked: toCheck.length,
    unknown,
    skipped: false
  };
}
