/**
 * Welche Umgebungen darf die Person im Webpart sehen?
 * Regel: nur Umgebungen, in denen sie System Administrator oder System Customizer ist (direkt, über Teams oder
 * Entra-Gruppen-Teams) – geprüft über die Rechte, die diese Rollen ausmachen (Anpassungen exportieren/importieren).
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IAccessCheck, IEnvironment } from '../models/types';
import { IDiscoveryInstance } from './environments';

export type RoleDecision = 'allow' | 'deny';

/** Index der Global-Discovery-Antwort: in welchen Umgebungen ist die Person Dataverse-Benutzer (und ggf. System Administrator)? */
export interface IDiscoveryIndex {
  /** false = Discovery nicht verfügbar → kein Vorfilter, jede Umgebung wird geprüft */
  usable: boolean;
  byId: Record<string, IDiscoveryInstance>;
  byUrl: Record<string, IDiscoveryInstance>;
}

function urlKey(url: string): string {
  return (url || '').toLowerCase().replace(/\/+$/, '');
}

export function buildDiscoveryIndex(list: IDiscoveryInstance[] | undefined, failed: boolean): IDiscoveryIndex {
  const index: IDiscoveryIndex = { usable: false, byId: {}, byUrl: {} };
  (list || []).forEach(d => {
    if (d.EnvironmentId) {
      index.byId[d.EnvironmentId.toLowerCase()] = d;
    }
    if (d.Url) {
      index.byUrl[urlKey(d.Url)] = d;
    }
  });
  // Nur verwenden, wenn der Aufruf geklappt hat und etwas geliefert hat (eine leere Antwort wäre als Vorfilter gefährlich)
  index.usable = !failed && (list || []).length > 0;
  return index;
}

/**
 * Vorentscheidung ohne weiteren Aufruf:
 * - nicht in Discovery → die Person ist dort kein Dataverse-Benutzer → keine Rolle → ausblenden
 * - Discovery meldet System Administrator → anzeigen
 * - sonst → Rechte in der Umgebung prüfen
 */
export function preDecide(env: IEnvironment, index: IDiscoveryIndex): RoleDecision | 'check' {
  if (!index.usable) {
    return 'check';
  }
  const d = index.byId[env.id.toLowerCase()] || index.byUrl[urlKey(env.instanceUrl)];
  if (!d) {
    return 'deny';
  }
  if (d.State !== undefined && d.State !== 0) {
    return 'deny'; // deaktivierte Instanz
  }
  return d.IsUserSysAdmin === true ? 'allow' : 'check';
}

/**
 * Entscheidung aus der Rechteprüfung: System Administrator und System Customizer haben beide
 * „Anpassungen exportieren“ und „Anpassungen importieren“. Unklare Ergebnisse (Fehler, Rechte unbekannt) → undefined
 * (Umgebung bleibt sichtbar, wird aber nicht gemerkt – lieber anzeigen als wegen eines kurzen Fehlers verstecken).
 */
export function decideFromAccess(check: IAccessCheck | undefined): RoleDecision | undefined {
  if (!check) {
    return undefined;
  }
  if (check.status === 'noAccess') {
    return 'deny';
  }
  if (check.status !== 'ok') {
    return undefined;
  }
  const exp = check.privileges.prvExportCustomization;
  const imp = check.privileges.prvImportCustomization;
  if (exp === true || imp === true) {
    return 'allow';
  }
  if (exp === false && imp === false) {
    return 'deny';
  }
  return undefined;
}

/** Gemerkte Entscheidungen je Person (24 Stunden; „Umgebungen neu laden“ prüft neu). */
export const ROLE_CACHE_MS = 24 * 60 * 60 * 1000;

export function roleCacheKey(user: string): string {
  return `pplf-solutiontransfer-envroles-v1|${(user || '').toLowerCase()}`;
}

export function readRoleCache(raw: string | undefined, now: number = Date.now()): Record<string, RoleDecision> {
  const result: Record<string, RoleDecision> = {};
  if (!raw) {
    return result;
  }
  try {
    const parsed = JSON.parse(raw) as Record<string, { d?: unknown; t?: unknown }>;
    Object.keys(parsed || {}).forEach(id => {
      const e = parsed[id];
      if (e && (e.d === 'allow' || e.d === 'deny') && typeof e.t === 'number' && now - e.t >= 0 && now - e.t < ROLE_CACHE_MS) {
        result[id] = e.d;
      }
    });
  } catch {
    // unlesbar → neu prüfen
  }
  return result;
}

/** Neue Entscheidungen zu gültigen alten dazuschreiben (alte behalten ihren Zeitpunkt). */
export function writeRoleCache(raw: string | undefined, decisions: Record<string, RoleDecision>, now: number = Date.now()): string {
  let old: Record<string, { d: RoleDecision; t: number }> = {};
  try {
    old = raw ? JSON.parse(raw) as Record<string, { d: RoleDecision; t: number }> : {};
  } catch {
    old = {};
  }
  const next: Record<string, { d: RoleDecision; t: number }> = {};
  Object.keys(old || {}).forEach(id => {
    const e = old[id];
    if (e && (e.d === 'allow' || e.d === 'deny') && typeof e.t === 'number' && now - e.t >= 0 && now - e.t < ROLE_CACHE_MS) {
      next[id] = e;
    }
  });
  Object.keys(decisions).forEach(id => {
    const prev = next[id];
    next[id] = prev && prev.d === decisions[id] ? prev : { d: decisions[id], t: now };
  });
  return JSON.stringify(next);
}
