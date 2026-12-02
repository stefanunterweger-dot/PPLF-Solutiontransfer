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
  // Fehlerfreie, leere Antwort = die Person ist in keiner Umgebung Dataverse-Benutzer → hat nirgends eine Rolle.
  // Auch dann nutzen: sonst würde die Prüfung (WhoAmI) die Person in Umgebungen anlegen, in denen sie nicht Benutzer ist.
  index.usable = !failed;
  return index;
}

/**
 * Vorentscheidung ohne weiteren Aufruf:
 * - nicht in Discovery → die Person ist dort kein Dataverse-Benutzer → keine Rolle → ausblenden
 * - Discovery meldet System Administrator → anzeigen
 * - sonst → Rechte in der Umgebung prüfen
 * Ohne nutzbare Discovery: Umgebungen aus der Maker-Sicht prüfen; solche, die nur über die Admin-Sicht kommen,
 * nicht anfassen (die Prüfung würde die Person dort ggf. als Benutzer anlegen) → 'skip' (nicht geprüft).
 */
export function preDecide(env: IEnvironment, index: IDiscoveryIndex): RoleDecision | 'check' | 'skip' {
  if (!index.usable) {
    return env.viaAdminOnly ? 'skip' : 'check';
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
 * Entscheidung aus der Rechteprüfung: System Administrator und System Customizer haben BEIDE Rechte
 * „Anpassungen exportieren“ und „Anpassungen importieren“ – nur dann wird die Umgebung angezeigt.
 * Unklare Ergebnisse (Fehler, Rechte unbekannt) → undefined (Umgebung bleibt sichtbar, wird aber nicht gemerkt –
 * lieber anzeigen als wegen eines kurzen Fehlers verstecken; die Rechte prüft das Webpart bei der Auswahl ohnehin).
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
  if (exp === true && imp === true) {
    return 'allow';
  }
  if (exp === false || imp === false) {
    return 'deny';
  }
  return undefined;
}

/**
 * Gemerkte Entscheidungen je Person: bis 24 Stunden ohne Aufruf, danach bis 7 Tage sofort verwendet und still im
 * Hintergrund neu geprüft. „Umgebungen neu laden“ prüft alles neu.
 */
export const ROLE_FRESH_MS = 24 * 60 * 60 * 1000;
export const ROLE_MAX_MS = 7 * 24 * 60 * 60 * 1000;

export interface ICachedRole {
  d: RoleDecision;
  /** älter als 24 Stunden → im Hintergrund neu prüfen */
  stale: boolean;
}

export function roleCacheKey(user: string): string {
  // v2: strengere Regel (Export UND Import), nur geprüfte Ergebnisse – Einträge aus 1.2.2 werden nicht mehr verwendet
  return `pplf-solutiontransfer-envroles-v2|${(user || '').toLowerCase()}`;
}

export function readRoleCache(raw: string | undefined, now: number = Date.now()): Record<string, ICachedRole> {
  const result: Record<string, ICachedRole> = {};
  if (!raw) {
    return result;
  }
  try {
    const parsed = JSON.parse(raw) as Record<string, { d?: unknown; t?: unknown }>;
    Object.keys(parsed || {}).forEach(id => {
      const e = parsed[id];
      if (e && (e.d === 'allow' || e.d === 'deny') && typeof e.t === 'number' && now - e.t >= 0 && now - e.t < ROLE_MAX_MS) {
        result[id] = { d: e.d, stale: now - e.t >= ROLE_FRESH_MS };
      }
    });
  } catch {
    // unlesbar → neu prüfen
  }
  return result;
}

/** Neue (frisch geprüfte) Entscheidungen zu gültigen alten dazuschreiben – geprüfte bekommen den aktuellen Zeitpunkt. */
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
    if (e && (e.d === 'allow' || e.d === 'deny') && typeof e.t === 'number' && now - e.t >= 0 && now - e.t < ROLE_MAX_MS) {
      next[id] = e;
    }
  });
  Object.keys(decisions).forEach(id => {
    next[id] = { d: decisions[id], t: now };
  });
  return JSON.stringify(next);
}
