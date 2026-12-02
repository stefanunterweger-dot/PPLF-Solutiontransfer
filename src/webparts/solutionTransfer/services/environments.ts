/**
 * Umgebungsliste: Zusammenführen der Live-Quellen (BAP Admin-Sicht, BAP Benutzer-Sicht, Dataverse Global Discovery)
 * und Zwischenspeicher je Benutzer. Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IEnvironment } from '../models/types';

export interface IBapEnvironment {
  name: string;
  location: string;
  properties: {
    displayName: string;
    environmentSku?: string;
    isDefault?: boolean;
    governanceConfiguration?: { protectionLevel?: string };
    linkedEnvironmentMetadata?: { instanceUrl?: string };
    states?: { management?: { id?: string } };
  };
}

/** Eintrag der Dataverse Global Discovery API (Umgebungen, in denen die Person Dataverse-Benutzer ist). */
export interface IDiscoveryInstance {
  EnvironmentId?: string;
  FriendlyName?: string;
  UniqueName?: string;
  Url?: string;
  Region?: string;
  State?: number;
  OrganizationType?: number | string;
}

export interface IEnvironmentList {
  environments: IEnvironment[];
  adminCount: number;
  userCount: number;
  discoveryCount: number;
}

/** Ergebnis eines Aufrufs: ok mit Werten oder Fehler (für das Zusammenführen ohne Abbruch). */
export type ViewResult<T> = { ok: true; v: T[] } | { ok: false; e: unknown };

/**
 * Art der Umgebung aus dem Dataverse-Organisationstyp. Unbekannte Werte → "Unbekannt"
 * (wird im Webpart wie Produktion behandelt – sicherer Standard).
 */
export function skuFromOrganizationType(value: unknown): string {
  const byNumber: Record<number, string> = { 0: 'Production', 5: 'Sandbox', 12: 'Default', 13: 'Developer', 14: 'Trial', 15: 'Teams' };
  const byName: Record<string, string> = {
    customer: 'Production', customertest: 'Sandbox', default: 'Default', developer: 'Developer', trial: 'Trial', teams: 'Teams'
  };
  if (typeof value === 'number') {
    return byNumber[value] || 'Unbekannt';
  }
  if (typeof value === 'string') {
    const n = Number(value);
    if (value.trim() !== '' && !isNaN(n)) {
      return byNumber[n] || 'Unbekannt';
    }
    return byName[value.toLowerCase()] || 'Unbekannt';
  }
  return 'Unbekannt';
}

export function mapBapEnvironment(e: IBapEnvironment): IEnvironment {
  return {
    id: e.name,
    displayName: e.properties.displayName || e.name,
    sku: e.properties.environmentSku || (e.properties.isDefault ? 'Default' : 'Unbekannt'),
    region: e.location,
    instanceUrl: (e.properties.linkedEnvironmentMetadata?.instanceUrl || '').replace(/\/+$/, ''),
    isDefault: !!e.properties.isDefault,
    isManaged: e.properties.governanceConfiguration?.protectionLevel === 'Standard'
  };
}

function isAuthError(e: unknown): boolean {
  const status = (e as { status?: number } | undefined)?.status;
  return status === 401 || status === 403;
}

/**
 * Admin- und Benutzer-Sicht prüfen: 401/403 = Sicht nicht verfügbar (leer). Andere Fehler (429, 5xx, Netzwerk)
 * werden gemeldet – sonst fehlten Umgebungen ohne Hinweis, und die unvollständige Liste landete im Zwischenspeicher.
 */
export function checkViews(admin: ViewResult<IBapEnvironment>, user: ViewResult<IBapEnvironment>): { admin: IBapEnvironment[]; user: IBapEnvironment[] } {
  if (!admin.ok && !user.ok) {
    throw isAuthError(admin.e) ? user.e : admin.e;
  }
  if (!admin.ok && !isAuthError(admin.e)) {
    throw admin.e;
  }
  if (!user.ok && !isAuthError(user.e)) {
    throw user.e;
  }
  return { admin: admin.ok ? admin.v : [], user: user.ok ? user.v : [] };
}

/**
 * Alle Quellen zusammenführen (ohne Doppelte, nur Umgebungen mit Dataverse).
 * Global Discovery ergänzt Umgebungen, in denen die Person z. B. nur System Customizer ist
 * (in keiner BAP-Sicht enthalten).
 */
export function mergeEnvironments(admin: IBapEnvironment[], user: IBapEnvironment[], discovery: IDiscoveryInstance[]): IEnvironment[] {
  const byId = new Map<string, IEnvironment>();
  const byUrl = new Set<string>();
  [...admin, ...user]
    .filter(e => !!e && !!e.name && !!e.properties?.linkedEnvironmentMetadata?.instanceUrl)
    .forEach(e => {
      if (!byId.has(e.name.toLowerCase())) {
        const env = mapBapEnvironment(e);
        byId.set(e.name.toLowerCase(), env);
        byUrl.add(env.instanceUrl.toLowerCase());
      }
    });
  discovery.forEach(d => {
    const url = (d.Url || '').replace(/\/+$/, '');
    const id = (d.EnvironmentId || '').toLowerCase();
    // Nur aktive Instanzen mit sicherer https-Adresse; vorhandene Einträge (BAP) haben Vorrang
    if (!id || !/^https:\/\/[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(url) || (d.State !== undefined && d.State !== 0) ||
      byId.has(id) || byUrl.has(url.toLowerCase())) {
      return;
    }
    byId.set(id, {
      id: d.EnvironmentId as string,
      displayName: d.FriendlyName || d.UniqueName || url,
      sku: skuFromOrganizationType(d.OrganizationType),
      region: d.Region || '',
      instanceUrl: url,
      isDefault: false,
      isManaged: false
    });
    byUrl.add(url.toLowerCase());
  });
  return Array.from(byId.values()).sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));
}

/** Zwischenspeicher je Benutzer: bis FRESH_MS ohne Aufruf, bis MAX_MS sofort anzeigen und im Hintergrund erneuern. */
export const ENV_CACHE_FRESH_MS = 4 * 60 * 60 * 1000;
export const ENV_CACHE_MAX_MS = 24 * 60 * 60 * 1000;

export function envCacheKey(user: string): string {
  return `pplf-solutiontransfer-environments-v3|${(user || '').toLowerCase()}`;
}

export function readEnvCache(raw: string | undefined, now: number = Date.now()): { data: IEnvironmentList; stale: boolean } | undefined {
  if (!raw) {
    return undefined;
  }
  try {
    const parsed = JSON.parse(raw) as { time?: number } & Partial<IEnvironmentList>;
    if (typeof parsed.time !== 'number' || !Array.isArray(parsed.environments)) {
      return undefined;
    }
    const age = now - parsed.time;
    if (age < 0 || age > ENV_CACHE_MAX_MS) {
      return undefined;
    }
    const environments = parsed.environments.filter(e => !!e && typeof e.id === 'string' && typeof e.instanceUrl === 'string' &&
      /^https:\/\//i.test(e.instanceUrl));
    return {
      data: { environments, adminCount: parsed.adminCount || 0, userCount: parsed.userCount || 0, discoveryCount: parsed.discoveryCount || 0 },
      stale: age > ENV_CACHE_FRESH_MS
    };
  } catch {
    return undefined;
  }
}
