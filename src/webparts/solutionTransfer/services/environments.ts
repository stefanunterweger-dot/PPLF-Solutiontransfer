/**
 * Umgebungsliste: Zusammenführen der BAP-Sichten (Admin- und Benutzer-Sicht), Vorschläge aus der Dataverse Global Discovery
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
  /** Person ist in dieser Umgebung System Administrator */
  IsUserSysAdmin?: boolean;
}

export interface IEnvironmentList {
  environments: IEnvironment[];
  /** Einträge der BAP-Admin-Sicht / Benutzer-Sicht (roh, inkl. Umgebungen ohne Dataverse) */
  adminCount: number;
  userCount: number;
  /** Umgebungen der Liste, die NUR über die Admin-Sicht kommen (nicht in der Maker-Sicht wie make.powerapps.com) */
  adminOnlyCount: number;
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

/** Standardumgebung des Mandanten? (BAP-Kennzeichen, bzw. Typ „Default“ bei Umgebungen aus Discovery oder per URL) */
export function isDefaultEnvironment(env: IEnvironment | undefined): boolean {
  return !!env && (env.isDefault === true || env.sku === 'Default');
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

function hasDataverse(e: IBapEnvironment): boolean {
  return !!e && !!e.name && !!e.properties?.linkedEnvironmentMetadata?.instanceUrl;
}

/**
 * Umgebungsliste aus den beiden BAP-Sichten (ohne Doppelte, nur Umgebungen mit Dataverse):
 * Benutzer-Sicht = dieselben Umgebungen wie in make.powerapps.com, Admin-Sicht = Umgebungen, die die Person verwaltet.
 * Global Discovery gehört bewusst NICHT hierher: Sie liefert jede Umgebung, in der die Person als Dataverse-Benutzer
 * eingetragen ist – in Umgebungen ohne Sicherheitsgruppe sind das alle lizenzierten Benutzer, auch ohne Rolle.
 */
export function mergeEnvironments(admin: IBapEnvironment[], user: IBapEnvironment[]): IEnvironment[] {
  const byId = new Map<string, IEnvironment>();
  user.filter(hasDataverse).forEach(e => {
    if (!byId.has(e.name.toLowerCase())) {
      byId.set(e.name.toLowerCase(), mapBapEnvironment(e));
    }
  });
  admin.filter(hasDataverse).forEach(e => {
    if (!byId.has(e.name.toLowerCase())) {
      byId.set(e.name.toLowerCase(), { ...mapBapEnvironment(e), viaAdminOnly: true });
    }
  });
  return Array.from(byId.values()).sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));
}

/** Wie viele Umgebungen der Liste kommen nur über die Admin-Sicht (nicht über die Maker-Sicht)? */
export function countAdminOnly(admin: IBapEnvironment[], user: IBapEnvironment[]): number {
  const userIds = new Set(user.filter(hasDataverse).map(e => e.name.toLowerCase()));
  const seen = new Set<string>();
  admin.filter(hasDataverse).forEach(e => {
    const id = e.name.toLowerCase();
    if (!userIds.has(id)) {
      seen.add(id);
    }
  });
  return seen.size;
}

/**
 * Global Discovery → zusätzliche Kandidaten, die in keiner BAP-Sicht stehen (z. B. reine System Customizer ohne
 * Maker-Rolle): nur aktive Instanzen mit sicherer https-Adresse, ohne bereits bekannte Umgebungen.
 */
export function discoveryOnly(discovery: IDiscoveryInstance[], known: IEnvironment[]): IEnvironment[] {
  const ids = new Set(known.map(e => e.id.toLowerCase()));
  const urls = new Set(known.map(e => e.instanceUrl.toLowerCase().replace(/\/+$/, '')));
  const byId = new Map<string, IEnvironment>();
  discovery.forEach(d => {
    const url = (d.Url || '').replace(/\/+$/, '');
    const id = (d.EnvironmentId || '').toLowerCase();
    if (!id || !/^https:\/\/[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(url) || (d.State !== undefined && d.State !== 0) ||
      ids.has(id) || urls.has(url.toLowerCase()) || byId.has(id)) {
      return;
    }
    byId.set(id, {
      id: d.EnvironmentId as string,
      displayName: d.FriendlyName || d.UniqueName || url,
      sku: skuFromOrganizationType(d.OrganizationType),
      region: d.Region || '',
      instanceUrl: url,
      isDefault: false,
      isManaged: false,
      viaDiscovery: true
    });
  });
  return Array.from(byId.values()).sort((a, b) => a.displayName.localeCompare(b.displayName, 'de'));
}

/** Zwischenspeicher je Benutzer: bis FRESH_MS ohne Aufruf, bis MAX_MS sofort anzeigen und im Hintergrund erneuern. */
export const ENV_CACHE_FRESH_MS = 4 * 60 * 60 * 1000;
export const ENV_CACHE_MAX_MS = 24 * 60 * 60 * 1000;

export function envCacheKey(user: string): string {
  // v5: mit Herkunft (viaAdminOnly) – ältere Einträge (v3 mit Discovery, v4 ohne Herkunft) werden nicht mehr verwendet
  return `pplf-solutiontransfer-environments-v5|${(user || '').toLowerCase()}`;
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
      data: { environments, adminCount: parsed.adminCount || 0, userCount: parsed.userCount || 0, adminOnlyCount: parsed.adminOnlyCount || 0 },
      stale: age > ENV_CACHE_FRESH_MS
    };
  } catch {
    return undefined;
  }
}
