/**
 * Wem gehört eine Verbindung? (Anzeige „läuft als …“ und Hinweis bei persönlichen Verbindungen in Produktion)
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IConnection, IConnectionOwner, IConnectionReference } from '../models/types';

export interface ICurrentUser {
  displayName: string;
  /** Anmeldename (UPN), z. B. stefan@contoso.com */
  login: string;
}

/** Gehört die Verbindung der angemeldeten Person? (Vergleich über Anmeldename, sonst Anzeigename) */
export function isOwnConnection(c: IConnection | undefined, user: ICurrentUser | undefined): boolean {
  if (!c || !user) {
    return false;
  }
  const upn = (c.createdByUpn || '').toLowerCase();
  if (upn && user.login) {
    return upn === user.login.toLowerCase();
  }
  return !!c.createdBy && !!user.displayName && c.createdBy.toLowerCase() === user.displayName.toLowerCase();
}

/** Kurze Beschreibung des Kontos hinter der Verbindung. */
export function ownerLabel(c: IConnection, user: ICurrentUser | undefined): string {
  if (isOwnConnection(c, user)) {
    return 'deine Verbindung';
  }
  return c.createdBy || c.createdByUpn || 'unbekanntes Konto';
}

/** Konto hinter einer Verbindung (für den Vergleich Quelle ↔ Ziel). */
export function ownerOf(c: IConnection): IConnectionOwner {
  return { name: c.createdBy || c.createdByUpn || '', upn: c.createdByUpn || '' };
}

/**
 * Ergänzt die Verbindungsreferenzen um das Konto ihrer Verbindung in der Quelle. Nicht in der Liste =
 * gehört einer anderen Person und ist nicht mit der angemeldeten Person geteilt („nicht sichtbar“).
 */
export function attachSourceOwners(refs: IConnectionReference[], sourceConnections: IConnection[]): IConnectionReference[] {
  const byId: Record<string, IConnection> = {};
  sourceConnections.forEach(c => { byId[c.id.toLowerCase()] = c; });
  return refs.map(r => {
    if (!r.sourceConnectionId) {
      return r;
    }
    const c = byId[r.sourceConnectionId.toLowerCase()];
    return { ...r, sourceOwner: c ? ownerOf(c) : { name: '', upn: '', hidden: true } };
  });
}

/** Gleiches Konto? undefined = nicht feststellbar */
export function sameAccount(owner: IConnectionOwner, c: IConnection): boolean | undefined {
  if (owner.hidden) {
    return undefined;
  }
  const upn = (c.createdByUpn || '').toLowerCase();
  if (owner.upn && upn) {
    return owner.upn.toLowerCase() === upn;
  }
  if (owner.name && c.createdBy) {
    return owner.name.toLowerCase() === c.createdBy.toLowerCase();
  }
  return undefined;
}

/** Konto der Quell-Verbindung in Worten („deine Verbindung“, „max@contoso.com“, „ein anderes Konto …“). */
export function sourceOwnerLabel(owner: IConnectionOwner, user: ICurrentUser | undefined): string {
  if (owner.hidden) {
    return 'ein anderes Konto (Verbindung nicht mit dir geteilt)';
  }
  if (user && owner.upn && user.login && owner.upn.toLowerCase() === user.login.toLowerCase()) {
    return 'deine Verbindung';
  }
  return owner.upn || owner.name || 'unbekanntes Konto';
}

/**
 * Vorbelegung: genau eine verwendbare Verbindung mit demselben Konto wie in der Quelle, sonst die einzige
 * verwendbare Verbindung, sonst keine (dann wählt die Person selbst).
 */
export function preferredConnection(usable: IConnection[], owner: IConnectionOwner | undefined): IConnection | undefined {
  const same = owner ? usable.filter(c => sameAccount(owner, c) === true) : [];
  if (same.length === 1) {
    return same[0];
  }
  return usable.length === 1 ? usable[0] : undefined;
}

/**
 * Nach „Verbindungen neu laden“: offene Referenz → neue Verbindung (bevorzugt mit dem Konto der Quelle);
 * zugeordnete Referenz mit anderem Konto als in der Quelle → auf eine neu angelegte Verbindung mit dem Konto der Quelle wechseln.
 */
export function refreshedConnection(
  currentId: string | undefined, usable: IConnection[], owner: IConnectionOwner | undefined, previousIds: Record<string, boolean>
): string | undefined {
  if (currentId) {
    // Nur auf eine NEU hinzugekommene Verbindung mit dem Konto der Quelle wechseln (z. B. gerade angelegt) –
    // eine bewusst getroffene Auswahl bleibt sonst stehen
    const current = usable.filter(c => c.id === currentId)[0];
    if (owner && current && sameAccount(owner, current) === false) {
      const same = usable.filter(c => !previousIds[c.id] && sameAccount(owner, c) === true);
      return same.length === 1 ? same[0].id : currentId;
    }
    return currentId;
  }
  const fresh = usable.filter(c => !previousIds[c.id]);
  const freshSame = owner ? fresh.filter(c => sameAccount(owner, c) === true) : [];
  const pick = freshSame[0] || fresh[0] || preferredConnection(usable, owner);
  return pick ? pick.id : undefined;
}

export interface IOwnerMismatch {
  ref: IConnectionReference;
  /** Konto in der Quelle (in Worten) */
  source: string;
  /** Konto der gewählten Verbindung im Ziel (in Worten) */
  target: string;
}

/**
 * Verbindungsreferenzen, deren Verbindung im Ziel mit einem anderen Konto läuft als in der Quelle
 * (z. B. Quelle: Service-Konto, Ziel: eigene Verbindung). Ist die Quell-Verbindung nicht sichtbar, zählt nur
 * der sichere Fall „im Ziel die eigene Verbindung“ – eine nicht sichtbare Verbindung kann nicht die eigene sein.
 */
export function ownerMismatches(
  refs: IConnectionReference[], connections: IConnection[], selection: Record<string, string>, user: ICurrentUser | undefined
): IOwnerMismatch[] {
  const result: IOwnerMismatch[] = [];
  refs.forEach(r => {
    const id = selection[r.logicalName.toLowerCase()] || r.targetConnectionId;
    const c = id ? connections.filter(x => x.id === id)[0] : undefined;
    if (!r.sourceOwner || !c) {
      return;
    }
    const differs = r.sourceOwner.hidden ? isOwnConnection(c, user) : sameAccount(r.sourceOwner, c) === false;
    if (differs) {
      result.push({ ref: r, source: sourceOwnerLabel(r.sourceOwner, user), target: ownerLabel(c, user) });
    }
  });
  return result;
}
