/**
 * Mit welchem Konto läuft eine Verbindung? (Anzeige „läuft als …“, Vergleich Quelle ↔ Ziel, Hinweis bei persönlichen
 * Verbindungen in Produktion). Maßgeblich ist das Konto, mit dem in der Verbindung angemeldet wurde – nicht, wer sie
 * angelegt hat: Wer eine Verbindung anlegt, kann sich dabei mit einem anderen Konto (z. B. Service-Konto) anmelden.
 * Liefert die API das angemeldete Konto nicht, gilt ersatzweise der Ersteller.
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IConnection, IConnectionOwner, IConnectionReference } from '../models/types';

export interface ICurrentUser {
  displayName: string;
  /** Anmeldename (UPN), z. B. stefan@contoso.com */
  login: string;
}

const same = (a: string | undefined, b: string | undefined): boolean => !!a && !!b && a.toLowerCase() === b.toLowerCase();

/** Anmeldename des Kontos, mit dem die Verbindung läuft: angemeldetes Konto, sonst Ersteller. Leer = unbekannt */
export function runAccount(c: IConnection): string {
  return (c.accountName || c.createdByUpn || '').trim();
}

/** Läuft die Verbindung mit dem Konto der angemeldeten Person? (Anmeldename, sonst Anzeigename des Erstellers) */
export function isOwnConnection(c: IConnection | undefined, user: ICurrentUser | undefined): boolean {
  if (!c || !user) {
    return false;
  }
  const account = runAccount(c);
  if (account && user.login) {
    return same(account, user.login);
  }
  return !c.accountName && same(c.createdBy, user.displayName);
}

/** Kurze Beschreibung des Kontos, mit dem die Verbindung läuft („dein Konto“, „svc@contoso.com (von dir angelegt)“ …). */
export function ownerLabel(c: IConnection, user: ICurrentUser | undefined): string {
  if (isOwnConnection(c, user)) {
    return 'dein Konto';
  }
  if (c.accountName) {
    return user && same(c.createdByUpn, user.login) ? `${c.accountName} (von dir angelegt)` : c.accountName;
  }
  return c.createdBy || c.createdByUpn || 'unbekanntes Konto';
}

/** Konto hinter einer Verbindung (für den Vergleich Quelle ↔ Ziel). */
export function ownerOf(c: IConnection): IConnectionOwner {
  return { name: c.accountName || c.createdBy || c.createdByUpn || '', upn: runAccount(c) };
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
  const upn = runAccount(c);
  if (owner.upn && upn) {
    return same(owner.upn, upn);
  }
  if (owner.name && c.createdBy && !c.accountName) {
    return same(owner.name, c.createdBy);
  }
  return undefined;
}

/** Konto der Quell-Verbindung in Worten („dein Konto“, „max@contoso.com“, „ein anderes Konto …“). */
export function sourceOwnerLabel(owner: IConnectionOwner, user: ICurrentUser | undefined): string {
  if (owner.hidden) {
    return 'ein anderes Konto (Verbindung nicht mit dir geteilt)';
  }
  if (user && same(owner.upn, user.login)) {
    return 'dein Konto';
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
