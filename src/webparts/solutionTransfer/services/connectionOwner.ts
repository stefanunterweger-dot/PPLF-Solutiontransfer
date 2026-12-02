/**
 * Mit welchem Konto läuft eine Verbindung? (Anzeige „läuft als …“, Vergleich Quelle ↔ Ziel, Hinweis bei persönlichen
 * Verbindungen in Produktion). Maßgeblich ist das Konto, mit dem in der Verbindung angemeldet wurde (API-Feld
 * properties.accountName) – nicht, wer sie angelegt hat: Wer eine Verbindung anlegt, kann sich dabei mit einem anderen
 * Konto (z. B. Service-Konto) anmelden. Meldet die API kein Konto, gilt es als unbekannt – der Ersteller wird dann nur
 * als Ersteller genannt, nie stillschweigend als ausführendes Konto verwendet.
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IConnection, IConnectionOwner, IConnectionReference } from '../models/types';

export interface ICurrentUser {
  displayName: string;
  /** Anmeldename (UPN), z. B. stefan@contoso.com */
  login: string;
}

const same = (a: string | undefined, b: string | undefined): boolean => !!a && !!b && a.toLowerCase() === b.toLowerCase();

/** Sieht wie ein Anmeldename / eine Mail-Adresse aus (ohne Leerzeichen, genau ein @, Domain mit Punkt) */
const LOGIN_LIKE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/**
 * Angemeldetes Konto aus den Rohdaten einer Verbindung (api.powerapps.com): properties.accountName, ersatzweise
 * authenticatedUser.name; fehlen beide, der Name der Verbindung, wenn er wie eine Mail-Adresse aussieht (beim Anlegen
 * wird er standardmäßig so gesetzt, kann aber umbenannt sein) – dann nur „vermutlich“.
 */
export function accountFromConnection(props: { accountName?: string; authenticatedUser?: { name?: string }; displayName?: string }):
  { name: string; guessed: boolean } {
  const direct = ((props && (props.accountName || (props.authenticatedUser && props.authenticatedUser.name))) || '').trim();
  if (direct) {
    return { name: direct, guessed: false };
  }
  const display = ((props && props.displayName) || '').trim();
  return LOGIN_LIKE.test(display) ? { name: display, guessed: true } : { name: '', guessed: false };
}

/** Anmeldename des Kontos, mit dem die Verbindung läuft. Leer = unbekannt */
export function runAccount(c: IConnection): string {
  return (c.accountName || '').trim();
}

/** Läuft die Verbindung mit dem Konto der angemeldeten Person? (nur, wenn das angemeldete Konto bekannt ist) */
export function isOwnConnection(c: IConnection | undefined, user: ICurrentUser | undefined): boolean {
  return !!c && !!user && same(runAccount(c), user.login);
}

/** Kurze Beschreibung des Kontos, mit dem die Verbindung läuft („dein Konto“, „svc@contoso.com (von dir angelegt)“ …). */
export function ownerLabel(c: IConnection, user: ICurrentUser | undefined): string {
  const byYou = !!user && same(c.createdByUpn, user.login);
  const account = runAccount(c);
  if (!account) {
    return byYou ? 'Konto unbekannt (von dir angelegt)' : `Konto unbekannt (angelegt von ${c.createdBy || c.createdByUpn || 'unbekannt'})`;
  }
  const guess = c.accountGuessed ? ' (vermutlich)' : '';
  if (isOwnConnection(c, user)) {
    return `dein Konto${guess}`;
  }
  return `${account}${guess}${byYou ? ' (von dir angelegt)' : ''}`;
}

/** Konto hinter einer Verbindung (für den Vergleich Quelle ↔ Ziel). */
export function ownerOf(c: IConnection): IConnectionOwner {
  const account = runAccount(c);
  return account ? { name: account, upn: account, guessed: c.accountGuessed || undefined } : { name: '', upn: '', unknown: true };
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
  const upn = runAccount(c);
  if (owner.hidden || owner.unknown || !owner.upn || !upn) {
    return undefined;
  }
  return same(owner.upn, upn);
}

/** Konto der Quell-Verbindung in Worten („dein Konto“, „max@contoso.com“, „ein anderes Konto …“). */
export function sourceOwnerLabel(owner: IConnectionOwner, user: ICurrentUser | undefined): string {
  if (owner.hidden) {
    return 'ein anderes Konto (Verbindung nicht mit dir geteilt)';
  }
  if (owner.unknown) {
    return 'Konto unbekannt (wird nicht gemeldet)';
  }
  const guess = owner.guessed ? ' (vermutlich)' : '';
  if (user && same(owner.upn, user.login)) {
    return `dein Konto${guess}`;
  }
  return `${owner.upn || owner.name || 'unbekanntes Konto'}${guess}`;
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
  // '' = bewusst „nicht zuordnen“: dann höchstens eine NEU angelegte Verbindung übernehmen, keine vorhandene
  const pick = freshSame[0] || fresh[0] || (currentId === undefined ? preferredConnection(usable, owner) : undefined);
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
