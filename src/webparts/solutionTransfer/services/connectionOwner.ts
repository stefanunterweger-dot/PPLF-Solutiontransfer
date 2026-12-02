/**
 * Wem gehört eine Verbindung? (Anzeige „läuft als …“ und Hinweis bei persönlichen Verbindungen in Produktion)
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */
import { IConnection } from '../models/types';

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
