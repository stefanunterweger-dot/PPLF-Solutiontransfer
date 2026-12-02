/** Merker „kein Zugriff“ je Umgebung im Browser-Speicher (je Person, 24 Stunden je Eintrag). */

/** Merker „kein Zugriff“: je Benutzer im Browser, 24 Stunden gültig („Umgebungen neu laden“ setzt ihn zurück). */
const NO_ACCESS_TTL_MS = 24 * 60 * 60 * 1000;

function noAccessKey(user: string): string {
  return `pplf-solutiontransfer-noaccess-v2|${(user || '').toLowerCase()}`;
}

/** Gespeicherte Merker lesen: je Umgebung mit eigenem Zeitpunkt; abgelaufene fallen weg. */
function readNoAccessTimes(user: string): Record<string, number> {
  const result: Record<string, number> = {};
  try {
    const raw = localStorage.getItem(noAccessKey(user));
    const parsed = raw ? JSON.parse(raw) as { ids?: unknown } : undefined;
    const ids = parsed && parsed.ids && typeof parsed.ids === 'object' && !Array.isArray(parsed.ids) ? parsed.ids as Record<string, unknown> : {};
    const now = Date.now();
    Object.keys(ids).forEach(id => {
      const t = ids[id];
      if (typeof t === 'number' && now - t >= 0 && now - t < NO_ACCESS_TTL_MS) {
        result[id] = t;
      }
    });
  } catch {
    // Speicher nicht verfügbar
  }
  return result;
}

export function readNoAccess(user: string): Set<string> {
  return new Set<string>(Object.keys(readNoAccessTimes(user)));
}

/** Merker schreiben: neue Umgebungen bekommen den aktuellen Zeitpunkt, bestehende behalten ihren (keine Verlängerung). */
export function writeNoAccess(user: string, ids: Set<string>): void {
  try {
    const known = readNoAccessTimes(user);
    const next: Record<string, number> = {};
    let count = 0;
    ids.forEach(id => { next[id] = known[id] || Date.now(); count++; });
    if (count === 0) {
      localStorage.removeItem(noAccessKey(user));
    } else {
      localStorage.setItem(noAccessKey(user), JSON.stringify({ ids: next }));
    }
  } catch {
    // Speicher nicht verfügbar – nur für diese Ansicht merken
  }
}
