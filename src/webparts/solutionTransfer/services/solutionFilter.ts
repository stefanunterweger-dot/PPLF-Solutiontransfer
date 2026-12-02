/**
 * Ausgeblendete Solutions (Webpart-Einstellung „Ausgeblendete Solutions“).
 * Standard: die Solutions, die Microsoft beim Erstellen einer App aus einer Microsoft-Lists-Vorlage automatisch anlegt
 * (eindeutiger Name mit zufälligem Kürzel, z. B. Work_progress_tracker_rg83l, Content_scheduler_747ic).
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

export const DEFAULT_HIDDEN_SOLUTIONS: string[] = ['Work_progress_tracker_*', 'Content_scheduler_*'];

/** Höchstens so viele Muster (Schutz vor überlangen Abfragen) */
const MAX_PATTERNS = 30;
/** Höchstens so viele Muster als Server-Filter (Länge der Adresse) – der Rest wird im Browser gefiltert */
const MAX_SERVER_PREFIXES = 20;

/**
 * Einstellung lesen: nicht gesetzt → Standard; sonst ein Muster je Zeile (auch Komma/Strichpunkt).
 * Erlaubt sind nur Zeichen eindeutiger Solution-Namen (Buchstaben, Ziffern, _) und * als Platzhalter –
 * so kann ein Muster nie die Abfrage verändern.
 */
export function parseHiddenPatterns(value: unknown): string[] {
  if (value === undefined || value === null) {
    return DEFAULT_HIDDEN_SOLUTIONS.slice();
  }
  if (typeof value !== 'string') {
    return [];
  }
  const seen: Record<string, boolean> = {};
  const result: string[] = [];
  value.split(/[\r\n,;]+/).forEach(raw => {
    const p = raw.trim();
    if (!p || !/^[A-Za-z0-9_*]+$/.test(p) || /^\*+$/.test(p) || seen[p.toLowerCase()] || result.length >= MAX_PATTERNS) {
      return;
    }
    seen[p.toLowerCase()] = true;
    result.push(p);
  });
  return result;
}

/** Muster der Form „Name*“ (nur am Ende ein Platzhalter) lassen sich schon beim Abruf ausschließen. */
export function serverPrefixes(patterns: string[]): string[] {
  return patterns.filter(p => /^[A-Za-z0-9_]+\*$/.test(p)).map(p => p.slice(0, -1)).slice(0, MAX_SERVER_PREFIXES);
}

/** OData-Zusatz für den Abruf: „and not startswith(uniquename,'…')“ je Präfix (Zeichen sind geprüft, kein Maskieren nötig). */
export function odataExclusion(prefixes: string[]): string {
  return prefixes.map(p => ` and not startswith(uniquename,'${p}')`).join('');
}

/** Trifft ein Muster auf den eindeutigen Namen zu? (* = beliebige Zeichen, Groß-/Kleinschreibung egal) */
export function isHiddenSolution(uniqueName: string, patterns: string[]): boolean {
  const name = (uniqueName || '').toLowerCase();
  return patterns.some(p => {
    const re = new RegExp(`^${p.toLowerCase().split('*').join('.*')}$`);
    return re.test(name);
  });
}
