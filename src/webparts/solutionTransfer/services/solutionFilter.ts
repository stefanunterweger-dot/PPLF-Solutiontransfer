/**
 * Ausgeblendete Solutions (Webpart-Einstellung „Ausgeblendete Solutions“).
 * Standard: die Solutions, die Microsoft für Microsoft-Lists-Vorlagen mit vorgefertigten Flows automatisch anlegt
 * (Work progress tracker, Content scheduler, Recruitment tracker – eindeutiger Name mit zufälligem Kürzel,
 * z. B. Work_progress_tracker_rg83l, Content_scheduler_747ic).
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

export const DEFAULT_HIDDEN_SOLUTIONS: string[] = ['Work_progress_tracker_*', 'Content_scheduler_*', 'Recruitment_tracker_*'];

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
  return patterns.some(p => wildcardMatch(name, p.toLowerCase()));
}

/** Einfacher Platzhalter-Vergleich ohne reguläre Ausdrücke: Teile zwischen * müssen in dieser Reihenfolge vorkommen. */
function wildcardMatch(name: string, pattern: string): boolean {
  const parts = pattern.split('*');
  if (parts.length === 1) {
    return name === pattern;
  }
  const first = parts[0];
  const last = parts[parts.length - 1];
  if (name.length < first.length + last.length || name.slice(0, first.length) !== first || name.slice(name.length - last.length) !== last) {
    return false;
  }
  let pos = first.length;
  const end = name.length - last.length;
  for (let i = 1; i < parts.length - 1; i++) {
    const at = parts[i] ? name.indexOf(parts[i], pos) : pos;
    if (at < 0 || at + parts[i].length > end) {
      return false;
    }
    pos = at + parts[i].length;
  }
  return true;
}

export interface IRecurringNamePattern {
  /** Muster für die Einstellung, z. B. „Work_progress_tracker_*“ */
  pattern: string;
  count: number;
  /** Beispiel-Anzeigename (häufigster) */
  sampleName: string;
  publishers: string[];
  /** schon durch die Einstellung ausgeblendet */
  hidden: boolean;
}

/**
 * Diagnose: Solutions, deren eindeutiger Name aus „Grundname_“ + 5 zufälligen Kleinbuchstaben/Ziffern besteht und
 * mehrfach vorkommt – typisch für automatisch angelegte Solutions (z. B. Microsoft-Lists-Vorlagen).
 */
export function findRecurringNamePatterns(
  solutions: { uniquename: string; friendlyname?: string; publisherName?: string }[],
  hiddenPatterns: string[],
  minCount: number = 3
): IRecurringNamePattern[] {
  const groups: Record<string, { base: string; count: number; names: Record<string, number>; publishers: Record<string, boolean> }> = {};
  solutions.forEach(s => {
    const m = /^([A-Za-z0-9_]+)_[a-z0-9]{5}$/.exec(s.uniquename || '');
    if (!m) {
      return;
    }
    const key = m[1].toLowerCase();
    const g = groups[key] || { base: m[1], count: 0, names: {}, publishers: {} };
    g.count++;
    const name = s.friendlyname || s.uniquename;
    g.names[name] = (g.names[name] || 0) + 1;
    if (s.publisherName) {
      g.publishers[s.publisherName] = true;
    }
    groups[key] = g;
  });
  return Object.keys(groups)
    .map(k => groups[k])
    .filter(g => g.count >= minCount)
    .map(g => {
      const pattern = `${g.base}_*`;
      const sampleName = Object.keys(g.names).sort((a, b) => g.names[b] - g.names[a])[0];
      return {
        pattern,
        count: g.count,
        sampleName,
        publishers: Object.keys(g.publishers).sort(),
        hidden: isHiddenSolution(`${g.base}_abcde`, hiddenPatterns)
      };
    })
    .sort((a, b) => b.count - a.count || a.pattern.localeCompare(b.pattern));
}
