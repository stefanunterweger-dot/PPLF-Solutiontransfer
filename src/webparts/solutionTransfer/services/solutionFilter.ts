/**
 * Ausgeblendete Solutions (Webpart-Einstellung „Ausgeblendete Solutions“).
 * Standard: die Solutions, die Microsoft für Vorlagen mit vorgefertigten Power-Automate-Flows automatisch anlegt –
 * eindeutiger Name mit zufälligem Kürzel, Version 1.0.0.1, Herausgeber „CDS Default Publisher“:
 *  - Microsoft-Lists-Vorlagen: Work progress tracker, Content scheduler, Recruitment tracker
 *    (z. B. Work_progress_tracker_rg83l, Content_scheduler_747ic)
 *  - SharePoint-Dokumentbibliothek-Vorlagen: Media library, Invoices
 *    (z. B. Media_library_36k00 „<Bibliotheks-ID> - Medienbibliothek“, Invoices_c2yle „… - Rechnungen“)
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

export const DEFAULT_HIDDEN_SOLUTIONS: string[] = [
  'Work_progress_tracker_*', 'Content_scheduler_*', 'Recruitment_tracker_*',
  // allgemeine Wörter → genau 5 Zeichen Kürzel, damit z. B. eine eigene Solution „Invoices_Freigabe“ sichtbar bleibt
  'Media_library_?????', 'Invoices_?????'
];

/** Frühere Standardwerte (1.2.5) – ein unverändert gespeicherter alter Standard wird auf den neuen gehoben */
export const PREVIOUS_DEFAULT_HIDDEN_SOLUTIONS: string[] = [['Work_progress_tracker_*', 'Content_scheduler_*', 'Recruitment_tracker_*'].join('\n')];

/** Höchstens so viele Muster (Schutz vor überlangen Abfragen) */
const MAX_PATTERNS = 30;
/** Höchstens so viele Muster als Server-Filter (Länge der Adresse) – der Rest wird im Browser gefiltert */
const MAX_SERVER_PREFIXES = 20;

/**
 * Einstellung lesen: nicht gesetzt → Standard; sonst ein Muster je Zeile (auch Komma/Strichpunkt).
 * Erlaubt sind nur Zeichen eindeutiger Solution-Namen (Buchstaben, Ziffern, _) und * bzw. ? als Platzhalter –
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
    if (!p || !/^[A-Za-z0-9_*?]+$/.test(p) || /^[*?]+$/.test(p) || seen[p.toLowerCase()] || result.length >= MAX_PATTERNS) {
      return;
    }
    seen[p.toLowerCase()] = true;
    result.push(p);
  });
  return result;
}

/** Muster der Form „Name*“ (nur am Ende ein *, kein ?) lassen sich schon beim Abruf ausschließen; die übrigen filtert der Browser. */
export function serverPrefixes(patterns: string[]): string[] {
  return patterns.filter(p => /^[A-Za-z0-9_]+\*$/.test(p)).map(p => p.slice(0, -1)).slice(0, MAX_SERVER_PREFIXES);
}

/** OData-Zusatz für den Abruf: „and not startswith(uniquename,'…')“ je Präfix (Zeichen sind geprüft, kein Maskieren nötig). */
export function odataExclusion(prefixes: string[]): string {
  return prefixes.map(p => ` and not startswith(uniquename,'${p}')`).join('');
}

/** Trifft ein Muster auf den eindeutigen Namen zu? (* = beliebige Zeichen, ? = genau ein Zeichen, Groß-/Kleinschreibung egal) */
export function isHiddenSolution(uniqueName: string, patterns: string[]): boolean {
  const name = (uniqueName || '').toLowerCase();
  return patterns.some(p => wildcardMatch(name, p.toLowerCase()));
}

/**
 * Platzhalter-Vergleich ohne reguläre Ausdrücke: * = beliebig viele Zeichen, ? = genau ein Zeichen
 * (klassischer Zwei-Zeiger-Vergleich mit Rücksprung zum letzten *).
 */
function wildcardMatch(name: string, pattern: string): boolean {
  let n = 0;
  let p = 0;
  let star = -1;
  let mark = 0;
  while (n < name.length) {
    if (p < pattern.length && (pattern[p] === '?' || pattern[p] === name[n])) {
      n++;
      p++;
    } else if (p < pattern.length && pattern[p] === '*') {
      star = p++;
      mark = n;
    } else if (star >= 0) {
      p = star + 1;
      n = ++mark;
    } else {
      return false;
    }
  }
  while (p < pattern.length && pattern[p] === '*') {
    p++;
  }
  return p === pattern.length;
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
