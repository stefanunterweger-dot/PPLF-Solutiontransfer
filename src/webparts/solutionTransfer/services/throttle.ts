/**
 * Schonender Umgang mit den Dienst-Limits (Dataverse, BAP, PowerApps-API).
 * Reine Funktionen ohne SPFx-Abhängigkeit – dadurch mit Jest testbar.
 */

/** Höchstens so viele Wiederholungen je Aufruf (danach wird der Fehler gemeldet). */
export const MAX_RETRIES = 3;

/** Längste Wartezeit vor einer Wiederholung (auch wenn der Dienst mehr verlangt). */
export const MAX_RETRY_WAIT_MS = 60 * 1000;

/**
 * Soll ein fehlgeschlagener Aufruf wiederholt werden?
 * - 429 (gedrosselt): immer – der Dienst hat den Aufruf nicht ausgeführt.
 * - 503/504 (kurz nicht erreichbar): nur bei Lese-Aufrufen. Ein schreibender Aufruf könnte trotz 504
 *   bereits ausgeführt worden sein; ihn zu wiederholen wäre nicht sicher.
 */
export function shouldRetry(status: number, method: string): boolean {
  if (status === 429) {
    return true;
  }
  return (status === 503 || status === 504) && method.toUpperCase() === 'GET';
}

/**
 * Wartezeit vor Wiederholung Nr. `attempt` (1, 2, 3 …).
 * Nennt der Dienst „Retry-After“ (Sekunden oder HTTP-Datum), gilt dieser Wert; sonst 1 s / 2 s / 4 s
 * mit Zufallsanteil, damit viele Browser nicht im Gleichschritt wiederholen.
 */
export function retryDelayMs(attempt: number, retryAfter: string | undefined, now: number = Date.now(), random: number = Math.random()): number {
  const header = (retryAfter || '').trim();
  if (header) {
    let ms: number | undefined;
    if (/^\d+(\.\d+)?$/.test(header)) {
      ms = parseFloat(header) * 1000;
    } else {
      const date = Date.parse(header);
      if (!isNaN(date)) {
        ms = date - now;
      }
    }
    if (ms !== undefined && ms >= 0) {
      return Math.min(MAX_RETRY_WAIT_MS, Math.max(500, Math.round(ms)));
    }
  }
  const base = 1000 * Math.pow(2, Math.max(0, attempt - 1));
  return Math.min(MAX_RETRY_WAIT_MS, Math.round(base * (0.75 + random * 0.5)));
}

/**
 * Abstand zwischen zwei Statusabfragen beim Warten auf Export, Import oder Veröffentlichen.
 * Kurze Vorgänge werden schnell erkannt, lange Vorgänge belasten die Dienst-Limits kaum:
 * 5 s in der ersten Minute, 10 s bis Minute 5, 20 s bis Minute 20, danach 30 s.
 * Im Hintergrund-Tab (nicht sichtbar) höchstens alle 30 s.
 */
export function pollDelayMs(elapsedMs: number, hidden: boolean = false): number {
  let ms: number;
  if (elapsedMs < 60 * 1000) {
    ms = 5000;
  } else if (elapsedMs < 5 * 60 * 1000) {
    ms = 10000;
  } else if (elapsedMs < 20 * 60 * 1000) {
    ms = 20000;
  } else {
    ms = 30000;
  }
  return hidden ? Math.max(ms, 30000) : ms;
}

/** Ist der Browser-Tab gerade verborgen? (außerhalb des Browsers: nein) */
export function pageHidden(): boolean {
  try {
    return typeof document !== 'undefined' && document.visibilityState === 'hidden';
  } catch {
    return false;
  }
}

/**
 * Einfacher Zwischenspeicher für Zusagen (Promises) mit Ablaufzeit.
 * Gleichzeitige Anfragen mit demselben Schlüssel teilen sich einen Aufruf; Fehler werden nicht gemerkt.
 */
export class PromiseCache {
  private _entries = new Map<string, { time: number; promise: Promise<unknown> }>();

  constructor(private _ttlMs: number) {}

  public get<T>(key: string, load: () => Promise<T>, now: number = Date.now()): Promise<T> {
    const hit = this._entries.get(key);
    if (hit && now - hit.time < this._ttlMs) {
      return hit.promise as Promise<T>;
    }
    const promise = load();
    const entry = { time: now, promise: promise as Promise<unknown> };
    this._entries.set(key, entry);
    promise.then(undefined, () => {
      if (this._entries.get(key) === entry) {
        this._entries.delete(key);
      }
    });
    return promise;
  }

  /** Einträge entfernen, deren Schlüssel mit `prefix` beginnt (ohne Angabe: alle). */
  public clear(prefix?: string): void {
    if (prefix === undefined) {
      this._entries.clear();
      return;
    }
    Array.from(this._entries.keys()).forEach(k => {
      if (k.indexOf(prefix) === 0) {
        this._entries.delete(k);
      }
    });
  }
}
