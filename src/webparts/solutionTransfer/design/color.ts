/**
 * Farb-Hilfsfunktionen für das konfigurierbare Design.
 * Alle Farben, die Benutzer in den Webpart-Einstellungen wählen, laufen hier durch: ungültige Eingaben
 * fallen auf den Standard zurück, Text-auf-Farbe wird automatisch lesbar gewählt (WCAG-Kontrast).
 */

export interface IRgb { r: number; g: number; b: number }

const HEX_RE = /^#?([0-9a-f]{3}|[0-9a-f]{6})$/i;

/** "#e2002a", "E2002A", "#e02" → IRgb; sonst undefined */
export function parseHex(value: string | undefined): IRgb | undefined {
  const m = HEX_RE.exec((value || '').trim());
  if (!m) {
    return undefined;
  }
  let h = m[1];
  if (h.length === 3) {
    h = h.charAt(0) + h.charAt(0) + h.charAt(1) + h.charAt(1) + h.charAt(2) + h.charAt(2);
  }
  return { r: parseInt(h.substr(0, 2), 16), g: parseInt(h.substr(2, 2), 16), b: parseInt(h.substr(4, 2), 16) };
}

function hex2(n: number): string {
  const s = Math.max(0, Math.min(255, Math.round(n))).toString(16);
  return s.length === 1 ? '0' + s : s;
}

export function toHex(c: IRgb): string {
  return ('#' + hex2(c.r) + hex2(c.g) + hex2(c.b)).toUpperCase();
}

/** Gültige Farbe normalisiert (#RRGGBB) oder der Fallback */
export function normalizeHex(value: string | undefined, fallback: string): string {
  const c = parseHex(value);
  return c ? toHex(c) : fallback;
}

export function isValidHex(value: string | undefined): boolean {
  return !!parseHex(value);
}

function channel(v: number): number {
  const s = v / 255;
  return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
}

/** Relative Luminanz nach WCAG 2.x */
export function luminance(hex: string): number {
  const c = parseHex(hex) || { r: 0, g: 0, b: 0 };
  return 0.2126 * channel(c.r) + 0.7152 * channel(c.g) + 0.0722 * channel(c.b);
}

/** Kontrastverhältnis (1 … 21) */
export function contrast(a: string, b: string): number {
  const la = luminance(a);
  const lb = luminance(b);
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** Mischt zwei Farben; amount 0 = a, 1 = b */
export function mix(a: string, b: string, amount: number): string {
  const ca = parseHex(a) || { r: 0, g: 0, b: 0 };
  const cb = parseHex(b) || { r: 0, g: 0, b: 0 };
  const t = Math.max(0, Math.min(1, amount));
  return toHex({ r: ca.r + (cb.r - ca.r) * t, g: ca.g + (cb.g - ca.g) * t, b: ca.b + (cb.b - ca.b) * t });
}

export function tint(hex: string, amount: number): string {
  return mix(hex, '#FFFFFF', amount);
}

export function shade(hex: string, amount: number): string {
  return mix(hex, '#000000', amount);
}

/** Weiß oder dunkler Text – je nachdem, was auf der Fläche den besseren Kontrast hat */
export function readableOn(background: string, dark: string = '#1A1A1A', light: string = '#FFFFFF'): string {
  return contrast(background, light) >= contrast(background, dark) ? light : dark;
}

/**
 * Dunkelt (oder hellt) eine Farbe schrittweise ab, bis sie auf dem Hintergrund das Mindest-Kontrastverhältnis erreicht.
 * Wird für Links/Akzenttexte verwendet, damit z. B. ein sehr helles Gelb als Hauptfarbe trotzdem lesbar bleibt.
 */
export function ensureContrast(fg: string, bg: string, min: number = 4.5): string {
  let c = normalizeHex(fg, '#000000');
  const towards = luminance(bg) > 0.4 ? '#000000' : '#FFFFFF';
  for (let i = 0; i < 20 && contrast(c, bg) < min; i++) {
    c = mix(c, towards, 0.1);
  }
  return c;
}

/** rgba()-String aus Hex + Deckkraft (0…1) */
export function rgba(hex: string, alpha: number): string {
  const c = parseHex(hex) || { r: 0, g: 0, b: 0 };
  return `rgba(${c.r}, ${c.g}, ${c.b}, ${Math.max(0, Math.min(1, alpha))})`;
}
