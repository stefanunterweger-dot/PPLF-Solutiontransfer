/**
 * Hintergründe für Kopfbereich und Seite.
 *
 * Gespeicherte Werte (Webpart-Eigenschaft):
 *   ""               → kein Bild
 *   "preset:<name>"  → eingebautes Motiv (inline SVG/CSS, keine externe Datei – funktioniert überall)
 *   sonst            → Adresse eines eigenen Bildes (https://… oder /sites/…), z. B. aus den Website-Ressourcen
 *
 * Eigene Adressen landen in CSS (url(...)). Deshalb werden sie streng geprüft und maskiert, damit kein
 * fremdes CSS eingeschleust werden kann.
 */
import * as React from 'react';
import { rgba } from './color';

export type MotifName = 'gleise' | 'netz' | 'tempo' | 'raster' | 'verlauf';

export const MOTIFS: { name: MotifName; label: string }[] = [
  { name: 'gleise', label: 'Gleise' },
  { name: 'netz', label: 'Streckennetz' },
  { name: 'tempo', label: 'Tempo' },
  { name: 'raster', label: 'Punkte' },
  { name: 'verlauf', label: 'Verlauf' }
];

const PRESET_PREFIX = 'preset:';

export function presetValue(name: MotifName): string {
  return PRESET_PREFIX + name;
}

export function motifOf(value: string | undefined): MotifName | undefined {
  if (!value || value.indexOf(PRESET_PREFIX) !== 0) {
    return undefined;
  }
  const name = value.substr(PRESET_PREFIX.length) as MotifName;
  return MOTIFS.some(m => m.name === name) ? name : undefined;
}

export function isCustomImage(value: string | undefined): boolean {
  return !!value && value.indexOf(PRESET_PREFIX) !== 0;
}

/** Nur https://… oder serverrelative Adressen (/sites/…), keine Steuerzeichen oder spitzen Klammern */
export function isSafeImageUrl(value: string | undefined): boolean {
  const v = (value || '').trim();
  if (!v || v.length > 2000 || /[<>\\]/.test(v)) {
    return false;
  }
  for (let i = 0; i < v.length; i++) {
    if (v.charCodeAt(i) < 32) {
      return false; // keine Steuerzeichen (Zeilenumbrüche usw.)
    }
  }
  return /^https:\/\/[^/]/i.test(v) || /^\/[^/]/.test(v);
}

/** Maskiert eine (geprüfte) Adresse für CSS url("…") */
export function cssUrl(value: string): string {
  const v = value.trim()
    .replace(/ /g, '%20')
    .replace(/"/g, '%22')
    .replace(/'/g, '%27')
    .replace(/\(/g, '%28')
    .replace(/\)/g, '%29');
  return `url("${v}")`;
}

function svgUrl(svg: string): string {
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
}

export interface IMotifColors {
  /** Grundfläche (Kopfbereich-/Seitenfarbe) */
  base: string;
  /** Linienfarbe (meist Weiß auf dunkel, Zweitfarbe auf hell) */
  line: string;
  /** Akzent (Hauptfarbe) */
  accent: string;
}

/**
 * CSS-Hintergrund für ein eingebautes Motiv. Das Motiv liegt transparent über der Grundfläche
 * (background-color bleibt erhalten), Linien in "line", einzelne Akzente in "accent".
 */
export function motifStyle(name: MotifName, c: IMotifColors): React.CSSProperties {
  const l1 = rgba(c.line, 0.16);
  const l2 = rgba(c.line, 0.28);
  const a1 = rgba(c.accent, 0.9);
  switch (name) {
    case 'gleise': {
      // Zwei Gleise in Fluchtperspektive mit Schwellen, Fluchtpunkt rechts – "die Strecke von Quelle zu Ziel"
      const vx = 1520;
      const vy = 140;
      const rails = [[-200, 620], [260, 620], [760, 620], [1180, 620]];
      let lines = '';
      rails.forEach(([x], i) => {
        lines += `<line x1="${x}" y1="420" x2="${vx}" y2="${vy}" stroke="${i === 1 || i === 2 ? l2 : l1}" stroke-width="${i === 1 || i === 2 ? 3 : 2}"/>`;
      });
      // Schwellen zwischen den beiden mittleren Schienen, nach hinten dichter
      for (let k = 0; k < 14; k++) {
        const t = 1 - Math.pow(0.82, k + 1);
        const y = 420 - (420 - vy) * t;
        const xa = 260 + (vx - 260) * t;
        const xb = 760 + (vx - 760) * t;
        lines += `<line x1="${xa.toFixed(1)}" y1="${y.toFixed(1)}" x2="${xb.toFixed(1)}" y2="${y.toFixed(1)}" stroke="${l1}" stroke-width="${(6 * (1 - t) + 1).toFixed(1)}"/>`;
      }
      lines += `<line x1="0" y1="${vy}" x2="1600" y2="${vy}" stroke="${l1}" stroke-width="1"/>`;
      return {
        backgroundImage: svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1600 420" preserveAspectRatio="xMaxYMax slice">${lines}</svg>`),
        backgroundSize: 'cover',
        backgroundPosition: 'right bottom',
        backgroundRepeat: 'no-repeat'
      };
    }
    case 'netz': {
      // Liniennetz-Plan (45°-Segmente) mit Haltestellen
      const paths = [
        { d: 'M-20 300 H380 L520 160 H900 L1040 300 H1620', s: l2, w: 6 },
        { d: 'M-20 120 H240 L420 300 H760 L900 160 H1300 L1420 40', s: l1, w: 6 },
        { d: 'M600 -20 V60 L760 220 V440', s: l1, w: 6 },
        { d: 'M1120 440 V300 L1260 160 H1620', s: a1, w: 6 }
      ];
      const stations = [[380, 300], [520, 160], [900, 160], [1040, 300], [240, 120], [760, 220], [1260, 160]];
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1600 420" preserveAspectRatio="xMaxYMid slice">` +
        paths.map(p => `<path d="${p.d}" fill="none" stroke="${p.s}" stroke-width="${p.w}" stroke-linejoin="round"/>`).join('') +
        stations.map(([x, y]) => `<circle cx="${x}" cy="${y}" r="9" fill="${c.base}" stroke="${l2}" stroke-width="4"/>`).join('') +
        `</svg>`;
      return { backgroundImage: svgUrl(svg), backgroundSize: 'cover', backgroundPosition: 'center', backgroundRepeat: 'no-repeat' };
    }
    case 'tempo': {
      // Schräge Geschwindigkeits-Streifen, rechts verdichtet
      let bars = '';
      const widths = [140, 60, 26, 90, 14, 48, 8, 30];
      let x = 700;
      widths.forEach((w, i) => {
        bars += `<polygon points="${x},420 ${x + w},420 ${x + w + 240},0 ${x + 240},0" fill="${i === 2 ? a1 : (i % 2 ? l1 : l2)}"/>`;
        x += w + 46 - i * 3;
      });
      return {
        backgroundImage: svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1600 420" preserveAspectRatio="xMaxYMid slice">${bars}</svg>`),
        backgroundSize: 'cover',
        backgroundPosition: 'right center',
        backgroundRepeat: 'no-repeat'
      };
    }
    case 'raster':
      return {
        backgroundImage: svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22"><circle cx="2" cy="2" r="1.6" fill="${l2}"/></svg>`),
        backgroundSize: '22px 22px',
        backgroundRepeat: 'repeat'
      };
    case 'verlauf':
    default:
      return {
        backgroundImage: `linear-gradient(120deg, ${rgba(c.base, 0)} 0%, ${rgba(c.base, 0)} 35%, ${rgba(c.accent, 0.55)} 100%), ` +
          `radial-gradient(circle at 85% 0%, ${rgba(c.line, 0.18)} 0, ${rgba(c.line, 0)} 45%)`,
        backgroundRepeat: 'no-repeat'
      };
  }
}

/** CSS-Hintergrund für einen gespeicherten Wert (Motiv, eigenes Bild oder nichts) */
export function backgroundStyle(value: string | undefined, c: IMotifColors): React.CSSProperties | undefined {
  const motif = motifOf(value);
  if (motif) {
    return motifStyle(motif, c);
  }
  if (isCustomImage(value) && isSafeImageUrl(value)) {
    return { backgroundImage: cssUrl(value as string), backgroundSize: 'cover', backgroundPosition: 'center', backgroundRepeat: 'no-repeat' };
  }
  return undefined;
}
