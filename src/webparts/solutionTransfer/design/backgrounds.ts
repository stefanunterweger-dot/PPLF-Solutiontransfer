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
import { contrast, mix, rgba } from './color';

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

export function motifOf(value: unknown): MotifName | undefined {
  if (typeof value !== 'string' || value.indexOf(PRESET_PREFIX) !== 0) {
    return undefined;
  }
  const name = value.substr(PRESET_PREFIX.length) as MotifName;
  return MOTIFS.some(m => m.name === name) ? name : undefined;
}

export function isCustomImage(value: unknown): boolean {
  return typeof value === 'string' && !!value && value.indexOf(PRESET_PREFIX) !== 0;
}

/**
 * Erlaubte Bild-Server: nur der eigene SharePoint-Mandant (Server der aktuellen Seite und dessen OneDrive-Server
 * <mandant>-my.sharepoint.com) – nicht beliebige andere Mandanten oder fremde Server.
 */
function isAllowedHost(host: string, currentHost: string): boolean {
  const h = host.toLowerCase();
  const cur = currentHost.toLowerCase();
  if (!cur) {
    return false;
  }
  if (h === cur) {
    return true;
  }
  const tenant = /^([a-z0-9-]+?)(-my)?\.sharepoint\.(com|de|us|cn)$/.exec(cur);
  return !!tenant && (h === `${tenant[1]}.sharepoint.${tenant[3]}` || h === `${tenant[1]}-my.sharepoint.${tenant[3]}`);
}

function pageHost(): string {
  try {
    return window.location.host;
  } catch {
    return '';
  }
}

/**
 * Nur Bilddateien aus dem eigenen SharePoint: serverrelativ (/sites/…/bild.jpg) oder https://<eigener Mandant>/….
 * Fremde Server sind gesperrt (sie würden bei jedem Seitenaufruf die IP-Adresse jedes Lesers sehen), ebenso
 * SharePoint-Seiten und -Schnittstellen (/_layouts/, /_api/, .aspx …), damit jeder Leser nur Bilder abruft.
 */
export function isSafeImageUrl(value: unknown, currentHost: string = pageHost()): boolean {
  const v = typeof value === 'string' ? value.trim() : '';
  if (!v || v.length > 2000 || /[<>\\]/.test(v)) {
    return false;
  }
  for (let i = 0; i < v.length; i++) {
    if (v.charCodeAt(i) < 32) {
      return false; // keine Steuerzeichen (Zeilenumbrüche usw.)
    }
  }
  let path: string;
  if (/^\/[^/]/.test(v)) {
    path = v;
  } else {
    const m = /^https:\/\/([^/?#]+)([^?#]*)/i.exec(v);
    if (!m || m[1].indexOf('@') >= 0 || !isAllowedHost(m[1].replace(/:\d+$/, ''), currentHost)) {
      return false;
    }
    path = m[2] || '/';
  }
  // Pfad normalisieren (../ auflösen) und dekodieren, damit sich die Sperren nicht per Kodierung umgehen lassen
  let p: string;
  try {
    p = decodeURIComponent(new URL(path, 'https://x.invalid').pathname).toLowerCase();
  } catch {
    return false;
  }
  if (p.indexOf('%') >= 0 || p.indexOf('..') >= 0 || /\/_[a-z0-9_]*(\/|$)/.test(p) || /\.as[hp]x$/.test(p)) {
    return false; // SharePoint-Systempfade (/_layouts/, /_api/, /_vti_bin/ …) und Seiten sind keine Bilder
  }
  return /\.(png|jpe?g|gif|webp)$/.test(p);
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
      // Gleise in Fluchtperspektive mit Schwellen, Oberleitung, Lichtspuren und einem Lichtpunkt in der
      // Hauptfarbe am Horizont ("die Strecke von Quelle zu Ziel"). Nach einem Entwurf der Design-Runde.
      const W = 1600;
      const H = 500;
      const vx = 1235;
      const vy = 222;
      const L = c.line;
      const A = c.accent;
      const P = (x: number, y: number): string => `${x.toFixed(1)},${y.toFixed(1)}`;
      let svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" preserveAspectRatio="xMaxYMid slice"><defs>` +
        `<radialGradient id="g" cx="${vx}" cy="${vy}" r="620" gradientUnits="userSpaceOnUse"><stop offset="0" stop-color="${A}" stop-opacity=".7"/><stop offset=".28" stop-color="${A}" stop-opacity=".26"/><stop offset="1" stop-color="${A}" stop-opacity="0"/></radialGradient>` +
        // heller Kern bewusst klein und gedämpft: er darf unter Text liegen, ohne ihn unlesbar zu machen
        `<radialGradient id="c" cx="${vx}" cy="${vy}" r="46" gradientUnits="userSpaceOnUse"><stop offset="0" stop-color="#fff" stop-opacity=".55"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></radialGradient>` +
        `<linearGradient id="r" x1="0" y1="${vy}" x2="0" y2="${H}" gradientUnits="userSpaceOnUse"><stop offset="0" stop-color="${L}" stop-opacity=".95"/><stop offset="1" stop-color="${L}" stop-opacity=".40"/></linearGradient>` +
        `<linearGradient id="gr" x1="0" y1="${vy}" x2="0" y2="${H}" gradientUnits="userSpaceOnUse"><stop offset="0" stop-color="#000" stop-opacity="0"/><stop offset="1" stop-color="#000" stop-opacity=".45"/></linearGradient>` +
        `<linearGradient id="lt" x1="0" y1="0" x2="${vx}" y2="0" gradientUnits="userSpaceOnUse"><stop offset="0" stop-color="${A}" stop-opacity="0"/><stop offset=".6" stop-color="${A}" stop-opacity=".3"/><stop offset="1" stop-color="#fff" stop-opacity=".6"/></linearGradient>` +
        `</defs><rect width="${W}" height="${H}" fill="url(#g)"/><rect y="${vy}" width="${W}" height="${H - vy}" fill="url(#gr)"/>` +
        `<line x1="0" y1="${vy}" x2="${W}" y2="${vy}" stroke="${L}" stroke-opacity=".10"/>`;
      const tracks = [[520, 980], [-120, 340], [1500, 1960], [-760, -300]];
      const tOp = [1, 0.7, 0.35, 0.6];
      tracks.forEach(([a, b], ti) => {
        for (let k = 0; k < 80; k++) {
          const t = 1 / (1 + k * 0.3);
          if (t < 0.02) {
            break;
          }
          const y = vy + t * (H - vy);
          const xa = vx + t * (a - vx);
          const xb = vx + t * (b - vx);
          const e = (xb - xa) * 0.13;
          svg += `<line x1="${(xa - e).toFixed(1)}" y1="${y.toFixed(1)}" x2="${(xb + e).toFixed(1)}" y2="${y.toFixed(1)}" stroke="${L}" stroke-opacity="${((0.05 + 0.13 * t) * tOp[ti]).toFixed(3)}" stroke-width="${Math.max(0.6, 13 * t).toFixed(2)}"/>`;
        }
        [a, b].forEach(x => {
          svg += `<polygon points="${P(vx, vy)} ${P(x - 4.5, H)} ${P(x + 4.5, H)}" fill="url(#r)" opacity="${ti ? tOp[ti] * 0.8 : 1}"/>`;
        });
      });
      // Oberleitungsmasten links und Fahrdraht
      const bx0 = -180;
      const by0 = H;
      const top = 600;
      for (let k = 0; k < 14; k++) {
        const t = 1 / (1 + k * 0.75);
        if (t < 0.04) {
          break;
        }
        const bx = vx + t * (bx0 - vx);
        const by = vy + t * (by0 - vy);
        const ty = by - top * t;
        svg += `<line x1="${bx.toFixed(1)}" y1="${by.toFixed(1)}" x2="${bx.toFixed(1)}" y2="${ty.toFixed(1)}" stroke="${L}" stroke-opacity=".16" stroke-width="${(7 * t + 0.8).toFixed(2)}"/>`;
        svg += `<line x1="${bx.toFixed(1)}" y1="${(ty + 26 * t).toFixed(1)}" x2="${(bx + 420 * t).toFixed(1)}" y2="${(ty + 26 * t).toFixed(1)}" stroke="${L}" stroke-opacity=".14" stroke-width="${(4 * t + 0.6).toFixed(2)}"/>`;
      }
      svg += `<line x1="${vx}" y1="${vy}" x2="${bx0}" y2="${by0 - top + 26}" stroke="${L}" stroke-opacity=".18" stroke-width="1.4"/>`;
      svg += `<line x1="${vx}" y1="${vy}" x2="${bx0 + 420}" y2="${by0 - top + 26}" stroke="${L}" stroke-opacity=".22" stroke-width="1.4"/>`;
      // Lichtspuren eines vorbeifahrenden Zuges
      svg += `<path d="M-40 352 L${vx} ${vy}" stroke="url(#lt)" stroke-width="3"/>`;
      svg += `<path d="M-40 318 L${vx} ${vy}" stroke="url(#lt)" stroke-width="1.6"/>`;
      svg += `<path d="M-40 384 L${vx} ${vy}" stroke="url(#lt)" stroke-width="1.2" opacity=".7"/>`;
      svg += `<circle cx="${vx}" cy="${vy}" r="46" fill="url(#c)"/></svg>`;
      return { backgroundImage: svgUrl(svg), backgroundSize: 'cover', backgroundPosition: 'right 28%', backgroundRepeat: 'no-repeat' };
    }
    case 'netz': {
      // Liniennetz-Plan (45°-Segmente) mit Haltestellen
      const paths = [
        { d: 'M-20 300 H380 L520 160 H900 L1040 300 H1620', s: l2, w: 6 },
        { d: 'M-20 120 H240 L420 300 H760 L900 160 H1300 L1420 40', s: l1, w: 6 },
        { d: 'M600 -20 V60 L760 220 V440', s: l1, w: 6 },
        { d: 'M1080 440 V350 L1160 270 H1620', s: rgba(c.accent, 0.75), w: 5 }
      ];
      const stations = [[380, 300], [520, 160], [900, 160], [1040, 300], [240, 120], [760, 220], [1160, 270]];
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
        backgroundImage: svgUrl(`<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22"><circle cx="2" cy="2" r="1.3" fill="${l1}"/></svg>`),
        backgroundSize: '22px 22px',
        backgroundRepeat: 'repeat'
      };
    case 'verlauf':
    default: {
      // Deckkraft der Hauptfarbe so weit senken, dass Text in Linienfarbe (meist Weiß) am Ende noch ≥ 4,5:1 hat
      let alpha = 0.55;
      while (alpha > 0.05 && contrast(mix(c.base, c.accent, alpha), c.line) < 4.5) {
        alpha -= 0.05;
      }
      return {
        backgroundImage: `linear-gradient(120deg, ${rgba(c.base, 0)} 0%, ${rgba(c.base, 0)} 35%, ${rgba(c.accent, alpha)} 100%), ` +
          `radial-gradient(circle at 85% 0%, ${rgba(c.line, 0.18)} 0, ${rgba(c.line, 0)} 45%)`,
        backgroundRepeat: 'no-repeat'
      };
    }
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
