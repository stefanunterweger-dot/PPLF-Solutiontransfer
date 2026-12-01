import { createTheme, type Theme } from '@fluentui/react/lib/Theme';
import { contrast, ensureContrast, mix, normalizeHex, readableOn, shade, tint } from './color';
import { presetValue } from './backgrounds';

/**
 * Konfigurierbares Design des Webparts.
 * Alle Werte kommen aus den Webpart-Einstellungen (Seite "Design"). Fehlende oder ungültige Werte fallen auf
 * den ÖBB-Standard zurück, damit ältere Webpart-Instanzen ohne Design-Einstellungen unverändert gut aussehen.
 */
export type HeaderStyle = 'bild' | 'farbe' | 'hell';
export type HeaderSize = 'kompakt' | 'normal' | 'gross';
export type LogoMode = 'oebb' | 'eigenes' | 'aus';
export type CardStyle = 'schatten' | 'rahmen' | 'flach';
export type Density = 'normal' | 'kompakt';
export type DesignPreset = 'oebb' | 'leitstand' | 'hell' | 'oebbNacht' | 'eigenes';
export type TileStyle = 'bild' | 'symbol';

/** Eigene, gespeicherte Design-Vorlage (in den Webpart-Einstellungen bearbeitbar) */
export interface ICustomPreset {
  id: string;
  name: string;
  values: IDesignSettings;
}

export interface IDesignSettings {
  /** Gewählte Vorlage: eingebaut, "custom:<id>" (eigene Vorlage) oder "eigenes" (angepasst) */
  designPreset?: DesignPreset | string;
  /** Vorlage, auf der die aktuellen (angepassten) Einstellungen beruhen */
  designBase?: string;
  /** Eigene Vorlagen (max. 6) */
  customPresets?: ICustomPreset[];
  primaryColor?: string;
  accentColor?: string;
  pageColor?: string;
  pageImage?: string;
  headerStyle?: HeaderStyle;
  headerImage?: string;
  headerShade?: number;
  headerSize?: HeaderSize;
  logoMode?: LogoMode;
  logoUrl?: string;
  subtitle?: string;
  /** Begrüßung im Kopfbereich; {vorname} wird ersetzt, leer = keine Begrüßung */
  greeting?: string;
  welcomeTitle?: string;
  welcomeText?: string;
  /** Startseiten-Kacheln mit Illustration oder mit Symbol */
  tileStyle?: TileStyle;
  cornerRadius?: number;
  cardStyle?: CardStyle;
  density?: Density;
  fontFamily?: string;
  showStepper?: boolean;
}

export const OEBB_RED = '#E2002A';
export const OEBB_NAVY = '#111B42';

/**
 * Hausschrift: Frutiger Next ist lizenzpflichtig und wird NICHT mitgeliefert. Ist sie auf den Clients installiert
 * bzw. im Intranet als Webfont geladen, wird sie verwendet, sonst Segoe UI (SharePoint-Standard) bzw. Arial.
 */
export const DEFAULT_FONT_FAMILY =
  '"Frutiger Next", "FrutigerNext", "Frutiger Next LT W1G", "Frutiger Next LT W06", "FrutigerNextRegular", ' +
  '"Segoe UI", "Segoe UI Web (West European)", -apple-system, BlinkMacSystemFont, Roboto, Arial, Helvetica, sans-serif';

export type IDesignValues = Required<Omit<IDesignSettings, 'designBase' | 'customPresets'>>;

export const DEFAULT_DESIGN: IDesignValues = {
  designPreset: 'oebb',
  primaryColor: OEBB_RED,
  accentColor: OEBB_NAVY,
  pageColor: '#F3F4F6',
  pageImage: '',
  headerStyle: 'bild',
  headerImage: presetValue('gleise'),
  headerShade: 0,
  headerSize: 'normal',
  logoMode: 'oebb',
  logoUrl: '',
  subtitle: 'Solutions, Flows, Apps und Agents sicher von einer Umgebung in eine andere übertragen',
  greeting: 'Servus, {vorname}!',
  welcomeTitle: 'Was möchtest du übertragen?',
  welcomeText: 'Wähle aus, was du kopieren möchtest. Das Webpart führt dich Schritt für Schritt durch – und prüft vorher, ob alles Nötige vorhanden ist.',
  tileStyle: 'bild',
  cornerRadius: 4,
  cardStyle: 'schatten',
  density: 'normal',
  fontFamily: '',
  showStepper: true
};

/**
 * Fertige Designs ("Vorlagen"): setzen beim Auswählen alle Design-Einstellungen auf einmal; danach ist jede
 * Einstellung einzeln änderbar (die Vorlage heißt dann "Eigenes Design"). Reihenfolge = Reihenfolge in der Auswahl.
 */
export const DESIGN_PRESETS: Record<Exclude<DesignPreset, 'eigenes'>, { label: string; description: string; values: IDesignSettings }> = {
  oebb: {
    label: 'ÖBB Standard',
    description: 'Bühne mit Gleis-Motiv, Illustrationen, weiche Schatten',
    values: {
      primaryColor: OEBB_RED, accentColor: OEBB_NAVY, pageColor: '#F3F4F6', pageImage: '',
      headerStyle: 'bild', headerImage: presetValue('gleise'), headerShade: 0, headerSize: 'normal',
      logoMode: 'oebb', tileStyle: 'bild', cornerRadius: 4, cardStyle: 'schatten', density: 'normal'
    }
  },
  leitstand: {
    label: 'ÖBB Leitstand',
    description: 'Kompakt und sachlich: dunkle Leiste mit Streckennetz, Rahmen, Symbole',
    values: {
      primaryColor: OEBB_RED, accentColor: OEBB_NAVY, pageColor: '#EEF1F6', pageImage: '',
      headerStyle: 'farbe', headerImage: presetValue('netz'), headerShade: 0, headerSize: 'kompakt',
      logoMode: 'oebb', tileStyle: 'symbol', cornerRadius: 2, cardStyle: 'rahmen', density: 'kompakt'
    }
  },
  hell: {
    label: 'Hell & klar',
    description: 'Viel Weiß, runde Ecken, ruhiger heller Kopfbereich',
    values: {
      primaryColor: OEBB_RED, accentColor: OEBB_NAVY, pageColor: '#FFFFFF', pageImage: '',
      headerStyle: 'hell', headerImage: '', headerShade: 0, headerSize: 'normal',
      logoMode: 'oebb', tileStyle: 'bild', cornerRadius: 12, cardStyle: 'schatten', density: 'normal'
    }
  },
  oebbNacht: {
    label: 'ÖBB Nacht',
    description: 'Dunkle Seite mit Punkte-Muster, Streckennetz im Kopf',
    values: {
      primaryColor: OEBB_RED, accentColor: '#0B1230', pageColor: '#1A2247', pageImage: presetValue('raster'),
      headerStyle: 'farbe', headerImage: presetValue('netz'), headerShade: 0, headerSize: 'normal',
      logoMode: 'oebb', tileStyle: 'bild', cornerRadius: 6, cardStyle: 'schatten', density: 'normal'
    }
  }
};

/** Diese Einstellungen gehören zu einer Vorlage (Texte wie Titel/Begrüßung bleiben unabhängig davon) */
export const PRESET_FIELDS: (keyof IDesignSettings)[] = [
  'primaryColor', 'accentColor', 'pageColor', 'pageImage', 'headerStyle', 'headerImage', 'headerShade',
  'headerSize', 'logoMode', 'logoUrl', 'tileStyle', 'cornerRadius', 'cardStyle', 'density', 'fontFamily', 'showStepper'
];

/** Eigene Vorlagen aus den Eigenschaften robust einlesen (max. 6, Name ≤ 40 Zeichen) */
export function readCustomPresets(value: unknown): ICustomPreset[] {
  if (!Array.isArray(value)) {
    return [];
  }
  const out: ICustomPreset[] = [];
  value.forEach((x: unknown) => {
    const p = x as ICustomPreset;
    if (out.length < 6 && p && typeof p.id === 'string' && /^[a-z0-9]{1,20}$/.test(p.id) && typeof p.name === 'string' &&
      p.values && typeof p.values === 'object') {
      out.push({ id: p.id, name: p.name.substr(0, 40), values: p.values });
    }
  });
  return out;
}

/** Nur die Vorlagen-Felder aus Einstellungen übernehmen */
export function presetValuesOf(s: IDesignSettings): IDesignSettings {
  const src = s as unknown as Record<string, unknown>;
  const out: Record<string, unknown> = {};
  PRESET_FIELDS.forEach(k => {
    if (src[k] !== undefined) {
      out[k] = src[k];
    }
  });
  return out as IDesignSettings;
}

const GENERIC_FONTS = ['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui'];

/**
 * Schriftliste aus den Einstellungen (landet in CSS): je Name nur Buchstaben, Ziffern, Leerzeichen und Bindestrich,
 * höchstens 5 Namen; Namen werden in doppelte Anführungszeichen gesetzt (außer generische wie sans-serif).
 */
export function cleanFontList(value: unknown): string {
  return (typeof value === 'string' ? value : '')
    .split(',')
    .map(n => n.replace(/[^\w\s\-äöüÄÖÜß]/g, '').replace(/\s+/g, ' ').trim().substr(0, 60))
    .filter(n => !!n)
    .slice(0, 5)
    .map(n => GENERIC_FONTS.indexOf(n.toLowerCase()) >= 0 ? n.toLowerCase() : `"${n}"`)
    .join(', ');
}

/** Eigenschaften können per Seiten-JSON beliebige Typen enthalten → nur echte Zeichenketten übernehmen */
function str(value: unknown, fallback: string): string {
  return typeof value === 'string' ? value : fallback;
}

function pick<T extends string>(value: string | undefined, allowed: T[], fallback: T): T {
  return allowed.indexOf(value as T) >= 0 ? value as T : fallback;
}

function num(value: unknown, min: number, max: number, fallback: number): number {
  const n = typeof value === 'number' ? value : parseFloat(String(value));
  return isNaN(n) ? fallback : Math.max(min, Math.min(max, n));
}

/** Liest die Einstellungen robust ein (fehlende/ungültige Werte → Standard). */
export function normalizeDesign(s: IDesignSettings | undefined): IDesignValues {
  const d = DEFAULT_DESIGN;
  const v = s || {};
  return {
    designPreset: typeof v.designPreset === 'string' && /^custom:[a-z0-9]{1,20}$/.test(v.designPreset)
      ? v.designPreset
      : pick(v.designPreset as string, ['oebb', 'leitstand', 'hell', 'oebbNacht', 'eigenes'], d.designPreset as DesignPreset),
    primaryColor: normalizeHex(v.primaryColor, d.primaryColor),
    accentColor: normalizeHex(v.accentColor, d.accentColor),
    pageColor: normalizeHex(v.pageColor, d.pageColor),
    pageImage: str(v.pageImage, d.pageImage),
    headerStyle: pick(v.headerStyle, ['bild', 'farbe', 'hell'], d.headerStyle),
    headerImage: str(v.headerImage, d.headerImage),
    headerShade: num(v.headerShade, 0, 90, d.headerShade),
    headerSize: pick(v.headerSize, ['kompakt', 'normal', 'gross'], d.headerSize),
    logoMode: pick(v.logoMode, ['oebb', 'eigenes', 'aus'], d.logoMode),
    logoUrl: str(v.logoUrl, ''),
    subtitle: str(v.subtitle, d.subtitle),
    greeting: str(v.greeting, d.greeting),
    welcomeTitle: str(v.welcomeTitle, '').trim() || d.welcomeTitle,
    welcomeText: str(v.welcomeText, d.welcomeText),
    tileStyle: pick(v.tileStyle, ['bild', 'symbol'], d.tileStyle),
    cornerRadius: num(v.cornerRadius, 0, 16, d.cornerRadius),
    cardStyle: pick(v.cardStyle, ['schatten', 'rahmen', 'flach'], d.cardStyle),
    density: pick(v.density, ['normal', 'kompakt'], d.density),
    fontFamily: cleanFontList(v.fontFamily),
    showStepper: v.showStepper !== false
  };
}

/** Wie resolveDesign, fällt bei unerwarteten Werten aber auf das Standard-Design zurück (Webpart bleibt bedienbar). */
export function resolveDesignSafe(input: IDesignSettings | undefined): IResolvedDesign {
  try {
    return resolveDesign(input);
  } catch {
    return resolveDesign(undefined);
  }
}

export interface IResolvedDesign {
  settings: IDesignValues;
  /** CSS-Variablen (--pplf-…) für Root-Element und Fluent-Layer */
  vars: Record<string, string>;
  theme: Theme;
  fontFamily: string;
  /** Seitenhintergrund ist dunkel → Texte direkt auf der Seite hell */
  darkPage: boolean;
  /** Kopfbereich ist dunkel (Bild/Farbe) → Logo/Text weiß */
  darkHeader: boolean;
  headerBase: string;
}

const WHITE = '#FFFFFF';
const TEXT = '#1F1F1F';

/**
 * Gedimmte Textfarbe (z. B. Untertitel): so wenig Deckkraft wie gewünscht, aber so viel wie nötig für 4,5:1.
 * Ergibt eine feste Mischfarbe statt rgba, damit der Kontrast berechenbar bleibt.
 */
function mutedOn(background: string, fg: string, alpha: number): string {
  let a = alpha;
  while (a < 1 && contrast(mix(background, fg, a), background) < 4.5) {
    a = Math.min(1, a + 0.04);
  }
  return mix(background, fg, a);
}

/** Berechnet alle abgeleiteten Farben/Maße aus den Einstellungen. */
export function resolveDesign(input: IDesignSettings | undefined): IResolvedDesign {
  const s = normalizeDesign(input);
  const primary = s.primaryColor;
  const accent = s.accentColor;
  const page = s.pageColor;

  // Buttons/Flächen: Originalfarbe; Text/Links: ggf. abgedunkelt bis WCAG AA auf Weiß
  // Text in Haupt-/Zweitfarbe steht auch auf getönten Flächen (Badges, aktueller Schritt) → gegen diese absichern
  const primaryText = ensureContrast(primary, tint(primary, 0.92), 4.5);
  const accentText = ensureContrast(accent, tint(accent, 0.93), 4.5);
  // Rahmen, Ringe, Häkchen, Schalter: mind. 3:1 auf Weiß
  const primaryStrong = ensureContrast(primary, WHITE, 3);
  const onPrimary = readableOn(primary);
  const onAccent = readableOn(accent);
  const darkPage = readableOn(page) === WHITE;
  const onPage = darkPage ? WHITE : TEXT;
  // Bei eigenem Seitenfoto liegt der Text auf "Seitenfarbe 80 % über Foto" → gegen den ungünstigsten Fall rechnen
  const pagePhoto = typeof s.pageImage === 'string' && !!s.pageImage && s.pageImage.indexOf('preset:') !== 0;
  const pageWorst = pagePhoto ? mix(page, darkPage ? WHITE : '#000000', 0.2) : page;
  const onPageMuted = darkPage ? mutedOn(pageWorst, WHITE, 0.78) : ensureContrast('#5C5C5C', pageWorst, 4.5);

  const headerBase = s.headerStyle === 'hell' ? WHITE : accent;
  const darkHeader = s.headerStyle !== 'hell' && readableOn(headerBase) === WHITE;
  const onHeader = s.headerStyle === 'hell' ? TEXT : readableOn(headerBase);
  // Liegt ein Motiv/Foto unter dem Kopftext, gibt es keine verlässliche Fläche → Untertitel und Reiter in voller Textfarbe
  const headerHasArt = s.headerStyle !== 'hell' && !!s.headerImage;
  const onHeaderMuted = s.headerStyle === 'hell' ? '#4F4F4F'
    : headerHasArt ? onHeader
      : mutedOn(headerBase, onHeader, onHeader === WHITE ? 0.82 : 0.78);

  const radius = Math.round(s.cornerRadius);
  const compact = s.density === 'kompakt';
  // nie "none": der Schatten wird mit anderen Schatten kombiniert (z. B. Markierung des aktiven Abschnitts)
  const shadow = s.cardStyle === 'schatten'
    ? '0 1px 2px rgba(17, 27, 66, 0.06), 0 6px 20px rgba(17, 27, 66, 0.08)'
    : '0 0 0 transparent';
  const cardBorder = s.cardStyle === 'rahmen' ? '#D6D9E0' : (s.cardStyle === 'flach' ? 'transparent' : 'rgba(17, 27, 66, 0.06)');
  const fontFamily = s.fontFamily ? `${s.fontFamily}, ${DEFAULT_FONT_FAMILY}` : DEFAULT_FONT_FAMILY;

  const vars: Record<string, string> = {
    '--pplf-primary': primary,
    '--pplf-primary-hover': shade(primary, 0.1),
    '--pplf-primary-pressed': shade(primary, 0.22),
    '--pplf-on-primary': onPrimary,
    '--pplf-primary-text': primaryText,
    '--pplf-primary-strong': primaryStrong,
    '--pplf-primary-soft': tint(primary, 0.92),
    '--pplf-primary-tint': tint(primary, 0.8),
    '--pplf-accent': accent,
    '--pplf-accent-hover': contrast(accent, WHITE) > 3 ? shade(accent, 0.15) : tint(accent, 0.15),
    '--pplf-on-accent': onAccent,
    '--pplf-accent-text': accentText,
    '--pplf-accent-soft': tint(accent, 0.93),
    '--pplf-accent-tint': tint(accent, 0.82),
    '--pplf-page-bg': page,
    '--pplf-on-page': onPage,
    '--pplf-on-page-muted': onPageMuted,
    '--pplf-header-bg': headerBase,
    '--pplf-on-header': onHeader,
    '--pplf-on-header-muted': onHeaderMuted,
    // Flächen unter den Kopf-Aktionen passend zur Textfarbe (weißer Text → dunkle Fläche, dunkler Text → helle Fläche)
    '--pplf-header-chip-bg': onHeader === WHITE ? 'rgba(0, 0, 0, 0.34)' : 'rgba(255, 255, 255, 0.62)',
    '--pplf-header-chip-border': onHeader === WHITE ? 'rgba(255, 255, 255, 0.4)' : 'rgba(0, 0, 0, 0.22)',
    '--pplf-header-text-shadow': onHeader === WHITE ? '0 1px 3px rgba(0, 0, 0, 0.45)' : 'none',
    '--pplf-header-shade': String(s.headerShade / 100),
    '--pplf-card-bg': WHITE,
    '--pplf-card-border': cardBorder,
    '--pplf-card-shadow': shadow,
    '--pplf-card-shadow-hover': s.cardStyle === 'flach' ? '0 0 0 transparent' : '0 2px 4px rgba(17, 27, 66, 0.08), 0 12px 32px rgba(17, 27, 66, 0.14)',
    '--pplf-radius': `${radius}px`,
    '--pplf-radius-sm': `${Math.min(radius, 4)}px`,
    '--pplf-radius-lg': `${radius === 0 ? 0 : radius + 4}px`,
    '--pplf-pill': radius === 0 ? '0px' : '999px',
    '--pplf-gap': compact ? '16px' : '24px',
    '--pplf-pad': compact ? '18px' : '28px',
    '--pplf-font': fontFamily,
    '--pplf-text': TEXT,
    '--pplf-text-muted': '#5C5C5C',
    '--pplf-line': '#E3E6EC',
    '--pplf-line-page': darkPage ? 'rgba(255, 255, 255, 0.22)' : '#E3E6EC',
    '--pplf-surface': '#F6F7F9',
    '--pplf-success': '#107C10',
    '--pplf-success-soft': '#E7F4E4',
    '--pplf-warning': '#8A4B00',
    '--pplf-warning-soft': '#FFF4CE',
    '--pplf-error': '#A4262C',
    '--pplf-error-soft': '#FDE7E9',
    // Fokusrahmen: in Karten (weiß) immer dunkel; direkt auf einer dunklen Seite weiß
    '--pplf-focus': accentText,
    '--pplf-focus-page': darkPage ? WHITE : accentText
  };

  const theme = createTheme({
    palette: {
      // Fluent färbt damit Auswahlkreise, Fokus, Schalter → kräftige Variante (mind. 3:1); Buttons s. semanticColors
      themePrimary: primaryStrong,
      themeLighterAlt: tint(primary, 0.96),
      themeLighter: tint(primary, 0.84),
      themeLight: tint(primary, 0.7),
      themeTertiary: tint(primary, 0.4),
      themeSecondary: tint(primary, 0.12),
      themeDarkAlt: shade(primary, 0.1),
      themeDark: shade(primary, 0.22),
      themeDarker: shade(primary, 0.45),
      neutralLighterAlt: '#FAFAFB',
      neutralLighter: '#F3F4F6',
      neutralLight: '#E3E6EC',
      neutralQuaternaryAlt: '#DADDE3',
      neutralQuaternary: '#D0D3DA',
      neutralTertiaryAlt: '#C6C9D0',
      neutralTertiary: '#A3A6AD',
      neutralSecondaryAlt: '#82858C',
      neutralSecondary: '#5C5C5C',
      neutralPrimaryAlt: '#3A3A3A',
      neutralPrimary: TEXT,
      neutralDark: '#111111',
      black: '#000000',
      white: WHITE,
      accent: primary
    },
    semanticColors: {
      // Buttons behalten die Originalfarbe; Text in Hauptfarbe wird bei Bedarf abgedunkelt
      primaryButtonBackground: primary,
      primaryButtonBackgroundHovered: shade(primary, 0.1),
      primaryButtonBackgroundPressed: shade(primary, 0.22),
      primaryButtonBorder: primary,
      primaryButtonText: onPrimary,
      primaryButtonTextHovered: onPrimary,
      primaryButtonTextPressed: onPrimary,
      link: primaryText,
      linkHovered: shade(primaryText, 0.2),
      focusBorder: accentText,
      inputFocusBorderAlt: primaryText,
      inputBackgroundChecked: primaryStrong,
      inputBackgroundCheckedHovered: shade(primaryStrong, 0.1),
      inputForegroundChecked: readableOn(primaryStrong),
      inputBorderHovered: '#3A3A3A',
      errorText: '#A4262C',
      messageText: TEXT,
      infoBackground: '#EEF0F4',
      infoIcon: '#5C5C5C',
      warningIcon: '#8A4B00',
      severeWarningBackground: '#FFF4CE',
      severeWarningIcon: '#A4262C',
      messageLink: accentText,
      messageLinkHovered: '#5C5C5C',
      bodyBackground: WHITE
    },
    effects: {
      roundedCorner2: `${Math.min(radius, 4)}px`,
      roundedCorner4: `${Math.min(radius, 8)}px`,
      roundedCorner6: `${Math.min(radius, 12)}px`
    },
    defaultFontStyle: { fontFamily },
    components: {
      // Achtung: Die DefaultButton-Stile gelten in Fluent auch für PrimaryButton → Zustände hier ausdrücklich setzen
      PrimaryButton: {
        styles: {
          root: { borderRadius: `${Math.min(radius, 6)}px`, borderColor: primary, color: onPrimary },
          rootHovered: { backgroundColor: shade(primary, 0.1), borderColor: shade(primary, 0.1), color: onPrimary },
          rootPressed: { backgroundColor: shade(primary, 0.22), borderColor: shade(primary, 0.22), color: onPrimary },
          rootDisabled: { backgroundColor: '#E3E6EC', borderColor: '#E3E6EC', color: '#6B6E75' },
          label: { fontWeight: 600 }
        }
      },
      DefaultButton: {
        styles: {
          root: { borderRadius: `${Math.min(radius, 6)}px`, borderColor: '#A3A6AD' },
          rootHovered: { borderColor: accentText, color: accentText },
          label: { fontWeight: 600 }
        }
      },
      IconButton: {
        styles: {
          root: { color: TEXT },
          rootHovered: { color: primaryText }
        }
      },
      Spinner: {
        styles: {
          label: { color: '#5C5C5C' },
          circle: {
            borderTopColor: accentText,
            borderRightColor: '#E3E6EC',
            borderBottomColor: '#E3E6EC',
            borderLeftColor: '#E3E6EC'
          }
        }
      }
    },
    isInverted: false
  });

  return { settings: s, vars, theme, fontFamily, darkPage, darkHeader, headerBase };
}

/** Begrüßungstext mit Vorname; ohne Vorname wird der Platzhalter samt Komma entfernt ("Servus!") */
export function greetingText(template: string, firstName: string | undefined): string {
  const name = (firstName || '').trim();
  return template
    .replace(/\{vorname\}/gi, name)
    .replace(/,\s*([!.?])/g, '$1')
    .replace(/\s+([!.?,])/g, '$1')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/** Ein gemeinsamer Ton zwischen zwei Farben – z. B. für Verläufe im Kopfbereich */
export function blend(a: string, b: string, t: number): string {
  return mix(a, b, t);
}
