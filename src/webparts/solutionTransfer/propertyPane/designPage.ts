import {
  type IPropertyPanePage,
  PropertyPaneChoiceGroup,
  PropertyPaneDropdown,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { DESIGN_PRESETS, DEFAULT_DESIGN, type IDesignSettings, normalizeDesign, OEBB_NAVY, OEBB_RED } from '../design/designSettings';
import { backgroundStyle, MOTIFS, presetValue } from '../design/backgrounds';
import { PropertyPaneColorField, PropertyPaneHint, PropertyPaneImageField } from './customFields';
import type { IImagePreset } from './ImageFieldControl';
import type { IColorSwatch } from './ColorFieldControl';

/**
 * Seite "Design" der Webpart-Einstellungen. Wird von SharePoint UND von der Vorschau (preview/) verwendet.
 * Texte bewusst direkt auf Deutsch (das Webpart ist deutschsprachig).
 */
export interface IDesignPageContext {
  /** Bild hochladen (Website-Ressourcen); fehlt → nur Adresse eingeben */
  upload?: (file: File, purpose: string) => Promise<string>;
  /** Origin der SharePoint-Website (nur Info; die Prüfung erfolgt in isSafeImageUrl) */
  allowedImageOrigin?: string;
}

/** Diese Eigenschaften gehören zur Design-Vorlage – ändert man eine davon, wird die Vorlage zu "Eigenes" */
export const PRESET_FIELDS: (keyof IDesignSettings)[] = [
  'primaryColor', 'accentColor', 'pageColor', 'pageImage', 'headerStyle', 'headerImage', 'headerShade',
  'headerSize', 'logoMode', 'cornerRadius', 'cardStyle', 'density'
];

/**
 * Reaktion auf eine geänderte Einstellung (gemeinsam für SharePoint und Vorschau):
 * Vorlage gewählt → zugehörige Werte setzen; einzelne Vorlagen-Eigenschaft geändert → Vorlage "Eigenes".
 * Ändert `properties` direkt. Rückgabe: true, wenn die Einstellungsseite neu aufgebaut werden muss.
 */
export function applyDesignChange(properties: IDesignSettings, propertyPath: string, oldValue: unknown, newValue: unknown): boolean {
  const target = properties as unknown as Record<string, unknown>;
  if (propertyPath === 'designPreset') {
    const preset = DESIGN_PRESETS[newValue as keyof typeof DESIGN_PRESETS];
    if (preset) {
      Object.keys(preset.values).forEach(k => { target[k] = (preset.values as Record<string, unknown>)[k]; });
    }
    return true;
  }
  if ((PRESET_FIELDS as string[]).indexOf(propertyPath) >= 0 && oldValue !== newValue && properties.designPreset !== 'eigenes') {
    properties.designPreset = 'eigenes';
    return true;
  }
  return propertyPath === 'logoMode' || propertyPath === 'headerStyle';
}

const BRAND_SWATCHES: IColorSwatch[] = [
  { color: OEBB_RED, label: 'ÖBB-Rot' },
  { color: OEBB_NAVY, label: 'ÖBB-Navy' },
  { color: '#0B1230', label: 'Nachtblau' },
  { color: '#3C4150', label: 'Anthrazit' },
  { color: '#00695C', label: 'Petrol' },
  { color: '#2E7D32', label: 'Grün' },
  { color: '#0057B8', label: 'Blau' },
  { color: '#6B2C91', label: 'Violett' }
];

const PAGE_SWATCHES: IColorSwatch[] = [
  { color: '#F3F4F6', label: 'Hellgrau' },
  { color: '#FFFFFF', label: 'Weiß' },
  { color: '#EEF1F7', label: 'Kühles Grau' },
  { color: '#F7F3EE', label: 'Warmes Grau' },
  { color: '#1A2247', label: 'Nachtblau' },
  { color: OEBB_NAVY, label: 'ÖBB-Navy' },
  { color: '#2B2B2B', label: 'Dunkelgrau' },
  { color: '#0F3D3A', label: 'Dunkelpetrol' }
];

export function buildDesignPage(raw: IDesignSettings, ctx: IDesignPageContext): IPropertyPanePage {
  const s = normalizeDesign(raw);
  // Textfelder bekommen den Rohwert (sonst springt ein geleertes Feld beim Tippen auf den Standard zurück)
  const text = (k: 'subtitle' | 'greeting' | 'welcomeTitle' | 'welcomeText' | 'fontFamily'): string =>
    typeof raw[k] === 'string' ? raw[k] as string : (DEFAULT_DESIGN[k] as string);
  const motifColors = { base: s.headerStyle === 'hell' ? '#FFFFFF' : s.accentColor, line: s.headerStyle === 'hell' ? s.accentColor : '#FFFFFF', accent: s.primaryColor };
  const pageMotifColors = { base: s.pageColor, line: s.accentColor, accent: s.primaryColor };
  const motifPresets = (allowNone: boolean): IImagePreset[] => [
    ...(allowNone ? [{ value: '', label: 'Kein Bild' }] : []),
    ...MOTIFS.map(m => ({ value: presetValue(m.name), label: m.label }))
  ];
  const upload = ctx.upload;

  return {
    header: { description: 'Gestalte das Webpart nach euren Vorgaben. Änderungen siehst du sofort auf der Seite.' },
    displayGroupsAsAccordion: true,
    groups: [
      {
        groupName: 'Vorlage & Farben',
        groupFields: [
          PropertyPaneDropdown('designPreset', {
            label: 'Design-Vorlage',
            options: [
              ...Object.keys(DESIGN_PRESETS).map(k => ({ key: k, text: DESIGN_PRESETS[k as keyof typeof DESIGN_PRESETS].label })),
              { key: 'eigenes', text: 'Eigenes Design (angepasst)' }
            ],
            selectedKey: s.designPreset
          }),
          PropertyPaneHint('designPresetHint', 'Eine Vorlage setzt Farben, Kopfbereich und Karten auf einmal. Danach kannst du alles einzeln anpassen.'),
          PropertyPaneColorField('primaryColor', {
            label: 'Hauptfarbe',
            value: s.primaryColor,
            defaultValue: DEFAULT_DESIGN.primaryColor,
            description: 'Buttons, Markierungen, aktive Schritte.',
            swatches: BRAND_SWATCHES,
            textOn: '#FFFFFF'
          }),
          PropertyPaneColorField('accentColor', {
            label: 'Zweitfarbe',
            value: s.accentColor,
            defaultValue: DEFAULT_DESIGN.accentColor,
            description: 'Kopfbereich, Schritt-Nummern, Überschriften-Akzente.',
            swatches: BRAND_SWATCHES,
            textOn: '#FFFFFF'
          })
        ]
      },
      {
        groupName: 'Logo',
        groupFields: [
          PropertyPaneChoiceGroup('logoMode', {
            label: 'Logo im Kopfbereich',
            options: [
              { key: 'oebb', text: 'ÖBB-Logo', checked: s.logoMode === 'oebb' },
              { key: 'eigenes', text: 'Eigenes Logo', checked: s.logoMode === 'eigenes' },
              { key: 'aus', text: 'Kein Logo', checked: s.logoMode === 'aus' }
            ]
          }),
          ...(s.logoMode === 'eigenes' ? [
            PropertyPaneImageField('logoUrl', {
              label: 'Eigenes Logo',
              value: s.logoUrl,
              presets: [],
              renderPreview: v => ({ ...(backgroundStyle(v, motifColors) || {}), backgroundSize: 'contain', backgroundColor: s.headerStyle === 'hell' ? '#FFFFFF' : s.accentColor }),
              onUpload: upload ? (f: File) => upload(f, 'logo') : undefined,
              uploadHint: 'Am besten PNG mit transparentem Hintergrund, ca. 128 px hoch (für scharfe Darstellung). Wird in „Website-Ressourcen“ gespeichert.'
            })
          ] : []),
          ...(s.logoMode === 'oebb' ? [
            PropertyPaneHint('logoHint', 'Das ÖBB-Logo passt seine Farbe automatisch an: weiß auf dunklem, rot auf hellem Kopfbereich.')
          ] : [])
        ]
      },
      {
        groupName: 'Kopfbereich',
        groupFields: [
          PropertyPaneDropdown('headerStyle', {
            label: 'Stil',
            options: [
              { key: 'bild', text: 'Banner mit Bild oder Motiv' },
              { key: 'farbe', text: 'Farbfläche (Zweitfarbe)' },
              { key: 'hell', text: 'Hell und schlicht' }
            ],
            selectedKey: s.headerStyle
          }),
          ...(s.headerStyle !== 'hell' ? [
            PropertyPaneImageField('headerImage', {
              label: s.headerStyle === 'bild' ? 'Bild oder Motiv' : 'Motiv auf der Farbfläche',
              value: s.headerImage,
              presets: motifPresets(true),
              renderPreview: v => ({ backgroundColor: motifColors.base, ...(backgroundStyle(v, motifColors) || {}) }),
              onUpload: upload ? (f: File) => upload(f, 'kopfbereich') : undefined,
              uploadHint: 'Eigenes Foto, z. B. ein Railjet: Querformat, mind. 1600 px breit. Wird in „Website-Ressourcen“ gespeichert.'
            }),
            PropertyPaneSlider('headerShade', {
              label: 'Abdunkelung des Bildes (für gut lesbaren Text)',
              min: 0, max: 90, step: 5, value: s.headerShade, showValue: true
            })
          ] : []),
          PropertyPaneDropdown('headerSize', {
            label: 'Höhe',
            options: [
              { key: 'kompakt', text: 'Kompakt' },
              { key: 'normal', text: 'Normal' },
              { key: 'gross', text: 'Groß (Bühne)' }
            ],
            selectedKey: s.headerSize
          }),
          PropertyPaneTextField('greeting', {
            label: 'Begrüßung',
            value: text('greeting'),
            description: '{vorname} wird durch den Vornamen ersetzt. Leer lassen = keine Begrüßung.'
          }),
          PropertyPaneTextField('subtitle', { label: 'Untertitel', value: text('subtitle'), multiline: true, rows: 2 })
        ]
      },
      {
        groupName: 'Seite & Karten',
        groupFields: [
          PropertyPaneColorField('pageColor', {
            label: 'Seitenhintergrund',
            value: s.pageColor,
            defaultValue: DEFAULT_DESIGN.pageColor,
            description: 'Fläche hinter den Karten. Bei dunkler Farbe werden Texte darauf automatisch hell.',
            swatches: PAGE_SWATCHES
          }),
          PropertyPaneImageField('pageImage', {
            label: 'Hintergrundbild der Seite',
            value: s.pageImage,
            presets: motifPresets(true),
            renderPreview: v => ({ backgroundColor: s.pageColor, ...(backgroundStyle(v, pageMotifColors) || {}) }),
            onUpload: upload ? (f: File) => upload(f, 'hintergrund') : undefined,
            uploadHint: 'Das Bild liegt hinter den Karten. Ruhige Motive wirken am besten.'
          }),
          PropertyPaneDropdown('cardStyle', {
            label: 'Karten',
            options: [
              { key: 'schatten', text: 'Mit Schatten (schwebend)' },
              { key: 'rahmen', text: 'Mit Rahmen' },
              { key: 'flach', text: 'Flach' }
            ],
            selectedKey: s.cardStyle
          }),
          PropertyPaneSlider('cornerRadius', { label: 'Ecken-Rundung (px)', min: 0, max: 16, step: 1, value: s.cornerRadius, showValue: true }),
          PropertyPaneDropdown('density', {
            label: 'Abstände',
            options: [{ key: 'normal', text: 'Großzügig' }, { key: 'kompakt', text: 'Kompakt' }],
            selectedKey: s.density
          }),
          PropertyPaneToggle('showStepper', { label: 'Fortschritts-Anzeige (Gleis) anzeigen', checked: s.showStepper, onText: 'An', offText: 'Aus' }),
          PropertyPaneTextField('fontFamily', {
            label: 'Schriftart (optional)',
            value: text('fontFamily'),
            placeholder: 'Standard: Frutiger Next → Segoe UI',
            description: 'Nur Schriften, die auf den Geräten installiert oder im Intranet geladen sind.'
          })
        ]
      },
      {
        groupName: 'Startseite',
        groupFields: [
          PropertyPaneTextField('welcomeTitle', {
            label: 'Überschrift',
            value: text('welcomeTitle'),
            placeholder: DEFAULT_DESIGN.welcomeTitle,
            description: 'Leer = Standardtext'
          }),
          PropertyPaneChoiceGroup('tileStyle', {
            label: 'Kacheln',
            options: [
              { key: 'bild', text: 'Mit Illustration', checked: s.tileStyle === 'bild' },
              { key: 'symbol', text: 'Mit Symbol (schlichter)', checked: s.tileStyle === 'symbol' }
            ]
          }),
          PropertyPaneTextField('welcomeText', { label: 'Einleitung', value: text('welcomeText'), multiline: true, rows: 3 })
        ]
      }
    ]
  };
}
