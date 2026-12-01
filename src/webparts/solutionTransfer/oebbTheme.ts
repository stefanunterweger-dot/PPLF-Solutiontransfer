import { createTheme, type Theme } from '@fluentui/react/lib/Theme';

/**
 * ÖBB-Corporate-Design für das Webpart.
 *
 * Belegte Werte (oebb.at-CSS, ÖBB-Ticketshop-Design-Tokens, Verweise auf das ÖBB-CD-Manual):
 *   ÖBB-Rot #E2002A · Fläche #F5F5F5 · Linien #E4E4E4 · Sekundärtext #666666 · Navy #111B42
 *   Buttons eckig, Links rot unterstrichen (Hover grau), Hausschrift Frutiger Next.
 * Abgeleitet (nicht ÖBB-belegt): Rot-Abstufungen für Hover/Pressed (Fluent-Farbalgorithmus).
 *
 * Das Theme wird NUR über den ThemeProvider im Webpart angewendet (kein loadTheme → die restliche
 * SharePoint-Seite bleibt unverändert). Dialoge/Callouts erben es über den React-Context.
 */
export const OEBB = {
  red: '#E2002A',
  redHover: '#CC0025',
  redPressed: '#AC0020',
  navy: '#111B42',
  text: '#222222',
  textSecondary: '#666666',
  surface: '#F5F5F5',
  line: '#E4E4E4',
  white: '#FFFFFF',
  error: '#A4262C',
  success: '#247D24'
};

/**
 * Hausschrift: Frutiger Next ist lizenzpflichtig und wird NICHT mitgeliefert.
 * Ist sie auf den ÖBB-Clients installiert bzw. im Intranet als Webfont geladen, wird sie verwendet,
 * sonst Segoe UI (SharePoint-Standard) bzw. Arial (offizieller Fallback von oebb.at).
 */
export const OEBB_FONT_FAMILY =
  '"Frutiger Next", "FrutigerNext", "Frutiger Next LT W1G", "Frutiger Next LT W06", "FrutigerNextRegular", ' +
  '"Segoe UI", "Segoe UI Web (West European)", -apple-system, BlinkMacSystemFont, Roboto, Arial, Helvetica, sans-serif';

export const oebbTheme: Theme = createTheme({
  palette: {
    themePrimary: '#e2002a',
    themeLighterAlt: '#fef4f6',
    themeLighter: '#fbd2da',
    themeLight: '#f7adba',
    themeTertiary: '#ee5f79',
    themeSecondary: '#e61c41',
    themeDarkAlt: '#cc0025',
    themeDark: '#ac0020',
    themeDarker: '#7f0017',

    neutralLighterAlt: '#fafafa',
    neutralLighter: '#f5f5f5',
    neutralLight: '#e4e4e4',
    neutralQuaternaryAlt: '#dadada',
    neutralQuaternary: '#d0d0d0',
    neutralTertiaryAlt: '#c8c8c8',
    neutralTertiary: '#a6a6a6',
    neutralSecondaryAlt: '#858585',
    neutralSecondary: '#666666',
    neutralPrimaryAlt: '#3b3b3b',
    neutralPrimary: '#222222',
    neutralDark: '#111111',
    black: '#000000',
    white: '#ffffff',
    accent: '#e2002a'
  },
  semanticColors: {
    link: '#e2002a',
    linkHovered: '#666666',
    focusBorder: '#111b42',
    inputFocusBorderAlt: '#e2002a',
    // Fehler bewusst NICHT im Markenrot, damit sie unterscheidbar bleiben
    errorText: '#a4262c'
  },
  effects: {
    // ÖBB-Buttons, Eingabefelder und Dialoge sind eckig
    roundedCorner2: '0px',
    roundedCorner4: '0px',
    roundedCorner6: '0px'
  },
  defaultFontStyle: { fontFamily: OEBB_FONT_FAMILY },
  components: {
    // Lade-Texte neutral grau statt rot (Rot ist für Aktionen/Akzente reserviert)
    Spinner: { styles: { label: { color: '#666666' } } }
  },
  isInverted: false
});
