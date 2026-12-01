import { createTheme, type Theme } from '@fluentui/react/lib/Theme';

/**
 * ÖBB-Corporate-Design für das Webpart.
 *
 * Belegte Werte (oebb.at-CSS, Design-Tokens des ÖBB-Ticketshops, Verweise auf das ÖBB-CD-Manual):
 *   ÖBB-Rot #E2002A · Fläche #F5F5F5 · Linien #E4E4E4 · Sekundärtext #666666 · Textgrau #464646 · Navy #111B42
 *   CTA-Buttons eckig, rot gefüllt mit weißem fetten Text, Hover invertiert (weiß, roter Text/Rahmen);
 *   Links rot unterstrichen, Hover grau; Hausschrift Frutiger Next.
 * Abgeleitet (nicht ÖBB-belegt): Rot-Abstufungen für Hover/Pressed (Fluent-Farbalgorithmus).
 *
 * Das Theme wird NUR über den ThemeProvider im Webpart angewendet (kein loadTheme → die restliche
 * SharePoint-Seite bleibt unverändert). Dialoge/Callouts erben es über den React-Context.
 *
 * Die gleichen Werte stehen als SCSS-Variablen in components/SolutionTransfer.module.scss
 * (dort zur Compile-Zeit aufgelöst, damit sie auch in Dialog-/Callout-Portalen wirken) – bei Änderungen beide anpassen.
 */
export const OEBB = {
  red: '#E2002A',
  redHover: '#CC0025',
  redPressed: '#AC0020',
  navy: '#111B42',
  text: '#222222',
  textStrong: '#464646',
  textSecondary: '#666666',
  surface: '#F5F5F5',
  line: '#E4E4E4',
  white: '#FFFFFF',
  error: '#A4262C',
  warning: '#8A4B00',
  noticeBackground: '#FFF4CE'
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
    themePrimary: OEBB.red,
    themeLighterAlt: '#fef4f6',
    themeLighter: '#fbd2da',
    themeLight: '#f7adba',
    themeTertiary: '#ee5f79',
    themeSecondary: '#e61c41',
    themeDarkAlt: OEBB.redHover,
    themeDark: OEBB.redPressed,
    themeDarker: '#7f0017',

    neutralLighterAlt: '#fafafa',
    neutralLighter: OEBB.surface,
    neutralLight: OEBB.line,
    neutralQuaternaryAlt: '#dadada',
    neutralQuaternary: '#d0d0d0',
    neutralTertiaryAlt: '#c8c8c8',
    neutralTertiary: '#a6a6a6',
    neutralSecondaryAlt: '#858585',
    neutralSecondary: OEBB.textSecondary,
    neutralPrimaryAlt: '#3b3b3b',
    neutralPrimary: OEBB.text,
    neutralDark: '#111111',
    black: '#000000',
    white: OEBB.white,
    accent: OEBB.red
  },
  semanticColors: {
    link: OEBB.red,
    linkHovered: OEBB.textSecondary,
    focusBorder: OEBB.navy,
    inputFocusBorderAlt: OEBB.red,
    // Fehler bewusst NICHT im Markenrot, damit sie unterscheidbar bleiben
    errorText: OEBB.error,

    // Meldungen (MessageBar): ÖBB-Neutraltöne statt Fluent-Warmgrau/Lachs/Orange
    messageText: OEBB.text,
    infoBackground: OEBB.line,
    infoIcon: OEBB.textSecondary,
    warningIcon: OEBB.warning,
    severeWarningBackground: OEBB.noticeBackground,
    severeWarningIcon: OEBB.error,
    // Links in Meldungen: Navy statt Rot (kein Rot auf Grün/Gelb, Kontrast > 12:1)
    messageLink: OEBB.navy,
    messageLinkHovered: OEBB.textSecondary
  },
  effects: {
    // ÖBB-Buttons, Eingabefelder und Dialoge sind eckig
    roundedCorner2: '0px',
    roundedCorner4: '0px',
    roundedCorner6: '0px'
  },
  defaultFontStyle: { fontFamily: OEBB_FONT_FAMILY },
  components: {
    // ÖBB-CTA (oebb.at): rot gefüllt, weißer fetter Text; Hover/Active invertiert, Rahmen bleibt rot
    PrimaryButton: {
      styles: {
        label: { fontWeight: 700 },
        rootHovered: { backgroundColor: OEBB.white, color: OEBB.red, borderColor: OEBB.red },
        rootPressed: { backgroundColor: OEBB.white, color: OEBB.redPressed, borderColor: OEBB.redPressed }
      }
    },
    // Aktions-Icons dunkel, Rot nur beim Hover (Rot bleibt CTA, Links und Auswahl vorbehalten)
    IconButton: {
      styles: {
        root: { color: OEBB.text },
        rootHovered: { color: OEBB.red }
      }
    },
    // Ladeanzeige: Navy-Bogen auf ÖBB-Linienfarbe, Text grau (kein Rosa, kein roter "Fehler"-Text)
    Spinner: {
      styles: {
        label: { color: OEBB.textSecondary },
        circle: {
          borderTopColor: OEBB.navy,
          borderRightColor: OEBB.line,
          borderBottomColor: OEBB.line,
          borderLeftColor: OEBB.line
        }
      }
    }
  },
  isInverted: false
});
