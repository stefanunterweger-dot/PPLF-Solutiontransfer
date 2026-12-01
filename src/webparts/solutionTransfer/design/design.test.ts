/// <reference types="jest" />
import { contrast, ensureContrast, normalizeHex, parseHex, readableOn } from './color';
import { backgroundStyle, cssUrl, isSafeImageUrl, motifOf, presetValue } from './backgrounds';
import { greetingText, normalizeDesign, resolveDesign } from './designSettings';
import { scopeClassFor, scopeCss } from './DesignScope';

describe('Farben', () => {
  it('liest Hex-Farben und fällt bei ungültigen Werten auf den Standard zurück', () => {
    expect(parseHex('#e2002a')).toEqual({ r: 226, g: 0, b: 42 });
    expect(parseHex('E02')).toEqual({ r: 238, g: 0, b: 34 });
    expect(normalizeHex('red; background:url(x)', '#E2002A')).toBe('#E2002A');
    expect(normalizeHex('#abc', '#000000')).toBe('#AABBCC');
  });

  it('berechnet Kontraste nach WCAG', () => {
    expect(Math.round(contrast('#FFFFFF', '#000000'))).toBe(21);
    expect(readableOn('#E2002A')).toBe('#FFFFFF');
    expect(readableOn('#FFD100')).not.toBe('#FFFFFF');
  });

  it('dunkelt zu helle Hauptfarben für Text ab (mind. 4,5:1 auf Weiß)', () => {
    expect(contrast(ensureContrast('#FFD100', '#FFFFFF'), '#FFFFFF')).toBeGreaterThanOrEqual(4.5);
    expect(ensureContrast('#111B42', '#FFFFFF')).toBe('#111B42');
  });
});

describe('Bild-Adressen (landen in CSS)', () => {
  const HOST = 'contoso.sharepoint.com';

  it('erlaubt nur Bilddateien aus dem eigenen SharePoint-Mandanten', () => {
    expect(isSafeImageUrl('https://contoso.sharepoint.com/sites/a/SiteAssets/bild.jpg', HOST)).toBe(true);
    expect(isSafeImageUrl('https://contoso-my.sharepoint.com/personal/x/Documents/foto.png', HOST)).toBe(true);
    expect(isSafeImageUrl('/sites/a/SiteAssets/bild.jpg', HOST)).toBe(true);
    expect(isSafeImageUrl('/sites/a/SiteAssets/bild.webp?width=800', HOST)).toBe(true);
    // fremder Mandant, fremde Server, unsichere Schemata
    expect(isSafeImageUrl('https://attacker.sharepoint.com/sites/x/p.png', HOST)).toBe(false);
    expect(isSafeImageUrl('https://evil.example/a.png', HOST)).toBe(false);
    expect(isSafeImageUrl('https://contoso.sharepoint.com@evil.example/a.png', HOST)).toBe(false);
    expect(isSafeImageUrl('http://contoso.sharepoint.com/a.png', HOST)).toBe(false);
    expect(isSafeImageUrl('//evil.example/a.png', HOST)).toBe(false);
    // eslint-disable-next-line no-script-url
    expect(isSafeImageUrl('javascript:alert(1)', HOST)).toBe(false);
    expect(isSafeImageUrl('data:image/svg+xml,<svg/>', HOST)).toBe(false);
    // nur Bilder, keine SharePoint-Seiten oder Schnittstellen
    expect(isSafeImageUrl('/_layouts/15/SignOut.aspx', HOST)).toBe(false);
    expect(isSafeImageUrl('/_api/web/currentuser', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/_api/x.png', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/SitePages/Home.aspx', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/doc.txt', HOST)).toBe(false);
    // Umgehungsversuche per Kodierung oder ../
    expect(isSafeImageUrl('/sites/a/../_layouts/15/x.png', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/%5Flayouts/15/x.png', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/x%252F_api.png', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/SiteAssets/Mein%20Bild.png', HOST)).toBe(true);
    // Steuerzeichen, Klammern, keine Zeichenkette
    expect(isSafeImageUrl('/sites/a/b.png\n}', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/b<script>.png', HOST)).toBe(false);
    expect(isSafeImageUrl('/sites/a/b\\c.png', HOST)).toBe(false);
    expect(isSafeImageUrl(42, HOST)).toBe(false);
  });

  it('maskiert Anführungszeichen, Klammern und Leerzeichen', () => {
    const css = cssUrl('https://a/b c(1)".png');
    expect(css).toBe('url("https://a/b%20c%281%29%22.png")');
  });

  it('lässt keinen CSS-Ausbruch über eine Bild-Adresse zu', () => {
    const colors = { base: '#000000', line: '#FFFFFF', accent: '#E2002A' };
    expect(backgroundStyle('/sites/a/x.png") ; } body { display:none', colors)).toBeUndefined();
    const style = backgroundStyle('/sites/a/x") ; }.png', colors);
    const img = String(style && style.backgroundImage);
    expect(img.indexOf('url("')).toBe(0);
    expect(img.slice(5, -2)).not.toMatch(/["'()]/);
  });

  it('erkennt nur eingebaute Motive als Vorlage', () => {
    expect(motifOf(presetValue('gleise'))).toBe('gleise');
    expect(motifOf('preset:unbekannt')).toBeUndefined();
    expect(motifOf('https://a/b.png')).toBeUndefined();
    expect(motifOf(7)).toBeUndefined();
  });
});

describe('Design-Einstellungen', () => {
  it('bereinigt die Schriftart (landet in CSS)', () => {
    const d = normalizeDesign({ fontFamily: 'Arial; } body { display:none } /*' });
    expect(d.fontFamily).not.toMatch(/[;{}/*]/);
    // einzelne Anführungszeichen dürfen keinen CSS-String öffnen
    expect(normalizeDesign({ fontFamily: 'Frutiger Next", O\'Sans, sans-serif' }).fontFamily).toBe('"Frutiger Next", "OSans", sans-serif');
  });

  it('begrenzt Zahlen und ersetzt ungültige Auswahlwerte', () => {
    const d = normalizeDesign({ cornerRadius: 999, headerShade: -5, headerStyle: 'xyz' as never, primaryColor: 'nope' });
    expect(d.cornerRadius).toBe(16);
    expect(d.headerShade).toBe(0);
    expect(d.headerStyle).toBe('bild');
    expect(d.primaryColor).toBe('#E2002A');
  });

  it('übersteht Werte, die keine Zeichenketten sind (z. B. aus bearbeitetem Seiten-JSON)', () => {
    const odd = { welcomeTitle: 1, fontFamily: ['Arial'], primaryColor: 5, pageImage: {}, greeting: null } as unknown as Parameters<typeof normalizeDesign>[0];
    const d = normalizeDesign(odd);
    expect(d.welcomeTitle).toBe('Was möchtest du übertragen?');
    expect(d.fontFamily).toBe('');
    expect(d.primaryColor).toBe('#E2002A');
    expect(resolveDesign(odd).vars['--pplf-primary']).toBe('#E2002A');
  });

  it('liefert für ältere Webparts ohne Design-Einstellungen das ÖBB-Design', () => {
    const r = resolveDesign(undefined);
    expect(r.vars['--pplf-primary']).toBe('#E2002A');
    expect(r.vars['--pplf-accent']).toBe('#111B42');
    expect(r.settings.logoMode).toBe('oebb');
  });

  it('erzeugt keine CSS-Sonderzeichen in den Variablen', () => {
    const r = resolveDesign({ fontFamily: '"Frutiger"}; x', primaryColor: '#FFD100' });
    Object.keys(r.vars).forEach(k => {
      expect(r.vars[k]).not.toMatch(/[{};<>]/);
    });
  });

  it('hält gedimmten Kopftext auch bei mittelhellen Zweitfarben lesbar (≥ 4,5:1)', () => {
    ['#00A3E0', '#FF8C00', '#7FBA00', '#00B7C3', '#0078D4', '#111B42'].forEach(accent => {
      const r = resolveDesign({ headerStyle: 'farbe', headerImage: '', accentColor: accent });
      expect(contrast(r.vars['--pplf-on-header-muted'], r.vars['--pplf-header-bg'])).toBeGreaterThanOrEqual(4.5);
    });
    // Mit Motiv: volle Textfarbe
    const m = resolveDesign({ headerStyle: 'farbe', headerImage: 'preset:tempo', accentColor: '#0057B8' });
    expect(m.vars['--pplf-on-header-muted']).toBe(m.vars['--pplf-on-header']);
  });

  it('setzt den Vornamen in die Begrüßung ein', () => {
    expect(greetingText('Servus, {vorname}!', 'Stefan')).toBe('Servus, Stefan!');
    expect(greetingText('Servus, {vorname}!', undefined)).toBe('Servus!');
    expect(greetingText('Hallo {vorname}, schön dass du da bist.', '')).toBe('Hallo, schön dass du da bist.');
  });

  it('bildet eine gültige CSS-Klasse für die Variablen', () => {
    expect(scopeClassFor('a1b2-c3"}x')).toBe('pplf-scope-a1b2-c3x');
    expect(scopeCss('pplf-scope-x', { '--pplf-primary': '#E2002A' })).toBe('.pplf-scope-x{--pplf-primary:#E2002A;}');
  });
});
