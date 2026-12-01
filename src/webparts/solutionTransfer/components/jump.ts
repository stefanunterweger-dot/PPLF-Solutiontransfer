/**
 * Springt zu einem Abschnitt: scrollt hin (sanft, außer bei "Bewegung reduzieren") und setzt den Tastatur-Fokus
 * auf dessen Überschrift, damit Tastatur- und Screenreader-Nutzer dort weiterarbeiten.
 */
export function jumpTo(id: string | undefined): void {
  if (!id) {
    return;
  }
  const el = document.getElementById(id);
  if (!el) {
    return;
  }
  let reduce = false;
  try {
    reduce = !!window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  } catch {
    reduce = false;
  }
  el.scrollIntoView({ behavior: reduce ? 'auto' : 'smooth', block: 'start' });
  const heading = el.querySelector('h3, h4') as HTMLElement | null;
  const target = heading || el;
  if (!target.hasAttribute('tabindex')) {
    target.setAttribute('tabindex', '-1');
  }
  target.focus({ preventScroll: true });
}
