/**
 * Gezieltes Veröffentlichen (Dataverse-Aktion PublishXml): nur die Teile EINER Solution veröffentlichen –
 * statt „Alle Anpassungen veröffentlichen“, das auch halbfertige Änderungen anderer Personen veröffentlicht.
 * Reine Funktionen ohne SPFx-Abhängigkeit (mit Jest testbar).
 */

export interface IPublishTargets {
  /** logische Tabellennamen (z. B. account, pplf_urlaub) – deckt auch Spalten, Formulare, Ansichten und Diagramme der Tabelle ab */
  entities: string[];
  /** IDs von Webressourcen */
  webresources: string[];
  /** Namen globaler Auswahlen (Optionssätze) */
  optionsets: string[];
  /** IDs modellgesteuerter Apps (appmoduleid) */
  appmodules: string[];
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const NAME = /^[A-Za-z0-9_]{1,128}$/;

function unique(list: string[], valid: RegExp): string[] {
  const seen: Record<string, boolean> = {};
  return list.filter(v => {
    const k = (v || '').toLowerCase();
    if (!valid.test(v || '') || seen[k]) {
      return false;
    }
    seen[k] = true;
    return true;
  });
}

/** Bereinigte Ziele (nur gültige Namen/IDs, ohne Doppelte) – so kann nichts das XML verändern. */
export function cleanPublishTargets(t: IPublishTargets): IPublishTargets {
  return {
    entities: unique(t.entities, NAME).map(e => e.toLowerCase()),
    webresources: unique(t.webresources, GUID),
    optionsets: unique(t.optionsets, NAME),
    appmodules: unique(t.appmodules, GUID)
  };
}

export function hasPublishTargets(t: IPublishTargets): boolean {
  return t.entities.length + t.webresources.length + t.optionsets.length + t.appmodules.length > 0;
}

/**
 * ParameterXml für PublishXml. `minimal` = nur Tabellen und Webressourcen (die in Microsofts Beispielen
 * dokumentierten Abschnitte) – Rückfall, falls die Umgebung weitere Abschnitte nicht annimmt.
 */
export function buildPublishXml(targets: IPublishTargets, minimal: boolean = false): string {
  const t = cleanPublishTargets(targets);
  const section = (outer: string, inner: string, values: string[], wrap: (v: string) => string = v => v): string =>
    values.length ? `<${outer}>${values.map(v => `<${inner}>${wrap(v)}</${inner}>`).join('')}</${outer}>` : '';
  return '<importexportxml>' +
    section('entities', 'entity', t.entities) +
    section('webresources', 'webresource', t.webresources, v => `{${v}}`) +
    (minimal ? '' : section('optionsets', 'optionset', t.optionsets) + section('appmodules', 'appmodule', t.appmodules, v => `{${v}}`)) +
    '</importexportxml>';
}
