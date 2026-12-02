import * as React from 'react';
import {
  DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner, SpinnerSize, Stack, Text, TextField
} from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment } from '../models/types';
import { skuFromOrganizationType } from '../services/environments';
import { DataverseService } from '../services/DataverseService';
import { errorMessage } from '../services/utils';
import { useLayerProps } from '../design/DesignScope';
import { skuLabel } from './EnvironmentPicker';
import styles from './SolutionTransfer.module.scss';

export interface IAddEnvironmentDialogProps {
  hidden: boolean;
  factory: AadHttpClientFactory;
  onAdded: (env: IEnvironment) => void;
  onDismiss: () => void;
  /** Vorschläge aus der Dataverse Global Discovery (nur beim Öffnen geladen, je Sitzung einmal) */
  loadSuggestions?: () => Promise<{ environments: IEnvironment[]; error?: string }>;
}

/** Normalisiert eine eingegebene Environment-URL auf https://<org>.crm*.dynamics.com. */
export function normalizeEnvironmentUrl(input: string): string | undefined {
  let value = (input || '').trim();
  if (!value) {
    return undefined;
  }
  if (!/^https?:\/\//i.test(value)) {
    value = `https://${value}`;
  }
  try {
    const url = new URL(value);
    const host = url.hostname.toLowerCase();
    if (!/^[a-z0-9-]+\.crm[0-9]*\.dynamics\.com$/.test(host)) {
      return undefined;
    }
    return `https://${host}`;
  } catch {
    return undefined;
  }
}

/**
 * Fallback für Environments, die nicht in der Liste erscheinen (z. B. reiner System Customizer ohne
 * Environment Maker): Der Benutzer gibt die URL ein, das Webpart ermittelt Environment-ID und Namen.
 */
export const AddEnvironmentDialog: React.FC<IAddEnvironmentDialogProps> = ({ hidden, factory, onAdded, onDismiss, loadSuggestions }) => {
  const [url, setUrl] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [touched, setTouched] = React.useState(false);
  const [suggestions, setSuggestions] = React.useState<IEnvironment[]>();
  const [suggestionsError, setSuggestionsError] = React.useState<string>();
  const [filter, setFilter] = React.useState('');
  const layerProps = useLayerProps();
  const runRef = React.useRef(0);
  const loadRef = React.useRef(loadSuggestions);
  loadRef.current = loadSuggestions;

  React.useEffect(() => {
    runRef.current++; // Öffnen/Schließen verwirft eine noch laufende Prüfung
    if (hidden) {
      return undefined;
    }
    setUrl('');
    setError(undefined);
    setBusy(false);
    setTouched(false);
    setFilter('');
    setSuggestions(undefined);
    setSuggestionsError(undefined);
    let cancelled = false;
    if (loadRef.current) {
      loadRef.current()
        .then(r => { if (!cancelled) { setSuggestions(r.environments); setSuggestionsError(r.error); } },
          e => { if (!cancelled) { setSuggestions([]); setSuggestionsError(errorMessage(e)); } });
    }
    return () => { cancelled = true; };
  }, [hidden]);

  const f = filter.trim().toLowerCase();
  const shownSuggestions = (suggestions || []).filter(e => !f ||
    `${e.displayName} ${e.instanceUrl} ${skuLabel(e.sku)}`.toLowerCase().indexOf(f) >= 0);

  const normalized = normalizeEnvironmentUrl(url);

  const add = async (): Promise<void> => {
    if (!normalized) {
      setTouched(true);
      return;
    }
    const run = ++runRef.current;
    setBusy(true);
    setError(undefined);
    try {
      const info = await DataverseService.get(factory, normalized).getOrganizationInfo();
      if (run !== runRef.current) {
        return; // Dialog wurde inzwischen geschlossen oder neu geöffnet
      }
      if (!info.environmentId) {
        throw new Error('Die Environment-ID konnte nicht ermittelt werden.');
      }
      onAdded({
        id: info.environmentId,
        displayName: info.friendlyName,
        // Art aus dem Organisationstyp (unbekannt → wird wie Produktion behandelt)
        sku: skuFromOrganizationType(info.organizationType),
        region: '',
        instanceUrl: normalized,
        isDefault: false,
        isManaged: false
      });
    } catch (e) {
      if (run === runRef.current) {
        setError(`Kein Zugriff auf diese Umgebung oder URL falsch: ${errorMessage(e)}`);
      }
    } finally {
      if (run === runRef.current) {
        setBusy(false);
      }
    }
  };

  return (
    <Dialog
      hidden={hidden}
      onDismiss={onDismiss}
      dialogContentProps={{ type: DialogType.normal, title: 'Umgebung fehlt?' }}
      modalProps={{ layerProps }}
      minWidth={480}
    >
      <Stack tokens={{ childrenGap: 10 }}>
        <Text block>
          In der Liste stehen nur Umgebungen mit Dataverse, in denen du <strong>System Administrator</strong> oder{' '}
          <strong>System Customizer</strong> bist. Fehlt eine (z. B. Rolle über eine Entra-Gruppe, Umgebung aber noch nie
          geöffnet), wähle sie unten aus oder gib ihre URL ein.
        </Text>
        {loadSuggestions && (
          <div>
            <Text variant="small" block styles={{ root: { fontWeight: 600, marginBottom: 4 } }}>
              Weitere Umgebungen, in denen du als Dataverse-Benutzer eingetragen bist
            </Text>
            {suggestions === undefined && <Spinner size={SpinnerSize.small} label="Wird gesucht …" labelPosition="right" />}
            {suggestions !== undefined && suggestions.length === 0 && (
              <Text variant="small" className={styles.muted} block>
                {suggestionsError ? 'Die Suche ist gerade nicht möglich – bitte die URL eingeben.' : 'Keine weiteren Umgebungen gefunden.'}
              </Text>
            )}
            {suggestions !== undefined && suggestions.length > 0 && (
              <Stack tokens={{ childrenGap: 6 }}>
                <Text variant="small" className={styles.muted} block>
                  Hinweis: Eingetragen heißt nicht, dass du dort Rechte hast – in Umgebungen ohne Sicherheitsgruppe ist jeder
                  Benutzer eingetragen. Die Rechte prüft das Webpart nach der Auswahl.
                </Text>
                {suggestions.length > 6 && (
                  <SearchBox placeholder="Umgebung suchen …" value={filter} onChange={(_, v) => setFilter(v || '')} disabled={busy} />
                )}
                <ul className={styles.suggestionList} aria-label="Weitere Umgebungen">
                  {shownSuggestions.slice(0, 100).map(e => (
                    <li key={e.id}>
                      <button type="button" className={styles.suggestionItem} disabled={busy} onClick={() => onAdded(e)}>
                        <span className={styles.suggestionName}>{e.displayName}</span>
                        <span className={styles.suggestionMeta}>{skuLabel(e.sku)} · {e.instanceUrl.replace(/^https:\/\//, '')}</span>
                      </button>
                    </li>
                  ))}
                </ul>
                {shownSuggestions.length === 0 && <Text variant="small" className={styles.muted}>Kein Treffer.</Text>}
                {shownSuggestions.length > 100 && <Text variant="small" className={styles.muted}>Weitere Treffer – bitte Suche verwenden.</Text>}
              </Stack>
            )}
          </div>
        )}
        <Text variant="small" block>
          Die URL bekommst du vom Environment-Admin (Power Platform Admin Center → Umgebung → „Umgebungs-URL“) oder
          aus der Adresszeile einer modellgesteuerten App dieser Umgebung – die komplette Adresse einfügen genügt.
        </Text>
        <TextField
          label="Adresse der Umgebung (URL)"
          placeholder="https://contoso.crm4.dynamics.com"
          value={url}
          disabled={busy}
          onChange={(_, v) => setUrl(v || '')}
          onBlur={() => setTouched(true)}
          errorMessage={touched && url && !normalized ? 'Bitte eine URL der Form https://<name>.crm<n>.dynamics.com eingeben.' : undefined}
          onKeyDown={e => { if (e.key === 'Enter' && normalized && !busy) { add().catch(() => undefined); } }}
        />
        {error && <MessageBar messageBarType={MessageBarType.error} isMultiline>{error}</MessageBar>}
      </Stack>
      <DialogFooter>
        {busy && <Spinner size={SpinnerSize.small} label="Wird geprüft …" labelPosition="right" styles={{ root: { display: 'inline-flex', marginRight: 12 } }} />}
        <PrimaryButton text="Hinzufügen" disabled={!normalized || busy} onClick={() => { add().catch(() => undefined); }} />
        <DefaultButton text="Abbrechen" onClick={onDismiss} disabled={busy} />
      </DialogFooter>
    </Dialog>
  );
};
