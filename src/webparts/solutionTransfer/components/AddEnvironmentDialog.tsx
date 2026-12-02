import * as React from 'react';
import {
  DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, Stack, Text, TextField
} from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment } from '../models/types';
import { skuFromOrganizationType } from '../services/environments';
import { DataverseService } from '../services/DataverseService';
import { errorMessage } from '../services/utils';
import { useLayerProps } from '../design/DesignScope';

export interface IAddEnvironmentDialogProps {
  hidden: boolean;
  factory: AadHttpClientFactory;
  onAdded: (env: IEnvironment) => void;
  onDismiss: () => void;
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
export const AddEnvironmentDialog: React.FC<IAddEnvironmentDialogProps> = ({ hidden, factory, onAdded, onDismiss }) => {
  const [url, setUrl] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [touched, setTouched] = React.useState(false);
  const layerProps = useLayerProps();
  const runRef = React.useRef(0);

  React.useEffect(() => {
    runRef.current++; // Öffnen/Schließen verwirft eine noch laufende Prüfung
    if (!hidden) {
      setUrl('');
      setError(undefined);
      setBusy(false);
      setTouched(false);
    }
  }, [hidden]);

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
          In der Liste erscheinen sicher die Umgebungen, in denen du <strong>Environment Maker</strong> oder System
          Administrator bist. Fehlt eine Umgebung (z. B. weil du dort nur <strong>System Customizer</strong> bist),
          gib hier ihre URL ein.
        </Text>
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
