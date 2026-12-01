import * as React from 'react';
import { DefaultButton, Icon, Label, Link, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack, Text, TextField } from '@fluentui/react';
import { isCustomImage, isSafeImageUrl } from '../design/backgrounds';

export interface IImagePreset {
  /** Gespeicherter Wert, z. B. "preset:gleise" oder "" für "kein Bild" */
  value: string;
  label: string;
}

export interface IImageFieldControlProps {
  label: string;
  /** "" = kein Bild, "preset:<name>" = eingebautes Motiv, sonst eine Bild-Adresse */
  value: string | undefined;
  presets: IImagePreset[];
  description?: string;
  /** Vorschau-Hintergrund (CSS) für eine Kachel */
  renderPreview: (value: string) => React.CSSProperties;
  /** Lädt eine Datei hoch und liefert ihre Adresse (fehlt → kein Upload-Knopf) */
  onUpload?: (file: File) => Promise<string>;
  uploadHint?: string;
  disabled?: boolean;
  onChange: (value: string) => void;
}

const CUSTOM = '__custom__';
// Große Fotos werden vor dem Upload automatisch verkleinert (AssetService) – das Limit schützt nur vor Riesen-Dateien
const MAX_BYTES = 20 * 1024 * 1024;
const ACCEPT = '.png,.jpg,.jpeg,.webp,.gif';

/**
 * Bildauswahl für die Webpart-Einstellungen: eingebaute Motive als Kacheln, eigenes Bild per Adresse
 * oder per Upload (in die Website-Ressourcen der aktuellen Website).
 */
export const ImageFieldControl: React.FC<IImageFieldControlProps> = (props) => {
  const { label, value, presets, description, renderPreview, onUpload, uploadHint, disabled, onChange } = props;
  const v = value || '';
  const custom = isCustomImage(v);
  const [showCustom, setShowCustom] = React.useState(custom);
  const [url, setUrl] = React.useState(custom ? v : '');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const fileRef = React.useRef<HTMLInputElement>(null);
  const groupId = React.useId();

  // Zustand in beide Richtungen am gespeicherten Wert ausrichten (z. B. nach Wahl einer Design-Vorlage).
  // Hängt nur an v: ein Klick auf "Eigenes Bild" ohne Wertänderung bleibt offen.
  React.useEffect(() => {
    const custom = isCustomImage(v);
    setShowCustom(custom);
    setUrl(custom ? v : '');
    setError(undefined);
  }, [v]);

  const tile = (key: string, text: string, selected: boolean, onClick: () => void, style: React.CSSProperties, icon?: string): JSX.Element => (
    <button
      key={key}
      type="button"
      aria-pressed={selected}
      disabled={disabled}
      onClick={onClick}
      title={text}
      style={{
        display: 'flex', flexDirection: 'column', alignItems: 'stretch', gap: 4, padding: 3, width: 84,
        background: '#fff', cursor: disabled ? 'default' : 'pointer', textAlign: 'left',
        border: selected ? '2px solid #0078d4' : '1px solid #c8c6c4', margin: selected ? 0 : 1
      }}
    >
      <span
        aria-hidden="true"
        style={{
          display: 'flex', alignItems: 'center', justifyContent: 'center', height: 46,
          backgroundColor: '#f3f2f1', backgroundSize: 'cover', backgroundPosition: 'center', ...style
        }}
      >
        {icon && <Icon iconName={icon} style={{ fontSize: 18, color: '#605e5c' }} />}
      </span>
      <span style={{ fontSize: 11, lineHeight: '14px', color: '#323130', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
        {text}
      </span>
    </button>
  );

  const applyUrl = (): void => {
    const u = url.trim();
    if (!u || u === v) {
      return;
    }
    if (!isSafeImageUrl(u)) {
      setError('Bitte ein Bild aus SharePoint verwenden (https://…sharepoint.com/… oder /sites/…) – oder hochladen. Bilder von fremden Servern sind aus Datenschutzgründen nicht erlaubt.');
      return;
    }
    setError(undefined);
    onChange(u);
  };

  const upload = (file: File | undefined): void => {
    if (!file || !onUpload) {
      return;
    }
    if (!/\.(png|jpe?g|webp|gif)$/i.test(file.name)) {
      setError('Bitte ein Bild im Format PNG, JPG, WEBP oder GIF wählen.');
      return;
    }
    if (file.size > MAX_BYTES) {
      setError('Das Bild ist größer als 20 MB. Bitte vorher verkleinern (für Kopfbereiche reichen ca. 2400 px Breite).');
      return;
    }
    setBusy(true);
    setError(undefined);
    onUpload(file)
      .then(u => { setUrl(u); onChange(u); })
      .catch((e: Error) => setError(`Hochladen fehlgeschlagen: ${e && e.message ? e.message : String(e)}`))
      .then(() => setBusy(false), () => undefined);
  };

  return (
    <Stack tokens={{ childrenGap: 6 }} styles={{ root: { marginBottom: 12 } }}>
      <Label id={groupId} disabled={disabled} styles={{ root: { paddingBottom: 0 } }}>{label}</Label>
      <div role="group" aria-labelledby={groupId} style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
        {presets.map(p => tile(p.value || 'none', p.label, !showCustom && v === p.value, () => { setShowCustom(false); setError(undefined); onChange(p.value); },
          p.value ? renderPreview(p.value) : {}, p.value ? undefined : 'Blocked2'))}
        {tile(CUSTOM, 'Eigenes Bild', showCustom, () => setShowCustom(true),
          custom ? renderPreview(v) : {}, custom ? undefined : 'Photo2Add')}
      </div>
      {showCustom && (
        <Stack tokens={{ childrenGap: 6 }}>
          <Stack horizontal verticalAlign="end" tokens={{ childrenGap: 6 }}>
            <TextField
              label="Bild-Adresse"
              value={url}
              disabled={disabled || busy}
              placeholder="https://…/bild.jpg"
              styles={{ root: { flexGrow: 1 } }}
              onChange={(_, t) => setUrl(t || '')}
              onBlur={applyUrl}
              onKeyDown={e => { if (e.key === 'Enter') { applyUrl(); } }}
            />
          </Stack>
          {onUpload && (
            <Stack horizontal verticalAlign="center" wrap tokens={{ childrenGap: 8 }}>
              <DefaultButton
                iconProps={{ iconName: 'Upload' }}
                text="Bild hochladen …"
                disabled={disabled || busy}
                onClick={() => fileRef.current && fileRef.current.click()}
              />
              {busy && <Spinner size={SpinnerSize.small} label="Wird hochgeladen …" labelPosition="right" />}
              <input
                ref={fileRef}
                type="file"
                accept={ACCEPT}
                style={{ display: 'none' }}
                onChange={e => { upload(e.target.files ? e.target.files[0] : undefined); e.target.value = ''; }}
              />
            </Stack>
          )}
          {uploadHint && <Text variant="small" styles={{ root: { color: '#605e5c' } }} block>{uploadHint}</Text>}
          {custom && (
            <Link onClick={() => { setShowCustom(false); setUrl(''); onChange(presets.length > 0 ? presets[0].value : ''); }}>
              Eigenes Bild entfernen
            </Link>
          )}
        </Stack>
      )}
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>{error}</MessageBar>}
      {description && <Text variant="small" styles={{ root: { color: '#605e5c' } }} block>{description}</Text>}
    </Stack>
  );
};
