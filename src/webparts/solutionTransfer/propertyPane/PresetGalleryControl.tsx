import * as React from 'react';
import { DefaultButton, Icon, Label, Link, PrimaryButton, Stack, Text, TextField } from '@fluentui/react';
import {
  DESIGN_PRESETS, type ICustomPreset, type IDesignSettings, presetValuesOf, readCustomPresets, resolveDesign
} from '../design/designSettings';
import { backgroundStyle } from '../design/backgrounds';
import { OebbLogo } from '../design/OebbLogo';

export interface IPresetGalleryControlProps {
  /** Aktuelle Einstellungen (für Vorschau "Angepasst" und zum Speichern) */
  settings: IDesignSettings;
  disabled?: boolean;
  /** Vorlage wählen (setzt designPreset) */
  onChange: (value: string) => void;
  /** Eine andere Eigenschaft setzen (hier: customPresets) */
  onChangeProperty: (property: string, value: unknown) => void;
}

const MAX_CUSTOM = 6;

/** Kleine Vorschau eines Designs: Kopfbereich mit Motiv und Logo, darunter Seite mit drei Karten */
const MiniPreview: React.FC<{ values: IDesignSettings }> = ({ values }) => {
  const d = resolveDesign(values);
  const s = d.settings;
  const light = s.headerStyle === 'hell';
  const art = light ? undefined : backgroundStyle(s.headerImage, { base: d.headerBase, line: '#FFFFFF', accent: s.primaryColor });
  const r = Math.min(s.cornerRadius, 6);
  const card: React.CSSProperties = {
    flex: 1, height: 22, background: '#fff', borderRadius: r,
    border: s.cardStyle === 'rahmen' ? '1px solid #cfd3db' : '1px solid transparent',
    boxShadow: s.cardStyle === 'schatten' ? '0 1px 3px rgba(17,27,66,.18)' : 'none'
  };
  return (
    <span aria-hidden="true" style={{ display: 'block', borderRadius: Math.min(r, 4), overflow: 'hidden', border: '1px solid #e1dfdd' }}>
      <span style={{
        position: 'relative', display: 'flex', alignItems: 'center', gap: 4, height: s.headerSize === 'kompakt' ? 22 : 30, padding: '0 6px',
        background: light ? '#fff' : d.headerBase, boxShadow: light ? `inset 0 2px 0 ${s.primaryColor}` : undefined,
        borderBottom: light ? '1px solid #e1dfdd' : undefined
      }}>
        {art && <span style={{ position: 'absolute', inset: 0, ...art }} />}
        {s.logoMode !== 'aus' && (
          <span style={{ position: 'relative' }}><OebbLogo color={light ? '#E2002A' : '#FFFFFF'} height={8} /></span>
        )}
        <span style={{ position: 'relative', width: 34, height: 4, borderRadius: 2, background: light ? '#1f1f1f' : '#fff', opacity: 0.85 }} />
      </span>
      <span style={{ display: 'flex', gap: 4, padding: 6, background: s.pageColor, ...(backgroundStyle(s.pageImage, { base: s.pageColor, line: d.darkPage ? '#FFFFFF' : s.accentColor, accent: s.primaryColor }) || {}) }}>
        <span style={card}><span style={{ display: 'block', width: 8, height: 8, margin: 3, borderRadius: 2, background: s.primaryColor }} /></span>
        <span style={card} />
        <span style={card} />
      </span>
    </span>
  );
};

/**
 * Auswahl der Design-Vorlagen in den Webpart-Einstellungen (Vorschau-Karten) und Verwaltung eigener Vorlagen:
 * aktuelles Design als neue Vorlage speichern, eigene Vorlage aktualisieren, umbenennen, löschen.
 */
export const PresetGalleryControl: React.FC<IPresetGalleryControlProps> = ({ settings, disabled, onChange, onChangeProperty }) => {
  const customs = readCustomPresets(settings.customPresets);
  const selected = settings.designPreset || 'oebb';
  const base = settings.designBase || 'oebb';
  const [naming, setNaming] = React.useState<'new' | 'rename' | undefined>();
  const [name, setName] = React.useState('');
  const [confirmDelete, setConfirmDelete] = React.useState(false);
  const labelId = React.useId();

  React.useEffect(() => { setNaming(undefined); setConfirmDelete(false); }, [selected]);

  const nameOf = (key: string): string => {
    if (key.indexOf('custom:') === 0) {
      const c = customs.filter(x => `custom:${x.id}` === key)[0];
      return c ? c.name : 'Eigene Vorlage';
    }
    const b = DESIGN_PRESETS[key as keyof typeof DESIGN_PRESETS];
    return b ? b.label : key;
  };

  const save = (list: ICustomPreset[], select?: string): void => {
    onChangeProperty('customPresets', list);
    if (select) {
      onChange(select);
    }
  };

  const newId = (): string => {
    let id = '';
    do {
      id = Math.random().toString(36).replace(/[^a-z0-9]/g, '').substr(0, 8) || 'v';
    } while (customs.some(c => c.id === id));
    return id;
  };

  const commitName = (): void => {
    const n = name.trim().substr(0, 40);
    if (!n) {
      return;
    }
    if (naming === 'new') {
      const id = newId();
      save([...customs, { id, name: n, values: presetValuesOf(settings) }], `custom:${id}`);
    } else if (naming === 'rename') {
      save(customs.map(c => `custom:${c.id}` === selected ? { ...c, name: n } : c));
    }
    setNaming(undefined);
  };

  const card = (key: string, title: string, description: string | undefined, values: IDesignSettings, isCustom: boolean): JSX.Element => {
    const active = selected === key || (selected === 'eigenes' && base === key);
    return (
      <button
        key={key}
        type="button"
        disabled={disabled}
        aria-pressed={selected === key}
        onClick={() => onChange(key)}
        title={description || title}
        style={{
          display: 'flex', flexDirection: 'column', gap: 4, padding: 4, textAlign: 'left', cursor: disabled ? 'default' : 'pointer',
          background: '#fff', border: selected === key ? '2px solid #0078d4' : active ? '2px dashed #0078d4' : '1px solid #c8c6c4',
          margin: selected === key || active ? 0 : 1, minWidth: 0
        }}
      >
        <MiniPreview values={values} />
        <span style={{ display: 'flex', alignItems: 'center', gap: 4, fontSize: 12, fontWeight: 600, color: '#323130' }}>
          {isCustom && <Icon iconName="Contact" aria-hidden="true" style={{ fontSize: 11 }} />}
          <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{title}</span>
        </span>
        {description && <span style={{ fontSize: 11, lineHeight: '14px', color: '#605e5c' }}>{description}</span>}
      </button>
    );
  };

  const selectedCustom = selected.indexOf('custom:') === 0 ? customs.filter(c => `custom:${c.id}` === selected)[0] : undefined;
  const baseCustom = base.indexOf('custom:') === 0 ? customs.filter(c => `custom:${c.id}` === base)[0] : undefined;

  return (
    <Stack tokens={{ childrenGap: 8 }} styles={{ root: { marginBottom: 14 } }}>
      <Label id={labelId} styles={{ root: { paddingBottom: 0 } }}>Design-Vorlage</Label>
      <div role="group" aria-labelledby={labelId} style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
        {Object.keys(DESIGN_PRESETS).map(k => {
          const p = DESIGN_PRESETS[k as keyof typeof DESIGN_PRESETS];
          return card(k, p.label, p.description, p.values, false);
        })}
        {customs.map(c => card(`custom:${c.id}`, c.name, 'Eigene Vorlage', c.values, true))}
      </div>

      {selected === 'eigenes' && (
        <Text variant="small" block styles={{ root: { color: '#323130' } }}>
          <Icon iconName="Edit" aria-hidden="true" /> <strong>Angepasst</strong> – Grundlage: „{nameOf(base)}“
        </Text>
      )}

      {naming ? (
        <Stack tokens={{ childrenGap: 6 }}>
          <TextField
            label={naming === 'new' ? 'Name der neuen Vorlage' : 'Neuer Name'}
            value={name}
            maxLength={40}
            autoFocus
            onChange={(_, v) => setName(v || '')}
            onKeyDown={e => { if (e.key === 'Enter') { commitName(); } }}
          />
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <PrimaryButton text="Speichern" disabled={!name.trim()} onClick={commitName} />
            <DefaultButton text="Abbrechen" onClick={() => setNaming(undefined)} />
          </Stack>
        </Stack>
      ) : (
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          {selected === 'eigenes' && baseCustom && (
            <PrimaryButton
              iconProps={{ iconName: 'Save' }}
              text={`„${baseCustom.name}“ aktualisieren`}
              disabled={disabled}
              onClick={() => save(customs.map(c => c.id === baseCustom.id ? { ...c, values: presetValuesOf(settings) } : c), `custom:${baseCustom.id}`)}
            />
          )}
          {selected === 'eigenes' && (
            <DefaultButton
              iconProps={{ iconName: 'Add' }}
              text="Als neue Vorlage speichern"
              disabled={disabled || customs.length >= MAX_CUSTOM}
              onClick={() => { setName(`${nameOf(base)} – angepasst`.substr(0, 40)); setNaming('new'); }}
            />
          )}
          {selected === 'eigenes' && (
            <Link disabled={disabled} onClick={() => onChange(base)} styles={{ root: { alignSelf: 'center' } }}>Änderungen verwerfen</Link>
          )}
          {selectedCustom && !confirmDelete && (
            <>
              <DefaultButton iconProps={{ iconName: 'Rename' }} text="Umbenennen" disabled={disabled}
                onClick={() => { setName(selectedCustom.name); setNaming('rename'); }} />
              <DefaultButton iconProps={{ iconName: 'Delete' }} text="Löschen" disabled={disabled} onClick={() => setConfirmDelete(true)} />
            </>
          )}
          {selectedCustom && confirmDelete && (
            <>
              <Text variant="small" styles={{ root: { alignSelf: 'center' } }}>„{selectedCustom.name}“ löschen?</Text>
              <PrimaryButton text="Ja, löschen" onClick={() => {
                // Aussehen bleibt erhalten, gilt danach als "Angepasst" (Grundlage ÖBB Standard)
                onChangeProperty('customPresets', customs.filter(c => c.id !== selectedCustom.id));
                onChangeProperty('designBase', 'oebb');
                onChangeProperty('designPreset', 'eigenes');
              }} />
              <DefaultButton text="Abbrechen" onClick={() => setConfirmDelete(false)} />
            </>
          )}
        </Stack>
      )}
      <Text variant="small" block styles={{ root: { color: '#605e5c' } }}>
        {customs.length >= MAX_CUSTOM
          ? `Es sind bereits ${MAX_CUSTOM} eigene Vorlagen gespeichert – lösche eine, um eine neue anzulegen.`
          : 'Vorlage wählen, danach unten alles anpassen. Änderungen kannst du als eigene Vorlage speichern und später bearbeiten.'}
      </Text>
    </Stack>
  );
};
