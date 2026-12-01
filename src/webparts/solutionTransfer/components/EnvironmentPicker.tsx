import * as React from 'react';
import { IComboBox, IComboBoxOption, SelectableOptionMenuItemType, VirtualizedComboBox, Stack, Text } from '@fluentui/react';
import { IEnvironment } from '../models/types';
import styles from './SolutionTransfer.module.scss';

export interface IEnvironmentPickerProps {
  label: string;
  environments: IEnvironment[];
  selectedId: string | undefined;
  excludeId?: string;
  disabled?: boolean;
  onChange: (env: IEnvironment | undefined) => void;
}

const SKU_LABELS: Record<string, string> = {
  Production: 'Produktion',
  Sandbox: 'Sandbox',
  Developer: 'Entwickler',
  Trial: 'Testversion',
  Default: 'Standard',
  Teams: 'Teams'
};

export function skuLabel(sku: string): string {
  return SKU_LABELS[sku] || sku;
}

/**
 * Durchsuchbare Environment-Auswahl. Virtualisiert, damit auch ~600 Environments flüssig bleiben.
 * Suche nach Name, Typ, Region oder URL.
 */
export const EnvironmentPicker: React.FC<IEnvironmentPickerProps> = (props) => {
  const { environments, selectedId, excludeId, disabled, label, onChange } = props;
  const [filter, setFilter] = React.useState<string>('');
  const comboRef = React.useRef<IComboBox>(null);

  // Wichtig: Die Optionsliste behält IMMER dieselbe Länge und Reihenfolge – nicht passende Einträge werden nur
  // versteckt (hidden). Ein Verkürzen der Liste während der Eingabe lässt die Fluent-ComboBox abstürzen
  // (veralteter Index in componentDidUpdate).
  const baseList = React.useMemo(() => environments.filter(e => e.id !== excludeId), [environments, excludeId]);
  const options: IComboBoxOption[] = React.useMemo(() => {
    const f = filter.trim().toLowerCase();
    const matches = (e: IEnvironment): boolean => !f ||
      e.displayName.toLowerCase().indexOf(f) >= 0 ||
      e.sku.toLowerCase().indexOf(f) >= 0 ||
      skuLabel(e.sku).toLowerCase().indexOf(f) >= 0 ||
      e.instanceUrl.toLowerCase().indexOf(f) >= 0 ||
      e.region.toLowerCase().indexOf(f) >= 0;
    const list: IComboBoxOption[] = baseList.map(e => ({ key: e.id, text: e.displayName, data: e, hidden: !matches(e) }));
    const anyVisible = list.some(o => !o.hidden);
    return [
      { key: '__none__', text: 'Keine Treffer – „Environment fehlt?“ nutzen', itemType: SelectableOptionMenuItemType.Header, hidden: anyVisible },
      ...list
    ];
  }, [baseList, filter]);

  const selected = environments.find(e => e.id === selectedId);

  return (
    <Stack tokens={{ childrenGap: 4 }}>
      <VirtualizedComboBox
        componentRef={comboRef}
        label={label}
        placeholder={`${baseList.length} Environments – Name, Typ oder URL eingeben …`}
        options={options}
        selectedKey={selectedId || null}
        disabled={disabled}
        allowFreeform={false}
        autoComplete="off"
        useComboBoxAsMenuWidth
        openOnKeyboardFocus
        text={filter || (selected ? selected.displayName : '')}
        onInputValueChange={text => {
          setFilter(text);
          comboRef.current?.focus(true);
        }}
        onChange={(_, option) => {
          setFilter('');
          const env = option ? (option.data as IEnvironment) : undefined;
          onChange(env);
        }}
        onMenuDismissed={() => setFilter('')}
        onRenderOption={option => {
          const env = option?.data as IEnvironment | undefined;
          if (!env) {
            return <span>{option?.text}</span>;
          }
          return (
            <Stack styles={{ root: { padding: '4px 0' } }}>
              <Text>{env.displayName}</Text>
              <Text variant="small" className={styles.muted}>
                {skuLabel(env.sku)} · {env.region} · {env.instanceUrl.replace('https://', '')}
              </Text>
            </Stack>
          );
        }}
        calloutProps={{ calloutMaxHeight: 400 }}
      />
      {selected && (
        <Text variant="small" className={styles.muted}>
          {skuLabel(selected.sku)} · {selected.region} · {selected.instanceUrl}
          {selected.isManaged ? ' · Managed Environment' : ''}
        </Text>
      )}
    </Stack>
  );
};
