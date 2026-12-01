import * as React from 'react';
import { IComboBox, IComboBoxOption, VirtualizedComboBox, Stack, Text } from '@fluentui/react';
import { IEnvironment } from '../models/types';
import styles from './SolutionTransfer.module.scss';

export interface IEnvironmentPickerProps {
  label: string;
  environments: IEnvironment[];
  selectedId: string | undefined;
  excludeId?: string;
  disabled?: boolean;
  /** Environments, in denen die Rechteprüfung "kein Zugriff" ergeben hat (ausgegraut, am Ende der Liste) */
  noAccessIds?: Set<string>;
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
  const { environments, selectedId, excludeId, disabled, label, noAccessIds, onChange } = props;
  const noAccess = (id: string): boolean => !!noAccessIds && noAccessIds.has(id.toLowerCase());
  const [filter, setFilter] = React.useState<string>('');
  const comboRef = React.useRef<IComboBox>(null);

  // Gefilterte Liste + allowFreeInput: Fluent berechnet den Pending-Index bei geänderten Optionen über
  // _processInputChangeWithFreeform neu (kein veralteter Index in componentDidUpdate). „hidden“-Optionen gehen nicht:
  // Fluent memoisiert Optionen ohne hidden, und _getNextSelectableIndex läuft bei versteckten Rand-Optionen endlos.
  // Environments ohne Zugriff (geprüft) ans Ende – Reihenfolge sonst unverändert (alphabetisch)
  const baseList = React.useMemo(() => {
    const list = environments.filter(e => e.id !== excludeId);
    return [...list.filter(e => !noAccess(e.id)), ...list.filter(e => noAccess(e.id))];
  }, [environments, excludeId, noAccessIds]);
  const options: IComboBoxOption[] = React.useMemo(() => {
    const f = filter.trim().toLowerCase();
    return baseList
      .filter(e => !f ||
        e.displayName.toLowerCase().indexOf(f) >= 0 ||
        e.sku.toLowerCase().indexOf(f) >= 0 ||
        skuLabel(e.sku).toLowerCase().indexOf(f) >= 0 ||
        e.instanceUrl.toLowerCase().indexOf(f) >= 0 ||
        e.region.toLowerCase().indexOf(f) >= 0)
      .map(e => ({ key: e.id, text: e.displayName, data: e }));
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
        allowFreeInput
        autoComplete="off"
        onRenderLowerContent={() => options.length === 0
          ? <Text variant="small" className={styles.muted} styles={{ root: { display: 'block', padding: '8px 12px' } }}>Keine Treffer – „Environment fehlt?“ nutzen</Text>
          : null}
        useComboBoxAsMenuWidth
        openOnKeyboardFocus
        text={filter || (selected ? selected.displayName : '')}
        onInputValueChange={text => {
          setFilter(text);
          comboRef.current?.focus(true);
        }}
        onChange={(_, option) => {
          setFilter('');
          // Freitext ohne Treffer (Enter) ändert die Auswahl nicht
          if (option && option.data) {
            onChange(option.data as IEnvironment);
          }
        }}
        onMenuDismissed={() => setFilter('')}
        onRenderOption={option => {
          const env = option?.data as IEnvironment | undefined;
          if (!env) {
            return <span>{option?.text}</span>;
          }
          const blocked = noAccess(env.id);
          return (
            <Stack styles={{ root: { padding: '4px 0', opacity: blocked ? 0.6 : 1 } }}>
              <Text>
                {env.displayName}
                {blocked && <span className={styles.noAccessTag}> · kein Zugriff</span>}
              </Text>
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
          {noAccess(selected.id) && <span className={styles.noAccessTag}> · kein Zugriff</span>}
        </Text>
      )}
    </Stack>
  );
};
