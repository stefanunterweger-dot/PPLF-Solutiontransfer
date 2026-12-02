import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, Selection, SelectionMode, SearchBox, Stack, Text, Spinner,
  MessageBar, MessageBarType, IconButton, TooltipHost, CheckboxVisibility
} from '@fluentui/react';
import { ISolution } from '../models/types';
import { formatDate } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface ISolutionPickerProps {
  solutions: ISolution[];
  loading: boolean;
  error?: string;
  selectedId?: string;
  onSelect: (solution: ISolution | undefined) => void;
  onRefresh: () => void;
  /** Muster ausgeblendeter Solutions (Webpart-Einstellung) – für den Hinweis unter der Suche */
  hiddenPatterns?: string[];
  /** Standardumgebung: nur selbst angelegte Solutions */
  ownOnly?: boolean;
}

const columns: IColumn[] = [
  {
    key: 'name', name: 'Anzeigename', minWidth: 160, maxWidth: 300, isResizable: true,
    onRender: (s: ISolution) => (
      <Stack>
        <Text>{s.friendlyname}</Text>
        <Text variant="small" className={styles.muted}>{s.uniquename}</Text>
      </Stack>
    )
  },
  { key: 'version', name: 'Version', fieldName: 'version', minWidth: 70, maxWidth: 90 },
  { key: 'publisher', name: 'Herausgeber', fieldName: 'publisherName', minWidth: 100, maxWidth: 180, isResizable: true },
  { key: 'modified', name: 'Geändert', minWidth: 100, maxWidth: 130, onRender: (s: ISolution) => formatDate(s.modifiedon) }
];

export const SolutionPicker: React.FC<ISolutionPickerProps> = (props) => {
  const { solutions, loading, error, selectedId, onSelect, onRefresh } = props;
  const [search, setSearch] = React.useState('');
  const onSelectRef = React.useRef(onSelect);
  onSelectRef.current = onSelect;

  const filtered = React.useMemo(() => {
    const f = search.trim().toLowerCase();
    if (!f) {
      return solutions;
    }
    return solutions.filter(s =>
      s.friendlyname.toLowerCase().indexOf(f) >= 0 ||
      s.uniquename.toLowerCase().indexOf(f) >= 0 ||
      (s.publisherName || '').toLowerCase().indexOf(f) >= 0);
  }, [solutions, search]);

  const selection = React.useMemo(() => new Selection({
    getKey: (item) => (item as ISolution).solutionid,
    onSelectionChanged: () => {
      const items = selection.getSelection() as ISolution[];
      if (items.length > 0) {
        onSelectRef.current(items[0]);
      }
    }
  }), []);

  // Auswahl nach dem Filtern wiederherstellen
  React.useEffect(() => {
    selection.setChangeEvents(false);
    selection.setItems(filtered as unknown as { key: string }[], false);
    if (selectedId) {
      selection.setKeySelected(selectedId, true, false);
    }
    selection.setChangeEvents(true, true);
  }, [filtered, selectedId]);

  return (
    <Stack tokens={{ childrenGap: 8 }}>
      <Stack horizontal tokens={{ childrenGap: 8 }} verticalAlign="center">
        <SearchBox
          placeholder="Solution suchen (Name, Uniquename, Herausgeber) …"
          value={search}
          onChange={(_, v) => setSearch(v || '')}
          styles={{ root: { flexGrow: 1 } }}
        />
        <TooltipHost content="Solutions neu laden">
          <IconButton iconProps={{ iconName: 'Refresh' }} onClick={onRefresh} disabled={loading} ariaLabel="Neu laden" />
        </TooltipHost>
      </Stack>
      {loading && <Spinner label="Solutions werden geladen …" />}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {!loading && !error && (
        <>
          <Text variant="small" className={styles.muted}>
            {filtered.length} von {solutions.length} nicht verwalteten Solutions (nur diese können exportiert werden)
            {props.ownOnly && <> · <strong>In der Standardumgebung siehst du nur Solutions, die du angelegt hast.</strong></>}
            {props.hiddenPatterns && props.hiddenPatterns.length > 0 && (
              <> · ausgeblendet laut Webpart-Einstellungen: {props.hiddenPatterns.join(', ')}</>
            )}
          </Text>
          <div className={styles.solutionList} data-is-scrollable="true">
            <DetailsList
              items={filtered}
              columns={columns}
              selection={selection}
              selectionMode={SelectionMode.single}
              layoutMode={DetailsListLayoutMode.justified}
              setKey="solutions"
              compact
              checkboxVisibility={CheckboxVisibility.always}
              onItemInvoked={(item: ISolution) => onSelect(item)}
            />
          </div>
        </>
      )}
    </Stack>
  );
};
