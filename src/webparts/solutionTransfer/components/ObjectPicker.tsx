import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, Selection, SelectionMode, SearchBox, Stack, Text, Spinner,
  MessageBar, MessageBarType, CheckboxVisibility, Toggle, Link
} from '@fluentui/react';
import { ITransferObject } from '../models/types';
import { DataverseService } from '../services/DataverseService';
import { KIND_LABELS } from '../services/ObjectTransferService';
import { errorMessage, formatDate } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface IObjectPickerProps {
  kind: 'flow' | 'app' | 'agent';
  service: DataverseService;
  environmentId: string;
  selectedId?: string;
  disabled?: boolean;
  onSelect: (obj: ITransferObject | undefined) => void;
}

/**
 * Auswahl eines Flows, einer App oder eines Agents im Quell-Environment.
 * Lädt serverseitig gefiltert (Suche, "nur meine") – auch bei Environments mit sehr vielen Objekten.
 */
export const ObjectPicker: React.FC<IObjectPickerProps> = (props) => {
  const { kind, service, environmentId, selectedId, disabled, onSelect } = props;
  const labels = KIND_LABELS[kind];
  const [search, setSearch] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [onlyMine, setOnlyMine] = React.useState(true);
  const [items, setItems] = React.useState<ITransferObject[]>([]);
  const [more, setMore] = React.useState(false);
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const onSelectRef = React.useRef(onSelect);
  onSelectRef.current = onSelect;

  // Suche erst nach kurzer Tipp-Pause an den Server schicken
  React.useEffect(() => {
    const t = window.setTimeout(() => setQuery(search), 400);
    return () => window.clearTimeout(t);
  }, [search]);

  React.useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(undefined);
    service.listObjects(kind, query, onlyMine)
      .then(r => { if (!cancelled) { setItems(r.items); setMore(r.more); } })
      .catch(e => { if (!cancelled) { setItems([]); setError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [service, kind, query, onlyMine]);

  const selection = React.useMemo(() => new Selection({
    getKey: item => (item as ITransferObject).id,
    onSelectionChanged: () => {
      const sel = selection.getSelection() as ITransferObject[];
      if (sel.length > 0) {
        onSelectRef.current(sel[0]);
      }
    }
  }), []);

  React.useEffect(() => {
    selection.setChangeEvents(false);
    selection.setItems(items as unknown as { key: string }[], false);
    if (selectedId) {
      selection.setKeySelected(selectedId, true, false);
    }
    selection.setChangeEvents(true, true);
  }, [items, selectedId]);

  const columns: IColumn[] = [
    {
      key: 'name', name: 'Name', minWidth: 180, isResizable: true,
      onRender: (o: ITransferObject) => (
        <Stack>
          <Text>{o.name}</Text>
          <Text variant="small" className={styles.muted}>{o.detail}{o.isMine ? ' · gehört dir' : ''}</Text>
        </Stack>
      )
    },
    { key: 'modified', name: 'Zuletzt geändert', minWidth: 110, maxWidth: 140, onRender: (o: ITransferObject) => formatDate(o.modifiedon) }
  ];

  const portalLink = kind === 'flow'
    ? `https://make.powerautomate.com/environments/${encodeURIComponent(environmentId)}/flows`
    : kind === 'app'
      ? `https://make.powerapps.com/environments/${encodeURIComponent(environmentId)}/apps`
      : `https://copilotstudio.microsoft.com/environments/${encodeURIComponent(environmentId)}/bots`;

  return (
    <Stack tokens={{ childrenGap: 8 }}>
      <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 16 }}>
        <SearchBox
          placeholder={`${labels.one} suchen …`}
          value={search}
          disabled={disabled}
          onChange={(_, v) => setSearch(v || '')}
          styles={{ root: { flexGrow: 1, minWidth: 220 } }}
        />
        <Toggle
          inlineLabel
          label="Nur meine"
          checked={onlyMine}
          disabled={disabled}
          onChange={(_, c) => setOnlyMine(!!c)}
          styles={{ root: { margin: 0 } }}
        />
      </Stack>
      {loading && <Spinner label={`${labels.many} werden geladen …`} />}
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {labels.many} konnten nicht geladen werden: {error}
        </MessageBar>
      )}
      {!loading && !error && (
        <>
          <Text variant="small" className={styles.muted}>
            {items.length === 0
              ? `Keine ${labels.many} gefunden.`
              : `${items.length}${more ? '+' : ''} ${labels.many}${more ? ' – bitte Suche verwenden, um weitere zu finden' : ''}`}
          </Text>
          {items.length > 0 && (
            <div className={styles.solutionList} data-is-scrollable="true">
              <DetailsList
                items={items}
                columns={columns}
                selection={selection}
                selectionMode={SelectionMode.single}
                layoutMode={DetailsListLayoutMode.justified}
                checkboxVisibility={CheckboxVisibility.always}
                setKey={`objects-${kind}`}
                compact
                onItemInvoked={(o: ITransferObject) => onSelect(o)}
              />
            </div>
          )}
          {kind !== 'agent' && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline>
              {kind === 'flow'
                ? <>Dein Flow ist nicht in der Liste? Dann liegt er unter „Meine Flows“ außerhalb von Dataverse. Diese Flows
                  werden in einer der nächsten Versionen unterstützt. Bis dahin: Flow im Power-Automate-Portal über
                  „Solutions → Vorhandene hinzufügen → Außerhalb von Dataverse“ in eine Solution aufnehmen.</>
                : <>Deine App ist nicht in der Liste? Dann liegt sie außerhalb von Dataverse. Solche Apps werden in einer der
                  nächsten Versionen unterstützt. Bis dahin: App im Maker-Portal über „Solutions → Vorhandene hinzufügen →
                  Außerhalb von Dataverse“ in eine Solution aufnehmen.</>}
              {' '}<Link href={portalLink} target="_blank" rel="noreferrer" underline>Im Portal öffnen</Link>
            </MessageBar>
          )}
        </>
      )}
    </Stack>
  );
};
