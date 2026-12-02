import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, Selection, SelectionMode, SearchBox, Stack, Text, Spinner,
  MessageBar, MessageBarType, CheckboxVisibility, Toggle, Link, IconButton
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
  /** Standardumgebung: nur eigene Objekte, ohne Umschalter */
  forceOnlyMine?: boolean;
}

/**
 * Auswahl eines Flows, einer App oder eines Agents im Quell-Environment.
 * Lädt serverseitig gefiltert (Suche, "nur meine") – auch bei Environments mit sehr vielen Objekten.
 */
export const ObjectPicker: React.FC<IObjectPickerProps> = (props) => {
  const { kind, service, environmentId, selectedId, disabled, onSelect, forceOnlyMine } = props;
  const labels = KIND_LABELS[kind];
  const [search, setSearch] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [onlyMineChoice, setOnlyMine] = React.useState(true);
  const onlyMine = forceOnlyMine || onlyMineChoice;
  const [items, setItems] = React.useState<ITransferObject[]>([]);
  const [more, setMore] = React.useState(false);
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [reload, setReload] = React.useState(0);
  const onSelectRef = React.useRef(onSelect);
  onSelectRef.current = onSelect;

  // Suche erst nach einer Tipp-Pause (600 ms) und ab 2 Zeichen auslösen. Liegt die Liste schon vollständig vor,
  // filtert der Dienst im Browser – dann entsteht gar kein Aufruf.
  React.useEffect(() => {
    // Bei genau einem Zeichen: kein Serveraufruf – die ungefilterte Liste wird unten im Browser gefiltert
    const t = window.setTimeout(() => setQuery(search.trim().length === 1 ? '' : search), 600);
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
  }, [service, kind, query, onlyMine, reload]);

  // Ein einzelnes Zeichen nur im Browser filtern (passt so immer zum Suchfeld)
  const one = search.trim().length === 1 ? search.trim().toLowerCase() : '';
  const shown = React.useMemo(() => one ? items.filter(i => i.name.toLowerCase().indexOf(one) >= 0) : items, [items, one]);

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
    selection.setItems(shown as unknown as { key: string }[], false);
    if (selectedId && shown.some(i => i.id === selectedId)) {
      selection.setKeySelected(selectedId, true, false);
    }
    selection.setChangeEvents(true, true);
  }, [shown, selectedId, disabled]);

  const columns: IColumn[] = [
    {
      key: 'name', name: 'Name', minWidth: 140, isResizable: true, isMultiline: true,
      onRender: (o: ITransferObject) => (
        <Stack>
          <Text>{o.name}</Text>
          <Text variant="small" className={styles.muted}>{o.detail}{o.isMine ? ' · gehört dir' : ''}</Text>
        </Stack>
      )
    },
    { key: 'modified', name: 'Geändert', minWidth: 118, maxWidth: 150, onRender: (o: ITransferObject) => formatDate(o.modifiedon) }
  ];

  const portalLink = kind === 'flow'
    ? `https://make.powerautomate.com/environments/${encodeURIComponent(environmentId)}/flows`
    : kind === 'app'
      ? `https://make.powerapps.com/environments/${encodeURIComponent(environmentId)}/apps`
      : `https://copilotstudio.microsoft.com/environments/${encodeURIComponent(environmentId)}/bots`;

  return (
    <Stack tokens={{ childrenGap: 8 }}>
      <div className={styles.pickerBar}>
        <SearchBox
          placeholder={`${labels.one} suchen …`}
          value={search}
          disabled={disabled}
          onChange={(_, v) => setSearch(v || '')}
          styles={{ root: { flexGrow: 1, minWidth: 220 } }}
        />
        {!forceOnlyMine && (
          <Toggle
            inlineLabel
            label="Nur von mir erstellte"
            checked={onlyMine}
            disabled={disabled}
            onChange={(_, c) => setOnlyMine(!!c)}
            styles={{ root: { margin: 0 } }}
          />
        )}
        <IconButton
          iconProps={{ iconName: 'Refresh' }}
          title="Liste neu laden"
          ariaLabel={`${labels.many} neu laden`}
          disabled={disabled || loading}
          onClick={() => { service.invalidateObjectLists(); setReload(r => r + 1); }}
        />
      </div>
      {loading && <Spinner label={`${labels.many} werden geladen …`} />}
      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {labels.many} konnten nicht geladen werden: {error}
        </MessageBar>
      )}
      {!loading && !error && (
        <>
          <Text variant="small" className={styles.muted}>
            {shown.length === 0
              ? `Keine ${labels.many} gefunden.`
              : `${shown.length}${more ? '+' : ''} ${labels.many}${more ? ' – bitte Suche verwenden, um weitere zu finden' : ''}`}
          </Text>
          {shown.length > 0 && (
            <div className={styles.solutionList} data-is-scrollable="true" aria-disabled={disabled}
              style={disabled ? { pointerEvents: 'none', opacity: 0.7 } : undefined}>
              <DetailsList
                items={shown}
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
          {forceOnlyMine && (
            <Text variant="small" className={styles.muted} block>
              In der Standardumgebung siehst du nur {labels.many}, die dir gehören.
            </Text>
          )}
          {kind !== 'agent' && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline>
              {kind === 'flow'
                ? <><strong>Dein Flow fehlt?</strong> {forceOnlyMine ? '1. In der Standardumgebung erscheinen nur Flows, die dir gehören. ' : '1. Schalte „Nur von mir erstellte“ aus – dann siehst du auch Flows, die andere mit dir geteilt haben. '}2. Fehlt er immer noch, wurde er außerhalb einer Lösung erstellt (in Power
                  Automate unter „Meine Flows“). Solche Flows kann das Webpart bald übertragen. Bis dahin kannst du ihn selbst
                  in eine Lösung holen: in Power Automate links „Lösungen“ → Lösung öffnen → „Vorhandene hinzufügen“ →
                  „Automatisierung“ → „Cloud-Flow“ → „Außerhalb von Dataverse“.</>
                : <><strong>Deine App fehlt?</strong> {forceOnlyMine ? '1. In der Standardumgebung erscheinen nur Apps, die dir gehören. ' : '1. Schalte „Nur von mir erstellte“ aus – dann siehst du auch Apps, die andere mit dir geteilt haben. '}2. Fehlt sie immer noch, wurde sie außerhalb einer Lösung erstellt. Solche Apps
                  kann das Webpart bald übertragen. Bis dahin kannst du sie selbst in eine Lösung holen: in Power Apps links
                  „Lösungen“ → Lösung öffnen → „Vorhandene hinzufügen“ → „App“ → „Canvas-App“ → „Außerhalb von Dataverse“.</>}
              {' '}<Link href={portalLink} target="_blank" rel="noreferrer" underline>Im Portal öffnen</Link>
            </MessageBar>
          )}
        </>
      )}
    </Stack>
  );
};
