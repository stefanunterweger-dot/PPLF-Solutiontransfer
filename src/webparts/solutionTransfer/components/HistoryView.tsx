import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, Icon, MessageBar, MessageBarType, SearchBox, SelectionMode, Spinner,
  Stack, Text, TooltipHost, IconButton
} from '@fluentui/react';
import { IHistoryEntry } from '../models/types';
import { LogService } from '../services/LogService';
import { errorMessage, formatDate, formatDuration } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface IHistoryViewProps {
  logService: LogService;
  listId: string;
  refreshToken: number;
}

const columns: IColumn[] = [
  {
    key: 'status', name: 'Status', isIconOnly: true, minWidth: 20, maxWidth: 20,
    onRender: (e: IHistoryEntry) => (
      <TooltipHost content={e.status} setAriaDescribedBy={false}>
        <Icon
          iconName={e.status === 'Fehlgeschlagen' ? 'StatusErrorFull' : e.status === 'Nur Export' ? 'Download' : 'CompletedSolid'}
          ariaLabel={e.status || 'Status unbekannt'}
          className={e.status === 'Fehlgeschlagen' ? styles.error : styles.done}
        />
      </TooltipHost>
    )
  },
  { key: 'created', name: 'Zeitpunkt', minWidth: 110, maxWidth: 130, onRender: (e: IHistoryEntry) => formatDate(e.created) },
  {
    key: 'solution', name: 'Solution', minWidth: 150, maxWidth: 260, isResizable: true,
    onRender: (e: IHistoryEntry) => (
      <Stack>
        <Text>{e.title}</Text>
        <Text variant="small" className={styles.muted}>{e.solutionName} · {e.version}{e.managed ? ' · verwaltet' : ''}</Text>
      </Stack>
    )
  },
  {
    key: 'route', name: 'Quelle → Ziel', minWidth: 180, maxWidth: 320, isResizable: true,
    onRender: (e: IHistoryEntry) => <Text>{e.sourceEnv} → {e.targetEnv}</Text>
  },
  { key: 'author', name: 'Ausgeführt von', fieldName: 'author', minWidth: 110, maxWidth: 180, isResizable: true },
  { key: 'duration', name: 'Dauer', minWidth: 60, maxWidth: 80, onRender: (e: IHistoryEntry) => formatDuration(e.durationSec) },
  {
    key: 'message', name: 'Meldung', minWidth: 200, isResizable: true, isMultiline: true,
    onRender: (e: IHistoryEntry) => <Text variant="small">{e.message}</Text>
  }
];

export const HistoryView: React.FC<IHistoryViewProps> = ({ logService, listId, refreshToken }) => {
  const [items, setItems] = React.useState<IHistoryEntry[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [search, setSearch] = React.useState('');
  const [reload, setReload] = React.useState(0);

  React.useEffect(() => {
    if (!listId) {
      return;
    }
    let cancelled = false;
    setLoading(true);
    setError(undefined);
    logService.getHistory(listId, 200)
      .then(r => { if (!cancelled) { setItems(r); } })
      .catch(e => { if (!cancelled) { setError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [listId, refreshToken, reload]);

  if (!listId) {
    return (
      <div className={styles.card}>
        <h3 className={styles.cardTitle}>Transfer-Verlauf</h3>
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          Kein Protokoll konfiguriert. Lege die Liste mit <code>scripts/New-SolutionTransferLogList.ps1</code> an
          und wähle sie in den Webpart-Einstellungen unter „Protokoll-Liste“ aus.
        </MessageBar>
      </div>
    );
  }

  const f = search.trim().toLowerCase();
  const filtered = !f ? items : items.filter(i =>
    `${i.title} ${i.solutionName} ${i.sourceEnv} ${i.targetEnv} ${i.author} ${i.status}`.toLowerCase().indexOf(f) >= 0);

  return (
    <div className={styles.card}>
      <Stack horizontal horizontalAlign="space-between" verticalAlign="start">
        <h3 className={styles.cardTitle}>Transfer-Verlauf</h3>
        <IconButton iconProps={{ iconName: 'Refresh' }} title="Neu laden" ariaLabel="Verlauf neu laden" onClick={() => setReload(r => r + 1)} />
      </Stack>
      <Stack tokens={{ childrenGap: 8 }}>
        <SearchBox placeholder="Verlauf durchsuchen …" value={search} onChange={(_, v) => setSearch(v || '')} />
        {loading && <Spinner label="Verlauf wird geladen …" />}
        {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
        {!loading && !error && (
          <>
            <Text variant="small" className={styles.muted}>
              {filtered.length} von {items.length} Transfers · Du siehst deine eigenen Transfers (Site-Besitzer sehen alle).
            </Text>
            <div className={styles.tableFrame}>
              <DetailsList
                items={filtered}
                columns={columns}
                selectionMode={SelectionMode.none}
                layoutMode={DetailsListLayoutMode.justified}
                compact
              />
            </div>
          </>
        )}
      </Stack>
    </div>
  );
};
