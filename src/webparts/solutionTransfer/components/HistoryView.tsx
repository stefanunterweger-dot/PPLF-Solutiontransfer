import * as React from 'react';
import {
  DefaultButton, DetailsList, DetailsListLayoutMode, IColumn, Icon, MessageBar, MessageBarType, SearchBox, SelectionMode, Spinner,
  Stack, Text, IconButton
} from '@fluentui/react';
import { IHistoryEntry } from '../models/types';
import { LogService } from '../services/LogService';
import { errorMessage, formatDate, formatDuration } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface IHistoryViewProps {
  logService: LogService;
  listId: string;
  refreshToken: number;
  /** SharePoint-ID der angemeldeten Person – nur eigene Einträge laden (Website-Verwalter: alle) */
  authorId?: number;
}

const KIND_META: Record<string, { icon: string; label: string }> = {
  solution: { icon: 'Package', label: 'Solution' },
  flow: { icon: 'Flow', label: 'Cloud-Flow' },
  app: { icon: 'AppIconDefault', label: 'Canvas-App' },
  agent: { icon: 'Robot', label: 'Agent' }
};

function statusClass(status: string): string {
  return status === 'Fehlgeschlagen' ? styles.pillError : status === 'Nur Export' ? styles.pillNeutral : styles.pillOk;
}

const columns: IColumn[] = [
  {
    key: 'status', name: 'Status', minWidth: 140, maxWidth: 150,
    onRender: (e: IHistoryEntry) => (
      <span className={`${styles.statusPill} ${statusClass(e.status)}`}>
        <Icon
          iconName={e.status === 'Fehlgeschlagen' ? 'StatusErrorFull' : e.status === 'Nur Export' ? 'Download' : 'CompletedSolid'}
          aria-hidden="true"
        />
        {e.status || 'unbekannt'}
      </span>
    )
  },
  { key: 'created', name: 'Zeitpunkt', minWidth: 110, maxWidth: 130, onRender: (e: IHistoryEntry) => formatDate(e.created) },
  {
    key: 'what', name: 'Was', minWidth: 220, maxWidth: 320, isResizable: true, isMultiline: true,
    onRender: (e: IHistoryEntry) => {
      const k = KIND_META[e.kind || 'solution'];
      return (
        <div className={styles.historyWhat}>
          <span className={styles.historyKind} aria-hidden="true"><Icon iconName={k.icon} /></span>
          <Stack>
            <Text>{e.title}</Text>
            <Text variant="small" className={styles.muted}>
              {k.label}{e.kind && e.kind !== 'solution' ? '' : ` · ${e.solutionName}`} · {e.version}{e.managed ? ' · verwaltet' : ''}
            </Text>
          </Stack>
        </div>
      );
    }
  },
  {
    key: 'route', name: 'Von → Nach', minWidth: 180, maxWidth: 300, isResizable: true, isMultiline: true,
    onRender: (e: IHistoryEntry) => <Text>{e.sourceEnv} <span className={styles.muted}>→</span> {e.targetEnv}</Text>
  },
  { key: 'author', name: 'Ausgeführt von', fieldName: 'author', minWidth: 120, maxWidth: 170, isResizable: true, isMultiline: true },
  { key: 'duration', name: 'Dauer', minWidth: 60, maxWidth: 80, onRender: (e: IHistoryEntry) => formatDuration(e.durationSec) },
  {
    key: 'message', name: 'Meldung', minWidth: 220, isResizable: true, isMultiline: true,
    onRender: (e: IHistoryEntry) => <Text variant="small">{e.message}</Text>
  }
];

export const HistoryView: React.FC<IHistoryViewProps> = ({ logService, listId, refreshToken, authorId }) => {
  const [items, setItems] = React.useState<IHistoryEntry[]>([]);
  const [more, setMore] = React.useState(false);
  const [loading, setLoading] = React.useState(false);
  const [loadingMore, setLoadingMore] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [moreError, setMoreError] = React.useState<string>();
  const [search, setSearch] = React.useState('');
  const [reload, setReload] = React.useState(0);
  // Generation des Ladevorgangs – nachgeladene Seiten eines älteren Stands werden verworfen
  const genRef = React.useRef(0);

  // Gleicher Stand (kein neuer Transfer, kein „Neu laden“) → zwischengespeichertes Ergebnis, kein Aufruf
  React.useEffect(() => {
    if (!listId) {
      return;
    }
    let cancelled = false;
    genRef.current++;
    setLoading(true);
    setError(undefined);
    setMoreError(undefined);
    logService.getHistory(listId, { top: 50, authorId, cacheToken: String(refreshToken) })
      .then(r => { if (!cancelled) { setItems(r.items); setMore(r.more); } })
      .catch(e => { if (!cancelled) { setError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [listId, refreshToken, reload, authorId]);

  const loadMore = (): void => {
    const last = items[items.length - 1];
    if (!last || loadingMore) {
      return;
    }
    const gen = genRef.current;
    setLoadingMore(true);
    setMoreError(undefined);
    logService.getHistory(listId, { top: 50, authorId, beforeId: last.id })
      .then(r => { if (gen === genRef.current) { setItems(prev => prev.concat(r.items)); setMore(r.more); } })
      .catch(e => { if (gen === genRef.current) { setMoreError(errorMessage(e)); } })
      .then(() => setLoadingMore(false), () => undefined);
  };

  if (!listId) {
    return (
      <div className={styles.card}>
        <h3 className={styles.cardTitle}>Transfer-Verlauf</h3>
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          Kein Protokoll konfiguriert. Lege die Liste mit <code>scripts/New-PowerPlatformTransferLogList.ps1</code> an
          und wähle sie in den Webpart-Einstellungen unter „Protokoll-Liste“ aus.
        </MessageBar>
      </div>
    );
  }

  const f = search.trim().toLowerCase();
  const filtered = !f ? items : items.filter(i =>
    `${i.title} ${i.solutionName} ${i.sourceEnv} ${i.targetEnv} ${i.author} ${i.status} ${KIND_META[i.kind || 'solution'].label}`.toLowerCase().indexOf(f) >= 0);

  return (
    <div className={styles.card}>
      <div className={styles.cardHead}>
        <h3 className={styles.cardTitle}>Transfer-Verlauf</h3>
        <div className={styles.cardHeadRight}>
          <IconButton iconProps={{ iconName: 'Refresh' }} title="Neu laden" ariaLabel="Verlauf neu laden" onClick={() => { logService.clearHistoryCache(); setReload(r => r + 1); }} />
        </div>
      </div>
      <Stack tokens={{ childrenGap: 8 }}>
        <SearchBox placeholder="Verlauf durchsuchen …" value={search} onChange={(_, v) => setSearch(v || '')} />
        {loading && <Spinner label="Verlauf wird geladen …" />}
        {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
        {!loading && !error && (
          <>
            <Text variant="small" className={styles.muted}>
              {filtered.length} von {items.length}{more ? '+' : ''} Transfers ·{' '}
              {authorId !== undefined ? 'Du siehst deine eigenen Transfers.' : 'Angezeigt werden alle Transfers, für die du Leserechte hast.'}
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
            {moreError && <MessageBar messageBarType={MessageBarType.warning}>Ältere Transfers konnten nicht geladen werden: {moreError}</MessageBar>}
            {more && (
              <DefaultButton text={loadingMore ? 'Wird geladen …' : 'Ältere Transfers laden'} iconProps={{ iconName: 'ChevronDown' }}
                disabled={loadingMore} onClick={loadMore} styles={{ root: { alignSelf: 'flex-start' } }} />
            )}
          </>
        )}
      </Stack>
    </div>
  );
};
