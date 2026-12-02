import * as React from 'react';
import { Checkbox, Icon, Link, Stack, Text } from '@fluentui/react';
import { ISolution, ITransferOptions, TransferKind } from '../models/types';
import { jumpTo } from './jump';
import styles from './SolutionTransfer.module.scss';

export interface IImportOptionsProps {
  isObjectMode: boolean;
  kind?: TransferKind;
  options: ITransferOptions;
  setOptions: (o: ITransferOptions) => void;
  running: boolean;
  /** Quell-Solution (bzw. Transfer-Paket) */
  solution?: ISolution;
  /** Ziel gewählt? */
  hasTarget: boolean;
  /** Solution im Ziel (undefined = nicht vorhanden oder noch unbekannt) */
  targetSolution?: ISolution;
  autoManagedHint: boolean;
  /** Connectoren ohne zugeordnete Verbindung im Ziel */
  unboundNames: string[];
  unboundJoined: string;
  /** Anker des Abschnitts „Verbindungen“ */
  connectionsAnchor: string;
  /** „Verschieben“ möglich (nicht verwaltete Solution ohne Tabellen, Inhalt gelesen) – sonst ist die Option ausgeblendet */
  moveAvailable: boolean;
  /** Löschumfang (wird angezeigt, solange „Verschieben“ gewählt ist) */
  movePlanView?: React.ReactNode;
  /** Upgrade-Schutz (wird angezeigt, solange „Als Upgrade importieren“ gewählt ist) */
  upgradeCheckView?: React.ReactNode;
}

/** Rechte Spalte der Optionen: „Import“ (Solution) bzw. „Nach dem Transfer“ (Flow, App, Agent). */
export const ImportOptions: React.FC<IImportOptionsProps> = (props) => {
  const { isObjectMode, kind, options, setOptions, running, targetSolution, autoManagedHint, unboundNames, unboundJoined } = props;
  const target = props.hasTarget;
  return (
    <Stack tokens={{ childrenGap: 10 }}>
      <Text styles={{ root: { fontWeight: 600 } }}>{isObjectMode ? 'Nach dem Transfer' : 'Import'}</Text>
      {autoManagedHint && isObjectMode && (
        <Text variant="small" className={styles.muted}>
          Für Produktionsumgebungen ist nur die schreibgeschützte Version erlaubt – sie wurde automatisch ausgewählt.
        </Text>
      )}
      {isObjectMode && (
        <Checkbox
          label="Änderungen im Transfer-Paket vor dem Export veröffentlichen (empfohlen, z. B. mitgenommene Tabellen)"
          checked={options.publishSolution !== false}
          disabled={running}
          onChange={(_, c) => setOptions({ ...options, publishSolution: !!c })}
        />
      )}
      <Checkbox
        label={isObjectMode
          ? (kind === 'flow' ? 'Flow im Ziel einschalten' : 'Enthaltene Flows im Ziel einschalten')
          : 'Flows und Plug-in-Schritte nach dem Import aktivieren'}
        checked={options.publishWorkflows}
        disabled={running}
        onChange={(_, c) => setOptions({ ...options, publishWorkflows: !!c })}
      />
      {options.publishWorkflows && !!target && unboundNames.length > 0 && (
        <Text variant="small" className={styles.muted} block>
          <Icon iconName="Info" aria-hidden="true" /> Für {unboundJoined} fehlt im Ziel noch eine Verbindung – bis dahin
          {isObjectMode && kind === 'flow' ? ' bleibt der Flow' : ' bleiben betroffene Flows'} nach dem Transfer aus.{' '}
          <Link onClick={() => jumpTo(props.connectionsAnchor)} underline>Zu den Verbindungen</Link>
        </Text>
      )}
      {!isObjectMode && (<>
      <Checkbox
        label="Nicht verwaltete Anpassungen im Ziel überschreiben"
        checked={options.overwriteUnmanaged}
        disabled={running}
        onChange={(_, c) => setOptions({ ...options, overwriteUnmanaged: !!c })}
      />
      <Checkbox
        label="Als Upgrade importieren (im Ziel entfernte Komponenten werden gelöscht)"
        checked={options.upgrade}
        disabled={running || !targetSolution || !targetSolution.ismanaged || !options.managed}
        onChange={(_, c) => setOptions({ ...options, upgrade: !!c })}
      />
      {options.upgrade && props.upgradeCheckView}
      <Checkbox
        label="Backup der Ziel-Solution vor dem Import erstellen"
        checked={options.backupTarget && !!targetSolution && !targetSolution.ismanaged}
        disabled={running || !targetSolution || targetSolution.ismanaged}
        onChange={(_, c) => setOptions({ ...options, backupTarget: !!c })}
      />
      {targetSolution && targetSolution.ismanaged && (
        <Text variant="small" className={styles.muted}>
          Verwaltete Solutions können nicht exportiert werden – ein Backup ist nur bei nicht verwalteten Ziel-Solutions möglich.
          Bewahre die heruntergeladene Datei jedes Transfers als Versionsstand auf.
        </Text>
      )}
      {props.moveAvailable && (<>
      <Checkbox
        label="Verschieben: nach erfolgreichem Import in der Quelle löschen"
        checked={options.deleteSourceAfter === true}
        disabled={running}
        onChange={(_, c) => setOptions({ ...options, deleteSourceAfter: !!c })}
      />
      <Text variant="small" className={styles.muted} styles={{ root: { marginTop: -6 } }}>
        Löscht in der Quelle die Solution samt ihren Flows, Apps, Agents, Verbindungsreferenzen und Umgebungsvariablen sowie
        Verbindungen, die sonst niemand nutzt. Was noch anderswo verwendet wird, bleibt bestehen – das wird vorher angezeigt.
        Schlägt der Import fehl, wird nichts gelöscht.
      </Text>
      {options.deleteSourceAfter && props.movePlanView}
      </>)}
      </>)}
    </Stack>
  );
};
