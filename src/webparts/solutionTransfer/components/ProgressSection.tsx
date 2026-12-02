import * as React from 'react';
import { DefaultButton, Icon, Link, MessageBar, MessageBarType, ProgressIndicator, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { ILogLine, INextStep, ISolutionFile, ITransferStep } from '../models/types';
import { downloadBase64, fileSizeFromBase64 } from '../services/utils';
import { ICleanupReport } from '../services/movePlan';
import { CleanupReportView } from './MovePlanView';
import styles from './SolutionTransfer.module.scss';

export interface IProgressSectionProps {
  steps: ITransferStep[];
  log: ILogLine[];
  running: boolean;
  result?: { succeeded: boolean; message: string; warning?: boolean };
  exportFile?: ISolutionFile;
  backupFile?: ISolutionFile;
  /** „Verschieben“: bearbeitbare Sicherung aus der Quelle (bei verwaltetem Export) */
  sourceBackupFile?: ISolutionFile;
  /** „Verschieben“: Bericht, was in der Quelle gelöscht wurde und was bleibt */
  cleanup?: ICleanupReport;
  targetSolutionsUrl?: string;
  /** Checkliste "Jetzt noch erledigen" nach erfolgreichem Transfer */
  nextSteps?: INextStep[];
}

function stepIcon(step: ITransferStep): JSX.Element {
  switch (step.status) {
    case 'running': return <Spinner size={SpinnerSize.small} ariaLabel="läuft" ariaLive="off" />;
    case 'done': return <Icon iconName="CompletedSolid" ariaLabel="erledigt" className={styles.done} />;
    case 'error': return <Icon iconName="StatusErrorFull" ariaLabel="Fehler" className={styles.error} />;
    case 'skipped': return <Icon iconName="Blocked2" ariaLabel="übersprungen" className={styles.info} />;
    default: return <Icon iconName="CircleRing" ariaLabel="ausstehend" className={styles.info} />;
  }
}

const LEVEL_CLASS: Record<ILogLine['level'], string> = {
  info: styles.info,
  warning: styles.warning,
  error: styles.error,
  success: styles.done
};

/** Schweregrad zusätzlich als Text (nicht nur über Farbe, WCAG 1.4.1). */
const LEVEL_LABEL: Record<ILogLine['level'], string> = {
  info: '',
  warning: 'Warnung: ',
  error: 'Fehler: ',
  success: 'OK: '
};

export const ProgressSection: React.FC<IProgressSectionProps> = (props) => {
  const { steps, log, running, result, exportFile, backupFile, sourceBackupFile, cleanup, targetSolutionsUrl, nextSteps } = props;
  const logRef = React.useRef<HTMLDivElement>(null);
  const [showLog, setShowLog] = React.useState(true);
  const logId = React.useId();

  // Während des Transfers und nach einem Fehlschlag sichtbar; nach Erfolg eingeklappt (die Checkliste ist wichtiger)
  const failed = !!result && !result.succeeded;
  React.useEffect(() => { setShowLog(running || failed); }, [running, failed]);

  React.useEffect(() => {
    if (logRef.current) {
      logRef.current.scrollTop = logRef.current.scrollHeight;
    }
  }, [log.length, showLog]);

  return (
    <Stack tokens={{ childrenGap: 8 }}>
      <ul className={styles.steps}>
        {steps.map(s => (
          <li key={s.key}>
            <span className={styles.stepIcon}>{stepIcon(s)}</span>
            <Stack grow>
              <Text>{s.label}</Text>
              {s.detail && <Text variant="small" className={s.status === 'error' ? styles.error : styles.muted}>{s.detail}</Text>}
              {s.status === 'running' && s.key === 'import' && (
                <ProgressIndicator percentComplete={s.progress !== undefined ? s.progress / 100 : undefined} />
              )}
            </Stack>
          </li>
        ))}
      </ul>

      {result && !running && (
        <MessageBar messageBarType={!result.succeeded ? MessageBarType.error : result.warning ? MessageBarType.warning : MessageBarType.success} isMultiline>
          {result.message}
          {result.succeeded && targetSolutionsUrl && (
            <> <Link href={targetSolutionsUrl} target="_blank" rel="noreferrer" underline>Im Ziel öffnen</Link></>
          )}
        </MessageBar>
      )}

      {result && result.succeeded && !running && nextSteps && nextSteps.length > 0 && (
        <div className={styles.nextSteps}>
          <h4 className={styles.nextStepsHead}>
            <span className={styles.nextStepsIcon} aria-hidden="true"><Icon iconName="CheckList" /></span>
            Jetzt noch erledigen
          </h4>
          <ol className={styles.nextStepsList}>
            {nextSteps.map((n, i) => (
              <li key={i}>
                {n.text}
                {n.url && <> <Link href={n.url} target="_blank" rel="noreferrer" underline>{n.linkText || 'Öffnen'}</Link></>}
              </li>
            ))}
          </ol>
        </div>
      )}

      {cleanup && !running && <CleanupReportView report={cleanup} />}

      {(exportFile || backupFile || sourceBackupFile) && (
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          {exportFile && (
            <DefaultButton
              iconProps={{ iconName: 'Download' }}
              text={`Exportierte Datei herunterladen (${fileSizeFromBase64(exportFile.base64)})`}
              onClick={() => downloadBase64(exportFile.fileName, exportFile.base64)}
            />
          )}
          {backupFile && (
            <DefaultButton
              iconProps={{ iconName: 'CloudDownload' }}
              text={`Backup herunterladen (${fileSizeFromBase64(backupFile.base64)})`}
              onClick={() => downloadBase64(backupFile.fileName, backupFile.base64)}
            />
          )}
          {sourceBackupFile && (
            <DefaultButton
              iconProps={{ iconName: 'CloudDownload' }}
              text={`Bearbeitbare Sicherung aus der Quelle herunterladen (${fileSizeFromBase64(sourceBackupFile.base64)})`}
              onClick={() => downloadBase64(sourceBackupFile.fileName, sourceBackupFile.base64)}
            />
          )}
        </Stack>
      )}

      {log.length > 0 && !running && (
        <Link className={styles.logToggle} onClick={() => setShowLog(v => !v)} aria-expanded={showLog} aria-controls={showLog ? logId : undefined}>
          {showLog ? 'Protokoll ausblenden' : `Technisches Protokoll anzeigen (${log.length} Einträge)`}
        </Link>
      )}
      {log.length > 0 && showLog && (
        <div className={styles.log} ref={logRef} id={logId}>
          {log.map((l, i) => (
            <div key={i} className={LEVEL_CLASS[l.level]}>
              {l.time.toLocaleTimeString('de-AT')} {LEVEL_LABEL[l.level] && <strong>{LEVEL_LABEL[l.level]}</strong>}{l.text}
            </div>
          ))}
        </div>
      )}
    </Stack>
  );
};
