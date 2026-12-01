import * as React from 'react';
import { DefaultButton, Icon, Link, MessageBar, MessageBarType, ProgressIndicator, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { ILogLine, INextStep, ISolutionFile, ITransferStep } from '../models/types';
import { downloadBase64, fileSizeFromBase64 } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface IProgressSectionProps {
  steps: ITransferStep[];
  log: ILogLine[];
  running: boolean;
  result?: { succeeded: boolean; message: string; warning?: boolean };
  exportFile?: ISolutionFile;
  backupFile?: ISolutionFile;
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
  const { steps, log, running, result, exportFile, backupFile, targetSolutionsUrl, nextSteps } = props;
  const logRef = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    if (logRef.current) {
      logRef.current.scrollTop = logRef.current.scrollHeight;
    }
  }, [log.length]);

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
          <Text block className={styles.sectionLabel}>
            <Icon iconName="CheckList" aria-hidden="true" /> Jetzt noch erledigen
          </Text>
          <ol className={styles.helpList}>
            {nextSteps.map((n, i) => (
              <li key={i}>
                {n.text}
                {n.url && <> <Link href={n.url} target="_blank" rel="noreferrer" underline>{n.linkText || 'Öffnen'}</Link></>}
              </li>
            ))}
          </ol>
        </div>
      )}

      {(exportFile || backupFile) && (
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
        </Stack>
      )}

      {log.length > 0 && (
        <div className={styles.log} ref={logRef}>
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
