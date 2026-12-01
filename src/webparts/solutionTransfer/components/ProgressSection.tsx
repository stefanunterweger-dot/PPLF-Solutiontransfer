import * as React from 'react';
import { DefaultButton, Icon, MessageBar, MessageBarType, ProgressIndicator, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { ILogLine, ISolutionFile, ITransferStep } from '../models/types';
import { downloadBase64, fileSizeFromBase64 } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

export interface IProgressSectionProps {
  steps: ITransferStep[];
  log: ILogLine[];
  running: boolean;
  result?: { succeeded: boolean; message: string };
  exportFile?: ISolutionFile;
  backupFile?: ISolutionFile;
  targetSolutionsUrl?: string;
}

function stepIcon(step: ITransferStep): JSX.Element {
  switch (step.status) {
    case 'running': return <Spinner size={SpinnerSize.small} />;
    case 'done': return <Icon iconName="CompletedSolid" className={styles.done} />;
    case 'error': return <Icon iconName="StatusErrorFull" className={styles.error} />;
    case 'skipped': return <Icon iconName="Blocked2" className={styles.info} />;
    default: return <Icon iconName="CircleRing" className={styles.info} />;
  }
}

const LEVEL_CLASS: Record<ILogLine['level'], string> = {
  info: styles.info,
  warning: styles.warning,
  error: styles.error,
  success: styles.done
};

export const ProgressSection: React.FC<IProgressSectionProps> = (props) => {
  const { steps, log, running, result, exportFile, backupFile, targetSolutionsUrl } = props;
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
        <MessageBar messageBarType={result.succeeded ? MessageBarType.success : MessageBarType.error} isMultiline>
          {result.message}
          {result.succeeded && targetSolutionsUrl && (
            <> <a className={styles.link} href={targetSolutionsUrl} target="_blank" rel="noreferrer">Im Ziel-Environment öffnen</a></>
          )}
        </MessageBar>
      )}

      {(exportFile || backupFile) && (
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          {exportFile && (
            <DefaultButton
              iconProps={{ iconName: 'Download' }}
              text={`Solution herunterladen (${fileSizeFromBase64(exportFile.base64)})`}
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
              {l.time.toLocaleTimeString('de-AT')} {l.text}
            </div>
          ))}
        </div>
      )}
    </Stack>
  );
};
