import * as React from 'react';
import { DefaultButton, Icon, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IDiagnosticResult, IEnvironment } from '../models/types';
import { PowerPlatformService } from '../services/PowerPlatformService';
import { runReadDiagnostics, runWriteDiagnostics } from '../services/DiagnosticsService';
import { EnvironmentPicker } from './EnvironmentPicker';
import styles from './SolutionTransfer.module.scss';

export interface IDiagnosticsViewProps {
  environments: IEnvironment[];
  factory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
}

const ICON: Record<IDiagnosticResult['status'], { name: string; cls: string; label: string }> = {
  ok: { name: 'CompletedSolid', cls: styles.done, label: 'OK' },
  warning: { name: 'WarningSolid', cls: styles.warning, label: 'Warnung' },
  error: { name: 'StatusErrorFull', cls: styles.error, label: 'Fehler' },
  info: { name: 'InfoSolid', cls: styles.info, label: 'Info' }
};

/** Diagnosemodus (nur für Admins): prüft, welche Microsoft-Schnittstellen im Tenant aus SharePoint funktionieren. */
export const DiagnosticsView: React.FC<IDiagnosticsViewProps> = ({ environments, factory, powerPlatform }) => {
  const [env, setEnv] = React.useState<IEnvironment>();
  const [results, setResults] = React.useState<IDiagnosticResult[]>([]);
  const [running, setRunning] = React.useState(false);
  const [copied, setCopied] = React.useState(false);

  const add = (r: IDiagnosticResult): void => setResults(prev => [...prev.filter(x => x.key !== r.key), r]);

  const run = async (write: boolean): Promise<void> => {
    if (!env) {
      return;
    }
    setRunning(true);
    setCopied(false);
    if (!write) {
      setResults([]);
    }
    try {
      if (write) {
        await runWriteDiagnostics(factory, env, add);
      } else {
        await runReadDiagnostics(factory, powerPlatform, env, add);
      }
    } finally {
      setRunning(false);
    }
  };

  const asText = (): string => [
    `Diagnose Solution Transfer – ${env ? `${env.displayName} (${env.id}, ${env.sku})` : ''} – ${new Date().toLocaleString('de-AT')}`,
    ...results.map(r => `[${ICON[r.status].label}] ${r.title}: ${r.summary}${r.details ? ` | ${r.details}` : ''}`)
  ].join('\n');

  return (
    <div className={styles.card}>
      <div className={styles.cardHead}>
        <h3 className={styles.cardTitle}>Diagnose (für Admins)</h3>
      </div>
      <Stack tokens={{ childrenGap: 12 }}>
        <Text block>
          Prüft, welche Microsoft-Schnittstellen in eurem Tenant aus SharePoint funktionieren – Grundlage für die nächsten
          Ausbaustufen (Flows aus „Meine Flows“, Apps ohne Solution). Die <strong>Lesetests</strong> ändern nichts.
          Der <strong>Schreibtest</strong> legt ein Test-Transfer-Paket an und löscht es sofort wieder.
        </Text>
        <div className={styles.columns}>
          <EnvironmentPicker label="Umgebung für den Test" environments={environments} selectedId={env?.id} disabled={running} onChange={setEnv} />
          <div />
        </div>
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          <PrimaryButton text="Lesetests ausführen" iconProps={{ iconName: 'TestBeaker' }} disabled={!env || running} onClick={() => { run(false).catch(() => undefined); }} />
          <DefaultButton text="Schreibtest ausführen" iconProps={{ iconName: 'Edit' }} disabled={!env || running} onClick={() => { run(true).catch(() => undefined); }} />
          {results.length > 0 && (
            <DefaultButton
              text={copied ? 'Kopiert' : 'Ergebnis kopieren'}
              iconProps={{ iconName: copied ? 'CheckMark' : 'Copy' }}
              disabled={running}
              onClick={() => {
                navigator.clipboard.writeText(asText()).then(() => setCopied(true), () => setCopied(false));
              }}
            />
          )}
          {running && <Spinner size={SpinnerSize.small} label="Tests laufen …" labelPosition="right" />}
        </Stack>
        {results.length > 0 && (
          <ul className={styles.checkList}>
            {results.map(r => (
              <li key={r.key}>
                <Icon iconName={ICON[r.status].name} className={ICON[r.status].cls} ariaLabel={ICON[r.status].label} />
                <span>
                  <strong>{r.title}:</strong> {r.summary}
                  {r.details && <span className={styles.muted} style={{ display: 'block' }}>{r.details}</span>}
                </span>
              </li>
            ))}
          </ul>
        )}
        {results.length > 0 && !running && (
          <MessageBar messageBarType={MessageBarType.info} isMultiline>
            Tipp: Tests mit einem normalen Maker-Konto wiederholen (z. B. nur System Customizer bzw. Environment Maker) –
            und das Ergebnis über „Ergebnis kopieren“ weitergeben.
          </MessageBar>
        )}
      </Stack>
    </div>
  );
};
