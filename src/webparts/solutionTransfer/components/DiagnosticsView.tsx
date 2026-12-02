import * as React from 'react';
import { DefaultButton, Icon, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IDiagnosticResult, IEnvironment } from '../models/types';
import { PowerPlatformService } from '../services/PowerPlatformService';
import { runReadDiagnostics, runWriteDiagnostics } from '../services/DiagnosticsService';
import { DataverseService } from '../services/DataverseService';
import { findRecurringNamePatterns, IRecurringNamePattern } from '../services/solutionFilter';
import { errorMessage } from '../services/utils';
import { EnvironmentPicker } from './EnvironmentPicker';
import styles from './SolutionTransfer.module.scss';

export interface IDiagnosticsViewProps {
  environments: IEnvironment[];
  factory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
  /** Aktuelle Einstellung „Ausgeblendete Solutions“ */
  hiddenPatterns: string[];
}

const ICON: Record<IDiagnosticResult['status'], { name: string; cls: string; label: string }> = {
  ok: { name: 'CompletedSolid', cls: styles.done, label: 'OK' },
  warning: { name: 'WarningSolid', cls: styles.warning, label: 'Warnung' },
  error: { name: 'StatusErrorFull', cls: styles.error, label: 'Fehler' },
  info: { name: 'InfoSolid', cls: styles.info, label: 'Info' }
};

/** Diagnosemodus (nur für Admins): prüft, welche Microsoft-Schnittstellen im Tenant aus SharePoint funktionieren. */
export const DiagnosticsView: React.FC<IDiagnosticsViewProps> = ({ environments, factory, powerPlatform, hiddenPatterns }) => {
  const [env, setEnv] = React.useState<IEnvironment>();
  const [results, setResults] = React.useState<IDiagnosticResult[]>([]);
  const [running, setRunning] = React.useState(false);
  const [copied, setCopied] = React.useState(false);
  // Auswertung wiederkehrender Solution-Namen (z. B. automatisch angelegte Solutions aus Microsoft-Lists-Vorlagen)
  const [patterns, setPatterns] = React.useState<{ envName: string; total: number; list: IRecurringNamePattern[] }>();
  const [patternsBusy, setPatternsBusy] = React.useState(false);
  const [patternsError, setPatternsError] = React.useState<string>();
  const [patternsCopied, setPatternsCopied] = React.useState(false);

  const analyzeNames = async (): Promise<void> => {
    if (!env) {
      return;
    }
    setPatternsBusy(true);
    setPatternsError(undefined);
    setPatternsCopied(false);
    try {
      // Ein Aufruf: alle nicht verwalteten Solutions dieser Umgebung (ohne Ausblendung, damit alles gezählt wird)
      const all = await DataverseService.get(factory, env.instanceUrl).getSolutions(true, []);
      setPatterns({ envName: env.displayName, total: all.length, list: findRecurringNamePatterns(all, hiddenPatterns) });
    } catch (e) {
      setPatternsError(errorMessage(e));
    } finally {
      setPatternsBusy(false);
    }
  };
  const missingPatterns = patterns ? patterns.list.filter(p => !p.hidden).map(p => p.pattern) : [];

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
    `Diagnose Power Platform Transfer – ${env ? `${env.displayName} (${env.id}, ${env.sku})` : ''} – ${new Date().toLocaleString('de-AT')}`,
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

        <h4 className={styles.subsectionTitle}>Wiederkehrende Solution-Namen</h4>
        <Text block>
          Findet Solutions, deren eindeutiger Name aus einem Grundnamen und einem zufälligen Kürzel besteht (z. B.
          <code> Work_progress_tracker_rg83l</code>) und die mindestens dreimal vorkommen – typisch für Solutions, die
          Microsoft automatisch anlegt. Passende Muster kannst du in den Webpart-Einstellungen unter
          „Ausgeblendete Solutions“ eintragen. Ein Aufruf, ändert nichts.
        </Text>
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          <DefaultButton text="Solution-Namen auswerten" iconProps={{ iconName: 'BulletedList' }} disabled={!env || patternsBusy}
            onClick={() => { analyzeNames().catch(() => undefined); }} />
          {missingPatterns.length > 0 && (
            <DefaultButton
              text={patternsCopied ? 'Kopiert' : 'Noch nicht ausgeblendete Muster kopieren'}
              iconProps={{ iconName: patternsCopied ? 'CheckMark' : 'Copy' }}
              onClick={() => {
                navigator.clipboard.writeText(missingPatterns.join('\n')).then(() => setPatternsCopied(true), () => setPatternsCopied(false));
              }}
            />
          )}
          {patternsBusy && <Spinner size={SpinnerSize.small} label="Wird ausgewertet …" labelPosition="right" />}
        </Stack>
        {patternsError && <MessageBar messageBarType={MessageBarType.error}>{patternsError}</MessageBar>}
        {patterns && !patternsBusy && (
          patterns.list.length === 0
            ? <Text block className={styles.muted}>In „{patterns.envName}“ ({patterns.total} nicht verwaltete Solutions) gibt es keine wiederkehrenden Namen mit Zufallskürzel.</Text>
            : (
              <div>
                <Text variant="small" className={styles.muted} block>
                  „{patterns.envName}“: {patterns.total} nicht verwaltete Solutions, davon {patterns.list.reduce((n, p) => n + p.count, 0)} mit
                  wiederkehrendem Namen.
                </Text>
                <ul className={styles.checkList}>
                  {patterns.list.map(p => (
                    <li key={p.pattern}>
                      <Icon iconName={p.hidden ? 'Hide3' : 'View'} className={p.hidden ? styles.done : styles.warning}
                        ariaLabel={p.hidden ? 'ausgeblendet' : 'sichtbar'} />
                      <span>
                        <code>{p.pattern}</code> – {p.count}× „{p.sampleName}“
                        {p.publishers.length > 0 ? ` · ${p.publishers.join(', ')}` : ''}
                        {' · '}<strong>{p.hidden ? 'ausgeblendet' : 'wird angezeigt'}</strong>
                      </span>
                    </li>
                  ))}
                </ul>
              </div>
            )
        )}
      </Stack>
    </div>
  );
};
