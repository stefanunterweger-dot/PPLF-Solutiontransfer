import * as React from 'react';
import { Checkbox, DefaultButton, Icon, Link, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { IAccessCheck, IDependencyReport, ISolutionContent } from '../models/types';
import { IRequirement } from '../services/PreflightService';
import styles from './SolutionTransfer.module.scss';

// ------------------------------------------------------------------ Rechte

export interface IAccessCheckViewProps {
  title: string;
  environmentName?: string;
  loading: boolean;
  check?: IAccessCheck;
  requirements: IRequirement[];
  helpUrl?: string;
  onShowHelp: () => void;
  /** Rechte neu prüfen (z. B. nach Rollenvergabe durch den Admin) */
  onRecheck?: () => void;
}

function stateOf(check: IAccessCheck | undefined, req: IRequirement): 'ok' | 'missing' | 'unknown' {
  if (!check || check.status !== 'ok') {
    return 'unknown';
  }
  const v = check.privileges[req.privilege];
  return v === true ? 'ok' : v === false ? 'missing' : 'unknown';
}

/** Ampel der eigenen Rechte in einem Environment (nur für den gewählten Ablauf relevante Rechte). */
export const AccessCheckView: React.FC<IAccessCheckViewProps> = (props) => {
  const { title, environmentName, loading, check, requirements, helpUrl, onShowHelp, onRecheck } = props;
  const relevant = requirements.filter(r => r.required);
  const missing = relevant.filter(r => stateOf(check, r) === 'missing');

  return (
    <div className={styles.accessBox}>
      <Text block className={styles.sectionLabel}>{title}{environmentName ? `: ${environmentName}` : ''}</Text>
      {!environmentName && <Text className={styles.muted} block>Noch nicht gewählt.</Text>}
      {environmentName && loading && <Spinner label="Rechte werden geprüft …" labelPosition="right" />}
      {environmentName && !loading && check?.status === 'noAccess' && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {check.message} Bitte bei der verantwortlichen Person der Umgebung die Rolle <strong>System Customizer</strong> anfragen.
          {helpUrl && <> <Link href={helpUrl} target="_blank" rel="noreferrer" underline>Zugriff anfragen</Link></>}
          {onRecheck && <> · <Link onClick={onRecheck} underline>Rechte erneut prüfen</Link></>}
        </MessageBar>
      )}
      {environmentName && !loading && check?.status === 'error' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          Rechte konnten nicht geprüft werden ({check.message}). Der Transfer ist trotzdem möglich – fehlende Rechte
          zeigen sich dann beim Ausführen.
        </MessageBar>
      )}
      {environmentName && !loading && check?.status === 'ok' && (
        <>
          <ul className={styles.checkList}>
            {relevant.map(r => {
              const st = stateOf(check, r);
              return (
                <li key={r.privilege}>
                  <Icon
                    iconName={st === 'ok' ? 'CompletedSolid' : st === 'missing' ? 'StatusErrorFull' : 'Unknown'}
                    className={st === 'ok' ? styles.done : st === 'missing' ? styles.error : styles.info}
                    ariaLabel={st === 'ok' ? 'vorhanden' : st === 'missing' ? 'fehlt' : 'unbekannt'}
                  />
                  <span>
                    {r.label}
                    {r.when !== 'immer' && <span className={styles.muted}> · {r.when}</span>}
                    {st === 'missing' && <strong className={styles.error}> – fehlt</strong>}
                    {st === 'unknown' && <span className={styles.muted}> · nicht prüfbar</span>}
                  </span>
                </li>
              );
            })}
          </ul>
          {check.accessMode !== undefined && check.accessMode !== 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              Dein Zugriff in dieser Umgebung ist eingeschränkt (z. B. ohne gültige Lizenz). Rechte können dadurch
              trotz passender Rolle fehlen.
            </MessageBar>
          )}
          {missing.length > 0 && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline>
              Dir fehlt hier: <strong>{missing.map(m => m.label).join(', ')}</strong>. Bitte bei der verantwortlichen Person der Umgebung die Rolle{' '}
              <strong>{missing.some(m => m.role === 'System Administrator') ? 'System Administrator' : 'System Customizer'}</strong>{' '}
              anfragen. <Link onClick={onShowHelp} underline>Welche Rechte brauche ich?</Link>
              {helpUrl && <> · <Link href={helpUrl} target="_blank" rel="noreferrer" underline>Zugriff anfragen</Link></>}
              {onRecheck && <> · <Link onClick={onRecheck} underline>Rechte erneut prüfen</Link></>}
              <br />Nach der Rollenvergabe hier erneut prüfen (Rollen über Entra-Gruppen wirken teils erst nach einigen Minuten).
            </MessageBar>
          )}
        </>
      )}
    </div>
  );
};

// ------------------------------------------------------------------ Inhalt

export interface IContentSummaryProps {
  loading: boolean;
  error?: string;
  content?: ISolutionContent;
  /** Flow/App/Agent: Inhalt wurde automatisch zusammengestellt */
  objectMode?: boolean;
}

/** Was steckt in der Solution? (Root-Komponenten nach Typ, Cloud-Flows mit Namen) */
export const ContentSummary: React.FC<IContentSummaryProps> = ({ loading, error, content, objectMode }) => {
  const [showNames, setShowNames] = React.useState(false);
  const namesId = React.useId();
  if (loading) {
    return <Spinner label="Inhalt wird gelesen …" labelPosition="right" />;
  }
  if (error) {
    return <Text className={styles.muted} block>Inhalt konnte nicht gelesen werden: {error}</Text>;
  }
  if (!content) {
    return null;
  }
  if (content.total === 0) {
    return (
      <MessageBar messageBarType={MessageBarType.warning}>
        Die Solution ist leer – es würde nichts übertragen.
      </MessageBar>
    );
  }
  const named = content.groups.filter(g => g.names && g.names.length > 0);
  return (
    <Stack tokens={{ childrenGap: 6 }}>
      <div className={styles.chips}>
        {content.groups.map(g => (
          <span key={g.key} className={styles.chip}><strong>{g.count}</strong> {g.label}</span>
        ))}
      </div>
      {named.length > 0 && (
        <Link onClick={() => setShowNames(v => !v)} underline aria-expanded={showNames} aria-controls={showNames ? namesId : undefined}>
          {showNames ? 'Namen ausblenden' : 'Namen anzeigen'}
        </Link>
      )}
      {showNames && (
        <div id={namesId}>
          {named.map(g => (
            <div key={g.key}>
              <Text variant="small" block><strong>{g.label}:</strong></Text>
              <Text variant="small" className={styles.muted} block>{(g.names || []).join(' · ')}</Text>
            </div>
          ))}
        </div>
      )}
      <Text variant="small" className={styles.muted} block>
        {objectMode
          ? 'Diese Teile hat das Webpart automatisch zusammengestellt. Was Dataverse als Abhängigkeit kennt, ist dabei oder wird unten als fehlend gemeldet. ' +
            'Nicht geprüft werden z. B. Lizenzen, Datenrichtlinien, Gateways und feste Adressen der Quelle im Flow oder in der App.'
          : 'Fehlt hier etwas (z. B. eine App, ein Flow oder eine Tabelle)? Dann ist es nicht in der Solution und wird nicht übertragen – im Maker-Portal unter „Vorhandene hinzufügen“ ergänzen.'}
      </Text>
    </Stack>
  );
};

// ------------------------------------------------------------------ Vollständigkeit

export interface IDependencyReportViewProps {
  loading: boolean;
  error?: string;
  report?: IDependencyReport;
  targetName?: string;
  objectMode?: boolean;
  /** „Fehlende Teile hinzufügen“ (undefined = nicht möglich) */
  onAddMissing?: () => void;
  /** Warum das Hinzufügen nicht möglich ist (z. B. Recht fehlt) */
  addDisabledReason?: string;
  /** Fortschritt beim Hinzufügen */
  adding?: { done: number; total: number };
  addResult?: { added: number; failed: { label: string; error: string }[] };
  /** Trotzdem übertragen (die Person bestätigt, dass die Teile im Ziel schon vorhanden sind) */
  acceptMissing?: boolean;
  onAcceptMissingChange?: (accept: boolean) => void;
  disabled?: boolean;
}

/** Fehlende Abhängigkeiten: nicht in der Solution enthalten bzw. benötigte Solutions im Ziel. */
export const DependencyReportView: React.FC<IDependencyReportViewProps> = (props) => {
  const { loading, error, report, targetName, objectMode, onAddMissing, addDisabledReason, adding, addResult, acceptMissing, onAcceptMissingChange, disabled } = props;
  if (loading) {
    return <Spinner label="Abhängigkeiten werden geprüft …" labelPosition="right" />;
  }
  if (error) {
    return (
      <Text className={styles.muted} block>
        Abhängigkeiten konnten vorab nicht geprüft werden ({error}). Beim Transfer prüft das Ziel das Paket vor dem Import.
      </Text>
    );
  }
  if (!report) {
    return null;
  }
  const missingSolutions = report.requiredSolutions.filter(s => s.presentInTarget === false);
  const olderSolutions = report.requiredSolutions.filter(s => s.olderInTarget === true);
  const okSolutions = report.requiredSolutions.filter(s => s.presentInTarget !== false && !s.olderInTarget);
  if (report.notInSolution.length === 0 && missingSolutions.length === 0 && olderSolutions.length === 0) {
    return (
      <Text block>
        <Icon iconName="CompletedSolid" className={styles.done} ariaLabel="in Ordnung" /> Keine fehlenden Komponenten gefunden
        {okSolutions.length > 0 && targetName ? ` – benötigte Solutions (${okSolutions.map(s => s.friendlyName).join(', ')}) sind im Ziel vorhanden.` : '.'}
      </Text>
    );
  }
  return (
    <Stack tokens={{ childrenGap: 8 }}>
      {report.notInSolution.length > 0 && (
        <MessageBar messageBarType={acceptMissing ? MessageBarType.warning : MessageBarType.error} isMultiline>
          <strong>
            {report.notInSolution.length === 1 ? 'Ein benötigtes Teil fehlt' : `${report.notInSolution.length} benötigte Teile fehlen`}{' '}
            {objectMode ? 'im Transfer-Paket' : 'in der Solution'}.
          </strong>{' '}
          {objectMode ? 'Es' : 'Die Solution'} braucht {report.notInSolution.length === 1 ? 'dieses Teil' : 'diese Teile'}, sonst scheitert der Import
          bzw. funktioniert im Ziel nicht. Am einfachsten: <strong>„Fehlende Teile hinzufügen“</strong> – sie werden in der Quelle in
          {objectMode ? ' das Transfer-Paket' : ' die Solution'} aufgenommen (nur genau diese Teile, sonst nichts), danach wird neu geprüft.
          <ul className={styles.helpList}>
            {report.notInSolution.slice(0, 15).map((m, i) => (
              <li key={i}>{m.label}{m.neededBy.length > 0 && <span className={styles.muted}> – benötigt von {m.neededBy.join(', ')}</span>}</li>
            ))}
          </ul>
          {report.notInSolution.length > 15 && <Text variant="small" block>… und {report.notInSolution.length - 15} weitere.</Text>}
          <Stack horizontal wrap verticalAlign="center" tokens={{ childrenGap: 10 }} styles={{ root: { marginTop: 8 } }}>
            <DefaultButton
              text={adding ? `Wird hinzugefügt … (${adding.done} von ${adding.total})` : 'Fehlende Teile hinzufügen'}
              iconProps={{ iconName: 'Add' }}
              disabled={!onAddMissing || !!adding || disabled || !!addDisabledReason}
              onClick={onAddMissing}
            />
            {adding && <Spinner size={SpinnerSize.small} />}
          </Stack>
          {addDisabledReason && <Text variant="small" block styles={{ root: { marginTop: 4 } }}>{addDisabledReason}</Text>}
          {onAcceptMissingChange && (
            <Checkbox
              styles={{ root: { marginTop: 10 } }}
              label="Trotzdem übertragen – diese Teile gibt es im Ziel schon (das Ziel prüft das vor dem Import)"
              checked={!!acceptMissing}
              disabled={disabled || !!adding}
              onChange={(_, c) => onAcceptMissingChange(!!c)}
            />
          )}
        </MessageBar>
      )}
      {addResult && (addResult.added > 0 || addResult.failed.length > 0) && (
        <MessageBar messageBarType={addResult.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
          {addResult.added > 0 && <>{addResult.added} Teil{addResult.added === 1 ? '' : 'e'} hinzugefügt. </>}
          {addResult.failed.length > 0 && (
            <>
              Nicht hinzugefügt:
              <ul className={styles.helpList}>
                {addResult.failed.slice(0, 10).map((f, i) => <li key={i}>{f.label}: {f.error}</li>)}
              </ul>
            </>
          )}
        </MessageBar>
      )}
      {missingSolutions.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          <strong>Im Ziel fehlen benötigte Solutions:</strong>
          <ul className={styles.helpList}>
            {missingSolutions.map(s => (
              <li key={s.uniqueName}>
                {s.friendlyName} ({s.uniqueName}) – im Ziel nicht installiert (Quelle: Version {s.version})
                {s.components.length > 0 && <span className={styles.muted}> – z. B. {s.components.slice(0, 3).join(', ')}</span>}
              </li>
            ))}
          </ul>
          Diese Solutions zuerst im Ziel installieren (bzw. übertragen), sonst scheitert der Import.
        </MessageBar>
      )}
      {olderSolutions.length > 0 && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          <strong>Benötigte Solutions sind im Ziel in älterer Version installiert:</strong>
          <ul className={styles.helpList}>
            {olderSolutions.map(s => (
              <li key={s.uniqueName}>{s.friendlyName} – Ziel {s.targetVersion}, Quelle {s.version}</li>
            ))}
          </ul>
          Meist unkritisch. Beim Transfer prüft das Ziel genau, ob die Version reicht.
        </MessageBar>
      )}
    </Stack>
  );
};
