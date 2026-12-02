import * as React from 'react';
import { Icon, Link, MessageBar, MessageBarType, Spinner, Stack, Text } from '@fluentui/react';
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
}

/** Fehlende Abhängigkeiten: nicht in der Solution enthalten bzw. benötigte Solutions im Ziel. */
export const DependencyReportView: React.FC<IDependencyReportViewProps> = ({ loading, error, report, targetName, objectMode }) => {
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
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {objectMode
            ? <><strong>{report.notInSolution.length} benötigte{report.notInSolution.length === 1 ? 's Teil kommt' : ' Teile kommen'} nicht automatisch mit.</strong>{' '}
              Gibt es {report.notInSolution.length === 1 ? 'es' : 'sie'} im Ziel nicht schon, schlägt der Transfer fehl. Bitte wende dich an deine
              Power-Platform-Ansprechperson – am einfachsten wird dann eine gemeinsame Lösung übertragen.</>
            : <><strong>{report.notInSolution.length} Komponente{report.notInSolution.length === 1 ? '' : 'n'} wird von der Solution benötigt, ist aber nicht enthalten.</strong>{' '}
              Gibt es sie im Ziel nicht schon, scheitert der Import. Am besten im Maker-Portal in die Solution aufnehmen
              („Vorhandene hinzufügen“) und danach hier „Solutions neu laden“.</>}
          <ul className={styles.helpList}>
            {report.notInSolution.slice(0, 15).map((m, i) => (
              <li key={i}>{m.label}{m.neededBy.length > 0 && <span className={styles.muted}> – benötigt von {m.neededBy.join(', ')}</span>}</li>
            ))}
          </ul>
          {report.notInSolution.length > 15 && <Text variant="small">… und {report.notInSolution.length - 15} weitere.</Text>}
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
