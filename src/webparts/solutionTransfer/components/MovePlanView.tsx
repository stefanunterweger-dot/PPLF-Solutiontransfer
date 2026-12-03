import * as React from 'react';
import { Checkbox, Icon, Link, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack, Text } from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment, ISolution } from '../models/types';
import { DataverseService } from '../services/DataverseService';
import { analyzeMove } from '../services/MoveService';
import { countByKind, ICleanupReport, IMovePlan, MOVE_KIND_LABELS } from '../services/movePlan';
import { errorMessage } from '../services/utils';
import styles from './SolutionTransfer.module.scss';

const MAX_LIST = 50;

/** Vorab-Prüfung „Verschieben“ laden, solange die Option gewählt ist (nur lesend, 5 Minuten gemerkt). */
export function useMovePlan(factory: AadHttpClientFactory, source: IEnvironment | undefined, solution: ISolution | undefined, enabled: boolean):
  { plan?: IMovePlan; loading: boolean; error?: string; reload: () => void } {
  const [plan, setPlan] = React.useState<IMovePlan>();
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [token, setToken] = React.useState(0);
  React.useEffect(() => {
    setPlan(undefined);
    setError(undefined);
    if (!enabled || !source || !solution) {
      setLoading(false);
      return;
    }
    let cancelled = false;
    setLoading(true);
    analyzeMove(DataverseService.get(factory, source.instanceUrl), solution)
      .then(p => { if (!cancelled) { setPlan(p); } }, e => { if (!cancelled) { setError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [enabled, source?.id, solution?.solutionid, token]);
  const reload = React.useCallback(() => {
    if (source && solution) {
      DataverseService.get(factory, source.instanceUrl).invalidateCached(`move|${solution.solutionid}`);
    }
    setToken(t => t + 1);
  }, [source?.id, solution?.solutionid]);
  return { plan, loading, error, reload };
}

/** Bleibende Teile, gruppiert nach Grund. */
const KeptList: React.FC<{ items: { label: string; text: string }[] }> = ({ items }) => {
  const groups: { text: string; labels: string[] }[] = [];
  items.forEach(i => {
    const g = groups.filter(x => x.text === i.text)[0];
    if (g) {
      g.labels.push(i.label);
    } else {
      groups.push({ text: i.text, labels: [i.label] });
    }
  });
  let shown = 0;
  return (
    <ul className={styles.compactList}>
      {groups.map((g, idx) => {
        if (shown >= MAX_LIST) {
          return null;
        }
        const labels = g.labels.slice(0, MAX_LIST - shown);
        shown += labels.length;
        return <li key={idx}><strong>{labels.join(', ')}</strong>{g.labels.length > labels.length ? ` und ${g.labels.length - labels.length} weitere` : ''} – {g.text}</li>;
      })}
      {items.length > shown && <li>… und {items.length - shown} weitere</li>}
    </ul>
  );
};

/** Was nach den Komponenten passiert (passend zu executeMove: die Solution wird immer gelöscht). */
const afterText = (plan: IMovePlan): string => plan.kept.length > 0
  ? ', danach die Solution selbst und Verbindungen, die sonst niemand nutzt. Was bleibt, bleibt einzeln (außerhalb einer Solution) bestehen.'
  : ', danach die Solution selbst und Verbindungen, die sonst niemand nutzt.';

const kindOf = (k: { item: { kind?: keyof typeof MOVE_KIND_LABELS; componentType: number; name: string } }): string =>
  `${k.item.kind ? MOVE_KIND_LABELS[k.item.kind].one : DataverseService.componentTypeLabel(k.item.componentType, true)} „${k.item.name}“`;

/** Unter dem Kästchen „Verschieben“: was gelöscht würde und was warum bleibt. */
export const MovePlanView: React.FC<{ plan?: IMovePlan; loading: boolean; error?: string; sourceName: string; onReload: () => void }> = (props) => {
  const { plan, loading, error, sourceName } = props;
  if (loading) {
    return <Spinner size={SpinnerSize.small} label="Löschumfang wird geprüft …" labelPosition="right" />;
  }
  if (error) {
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        Der Löschumfang konnte nicht geprüft werden ({error}). <Link onClick={props.onReload} underline>Erneut prüfen</Link>
      </MessageBar>
    );
  }
  if (!plan) {
    return null;
  }
  if (plan.blockedByTables) {
    return <MessageBar messageBarType={MessageBarType.warning}>Die Solution enthält Tabellen – Verschieben ist nicht möglich.</MessageBar>;
  }
  if (plan.tooLarge) {
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        Die Solution hat zu viele Teile für automatisches Verschieben. Bitte ohne „Verschieben“ übertragen und in der Quelle selbst aufräumen.
      </MessageBar>
    );
  }
  return (
    <Stack tokens={{ childrenGap: 6 }} className={styles.movePlan}>
      <Text variant="small" block>
        <Icon iconName="Delete" aria-hidden="true" /> Nach erfolgreichem Import wird in „{sourceName}“ gelöscht:{' '}
        <strong>{plan.toDelete.length > 0 ? countByKind(plan.toDelete) : 'keine Komponenten'}</strong>{afterText(plan)}
      </Text>
      {plan.toDelete.length > 0 && (
        <Text variant="small" className={styles.muted} block>
          {plan.toDelete.slice(0, MAX_LIST).map(i => i.name).join(', ')}{plan.toDelete.length > MAX_LIST ? ` und ${plan.toDelete.length - MAX_LIST} weitere` : ''}
        </Text>
      )}
      {plan.kept.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <strong>Folgende Teile werden nicht gelöscht:</strong>
          <KeptList items={plan.kept.map(k => ({ label: kindOf(k), text: k.keep.text }))} />
        </MessageBar>
      )}
      <Text variant="small" className={styles.muted} block>
        Vor dem Löschen prüft das Webpart erneut und gleicht mit dem Ziel ab: Gelöscht wird nur, was dort angekommen ist
        (Flows eingeschaltet, Verbindungsreferenzen zugeordnet, Umgebungsvariablen mit Wert, Agents bereitgestellt und – wenn
        in der Quelle veröffentlicht – auch dort veröffentlicht). Verbindungen werden nur gelöscht, wenn sie dir gehören,
        nicht geteilt sind und nachweislich niemand sonst sie nutzt. Gelöschte Flows kann ein Admin
        21 Tage lang wiederherstellen; alles andere nur über die exportierte Datei.
      </Text>
    </Stack>
  );
};

/** Im Bestätigungsdialog: Zusammenfassung und Pflicht-Häkchen. */
export const MoveConfirm: React.FC<{ plan?: IMovePlan; sourceName: string; managed: boolean; confirmed: boolean; onChange: (v: boolean) => void }> = (props) => {
  const { plan, sourceName } = props;
  if (!plan) {
    return <MessageBar messageBarType={MessageBarType.warning}>Der Löschumfang ist noch nicht geprüft.</MessageBar>;
  }
  return (
    <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline>
      <Stack tokens={{ childrenGap: 6 }}>
        <Text block>
          <strong>Verschieben:</strong> Nach erfolgreichem Import wird in „{sourceName}“ gelöscht:{' '}
          {plan.toDelete.length > 0 ? countByKind(plan.toDelete) : 'keine Komponenten'}{afterText(plan)}
          {plan.kept.length > 0 && ` ${plan.kept.length} Teil${plan.kept.length === 1 ? ' bleibt' : 'e bleiben'} bestehen (siehe Optionen).`}
        </Text>
        <Text variant="small" block>
          {props.managed
            ? 'Vorher wird zusätzlich eine bearbeitbare (nicht verwaltete) Sicherung exportiert – bitte danach herunterladen und aufbewahren.'
            : 'Die exportierte Datei ist deine Sicherung – bitte danach herunterladen und aufbewahren.'}
        </Text>
        <Checkbox
          label={`Ich bestätige das endgültige Löschen in „${sourceName}“.`}
          checked={props.confirmed}
          onChange={(_, c) => props.onChange(!!c)}
        />
      </Stack>
    </MessageBar>
  );
};

/** Nach dem Transfer: Bericht „In der Quelle“. */
export const CleanupReportView: React.FC<{ report: ICleanupReport }> = ({ report }) => {
  const [showDeleted, setShowDeleted] = React.useState(false);
  if (report.skipped) {
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        <strong>In der Quelle:</strong> Es wurde nichts gelöscht – {report.skipped}
      </MessageBar>
    );
  }
  const kept = report.kept.map(k => ({ label: `${k.kindLabel} „${k.name}“`, text: k.text }))
    .concat(report.connectionsKept.map(c => ({ label: `Verbindung ${c.name}`, text: c.text })));
  return (
    <Stack tokens={{ childrenGap: 8 }}>
      <Text block><strong>In der Quelle</strong></Text>
      <Text variant="small" block>
        <Icon iconName="CompletedSolid" className={styles.done} aria-hidden="true" /> Gelöscht: {report.deleted.length > 0 ? countByKind(report.deleted) : 'keine Komponenten'}
        {report.connectionsDeleted.length > 0 && `, ${report.connectionsDeleted.length} Verbindung${report.connectionsDeleted.length === 1 ? '' : 'en'}`}
        {report.containerDeleted ? ' und die Solution selbst.' : '.'}{' '}
        {(report.deleted.length > 0 || report.connectionsDeleted.length > 0) && (
          <Link onClick={() => setShowDeleted(v => !v)} underline>{showDeleted ? 'Namen ausblenden' : 'Namen anzeigen'}</Link>
        )}
      </Text>
      {showDeleted && (
        <Text variant="small" className={styles.muted} block>
          {report.deleted.map(d => d.name).concat(report.connectionsDeleted).join(', ')}
        </Text>
      )}
      {report.failed.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          <strong>Löschen fehlgeschlagen:</strong>
          <ul className={styles.compactList}>{report.failed.map((f, i) => <li key={i}><strong>{f.kindLabel} „{f.name}“</strong> – {f.error}</li>)}</ul>
        </MessageBar>
      )}
      {kept.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <strong>Bleibt bestehen{report.containerDeleted ? ' (jetzt einzeln, außerhalb einer Solution)' : ''}:</strong>
          <KeptList items={kept} />
        </MessageBar>
      )}
      {report.reEnabled.length > 0 && (
        <Text variant="small" block>Wieder eingeschaltet (Löschen nicht möglich): {report.reEnabled.join(', ')}</Text>
      )}
      {report.leftOff.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error}>Bitte in der Quelle wieder einschalten: {report.leftOff.join(', ')}</MessageBar>
      )}
      {!report.containerDeleted && report.containerKeptReason && (
        <Text variant="small" className={styles.muted} block>Die Solution bleibt in der Quelle: {report.containerKeptReason}</Text>
      )}
    </Stack>
  );
};
