import * as React from 'react';
import { Checkbox, MessageBar, MessageBarType, Spinner, SpinnerSize, Stack } from '@fluentui/react';
import { AadHttpClientFactory } from '@microsoft/sp-http';
import { IEnvironment, ISolution } from '../models/types';
import { DataverseService } from '../services/DataverseService';
import { upgradeLosses } from '../services/movePlan';
import { errorMessage } from '../services/utils';

const MAX_NAMES = 20;

/**
 * Upgrade-Schutz: Würde „Als Upgrade importieren“ im Ziel Teile löschen, die in der Quell-Solution fehlen?
 * (z. B. nach einem teilweisen „Verschieben“). Nur, solange Upgrade gewählt ist – 2–4 Aufrufe.
 */
export function useUpgradeLoss(factory: AadHttpClientFactory, source: IEnvironment | undefined, target: IEnvironment | undefined,
  solution: ISolution | undefined, targetSolution: ISolution | undefined, enabled: boolean): { lost?: string[]; loading: boolean; error?: string } {
  const [lost, setLost] = React.useState<string[]>();
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string>();
  React.useEffect(() => {
    setLost(undefined);
    setError(undefined);
    if (!enabled || !source || !target || !solution || !targetSolution) {
      setLoading(false);
      return;
    }
    let cancelled = false;
    setLoading(true);
    const src = DataverseService.get(factory, source.instanceUrl);
    const tgt = DataverseService.get(factory, target.instanceUrl);
    (async () => {
      const [srcRows, tgtRows, connRef, bot] = await Promise.all([src.getSolutionRows(solution.solutionid),
        tgt.getSolutionRows(targetSolution.solutionid), tgt.getEntityTypeCode('connectionreference'), tgt.getEntityTypeCode('bot')]);
      if (connRef === undefined || bot === undefined) {
        throw new Error('Typen im Ziel nicht ermittelbar');
      }
      const missing = upgradeLosses(srcRows, tgtRows, [29, 300, 80, 380, connRef, bot]);
      let names = new Map<string, string>();
      try {
        names = await tgt.resolveComponentNames(missing.slice(0, MAX_NAMES).map(m => ({ type: Number(m.componenttype), id: m.objectid })));
      } catch {
        // Namen sind nur Anzeige
      }
      return missing.map(m => names.get(DataverseService.nameKey(Number(m.componenttype), m.objectid)) ||
        DataverseService.fallbackName(Number(m.componenttype), m.objectid));
    })().then(l => { if (!cancelled) { setLost(l); } }, e => { if (!cancelled) { setError(errorMessage(e)); } })
      .then(() => { if (!cancelled) { setLoading(false); } }, () => undefined);
    return () => { cancelled = true; };
  }, [enabled, source?.id, target?.id, solution?.solutionid, targetSolution?.solutionid]);
  return { lost, loading, error };
}

/** Unter „Als Upgrade importieren“: Hinweis und ausdrückliche Bestätigung. */
export const UpgradeLossView: React.FC<{ lost?: string[]; loading: boolean; error?: string; accepted: boolean; onAccept: (v: boolean) => void }> = (props) => {
  if (props.loading) {
    return <Spinner size={SpinnerSize.small} label="Prüfe, was das Upgrade im Ziel entfernen würde …" labelPosition="right" />;
  }
  const lost = props.lost || [];
  if (!props.error && lost.length === 0) {
    return null;
  }
  return (
    <MessageBar messageBarType={MessageBarType.error} isMultiline>
      <Stack tokens={{ childrenGap: 6 }}>
        <span>
          {props.error
            ? `Ob das Upgrade im Ziel Teile löschen würde, ließ sich nicht prüfen (${props.error}).`
            : `Das Upgrade würde im Ziel ${lost.length} Teil${lost.length === 1 ? ' löschen, das in der Quell-Solution fehlt' : 'e löschen, die in der Quell-Solution fehlen'} ` +
              `(z. B. nach einem teilweisen „Verschieben“): ${lost.slice(0, MAX_NAMES).join(', ')}${lost.length > MAX_NAMES ? ` und ${lost.length - MAX_NAMES} weitere` : ''}.`}
          {' '}Ohne Upgrade importieren, oder bestätigen, dass das gewollt ist.
        </span>
        <Checkbox label={props.error ? 'Trotzdem als Upgrade importieren' : 'Ja, diese Teile sollen im Ziel gelöscht werden'}
          checked={props.accepted} onChange={(_, c) => props.onAccept(!!c)} />
      </Stack>
    </MessageBar>
  );
};
