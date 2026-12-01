import { IEnvironment, INextStep, ISolution, ITransferObject, TransferKind } from '../models/types';
import { DataverseService } from './DataverseService';

/** Anzeigenamen je Typ (Einzahl/Mehrzahl, verständlich für Endbenutzer) */
export const KIND_LABELS: Record<TransferKind, { one: string; many: string; article: string }> = {
  solution: { one: 'Solution', many: 'Solutions', article: 'die Solution' },
  flow: { one: 'Cloud-Flow', many: 'Cloud-Flows', article: 'den Flow' },
  app: { one: 'Canvas-App', many: 'Canvas-Apps', article: 'die App' },
  agent: { one: 'Agent', many: 'Agents', article: 'den Agent' }
};

/** Fester, eindeutiger Name des Transfer-Pakets je Objekt (max. 65 Zeichen, Buchstabe am Anfang). */
export function transferSolutionName(obj: ITransferObject): string {
  return `pplf_xfer_${obj.kind}_${obj.id.replace(/[^a-zA-Z0-9]/g, '').substring(0, 32)}`;
}

/** Version aus Datum/Uhrzeit – steigt bei jedem Transfer (wichtig für Updates verwalteter Pakete im Ziel). */
export function transferVersion(now: Date): string {
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  return `1.0.${now.getFullYear()}${p(now.getMonth() + 1)}${p(now.getDate())}.${p(now.getHours())}${p(now.getMinutes())}`;
}

async function componentTypeOf(source: DataverseService, kind: ITransferObject['kind']): Promise<number> {
  if (kind === 'flow') {
    return 29;
  }
  if (kind === 'app') {
    return 300;
  }
  const code = await source.getEntityTypeCode('bot');
  if (code === undefined) {
    throw new Error('Agents werden in diesem Environment nicht unterstützt (Tabelle "bot" nicht gefunden).');
  }
  return code;
}

/**
 * Packt einen Flow, eine App oder einen Agent in ein (vorübergehendes) Transfer-Paket in der Quelle.
 * Benötigte Teile (Verbindungsreferenzen, Umgebungsvariablen, Agent-Bestandteile …) kommen automatisch mit.
 * Danach läuft der normale Solution-Transfer mit allen Prüfungen.
 */
export async function prepareTransferPackage(source: DataverseService, obj: ITransferObject): Promise<ISolution> {
  const uniqueName = transferSolutionName(obj);
  const friendly = `Transfer: ${obj.name}`;
  const componentType = await componentTypeOf(source, obj.kind);
  const existed = !!(await source.getSolutionByUniqueName(uniqueName));
  const solution = await source.ensureTransferSolution(uniqueName, friendly, transferVersion(new Date()));
  try {
    await source.addSolutionComponent(uniqueName, obj.id, componentType, true);
  } catch (e) {
    if (!existed) {
      await source.deleteSolution(solution.solutionid).then(() => undefined, () => undefined);
    }
    throw e;
  }
  return { ...solution, friendlyname: friendly };
}

/** Transfer-Paket in der Quelle wieder entfernen (die Komponenten selbst bleiben unverändert). */
export async function removeTransferPackage(source: DataverseService, solutionId: string): Promise<void> {
  await source.deleteSolution(solutionId);
}

/** Checkliste "Jetzt noch erledigen" nach einem erfolgreichen Transfer. */
export function nextSteps(kind: TransferKind, source: IEnvironment, target: IEnvironment, managed: boolean, agentId?: string): INextStep[] {
  const env = encodeURIComponent(target.id);
  const src = encodeURIComponent(source.id);
  const steps: INextStep[] = [];
  switch (kind) {
    case 'flow':
      steps.push({ text: 'Flow im Ziel öffnen und prüfen, ob er eingeschaltet ist und läuft.', url: `https://make.powerautomate.com/environments/${env}/flows`, linkText: 'Flows im Ziel' });
      steps.push({ text: 'Quell-Flow ausschalten, wenn er nicht mehr gebraucht wird – sonst lösen Trigger doppelt aus.', url: `https://make.powerautomate.com/environments/${src}/flows`, linkText: 'Flows in der Quelle' });
      steps.push({ text: 'Mitbesitzer und Ausführungsberechtigte im Ziel neu hinzufügen (werden nicht übertragen).' });
      break;
    case 'app':
      steps.push({ text: 'App im Ziel öffnen, Verbindungen bestätigen und kurz testen.', url: `https://make.powerapps.com/environments/${env}/apps`, linkText: 'Apps im Ziel' });
      steps.push({ text: 'App mit den Kolleginnen und Kollegen teilen (Freigaben werden nicht übertragen).' });
      steps.push({ text: 'Links, Teams-Registerkarten oder SharePoint-Einbettungen auf die App im Ziel umstellen.' });
      break;
    case 'agent':
      steps.push({
        text: 'Anmeldung (Authentifizierung) des Agents prüfen und ggf. neu einrichten.',
        url: agentId ? `https://copilotstudio.microsoft.com/environments/${env}/bots/${agentId}/overview` : `https://copilotstudio.microsoft.com/environments/${env}/bots`,
        linkText: 'Agent in Copilot Studio'
      });
      steps.push({ text: 'Kanäle neu aktivieren (z. B. Teams und Microsoft 365 Copilot, Website).' });
      steps.push({ text: 'Agent mit den Kolleginnen und Kollegen teilen.' });
      steps.push({ text: 'Hochgeladene Wissensdateien werden im Ziel neu eingelesen – das kann einige Minuten dauern.' });
      break;
    default:
      steps.push({ text: 'Solution im Ziel öffnen und prüfen, ob alle Apps und Flows wie erwartet funktionieren.', url: `https://make.powerapps.com/environments/${env}/solutions`, linkText: 'Solutions im Ziel' });
      steps.push({ text: 'Prüfen, ob die Flows eingeschaltet sind, und Apps mit Kolleginnen und Kollegen teilen.' });
  }
  if (!managed && kind !== 'solution') {
    steps.push({ text: 'Hinweis: Im Ziel liegt jetzt eine bearbeitbare Kopie. Weitere Transfers desselben Objekts aktualisieren diese Kopie.' });
  }
  return steps;
}
