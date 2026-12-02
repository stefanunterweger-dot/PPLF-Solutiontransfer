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
  return `1.0.${now.getUTCFullYear()}${p(now.getUTCMonth() + 1)}${p(now.getUTCDate())}.${p(now.getUTCHours())}${p(now.getUTCMinutes())}`;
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
  // Liegen gebliebene eigene Hilfs-Lösungen (z. B. nach geschlossenem Tab) aufräumen – Best effort
  await source.deleteStaleTransferPackages(uniqueName, 2).then(() => undefined, () => undefined);
  const { solution, existed } = await source.ensureTransferSolution(uniqueName, friendly, transferVersion(new Date()));
  try {
    await source.addSolutionComponent(uniqueName, obj.id, componentType, true);
    // Verwaltete Tabellen (System-/fremde Solutions) nicht mitschicken
    await source.removeManagedTables(uniqueName, solution.solutionid).then(() => undefined, () => undefined);
  } catch (e) {
    if (!existed) {
      await source.deleteSolution(solution.solutionid).then(() => undefined, () => undefined);
    }
    throw e;
  }
  // Inhalt des Pakets hat sich geändert → zwischengespeicherte Analysen dieser Umgebung verwerfen
  source.invalidateAnalysis(true);
  return { ...solution, friendlyname: friendly };
}

/** Transfer-Paket in der Quelle wieder entfernen (die Komponenten selbst bleiben unverändert). */
export async function removeTransferPackage(source: DataverseService, solutionId: string): Promise<void> {
  await source.deleteSolution(solutionId);
}

/** Checkliste "Jetzt noch erledigen" nach einem erfolgreichen Transfer. */
export function nextSteps(
  kind: TransferKind, source: IEnvironment, target: IEnvironment, managed: boolean, agentId?: string,
  issues?: { agentNotPublished?: boolean; licenseMissing?: boolean; targetNotPublished?: boolean; cleanupFailed?: string }
): INextStep[] {
  const env = encodeURIComponent(target.id);
  const src = encodeURIComponent(source.id);
  const steps: INextStep[] = [];
  const agentUrl = agentId ? `https://copilotstudio.microsoft.com/environments/${env}/bots/${agentId}/overview` : `https://copilotstudio.microsoft.com/environments/${env}/bots`;
  if (issues?.licenseMissing) {
    steps.push({ text: 'Wichtig: In der Ziel-Umgebung fehlt die Copilot-Studio-Kapazität. Bitte beim Admin anfragen und danach den Agent veröffentlichen.', url: agentUrl, linkText: 'Agent in Copilot Studio' });
  } else if (issues?.agentNotPublished) {
    steps.push({ text: 'Wichtig: Der Agent konnte nicht automatisch veröffentlicht werden – bitte in Copilot Studio auf „Veröffentlichen“ klicken.', url: agentUrl, linkText: 'Agent in Copilot Studio' });
  }
  if (issues?.targetNotPublished) {
    steps.push({ text: 'Wichtig: Im Ziel „Alle Anpassungen veröffentlichen“ ausführen (hat automatisch nicht geklappt).', url: `https://make.powerapps.com/environments/${env}/solutions`, linkText: 'Lösungen im Ziel' });
  }
  if (issues?.cleanupFailed) {
    steps.push({ text: `Die Hilfs-Lösung „${issues.cleanupFailed}“ in der Quelle konnte nicht gelöscht werden. Bitte unter „Lösungen“ löschen – dein Objekt bleibt dabei erhalten.`, url: `https://make.powerapps.com/environments/${src}/solutions`, linkText: 'Lösungen in der Quelle' });
  }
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
      steps.push({ text: 'Anmeldung (Authentifizierung) des Agents prüfen und ggf. neu einrichten.', url: agentUrl, linkText: 'Agent in Copilot Studio' });
      steps.push({ text: 'Kanäle neu aktivieren (z. B. Teams und Microsoft 365 Copilot, Website).' });
      steps.push({ text: 'Agent mit den Kolleginnen und Kollegen teilen.' });
      steps.push({ text: 'Hochgeladene Wissensdateien werden im Ziel neu eingelesen – das kann einige Minuten dauern.' });
      break;
    default:
      steps.push({ text: 'Solution im Ziel öffnen und prüfen, ob alle Apps und Flows wie erwartet funktionieren.', url: `https://make.powerapps.com/environments/${env}/solutions`, linkText: 'Solutions im Ziel' });
      steps.push({ text: 'Prüfen, ob die Flows eingeschaltet sind, und Apps mit Kolleginnen und Kollegen teilen.' });
  }
  if (kind !== 'solution') {
    steps.push({
      text: managed
        ? 'Gut zu wissen: Im Ziel liegt eine schreibgeschützte Version in der Lösung „Transfer: …“. Diese Lösung bitte nicht löschen – sie hält das Objekt. Änderungen machst du in der Quelle und überträgst danach neu.'
        : 'Gut zu wissen: Änderungen machst du am besten in der Quelle und überträgst danach neu. Änderungen direkt im Ziel werden beim nächsten Transfer überschrieben.'
    });
  }
  return steps;
}
