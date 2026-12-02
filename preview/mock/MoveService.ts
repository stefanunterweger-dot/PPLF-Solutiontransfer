/* Vorschau-Attrappe für „Verschieben“: fester Beispielplan und Beispielbericht (keine echten Aufrufe). */
import { IEnvironment, ILogLine, ISolution, StepStatus } from '../../src/webparts/solutionTransfer/models/types';
import { ICleanupReport, IMoveItem, IMovePlan, keepOf } from '../../src/webparts/solutionTransfer/services/movePlan';

const wait = (ms: number): Promise<void> => new Promise(r => setTimeout(r, ms));

const item = (id: string, kind: IMoveItem['kind'], name: string, componentType: number): IMoveItem => ({ id, kind, name, componentType });

export async function analyzeMove(_dv: unknown, solution: ISolution): Promise<IMovePlan> {
  await wait(900);
  return {
    solutionId: solution.solutionid, blockedByTables: false, tooLarge: false, edges: [],
    toDelete: [
      item('f1', 'cloudflow', 'Fahrzeug buchen', 29), item('f2', 'cloudflow', 'Buchung bestätigen', 29),
      item('a1', 'canvasapp', 'Fahrzeugbuchung', 300),
      item('v1', 'envvar', 'Fuhrpark-Liste', 380),
      item('r1', 'connref', 'Fahrzeug – SharePoint', 10100), item('r2', 'connref', 'Fahrzeug – Outlook', 10100)
    ],
    kept: [
      { item: item('f3', 'cloudflow', 'Erinnerung Rückgabe', 29), keep: keepOf('usedBy', 'wird von Canvas-App „Fuhrpark Cockpit“ verwendet') },
      { item: item('r3', 'connref', 'Fahrzeug – Teams', 10100), keep: keepOf('usedByKept', 'wird von „Erinnerung Rückgabe“ verwendet, das bestehen bleibt', true) },
      { item: item('v2', 'envvar', 'Standort-URL', 380), keep: keepOf('otherSolution', 'ist auch in der Solution „Fuhrpark Basis“ enthalten') }
    ]
  };
}

export const MOVE_STEPS: { key: string; label: string }[] = [
  { key: 'moveCheck', label: 'Löschumfang erneut prüfen und mit dem Ziel abgleichen' },
  { key: 'moveDelete', label: 'Flows, Apps, Agents, Variablen und Verbindungsreferenzen in der Quelle löschen' },
  { key: 'deleteSource', label: 'Solution in der Quelle löschen' },
  { key: 'moveConnections', label: 'Nicht mehr verwendete Verbindungen löschen' }
];

export async function executeMove(ctx: {
  source: IEnvironment; solution: ISolution; onStep: (k: string, s: StepStatus, d?: string) => void; onLog: (l: ILogLine['level'], t: string) => void;
}): Promise<ICleanupReport> {
  for (const s of MOVE_STEPS) {
    ctx.onStep(s.key, 'running');
    await wait(500);
    ctx.onStep(s.key, 'done');
  }
  ctx.onLog('success', 'Gelöscht: 2 Cloud-Flows, 1 Canvas-App, 1 Umgebungsvariable, 2 Verbindungsreferenzen.');
  return {
    deleted: [{ kind: 'cloudflow', name: 'Fahrzeug buchen' }, { kind: 'cloudflow', name: 'Buchung bestätigen' }, { kind: 'canvasapp', name: 'Fahrzeugbuchung' },
      { kind: 'envvar', name: 'Fuhrpark-Liste' }, { kind: 'connref', name: 'Fahrzeug – SharePoint' }, { kind: 'connref', name: 'Fahrzeug – Outlook' }],
    kept: [
      { kindLabel: 'Cloud-Flow', name: 'Erinnerung Rückgabe', text: 'wird von Canvas-App „Fuhrpark Cockpit“ verwendet', final: true },
      { kindLabel: 'Umgebungsvariable', name: 'Standort-URL', text: 'ist auch in der Solution „Fuhrpark Basis“ enthalten', final: true }
    ],
    failed: [], reEnabled: [], leftOff: [], containerDeleted: true,
    connectionsDeleted: ['vorschau@contoso.com (Office 365 Outlook)'],
    connectionsKept: [{ name: 'vorschau@contoso.com (SharePoint)', text: 'wird von der Verbindungsreferenz „Intranet – SharePoint“ verwendet' }]
  };
}
