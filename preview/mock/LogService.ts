import { IHistoryEntry } from '../../src/webparts/solutionTransfer/models/types';
export interface ILogEntry { title: string }
export class LogService {
  public async write(): Promise<void> { /* */ }
  public clearHistoryCache(): void { /* */ }
  public async getHistory(): Promise<{ items: IHistoryEntry[]; more: boolean }> {
    return { items: await this._items(), more: false };
  }
  private async _items(): Promise<IHistoryEntry[]> {
    await new Promise(r => setTimeout(r, 400));
    return [
      { id: 4, kind: 'flow', title: 'Urlaub – Antrag genehmigen', solutionName: 'pplf_xfer_flow_flow0', version: '1.0.20261201.1430', sourceEnv: 'PPLF Entwicklung', targetEnv: 'PPLF Test', managed: false, status: 'Erfolgreich', message: 'Cloud-Flow „Urlaub – Antrag genehmigen“ erfolgreich nach "PPLF Test" übertragen.', durationSec: 48, created: new Date(Date.now() - 600e3).toISOString(), author: 'Stefan' },
      { id: 3, kind: 'solution', title: 'Urlaubsantrag', solutionName: 'PPLF_Urlaubsantrag', version: '2.0.1.2', sourceEnv: 'PPLF Entwicklung', targetEnv: 'PPLF Produktion', managed: true, status: 'Erfolgreich', message: 'Urlaubsantrag 2.0.1.2 erfolgreich nach "PPLF Produktion" übertragen.', durationSec: 312, created: new Date(Date.now() - 3600e3).toISOString(), author: 'Stefan' },
      { id: 2, kind: 'solution', title: 'Fahrzeugbuchung', solutionName: 'PPLF_Fahrzeugbuchung', version: '1.0.0.12', sourceEnv: 'PPLF Entwicklung', targetEnv: 'PPLF Test', managed: true, status: 'Fehlgeschlagen', message: 'Import fehlgeschlagen: Fehlende Abhängigkeit: Tabelle pplf_fahrzeug (Solution PPLF_Stammdaten)', durationSec: 95, created: new Date(Date.now() - 86400e3).toISOString(), author: 'Stefan' },
      { id: 1, kind: 'agent', title: 'IT-Helpdesk-Agent', solutionName: 'pplf_xfer_agent_bot1', version: '1.0.20261129.0910', sourceEnv: 'PPLF Entwicklung', targetEnv: '–', managed: false, status: 'Nur Export', message: 'Export abgeschlossen.', durationSec: 41, created: new Date(Date.now() - 2 * 86400e3).toISOString(), author: 'Stefan' }
    ];
  }
}
