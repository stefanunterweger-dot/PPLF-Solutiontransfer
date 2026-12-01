import { IHistoryEntry } from '../../src/webparts/solutionTransfer/models/types';
export interface ILogEntry { title: string }
export class LogService {
  public async write(): Promise<void> { /* */ }
  public async getHistory(): Promise<IHistoryEntry[]> {
    await new Promise(r => setTimeout(r, 400));
    return [
      { id: 3, title: 'Urlaubsantrag', solutionName: 'PPLF_Urlaubsantrag', version: '2.0.1.2', sourceEnv: 'PPLF Entwicklung', targetEnv: 'PPLF Produktion', managed: true, status: 'Erfolgreich', message: 'Urlaubsantrag 2.0.1.2 erfolgreich nach "PPLF Produktion" übertragen.', durationSec: 312, created: new Date(Date.now() - 3600e3).toISOString(), author: 'Stefan' },
      { id: 2, title: 'Fahrzeugbuchung', solutionName: 'PPLF_Fahrzeugbuchung', version: '1.0.0.12', sourceEnv: 'PPLF Entwicklung', targetEnv: 'PPLF Test', managed: true, status: 'Fehlgeschlagen', message: 'Import fehlgeschlagen: Fehlende Abhängigkeit: Tabelle pplf_fahrzeug (Solution PPLF_Stammdaten)', durationSec: 95, created: new Date(Date.now() - 86400e3).toISOString(), author: 'Stefan' },
      { id: 1, title: 'CoE Cockpit Helfer', solutionName: 'PPLF_CoECockpit', version: '1.4.2.7', sourceEnv: 'PPLF Entwicklung', targetEnv: '–', managed: false, status: 'Nur Export', message: 'Export abgeschlossen.', durationSec: 41, created: new Date(Date.now() - 2 * 86400e3).toISOString(), author: 'Stefan' }
    ];
  }
}
