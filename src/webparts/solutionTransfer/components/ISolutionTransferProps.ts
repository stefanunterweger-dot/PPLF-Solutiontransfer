import { AadHttpClientFactory } from '@microsoft/sp-http';
import { PowerPlatformService } from '../services/PowerPlatformService';
import { LogService } from '../services/LogService';

export interface ISolutionTransferProps {
  title: string;
  logListId: string;
  /** Optionaler Link für Rechte-Anfragen (Formular, Ticket, Kontakt) */
  helpUrl?: string;
  /** Diagnosemodus für Admins (Tab "Diagnose") */
  diagnosticsMode?: boolean;
  defaultManaged: boolean;
  allowProductionTarget: boolean;
  allowUnmanagedToProduction: boolean;
  userDisplayName: string;
  aadHttpClientFactory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
  logService: LogService;
}
