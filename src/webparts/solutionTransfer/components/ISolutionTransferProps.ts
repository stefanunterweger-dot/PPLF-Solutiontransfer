import { AadHttpClientFactory } from '@microsoft/sp-http';
import { PowerPlatformService } from '../services/PowerPlatformService';
import { LogService } from '../services/LogService';

export interface ISolutionTransferProps {
  title: string;
  logListId: string;
  defaultManaged: boolean;
  allowProductionTarget: boolean;
  allowUnmanagedToProduction: boolean;
  isDarkTheme: boolean;
  userDisplayName: string;
  aadHttpClientFactory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
  logService: LogService;
}
