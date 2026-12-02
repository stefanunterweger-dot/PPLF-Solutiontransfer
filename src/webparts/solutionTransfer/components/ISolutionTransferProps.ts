import type { IDesignSettings } from '../design/designSettings';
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
  /** Ausgeblendete Solutions (Muster für eindeutige Namen, * als Platzhalter) */
  hiddenSolutions?: string[];
  /** In der Standardumgebung nur selbst angelegte Solutions bzw. eigene Flows/Apps/Agents (Standard: an) */
  ownOnlyInDefault?: boolean;
  userDisplayName: string;
  /** Anmeldename (für Merker je Benutzer im Browser-Speicher) */
  userLogin: string;
  /** SharePoint-Benutzer-ID (Verlauf: nur eigene Einträge) */
  userSpId?: number;
  /** Darf die Website verwalten (Diagnose-Reiter nur dann) */
  canManageSite?: boolean;
  aadHttpClientFactory: AadHttpClientFactory;
  powerPlatform: PowerPlatformService;
  logService: LogService;
  /** Design aus den Webpart-Einstellungen (Seite "Design"); fehlt → ÖBB-Standard */
  design?: IDesignSettings;
  /** Vorname für die Begrüßung (aus dem SharePoint-Benutzerprofil) */
  firstName?: string;
  /** Eindeutige Webpart-Instanz (für CSS-Variablen in Dialogen/Panels) */
  instanceId?: string;
}
