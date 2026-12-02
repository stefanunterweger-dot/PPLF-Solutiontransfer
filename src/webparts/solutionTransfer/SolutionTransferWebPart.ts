import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { SPPermission } from '@microsoft/sp-page-context';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'SolutionTransferWebPartStrings';
import SolutionTransfer from './components/SolutionTransfer';
import { ISolutionTransferProps } from './components/ISolutionTransferProps';
import { PowerPlatformService } from './services/PowerPlatformService';
import { LogService } from './services/LogService';
import { AssetService } from './services/AssetService';
import { DEFAULT_DESIGN, normalizeDesign, type IDesignSettings } from './design/designSettings';
import { DEFAULT_HIDDEN_SOLUTIONS, parseHiddenPatterns, PREVIOUS_DEFAULT_HIDDEN_SOLUTIONS } from './services/solutionFilter';
import { APP_NAME, PREVIOUS_APP_NAMES } from './appName';
// Die Einstellungsseite (Farbwähler, Bildfeld …) wird nur beim Öffnen der Einstellungen geladen – nicht für jeden Leser
import type * as DesignPane from './propertyPane/designPage';
import type * as PaneFields from './propertyPane/customFields';

/** Design-Eigenschaften, die für Auswahlfelder einen gespeicherten Wert brauchen (SharePoint zeigt sonst keine Auswahl) */
const DESIGN_CHOICE_DEFAULTS: (keyof IDesignSettings)[] = [
  'designPreset', 'headerStyle', 'headerSize', 'logoMode', 'tileStyle', 'cardStyle', 'density', 'cornerRadius', 'headerShade', 'showStepper'
];
const FIRST_NAME_KEY = 'pplf-solutiontransfer-firstname-v2';

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function isGuid(value: unknown): value is string {
  return typeof value === 'string' && GUID_RE.test(value);
}

/** Nur https-Links ohne Leer-/Steuerzeichen (verhindert z. B. javascript:-Links aus dem Seiten-JSON) */
function safeHttpsUrl(value: unknown): string | undefined {
  const v = typeof value === 'string' ? value.trim() : '';
  return /^https:\/\/[^\s"'<>]+$/i.test(v) ? v : undefined;
}

export interface ISolutionTransferWebPartProps extends IDesignSettings {
  title: string;
  logListId: string;
  helpUrl: string;
  diagnosticsMode: boolean;
  defaultManaged: boolean;
  /** Stand der Standardwerte (2 = „nicht verwaltet“ als Standard-Exportart) */
  optionsVersion?: number;
  allowProductionTarget: boolean;
  allowUnmanagedToProduction: boolean;
  /** Ausgeblendete Solutions: ein Muster je Zeile (eindeutiger Name, * als Platzhalter) */
  hiddenSolutions: string;
  /** In der Standardumgebung nur eigene Solutions, Flows, Apps und Agents (Standard: an) */
  ownOnlyInDefault: boolean;
}

export default class SolutionTransferWebPart extends BaseClientSideWebPart<ISolutionTransferWebPartProps> {
  private _root: Root | undefined;
  private _powerPlatform!: PowerPlatformService;
  private _logService!: LogService;
  private _assets!: AssetService;
  private _firstName: string | undefined;
  private _disposed: boolean = false;
  private _designPane: typeof DesignPane | undefined;
  private _paneFields: typeof PaneFields | undefined;
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoading: boolean = false;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._powerPlatform = new PowerPlatformService(this.context.aadHttpClientFactory, this.context.pageContext.user.loginName || '');
    this._logService = new LogService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._assets = new AssetService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);

    // Bestehende Webparts haben noch keine Design-Werte → Standard eintragen (Auswahlfelder in SharePoint brauchen sie)
    const props = this.properties as unknown as Record<string, unknown>;
    DESIGN_CHOICE_DEFAULTS.forEach(k => {
      if (props[k] === undefined) {
        props[k] = (DEFAULT_DESIGN as unknown as Record<string, unknown>)[k];
      }
    });

    // Bestehende Webparts: Standard-Muster für ausgeblendete Solutions eintragen (in den Einstellungen sichtbar und änderbar)
    // Neuer App-Name: ein unverändert übernommener alter Standardtitel wird ersetzt (eigene Titel bleiben)
    if (typeof this.properties.title === 'string' && PREVIOUS_APP_NAMES.indexOf(this.properties.title.trim()) >= 0) {
      this.properties.title = APP_NAME;
    }
    // Neuer Standard: „nicht verwaltet“ (einmalig für bestehende Webparts; danach gilt die Einstellung)
    if (!(Number(this.properties.optionsVersion) >= 2)) {
      this.properties.defaultManaged = false;
      this.properties.optionsVersion = 2;
    }
    // Bestehende Webparts: „nur eigene in der Standardumgebung“ ist standardmäßig an
    if (typeof this.properties.ownOnlyInDefault !== 'boolean') {
      this.properties.ownOnlyInDefault = true;
    }
    // Ein unverändert übernommener früherer Standard wird auf den neuen gehoben (selbst angepasste Listen bleiben unverändert)
    if (typeof this.properties.hiddenSolutions !== 'string' ||
      PREVIOUS_DEFAULT_HIDDEN_SOLUTIONS.indexOf(this.properties.hiddenSolutions.replace(/\r/g, '').trim()) >= 0) {
      this.properties.hiddenSolutions = DEFAULT_HIDDEN_SOLUTIONS.join('\n');
    }

    this._loadFirstName();
  }

  /** Vorname für die Begrüßung – nur wenn die Begrüßung {vorname} enthält; einmal pro Sitzung abgefragt */
  private _loadFirstName(): void {
    if (!/\{vorname\}/i.test(normalizeDesign(this.properties).greeting)) {
      return;
    }
    try {
      const cached = sessionStorage.getItem(this._firstNameKey());
      if (cached !== null) {
        this._firstName = cached || undefined;
        return;
      }
    } catch {
      // Speicher nicht verfügbar
    }
    this._assets.getMyFirstName(this.context.pageContext.user.loginName, this.context.pageContext.user.displayName)
      .then(name => {
        // Auch ein leeres Ergebnis merken – sonst fragt jeder Seitenaufruf erneut nach
        try { sessionStorage.setItem(this._firstNameKey(), name || ''); } catch { /* egal */ }
        if (name && !this._disposed && this._root) {
          this._firstName = name;
          this.render();
        }
      }, () => undefined);
  }

  private _userSpId(): number | undefined {
    const legacy = this.context.pageContext.legacyPageContext as { userId?: unknown } | undefined;
    const id = legacy ? Number(legacy.userId) : NaN;
    return isFinite(id) && id > 0 ? id : undefined;
  }

  private _canManageSite(): boolean {
    try {
      const perms = this.context.pageContext.web.permissions;
      return !!perms && perms.hasPermission(SPPermission.manageWeb);
    } catch {
      return false;
    }
  }

  private _firstNameKey(): string {
    return `${FIRST_NAME_KEY}:${(this.context.pageContext.user.loginName || '').toLowerCase()}`;
  }

  protected async loadPropertyPaneResources(): Promise<void> {
    if (!this._designPane) {
      this._designPane = await import(/* webpackChunkName: 'pplf-design-pane' */ './propertyPane/designPage');
      this._paneFields = await import(/* webpackChunkName: 'pplf-design-pane' */ './propertyPane/customFields');
    }
  }

  public render(): void {
    const element: React.ReactElement<ISolutionTransferProps> = React.createElement(SolutionTransfer, {
      title: typeof this.properties.title === 'string' ? this.properties.title : '',
      // Eigenschaften können per Seiten-JSON beliebige Werte enthalten → hart prüfen, nicht nur in der Eingabemaske
      logListId: isGuid(this.properties.logListId) ? this.properties.logListId : '',
      helpUrl: safeHttpsUrl(this.properties.helpUrl),
      diagnosticsMode: !!this.properties.diagnosticsMode,
      defaultManaged: this.properties.defaultManaged === true,
      allowProductionTarget: this.properties.allowProductionTarget !== false,
      allowUnmanagedToProduction: !!this.properties.allowUnmanagedToProduction,
      hiddenSolutions: parseHiddenPatterns(this.properties.hiddenSolutions),
      ownOnlyInDefault: this.properties.ownOnlyInDefault !== false,
      userDisplayName: this.context.pageContext.user.displayName,
      userLogin: this.context.pageContext.user.loginName || '',
      userSpId: this._userSpId(),
      // Diagnose nur für Personen, die die Website verwalten dürfen (nicht für alle Leser)
      canManageSite: this._canManageSite(),
      aadHttpClientFactory: this.context.aadHttpClientFactory,
      powerPlatform: this._powerPlatform,
      logService: this._logService,
      design: this._designSettings(),
      firstName: this._firstName,
      instanceId: this.instanceId
    });

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  protected onPropertyPaneConfigurationStart(): void {
    if (this._listOptions.length > 0 || this._listsLoading) {
      return;
    }
    this._listsLoading = true;
    this._logService.getLists()
      .then(lists => {
        this._listOptions = [
          { key: '', text: strings.LogListNone },
          ...lists.map(l => ({ key: l.id, text: l.title }))
        ];
      })
      .catch(() => {
        this._listOptions = [{ key: '', text: strings.LogListNone }];
      })
      .then(() => {
        this._listsLoading = false;
        this.context.propertyPane.refresh();
      }, () => undefined);
  }

  /** Nur die Design-Eigenschaften (für die Komponente) */
  private _designSettings(): IDesignSettings {
    const p = this.properties;
    return {
      designPreset: p.designPreset, primaryColor: p.primaryColor, accentColor: p.accentColor, pageColor: p.pageColor,
      pageImage: p.pageImage, headerStyle: p.headerStyle, headerImage: p.headerImage, headerShade: p.headerShade,
      headerSize: p.headerSize, logoMode: p.logoMode, logoUrl: p.logoUrl, subtitle: p.subtitle, greeting: p.greeting, welcomeTitle: p.welcomeTitle,
      welcomeText: p.welcomeText, tileStyle: p.tileStyle, cornerRadius: p.cornerRadius, cardStyle: p.cardStyle, density: p.density,
      fontFamily: p.fontFamily, showStepper: p.showStepper
    };
  }

  /**
   * Design-Vorlage gewählt → zugehörige Werte setzen. Wird eine Vorlagen-Eigenschaft einzeln geändert,
   * steht die Vorlage danach auf "Eigenes Design".
   */
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: unknown, newValue: unknown): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (this._designPane && this._designPane.applyDesignChange(this.properties, propertyPath, oldValue, newValue)) {
      this.context.propertyPane.refresh();
      this.render();
    }
    if (propertyPath === 'greeting' && !this._firstName) {
      this._loadFirstName();
    }
  }

  protected onDispose(): void {
    this._disposed = true;
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.GeneralGroupName,
              groupFields: [
                PropertyPaneTextField('title', { label: strings.TitleFieldLabel }),
                PropertyPaneToggle('defaultManaged', { label: strings.DefaultManagedLabel, onText: 'Ja', offText: 'Nein' }),
                PropertyPaneToggle('ownOnlyInDefault', { label: strings.OwnOnlyInDefaultLabel, onText: 'An', offText: 'Aus' }),
                PropertyPaneTextField('hiddenSolutions', {
                  label: strings.HiddenSolutionsLabel,
                  description: strings.HiddenSolutionsDescription,
                  multiline: true,
                  rows: 4,
                  onGetErrorMessage: (v: string) => (v || '').split(/[\r\n,;]+/).some(p => !!p.trim() && !/^[A-Za-z0-9_*?]+$/.test(p.trim()))
                    ? strings.HiddenSolutionsInvalid : ''
                }),
                PropertyPaneTextField('helpUrl', {
                  label: strings.HelpUrlLabel,
                  description: strings.HelpUrlDescription,
                  placeholder: 'https://…',
                  onGetErrorMessage: (v: string) => !v || /^https:\/\//i.test(v.trim()) ? '' : strings.HelpUrlInvalid
                })
              ]
            },
            {
              groupName: strings.SafetyGroupName,
              groupFields: [
                PropertyPaneToggle('allowProductionTarget', { label: strings.AllowProductionLabel, onText: 'Ja', offText: 'Nein' }),
                PropertyPaneToggle('allowUnmanagedToProduction', { label: strings.AllowUnmanagedToProductionLabel, onText: 'Ja', offText: 'Nein' }),
                PropertyPaneToggle('diagnosticsMode', { label: strings.DiagnosticsModeLabel, onText: 'An', offText: 'Aus' }),
                ...(this._paneFields ? [this._paneFields.PropertyPaneHint('diagnosticsHint', strings.DiagnosticsModeHint)] : [])
              ]
            },
            {
              groupName: strings.LogGroupName,
              groupFields: [
                PropertyPaneDropdown('logListId', {
                  label: strings.LogListFieldLabel,
                  options: this._listOptions.length > 0 ? this._listOptions : [{ key: '', text: 'Listen werden geladen …' }],
                  disabled: this._listsLoading
                }),
                ...(this._paneFields ? [this._paneFields.PropertyPaneHint('logListHint', strings.LogListHint)] : [])
              ]
            }
          ]
        },
        ...(this._designPane ? [this._designPane.buildDesignPage(this.properties, {
          upload: (file: File, purpose: string) => this._assets.uploadImage(file, purpose),
          allowedImageOrigin: new URL(this.context.pageContext.web.absoluteUrl).origin
        })] : [])
      ]
    };
  }
}
