import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneLabel,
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
import { applyDesignChange, buildDesignPage } from './propertyPane/designPage';
import type { IDesignSettings } from './design/designSettings';

export interface ISolutionTransferWebPartProps extends IDesignSettings {
  title: string;
  logListId: string;
  helpUrl: string;
  diagnosticsMode: boolean;
  defaultManaged: boolean;
  allowProductionTarget: boolean;
  allowUnmanagedToProduction: boolean;
}

export default class SolutionTransferWebPart extends BaseClientSideWebPart<ISolutionTransferWebPartProps> {
  private _root: Root | undefined;
  private _powerPlatform!: PowerPlatformService;
  private _logService!: LogService;
  private _assets!: AssetService;
  private _firstName: string | undefined;
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoading: boolean = false;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._powerPlatform = new PowerPlatformService(this.context.aadHttpClientFactory);
    this._logService = new LogService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    this._assets = new AssetService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    // Vorname für die Begrüßung aus dem Benutzerprofil (blockiert den Start nicht)
    this._assets.getMyFirstName(this.context.pageContext.user.displayName)
      .then(name => { if (name) { this._firstName = name; this.render(); } }, () => undefined);
  }

  public render(): void {
    const element: React.ReactElement<ISolutionTransferProps> = React.createElement(SolutionTransfer, {
      title: this.properties.title,
      logListId: this.properties.logListId,
      helpUrl: (this.properties.helpUrl || '').trim() || undefined,
      diagnosticsMode: !!this.properties.diagnosticsMode,
      defaultManaged: this.properties.defaultManaged !== false,
      allowProductionTarget: this.properties.allowProductionTarget !== false,
      allowUnmanagedToProduction: !!this.properties.allowUnmanagedToProduction,
      userDisplayName: this.context.pageContext.user.displayName,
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
    if (applyDesignChange(this.properties, propertyPath, oldValue, newValue)) {
      this.context.propertyPane.refresh();
      this.render();
    }
  }

  protected onDispose(): void {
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
                PropertyPaneLabel('diagnosticsHint', { text: strings.DiagnosticsModeHint })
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
                PropertyPaneLabel('logListHint', { text: strings.LogListHint })
              ]
            }
          ]
        },
        buildDesignPage(this.properties, {
          upload: (file: File, purpose: string) => this._assets.uploadImage(file, purpose)
        })
      ]
    };
  }
}
