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

export interface ISolutionTransferWebPartProps {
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
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoading: boolean = false;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._powerPlatform = new PowerPlatformService(this.context.aadHttpClientFactory);
    this._logService = new LogService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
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
      logService: this._logService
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
        }
      ]
    };
  }
}
