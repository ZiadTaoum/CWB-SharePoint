import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { getSP } from './pnpjsConfig';

import * as strings from 'StatisticsDashboardWebPartStrings';
import StatisticsDashboard from './components/StatisticsDashboard';
import { IStatisticsDashboardProps } from './components/IStatisticsDashboardProps';

export interface IStatisticsDashboardWebPartProps {
  description: string;
  dataSourcesJson?: string;
  customTemplate?: string;
  customCss?: string;
  chartsConfigJson?: string;
  filtersConfigJson?: string;
  siteRoot?: string;
  refreshInterval?: number;
}

export default class StatisticsDashboardWebPart extends BaseClientSideWebPart<IStatisticsDashboardWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IStatisticsDashboardProps> = React.createElement(
      StatisticsDashboard,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        dataSourcesJson: this.properties.dataSourcesJson,
        customTemplate: this.properties.customTemplate,
        customCss: this.properties.customCss,
        chartsConfigJson: this.properties.chartsConfigJson,
        filtersConfigJson: this.properties.filtersConfigJson,
        siteRoot: this.properties.siteRoot,
        refreshInterval: this.properties.refreshInterval
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    getSP(this.context, this.properties.siteRoot);
    const message = await this._getEnvironmentMessage();
    this._environmentMessage = message;
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: 'Basic Settings',
              groupFields: [
                PropertyPaneTextField('description', {
                  label: 'Description'
                }),
                PropertyPaneTextField('siteRoot', {
                  label: 'Site Root (Optional)',
                  description: 'e.g., /English or leave empty for current site'
                }),
                PropertyPaneSlider('refreshInterval', {
                  label: 'Auto-refresh Interval (seconds)',
                  min: 0,
                  max: 300,
                  step: 30,
                  value: this.properties.refreshInterval || 0,
                  showValue: true
                })
              ]
            },
            {
              groupName: 'Data Sources',
              groupFields: [
                PropertyPaneTextField('dataSourcesJson', {
                  label: 'Data Sources Configuration (JSON)',
                  description: 'JSON object defining data sources',
                  multiline: true,
                  rows: 10
                })
              ]
            },
            {
              groupName: 'Charts Configuration',
              groupFields: [
                PropertyPaneTextField('chartsConfigJson', {
                  label: 'Charts Configuration (JSON)',
                  description: 'JSON array defining charts',
                  multiline: true,
                  rows: 8
                })
              ]
            },
            {
              groupName: 'Filters Configuration',
              groupFields: [
                PropertyPaneTextField('filtersConfigJson', {
                  label: 'Filters Configuration (JSON)',
                  description: 'JSON array defining filters',
                  multiline: true,
                  rows: 6
                })
              ]
            },
            {
              groupName: 'Custom Template & Styling',
              groupFields: [
                PropertyPaneTextField('customTemplate', {
                  label: 'Custom HTML Template',
                  description: 'Use {{DataSourceKey.FieldName}} for dynamic data, {{Chart:ChartIndex}} for charts',
                  multiline: true,
                  rows: 10
                }),
                PropertyPaneTextField('customCss', {
                  label: 'Custom CSS',
                  multiline: true,
                  rows: 8
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
