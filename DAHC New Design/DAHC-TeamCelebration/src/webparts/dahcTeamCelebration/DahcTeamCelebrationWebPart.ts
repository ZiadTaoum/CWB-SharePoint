import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'DahcTeamCelebrationWebPartStrings';
import DahcTeamCelebration from './components/DahcTeamCelebration';
import { IDahcTeamCelebrationProps } from './components/IDahcTeamCelebrationProps';

export interface IDahcTeamCelebrationWebPartProps {
  customCss?: string;
  siteRoot: string;
  description: string;
  pageSize?: number;
  enablePagination?: boolean;
  employeeEmail?: string;
}

export default class DahcTeamCelebrationWebPart extends BaseClientSideWebPart<IDahcTeamCelebrationWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IDahcTeamCelebrationProps> = React.createElement(
      DahcTeamCelebration,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        siteRoot: this.properties.siteRoot,
        pageSize: this.properties.pageSize,
        enablePagination: this.properties.enablePagination,
        customCss: this.properties.customCss,
        employeeEmail: this.properties.employeeEmail
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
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
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                }),
                PropertyPaneTextField("siteRoot", {
                  label: "Site Root (leave empty for current site)"
                }),
                PropertyPaneToggle('enablePagination', {
                  label: 'Enable pagination',
                  onText: 'Enabled',
                  offText: 'Disabled'
                }),
                PropertyPaneSlider('pageSize', {
                  label: 'Items per page (Only In Home)',
                  min: 2, max: 30, step: 2,
                  value: 10,
                  // disabled: this.properties.enablePagination == true
                }),
                PropertyPaneTextField("customCss", { label: "Custom CSS", multiline: true, resizable: true }),
                PropertyPaneTextField("employeeEmail", {
                  label: "Employee Email (filter celebrations)"
                }),

              ]
            }
          ]
        }
      ]
    };
  }
}
