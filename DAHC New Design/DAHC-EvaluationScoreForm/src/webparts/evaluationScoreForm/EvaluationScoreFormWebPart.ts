import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'EvaluationScoreFormWebPartStrings';
import EvaluationScoreForm from './components/EvaluationScoreForm';
import { IEvaluationScoreFormProps } from './components/IEvaluationScoreFormProps';

export interface IEvaluationScoreFormWebPartProps {
  description: string;
  headerHtml: string;
  bodyHtml: string;
  footerHtml: string;
  customCss: string;
  customJs: string;
}

export default class EvaluationScoreFormWebPart extends BaseClientSideWebPart<IEvaluationScoreFormWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IEvaluationScoreFormProps> = React.createElement(
      EvaluationScoreForm,
      {
        description: this.properties.description,
        headerHtml: this.properties.headerHtml,
        bodyHtml: this.properties.bodyHtml,
        footerHtml: this.properties.footerHtml,
        customCss: this.properties.customCss,
        customJs: this.properties.customJs,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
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
    if (this._root) {
      this._root.unmount();
      this._root = undefined;
    }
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
                PropertyPaneTextField('headerHtml', {
                  label: 'Form header HTML',
                  multiline: true,
                  resizable: true
                }),
                PropertyPaneTextField('bodyHtml', {
                  label: 'Form body HTML',
                  multiline: true,
                  resizable: true
                }),
                PropertyPaneTextField('footerHtml', {
                  label: 'Form body footer HTML',
                  multiline: true,
                  resizable: true
                }),
                PropertyPaneTextField('customCss', {
                  label: 'Custom CSS',
                  multiline: true,
                  resizable: true
                }),
                PropertyPaneTextField('customJs', {
                  label: 'Custom JS',
                  multiline: true,
                  resizable: true
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
