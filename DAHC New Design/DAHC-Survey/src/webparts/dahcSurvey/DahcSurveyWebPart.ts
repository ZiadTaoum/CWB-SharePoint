import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";

import * as strings from 'DahcSurveyWebPartStrings';
import DahcSurvey from './components/DahcSurvey';
import { IDahcSurveyProps } from './components/IDahcSurveyProps';

export interface IDahcSurveyWebPartProps {
  description: string;
  surveyListName: string;
  webpartTitle: string;
}

export default class DahcSurveyWebPart extends BaseClientSideWebPart<IDahcSurveyWebPartProps> {
  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private sp: SPFI;
  private _availableLists: { key: string, text: string }[] = [];

  protected async onInit(): Promise<void> {
    await this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });

    // Initialize PnP JS
    this.sp = spfi().using(SPFx(this.context));
    
    // Get all lists to populate dropdown
    try {
      const lists = await this.sp.web.lists();
      interface IList {
        Title: string;
        BaseTemplate: number;
      }

      this._availableLists = (lists as IList[])
        .filter((list: IList) => list.BaseTemplate === 102) // Filter only survey lists
        .map((list: IList) => ({
          key: list.Title,
          text: list.Title
        }));
      
      // If no survey lists were found, include all lists as fallback
      if (this._availableLists.length === 0) {
        interface IAvailableList {
          key: string;
          text: string;
        }

        this._availableLists = lists.map((list: IList): IAvailableList => ({
          key: list.Title,
          text: `${list.Title} (${list.BaseTemplate})`
        }));
      }
    } catch (error) {
      console.error("Error loading lists:", error);
    }
  }

  public render(): void {
    const element: React.ReactElement<IDahcSurveyProps> = React.createElement(
      DahcSurvey,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        surveyListName: this.properties.surveyListName,
        webpartTitle: this.properties.webpartTitle,
        context: this.context,
        sp: this.sp
      }
    );

    ReactDom.render(element, this.domElement);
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
                PropertyPaneTextField('webpartTitle', {
                  label: "Web Part Title",
                  description: "Leave blank to use survey name"
                }),
                PropertyPaneDropdown('surveyListName', {
                  label: "Survey List",
                  options: this._availableLists,
                  selectedKey: this.properties.surveyListName
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
