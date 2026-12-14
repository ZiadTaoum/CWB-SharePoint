import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'DahcMyCoursesWebPartStrings';
import DahcMyCourses from './components/DahcMyCourses';
import { IDahcMyCoursesProps } from './components/IDahcMyCoursesProps';

export interface IDahcMyCoursesWebPartProps {
  description: string;
}

export default class DahcMyCoursesWebPart extends BaseClientSideWebPart<IDahcMyCoursesProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IDahcMyCoursesProps> = React.createElement(
      DahcMyCourses,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        context: this.context,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        spHttpClient: this.context.spHttpClient,

        BaseCoursesUrl: this.properties.BaseCoursesUrl,
        Email: this.properties.Email,
        viewAllUrl:this.properties.viewAllUrl,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        pageSize: this.properties.pageSize,
        enablePagination: this.properties.enablePagination,
        pageNumber: this.properties.pageNumber,
        noItemsHtml: this.properties.noItemsHtml// Provide a default or actual value for noItemsHtml, as required by IDahcMyCoursesProps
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
                PropertyPaneTextField("noItemsHtml", {
                  label: "No Items HTML",
                  multiline: true,
                  resizable: true,
                  description: "HTML to display when no items are found"
                }),
                PropertyPaneTextField("Email", {
                  label: "Email For Test",
                  description: ""
                }),
                PropertyPaneTextField("viewAllUrl", {
                  label: "View All Courses Url",
                  description: ""
                }),
                PropertyPaneTextField("BaseCoursesUrl", {
                  label: "Base Courses Url",
                  description: ""
                }),
                PropertyPaneToggle('enablePagination', {
                  label: 'Enable pagination',
                  onText: 'Enabled',
                  offText: 'Disabled'
                }),
                PropertyPaneSlider('pageSize', {
                  label: 'Items per page (Only In Home)',
                  min: 1, max: 30, step: 1,
                  value: 20,
                  // disabled: this.properties.enablePagination == true
                }),
                PropertyPaneTextField('pageNumber', {
                  label: 'Page Number (Only In Home)',
                  disabled: this.properties.enablePagination == true
                }),

              ]
            }
          ]
        }
      ]
    };
  }
}
