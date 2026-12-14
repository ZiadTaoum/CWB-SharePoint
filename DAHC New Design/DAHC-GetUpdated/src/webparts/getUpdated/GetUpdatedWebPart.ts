import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'GetUpdatedWebPartStrings';
import GetUpdated from './components/GetUpdated';
import { IGetUpdatedProps } from './components/IGetUpdatedProps';

export interface IGetUpdatedWebPartProps {
  description: string;
  eventsViewAllUrl: string;
  newsViewAllUrl: string;
  announcementsViewAllUrl: string;
  newsFilterConditions: string;
  eventsFilterConditions: string;
  announcementsFilterConditions: string;
  noEventsFoundHtml: string;
  noNewsFoundHtml: string;
  noAnnouncementsFoundHtml: string;
  noUpdatesFoundHtml: string;
}

export default class GetUpdatedWebPart extends BaseClientSideWebPart<IGetUpdatedWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IGetUpdatedProps> = React.createElement(
      GetUpdated,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl,  // Use web URL instead of site URL to support subsites
        eventsViewAllUrl: this.properties.eventsViewAllUrl,
        newsViewAllUrl: this.properties.newsViewAllUrl,
        announcementsViewAllUrl: this.properties.announcementsViewAllUrl,
        newsFilterConditions: this.properties.newsFilterConditions || '',
        eventsFilterConditions: this.properties.eventsFilterConditions || '',
        announcementsFilterConditions: this.properties.announcementsFilterConditions || '',
        noEventsFoundHtml: this.properties.noEventsFoundHtml || '',
        noNewsFoundHtml: this.properties.noNewsFoundHtml || '',
        noAnnouncementsFoundHtml: this.properties.noAnnouncementsFoundHtml || '',
        noUpdatesFoundHtml: this.properties.noUpdatesFoundHtml || '',
        context: this.context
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
                })
              ]
            },
            {
              groupName: 'View All Links',
              groupFields: [
                PropertyPaneTextField('eventsViewAllUrl', {
                  label: 'Events View All URL',
                  placeholder: 'Enter URL for Events View All'
                }),
                PropertyPaneTextField('newsViewAllUrl', {
                  label: 'News View All URL',
                  placeholder: 'Enter URL for News View All'
                }),
                PropertyPaneTextField('announcementsViewAllUrl', {
                  label: 'Announcements View All URL',
                  placeholder: 'Enter URL for Announcements View All'
                })
              ]
            },
            {
              groupName: 'Filtering',
              groupFields: [
                PropertyPaneTextField('newsFilterConditions', {
                  label: 'News Filter Conditions',
                  description: 'Filter news items (e.g., "Status=Published"). One condition per line. Use operators: =, !=, contains, not contains, >, <, between',
                  multiline: true,
                  rows: 3
                }),
                PropertyPaneTextField('eventsFilterConditions', {
                  label: 'Events Filter Conditions',
                  description: 'Filter event items (e.g., "Active=1"). One condition per line. Use operators: =, !=, contains, not contains, >, <, between',
                  multiline: true,
                  rows: 3
                }),
                PropertyPaneTextField('announcementsFilterConditions', {
                  label: 'Announcements Filter Conditions',
                  description: 'Filter announcement items (e.g., "Priority=High"). One condition per line. Use operators: =, !=, contains, not contains, >, <, between',
                  multiline: true,
                  rows: 3
                })
              ]
            },
            {
              groupName: 'No Items Found Messages',
              groupFields: [
                PropertyPaneTextField('noEventsFoundHtml', {
                  label: 'No Events Found HTML',
                  description: 'Custom HTML to display when no events are found. Supports both English and Arabic text.',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneTextField('noNewsFoundHtml', {
                  label: 'No News Found HTML',
                  description: 'Custom HTML to display when no news items are found. Supports both English and Arabic text.',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneTextField('noAnnouncementsFoundHtml', {
                  label: 'No Announcements Found HTML',
                  description: 'Custom HTML to display when no announcements are found. Supports both English and Arabic text.',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneTextField('noUpdatesFoundHtml', {
                  label: 'No Updates Found HTML',
                  description: 'Custom HTML to display when no items are found in the "All" tab. Supports both English and Arabic text.',
                  multiline: true,
                  rows: 4
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
