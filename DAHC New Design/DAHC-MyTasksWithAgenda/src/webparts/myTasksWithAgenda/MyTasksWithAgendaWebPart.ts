import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'MyTasksWithAgendaWebPartStrings';
import MyTasksWithAgenda from './components/MyTasksWithAgenda';
import { IMyTasksWithAgendaProps } from './components/IMyTasksWithAgendaProps';

export interface IMyTasksWithAgendaWebPartProps {
  description: string;
  myTasksListName: string;
  agendaListName: string;
  myTasksFilterConditions?: string;
  agendaFilterConditions?: string;
  myTasksViewAllLink?: string;
  agendaViewAllLink?: string;
  noTasksHtml?: string;
  noAgendaHtml?: string;
  overrideEmail?: string;
  ivantiTasksUserName?: string;
  hideCompletedTasks?: boolean;
  // TasksUserName?: string;
}

export default class MyTasksWithAgendaWebPart extends BaseClientSideWebPart<IMyTasksWithAgendaWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IMyTasksWithAgendaProps> = React.createElement(
      MyTasksWithAgenda,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        myTasksListName: this.properties.myTasksListName || 'MyTasks',
        agendaListName: this.properties.agendaListName || 'Agenda',
        myTasksFilterConditions: this.properties.myTasksFilterConditions,
        agendaFilterConditions: this.properties.agendaFilterConditions,
        myTasksViewAllLink: this.properties.myTasksViewAllLink,
        agendaViewAllLink: this.properties.agendaViewAllLink,
        noTasksHtml: this.properties.noTasksHtml,
        noAgendaHtml: this.properties.noAgendaHtml,
        overrideEmail: this.properties.overrideEmail,
        ivantiTasksUserName: this.properties.ivantiTasksUserName,
        // TasksUserName: this.properties.TasksUserName,
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl,

        hideCompletedTasks: this.properties.hideCompletedTasks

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
                PropertyPaneTextField('myTasksListName', {
                  label: 'My Tasks List Name',
                  value: this.properties.myTasksListName || 'MyTasks'
                }),

                PropertyPaneTextField('ivantiTasksUserName', {
                  label: 'Ivanti Tasks User Name',
                  value: this.properties.ivantiTasksUserName
                }),
                PropertyPaneTextField('agendaListName', {
                  label: 'Agenda List Name',
                  value: this.properties.agendaListName || 'Agenda'
                }),
                PropertyPaneTextField('myTasksFilterConditions', {
                  label: 'My Tasks Filter Conditions',
                  description: 'Enter filter conditions (one per line). Examples: Status=Active, English_Date>=2024-01-01',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneTextField('agendaFilterConditions', {
                  label: 'Agenda Filter Conditions',
                  description: 'Enter filter conditions (one per line). Examples: Status=Active, ClassType=Meeting',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneTextField('myTasksViewAllLink', {
                  label: 'My Tasks View All Link',
                  description: 'URL to navigate when "View All" is clicked on My Tasks tab'
                }),
                PropertyPaneTextField('agendaViewAllLink', {
                  label: 'Agenda View All Link',
                  description: 'URL to navigate when "View All" is clicked on Agenda tab'
                }),
                PropertyPaneTextField('noTasksHtml', {
                  label: 'No Tasks Found HTML',
                  description: 'HTML to display when no tasks are found',
                  multiline: true,
                  resizable: true,
                  rows: 8
                }),
                PropertyPaneTextField('noAgendaHtml', {
                  label: 'No Agenda Items Found HTML',
                  description: 'HTML to display when no agenda items are found',
                  multiline: true,
                  resizable: true,
                  rows: 8
                }),
                PropertyPaneTextField('overrideEmail', {
                  label: 'Override Email (Optional)',
                  description: 'Enter a static email address to override the dynamic user email. Leave empty to use the logged-in user\'s email.',
                  value: this.properties.overrideEmail || ''
                }),
                PropertyPaneToggle('hideCompletedTasks', {
                  label: 'Hide Completed Tasks',
                  checked: this.properties.hideCompletedTasks || false
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
