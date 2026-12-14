import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  // PropertyPaneTextField,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPHttpClient } from '@microsoft/sp-http';

import * as strings from 'DiscussionBoardWebPartStrings';
import DiscussionBoard from './components/DiscussionBoard';
import { IDiscussionBoardProps } from './components/IDiscussionBoardProps';

export interface IDiscussionBoardWebPartProps {
  listName: string;
  title: string;
}

export default class DiscussionBoardWebPart extends BaseClientSideWebPart<IDiscussionBoardWebPartProps> {
  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _discussionBoardOptions: IPropertyPaneDropdownOption[] = [];

  public async render(): Promise<void> {
    const element: React.ReactElement<IDiscussionBoardProps> = React.createElement(
      DiscussionBoard,
      {
        listName: this.properties.listName,
        title: this.properties.title || 'Discussions',
        context: this.context,
        displayMode: this.displayMode,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        updateProperty: (property: string, value: string) => {
          (this.properties as any)[property] = value;
        }
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });

    await this._loadDiscussionBoardLists();
  }

  private async _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) {
      return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsEnvironment);
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  private async _loadDiscussionBoardLists(): Promise<void> {
    try {
      const response = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=BaseTemplate eq 108 and Hidden eq false`,
        SPHttpClient.configurations.v1
      );

      const json = await response.json();

      this._discussionBoardOptions = json.value.map((list: any) => ({
        key: list.Title,
        text: list.Title
      }));

      // Force refresh property pane if already open
      if (this.context.propertyPane.isPropertyPaneOpen()) {
        this.context.propertyPane.refresh();
      }
    } catch (error) {
      console.error("Error loading discussion boards:", error);
    }
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const { semanticColors } = currentTheme;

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
                // PropertyPaneTextField('title', {
                //   label: 'Web Part Title'
                // }),
                PropertyPaneDropdown('listName', {
                  label: 'Discussion Board List',
                  options: this._discussionBoardOptions,
                  disabled: this._discussionBoardOptions.length === 0
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
