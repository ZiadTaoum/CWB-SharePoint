import * as React from 'react';
import * as ReactDom from 'react-dom';
import { PropertyPaneDropdown, IPropertyPaneDropdownOption } from '@microsoft/sp-property-pane';
import { SPHttpClient } from '@microsoft/sp-http';

import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

// import * as strings from 'SurveyResultsWebPartStrings';
import SurveyResults from './components/SurveyResults';
import { ISurveyResultsProps } from './components/ISurveyResultsProps';

export interface ISurveyResultsWebPartProps {
  description: string;
  selectedList?: string;
  questionsPerPage?: number;
  languageMode: 'en' | 'both';
}

export default class DahcSurveyResultsWebPart extends BaseClientSideWebPart<ISurveyResultsWebPartProps> {
  private listOptions: IPropertyPaneDropdownOption[] = [];

  public async onInit(): Promise<void> {
    await super.onInit();
    await this.loadLists();
  }

  private async loadLists(): Promise<void> {
    try {
      const response = await this.context.spHttpClient.get(
        `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=Hidden eq false and BaseTemplate eq 102`,
        SPHttpClient.configurations.v1
      );
      const data = await response.json();
      this.listOptions = data.value.map((list: any) => ({
        key: list.Title,
        text: list.Title
      }));

      // Force refresh pane to show options
      this.context.propertyPane.refresh();
    } catch (err) {
      console.error("Failed to load lists:", err);
    }
  }

  public render(): void {
    const element: React.ReactElement<ISurveyResultsProps> = React.createElement(
      SurveyResults,
      {
        description: this.properties.description,
        context: this.context,
        selectedList: this.properties.selectedList,
        questionsPerPage: this.properties.questionsPerPage,
        languageMode: this.properties.languageMode || 'en'
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  public getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Configure Survey Results" },
          groups: [
            {
              groupName: "General Settings",
              groupFields: [
                PropertyPaneTextField('description', {
                  label: "Web Part Description"
                }),
                PropertyPaneDropdown('selectedList', {
                  label: 'Select Survey List',
                  options: this.listOptions
                }),
                PropertyPaneTextField('questionsPerPage', {
                  label: "Questions per page"
                }),
                PropertyPaneDropdown('languageMode', {
                  label: 'Language Mode',
                  options: [
                    { key: 'en', text: 'English only' },
                    { key: 'both', text: 'English and Arabic' }
                  ]
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
