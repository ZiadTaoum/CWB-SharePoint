import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneLabel,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import { spfi, SPFx } from "@pnp/sp";

// import { spfi, SPFI, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

import Survey from './components/Survey';
import { ISurveyProps } from './components/ISurveyProps';

export interface ISurveyWebPartProps {
  description: string;
  selectedList?: string;
  questionsPerPage?: number;
  languageMode: 'en' | 'both'; // Add this line    

}

export default class SurveyWebPart extends BaseClientSideWebPart<ISurveyWebPartProps> {
  private listsDropdownOptions: { key: string; text: string }[] = [];

  public async onInit(): Promise<void> {
    this.properties.languageMode = this.properties.languageMode || 'en';

    await super.onInit();
    await this.loadLists();
  }


  private async loadLists(): Promise<void> {
    try {
      const sp = spfi().using(SPFx(this.context));
      const lists = await sp.web.lists.filter("Hidden eq false and BaseTemplate eq 102")();
      this.listsDropdownOptions = lists.map((list: { Title: string }) => ({
        key: list.Title,
        text: list.Title
      }));
      this.context.propertyPane.refresh();
    } catch (error) {
      console.error('Error loading lists:', error);
    }
  }

  private getLanguageMode(): 'en' | 'both' {
    return this.properties.languageMode || 'en';
  }

  private getListNameFromUrl(): string | undefined {
    const urlParams = new URLSearchParams(window.location.search);
    return urlParams.get('$List') ?? undefined;
  }


  public render(): void {
    this.properties.selectedList = this.getListNameFromUrl();
    const element: React.ReactElement<ISurveyProps> = React.createElement(
      Survey,
      {
        description: this.properties.description,
        selectedList: this.properties.selectedList || "",
        questionsPerPage: this.properties.questionsPerPage || 5,
        languageMode: this.getLanguageMode(),
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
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
            description: "Configure your survey web part"
          },
          groups: [
            {
              groupName: "Survey Settings",
              groupFields: [
                PropertyPaneTextField('description', {
                  label: "Description"
                }),
                PropertyPaneDropdown('selectedList', {
                  label: "Select Survey List",
                  options: this.listsDropdownOptions,
                  selectedKey: this.properties.selectedList
                }),
                PropertyPaneDropdown('languageMode', {  // Add this dropdown
                  label: 'Language Display Mode',
                  options: [
                    { key: 'en', text: 'English Only' },
                    { key: 'both', text: 'English + Arabic' }
                  ],
                  selectedKey: this.properties.languageMode || 'en'
                }),
                PropertyPaneSlider('questionsPerPage', {
                  label: "Questions per page",
                  min: 1,
                  max: 10,
                  step: 1,
                  value: this.properties.questionsPerPage || 5,
                  showValue: true
                }),
                PropertyPaneLabel('', {
                  text: "Please enter the English text first, then separate it with ##, followed by the Arabic translation.\nيرجى إدخال النص باللغة الإنجليزية أولاً، ثم فصله باستخدام ##، متبوعًا بالترجمة إلى اللغة العربية."
                }),

              ]
            }
          ]
        }
      ]
    };
  }
}


