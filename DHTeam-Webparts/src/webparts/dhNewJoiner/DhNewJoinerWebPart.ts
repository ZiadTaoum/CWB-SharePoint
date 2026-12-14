import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration, PropertyPaneSlider, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-property-pane';

import NewJoiner from './components/DhNewJoiner';
import { INewJoinerProps } from './components/IDhNewJoinerProps';

export interface INewJoinerWebPartProps {
  description: string;
  enablepagination: boolean;
  numberOfItems?: number;
  customCss?: string;
}

export default class NewJoinerWebPart extends BaseClientSideWebPart<INewJoinerWebPartProps> {

  public render(): void {
    const element: React.ReactElement<INewJoinerProps> = React.createElement(
      NewJoiner,
      {
        siteUrl: this.context.pageContext.web.absoluteUrl,
        listName: 'New Joiner',
        spHttpClient: this.context.spHttpClient,
        context: this.context,
        userId: this.context.pageContext.legacyPageContext.userId,
        enablepagination: this.properties.enablepagination,
        numberOfItems: this.properties.numberOfItems || 5,
        customCss: this.properties.customCss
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
            description: 'New Joiner Web Part Configuration'
          },
          groups: [
            {
              groupName: 'General Settings',
              groupFields: [
                PropertyPaneTextField('description', {
                  label: 'Description'
                }),
                PropertyPaneToggle('enablepagination', {
                  label: 'Enable Pagination',
                  onText: 'Yes',
                  offText: 'No'
                }),
                PropertyPaneSlider('numberOfItems', {
                  label: 'Number of Items to Display',
                  min: 1,
                  max: 20,
                  value: 5,
                  showValue: true,
                  step: 1
                }),
                PropertyPaneTextField('customCss', {
                  label: 'Custom CSS',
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
