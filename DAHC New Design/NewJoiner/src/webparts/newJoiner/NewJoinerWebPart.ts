import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle } from '@microsoft/sp-property-pane';

import NewJoiner from './components/NewJoiner';
import { INewJoinerProps } from './components/INewJoinerProps';

export interface INewJoinerWebPartProps {
  description: string;
  enablepagination: boolean;
  pageSize?: string;
  customCss?: string;
}

export default class NewJoinerWebPart extends BaseClientSideWebPart<INewJoinerWebPartProps> {

  private getConfiguredPageSize(): number {
    const parsedPageSize = parseInt(this.properties.pageSize || '', 10);
    return Number.isFinite(parsedPageSize) && parsedPageSize > 0 ? parsedPageSize : 8;
  }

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
        pageSize: this.getConfiguredPageSize(),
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
                PropertyPaneTextField('pageSize', {
                  label: 'Page Size (Pagination)',
                  description: 'Number of items per page. Default is 8.'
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
