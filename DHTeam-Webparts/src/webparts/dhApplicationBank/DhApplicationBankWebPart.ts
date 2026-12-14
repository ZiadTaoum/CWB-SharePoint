import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import DhApplicationBank from './components/DhApplicationBank';
import { IDhApplicationBankProps } from './components/IDhApplicationBankProps';

export interface IDhApplicationBankWebPartProps {
  title: string;
  listName: string;
}

export default class DhApplicationBankWebPart extends BaseClientSideWebPart<IDhApplicationBankWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IDhApplicationBankProps> = React.createElement(
      DhApplicationBank,
      {
        context: this.context,
        title: this.properties.title || '',
        listName: this.properties.listName || 'Application Bank'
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
            description: 'dhApplicationBank settings'
          },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('title', {
                  label: 'Web part title'
                }),
                PropertyPaneTextField('listName', {
                  label: 'List name'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}