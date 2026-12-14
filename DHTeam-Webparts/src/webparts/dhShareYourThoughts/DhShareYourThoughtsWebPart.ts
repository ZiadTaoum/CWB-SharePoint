import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import DhShareYourThoughts, { IDhShareYourThoughtsProps } from './components/DhShareYourThoughts';

export interface IDhShareYourThoughtsWebPartProps {
  defaultLanguage: 'en' | 'ar';
}

export default class DhShareYourThoughtsWebPart
  extends BaseClientSideWebPart<IDhShareYourThoughtsWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IDhShareYourThoughtsProps> = React.createElement(
      DhShareYourThoughts,
      {
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl.replace('/Arabic', '/English'),
        currentUserDisplayName: this.context.pageContext.user.displayName,
        defaultLanguage: this.properties.defaultLanguage || 'en'
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'DhShareYourThoughts Settings' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneDropdown('defaultLanguage', {
                  label: 'Default Language',
                  options: [
                    { key: 'en', text: 'English' },
                    { key: 'ar', text: 'Arabic' }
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
