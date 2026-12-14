import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'StaffIdeasWebPartStrings';
import StaffIdeas from './components/StaffIdeas';
import { IStaffIdeasProps } from './components/IStaffIdeasProps';

// import { spfi } from '@pnp/sp';
// import { SPFx } from '@pnp/sp/presets/all';

export interface IStaffIdeasWebPartProps {
  description: string;
}

export default class StaffIdeasWebPart extends BaseClientSideWebPart<IStaffIdeasWebPartProps> {


  public async onInit(): Promise<void> {
    // this._sp = spfi().using(SPFx(this.context));
    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<IStaffIdeasProps> = React.createElement(
      StaffIdeas,
      {
        context: this.context,
        description: this.properties.description,
        userDisplayName: this.context.pageContext.user.displayName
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel,
                  multiline: true,
                  placeholder: 'Enter a description for the ideas submission form'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}