import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import FileFavorites, { IFileFavoritesProps } from './components/FileFavorites';

export interface IFileFavoritesWebPartProps {
  corporateLibrary: string;
  facilityLibrary: string;
  corporateView: string;
  facilityView: string;
}

export default class FileFavoritesWebPart
  extends BaseClientSideWebPart<IFileFavoritesWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IFileFavoritesProps> = React.createElement(
      FileFavorites,
      {
        context: this.context,
        corporateLibrary: this.properties.corporateLibrary || 'Corporate',
        facilityLibrary: this.properties.facilityLibrary || 'Facility',
        corporateView: this.properties.corporateView || 'Recent Files',
        facilityView: this.properties.facilityView || 'Recent Files'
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
          header: { description: "Configure document libraries and views" },
          groups: [
            {
              groupName: "Corporate Library",
              groupFields: [
                PropertyPaneTextField('corporateLibrary', {
                  label: 'Corporate Library Name',
                  placeholder: 'Corporate'
                }),
                PropertyPaneTextField('corporateView', {
                  label: 'Corporate View Name',
                  placeholder: 'Recent Files'
                })
              ]
            },
            {
              groupName: "Facility Library",
              groupFields: [
                PropertyPaneTextField('facilityLibrary', {
                  label: 'Facility Library Name',
                  placeholder: 'Facility'
                }),
                PropertyPaneTextField('facilityView', {
                  label: 'Facility View Name',
                  placeholder: 'Recent Files'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
