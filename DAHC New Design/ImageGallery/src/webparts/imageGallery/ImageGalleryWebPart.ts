import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'ImageGalleryWebPartStrings';
import ImageGallery from './components/ImageGallery';
import { IImageGalleryProps } from './components/IImageGalleryProps';

import { getSP } from '../../pnpjsConfig';

export interface IImageGalleryWebPartProps {
  libUrl: string;
}

export default class ImageGalleryWebPart extends BaseClientSideWebPart<IImageGalleryWebPartProps> {

  public onInit(): Promise<void> {
    return super.onInit().then(_ => {
      // Initialize PnPjs once
      getSP(this.context);
    });
  }

  public render(): void {
    const element: React.ReactElement<IImageGalleryProps> = React.createElement(
      ImageGallery,
      {
        libUrl: this.properties.libUrl,
        spContext: this.context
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
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('libUrl', {
                  label: "Default Library URL (optional)"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
