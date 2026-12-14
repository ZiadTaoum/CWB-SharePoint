import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';

import WhatNext from './components/WhatNext';
import { IWhatNextProps } from './components/IWhatNextProps';
import { getSP } from '../../pnpjsConfig';

export interface IWhatNextWebPartProps { }

export default class WhatNextWebPart extends BaseClientSideWebPart<IWhatNextWebPartProps> {

  public render(): void {
    // ✅ Initialize PnPjs with context
    getSP(this.context);

    const element: React.ReactElement<IWhatNextProps> = React.createElement(
      WhatNext,
      {
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: []
    };
  }
}
