import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import DhMyInformation from './components/DhMyInformation';
import { IDhMyInformationProps } from './components/IDhMyInformationProps';

export interface IDhMyInformationWebPartProps {
  isArabic: boolean;
}

export default class DhMyInformationWebPart
  extends BaseClientSideWebPart<IDhMyInformationWebPartProps> {

  public render(): void {

    const element: React.ReactElement<IDhMyInformationProps> = React.createElement(
      DhMyInformation,
      {
        context: this.context,
        isArabic: this.properties.isArabic
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
