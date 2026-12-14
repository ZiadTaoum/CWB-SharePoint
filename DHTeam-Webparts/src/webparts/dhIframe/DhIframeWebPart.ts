// src/webparts/dhIframe/DhIframeWebPart.ts
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';
import DhIframe from './components/DhIframe';

export default class DhIframeWebPart extends BaseClientSideWebPart<{}> {

  public render(): void {
    const element = React.createElement(DhIframe, {});
    ReactDom.render(element, this.domElement);
  }
}
