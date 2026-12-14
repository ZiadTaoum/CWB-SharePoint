import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import EventGallery from './components/EventGallery';
import { IEventGalleryProps } from './components/IEventGalleryProps';
import { getSP } from '../../pnpjsConfig';

export interface IEventGalleryWebPartProps {}

export default class EventGalleryWebPart extends BaseClientSideWebPart<IEventGalleryWebPartProps> {

  public onInit(): Promise<void> {
    return super.onInit().then(_ => {
      getSP(this.context); // initialize default SPFI
    });
  }

  public render(): void {
    const element: React.ReactElement<IEventGalleryProps> = React.createElement(EventGallery, {
      spContext: this.context
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
