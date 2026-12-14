import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import DhNewsComments from './components/DhNewsComments';
import { IDhNewsCommentsProps } from './components/IDhNewsCommentsProps';

export interface IDhNewsCommentsWebPartProps {}

export default class DhNewsCommentsWebPart
  extends BaseClientSideWebPart<IDhNewsCommentsWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IDhNewsCommentsProps> = React.createElement(
      DhNewsComments,
      {
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
