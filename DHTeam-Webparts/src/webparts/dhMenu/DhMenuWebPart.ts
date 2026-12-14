import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import DhMenu from './components/DhMenu';
import { IDhMenuProps } from './components/IDhMenuProps';

export interface IDhMenuWebPartProps {}

export default class DhMenuWebPart extends BaseClientSideWebPart<IDhMenuWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IDhMenuProps> = React.createElement(
      DhMenu,
      {
        context: this.context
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
}
