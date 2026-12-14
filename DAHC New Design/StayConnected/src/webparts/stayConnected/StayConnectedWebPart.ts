import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

// import * as strings from 'StayConnectedWebPartStrings';
import StayConnected from './components/StayConnected';
import { IStayConnectedProps } from './components/IStayConnectedProps';

export interface IStayConnectedWebPartProps {}

export default class StayConnectedWebPart extends BaseClientSideWebPart<IStayConnectedWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IStayConnectedProps> = React.createElement(
      StayConnected,
      {
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
