import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';

import DhEmployeeDirectory, { IDhEmployeeDirectoryProps } from './components/DhEmployeeDirectory';

export interface IDhEmployeeDirectoryWebPartProps {}

export default class DhEmployeeDirectoryWebPart
  extends BaseClientSideWebPart<IDhEmployeeDirectoryWebPartProps> {

  public render(): void {
    this.context.msGraphClientFactory
      .getClient('3')
      .then((graphClient: MSGraphClientV3) => {
        const element: React.ReactElement<IDhEmployeeDirectoryProps> = React.createElement(
          DhEmployeeDirectory,
          { graphClient }
        );

        ReactDom.render(element, this.domElement);
      });
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
